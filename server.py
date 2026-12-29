# -*- coding: utf-8 -*-
"""
鋼筋自動核對系統 — 離線本機 Web 伺服器 (server.py)
純 Python 3.12 標準庫實作（無須安裝 Flask/FastAPI），支援：
- 100% 離線提供前端網頁 (web/)
- 柱鋼筋核對（engine/column/run_col_audit.py，含 Lo 耐震圍束區與 A4 報告 PDF）
- 梁鋼筋核對（engine/beam/run_audit.py，支援純 RC 與 SRC 雙模式）
- 串流二進位安全上傳（完美支援中文檔名與大型 DWG/PDF）
- 背景執行緒排程、即時日誌與進度追蹤
- 歷史核對紀錄歸檔、重新載入檢視與安全刪除
- 一鍵在 Windows 檔案總管開啟輸出資料夾
"""

import argparse
import json
import mimetypes
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, quote, unquote, urlparse

APP_ROOT = Path(__file__).resolve().parent
WEB_DIR = APP_ROOT / "web"
RUNS_DIR = APP_ROOT / "runs"
COL_ENGINE = APP_ROOT / "engine" / "column" / "run_col_audit.py"
BEAM_ENGINE = APP_ROOT / "engine" / "beam" / "run_audit.py"

sys.path.insert(0, str(APP_ROOT / "engine" / "column"))
try:
    import dwg_to_dxf as _dwg_mod
except Exception:
    _dwg_mod = None

# 執行中或已結束任務之記憶體狀態（重啟後仍可從 runs/<id>/run_meta.json 還原）
JOBS_LOCK = threading.Lock()
JOBS: dict[str, dict[str, Any]] = {}


def detect_autocad() -> dict[str, Any]:
    """偵測本機 AutoCAD accoreconsole.exe 可用狀態"""
    if _dwg_mod is None:
        return {"available": False, "path": "", "label": "未偵測（僅支援直接上傳 .dxf）"}
    p = _dwg_mod.find_accoreconsole()
    if p and p.exists():
        # 例如 AutoCAD 2025
        ver = p.parent.name
        return {"available": True, "path": str(p), "label": f"{ver} 就緒（支援直讀 .dwg）"}
    return {"available": False, "path": "", "label": "未安裝 AutoCAD（請先轉 .dxf 上傳）"}


def safe_filename(raw: str) -> str:
    """保留中文與安全檔名字元，杜絕路徑穿越"""
    name = Path(raw.replace("\\", "/")).name.strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    return name or "unnamed_file"


def valid_run_id(run_id: str) -> bool:
    return bool(re.fullmatch(r"[A-Za-z0-9_-]{6,64}", run_id))


def get_run_dir(run_id: str) -> Path | None:
    if not valid_run_id(run_id):
        return None
    p = (RUNS_DIR / run_id).resolve()
    if not p.is_relative_to(RUNS_DIR.resolve()):
        return None
    return p


def load_run_meta(run_dir: Path) -> dict[str, Any]:
    meta_p = run_dir / "run_meta.json"
    if not meta_p.exists():
        return {}
    try:
        return json.loads(meta_p.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_run_meta(run_dir: Path, meta: dict[str, Any]) -> None:
    meta_p = run_dir / "run_meta.json"
    meta_p.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")


def _estimate_progress(audit_type: str, line: str, cur_pct: int) -> tuple[int, str | None]:
    """依引擎終端輸出即時估算執行進度百分比與步驟標題"""
    if audit_type == "column":
        if "[1/5]" in line:
            return max(cur_pct, 18), "解析柱施工圖 PDF 與裁切高解析圖..."
        if "[2/5]" in line:
            return max(cur_pct, 36), "轉換 DWG 並解析結構圖 S3A / S1A..."
        if "[dwg_to_dxf]" in line:
            return max(cur_pct, 48), "AutoCAD 背景轉換 DWG → DXF..."
        if "[3/5]" in line:
            return max(cur_pct, 66), "執行 7 大項交叉核對與耐震 Lo 圍束區驗算..."
        if "[4/5]" in line:
            return max(cur_pct, 80), "合成全柱斷面雙重視覺複檢拼圖..."
        if "[5/5]" in line:
            return max(cur_pct, 92), "匯出 Excel 報告與 A4 圖文 PDF..."
    else:
        if "parse_shop_pdf" in line or "施工圖" in line:
            return max(cur_pct, 25), "解析梁施工圖 PDF..."
        if "[dwg_to_dxf]" in line:
            return max(cur_pct, 48), "AutoCAD 背景轉換 DWG → DXF..."
        if "[run_audit] 執行模式" in line:
            return max(cur_pct, 72), "執行梁配筋交叉核對與續接器比對..."
        if "[run_audit] 已輸出 Excel" in line:
            return max(cur_pct, 92), "完成 Excel 報表匯出..."
    return cur_pct, None


def execute_audit_job(run_id: str, run_dir: Path, meta: dict[str, Any]) -> None:
    """背景執行緒：呼叫柱或梁核心腳本，即時擷取日誌與產出結果"""
    audit_type = meta["audit_type"]
    params = meta.get("params", {})
    uploads = meta.get("uploads", [])

    dxf_dir = run_dir / "dxf_converted"
    work_dir = run_dir / "work"
    out_dir = run_dir / "output"
    dxf_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    project = (params.get("project") or "未命名專案").strip()
    floor = (params.get("floor") or "2F").strip().upper()
    cover_deduct = int(params.get("cover_deduct") or 10)
    safe_proj = re.sub(r'[<>:"/\\|?*\s]+', "_", project)[:30]

    cmd: list[str] = [sys.executable, "-u"]
    out_xlsx: Path
    out_pdf: Path | None = None
    out_json: Path

    try:
        if audit_type == "column":
            shop_files = [u for u in uploads if u["slot"] == "shop_pdf"]
            prev_shop_files = [u for u in uploads if u["slot"] == "prev_shop_pdf"]
            s3a_files = [u for u in uploads if u["slot"] == "s3a"]
            plan_files = [u for u in uploads if u["slot"] == "plan"]

            if not shop_files:
                raise ValueError("請至少上傳 1 份「柱施工圖 PDF」檔案。")
            if not s3a_files:
                raise ValueError("請至少上傳 1 份「結構柱配筋圖 S3A（.dwg 或 .dxf）」檔案。")

            out_xlsx = out_dir / f"{safe_proj}_{floor}柱鋼筋交叉核對報告.xlsx"
            out_pdf = out_dir / f"{safe_proj}_{floor}柱鋼筋核對報告.pdf"
            out_json = work_dir / "col_cross_check_results.json"

            cmd.extend([
                str(COL_ENGINE),
                "--project", project,
                "--floor", floor,
                "--dxf-dir", str(dxf_dir),
                "--work-dir", str(work_dir),
                "--out-xlsx", str(out_xlsx),
                "--out-pdf", str(out_pdf),
                "--cover-deduct", str(cover_deduct),
            ])
            if params.get("prev_floor"):
                cmd.extend(["--prev-floor", str(params["prev_floor"]).strip().upper()])
            if params.get("next_floor"):
                cmd.extend(["--next-floor", str(params["next_floor"]).strip().upper()])
            for u in shop_files:
                lbl = u.get("label", "").strip()
                fp = str(run_dir / u["rel_path"])
                cmd.extend(["--shop-pdf", f"{lbl}={fp}" if lbl else fp])
            for u in prev_shop_files:
                lbl = u.get("label", "").strip()
                fp = str(run_dir / u["rel_path"])
                cmd.extend(["--prev-shop-pdf", f"{lbl}={fp}" if lbl else fp])
            for u in s3a_files:
                lbl = u.get("label", "").strip() or "全區"
                fp = str(run_dir / u["rel_path"])
                cmd.extend(["--s3a", f"{lbl}={fp}"])
            if plan_files:
                cmd.extend(["--plan", str(run_dir / plan_files[0]["rel_path"])])

        elif audit_type == "beam":
            shop_files = [u for u in uploads if u["slot"] == "shop_pdf"]
            sched_files = [u for u in uploads if u["slot"] == "schedule"]
            plan_files = [u for u in uploads if u["slot"] == "plan"]
            num_plan_files = [u for u in uploads if u["slot"] == "num_plan"]
            steel_files = [u for u in uploads if u["slot"] == "steel"]

            if not shop_files:
                raise ValueError("請至少上傳 1 份「梁施工圖 PDF」檔案。")
            if not sched_files:
                raise ValueError("請至少上傳 1 份「結構梁配筋表 S4A（.dwg 或 .dxf）」檔案。")

            out_xlsx = out_dir / f"{safe_proj}_{floor}梁鋼筋交叉核對報告.xlsx"
            out_json = work_dir / "beam_cross_check_results.json"
            beam_mode = params.get("mode") or "auto"
            small_bw = int(params.get("small_beam_width") or 25)
            web_depth = int(params.get("web_depth") or 90)
            allow_small_8cm = bool(params.get("allow_small_beam_8cm", True))

            cmd.extend([
                str(BEAM_ENGINE),
                "--project", project,
                "--floor", floor,
                "--mode", beam_mode,
                "--dxf-dir", str(dxf_dir),
                "--cover-deduct", str(cover_deduct),
                "--small-beam-width", str(small_bw),
                "--web-depth", str(web_depth),
                "--allow-small-beam-8cm" if allow_small_8cm else "--no-allow-small-beam-8cm",
                "--out-xlsx", str(out_xlsx),
                "--out-json", str(out_json),
            ])
            for u in shop_files:
                lbl = u.get("label", "").strip()
                fp = str(run_dir / u["rel_path"])
                cmd.extend(["--shop-pdf", f"{lbl}={fp}" if lbl else fp])
            for u in sched_files:
                cmd.extend(["--schedule", str(run_dir / u["rel_path"])])
            if plan_files:
                cmd.extend(["--plan", str(run_dir / plan_files[0]["rel_path"])])
            if num_plan_files:
                cmd.extend(["--num-plan", str(run_dir / num_plan_files[0]["rel_path"])])
            if steel_files:
                steel_dir = run_dir / "uploads" / "steel"
                cmd.extend(["--steel-dir", str(steel_dir)])
        else:
            raise ValueError(f"不支援的核對類型：{audit_type}")

        # 記錄啟動資訊
        log_path = run_dir / "job.log"
        logs: list[str] = [f"[{datetime.now().strftime('%H:%M:%S')}] 啟動 {audit_type} 核對引擎..."]

        with JOBS_LOCK:
            JOBS[run_id] = {
                "status": "running",
                "progress": 10,
                "stage": "啟動核對引擎...",
                "logs": logs,
                "error": "",
            }

        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"

        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
            cwd=str(run_dir),
        )

        assert proc.stdout is not None
        for raw_line in proc.stdout:
            line = raw_line.rstrip("\r\n")
            if not line:
                continue
            with JOBS_LOCK:
                job = JOBS[run_id]
                job["logs"].append(line)
                new_pct, new_stage = _estimate_progress(audit_type, line, job["progress"])
                job["progress"] = new_pct
                if new_stage:
                    job["stage"] = new_stage

        rc = proc.wait()
        log_path.write_text("\n".join(JOBS[run_id]["logs"]), encoding="utf-8")

        if rc != 0:
            tail = "\n".join(JOBS[run_id]["logs"][-8:])
            raise RuntimeError(f"核對引擎回傳錯誤碼 {rc}：\n{tail}")

        if not out_json.exists():
            raise RuntimeError(f"核對完成但找不到結果檔：{out_json.name}")

        # 整理結果檔案相對路徑與摘要存入 run_meta.json
        res_data = json.loads(out_json.read_text(encoding="utf-8"))
        summary_card = _build_summary_card(audit_type, res_data)

        downloads: list[dict[str, str]] = []
        if out_xlsx.exists():
            downloads.append({
                "kind": "xlsx",
                "label": "下載 Excel 完整核對報告 (.xlsx)",
                "name": out_xlsx.name,
                "rel_path": out_xlsx.relative_to(run_dir).as_posix(),
            })
        if out_pdf and out_pdf.exists():
            pdf_tag = "廠商修正通知單" if summary_card.get("error_count", 0) > 0 else "核對合格確認單"
            downloads.append({
                "kind": "pdf",
                "label": f"下載 A4 {pdf_tag} (.pdf)",
                "name": out_pdf.name,
                "rel_path": out_pdf.relative_to(run_dir).as_posix(),
            })

        meta["status"] = "done"
        meta["finished_at"] = datetime.now().strftime("%Y/%m/%d %H:%M:%S")
        meta["result_json_rel"] = out_json.relative_to(run_dir).as_posix()
        meta["downloads"] = downloads
        meta["summary"] = summary_card
        save_run_meta(run_dir, meta)

        with JOBS_LOCK:
            JOBS[run_id]["status"] = "done"
            JOBS[run_id]["progress"] = 100
            JOBS[run_id]["stage"] = "核對完成！"

    except Exception as exc:
        err_msg = str(exc)
        meta["status"] = "error"
        meta["error"] = err_msg
        meta["finished_at"] = datetime.now().strftime("%Y/%m/%d %H:%M:%S")
        save_run_meta(run_dir, meta)
        with JOBS_LOCK:
            if run_id not in JOBS:
                JOBS[run_id] = {"logs": []}
            JOBS[run_id]["status"] = "error"
            JOBS[run_id]["progress"] = 100
            JOBS[run_id]["stage"] = "執行發生錯誤"
            JOBS[run_id]["error"] = err_msg
            JOBS[run_id]["logs"].append(f"[ERROR] {err_msg}")


def _build_summary_card(audit_type: str, res_data: dict[str, Any]) -> dict[str, Any]:
    """將柱／梁結果統一提煉為摘要資訊，供歷史清單與 KPI 使用"""
    if audit_type == "column":
        s = res_data.get("summary", {})
        return {
            "total_items": s.get("total_cols_checked", 0),
            "clean_count": s.get("clean_cols", 0),
            "error_count": s.get("error_cols", 0),
            "high_issues": s.get("high_issues", 0),
            "med_issues": s.get("med_issues", 0),
            "tip_issues": s.get("tip_issues", 0),
            "full_confined_cols": s.get("full_confined_cols", 0),
            "mode_label": "柱核對（含耐震 Lo 公式）",
        }
    else:
        issues = res_data.get("issues", [])
        beam_rows_map = res_data.get("beam_rows", {})
        all_rows = [r for rows in beam_rows_map.values() for r in rows]
        clean_n = sum(1 for r in all_rows if r.get("overall") == "相符")
        mode = res_data.get("mode", "rc").upper()
        return {
            "total_items": len(all_rows),
            "clean_count": clean_n,
            "error_count": len(all_rows) - clean_n,
            "high_issues": sum(1 for i in issues if i.get("severity") == "高"),
            "med_issues": sum(1 for i in issues if i.get("severity") == "中"),
            "tip_issues": sum(1 for i in issues if i.get("severity") == "提示"),
            "coupler_count": len(res_data.get("coupler_rows", [])),
            "mode_label": f"梁核對（{mode} 模式）",
        }


def enrich_result_for_web(run_id: str, run_dir: Path, meta: dict[str, Any], raw: dict[str, Any]) -> dict[str, Any]:
    """為前端附上相對應之圖片預覽 URL 與下載清單"""
    audit_type = meta.get("audit_type", "column")
    enriched = dict(raw)
    enriched["run_id"] = run_id
    enriched["audit_type"] = audit_type
    enriched["run_meta"] = {
        "project": meta.get("params", {}).get("project", ""),
        "floor": meta.get("params", {}).get("floor", ""),
        "created_at": meta.get("created_at", ""),
        "finished_at": meta.get("finished_at", ""),
        "downloads": meta.get("downloads", []),
        "summary": meta.get("summary", {}),
    }

    if audit_type == "column":
        work_dir = run_dir / "work"
        for col in enriched.get("columns", []):
            cid = col["col_id"]
            for key, sub in [
                ("shop_top_url", f"work/shop_crops/{cid}_top.png"),
                ("shop_sec_url", f"work/shop_crops/{cid}_sec.png"),
                ("struct_s3a_url", f"work/struct_crops/{cid}_s3a.png"),
            ]:
                if (run_dir / sub).exists():
                    col[key] = f"/api/runs/{run_id}/file/{quote(sub)}"
                else:
                    col[key] = ""
        vis_dir = work_dir / "visual_check_sheets"
        vis_urls = []
        if vis_dir.exists():
            for p in sorted(vis_dir.glob("visual_check_*.png")):
                rel = p.relative_to(run_dir).as_posix()
                vis_urls.append({"name": p.name, "url": f"/api/runs/{run_id}/file/{quote(rel)}"})
        enriched["visual_sheets"] = vis_urls

    return enriched


class AuditRequestHandler(BaseHTTPRequestHandler):
    """離線本機 HTTP API 與靜態網頁處理器"""

    server_version = "RebarAuditOffline/1.0"

    def log_message(self, format: str, *args: Any) -> None:
        # 簡潔靜默常規靜態請求日誌，保留重要操作於終端
        pass

    def _send_json(self, payload: Any, status: int = 200) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _send_file(self, fpath: Path, force_download: bool = False) -> None:
        if not fpath.exists() or not fpath.is_file():
            self._send_json({"error": "找不到檔案"}, 404)
            return
        mime, _ = mimetypes.guess_type(str(fpath))
        if fpath.suffix.lower() == ".js":
            mime = "application/javascript; charset=utf-8"
        elif fpath.suffix.lower() == ".css":
            mime = "text/css; charset=utf-8"
        elif fpath.suffix.lower() == ".html":
            mime = "text/html; charset=utf-8"
        elif not mime:
            mime = "application/octet-stream"

        size = fpath.stat().st_size
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(size))
        self.send_header("Cache-Control", "no-cache")
        if force_download:
            encoded = quote(fpath.name)
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{encoded}")
        self.end_headers()
        with fpath.open("rb") as fp:
            shutil.copyfileobj(fp, self.wfile, length=65536)

    def _read_json_body(self) -> dict[str, Any]:
        cl = int(self.headers.get("Content-Length") or "0")
        if cl <= 0:
            return {}
        raw = self.rfile.read(cl)
        return json.loads(raw.decode("utf-8"))

    # -------------------- GET --------------------
    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path == "/" or path == "/index.html":
            return self._send_file(WEB_DIR / "index.html")
        if path.startswith("/web/"):
            rel = unquote(path[len("/web/"):])
            target = (WEB_DIR / rel).resolve()
            if not target.is_relative_to(WEB_DIR.resolve()):
                return self._send_json({"error": "無效路徑"}, 403)
            return self._send_file(target)

        if path == "/api/env":
            return self._send_json({
                "ok": True,
                "python": sys.version.split()[0],
                "autocad": detect_autocad(),
                "app_root": str(APP_ROOT),
            })

        if path == "/api/history":
            items = []
            if RUNS_DIR.exists():
                for d in sorted(RUNS_DIR.iterdir(), reverse=True):
                    if not d.is_dir():
                        continue
                    meta = load_run_meta(d)
                    if not meta:
                        continue
                    items.append({
                        "run_id": d.name,
                        "audit_type": meta.get("audit_type", ""),
                        "project": meta.get("params", {}).get("project", ""),
                        "floor": meta.get("params", {}).get("floor", ""),
                        "status": meta.get("status", "unknown"),
                        "created_at": meta.get("created_at", ""),
                        "finished_at": meta.get("finished_at", ""),
                        "summary": meta.get("summary", {}),
                        "downloads": meta.get("downloads", []),
                        "error": meta.get("error", ""),
                    })
            return self._send_json({"items": items})

        # /api/runs/<run_id>/status | /result | /file/<rel>
        m_run = re.match(r"^/api/runs/([^/]+)/(status|result)$", path)
        if m_run:
            run_id, action = m_run.group(1), m_run.group(2)
            run_dir = get_run_dir(run_id)
            if not run_dir or not run_dir.exists():
                return self._send_json({"error": "找不到該次核對任務"}, 404)
            meta = load_run_meta(run_dir)
            if action == "status":
                with JOBS_LOCK:
                    mem = JOBS.get(run_id)
                if mem:
                    return self._send_json({
                        "run_id": run_id,
                        "status": mem["status"],
                        "progress": mem["progress"],
                        "stage": mem["stage"],
                        "logs": mem["logs"][-80:],
                        "error": mem.get("error", ""),
                    })
                log_p = run_dir / "job.log"
                logs = log_p.read_text(encoding="utf-8", errors="replace").splitlines()[-80:] if log_p.exists() else []
                return self._send_json({
                    "run_id": run_id,
                    "status": meta.get("status", "unknown"),
                    "progress": 100 if meta.get("status") in ("done", "error") else 0,
                    "stage": "已完成" if meta.get("status") == "done" else meta.get("status", ""),
                    "logs": logs,
                    "error": meta.get("error", ""),
                })
            else:
                res_rel = meta.get("result_json_rel", "")
                res_p = run_dir / res_rel if res_rel else None
                if not res_p or not res_p.exists():
                    return self._send_json({"error": "尚無核對結果檔"}, 404)
                raw = json.loads(res_p.read_text(encoding="utf-8"))
                return self._send_json(enrich_result_for_web(run_id, run_dir, meta, raw))

        m_file = re.match(r"^/api/runs/([^/]+)/file/(.+)$", path)
        if m_file:
            run_id, rel_enc = m_file.group(1), m_file.group(2)
            run_dir = get_run_dir(run_id)
            if not run_dir or not run_dir.exists():
                return self._send_json({"error": "找不到任務目錄"}, 404)
            rel = unquote(rel_enc)
            target = (run_dir / rel).resolve()
            if not target.is_relative_to(run_dir.resolve()):
                return self._send_json({"error": "禁止存取範圍外檔案"}, 403)
            force_dl = qs.get("download", ["0"])[0] == "1"
            return self._send_file(target, force_download=force_dl)

        self._send_json({"error": "查無此 API 端點"}, 404)

    # -------------------- POST --------------------
    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path == "/api/runs/init":
            try:
                body = self._read_json_body()
                audit_type = body.get("audit_type", "column")
                if audit_type not in ("column", "beam"):
                    return self._send_json({"error": "audit_type 須為 column 或 beam"}, 400)
                run_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{audit_type}_{int(time.time() * 1000) % 1000:03d}"
                run_dir = RUNS_DIR / run_id
                (run_dir / "uploads").mkdir(parents=True, exist_ok=True)
                meta = {
                    "run_id": run_id,
                    "audit_type": audit_type,
                    "status": "uploading",
                    "created_at": datetime.now().strftime("%Y/%m/%d %H:%M:%S"),
                    "params": body.get("params", {}),
                    "uploads": [],
                    "downloads": [],
                }
                save_run_meta(run_dir, meta)
                return self._send_json({"run_id": run_id})
            except Exception as exc:
                return self._send_json({"error": str(exc)}, 500)

        m_up = re.match(r"^/api/runs/([^/]+)/upload$", path)
        if m_up:
            run_id = m_up.group(1)
            run_dir = get_run_dir(run_id)
            if not run_dir or not run_dir.exists():
                return self._send_json({"error": "找不到上傳任務"}, 404)
            try:
                slot = re.sub(r"[^a-zA-Z0-9_]", "", (qs.get("slot", ["misc"])[0])) or "misc"
                label = unquote(qs.get("label", [""])[0]).strip()
                raw_name = unquote(self.headers.get("X-Filename") or "file.bin")
                fname = safe_filename(raw_name)
                cl = int(self.headers.get("Content-Length") or "0")

                slot_dir = run_dir / "uploads" / slot
                slot_dir.mkdir(parents=True, exist_ok=True)
                dst = slot_dir / fname
                # 同名不覆蓋（除了 steel 檔名本身唯一）
                if dst.exists():
                    dst = slot_dir / f"{dst.stem}_{int(time.time() * 1000) % 10000}{dst.suffix}"

                remaining = cl
                with dst.open("wb") as fp:
                    while remaining > 0:
                        chunk = self.rfile.read(min(65536, remaining))
                        if not chunk:
                            break
                        fp.write(chunk)
                        remaining -= len(chunk)

                meta = load_run_meta(run_dir)
                meta.setdefault("uploads", []).append({
                    "slot": slot,
                    "label": label,
                    "name": fname,
                    "size": dst.stat().st_size,
                    "rel_path": dst.relative_to(run_dir).as_posix(),
                })
                save_run_meta(run_dir, meta)
                return self._send_json({"ok": True, "name": fname, "size": dst.stat().st_size})
            except Exception as exc:
                return self._send_json({"error": f"上傳失敗：{exc}"}, 500)

        m_start = re.match(r"^/api/runs/([^/]+)/start$", path)
        if m_start:
            run_id = m_start.group(1)
            run_dir = get_run_dir(run_id)
            if not run_dir or not run_dir.exists():
                return self._send_json({"error": "找不到核對任務"}, 404)
            try:
                body = self._read_json_body()
                meta = load_run_meta(run_dir)
                if body.get("params"):
                    meta["params"] = body["params"]
                meta["status"] = "running"
                save_run_meta(run_dir, meta)
                th = threading.Thread(target=execute_audit_job, args=(run_id, run_dir, meta), daemon=True)
                th.start()
                return self._send_json({"ok": True, "run_id": run_id})
            except Exception as exc:
                return self._send_json({"error": str(exc)}, 500)

        m_open = re.match(r"^/api/runs/([^/]+)/open-folder$", path)
        if m_open:
            run_id = m_open.group(1)
            run_dir = get_run_dir(run_id)
            if not run_dir or not run_dir.exists():
                return self._send_json({"error": "找不到資料夾"}, 404)
            target_dir = (run_dir / "output") if (run_dir / "output").exists() else run_dir
            try:
                subprocess.Popen(["explorer.exe", str(target_dir)])
                return self._send_json({"ok": True})
            except Exception as exc:
                return self._send_json({"error": str(exc)}, 500)

        self._send_json({"error": "查無此 API 端點"}, 404)

    # -------------------- DELETE --------------------
    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        m_del = re.match(r"^/api/runs/([^/]+)$", parsed.path)
        if m_del:
            run_id = m_del.group(1)
            run_dir = get_run_dir(run_id)
            if not run_dir or not run_dir.exists():
                return self._send_json({"error": "找不到紀錄"}, 404)
            try:
                # 先移除 run_meta.json 確保歷史清單即時移除，再安全遞迴刪除目錄（容忍 OneDrive 短暫鎖定）
                meta_f = run_dir / "run_meta.json"
                if meta_f.exists():
                    try:
                        meta_f.unlink()
                    except Exception:
                        pass

                def _on_rm_err(func, path_str, _exc):
                    try:
                        os.chmod(path_str, 0o777)
                        func(path_str)
                    except Exception:
                        pass

                for attempt in range(3):
                    shutil.rmtree(run_dir, onerror=_on_rm_err)
                    if not run_dir.exists():
                        break
                    time.sleep(0.2 * (attempt + 1))

                with JOBS_LOCK:
                    JOBS.pop(run_id, None)
                return self._send_json({"ok": True})
            except Exception as exc:
                return self._send_json({"error": f"刪除失敗：{exc}"}, 500)
        self._send_json({"error": "查無此 API 端點"}, 404)


def find_free_port(start_port: int = 8765, end_port: int = 8799) -> int:
    for port in range(start_port, end_port + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    raise RuntimeError(f"找不到可用埠口 ({start_port}-{end_port})")


def main() -> int:
    # 在 Windows 主控台安全啟用 UTF-8 輸出，避免 .bat 內呼叫 chcp 導致中文路徑解析異常
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleOutputCP(65001)
            ctypes.windll.kernel32.SetConsoleCP(65001)
        except Exception:
            pass
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    ap = argparse.ArgumentParser(description="鋼筋自動核對系統 — 離線本機伺服器")
    ap.add_argument("--port", type=int, default=0, help="指定監聽埠口（0 則自動選用 8765~8799）")
    ap.add_argument("--no-browser", action="store_true", help="啟動時不自動開啟瀏覽器")
    args = ap.parse_args()

    RUNS_DIR.mkdir(parents=True, exist_ok=True)
    port = args.port if args.port > 0 else find_free_port()
    url = f"http://127.0.0.1:{port}/"

    httpd = ThreadingHTTPServer(("127.0.0.1", port), AuditRequestHandler)
    acad = detect_autocad()
    print("=" * 68)
    print("  鋼筋自動核對系統（柱＋梁雙核心・離線本機版）已啟動！")
    print(f"  網頁位址 ：{url}")
    print(f"  AutoCAD  ：{acad['label']}")
    print("  提示     ：使用完畢直接關閉此視窗即可停止伺服器。")
    print("=" * 68)

    if not args.no_browser:
        def _open_browser() -> None:
            try:
                if os.name == "nt":
                    os.startfile(url)  # Windows 最可靠開啟預設瀏覽器方式
                else:
                    webbrowser.open(url)
            except Exception:
                try:
                    webbrowser.open(url)
                except Exception:
                    pass

        threading.Timer(0.6, _open_browser).start()

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n正在關閉本機伺服器...")
    finally:
        httpd.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
