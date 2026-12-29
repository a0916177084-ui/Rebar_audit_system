# -*- coding: utf-8 -*-
"""
柱鋼筋施工圖自動交叉核對主控腳本 (rebar-column-audit)
一鍵串接：
1. 自動 DWG → DXF 轉檔（使用本機 AutoCAD accoreconsole，絕不修改原始圖檔）
2. 解析柱施工圖 PDF（單檔或多檔）與裁切高解析圖
3. 解析結構柱配筋圖 S3A 與結構平面圖 S1A（自動推算上下樓層，同時支援純 RC 與 SRC 柱）
4. 執行 7 大項交叉核對，內建台灣耐震標準圖圍束區公式：
      Hn = 本層樓高 H - 梁柱接頭高
      Lo = max(柱長邊尺寸, Hn / 6, 45 cm)
      H_mid_real = max(0, Hn - 2 * Lo)
   - 當 H_mid_real < 結構中央區間距（全柱圍束）：全柱淨高應採圍束區箍筋間距（如 #4@10）；
     若施工圖中段反而放寬為 @15，立即報「高嚴重度異常：圍束區長度不足（違反 Lo 規定）」。
   - 當 H_mid_real >= 結構中央區間距（具明確中央區，如挑高 1F）：核對上下圍束區長度 >= Lo 及中央區間距。
5. 自動合成全柱斷面雙重視覺複檢拼圖（每 6 根柱一張）。
6. 匯出 4 工作表 Excel 報告與 A4 圖文並排 PDF（有異常為修正通知單、0 異常為合格確認單）。
"""

import argparse
import json
import math
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import dwg_to_dxf
import export_col_reports
import parse_col_shop_pdf
import parse_col_struct_dxf

# 台灣 CNS 常見竹節鋼筋單位重 (kg/m)
REBAR_UNIT_WT = {
    "#3": 0.560, "#4": 0.994, "#5": 1.560, "#6": 2.250,
    "#7": 3.040, "#8": 3.980, "#9": 5.060, "#10": 6.400,
}

FONT_BOLD = r"C:\Windows\Fonts\msjhbd.ttc"
FONT_REG = r"C:\Windows\Fonts\msjh.ttc"


def load_font(size: int, bold: bool = False):
    try:
        return ImageFont.truetype(FONT_BOLD if bold else FONT_REG, size)
    except Exception:
        return ImageFont.load_default()


def parse_stirrup_spec(spec: str) -> tuple[str, int | None]:
    m = re.search(r"(#\d+)\s*@\s*(\d+)", spec or "")
    return (m.group(1), int(m.group(2))) if m else ("", None)


def _split_labeled_path(spec: str, default_lbl: str = "") -> tuple[str, Path]:
    if "=" in spec and not Path(spec).exists():
        lbl, p_str = spec.split("=", 1)
        return lbl.strip(), Path(p_str.strip())
    return default_lbl, Path(spec.strip())


def _is_floor_like_label(lbl: str) -> bool:
    """判斷標籤是否為樓層標記（如 2F、1F、B1F、2FL、-1、-2）"""
    t = str(lbl or "").strip().upper()
    return bool(re.fullmatch(r"(B\d+FL?|\d+FL?|R\d*FL?|PRF|RHF|-\d+)", t))


def _split_prev_shop_spec(spec: str) -> tuple[str, str, Path]:
    """
    解析 --prev-shop-pdf 參數，支援：
    - '2F=C:\\path\\2F-柱.pdf'  -> ('2F', '', Path)
    - 'A棟=C:\\path\\2F-A棟.pdf' -> ('', 'A棟', Path)
    - 'C:\\path\\2F-柱.pdf'     -> ('', '', Path)
    """
    if "=" in spec and not Path(spec).exists():
        lbl, p_str = spec.split("=", 1)
        lbl = lbl.strip()
        p = Path(p_str.strip())
        if _is_floor_like_label(lbl):
            return parse_col_struct_dxf.norm_floor(lbl), "", p
        return "", lbl, p
    return "", "", Path(spec.strip())


def _bar_vertical_len(bar: dict[str, Any]) -> int:
    """取得主筋有效垂直長度 (cm)，相容未含 vert_len 之舊版 parsed JSON"""
    vl = bar.get("vert_len")
    if isinstance(vl, (int, float)) and vl > 0:
        return int(vl)
    def _to_int(v: Any) -> int:
        if isinstance(v, (int, float)):
            return int(v)
        m = re.search(r"(\d+)", str(v or ""))
        return int(m.group(1)) if m else 0
    a_v = _to_int(bar.get("a_len"))
    b_v = _to_int(bar.get("b_len"))
    if max(a_v, b_v) > 0:
        return max(a_v, b_v)
    return _to_int(bar.get("total_len"))


def _prepare_prev_floors(
    prev_shop_entries: list[tuple[str, str, Path, list[dict[str, Any]]]],
    target_floor: str,
    prev_floor: str = "",
    prev2_floor: str = "",
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """
    將一或多份前層施工圖解析資料依樓層差距 Δ (>=1) 分組整理：
    回傳 (prev_floors_ordered, prev_pdf_meta_list, floor_warnings)
    """
    tgt_norm = parse_col_struct_dxf.norm_floor(target_floor)
    groups: dict[int, dict[str, Any]] = {}
    pdf_meta: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []

    for floor_override, default_bldg, pdf_path, parsed_cols in prev_shop_entries:
        if not parsed_cols:
            warnings.append({
                "scope": "prev_shop_pdf",
                "file": pdf_path.name,
                "message": f"前層施工圖 {pdf_path.name} 未解析出任何柱資料，已略過。",
            })
            continue

        # 依單頁內樓層或覆寫標籤逐頁分派
        file_floors_used: set[str] = set()
        file_deltas: set[int] = set()
        skipped_fls: set[str] = set()

        for col in parsed_cols:
            raw_fl = floor_override or col.get("pdf_floor") or ""
            fl_norm = parse_col_struct_dxf.norm_floor(raw_fl)
            delta = parse_col_struct_dxf.compute_floor_delta(fl_norm, tgt_norm, prev_floor, prev2_floor)
            if delta is None or delta <= 0:
                skipped_fls.add(fl_norm or "未知")
                continue

            if fl_norm.startswith("-"):
                # 若使用者以相對標籤 '-1' / '-2' 指定，顯示名稱退回推算樓層或 PDF 樓層
                disp_fl = parse_col_struct_dxf.norm_floor(col.get("pdf_floor") or (prev_floor if delta == 1 else (prev2_floor if delta == 2 else fl_norm)))
            else:
                disp_fl = fl_norm

            grp = groups.setdefault(delta, {
                "delta": delta,
                "floor": disp_fl,
                "floors_seen": [],
                "cols": [],
                "by_id": {},
                "by_bldg_id": {},
                "std_h": 320,
            })
            if disp_fl and disp_fl not in grp["floors_seen"]:
                grp["floors_seen"].append(disp_fl)
            grp["cols"].append(col)
            cid = col["col_id"]
            bldg = col.get("building") or default_bldg or ""
            grp["by_id"][cid] = col
            if bldg:
                grp["by_bldg_id"][(bldg, cid)] = col

            file_floors_used.add(disp_fl)
            file_deltas.add(delta)

        if skipped_fls:
            warnings.append({
                "scope": "prev_shop_pdf",
                "file": pdf_path.name,
                "message": (
                    f"前層施工圖 {pdf_path.name} 偵測樓層為 {'、'.join(sorted(skipped_fls))}，"
                    f"非目標樓層 {tgt_norm} 之以下樓層，已略過續接計算。"
                ),
            })

        pdf_meta.append({
            "name": pdf_path.name,
            "floors": sorted(file_floors_used),
            "deltas": sorted(file_deltas),
            "pages": len(parsed_cols),
            "active": bool(file_deltas),
        })

    ordered = sorted(groups.values(), key=lambda g: g["delta"])
    for g in ordered:
        fh_counts = Counter(c.get("floor_h") for c in g["cols"] if c.get("floor_h"))
        g["std_h"] = fh_counts.most_common(1)[0][0] if fh_counts else 320
        if g["floors_seen"]:
            g["floor"] = g["floors_seen"][0]

    return ordered, pdf_meta, warnings


def calc_carryover_bars_for_col(
    cid: str,
    bldg: str,
    target_col: dict[str, Any],
    target_std_h: int,
    prev_floors_ordered: list[dict[str, Any]],
) -> dict[str, Any]:
    """
    計算前一層（Δ=1）、前兩層（Δ=2）或更早層施工單中延伸進入目標樓層之柱主筋：
    門檻公式：T_Δ = sum(H_0 .. H_{Δ-1}) + 0.5 * H_Δ
    只要前層單支主筋垂直長度 vert_len >= T_Δ，即計入目標樓層主筋。
    """
    by_delta = {g["delta"]: g for g in prev_floors_ordered}
    carryover_bd: dict[str, int] = {}
    carryover_by_floor: dict[str, int] = {}
    details: list[dict[str, Any]] = []
    missing_floors: list[str] = []

    for g in prev_floors_ordered:
        delta = g["delta"]
        fl = g["floor"]
        src_col = g["by_bldg_id"].get((bldg, cid)) or g["by_id"].get(cid)
        if not src_col:
            missing_floors.append(fl)
            continue

        heights: list[int] = []
        # H_0：前層起算層樓高
        heights.append(int(src_col.get("floor_h") or g.get("std_h") or target_std_h))
        # H_1 .. H_{Δ-1}：中間經過層樓高
        for step in range(1, delta):
            mid_delta = delta - step
            mid_g = by_delta.get(mid_delta)
            mid_h = None
            if mid_g:
                mid_col = mid_g["by_bldg_id"].get((bldg, cid)) or mid_g["by_id"].get(cid)
                if mid_col and mid_col.get("floor_h"):
                    mid_h = int(mid_col["floor_h"])
                elif mid_g.get("std_h"):
                    mid_h = int(mid_g["std_h"])
            if not mid_h and step == 1 and src_col.get("next_floor_h"):
                mid_h = int(src_col["next_floor_h"])
            heights.append(mid_h or int(target_std_h))
        # H_Δ：目標層樓高
        heights.append(int(target_col.get("floor_h") or target_std_h))

        threshold = sum(heights[:delta]) + 0.5 * heights[delta]

        for bar in src_col.get("main_bars", []):
            qty = int(bar.get("qty") or 0)
            sz = str(bar.get("size") or "").strip()
            v_len = _bar_vertical_len(bar)
            if qty > 0 and sz and v_len >= threshold:
                carryover_bd[sz] = carryover_bd.get(sz, 0) + qty
                carryover_by_floor[fl] = carryover_by_floor.get(fl, 0) + qty
                details.append({
                    "floor": fl,
                    "delta": delta,
                    "size": sz,
                    "len": v_len,
                    "qty": qty,
                    "threshold": int(round(threshold)),
                })

    carryover_qty = sum(carryover_bd.values())
    if carryover_by_floor:
        summary_str = " + ".join(f"{fl}續接{q}支" for fl, q in carryover_by_floor.items())
    else:
        summary_str = "無"

    return {
        "carryover_qty": carryover_qty,
        "carryover_breakdown": carryover_bd,
        "carryover_by_floor": carryover_by_floor,
        "carryover_details": details,
        "carryover_summary": summary_str,
        "missing_in_prev_floors": missing_floors,
    }


def ensure_dxf(src_path: Path, dxf_dir: Path, accore: str | None = None) -> Path:
    """若輸入為 .dwg 則自動透過 dwg_to_dxf 轉存於 dxf_dir；若已為 .dxf 則直接回傳"""
    if not src_path.exists():
        raise FileNotFoundError(f"找不到結構圖檔案：{src_path}")
    if src_path.suffix.lower() == ".dxf":
        return src_path
    if src_path.suffix.lower() != ".dwg":
        raise ValueError(f"不支援的結構圖格式（僅支援 .dwg / .dxf）：{src_path}")
    ok_dxfs, fails = dwg_to_dxf.batch_convert(
        inputs=[src_path],
        output_dir=dxf_dir,
        workers=1,
        skip_existing=True,
        accore_path=accore,
    )
    if fails or not ok_dxfs:
        raise RuntimeError(f"DWG 轉 DXF 失敗：{src_path.name} -> {fails}")
    return ok_dxfs[0]


def classify_shop_straight_ties(shop_col: dict[str, Any]) -> dict[str, Any]:
    sw = shop_col.get("width") or 0
    sd = shop_col.get("depth") or 0
    ties = shop_col.get("straight_ties", [])
    horiz_ranks = vert_ranks = 0
    detail_items = []
    for t in ties:
        ln = t.get("length") or 0
        rk = t.get("ranks") or 0
        sz = t.get("size") or ""
        ly = t.get("layers") or 0
        if sw != sd:
            if abs(ln - (sw - 9)) <= abs(ln - (sd - 9)):
                direction = "橫向(水平)"
                horiz_ranks += rk
            else:
                direction = "縱向(垂直)"
                vert_ranks += rk
        else:
            direction = "等邊方向"
            horiz_ranks += rk
        detail_items.append({"size": sz, "length": ln, "ranks": rk, "layers": ly, "dir": direction})
    return {
        "horiz_ranks": horiz_ranks,
        "vert_ranks": vert_ranks,
        "total_ranks": horiz_ranks + vert_ranks,
        "items": detail_items,
    }


def make_issue(
    col_id: str, building: str, page: int | None, severity: str, category: str,
    shop_val: str, struct_val: str, detail: str, action: str,
) -> dict[str, Any]:
    return {
        "col_id": col_id, "building": building, "page": page,
        "severity": severity, "category": category,
        "shop_val": shop_val, "struct_val": struct_val,
        "detail": detail, "action": action,
    }


def run_cross_check(
    project: str,
    floor: str,
    prev_floor: str,
    next_floor: str,
    shop_list: list[dict[str, Any]],
    struct_cols: dict[str, dict[str, Any]],
    s1a_plan: dict[str, Any],
    cover_deduct: int = 10,
    std_floor_h: int | None = None,
    shop_pdf_names: list[str] | None = None,
    prev_shop_groups: list[dict[str, Any]] | None = None,
    prev_pdf_meta: list[dict[str, Any]] | None = None,
    floor_warnings: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    shop_by_id: dict[str, dict[str, Any]] = {c["col_id"]: c for c in shop_list}
    prev_groups = prev_shop_groups or []
    has_prev_pdfs = bool(prev_groups)
    floor_warnings_all: list[dict[str, Any]] = list(floor_warnings or [])

    # 檢查目標樓層施工圖 PDF 內頁標示樓層是否與參數相符
    tgt_norm = parse_col_struct_dxf.norm_floor(floor)
    mismatched_target_pages: dict[str, set[str]] = {}
    for c in shop_list:
        pf = parse_col_struct_dxf.norm_floor(c.get("pdf_floor") or "")
        if pf and tgt_norm and pf != tgt_norm:
            src = c.get("source_pdf") or "施工圖"
            mismatched_target_pages.setdefault(src, set()).add(pf)
    for src, fls in mismatched_target_pages.items():
        floor_warnings_all.append({
            "scope": "shop_pdf",
            "file": src,
            "message": f"本層施工圖 {src} 內頁標示樓層為 {'、'.join(sorted(fls))}，與設定目標樓層 {tgt_norm} 不符，請確認！",
        })

    # 自動偵測本層標準樓高眾數（供識別降版／挑高例外柱）
    if std_floor_h is None:
        fh_counts = Counter(c.get("floor_h") for c in shop_list if c.get("floor_h"))
        std_floor_h = fh_counts.most_common(1)[0][0] if fh_counts else 320

    # --- 項目 1：平面漏／多柱檢查 ---
    has_plan = bool(s1a_plan and (s1a_plan.get("plan_unique_ids") or s1a_plan.get("schedule_table_ids")))
    s1a_plan_set = set(s1a_plan.get("plan_unique_ids", [])) if has_plan else set()
    s1a_tbl_set = set(s1a_plan.get("schedule_table_ids", [])) if has_plan else set()
    s3a_set = set(struct_cols.keys())
    shop_set = set(shop_by_id.keys())

    all_ids = sorted(s1a_plan_set | s1a_tbl_set | s3a_set | shop_set)
    plan_audit_rows = []
    issues: list[dict[str, Any]] = []

    for cid in all_ids:
        in_plan = cid in s1a_plan_set
        in_tbl = cid in s1a_tbl_set
        in_s3a = cid in s3a_set
        in_shop = cid in shop_set
        bldg = (
            shop_by_id[cid]["building"] if in_shop
            else (struct_cols[cid]["building"] if in_s3a else ("A棟" if cid.startswith("C1") else "B棟"))
        )
        struct_present = (in_plan or in_s3a) if has_plan else in_s3a
        if struct_present and in_shop and (not has_plan or (in_plan and in_s3a)):
            status = "正常（全數相符）"
        elif struct_present and not in_shop:
            status = "異常（施工圖漏畫此柱）"
            issues.append(make_issue(
                cid, bldg, None, "高", f"{floor}平面漏柱",
                "施工圖無此柱", "結構圖 S1A / S3A 存在",
                f"結構圖 {floor} 含有柱 {cid}，但施工圖 PDF 查無此柱料單。",
                f"請檢料廠商補繪 {floor} 柱 {cid} 施工圖與料單。"
            ))
        elif in_shop and not struct_present:
            status = "異常（施工圖多出柱位）"
            issues.append(make_issue(
                cid, bldg, shop_by_id[cid].get("page"), "高", f"{floor}平面多柱",
                f"施工圖 p.{shop_by_id[cid].get('page')}", "結構圖無此柱",
                f"施工圖出現柱 {cid}，但結構圖 {floor} 查無此柱。",
                f"請與檢料廠商確認是否柱編號誤植或誤多繪製。"
            ))
        else:
            status = "需確認（S1A與S3A不一致）"
        plan_audit_rows.append({
            "col_id": cid, "building": bldg,
            "in_s1a_plan": in_plan, "in_s1a_table": in_tbl,
            "in_s3a": in_s3a, "in_shop": in_shop,
            "shop_page": shop_by_id[cid]["page"] if in_shop else None,
            "status": status,
        })

    # --- 逐柱執行項目 2 ~ 7 ---
    col_records: list[dict[str, Any]] = []

    for cid in sorted(shop_by_id.keys()):
        sc = shop_by_id[cid]
        st_wrap = struct_cols.get(cid)
        bldg = sc["building"]
        page = sc["page"]
        col_issues: list[dict[str, Any]] = []
        if not st_wrap:
            continue

        f_prev = st_wrap["floors"].get(prev_floor, {}) if prev_floor else {}
        f_cur = st_wrap["floors"].get(floor, {})
        f_next = st_wrap["floors"].get(next_floor, {}) if next_floor else {}

        # ===== 項目 2：柱長寬斷面 =====
        sw, sd = sc.get("width"), sc.get("depth")
        tw, td = f_cur.get("width"), f_cur.get("depth")
        sec_status = "相符"
        is_transposed = False
        if sw == tw and sd == td:
            sec_status = "相符"
        elif sw == td and sd == tw:
            sec_status = "方向對調（寬深轉置）"
            is_transposed = True
            col_issues.append(make_issue(
                cid, bldg, page, "中", "柱斷面方向對調（橫柱標示）",
                f"{sw}x{sd}", f"{tw}x{td}",
                f"結構圖 {cid} 為 {tw}x{td}，但施工圖斷面標示旋轉為 {sw}x{sd}。",
                f"請檢料廠商修正 {cid} 斷面標示為 {tw}x{td} 或加註方向基準。"
            ))
        else:
            sec_status = "不符"
            col_issues.append(make_issue(
                cid, bldg, page, "高", "柱斷面尺寸不符",
                f"{sw}x{sd}", f"{tw}x{td}",
                f"施工圖斷面 {sw}x{sd} 與結構圖 {floor} 斷面 {tw}x{td} 不符。",
                f"請檢料廠商將 {cid} 斷面修正為 {tw}x{td} 並同步修正外箍與繫筋。"
            ))

        # ===== 項目 3：主筋號數、支數、跨層續接加總與實繪顆數 =====
        hdr_rb_sz = sc.get("hdr_rebar_size", "")
        hdr_rb_qty = sc.get("hdr_rebar_qty")
        cur_bd: dict[str, int] = {}
        for mb in sc.get("main_bars", []):
            msz = str(mb.get("size") or "").strip()
            mqty = int(mb.get("qty") or 0)
            if msz and mqty > 0:
                cur_bd[msz] = cur_bd.get(msz, 0) + mqty
        cur_qty = sum(cur_bd.values())
        shop_rb_sizes = sc.get("main_sizes", [])
        st_rb_sz = f_cur.get("rebar_size", "")
        st_rb_qty = f_cur.get("rebar_qty")
        st_dots = f_cur.get("drawn_rebar_dots")
        f_cur_bd: dict[str, int] = f_cur.get("rebar_breakdown", {})

        co_info = calc_carryover_bars_for_col(cid, bldg, sc, std_floor_h, prev_groups) if has_prev_pdfs else {
            "carryover_qty": 0,
            "carryover_breakdown": {},
            "carryover_by_floor": {},
            "carryover_details": [],
            "carryover_summary": "無",
            "missing_in_prev_floors": [],
        }
        co_qty = co_info["carryover_qty"]
        co_bd = co_info["carryover_breakdown"]

        eff_bd: dict[str, int] = dict(cur_bd)
        for sz_k, q_v in co_bd.items():
            eff_bd[sz_k] = eff_bd.get(sz_k, 0) + q_v
        eff_qty = cur_qty + co_qty
        eff_sizes = sorted(eff_bd.keys(), key=lambda s: -int(s[1:]) if s.startswith("#") and s[1:].isdigit() else 0)

        co_detail_txt = "；".join(
            f"{d['floor']} {d['size']} L={d['len']}×{d['qty']}支(門檻≥{d['threshold']})"
            for d in co_info["carryover_details"]
        )
        miss_prev_txt = (
            f"（提醒：{'、'.join(co_info['missing_in_prev_floors'])} 施工圖查無 {cid}）"
            if co_info["missing_in_prev_floors"] else ""
        )

        rebar_status = "相符"
        if st_rb_sz and "+" not in st_rb_sz and (hdr_rb_sz != st_rb_sz or any(s != st_rb_sz for s in (eff_sizes or shop_rb_sizes))):
            rebar_status = "號數不符"
            col_issues.append(make_issue(
                cid, bldg, page, "高", "主筋號數不符",
                f"表頭 {hdr_rb_sz} / 本層 {','.join(shop_rb_sizes)}" + (f" / 前層續接 {','.join(sorted(co_bd.keys()))}" if co_bd else ""),
                st_rb_sz,
                f"施工圖主筋號數與結構圖 {floor} ({st_rb_sz}) 不符。",
                f"請檢料廠商將 {cid} 主筋號數修正為 {st_rb_sz}。"
            ))

        if has_prev_pdfs:
            # 情境 1：已載入前一層／前兩層施工單，執行跨層續接加總嚴格核對
            if hdr_rb_qty != st_rb_qty or eff_qty != st_rb_qty:
                rebar_status = "支數不符（含前層續接）"
                shop_desc = f"表頭 {hdr_rb_qty} 支 / 本層 {cur_qty} + {co_info['carryover_summary']} = {eff_qty} 支"
                col_issues.append(make_issue(
                    cid, bldg, page, "高", "主筋支數不符（含前層續接）",
                    shop_desc,
                    f"{st_rb_qty} 支（實繪 {st_dots} 顆）",
                    (
                        f"施工圖跨層續接加總為 {eff_qty} 支（本層 {cur_qty} 支 + 前層續接 {co_qty} 支），"
                        f"與結構圖 {floor} ({st_rb_qty} 支) 不符。{miss_prev_txt}"
                        + (f" 前層續接明細：{co_detail_txt}。" if co_detail_txt else " 本柱於前層未檢出延伸至此層之主筋。")
                    ),
                    f"請檢料廠商核對 {cid} 之本層與前層主筋支數／長度，使續接總支數等於 {st_rb_qty} 支。"
                ))
            elif f_cur_bd and eff_bd != f_cur_bd:
                rebar_status = "異徑配比不符（含前層續接）"
                eff_bd_str = " + ".join(f"{eff_bd[k]}-{k}" for k in eff_sizes)
                col_issues.append(make_issue(
                    cid, bldg, page, "高", "主筋異徑配比不符（含前層續接）",
                    f"本層+前層 = {eff_bd_str}",
                    f"{f_cur.get('rebar_raw', '')}（實繪 {st_dots} 顆）",
                    (
                        f"施工圖跨層續接各號數加總 ({eff_bd_str}) 與結構圖 {floor} ({f_cur.get('rebar_raw', '')}) 不符。"
                        + (f" 前層續接明細：{co_detail_txt}。" if co_detail_txt else "")
                    ),
                    f"請檢料廠商修正 {cid} 主筋各號數支數配比，使符合結構圖 {f_cur.get('rebar_raw', '')}。"
                ))
            elif co_qty > 0:
                rebar_status = f"相符（本層{cur_qty}+前層{co_qty}=共{eff_qty}）"
            else:
                rebar_status = "相符"
        else:
            # 情境 2／3：未載入前層施工單
            if hdr_rb_qty == st_rb_qty and cur_qty == st_rb_qty:
                # 起底層／單層完整配料（100% 向後相容）
                rebar_status = "相符"
            elif hdr_rb_qty == st_rb_qty and st_rb_qty is not None and 0 < cur_qty < st_rb_qty:
                need_co = st_rb_qty - cur_qty
                rebar_status = f"跨層續接待核（本層{cur_qty}／缺前層{need_co}）"
                col_issues.append(make_issue(
                    cid, bldg, page, "中", "主筋跨層續接待核（未載入前層施工單）",
                    f"表頭 {hdr_rb_qty} 支 / 本層明細 {cur_qty} 支（尚差 {need_co} 支）",
                    f"{st_rb_qty} 支（實繪 {st_dots} 顆）",
                    (
                        f"本層施工圖表頭與結構圖均為 {st_rb_qty} 支，本層明細僅列 {cur_qty} 支，尚有 {need_co} 支應由下層"
                        f"（如 {prev_floor or '前一層'}）續接上來；因尚未上傳前層施工圖，無法自動加總驗證。"
                    ),
                    f"請補上傳前一層（{prev_floor or '前一層'}／前兩層）柱施工圖 PDF 重新執行跨層續接核對。"
                ))
            else:
                rebar_status = "支數不符"
                col_issues.append(make_issue(
                    cid, bldg, page, "高", "主筋支數不符",
                    f"表頭 {hdr_rb_qty} 支 / 明細加總 {cur_qty} 支",
                    f"{st_rb_qty} 支（實繪 {st_dots} 顆）",
                    f"施工圖主筋表頭或明細加總支數與結構圖 {floor} ({st_rb_qty} 支) 不符。",
                    f"請檢料廠商修正 {cid} 主筋總支數為 {st_rb_qty} 支。"
                ))

        sum_rb_qty = cur_qty

        # ===== 項目 4：外箍（-cover_deduct）與上層縮柱固定箍 =====
        exp_ow = (tw - cover_deduct) if tw else 0
        exp_oh = (td - cover_deduct) if td else 0
        outer_list = sc.get("outer_stirrups", [])
        outer_dim_str = ", ".join(f"{o['size']}({o['dim']})" for o in outer_list) if outer_list else "無"
        outer_status = "相符"
        if not outer_list:
            outer_status = "漏列外箍"
            col_issues.append(make_issue(
                cid, bldg, page, "高", "漏列外箍明細",
                "無外箍列", f"({exp_ow}x{exp_oh})",
                f"施工圖箍筋明細表未偵測到 {floor} 外箍項目。",
                f"請補列 {floor} 外箍 {exp_ow}x{exp_oh}。"
            ))
        else:
            o0 = outer_list[0]
            ow, oh = o0["w"], o0["h"]
            if ow == exp_ow and oh == exp_oh:
                outer_status = "相符"
            elif ow == exp_oh and oh == exp_ow:
                outer_status = "尺寸相符（短邊在前標示慣例）"
                col_issues.append(make_issue(
                    cid, bldg, page, "提示", "橫柱外箍標示順序（加工尺寸相符）",
                    f"{ow}x{oh}", f"{exp_ow}x{exp_oh}（柱 {tw}x{td} 各減{cover_deduct}cm）",
                    f"{cid} 為橫柱 {tw}x{td}（斷面繪製方向與結構圖一致），施工圖外箍依「短邊在前」慣例寫作 {ow}x{oh}，加工封閉矩形框與 {exp_ow}x{exp_oh} 為同一料件，無須改料。",
                    f"加工料件正確無須修改；現場綁紮依橫柱 {tw}x{td} 方向套入即可。"
                ))
            else:
                outer_status = "尺寸不符"
                col_issues.append(make_issue(
                    cid, bldg, page, "高", f"{floor}外箍尺寸不符（-{cover_deduct}cm規則）",
                    f"{ow}x{oh}", f"{exp_ow}x{exp_oh}（柱 {tw}x{td} 各減{cover_deduct}cm）",
                    f"施工圖外箍尺寸 {ow}x{oh} 不符合柱斷面 {tw}x{td} 各減 {cover_deduct}cm 規則。",
                    f"請檢料廠商將 {cid} {floor} 外箍修正為 {exp_ow}x{exp_oh}。"
                ))

        fnw, fnd = f_next.get("width"), f_next.get("depth")
        is_shrink_next = (fnw is not None and fnd is not None and (fnw != tw or fnd != td))
        exp_fix_w = (fnw - cover_deduct) if fnw else exp_ow
        exp_fix_h = (fnd - cover_deduct) if fnd else exp_oh
        fixed_list = sc.get("fixed_stirrups", [])
        fixed_layers_total = sum(fx.get("layers", 0) for fx in fixed_list)
        shrink_status = "無縮柱（正常）"

        if is_shrink_next:
            if not fixed_list:
                shrink_status = f"漏列{next_floor}縮柱固定箍"
                col_issues.append(make_issue(
                    cid, bldg, page, "高", f"漏列{next_floor}縮柱固定箍",
                    "無獨立縮柱固定箍", f"{next_floor}斷面 {fnw}x{fnd} → 固定箍應為 {exp_fix_w}x{exp_fix_h}",
                    f"{cid} 於 {next_floor} 縮柱（{tw}x{td} → {fnw}x{fnd}），施工圖未獨立配置縮柱固定箍。",
                    f"請檢料廠商補列 {cid} 之 {next_floor} 縮柱固定箍 {exp_fix_w}x{exp_fix_h}。"
                ))
            else:
                fx0 = fixed_list[0]
                if (fx0["w"] == exp_fix_w and fx0["h"] == exp_fix_h) or (fx0["w"] == exp_fix_h and fx0["h"] == exp_fix_w):
                    shrink_status = f"縮柱相符（{tw}x{td}→{fnw}x{fnd}，固定箍 {fx0['dim']}×{fx0['layers']}層）"
                else:
                    shrink_status = f"{next_floor}縮柱固定箍尺寸不符"
                    col_issues.append(make_issue(
                        cid, bldg, page, "高", f"{next_floor}縮柱固定箍尺寸不符",
                        fx0["dim"], f"{exp_fix_w}x{exp_fix_h}（{next_floor}斷面 {fnw}x{fnd} 各減{cover_deduct}cm）",
                        f"{cid} 於 {next_floor} 縮柱為 {fnw}x{fnd}，固定箍應為 {exp_fix_w}x{exp_fix_h}，施工圖配為 {fx0['dim']}。",
                        f"請檢料廠商將 {cid} 固定箍修正為 {exp_fix_w}x{exp_fix_h}。"
                    ))
        elif fixed_list:
            fx0 = fixed_list[0]
            if not ((fx0["w"] == exp_ow and fx0["h"] == exp_oh) or (fx0["w"] == exp_oh and fx0["h"] == exp_ow)):
                shrink_status = "無縮柱誤配異尺寸固定箍"
                col_issues.append(make_issue(
                    cid, bldg, page, "高", "無縮柱誤配異尺寸固定箍",
                    fx0["dim"], f"{next_floor}無縮柱，固定箍應為 {exp_ow}x{exp_oh}",
                    f"{cid} 於 {next_floor} 無縮柱（仍為 {fnw}x{fnd}），但施工圖誤配異尺寸固定箍 {fx0['dim']}。",
                    f"請檢料廠商修正 {cid} 固定箍尺寸為 {exp_ow}x{exp_oh}。"
                ))

        # ===== 項目 5：耐震圍束區 Lo 公式與三段箍筋間距／總層數驗算 =====
        st_j = f_cur.get("stirrup_joint", "")
        st_c = f_cur.get("stirrup_confine", "")
        st_m = f_cur.get("stirrup_mid", "")
        st_j_sz, st_j_sp = parse_stirrup_spec(st_j)
        st_c_sz, st_c_sp = parse_stirrup_spec(st_c)
        st_m_sz, st_m_sp = parse_stirrup_spec(st_m)

        elev_segs = sc.get("elev_segments", [])
        sh_j = elev_segs[0]["spec"] if len(elev_segs) >= 1 else ""
        sh_c1 = elev_segs[1]["spec"] if len(elev_segs) >= 2 else ""
        sh_m = elev_segs[2]["spec"] if len(elev_segs) >= 3 else ""
        sh_c2 = elev_segs[3]["spec"] if len(elev_segs) >= 4 else ""

        sh_j_cnt = elev_segs[0]["count"] if len(elev_segs) >= 1 and elev_segs[0]["count"] else 0
        sh_c1_cnt = elev_segs[1]["count"] if len(elev_segs) >= 2 and elev_segs[1]["count"] else 0
        sh_m_cnt = elev_segs[2]["count"] if len(elev_segs) >= 3 and elev_segs[2]["count"] else 0
        sh_c2_cnt = elev_segs[3]["count"] if len(elev_segs) >= 4 and elev_segs[3]["count"] else 0
        seg_sum = sh_j_cnt + sh_c1_cnt + sh_m_cnt + sh_c2_cnt

        floor_h = sc.get("floor_h") or std_floor_h
        joint_h = sc.get("joint_h") or 75
        shop_confine_h = sc.get("confine_h") or 85
        hn_cm = max(0, floor_h - joint_h)

        # 核心結構耐震規範公式：Lo = max(柱長邊, Hn/6, 45 cm)
        long_side = max(tw or 0, td or 0)
        lo_cm = int(math.ceil(max(long_side, hn_cm / 6.0, 45.0)))
        real_mid_h = max(0, hn_cm - 2 * lo_cm)
        mid_sp_ref = st_m_sp or 15
        is_full_confined = (real_mid_h < mid_sp_ref)

        # 依 Lo 推算理論「中段應採規格」與理論中段顆數
        eff_mid_spec = st_c if is_full_confined else st_m
        sh_m_sz, sh_m_sp = parse_stirrup_spec(sh_m)

        # 計算每 1 層完整柱箍重量（kg）
        def _parse_len_cm(val: Any) -> float:
            m_n = re.search(r"(\d+(?:\.\d+)?)", str(val or ""))
            return float(m_n.group(1)) if m_n else 0.0

        unit_wt = REBAR_UNIT_WT.get(st_j_sz, 0.994)
        per_layer_len_cm = (
            sum(_parse_len_cm(o.get("total_len")) * (o.get("ranks") or 1) for o in outer_list)
            + sum(_parse_len_cm(t.get("total_len")) * (t.get("ranks") or 1) for t in sc.get("straight_ties", []))
            + sum(_parse_len_cm(d.get("total_len")) * (d.get("ranks") or 1) for d in sc.get("diag_ties", []))
        )
        per_layer_wt_kg = round((per_layer_len_cm / 100.0) * unit_wt, 2)

        # 檢查箍筋號數
        all_shop_stir_sizes = set()
        for o in outer_list:
            all_shop_stir_sizes.add(o["size"])
        for t in sc.get("straight_ties", []):
            all_shop_stir_sizes.add(t["size"])
        for d in sc.get("diag_ties", []):
            all_shop_stir_sizes.add(d["size"])
        for fx in fixed_list:
            all_shop_stir_sizes.add(fx["size"])
        for seg in elev_segs:
            sz, _ = parse_stirrup_spec(seg["spec"])
            if sz:
                all_shop_stir_sizes.add(sz)

        stir_spec_status = "相符"
        over_layers = 0
        over_weight_kg = 0.0

        if st_j_sz and any(s != st_j_sz for s in all_shop_stir_sizes if s):
            stir_spec_status = "箍筋號數不符"
            col_issues.append(make_issue(
                cid, bldg, page, "高", "箍筋號數不符",
                ",".join(sorted(all_shop_stir_sizes)), st_j_sz,
                f"施工圖箍筋／繫筋號數 ({','.join(sorted(all_shop_stir_sizes))}) 與結構圖 ({st_j_sz}) 不符。",
                f"請將 {cid} 箍筋與繫筋號數全面修正為 {st_j_sz}。"
            ))

        if (st_j and sh_j != st_j) or (st_c and (sh_c1 != st_c or sh_c2 != st_c)):
            stir_spec_status = "接頭或圍束區間距不符"
            col_issues.append(make_issue(
                cid, bldg, page, "高", "接頭／圍束區箍筋間距不符",
                f"接頭 {sh_j} / 圍束 {sh_c1},{sh_c2}", f"接頭 {st_j} / 圍束 {st_c}",
                f"施工圖梁柱接頭或柱圍束區箍筋間距與結構圖不符。",
                f"請依結構圖修正 {cid} 接頭為 {st_j}、圍束區為 {st_c}。"
            ))

        if is_full_confined:
            # 情境 A：依法 Lo 應全柱圍束（應配 st_c 如 #4@10）
            if sh_m == st_c:
                if stir_spec_status == "相符":
                    stir_spec_status = f"相符（依Lo={lo_cm}cm全柱圍束{st_c}）"
            elif sh_m_sp and st_c_sp and sh_m_sp > st_c_sp:
                stir_spec_status = f"圍束區長度不足（違反Lo={lo_cm}cm規定）"
                col_issues.append(make_issue(
                    cid, bldg, page, "高", "圍束區長度不足（違反Lo耐震規定）",
                    f"中段 {sh_m}（表標圍束區長 {shop_confine_h}cm）",
                    f"Lo=max({long_side}, Hn/6, 45)={lo_cm}cm → 2Lo={2*lo_cm}cm 覆蓋淨高Hn={hn_cm}cm，全柱應配 {st_c}",
                    f"依結構標準圖附註 Lo={lo_cm}cm，上下圍束區總長 {2*lo_cm}cm 已覆蓋柱淨高 {hn_cm}cm（實際中央區僅 {real_mid_h}cm），法定全柱須配圍束箍筋 {st_c}，不可放寬為 {sh_m}！",
                    f"請檢料廠商將 {cid} 全柱淨高箍筋修正為 {st_c} 以符合耐震圍束區 Lo 規範。"
                ))
        else:
            # 情境 B：確實存在非圍束中央區（real_mid_h >= st_m_sp，如挑高 1F）
            if shop_confine_h < lo_cm and sh_m != st_c:
                stir_spec_status = f"圍束區長度不足（{shop_confine_h}cm < Lo={lo_cm}cm）"
                col_issues.append(make_issue(
                    cid, bldg, page, "高", "圍束區長度不足（小於法定Lo）",
                    f"圍束區長 {shop_confine_h}cm；中央區 {sh_m}",
                    f"上下圍束區各須 ≥ Lo={lo_cm}cm（{st_c}），其餘中央區 {real_mid_h}cm 配 {st_m}",
                    f"本柱淨高 Hn={hn_cm}cm，法定圍束長 Lo={lo_cm}cm，施工圖僅加密 {shop_confine_h}cm 後即放寬為 {sh_m}，不足 {lo_cm - shop_confine_h}cm。",
                    f"請檢料廠商將 {cid} 上下圍束區各延長至 {lo_cm}cm（配 {st_c}）並重算箍筋層數。"
                ))
            elif sh_m != st_m:
                if sh_m_sp and st_m_sp and sh_m_sp > st_m_sp:
                    stir_spec_status = f"中央區間距過大（{sh_m} > {st_m}）"
                    col_issues.append(make_issue(
                        cid, bldg, page, "高", "柱中央區箍筋間距過大",
                        f"中央區 {sh_m}", f"中央區應為 {st_m}",
                        f"施工圖中央區間距 {sh_m} 寬於結構圖規定 {st_m}，箍筋不足。",
                        f"請檢料廠商將 {cid} 中央區箍筋修正為 {st_m}。"
                    ))
                elif sh_m_sp and st_m_sp and sh_m_sp < st_m_sp:
                    theo_mid = max(1, real_mid_h // st_m_sp)
                    shop_mid_equiv = max(1, real_mid_h // sh_m_sp)
                    over_layers = max(0, shop_mid_equiv - theo_mid)
                    over_weight_kg = round(over_layers * per_layer_wt_kg, 1)
                    stir_spec_status = f"中央區超加密（{sh_m} vs 結構 {st_m}）"
                    col_issues.append(make_issue(
                        cid, bldg, page, "中", "挑高層中央區箍筋過度加密（請確認是否剪力牆邊柱）",
                        f"全柱 {sh_m}（實際中央區 {real_mid_h}cm）",
                        f"Lo={lo_cm}cm 外之中央區 {real_mid_h}cm 結構圖為 {st_m}",
                        f"本柱實際非圍束中央區長 {real_mid_h}cm，施工圖採 {sh_m} 較結構圖 {st_m} 多計約 {over_layers} 層（約 {over_weight_kg:.1f} kg）。若非剪力牆兩側／下層柱（依附註全柱圍束），建議調整回 {st_m}。",
                        f"請確認 {cid} 是否為剪力牆邊柱；若非，請將中央區 {real_mid_h}cm 改為 {st_m}。"
                    ))

        # 檢查明細表層數自洽性
        outer_layers = outer_list[0]["layers"] if outer_list else 0
        reported_total = sc.get("total_stirrup_reported") or 0
        fixed_note_qty = sc.get("fixed_note_qty") or 0
        layer_msgs = []
        if fixed_layers_total > 0:
            if outer_layers != seg_sum:
                layer_msgs.append(f"外箍層數 {outer_layers} ≠ 四段加總 {seg_sum}")
            if reported_total and reported_total != outer_layers + fixed_layers_total:
                layer_msgs.append(f"合計箍筋數 {reported_total} ≠ 外箍 {outer_layers} + 縮柱固定箍 {fixed_layers_total}")
        else:
            if reported_total and reported_total != outer_layers:
                layer_msgs.append(f"合計箍筋數 {reported_total} ≠ 外箍層數 {outer_layers}")
            if abs(outer_layers - (seg_sum + fixed_note_qty)) > 1:
                layer_msgs.append(f"外箍層數 {outer_layers} ≠ 四段加總 {seg_sum} + 固定箍 {fixed_note_qty}")
        for t in sc.get("straight_ties", []):
            if t["layers"] != seg_sum:
                layer_msgs.append(f"直/橫繫筋({t['length']})層數 {t['layers']} ≠ 四段加總 {seg_sum}")
        for d in sc.get("diag_ties", []):
            if d["layers"] != seg_sum:
                layer_msgs.append(f"斜向拉筋({d['length']})層數 {d['layers']} ≠ 四段加總 {seg_sum}")
        if layer_msgs:
            col_issues.append(make_issue(
                cid, bldg, page, "中", "箍筋／繫筋層數表內加總異常",
                f"外箍 {outer_layers} / 四段 {seg_sum} / 合計 {reported_total}",
                "各段加總＋固定箍應與明細層數一致",
                "；".join(layer_msgs),
                f"請檢料廠商複核 {cid} 立面四段顆數與箍筋／繫筋層數。"
            ))

        # 樓高異常（降版區／連通區）提示
        is_abnormal_fh = (floor_h != std_floor_h)
        if is_abnormal_fh:
            col_issues.append(make_issue(
                cid, bldg, page, "提示", "本層樓高異常／降版區覆核",
                f"本層樓高={floor_h}cm（Hn={hn_cm}cm，合計{reported_total}個）",
                f"本層標準樓高眾數={std_floor_h}cm",
                f"{cid} 本層樓高標示為 {floor_h}cm（與其餘柱 {std_floor_h}cm 差 {floor_h - std_floor_h:+d}cm）。請現場與建築／結構高程圖確認該柱實際樓高。",
                f"請現場工程師覆核 {cid} 柱底／柱頂高程，確認樓高 {floor_h}cm 與主筋長度無誤。"
            ))

        # ===== 項目 6：繫筋數量與配置型式（不檢核個別長度）=====
        shop_tie_cls = classify_shop_straight_ties(sc)
        st_horiz = f_cur.get("geom_horiz_ties", 0)
        st_vert = f_cur.get("geom_vert_ties", 0)
        st_diag = f_cur.get("geom_diag_ties", 0)
        st_outer = f_cur.get("geom_outer_hoop", 0)

        sh_horiz = shop_tie_cls["horiz_ranks"]
        sh_vert = shop_tie_cls["vert_ranks"]
        sh_diag = sum(d.get("ranks", 1) for d in sc.get("diag_ties", []))

        straight_match = (sh_horiz == st_vert and sh_vert == st_horiz) if is_transposed else (sh_horiz == st_horiz and sh_vert == st_vert)
        diag_match = (sh_diag == st_diag)
        tie_status = "相符"

        if not straight_match:
            tie_status = "直／橫繫筋排數不符"
            col_issues.append(make_issue(
                cid, bldg, page, "高", "直／橫繫筋排數不符",
                f"橫向 {sh_horiz} 排 ＋ 縱向 {sh_vert} 排",
                f"橫向 {st_horiz} 排 ＋ 縱向 {st_vert} 排",
                f"施工圖 {cid} 之直／橫繫筋排數與結構圖 S3A {floor} 斷面實繪排數不符。",
                f"請檢料廠商依結構圖修正 {cid} 橫向 {st_horiz} 排、縱向 {st_vert} 排繫筋。"
            ))
        if not diag_match:
            tie_status = "斜向拉筋支數不符" if tie_status == "相符" else f"{tie_status}且斜向拉筋支數不符"
            col_issues.append(make_issue(
                cid, bldg, page, "高", "斜向拉筋支數不符",
                f"{sh_diag} 支", f"{st_diag} 支",
                f"施工圖 {cid} 斜向拉筋為 {sh_diag} 支，與結構圖 {floor} 斷面 {st_diag} 支不符。",
                f"請檢料廠商依結構圖修正 {cid} 斜向拉筋支數為 {st_diag} 支。"
            ))

        # ===== 項目 7：跨層異徑續接母套筒 =====
        f_prev_bd: dict[str, int] = f_prev.get("rebar_breakdown", {})
        cur_sz_nums = [int(k[1:]) for k in f_cur_bd.keys() if k.startswith("#") and k[1:].isdigit()]
        cur_min_sz = min(cur_sz_nums) if cur_sz_nums else 8
        expected_mothers: dict[str, int] = {}
        for sz, qty in f_prev_bd.items():
            if sz.startswith("#") and sz[1:].isdigit() and int(sz[1:]) > cur_min_sz:
                exp_q = max(0, qty - max(f_cur_bd.get(sz, 0), co_bd.get(sz, 0)))
                if exp_q > 0:
                    expected_mothers[sz] = exp_q
        shop_mothers: dict[str, int] = sc.get("mother_couplers", {})
        coupler_status = "相符"
        if f_prev_bd and shop_mothers != expected_mothers:
            coupler_status = "異徑母套筒不符"
            col_issues.append(make_issue(
                cid, bldg, page, "高", f"{prev_floor}→{floor}異徑續接母套筒不符",
                str(shop_mothers) if shop_mothers else "無",
                f"{expected_mothers}（依 {prev_floor} 主筋 {f_prev.get('rebar_raw','')} → {floor} {f_cur.get('rebar_raw','')}）",
                f"結構圖 {prev_floor} 主筋為 {f_prev.get('rebar_raw','')}、{floor} 主筋為 {f_cur.get('rebar_raw','')}（前層貫穿扣除 {co_bd or '無'}），應配異徑母套筒 {expected_mothers}，施工圖為 {shop_mothers}。",
                f"請檢料廠商修正 {cid} 異徑續接母套筒規格與支數為 {expected_mothers}。"
            ))

        issues.extend(col_issues)
        hi_c = sum(1 for x in col_issues if x["severity"] == "高")
        md_c = sum(1 for x in col_issues if x["severity"] == "中")
        tp_c = sum(1 for x in col_issues if x["severity"] == "提示")
        if hi_c > 0:
            overall = f"異常（高{hi_c}" + (f"/中{md_c}" if md_c else "") + "）"
        elif md_c > 0:
            overall = f"需確認（中{md_c}）"
        elif tp_c > 0:
            overall = f"合格（含{tp_c}提示）"
        else:
            overall = "完全相符"

        shop_rebar_display = (
            f"{hdr_rb_qty}-{hdr_rb_sz}（本層{cur_qty}+前層{co_qty}=共{eff_qty}）"
            if (has_prev_pdfs or co_qty > 0)
            else f"{hdr_rb_qty}-{hdr_rb_sz}（加總{cur_qty}）"
        )
        col_records.append({
            "col_id": cid, "building": bldg, "page": page, "seq": sc.get("seq", ""),
            "is_src": bool(st_wrap.get("is_src")),
            "overall_status": overall, "high_cnt": hi_c, "med_cnt": md_c, "tip_cnt": tp_c,
            "shop_section": f"{sw}x{sd}", "struct_section": f"{tw}x{td}",
            "struct_next_section": f"{fnw}x{fnd}" if fnw else "",
            "section_status": sec_status,
            "shop_rebar": shop_rebar_display,
            "shop_rebar_current_qty": cur_qty,
            "shop_rebar_carryover_qty": co_qty,
            "shop_rebar_effective_qty": eff_qty,
            "shop_rebar_carryover_summary": co_info["carryover_summary"],
            "shop_rebar_carryover_details": co_info["carryover_details"],
            "struct_rebar": f"{st_rb_qty}-{st_rb_sz}（實繪{st_dots}）",
            "struct_prev_rebar": f_prev.get("rebar_raw", ""),
            "rebar_status": rebar_status,
            "shop_mothers": ", ".join(f"母{k[1:]}×{v}" for k, v in shop_mothers.items()) or "無",
            "coupler_status": coupler_status,
            "shop_outer": outer_dim_str, "expected_outer": f"{st_j_sz or '#4'}({exp_ow}x{exp_oh})",
            "outer_status": outer_status, "is_shrink_next": is_shrink_next, "shrink_status": shrink_status,
            "floor_h": floor_h, "joint_h": joint_h, "hn_cm": hn_cm,
            "lo_cm": lo_cm, "real_mid_h": real_mid_h, "is_full_confined": is_full_confined,
            "is_abnormal_floor_h": is_abnormal_fh,
            "shop_stir_3zone": f"{sh_j} / {sh_c1} / {sh_m}",
            "struct_stir_3zone": f"{st_j} / {st_c} / {st_m}",
            "stir_spec_status": stir_spec_status,
            "shop_elev_counts": f"{sh_j_cnt}+{sh_c1_cnt}+{sh_m_cnt}+{sh_c2_cnt}={seg_sum}",
            "shop_total_stirrups": reported_total,
            "over_layers": over_layers, "over_weight_kg": over_weight_kg,
            "recommended_total_stirrups": reported_total - over_layers,
            "shop_ties_summary": f"外1 / 橫{sh_horiz} / 縱{sh_vert} / 斜{sh_diag}",
            "struct_ties_summary": f"外{st_outer} / 橫{st_horiz} / 縱{st_vert} / 斜{st_diag}",
            "tie_status": tie_status,
            "shop_diag_lengths": [d["length"] for d in sc.get("diag_ties", [])],
            "shop_straight_detail": shop_tie_cls["items"],
            "shop_sec_png": sc.get("sec_png", ""),
            "shop_top_png": sc.get("top_png", ""),
            "struct_s3a_png": st_wrap.get("s3a_png", ""),
            "issues": col_issues,
        })

    sev_order = {"高": 0, "中": 1, "提示": 2}
    issues.sort(key=lambda x: (sev_order.get(x["severity"], 9), x["col_id"], x["category"]))

    summary = {
        "total_cols_checked": len(col_records),
        "clean_cols": sum(1 for r in col_records if r["high_cnt"] == 0 and r["med_cnt"] == 0),
        "error_cols": sum(1 for r in col_records if r["high_cnt"] > 0 or r["med_cnt"] > 0),
        "high_issues": sum(1 for x in issues if x["severity"] == "高"),
        "med_issues": sum(1 for x in issues if x["severity"] == "中"),
        "tip_issues": sum(1 for x in issues if x["severity"] == "提示"),
        "full_confined_cols": sum(1 for r in col_records if r["is_full_confined"]),
        "total_over_layers": sum(max(0, r["over_layers"]) for r in col_records),
        "total_over_weight_kg": round(sum(r["over_weight_kg"] for r in col_records), 1),
    }

    return {
        "meta": {
            "project": project, "floor": floor, "prev_floor": prev_floor, "next_floor": next_floor,
            "cover_deduct": cover_deduct, "std_floor_h": std_floor_h,
            "has_plan": has_plan, "shop_pdfs": shop_pdf_names or [],
            "prev_shop_pdfs": prev_pdf_meta or [],
        },
        "floor_warnings": floor_warnings_all,
        "summary": summary,
        "plan_audit": plan_audit_rows,
        "columns": col_records,
        "issues": issues,
    }


def generate_visual_check_sheets(records: list[dict[str, Any]], out_dir: Path, floor: str) -> list[Path]:
    """每 6 根柱產出 1 張『施工圖斷面 vs 結構圖 S3A 斷面』高清雙重視覺複檢拼圖"""
    out_dir.mkdir(parents=True, exist_ok=True)
    f_hdr = load_font(22, bold=True)
    f_sub = load_font(15)
    out_paths: list[Path] = []
    cell_w, cell_h = 980, 520

    total_sheets = max(1, math.ceil(len(records) / 6))
    for s_idx, start in enumerate(range(0, len(records), 6), start=1):
        chunk = records[start:start + 6]
        W, H = 2 * cell_w + 30, 3 * cell_h + 70
        canvas = Image.new("RGB", (W, H), (240, 244, 248))
        draw = ImageDraw.Draw(canvas)
        cids = ", ".join(r["col_id"] for r in chunk)
        draw.rectangle([0, 0, W, 52], fill=(15, 23, 42))
        draw.text((20, 12), f"{floor} 柱鋼筋全柱斷面雙重視覺複檢表 ({s_idx}/{total_sheets}) — {cids}", fill=(255, 255, 255), font=f_hdr)

        for idx, rec in enumerate(chunk):
            r_i, c_i = idx // 2, idx % 2
            x0, y0 = 15 + c_i * cell_w, 62 + r_i * cell_h
            b_clr = (210, 45, 45) if rec["high_cnt"] > 0 else ((217, 119, 6) if rec["med_cnt"] > 0 else (22, 163, 74))
            h_bg = (254, 226, 226) if rec["high_cnt"] > 0 else ((254, 243, 199) if rec["med_cnt"] > 0 else (220, 252, 231))
            draw.rectangle([x0, y0, x0 + cell_w - 14, y0 + cell_h - 14], fill=(255, 255, 255), outline=b_clr, width=3)
            draw.rectangle([x0 + 3, y0 + 3, x0 + cell_w - 17, y0 + 54], fill=h_bg)
            draw.text(
                (x0 + 12, y0 + 7),
                f"{rec['building']} {rec['col_id']} (p.{rec['page']}) | 斷面:{rec['struct_section']} | 繫筋 施工[{rec['shop_ties_summary']}] vs 結構[{rec['struct_ties_summary']}]",
                fill=(15, 23, 42), font=f_sub,
            )
            draw.text(
                (x0 + 12, y0 + 29),
                f"Hn={rec['hn_cm']}cm, Lo={rec['lo_cm']}cm, 實中央區={rec['real_mid_h']}cm | 箍筋:{rec['stir_spec_status']} | 結論:{rec['overall_status']}",
                fill=(153, 27, 27) if rec["high_cnt"] > 0 else (20, 83, 45), font=f_sub,
            )

            img_y, img_max_h, img_max_w = y0 + 60, cell_h - 84, (cell_w - 44) // 2
            for side_i, p_str in enumerate([rec.get("shop_sec_png", ""), rec.get("struct_s3a_png", "")]):
                p = Path(p_str)
                if p_str and p.exists():
                    im = Image.open(p).convert("RGB")
                    im.thumbnail((img_max_w, img_max_h), Image.Resampling.LANCZOS)
                    px = x0 + 12 + side_i * (img_max_w + 10) + (img_max_w - im.width) // 2
                    py = img_y + (img_max_h - im.height) // 2
                    canvas.paste(im, (px, py))

        out_p = out_dir / f"visual_check_{s_idx}.png"
        canvas.save(str(out_p))
        out_paths.append(out_p)
    return out_paths


def main() -> int:
    ap = argparse.ArgumentParser(description="柱鋼筋施工圖 7 大項自動交叉核對主控腳本（含耐震 Lo 圍束區公式）")
    ap.add_argument("--project", default="建築工程", help="專案名稱")
    ap.add_argument("--floor", required=True, help="目標樓層（如 2F、5F、B1F）")
    ap.add_argument("--prev-floor", default="", help="下層樓層（省略則自動推算，用於核對異徑母套筒）")
    ap.add_argument("--next-floor", default="", help="上層樓層（省略則自動推算，用於核對縮柱固定箍）")
    ap.add_argument("--shop-pdf", action="append", required=True, help="本層柱施工圖 PDF（可重複，支援 '棟別=路徑'）")
    ap.add_argument("--prev-shop-pdf", action="append", default=[], help="前一層／前兩層柱施工圖 PDF（可重複，支援 '2F=路徑' 或 '棟別=路徑'）")
    ap.add_argument("--s3a", action="append", required=True, help="結構柱配筋圖 S3A（.dwg 或 .dxf，可重複，支援 '棟別=路徑'）")
    ap.add_argument("--plan", default="", help="結構平面圖 S1A（.dwg 或 .dxf，選填）")
    ap.add_argument("--dxf-dir", required=True, help="自動轉出之 DXF 存放資料夾（絕不修改原檔）")
    ap.add_argument("--work-dir", required=True, help="暫存 JSON、裁圖與視覺複檢拼圖輸出資料夾")
    ap.add_argument("--out-xlsx", required=True, help="Excel 交叉核對報告輸出路徑")
    ap.add_argument("--out-pdf", default="", help="廠商修正單／合格確認單 PDF 輸出路徑（選填）")
    ap.add_argument("--cover-deduct", type=int, default=10, help="外箍與固定箍長寬扣除值（預設 10 cm）")
    ap.add_argument("--std-floor-h", type=int, default=0, help="標準樓高 cm（0 則自動以全層眾數決定）")
    ap.add_argument("--accore", default=None, help="指定 AutoCAD accoreconsole.exe 路徑（選填）")
    args = ap.parse_args()

    work_dir = Path(args.work_dir)
    dxf_dir = Path(args.dxf_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    dxf_dir.mkdir(parents=True, exist_ok=True)

    auto_prev, auto_next = parse_col_struct_dxf.infer_adjacent_floors(args.floor)
    prev_fl = args.prev_floor or auto_prev
    next_fl = args.next_floor or auto_next
    prev2_fl = parse_col_struct_dxf.infer_adjacent_floors(prev_fl)[0] if prev_fl else ""

    # 1. 解析施工圖 PDF（含選填之前一層／前兩層續接施工圖 PDF，前層不裁圖以維持高速）
    shop_specs = [_split_labeled_path(s) for s in args.shop_pdf]
    shop_crop_dir = work_dir / "shop_crops"
    print(f"[1/5] 解析柱施工圖 PDF ({len(shop_specs)} 檔)...")
    shop_list = parse_col_shop_pdf.parse_shop_pdfs(shop_specs, crop_dir=shop_crop_dir)
    (work_dir / "col_shop_parsed.json").write_text(json.dumps(shop_list, ensure_ascii=False, indent=2), encoding="utf-8")

    prev_shop_entries: list[tuple[str, str, Path, list[dict[str, Any]]]] = []
    if args.prev_shop_pdf:
        print(f"[1/5] 解析前層續接施工圖 PDF ({len(args.prev_shop_pdf)} 檔)...")
        all_prev_parsed: list[dict[str, Any]] = []
        for raw_spec in args.prev_shop_pdf:
            fl_ovr, bldg_lbl, p_pdf = _split_prev_shop_spec(raw_spec)
            parsed_p = parse_col_shop_pdf.parse_shop_pdfs([(bldg_lbl, p_pdf)], crop_dir=None)
            prev_shop_entries.append((fl_ovr, bldg_lbl, p_pdf, parsed_p))
            all_prev_parsed.extend(parsed_p)
        (work_dir / "col_prev_shop_parsed.json").write_text(
            json.dumps(all_prev_parsed, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    prev_floors_ordered, prev_pdf_meta, prev_warnings = _prepare_prev_floors(
        prev_shop_entries, args.floor, prev_fl, prev2_fl
    )
    if prev_pdf_meta:
        pm_txt = "、".join(
            f"{m['name']}({'/'.join(m['floors']) if m['floors'] else '略過'})" for m in prev_pdf_meta
        )
        print(f"      已載入前層施工圖：{pm_txt}")
    for w in prev_warnings:
        print(f"      [警告] {w['message']}")

    # 2. 自動轉檔 DWG -> DXF 並解析 S3A / S1A
    print(f"[2/5] 準備結構圖 DXF（{args.floor}，含下層 {prev_fl} 與上層 {next_fl}）...")
    struct_crop_dir = work_dir / "struct_crops"
    struct_cols: dict[str, dict[str, Any]] = {}
    for s3a_spec in args.s3a:
        bldg, src_p = _split_labeled_path(s3a_spec, "全區")
        dxf_p = ensure_dxf(src_p, dxf_dir, args.accore)
        struct_cols.update(
            parse_col_struct_dxf.parse_s3a_dxf(dxf_p, bldg, args.floor, prev_fl, next_fl, crop_dir=struct_crop_dir)
        )

    s1a_info: dict[str, Any] = {}
    if args.plan:
        plan_dxf = ensure_dxf(Path(args.plan), dxf_dir, args.accore)
        s1a_info = parse_col_struct_dxf.parse_s1a_plan_columns(plan_dxf, args.floor)

    (work_dir / "col_struct_parsed.json").write_text(
        json.dumps({"floor": args.floor, "prev_floor": prev_fl, "next_floor": next_fl, "columns": struct_cols, "s1a_plan": s1a_info}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    # 3. 7 大項交叉核對（含耐震 Lo 公式）
    print("[3/5] 執行 7 大項交叉核對與耐震圍束區 Lo 驗算...")
    result = run_cross_check(
        project=args.project,
        floor=args.floor,
        prev_floor=prev_fl,
        next_floor=next_fl,
        shop_list=shop_list,
        struct_cols=struct_cols,
        s1a_plan=s1a_info,
        cover_deduct=args.cover_deduct,
        std_floor_h=(args.std_floor_h or None),
        shop_pdf_names=[p.name for _, p in shop_specs],
        prev_shop_groups=prev_floors_ordered,
        prev_pdf_meta=prev_pdf_meta,
        floor_warnings=prev_warnings,
    )
    res_json = work_dir / "col_cross_check_results.json"
    res_json.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    # 4. 產出全柱斷面雙重視覺複檢拼圖
    print("[4/5] 產出全柱斷面雙重視覺複檢拼圖...")
    sheets = generate_visual_check_sheets(result["columns"], work_dir / "visual_check_sheets", args.floor)

    # 5. 匯出 Excel 與 PDF
    print("[5/5] 匯出 Excel 報告與 A4 PDF...")
    export_col_reports.build_excel_report(result, Path(args.out_xlsx))
    pdf_msg = "未要求輸出"
    if args.out_pdf:
        n_pg, mode_lbl = export_col_reports.build_vendor_pdf(result, Path(args.out_pdf))
        pdf_msg = f"{mode_lbl}（{n_pg} 頁）-> {args.out_pdf}"

    s = result["summary"]
    print("=" * 74)
    print(f"【{args.project} {args.floor} 柱核對完成】共核對 {s['total_cols_checked']} 根柱（全柱圍束 Lo：{s['full_confined_cols']} 根）")
    print(f"  合格柱數：{s['clean_cols']} 根  ｜  異常須修正柱數：{s['error_cols']} 根")
    print(f"  高嚴重度：{s['high_issues']} 筆  ｜  中嚴重度：{s['med_issues']} 筆  ｜  現場覆核提示：{s['tip_issues']} 筆")
    print(f"  視覺複檢拼圖：{len(sheets)} 張 -> {work_dir / 'visual_check_sheets'}")
    print(f"  Excel 報告  ：{args.out_xlsx}")
    print(f"  PDF 報告    ：{pdf_msg}")
    print("=" * 74)
    return 0


if __name__ == "__main__":
    sys.exit(main())
