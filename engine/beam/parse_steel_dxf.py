# -*- coding: utf-8 -*-
"""
通用 SRC 鋼柱製造圖 DXF 續接器解析器（SRC 案件選用模組）
解析 Tekla 匯出之鋼柱製造圖 DXF，依目標樓層（如 2F, 3F...）與四面視圖 X 邊界切分：
- 支援白色雙同心圓 ARC（CP-1 類）與小矩形 LINE（CP-5 類）兩種續接器畫法
- 精準區分白色續接器（color=7 且無 color=1 覆蓋）與紅/洋紅非續接主筋點（color=1/6）
- 嚴格限制同視圖配對，杜絕跨視圖誤搶梁編號
"""

import argparse
import json
import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

import ezdxf

BEAM_RE = re.compile(r"^(?:[BGbg]|FB|FG|CB|CG)\d+[a-zA-Z0-9]*$")
SEC_RE = re.compile(r"^\d{3}\s*[*xX×]\s*\d{3}$")


def walk_entities(ent, depth: int = 0, bname: str = ""):
    if ent.dxftype() == "INSERT" and depth < 6:
        bn = ent.dxf.name
        try:
            for ve in ent.virtual_entities():
                yield from walk_entities(ve, depth + 1, bn)
        except Exception:
            pass
    else:
        yield ent, bname


def extract_view_suffix(bname: str) -> str:
    m = re.search(r"\s-\s(\d+)$", bname)
    return m.group(1) if m else ""


def parse_column_dxf(dxf_path: Path, target_floor: str) -> dict[str, Any]:
    col_id = re.split(r"[\s\-_]+", dxf_path.stem.strip())[0]
    tf_set = {target_floor.upper().replace("FL", "F"), target_floor.upper().replace("F", "FL")}

    doc = ezdxf.readfile(str(dxf_path))
    texts: list[dict[str, Any]] = []
    pts: dict[tuple[float, float], dict[str, Any]] = defaultdict(
        lambda: {"colors": set(), "radii": set(), "views": set()}
    )
    rect_parts: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"xs": [], "ys": [], "colors": set(), "view": ""}
    )

    for e in doc.modelspace():
        for ve, bn in walk_entities(e):
            vt = ve.dxftype()
            if vt in ("TEXT", "MTEXT"):
                t = ve.dxf.text.strip() if vt == "TEXT" else ve.plain_text().strip()
                if t:
                    p = ve.dxf.insert
                    texts.append({"x": float(p.x), "y": float(p.y), "text": t, "bn": bn, "view": extract_view_suffix(bn)})
            elif vt == "ARC":
                r = round(float(ve.dxf.radius), 2)
                if 0.12 <= r <= 0.70:
                    c = ve.dxf.center
                    key = (round(float(c.x), 1), round(float(c.y), 1))
                    pts[key]["colors"].add(ve.dxf.color)
                    pts[key]["radii"].add(r)
                    vw = extract_view_suffix(bn)
                    if vw:
                        pts[key]["views"].add(vw)
            elif vt == "LINE" and "Part-" in bn:
                p1, p2 = ve.dxf.start, ve.dxf.end
                if abs(p1.x - p2.x) <= 2.2 and abs(p1.y - p2.y) <= 2.2:
                    rp = rect_parts[bn]
                    rp["xs"].extend([float(p1.x), float(p2.x)])
                    rp["ys"].extend([float(p1.y), float(p2.y)])
                    rp["colors"].add(ve.dxf.color)
                    rp["view"] = extract_view_suffix(bn)

    for bn, rp in rect_parts.items():
        if not rp["xs"]:
            continue
        w = max(rp["xs"]) - min(rp["xs"])
        h = max(rp["ys"]) - min(rp["ys"])
        if 0.5 <= w <= 2.0 and 0.5 <= h <= 2.0:
            key = (round((min(rp["xs"]) + max(rp["xs"])) / 2.0, 1), round((min(rp["ys"]) + max(rp["ys"])) / 2.0, 1))
            if key not in pts:
                pts[key]["colors"].update(rp["colors"])
                pts[key]["radii"].update({0.25, 0.45})
                if rp["view"]:
                    pts[key]["views"].add(rp["view"])

    fl_labels = sorted([t for t in texts if t["text"].upper() in tf_set], key=lambda z: z["x"])
    if not fl_labels:
        return {"col_id": col_id, "file": dxf_path.name, "connections": [], "warnings": [f"未找到 {target_floor} 標記"]}

    view_bands = []
    for i, fl in enumerate(fl_labels):
        vx0 = fl["x"] - 18.0 if i == 0 else (fl["x"] - 10.0)
        vx1 = (fl_labels[i + 1]["x"] - 10.0) if (i + 1 < len(fl_labels)) else (fl["x"] + 85.0)
        view_bands.append({"idx": i + 1, "x0": vx0, "x1": vx1, "f_x": fl["x"], "f_y": fl["y"], "view_id": fl["view"]})

    y_med = sorted(t["y"] for t in fl_labels)[len(fl_labels) // 2]
    beam_labels, sec_labels, cp_labels = [], [], []
    for t in texts:
        if not ((y_med - 45.0) <= t["y"] <= (y_med + 22.0)):
            continue
        for ln in [s.strip() for s in t["text"].splitlines() if s.strip()]:
            if BEAM_RE.fullmatch(ln):
                beam_labels.append({**t, "beam": ln})
            elif SEC_RE.fullmatch(ln):
                sec_labels.append({**t, "sec": ln.replace(" ", "")})
            elif re.match(r"^CP-\d+", ln, re.I):
                cp_labels.append({**t, "cp": ln})
            else:
                m_b = re.search(r"\b([BGbg]\d+[a-zA-Z0-9]*)\b", ln)
                m_s = re.search(r"(\d{3}\s*[*xX×]\s*\d{3})", ln)
                if m_b:
                    beam_labels.append({**t, "beam": m_b.group(1)})
                if m_s:
                    sec_labels.append({**t, "sec": m_s.group(1).replace(" ", "")})

    connections, warnings = [], []
    for vb in view_bands:
        vx0, vx1, y_ref = vb["x0"], vb["x1"], vb["f_y"]
        v_pts = [
            {"x": px, "y": py, "is_coupler": (7 in info["colors"]) and (1 not in info["colors"])}
            for (px, py), info in pts.items()
            if vx0 <= px < vx1 and (y_ref - 28.0) <= py <= (y_ref + 8.0) and len(info["radii"]) >= 2
        ]
        v_beams = [b for b in beam_labels if vx0 <= b["x"] < vx1]
        v_secs = [s for s in sec_labels if vx0 <= s["x"] < vx1]
        v_cps = [c for c in cp_labels if vx0 <= c["x"] < vx1]
        if not v_pts and not v_beams:
            continue

        if v_pts:
            xs, ys = [p["x"] for p in v_pts], [p["y"] for p in v_pts]
            if max(ys) - min(ys) >= 4.0:
                ym = (min(ys) + max(ys)) / 2.0
                top_pts = [p for p in v_pts if p["y"] > ym]
                bot_pts = [p for p in v_pts if p["y"] <= ym]
            else:
                cy = sum(ys) / len(ys)
                top_pts, bot_pts = (v_pts, []) if abs(cy - y_ref) <= 6.0 else ([], v_pts)
            c_top = sum(1 for p in top_pts if p["is_coupler"])
            c_bot = sum(1 for p in bot_pts if p["is_coupler"])
            r_top = sum(1 for p in top_pts if not p["is_coupler"])
            r_bot = sum(1 for p in bot_pts if not p["is_coupler"])
            x_rng, y_rng = [round(min(xs), 1), round(max(xs), 1)], [round(min(ys), 1), round(max(ys), 1)]
        else:
            c_top = c_bot = r_top = r_bot = 0
            x_rng, y_rng = [], []

        beam_name = v_beams[0]["beam"] if v_beams else ""
        steel_sec = v_secs[0]["sec"] if v_secs else ""
        cp_code = v_cps[0]["cp"] if v_cps else ""
        if not beam_name and v_pts:
            warnings.append(f"View #{vb['idx']} (cp={cp_code}, coupler={c_top}/{c_bot}) 鋼構圖未標註梁編號")

        connections.append({
            "col_id": col_id, "view_idx": vb["idx"], "beam_name": beam_name,
            "steel_section": steel_sec, "cp_code": cp_code,
            "coupler_top": c_top, "coupler_bot": c_bot,
            "pass_red_top": r_top, "pass_red_bot": r_bot,
            "x_range": x_rng, "y_range": y_rng,
        })

    return {"col_id": col_id, "file": dxf_path.name, "connections": connections, "warnings": warnings}


def parse_steel_dir(dxf_dir: Path, target_floor: str, pattern: str = "C*.dxf") -> list[dict[str, Any]]:
    """掃描資料夾內所有鋼柱製造圖 DXF，若同柱有多節（如 C101 與 C101-1），自動選擇含目標樓層續接器之檔案"""
    by_col: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for p in sorted(dxf_dir.glob(pattern)):
        res = parse_column_dxf(p, target_floor)
        by_col[res["col_id"]].append(res)

    selected = []
    for col_id in sorted(by_col.keys()):
        # 優先選擇有偵測到續接器連接面的檔案
        cands = sorted(by_col[col_id], key=lambda r: len(r["connections"]), reverse=True)
        best = cands[0]
        if best["connections"]:
            selected.append(best)
    print(f"[parse_steel_dxf] 解析 {len(selected)} 根 SRC 鋼柱、共 {sum(len(c['connections']) for c in selected)} 個 {target_floor} 梁端續接器")
    return selected


def main() -> int:
    parser = argparse.ArgumentParser(description="解析 SRC 鋼柱製造圖 DXF 之續接器孔數")
    parser.add_argument("--dir", required=True, help="鋼柱製造圖 DXF 資料夾")
    parser.add_argument("--floor", required=True, help="目標樓層，例如 2F、3F")
    parser.add_argument("--pattern", default="C*.dxf", help="檔名篩選樣式（預設 C*.dxf）")
    parser.add_argument("--output", "-o", required=True, help="輸出 JSON 路徑")
    args = parser.parse_args()

    data = parse_steel_dir(Path(args.dir), args.floor, args.pattern)
    out_p = Path(args.output)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[parse_steel_dxf] 已輸出 -> {out_p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
