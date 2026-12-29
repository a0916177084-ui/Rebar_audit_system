# -*- coding: utf-8 -*-
"""
通用結構設計圖柱配筋 DXF 解析與高清斷面渲染器 (rebar-column-audit)
核心特性：
1. 支援任意目標樓層（--floor，例如 2F、5F、B1F），自動推算下層（prev_floor，檢核異徑母套筒）與上層（next_floor，檢核縮柱固定箍）。
2. 同時相容純 RC 柱與 SRC 複合柱（自動偵測 TC-鋼柱 圖層存在與否）。
3. 採用「真實柱斷面線包圍盒 ±6」精準擷取每柱主筋點與箍筋線，徹底防止橫柱／寬柱（如 130x90）跨欄切斷或污染鄰柱。
4. 採用 INSERT.matrix44() 直接轉換圖塊內幾何，完整支援 AutoCAD 鏡像翻轉（xscale = -1.0）之斜向拉筋圖塊。
5. 自動彙整多行異徑主筋（如 1F 之 12-#10 + 12-#8）為完整 breakdown。
6. 展開 S1A 結構平面圖指定樓層 Y 帶之圖塊（INSERT）並同步互驗右側柱尺寸總表。
7. 依 DXF 真實 1:1 向量幾何渲染高解析白底 S3A 斷面與規格圖 PNG，供全柱視覺複檢與 PDF 報告使用。
"""

import argparse
import json
import math
import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

import ezdxf
from PIL import Image, ImageDraw, ImageFont

FONT_REGULAR = r"C:\Windows\Fonts\msjh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msjhbd.ttc"


def load_font(size: int, bold: bool = False):
    try:
        return ImageFont.truetype(FONT_BOLD if bold else FONT_REGULAR, size)
    except Exception:
        return ImageFont.load_default()


def norm_floor(floor: str) -> str:
    """正規化樓層字串（如 '3' -> '3F'、'2fl' -> '2F'、'b1f' -> 'B1F'）"""
    fl = str(floor or "").strip().upper().replace("FL", "F")
    if not fl:
        return ""
    if re.fullmatch(r"\d+", fl):
        return f"{fl}F"
    return fl


def floor_to_index(floor: str) -> int | None:
    """將樓層轉為連續整數索引，使 B1F(0) 與 1F(1) 相差剛好為 1"""
    fl = norm_floor(floor)
    m_b = re.fullmatch(r"B(\d+)F", fl)
    if m_b:
        return 1 - int(m_b.group(1))
    m_f = re.fullmatch(r"(\d+)F", fl)
    if m_f:
        return int(m_f.group(1))
    return None


def compute_floor_delta(
    src_floor: str,
    target_floor: str,
    prev_floor: str = "",
    prev2_floor: str = "",
) -> int | None:
    """
    計算來源樓層與目標樓層的向上差距 Δ（>=1 表示來源在目標之下 Δ 層）。
    支援 '-1' / '-2' 相對寫法，或直接比對 prev_floor / prev2_floor。
    """
    src_raw = str(src_floor or "").strip().upper().replace("FL", "F")
    if not src_raw:
        return None
    if src_raw == "-1":
        return 1
    if src_raw == "-2":
        return 2
    m_rel = re.fullmatch(r"-(\d+)", src_raw)
    if m_rel:
        return int(m_rel.group(1))

    src = norm_floor(src_raw)
    tgt = norm_floor(target_floor)
    pf1 = norm_floor(prev_floor)
    pf2 = norm_floor(prev2_floor)

    if pf1 and src == pf1:
        return 1
    if pf2 and src == pf2:
        return 2

    ti = floor_to_index(tgt)
    si = floor_to_index(src)
    if ti is not None and si is not None:
        return ti - si
    return None


def infer_adjacent_floors(floor: str) -> tuple[str, str]:
    """依目標樓層自動推算 (下層, 上層)，如 '2F' -> ('1F', '3F')、'1F' -> ('B1F', '2F')、'B1F' -> ('B2F', '1F')"""
    fl = floor.strip().upper()
    m_b = re.fullmatch(r"B(\d+)F", fl)
    if m_b:
        n = int(m_b.group(1))
        prev_fl = f"B{n + 1}F"
        next_fl = "1F" if n == 1 else f"B{n - 1}F"
        return prev_fl, next_fl
    m_f = re.fullmatch(r"(\d+)F", fl)
    if m_f:
        n = int(m_f.group(1))
        prev_fl = "B1F" if n == 1 else f"{n - 1}F"
        next_fl = f"{n + 1}F"
        return prev_fl, next_fl
    return "", ""


def expand_insert_geometry(doc, ins_entity) -> tuple[list[list[tuple[float, float]]], list[tuple[float, float, float]]]:
    """
    使用 INSERT 之 4x4 轉換矩陣（matrix44）將圖塊內幾何精準轉換至世界座標，
    完整支援鏡像翻轉（xscale=-1.0 / yscale=-1.0）之斜向拉筋圖塊。
    """
    polylines: list[list[tuple[float, float]]] = []
    circles: list[tuple[float, float, float]] = []
    try:
        blk = doc.blocks.get(ins_entity.dxf.name)
        if blk is None:
            return polylines, circles
        m = ins_entity.matrix44()
        sx = abs(float(ins_entity.dxf.get("xscale", 1.0)))
        sy = abs(float(ins_entity.dxf.get("yscale", 1.0)))
        s_avg = (sx + sy) / 2.0

        for be in blk:
            vt = be.dxftype()
            if vt == "LWPOLYLINE":
                raw_pts = list(be.get_points("xy"))
                pts = []
                for p in raw_pts:
                    tp = m.transform((float(p[0]), float(p[1]), 0.0))
                    pts.append((float(tp.x), float(tp.y)))
                if be.closed and len(pts) >= 2:
                    pts.append(pts[0])
                if len(pts) >= 2:
                    polylines.append(pts)
            elif vt == "LINE":
                s = m.transform((float(be.dxf.start.x), float(be.dxf.start.y), 0.0))
                e = m.transform((float(be.dxf.end.x), float(be.dxf.end.y), 0.0))
                polylines.append([(float(s.x), float(s.y)), (float(e.x), float(e.y))])
            elif vt == "CIRCLE":
                c = m.transform((float(be.dxf.center.x), float(be.dxf.center.y), 0.0))
                circles.append((float(c.x), float(c.y), float(be.dxf.radius) * s_avg))
            elif vt == "ARC":
                cx0, cy0 = float(be.dxf.center.x), float(be.dxf.center.y)
                r = float(be.dxf.radius)
                a0 = math.radians(float(be.dxf.start_angle))
                a1 = math.radians(float(be.dxf.end_angle))
                if a1 < a0:
                    a1 += 2 * math.pi
                steps = max(8, int((a1 - a0) / (math.pi / 12)))
                arc_pts = []
                for i in range(steps + 1):
                    ang = a0 + (a1 - a0) * i / steps
                    tp = m.transform((cx0 + r * math.cos(ang), cy0 + r * math.sin(ang), 0.0))
                    arc_pts.append((float(tp.x), float(tp.y)))
                polylines.append(arc_pts)
    except Exception:
        pass
    return polylines, circles


def render_struct_section_png(
    cid: str,
    bldg: str,
    floor: str,
    next_floor: str,
    fl_data: dict[str, Any],
    next_sec: str,
    box: dict[str, Any],
    steel_polys: list[dict[str, Any]],
    stir_polys: list[dict[str, Any]],
    diag_geoms: list[tuple[list[list[tuple[float, float]]], list[tuple[float, float, float]]]],
    rebar_dots: list[dict[str, Any]],
    out_path: Path,
) -> None:
    """將結構圖 S3A 目標樓層單根柱斷面與規格渲染為高清白底 PNG"""
    W, H = 680, 820
    img = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    f_title = load_font(28, bold=True)
    f_spec = load_font(20, bold=False)
    f_spec_b = load_font(21, bold=True)
    f_dim = load_font(18, bold=True)

    draw.rectangle([0, 0, W, 54], fill=(24, 58, 108))
    draw.text((18, 10), f"結構圖 S3A 原設計  |  {bldg}  {cid}  ({floor})", fill=(255, 255, 255), font=f_title)

    pad_x0, pad_y0, pad_x1, pad_y1 = 68, 92, 612, 558
    avail_w = pad_x1 - pad_x0
    avail_h = pad_y1 - pad_y0

    bx0, bx1, by0, by1 = box["x0"], box["x1"], box["y0"], box["y1"]
    bw = max(1.0, bx1 - bx0)
    bh = max(1.0, by1 - by0)
    scale = min(avail_w / bw, avail_h / bh)
    draw_w = bw * scale
    draw_h = bh * scale
    ox = pad_x0 + (avail_w - draw_w) / 2.0
    oy = pad_y0 + (avail_h - draw_h) / 2.0

    tx = lambda x: ox + (x - bx0) * scale
    ty = lambda y: oy + (by1 - y) * scale

    # 1. 柱外框
    draw.rectangle([tx(bx0), ty(by1), tx(bx1), ty(by0)], fill=(244, 248, 253), outline=(0, 120, 180), width=4)
    sec_w = fl_data.get("width") or round(bw)
    sec_h = fl_data.get("depth") or round(bh)
    draw.text((tx((bx0 + bx1) / 2) - 34, ty(by1) - 28), f"{sec_w} cm", fill=(0, 105, 165), font=f_dim)
    draw.text((max(8, tx(bx0) - 62), ty((by0 + by1) / 2) - 12), f"{sec_h}", fill=(0, 105, 165), font=f_dim)

    # 2. SRC 鋼骨（純 RC 柱此清單為空，自動不繪）
    for sp in steel_polys:
        pts = [(tx(p[0]), ty(p[1])) for p in sp["pts"]]
        if len(pts) >= 2:
            if sp.get("closed"):
                pts.append(pts[0])
            draw.line(pts, fill=(75, 85, 99), width=4)

    # 3. 箍筋線（外箍、橫繫筋、直繫筋）
    for sp in stir_polys:
        pts = [(tx(p[0]), ty(p[1])) for p in sp["pts"]]
        if len(pts) >= 2:
            if sp.get("closed"):
                pts.append(pts[0])
            draw.line(pts, fill=(210, 28, 28), width=3 if sp.get("is_outer") else 2)

    # 4. 斜向拉筋
    for polylines, circles in diag_geoms:
        for pl in polylines:
            pts = [(tx(p[0]), ty(p[1])) for p in pl]
            if len(pts) >= 2:
                draw.line(pts, fill=(220, 65, 15), width=3)
        for cx, cy, r in circles:
            px, py = tx(cx), ty(cy)
            pr = max(3.0, r * scale)
            draw.ellipse([px - pr, py - pr, px + pr, py + pr], outline=(220, 65, 15), width=2)

    # 5. 主筋圓點
    r_dot = max(5.5, min(8.5, 1.8 * scale))
    for dot in rebar_dots:
        px, py = tx(dot["x"]), ty(dot["y"])
        draw.ellipse([px - r_dot, py - r_dot, px + r_dot, py + r_dot], fill=(20, 20, 20), outline=(255, 255, 255), width=1)

    # 下方規格卡片
    card_y = 582
    draw.rectangle([20, card_y, W - 20, H - 16], fill=(248, 250, 252), outline=(180, 195, 215), width=2)

    rb_txt = fl_data.get("rebar_raw", "")
    sec_txt = fl_data.get("section_raw", "")
    st_j = fl_data.get("stirrup_joint", "")
    st_c = fl_data.get("stirrup_confine", "")
    st_m = fl_data.get("stirrup_mid", "")

    draw.text((38, card_y + 12), f"{floor} 斷面：{sec_txt} cm     主筋：{rb_txt}（實繪 {fl_data.get('drawn_rebar_dots', 0)} 顆）", fill=(15, 23, 42), font=f_spec_b)
    draw.text((38, card_y + 48), f"梁柱接頭：{st_j}   |   柱圍束區：{st_c}   |   表列中央區：{st_m}", fill=(30, 41, 59), font=load_font(19, bold=True))

    long_side = max(sec_w, sec_h)
    draw.text((38, card_y + 82), f"耐震圍束區規定：Lo = max(柱長邊 {long_side}, Hn/6, 45) >= {long_side} cm", fill=(21, 128, 61), font=load_font(19, bold=True))

    tie_summary = (
        f"斷面繫筋：外箍 {fl_data.get('geom_outer_hoop', 0)} 框"
        f" ＋ 橫(水平) {fl_data.get('geom_horiz_ties', 0)} 排"
        f" ＋ 縱(垂直) {fl_data.get('geom_vert_ties', 0)} 排"
        f" ＋ 斜拉筋 {fl_data.get('geom_diag_ties', 0)} 支"
    )
    draw.text((38, card_y + 118), tie_summary, fill=(180, 35, 35), font=load_font(19, bold=True))

    shrink_note = f"上層 {next_floor} 斷面：{next_sec} cm" + ("（縮柱）" if next_sec and next_sec != sec_txt else "（無縮柱）")
    draw.text((38, card_y + 154), shrink_note, fill=(55, 65, 81), font=f_spec)

    steel_tag = "  灰線=SRC鋼柱" if steel_polys else "  (純RC柱)"
    draw.text((38, card_y + 190), f"圖例：藍框=柱斷面  黑圓=主筋{steel_tag}  紅線=外箍/直橫繫筋  橘紅=斜向拉筋", fill=(100, 116, 139), font=load_font(15))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(str(out_path))


def parse_rebar_lines(raw_texts: list[str]) -> tuple[str, dict[str, int], int | None, str]:
    """解析單一儲存格內全部多行主筋文字（支援異徑如 12-#10 + 12-#8）"""
    breakdown: dict[str, int] = defaultdict(int)
    clean_parts: list[tuple[int, str]] = []
    seen = set()
    for t in raw_texts:
        m = re.search(r"(\d+)\s*-?\s*#(\d+)", t)
        if m:
            qty = int(m.group(1))
            sz = f"#{m.group(2)}"
            key = (sz, qty, t)
            if key not in seen:
                seen.add(key)
                breakdown[sz] += qty
                clean_parts.append((int(m.group(2)), f"{qty}-{sz}"))
    if not breakdown:
        return ("", {}, None, "")
    clean_parts.sort(key=lambda x: -x[0])
    rebar_raw = " + ".join(p[1] for p in clean_parts)
    total_qty = sum(breakdown.values())
    sorted_sizes = sorted(breakdown.keys(), key=lambda s: -int(s[1:]))
    return rebar_raw, dict(breakdown), total_qty, "+".join(sorted_sizes)


def parse_s3a_dxf(
    dxf_path: Path,
    building: str,
    target_floor: str,
    prev_floor: str,
    next_floor: str,
    crop_dir: Path | None = None,
) -> dict[str, dict[str, Any]]:
    """解析單一 S3A 柱配筋圖 DXF 中之 [prev_floor, target_floor, next_floor] 資料並渲染目標樓層 PNG"""
    if not dxf_path.exists():
        raise FileNotFoundError(f"找不到結構柱配筋圖 DXF：{dxf_path}")
    try:
        doc = ezdxf.readfile(str(dxf_path))
    except Exception as exc:
        raise RuntimeError(f"無法讀取結構圖 DXF：{dxf_path} ({exc})") from exc

    want_floors = {fl for fl in (prev_floor, target_floor, next_floor) if fl}
    msp = doc.modelspace()

    texts: list[dict[str, Any]] = []
    lwpolys: list[dict[str, Any]] = []
    rebar_inserts: list[dict[str, Any]] = []
    diag_inserts: list[dict[str, Any]] = []

    for e in msp:
        et = e.dxftype()
        if et in ("TEXT", "MTEXT"):
            t = e.dxf.text.strip() if et == "TEXT" else e.plain_text().strip()
            if t:
                p = e.dxf.insert
                texts.append({"x": float(p.x), "y": float(p.y), "text": t, "layer": e.dxf.layer})
        elif et == "LWPOLYLINE" and e.dxf.layer in ("箍筋線", "柱斷面線", "TC-鋼柱"):
            pts = [(float(p[0]), float(p[1])) for p in e.get_points("xy")]
            if pts:
                xs = [p[0] for p in pts]
                ys = [p[1] for p in pts]
                lwpolys.append({
                    "layer": e.dxf.layer,
                    "x0": min(xs), "x1": max(xs), "y0": min(ys), "y1": max(ys),
                    "mx": (min(xs) + max(xs)) / 2.0, "my": (min(ys) + max(ys)) / 2.0,
                    "w": max(xs) - min(xs), "h": max(ys) - min(ys),
                    "npts": len(pts), "pts": pts, "closed": bool(e.closed),
                })
        elif et == "INSERT" and e.dxf.layer == "主筋斷面":
            p = e.dxf.insert
            rebar_inserts.append({"x": float(p.x), "y": float(p.y), "name": e.dxf.name})
        elif et == "INSERT" and e.dxf.layer == "箍筋線":
            p = e.dxf.insert
            polylines, circles = expand_insert_geometry(doc, e)
            all_xs = [pt[0] for pl in polylines for pt in pl] + [c[0] for c in circles]
            all_ys = [pt[1] for pl in polylines for pt in pl] + [c[1] for c in circles]
            mx = (min(all_xs) + max(all_xs)) / 2.0 if all_xs else float(p.x)
            my = (min(all_ys) + max(all_ys)) / 2.0 if all_ys else float(p.y)
            diag_inserts.append({
                "x": float(p.x), "y": float(p.y), "mx": mx, "my": my,
                "name": e.dxf.name, "polylines": polylines, "circles": circles,
            })

    col_hdrs = [t for t in texts if t["layer"] == "文字-柱線名稱" and re.fullmatch(r"C\d{1,4}[a-zA-Z]?", t["text"])]
    all_fl_lbls = [
        t for t in texts
        if t["layer"] == "文字-樓群名稱" and re.match(r"^(B\d+F|\d+F|R\d*F)$", t["text"])
    ]
    floor_lbls = [t for t in all_fl_lbls if t["text"] in want_floors]

    tbl_lefts: list[float] = []
    for x in sorted(t["x"] for t in all_fl_lbls):
        if not tbl_lefts or x - tbl_lefts[-1] > 400.0:
            tbl_lefts.append(x)

    tables = []
    for i, lx in enumerate(tbl_lefts):
        rx = (tbl_lefts[i + 1] - 100.0) if (i + 1 < len(tbl_lefts)) else (lx + 4000.0)
        t_cols = sorted([c for c in col_hdrs if lx < c["x"] < rx], key=lambda c: c["x"])
        t_fls = [f for f in floor_lbls if abs(f["x"] - lx) < 120.0]
        if t_cols and t_fls:
            tables.append({"x0": lx, "x1": rx, "cols": t_cols, "floors": t_fls})

    col_boxes_all = [p for p in lwpolys if p["layer"] == "柱斷面線"]
    result: dict[str, dict[str, Any]] = defaultdict(lambda: {"building": building, "source": dxf_path.name, "floors": {}})
    render_queue: dict[str, dict[str, Any]] = {}

    for tbl in tables:
        cols_sorted = tbl["cols"]
        col_x_ranges: list[tuple[float, float]] = []
        for idx, col in enumerate(cols_sorted):
            col_center_est = col["x"] + 30.0
            prev_center = (cols_sorted[idx - 1]["x"] + 30.0) if idx > 0 else (col_center_est - 180.0)
            next_center = (cols_sorted[idx + 1]["x"] + 30.0) if idx + 1 < len(cols_sorted) else (col_center_est + 180.0)
            col_x_ranges.append(((prev_center + col_center_est) / 2.0, (col_center_est + next_center) / 2.0))

        for fl in tbl["floors"]:
            fl_name = fl["text"]
            fy = fl["y"]

            for idx, col in enumerate(cols_sorted):
                cid = col["text"]
                cx = col["x"]
                lx_lim, rx_lim = col_x_ranges[idx]

                cand_boxes = [
                    b for b in col_boxes_all
                    if lx_lim <= b["mx"] <= rx_lim and (fy - 50.0 <= b["my"] <= fy + 100.0)
                ]
                col_box = min(cand_boxes, key=lambda b: abs(b["mx"] - (cx + 30.0))) if cand_boxes else None

                cell_t = [
                    t for t in texts
                    if lx_lim <= t["x"] <= rx_lim and (fy - 195.0 <= t["y"] <= fy + 110.0)
                ]

                def pick_layer_texts(ly: str, pattern: str | None = None) -> list[str]:
                    cands = [t for t in cell_t if t["layer"] == ly]
                    if pattern:
                        cands = [t for t in cands if re.search(pattern, t["text"])]
                    cands.sort(key=lambda t: -t["y"])
                    return [t["text"] for t in cands]

                sec_txts = pick_layer_texts("文字-斷面尺寸", r"\d+\s*[xX×]\s*\d+")
                sec_txt = sec_txts[0] if sec_txts else ""
                m_sec = re.search(r"(\d+)\s*[xX×]\s*(\d+)", sec_txt)
                sec_w = int(m_sec.group(1)) if m_sec else None
                sec_h = int(m_sec.group(2)) if m_sec else None

                rb_txts = pick_layer_texts("文字-主筋根數", r"#\d+")
                rebar_raw, rebar_breakdown, rebar_qty, rebar_size = parse_rebar_lines(rb_txts)

                stir_bc = (pick_layer_texts("文字-剪力筋-BC", r"#\d+@\d+") or [""])[0]
                stir_confine = (pick_layer_texts("文字-剪力筋-圍束區", r"#\d+@\d+") or [""])[0]
                stir_mid = (pick_layer_texts("文字-剪力筋", r"#\d+@\d+") or [""])[0]

                if col_box is not None:
                    bx0, bx1, by0, by1 = col_box["x0"], col_box["x1"], col_box["y0"], col_box["y1"]
                    pad = 6.0
                    in_box = lambda mx, my: (bx0 - pad <= mx <= bx1 + pad) and (by0 - pad <= my <= by1 + pad)
                    box_w, box_h = round(col_box["w"], 1), round(col_box["h"], 1)
                else:
                    in_box = lambda mx, my: (lx_lim <= mx <= rx_lim) and (fy - 60.0 <= my <= fy + 105.0)
                    box_w = box_h = None

                rebar_dots = [ins for ins in rebar_inserts if in_box(ins["x"], ins["y"])]
                steel_polys = [p for p in lwpolys if p["layer"] == "TC-鋼柱" and in_box(p["mx"], p["my"])]
                stir_polys_raw = [p for p in lwpolys if p["layer"] == "箍筋線" and in_box(p["mx"], p["my"])]
                diag_ins = [ins for ins in diag_inserts if in_box(ins["mx"], ins["my"])]

                outer_cnt = inner_closed_cnt = horiz_ties = vert_ties = diag_poly_ties = 0
                stir_polys_tagged = []

                for sp in stir_polys_raw:
                    w, h = sp["w"], sp["h"]
                    sp_copy = dict(sp)
                    sp_copy["is_outer"] = False
                    if sec_w and sec_h and w >= min(sec_w, sec_h) * 0.70 and h >= min(sec_w, sec_h) * 0.70:
                        outer_cnt += 1
                        sp_copy["is_outer"] = True
                    elif w >= 35.0 and h <= 20.0:
                        horiz_ties += 1
                    elif h >= 35.0 and w <= 20.0:
                        vert_ties += 1
                    elif w >= 20.0 and h >= 20.0:
                        if sp["npts"] >= 8:
                            inner_closed_cnt += 1
                        else:
                            diag_poly_ties += 1
                    stir_polys_tagged.append(sp_copy)

                result[cid]["col_id"] = cid
                result[cid]["is_src"] = len(steel_polys) > 0
                result[cid]["floors"][fl_name] = {
                    "section_raw": f"{sec_w}x{sec_h}" if (sec_w and sec_h) else sec_txt,
                    "width": sec_w,
                    "depth": sec_h,
                    "drawn_box_wh": [box_w, box_h] if (box_w and box_h) else [],
                    "rebar_raw": rebar_raw,
                    "rebar_breakdown": rebar_breakdown,
                    "rebar_size": rebar_size,
                    "rebar_qty": rebar_qty,
                    "drawn_rebar_dots": len(rebar_dots),
                    "stirrup_joint": stir_bc,
                    "stirrup_confine": stir_confine,
                    "stirrup_mid": stir_mid,
                    "geom_outer_hoop": outer_cnt,
                    "geom_inner_hoop": inner_closed_cnt,
                    "geom_horiz_ties": horiz_ties,
                    "geom_vert_ties": vert_ties,
                    "geom_diag_ties": len(diag_ins) + diag_poly_ties,
                    "has_steel_core": len(steel_polys) > 0,
                }

                if fl_name == target_floor and col_box is not None:
                    render_queue[cid] = {
                        "box": col_box,
                        "steel_polys": steel_polys,
                        "stir_polys": stir_polys_tagged,
                        "diag_geoms": [(d["polylines"], d["circles"]) for d in diag_ins],
                        "rebar_dots": rebar_dots,
                    }

    if crop_dir is not None:
        for cid, geom in render_queue.items():
            fl_data = result[cid]["floors"].get(target_floor, {})
            next_sec = result[cid]["floors"].get(next_floor, {}).get("section_raw", "") if next_floor else ""
            out_png = crop_dir / f"{cid}_s3a.png"
            render_struct_section_png(
                cid=cid,
                bldg=building,
                floor=target_floor,
                next_floor=next_floor or "上層",
                fl_data=fl_data,
                next_sec=next_sec,
                box=geom["box"],
                steel_polys=geom["steel_polys"],
                stir_polys=geom["stir_polys"],
                diag_geoms=geom["diag_geoms"],
                rebar_dots=geom["rebar_dots"],
                out_path=out_png,
            )
            result[cid]["s3a_png"] = str(out_png)

    return dict(result)


def parse_s1a_plan_columns(dxf_path: Path, target_floor: str) -> dict[str, Any]:
    """
    從 S1A 結構平面圖 DXF 自動定位目標樓層 Y 帶，展開平面圖塊（INSERT）並互驗右側柱尺寸總表。
    """
    if not dxf_path.exists():
        raise FileNotFoundError(f"找不到結構平面圖 DXF：{dxf_path}")
    try:
        doc = ezdxf.readfile(str(dxf_path))
    except Exception as exc:
        raise RuntimeError(f"無法讀取平面圖 DXF：{dxf_path} ({exc})") from exc

    msp = doc.modelspace()
    floor_markers: list[tuple[float, str]] = []
    top_texts: list[tuple[float, float, str, str]] = []

    for e in msp:
        et = e.dxftype()
        if et in ("TEXT", "MTEXT"):
            t = e.dxf.text.strip() if et == "TEXT" else e.plain_text().strip()
            if not t:
                continue
            p = e.dxf.insert
            top_texts.append((float(p.x), float(p.y), e.dxf.layer, t))
            if e.dxf.layer == "TC-地界線(不出圖)" and re.match(r"^(B\d+F|\d+F|R\d*F)", t):
                floor_markers.append((float(p.y), t))

    # 計算目標樓層 Y 區間（若未找到標記，退回涵蓋全圖）
    floor_markers.sort(key=lambda z: z[0])
    y_min, y_max = -1e9, 1e9
    fl_up = target_floor.strip().upper()
    matched_idx = [i for i, (_, lbl) in enumerate(floor_markers) if lbl.upper().startswith(fl_up)]
    if matched_idx:
        idx = matched_idx[0]
        y_cur = floor_markers[idx][0]
        y_prev = floor_markers[idx - 1][0] if idx > 0 else (y_cur - 10000.0)
        y_next = floor_markers[idx + 1][0] if idx + 1 < len(floor_markers) else (y_cur + 10000.0)
        y_min = (y_prev + y_cur) / 2.0
        y_max = (y_cur + y_next) / 2.0

    plan_cols: list[dict[str, Any]] = []
    table_cols: set[str] = set()
    table_rows: list[str] = []

    for x, y, ly, t in top_texts:
        if not (y_min <= y <= y_max):
            continue
        if x >= 9000.0 and re.search(r"C\d{2,4}", t):
            table_rows.append(t)
            for cid in re.findall(r"C\d{2,4}[a-zA-Z]?", t):
                table_cols.add(cid)
        elif x < 9000.0 and re.fullmatch(r"C\d{2,4}[a-zA-Z]?", t):
            plan_cols.append({"col_id": t, "block": "", "layer": ly, "x": round(x, 1), "y": round(y, 1)})

    for e in msp:
        if e.dxftype() != "INSERT":
            continue
        p = e.dxf.insert
        if not (y_min <= float(p.y) <= y_max):
            continue
        try:
            for ve in e.virtual_entities():
                if ve.dxftype() in ("TEXT", "MTEXT"):
                    t = ve.dxf.text.strip() if ve.dxftype() == "TEXT" else ve.plain_text().strip()
                    if re.fullmatch(r"C\d{2,4}[a-zA-Z]?", t):
                        vp = ve.dxf.insert
                        plan_cols.append({
                            "col_id": t, "block": e.dxf.name, "layer": ve.dxf.layer,
                            "x": round(float(vp.x), 1), "y": round(float(vp.y), 1),
                        })
        except Exception:
            pass

    plan_cols.sort(key=lambda c: c["col_id"])
    return {
        "y_band": [round(y_min, 1), round(y_max, 1)],
        "plan_instances": plan_cols,
        "plan_unique_ids": sorted(set(c["col_id"] for c in plan_cols)),
        "schedule_table_ids": sorted(table_cols),
        "schedule_table_rows": table_rows,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="通用結構柱配筋 S3A 與平面圖 S1A DXF 解析器")
    ap.add_argument("--floor", required=True, help="目標樓層，如 2F")
    ap.add_argument("--prev-floor", default="", help="下層樓層（省略則自動推算）")
    ap.add_argument("--next-floor", default="", help="上層樓層（省略則自動推算）")
    ap.add_argument("--s3a", action="append", required=True, help="S3A DXF（可重複，格式 '棟別=路徑' 或純路徑）")
    ap.add_argument("--plan", default="", help="S1A 結構平面圖 DXF 路徑（選填）")
    ap.add_argument("--crop-dir", default="", help="S3A 高清斷面 PNG 輸出資料夾（選填）")
    ap.add_argument("--out-json", required=True, help="輸出 JSON 路徑")
    args = ap.parse_args()

    auto_prev, auto_next = infer_adjacent_floors(args.floor)
    prev_fl = args.prev_floor or auto_prev
    next_fl = args.next_floor or auto_next
    crop_dir = Path(args.crop_dir) if args.crop_dir else None

    all_cols: dict[str, dict[str, Any]] = {}
    for spec in args.s3a:
        if "=" in spec and not Path(spec).exists():
            bldg, p_str = spec.split("=", 1)
            bldg, dxf_p = bldg.strip(), Path(p_str.strip())
        else:
            bldg, dxf_p = "全區", Path(spec.strip())
        all_cols.update(parse_s3a_dxf(dxf_p, bldg, args.floor, prev_fl, next_fl, crop_dir=crop_dir))

    s1a_info = parse_s1a_plan_columns(Path(args.plan), args.floor) if args.plan else {}
    out_p = Path(args.out_json)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(
        json.dumps(
            {
                "floor": args.floor, "prev_floor": prev_fl, "next_floor": next_fl,
                "columns": all_cols, "s1a_plan": s1a_info,
            },
            ensure_ascii=False, indent=2,
        ),
        encoding="utf-8",
    )
    print(f"[OK] 已解析 {len(all_cols)} 根結構柱（{args.floor}，含下層 {prev_fl} 與上層 {next_fl}） -> {out_p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
