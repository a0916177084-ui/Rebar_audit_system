# -*- coding: utf-8 -*-
"""
通用鋼筋梁施工圖 PDF 向量與幾何解析器
適用於台灣常見檢料系統（如廖國清等標準表格格式）產出之向量 PDF 梁施工圖，支援傳統 RC 與 SRC 工程：
- 動態偵測各頁縮放比例與表格列錨點，不寫死座標
- 自動處理跨頁連續梁（虛擬接續柱與跨頁貫穿筋回補）與純重量統計表續頁
- 支援單排/雙排表頭支數（如 '8+2'）與單/雙箍（'@15 雙'）標示
- 合併同 Y 共線分段繪製之彎鉤通長筋（cc），並以匈牙利最佳匹配綁定文字標籤與向量線段
- 精準區分鄰跨借用柱頭直錨尾巴與本跨有效主筋，驗證搭接區兩側有效支數
- 逐端點統計 ae（續接器）、ac（彎鉤）與貫穿筋支數
"""

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

import fitz


def hungarian_min_cost(cost: list[list[float]]) -> list[tuple[int, int]]:
    """純 Python 實作之匈牙利演算法（小型二分圖最小權重最大匹配）"""
    m = len(cost)
    if m == 0:
        return []
    n = len(cost[0])
    if n == 0:
        return []

    transposed = False
    if m > n:
        cost = [[cost[r][c] for r in range(m)] for c in range(n)]
        m, n = n, m
        transposed = True

    u = [0.0] * (m + 1)
    v = [0.0] * (n + 1)
    p = [0] * (n + 1)
    way = [0] * (n + 1)

    for i in range(1, m + 1):
        p[0] = i
        j0 = 0
        minv = [1e18] * (n + 1)
        used = [False] * (n + 1)
        while True:
            used[j0] = True
            i0 = p[j0]
            delta = 1e18
            j1 = 0
            for j in range(1, n + 1):
                if not used[j]:
                    cur = cost[i0 - 1][j - 1] - u[i0] - v[j]
                    if cur < minv[j]:
                        minv[j] = cur
                        way[j] = j0
                    if minv[j] < delta:
                        delta = minv[j]
                        j1 = j
            for j in range(n + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while True:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
            if j0 == 0:
                break

    pairs = []
    for j in range(1, n + 1):
        if p[j] > 0:
            r, c = p[j] - 1, j - 1
            if cost[r][c] < 1e7:
                pairs.append((c, r) if transposed else (r, c))
    return pairs


def extract_spans(page: fitz.Page) -> list[dict[str, Any]]:
    spans = []
    data = page.get_text("dict")
    for b in data.get("blocks", []):
        if b.get("type") != 0:
            continue
        for line in b.get("lines", []):
            for s in line.get("spans", []):
                txt = s.get("text", "").strip()
                if not txt:
                    continue
                x0, y0, x1, y1 = s["bbox"]
                spans.append({
                    "text": txt,
                    "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                    "xc": (x0 + x1) / 2.0, "yc": (y0 + y1) / 2.0,
                    "size": s.get("size", 0.0), "font": s.get("font", ""),
                })
    return spans


def find_anchor_rows(spans: list[dict[str, Any]]) -> dict[str, float]:
    anchors: dict[str, float] = {}

    def find_label(keyword: str) -> dict[str, Any] | None:
        cands = [s for s in spans if s["text"] == keyword]
        if not cands:
            return None
        cands.sort(key=lambda z: z["x0"])
        return cands[0]

    lbl_span = find_label("跨距")
    lbl_top = find_label("上層支數")
    lbl_bot = find_label("下層支數")
    lbl_stir = find_label("箍筋尺寸")
    lbl_seg = find_label("箍筋段落")
    lbl_spc = find_label("箍筋間距")
    lbl_qty = find_label("箍筋數量")
    lbl_web = find_label("腰筋搭接")

    ref_labels = [x for x in (lbl_span, lbl_top, lbl_bot, lbl_stir, lbl_web) if x is not None]
    anchors["label_x0"] = min(x["x0"] for x in ref_labels) if ref_labels else 25.0
    anchors["label_x1"] = max(x["x1"] for x in ref_labels) + 4.0 if ref_labels else 80.0

    anchors["跨距"] = lbl_span["yc"] if lbl_span else 0.0
    anchors["上層支數"] = lbl_top["yc"] if lbl_top else 0.0
    anchors["下層支數"] = lbl_bot["yc"] if lbl_bot else 0.0
    anchors["箍筋尺寸"] = lbl_stir["yc"] if lbl_stir else 0.0
    anchors["箍筋段落"] = lbl_seg["yc"] if lbl_seg else 0.0
    anchors["箍筋間距"] = lbl_spc["yc"] if lbl_spc else 0.0
    anchors["箍筋數量"] = lbl_qty["yc"] if lbl_qty else 0.0
    anchors["腰筋搭接"] = lbl_web["yc"] if lbl_web else 0.0

    row_h = (anchors["上層支數"] - anchors["跨距"]) if (anchors["上層支數"] and anchors["跨距"]) else 10.0
    anchors["row_h"] = row_h

    laps = sorted(
        s["yc"] for s in spans
        if s["text"] == "搭接位置" and s["x0"] <= anchors["label_x1"] + 10.0
    )
    if len(laps) >= 2:
        anchors["上搭接"] = laps[0]
        anchors["下搭接"] = laps[-1]
    elif len(laps) == 1:
        if abs(laps[0] - anchors["上層支數"]) < abs(laps[0] - anchors["下層支數"]):
            anchors["上搭接"] = laps[0]
            anchors["下搭接"] = anchors["下層支數"] - row_h
        else:
            anchors["上搭接"] = anchors["上層支數"] + row_h
            anchors["下搭接"] = laps[0]
    else:
        anchors["上搭接"] = anchors["上層支數"] + row_h
        anchors["下搭接"] = anchors["下層支數"] - row_h

    anchors["梁號列"] = anchors["跨距"] - row_h
    anchors["斷面列"] = anchors["跨距"] - 2.0 * row_h
    return anchors


def find_column_bands(
    page: fitz.Page,
    anchors: dict[str, float],
    spans: list[dict[str, Any]],
) -> tuple[list[tuple[float, float]], bool]:
    y_top = anchors["斷面列"]
    y_bot = anchors["下層支數"]
    table_h = y_bot - y_top
    if table_h <= 20:
        return [], False

    x_start = anchors["label_x1"] - 2.0
    v_xs: list[float] = []
    for dr in page.get_drawings():
        r = dr["rect"]
        if r.width <= 1.5 and r.height >= table_h * 0.60 and r.y0 <= anchors["上搭接"] + anchors["row_h"] and r.y1 >= anchors["下搭接"] - anchors["row_h"]:
            if r.x0 >= x_start:
                v_xs.append((r.x0 + r.x1) / 2.0)
        for it in dr.get("items", []):
            if it[0] == "l":
                p1, p2 = it[1], it[2]
                if abs(p1.x - p2.x) <= 1.0 and abs(p2.y - p1.y) >= table_h * 0.60:
                    y0_, y1_ = min(p1.y, p2.y), max(p1.y, p2.y)
                    if y0_ <= anchors["上搭接"] + anchors["row_h"] and y1_ >= anchors["下搭接"] - anchors["row_h"]:
                        x_ = (p1.x + p2.x) / 2.0
                        if x_ >= x_start:
                            v_xs.append(x_)

    v_xs.sort()
    merged: list[float] = []
    for x in v_xs:
        if not merged or x - merged[-1] > 2.5:
            merged.append(x)
        else:
            merged[-1] = (merged[-1] + x) / 2.0

    sec_xs = [
        s["xc"] for s in spans
        if s["text"] == "斷面" and abs(s["yc"] - anchors["斷面列"]) < anchors["row_h"] * 1.1
    ]
    if len(merged) < 2:
        return [], False

    min_cw = max(5.0, anchors["row_h"] * 0.5)
    max_cw = max(65.0, anchors["row_h"] * 4.5)
    cols: list[tuple[float, float]] = []
    for i in range(len(merged) - 1):
        a, b = merged[i], merged[i + 1]
        w = b - a
        has_sec = any(a <= sx <= b for sx in sec_xs)
        if not has_sec and min_cw <= w <= max_cw:
            cols.append((a, b))

    has_virtual_left = False
    if cols and sec_xs and min(sec_xs) < cols[0][0]:
        left_edge = merged[0]
        cols.insert(0, (left_edge - 8.0, left_edge))
        has_virtual_left = True

    return cols, has_virtual_left


def find_lap_zones(page: fitz.Page, y_anchor: float, row_h: float) -> list[tuple[float, float]]:
    zones: list[tuple[float, float]] = []
    for dr in page.get_drawings():
        fill = dr.get("fill")
        if not fill or fill == (0.0, 0.0, 0.0) or fill == (1.0, 1.0, 1.0):
            continue
        r = dr["rect"]
        yc = (r.y0 + r.y1) / 2.0
        if abs(yc - y_anchor) <= row_h * 0.75 and r.width > 5.0 and r.height <= row_h * 1.6:
            zones.append((r.x0, r.x1))
    zones.sort()
    merged: list[tuple[float, float]] = []
    for a, b in zones:
        if not merged or a > merged[-1][1] + 1.0:
            merged.append((a, b))
        else:
            merged[-1] = (merged[-1][0], max(merged[-1][1], b))
    return merged


def extract_rebar_segments(
    page: fitz.Page, y_min: float, y_max: float, x_min: float, x_max: float, row_h: float
) -> list[dict[str, Any]]:
    bars: list[dict[str, Any]] = []
    for dr in page.get_drawings():
        r = dr["rect"]
        if r.y1 < y_min - 2 or r.y0 > y_max + 2 or r.x1 < x_min - 12 or r.x0 > x_max + 12 or r.width < 12.0:
            continue
        types = [it[0] for it in dr.get("items", [])]
        fill = dr.get("fill")
        lw = dr.get("width") or 0.0

        if fill == (0.0, 0.0, 0.0) and "re" in types and 1.0 <= r.height <= row_h * 0.85 and len(types) <= 10:
            if "c" in types:
                continue
            yc = (r.y0 + r.y1) / 2.0
            if not (y_min <= yc <= y_max):
                continue
            arrow_xs = []
            for it in dr["items"]:
                if it[0] == "l":
                    arrow_xs.extend([it[1].x, it[2].x])
            arrow_side = None
            if arrow_xs:
                left_cnt = sum(1 for ax in arrow_xs if abs(ax - r.x0) < abs(ax - r.x1))
                right_cnt = len(arrow_xs) - left_cnt
                arrow_side = "both" if (left_cnt > 0 and right_cnt > 0) else ("left" if left_cnt > 0 else "right")
            bars.append({"x0": r.x0, "x1": r.x1, "y": yc, "is_arrow": True, "arrow_side": arrow_side, "lw": lw})
            continue

        if lw >= 0.40:
            for it in dr.get("items", []):
                if it[0] == "l":
                    p1, p2 = it[1], it[2]
                    if abs(p1.y - p2.y) <= 1.2 and abs(p2.x - p1.x) >= 12.0:
                        y_mid = (p1.y + p2.y) / 2.0
                        if y_min <= y_mid <= y_max:
                            bars.append({"x0": min(p1.x, p2.x), "x1": max(p1.x, p2.x), "y": y_mid, "is_arrow": False, "arrow_side": None, "lw": lw})

    bars.sort(key=lambda b: (round(b["y"], 1), round(b["x0"], 1)))
    dedup: list[dict[str, Any]] = []
    for b in bars:
        dup = False
        for d in dedup:
            if abs(b["y"] - d["y"]) < 0.8 and abs(b["x0"] - d["x0"]) < 2.5 and abs(b["x1"] - d["x1"]) < 2.5:
                if b["is_arrow"] and not d["is_arrow"]:
                    d.update(b)
                dup = True
                break
        if not dup:
            dedup.append(b)
    return dedup


def merge_collinear_split_bars(bars: list[dict[str, Any]], labels: list[dict[str, Any]], row_h: float) -> list[dict[str, Any]]:
    used = [False] * len(bars)
    merged: list[dict[str, Any]] = []
    for i in range(len(bars)):
        if used[i]:
            continue
        group = [bars[i]]
        used[i] = True
        if not bars[i]["is_arrow"]:
            changed = True
            while changed:
                changed = False
                gx0 = min(b["x0"] for b in group)
                gx1 = max(b["x1"] for b in group)
                gy = group[0]["y"]
                for j in range(len(bars)):
                    if used[j] or bars[j]["is_arrow"]:
                        continue
                    if abs(bars[j]["y"] - gy) <= 0.6 and bars[j]["x0"] <= gx1 + 1.5 and bars[j]["x1"] >= gx0 - 1.5:
                        group.append(bars[j])
                        used[j] = True
                        changed = True
        if len(group) == 1:
            merged.append(group[0])
        else:
            gx0 = min(b["x0"] for b in group)
            gx1 = max(b["x1"] for b in group)
            gy = sum(b["y"] for b in group) / len(group)
            above_labels = [
                lb for lb in labels
                if (-row_h * 0.2 <= gy - lb["y1"] <= row_h * 1.0) and (gx0 - 10.0 <= lb["xc"] <= gx1 + 10.0)
            ]
            if len(above_labels) <= 1:
                merged.append({"x0": gx0, "x1": gx1, "y": gy, "is_arrow": False, "arrow_side": None, "lw": group[0]["lw"]})
            else:
                merged.extend(group)
    return merged


def parse_bar_labels(spans: list[dict[str, Any]], y_min: float, y_max: float, x_min: float, x_max: float, row_h: float) -> list[dict[str, Any]]:
    cand = [
        s for s in spans
        if y_min <= s["yc"] <= y_max and s["x0"] >= x_min - 8 and s["x1"] <= x_max + 8 and not s["text"].startswith("#")
    ]
    cand.sort(key=lambda s: (s["yc"], s["x0"]))
    rows: list[list[dict[str, Any]]] = []
    for s in cand:
        if not rows or abs(s["yc"] - rows[-1][0]["yc"]) > row_h * 0.35:
            rows.append([s])
        else:
            rows[-1].append(s)

    end_pat = re.compile(r"\b([ace]{2})\b", re.I)
    labels: list[dict[str, Any]] = []
    for row in rows:
        row.sort(key=lambda s: s["x0"])
        groups: list[list[dict[str, Any]]] = []
        for s in row:
            tok = s["text"]
            if not groups:
                groups.append([s])
                continue
            prev_g = groups[-1]
            gap = s["x0"] - prev_g[-1]["x1"]
            prev_txt = " ".join(t["text"] for t in prev_g)
            has_qty = bool(re.search(r"x\s*\d+", prev_txt, re.I))
            has_end = bool(end_pat.search(prev_txt))
            is_new_len = bool(re.fullmatch(r"\d{2,4}(\s+x\s*\d+.*)?", tok, re.I))
            if (has_qty and is_new_len) or has_end or gap > row_h * 2.5:
                groups.append([s])
            else:
                prev_g.append(s)

        for g in groups:
            full_txt = " ".join(t["text"] for t in g)
            m = re.search(r"(\d{2,4})\s*x\s*(\d+)(?:\s*([ace]{2}))?", full_txt, re.I)
            if not m:
                continue
            labels.append({
                "raw": full_txt, "length": int(m.group(1)), "qty": int(m.group(2)),
                "tag": (m.group(3) or "").lower(),
                "x0": min(t["x0"] for t in g), "x1": max(t["x1"] for t in g),
                "y0": min(t["y0"] for t in g), "y1": max(t["y1"] for t in g),
                "xc": (min(t["x0"] for t in g) + max(t["x1"] for t in g)) / 2.0,
                "yc": (min(t["y0"] for t in g) + max(t["y1"] for t in g)) / 2.0,
            })
    return labels


def bind_labels_to_bars(labels: list[dict[str, Any]], bars: list[dict[str, Any]], row_h: float) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    if not labels or not bars:
        return [], list(labels)
    INF = 1e9
    cost = [[INF] * len(bars) for _ in range(len(labels))]
    for li, lb in enumerate(labels):
        has_e = "e" in lb["tag"]
        for bi, b in enumerate(bars):
            dy = b["y"] - lb["y1"]
            if not (-row_h * 0.25 <= dy <= row_h * 1.15):
                continue
            if not (b["x0"] - 16.0 <= lb["xc"] <= b["x1"] + 16.0):
                continue
            tag_pen = 20.0 if (has_e and not b["is_arrow"]) else (30.0 if (not has_e and b["is_arrow"]) else 0.0)
            horiz_pen = max(0.0, b["x0"] - lb["x0"] - 2.0) * 0.3 + max(0.0, lb["x1"] - b["x1"] - 2.0) * 0.3
            cost[li][bi] = abs(dy - row_h * 0.12) * 3.0 + tag_pen + horiz_pen

    matched = hungarian_min_cost(cost)
    used_l = set()
    bound = []
    for li, bi in matched:
        used_l.add(li)
        lb, b = labels[li], bars[bi]
        bound.append({**lb, "bar_x0": b["x0"], "bar_x1": b["x1"], "bar_y": b["y"], "is_arrow": b["is_arrow"], "arrow_side": b["arrow_side"]})
    unbound = [labels[i] for i in range(len(labels)) if i not in used_l]
    return bound, unbound


def parse_count_token(txt: str) -> tuple[int, str] | None:
    clean = txt.replace(" ", "")
    if re.fullmatch(r"\d+(?:\+\d+)*", clean):
        return sum(int(x) for x in clean.split("+")), clean
    return None


def extract_header_floor(spans: list[dict[str, Any]], anchors: dict[str, float]) -> tuple[str, str]:
    """從 PDF 頁首標題（如 '桃園黃龍段  3FL-A棟梁  施工圖'）偵測並正規化樓層"""
    row_h = anchors.get("row_h") or 10.0
    cutoff_y = (anchors["斷面列"] - row_h * 0.3) if anchors.get("斷面列", 0.0) > 0 else 42.0
    hdr_spans = sorted([s for s in spans if s["yc"] < cutoff_y], key=lambda z: (round(z["yc"] / 8.0), z["x0"]))
    header_text = " ".join(s["text"] for s in hdr_spans).strip()
    m = re.search(r"(?<![A-Za-z0-9])(B\d+FL?|\d+FL?|R\d*FL?|RHF|PRF)(?![A-Za-z0-9])", header_text, re.I)
    if not m:
        return header_text, ""
    fl = m.group(1).upper().replace("FL", "F")
    return header_text, fl


def parse_page(page: fitz.Page, building: str, page_no: int, prev_page_res: dict[str, Any] | None = None) -> dict[str, Any]:
    spans = extract_spans(page)
    anchors = find_anchor_rows(spans)
    row_h = anchors["row_h"]
    header_text, detected_floor = extract_header_floor(spans, anchors)

    left_spans = [s for s in spans if s["x0"] <= anchors["label_x1"] + 5.0]
    sheet_code, axis_name = "", ""
    for s in left_spans:
        if s["size"] >= 11.0 and re.fullmatch(r"[xyXY]\d+[a-zA-Z]?", s["text"]):
            sheet_code = s["text"]
        elif anchors["上搭接"] <= s["yc"] <= anchors["箍筋尺寸"] and s["size"] >= 7.5 and re.fullmatch(r"[XYxy]\d+[a-zA-Z0-9\-\(\)']*", s["text"]):
            axis_name = s["text"]
    if not axis_name:
        for s in left_spans:
            if anchors["上層支數"] <= s["yc"] <= anchors["下層支數"] and "Bold" in s["font"] and len(s["text"]) <= 12:
                axis_name = s["text"]
                break

    sec_labels = [s for s in spans if s["text"] == "斷面" and abs(s["yc"] - anchors["斷面列"]) < row_h * 1.2]
    if not sec_labels:
        return {
            "building": building, "page": page_no, "sheet_code": sheet_code, "axis": axis_name,
            "header_text": header_text, "detected_floor": detected_floor,
            "is_continuation_table_only": True, "has_virtual_left_col": False, "columns": [], "spans": [], "warnings": [],
        }

    col_bands, has_virtual_left = find_column_bands(page, anchors, spans)
    if len(col_bands) < 2:
        return {
            "building": building, "page": page_no, "sheet_code": sheet_code, "axis": axis_name,
            "header_text": header_text, "detected_floor": detected_floor,
            "is_continuation_table_only": False, "has_virtual_left_col": has_virtual_left,
            "columns": [], "spans": [], "warnings": [f"無法定位柱區間（僅找到 {len(col_bands)} 根柱線）"],
        }

    columns_info: list[dict[str, Any]] = []
    for idx_c, (cx0, cx1) in enumerate(col_bands):
        if idx_c == 0 and has_virtual_left:
            prev_col = prev_page_res["columns"][-1] if (prev_page_res and prev_page_res.get("columns")) else {}
            columns_info.append({
                "x0": cx0, "x1": cx1, "xc": (cx0 + cx1) / 2.0,
                "axis": prev_col.get("axis", "(續接前頁)"), "name": prev_col.get("name", "(續接前頁)"),
                "width": prev_col.get("width", ""), "is_virtual": True,
            })
            continue
        tol = max(6.0, row_h * 0.6)
        col_axis = " ".join(s["text"] for s in sorted(spans, key=lambda z: z["x0"]) if cx0 - tol <= s["xc"] <= cx1 + tol and abs(s["yc"] - anchors["斷面列"]) < row_h * 0.8 and s["text"] != "斷面").strip()
        col_name = " ".join(s["text"] for s in sorted(spans, key=lambda z: z["x0"]) if cx0 - tol <= s["xc"] <= cx1 + tol and abs(s["yc"] - anchors["梁號列"]) < row_h * 0.65).strip()
        col_width = " ".join(s["text"] for s in sorted(spans, key=lambda z: z["x0"]) if cx0 - tol <= s["xc"] <= cx1 + tol and abs(s["yc"] - anchors["跨距"]) < row_h * 0.65).strip()
        columns_info.append({"x0": cx0, "x1": cx1, "xc": (cx0 + cx1) / 2.0, "axis": col_axis, "name": col_name, "width": col_width, "is_virtual": False})

    tbl_x0, tbl_x1 = columns_info[0]["x0"], columns_info[-1]["x1"]
    top_laps = find_lap_zones(page, anchors["上搭接"], row_h)
    bot_laps = find_lap_zones(page, anchors["下搭接"], row_h)

    top_y_min = anchors["上搭接"] + row_h * 0.30
    top_y_max = anchors["箍筋尺寸"] - row_h * 0.65
    bot_y_min = anchors["腰筋搭接"] + row_h * 1.35
    bot_y_max = anchors["下搭接"] - row_h * 0.25

    top_labels = parse_bar_labels(spans, top_y_min - row_h * 0.25, top_y_max, tbl_x0, tbl_x1, row_h)
    top_bars_raw = merge_collinear_split_bars(extract_rebar_segments(page, top_y_min, top_y_max, tbl_x0, tbl_x1, row_h), top_labels, row_h)
    top_bound, top_unbound = bind_labels_to_bars(top_labels, top_bars_raw, row_h)

    bot_labels = parse_bar_labels(spans, bot_y_min - row_h * 0.25, bot_y_max, tbl_x0, tbl_x1, row_h)
    bot_bars_raw = merge_collinear_split_bars(extract_rebar_segments(page, bot_y_min, bot_y_max, tbl_x0, tbl_x1, row_h), bot_labels, row_h)
    bot_bound, bot_unbound = bind_labels_to_bars(bot_labels, bot_bars_raw, row_h)

    warnings: list[str] = []
    if top_unbound:
        warnings.append(f"上層有 {len(top_unbound)} 筆標籤未綁定到線段: {[u['raw'] for u in top_unbound]}")
    if bot_unbound:
        warnings.append(f"下層有 {len(bot_unbound)} 筆標籤未綁定到線段: {[u['raw'] for u in bot_unbound]}")

    cross_page_top_through = 0
    cross_page_bot_through = 0
    if has_virtual_left:
        left_edge = columns_info[0]["x1"]
        cross_page_top_through = sum(b["qty"] for b in top_bound if b["bar_x0"] <= left_edge + 6.0 and not b["tag"])
        cross_page_bot_through = sum(b["qty"] for b in bot_bound if b["bar_x0"] <= left_edge + 6.0 and not b["tag"])

    beam_spans: list[dict[str, Any]] = []
    for i in range(len(columns_info) - 1):
        lc, rc = columns_info[i], columns_info[i + 1]
        sx0, sx1 = lc["x1"], rc["x0"]
        sw = sx1 - sx0
        if sw < 20.0:
            continue

        def row_texts(y_target: float, tol_ratio: float = 0.6) -> list[dict[str, Any]]:
            return sorted([s for s in spans if sx0 <= s["xc"] <= sx1 and abs(s["yc"] - y_target) <= row_h * tol_ratio], key=lambda z: z["x0"])

        sec_spans = [s for s in row_texts(anchors["斷面列"], 0.75) if s["text"] != "斷面"]
        sec_str = " ".join(s["text"] for s in sec_spans).strip()
        all_sec_m = re.findall(r"(\d{2,3})\s*[xX×\*]\s*(\d{2,3})", sec_str)
        if all_sec_m:
            sec_w, sec_h = int(all_sec_m[-1][0]), int(all_sec_m[-1][1])
            sec_note = sec_str if len(all_sec_m) > 1 or re.search(r"[\u4e00-\u9fff]", sec_str) else ""
        else:
            sec_w, sec_h, sec_note = None, None, sec_str

        beam_name = " ".join(s["text"] for s in row_texts(anchors["梁號列"], 0.65)).strip()
        span_len_str = "".join(s["text"] for s in row_texts(anchors["跨距"], 0.65)).strip()

        top_parsed_cnts = [c for c in (parse_count_token(s["text"]) for s in row_texts(anchors["上層支數"], 0.65)) if c is not None]
        top_cnt_list, top_cnt_raw = [c[0] for c in top_parsed_cnts], [c[1] for c in top_parsed_cnts]

        bot_parsed_cnts = [c for c in (parse_count_token(s["text"]) for s in row_texts(anchors["下層支數"], 0.65)) if c is not None]
        bot_cnt_list, bot_cnt_raw = [c[0] for c in bot_parsed_cnts], [c[1] for c in bot_parsed_cnts]

        top_lap_texts = [s["text"].strip() for s in row_texts(anchors["上搭接"], 0.75)]
        bot_lap_texts = [s["text"].strip() for s in row_texts(anchors["下搭接"], 0.75)]
        top_has_neg_lap = any(re.fullmatch(r"-\d+", t) for t in top_lap_texts)
        bot_has_neg_lap = any(re.fullmatch(r"-\d+", t) for t in bot_lap_texts)

        # 放寬向上搜尋視窗至「上搭接」下緣，修復如 G102 主筋號數方框略偏上而漏抓
        main_y_min = anchors["上搭接"] + row_h * 0.20
        main_y_max = anchors["箍筋尺寸"] + row_h * 0.35
        main_rebar_cands = [
            s for s in spans
            if sx0 <= s["xc"] <= sx1
            and main_y_min <= s["yc"] <= main_y_max
            and s["size"] >= row_h * 0.78
            and not any(ch in s["text"] for ch in ("(", ")", "=", "x", "X"))
            and (
                re.fullmatch(r"#\s*\d+", s["text"].strip())
                or s["text"].strip() == "#"
                or re.fullmatch(r"\d{1,2}", s["text"].strip())
            )
        ]
        direct_rb = [s for s in main_rebar_cands if re.fullmatch(r"#\s*\d+", s["text"].strip())]
        if direct_rb:
            # 優先取字級最大且最接近箍筋尺寸列之主筋標示
            best_rb = max(direct_rb, key=lambda z: (round(z["size"], 1), -abs(z["yc"] - anchors["箍筋尺寸"])))
            main_rebar = re.sub(r"\s+", "", best_rb["text"])
        else:
            main_rebar_txt = "".join(s["text"] for s in sorted(main_rebar_cands, key=lambda z: (z["x0"], z["y0"])))
            m_rb = re.search(r"#\s*(\d+)", main_rebar_txt)
            main_rebar = f"#{m_rb.group(1)}" if m_rb else main_rebar_txt

        stir_items = [s for s in row_texts(anchors["箍筋尺寸"], 0.65) if not (s["size"] >= row_h * 0.85 and re.fullmatch(r"#\s*\d+", s["text"]))]
        stir_raw = " ".join(s["text"] for s in stir_items).strip()
        stir_matches = re.findall(r"#\s*(\d+)\s*\(\s*(\d+)\s*[xX×]\s*(\d+)\s*\)\s*([\ue000-\uf8ff]*)", stir_raw)
        stirrups_parsed = [{"size": f"#{m[0]}", "w": int(m[1]), "h": int(m[2]), "pua_count": len(m[3])} for m in stir_matches]

        spc_row = row_texts(anchors["箍筋間距"], 0.75)
        spc_tokens = [s for s in spc_row if "@" in s["text"]]
        dbl_tokens = [s for s in spc_row if "雙" in s["text"]]
        spc_items, spc_detail = [], []
        for st in spc_tokens:
            is_dbl = any(st["x0"] - 4.0 <= dt["xc"] <= st["x1"] + row_h * 2.5 for dt in dbl_tokens)
            spc_items.append(st["text"] + ("(雙)" if is_dbl else ""))
            spc_detail.append({"spacing": st["text"], "sets": 2 if is_dbl else 1, "xc": round(st["xc"], 1)})

        web_raw = " ".join(s["text"] for s in row_texts(anchors["腰筋搭接"], 0.7)).strip()
        web_size_m = re.search(r"#\s*(\d+)", web_raw)
        web_layout_m = re.search(r"(?<!\d)([1-9])\s*[xX]\s*([1-9])(?!\d)", web_raw)
        web_qty_m = re.search(r"\d{2,4}\s*x\s*(\d+)", web_raw)
        web_parsed = {
            "raw": web_raw,
            "size": f"#{web_size_m.group(1)}" if web_size_m else "",
            "layout": f"{web_layout_m.group(1)}x{web_layout_m.group(2)}" if web_layout_m else "",
            "bar_count": (int(web_layout_m.group(1)) * int(web_layout_m.group(2))) if web_layout_m else (int(web_qty_m.group(1)) if web_qty_m else 0),
        }

        def calc_section_counts(bound_bars: list[dict[str, Any]], laps: list[tuple[float, float]], layer: str) -> dict[str, Any]:
            span_laps = [(a, b) for a, b in laps if a >= sx0 - 3 and b <= sx1 + 3]

            def count_at_x(xq: float, exclude_anchor_tails: bool = True) -> tuple[int, list[str], list[str]]:
                total, details, tails = 0, [], []
                for b in bound_bars:
                    if b["bar_x0"] - 1.5 <= xq <= b["bar_x1"] + 1.5:
                        if exclude_anchor_tails and layer == "bot":
                            is_left_tail = (
                                b["bar_x0"] < lc["x0"] - 4.0 and b["bar_x1"] < sx0 + sw * 0.22
                                and not any(la - 2.0 <= b["bar_x1"] <= lb + 2.0 for la, lb in span_laps if (la + lb) / 2.0 < sx0 + sw * 0.40)
                            )
                            is_right_tail = (
                                b["bar_x1"] > rc["x1"] + 4.0 and b["bar_x0"] > sx1 - sw * 0.22
                                and not any(la - 2.0 <= b["bar_x0"] <= lb + 2.0 for la, lb in span_laps if (la + lb) / 2.0 > sx1 - sw * 0.40)
                            )
                            if is_left_tail or is_right_tail:
                                tails.append(f"{b['raw']}({b['bar_x0']:.0f}..{b['bar_x1']:.0f})")
                                continue
                        total += b["qty"]
                        details.append(f"{b['raw']}({b['bar_x0']:.0f}..{b['bar_x1']:.0f})")
                return total, details, tails

            if layer == "bot":
                left_laps = [(a, b) for a, b in span_laps if (a + b) / 2.0 < sx0 + sw * 0.38]
                x_left = (left_laps[0][0] - 3.0) if (left_laps and (left_laps[0][0] - sx0) > 6.0) else (sx0 + min(12.0, sw * 0.08))
                right_laps = [(a, b) for a, b in span_laps if (a + b) / 2.0 > sx1 - sw * 0.38]
                x_right = (right_laps[-1][1] + 3.0) if (right_laps and (sx1 - right_laps[-1][1]) > 6.0) else (sx1 - min(12.0, sw * 0.08))
            else:
                x_left = sx0 + min(12.0, sw * 0.08)
                for la, lb in span_laps:
                    if la <= x_left <= lb:
                        x_left = max(sx0 + 2.0, la - 3.0)
                x_right = sx1 - min(12.0, sw * 0.08)
                for la, lb in span_laps:
                    if la <= x_right <= lb:
                        x_right = min(sx1 - 2.0, lb + 3.0)

            x_mid = (sx0 + sx1) / 2.0
            mid_lap = next(((la, lb) for la, lb in span_laps if la - 2.0 <= x_mid <= lb + 2.0), None)

            c_left, d_left, t_left = count_at_x(x_left)
            c_right, d_right, t_right = count_at_x(x_right)
            if mid_lap is not None:
                c_ml, d_ml, _ = count_at_x(mid_lap[0] - 3.0)
                c_mr, d_mr, _ = count_at_x(mid_lap[1] + 3.0)
                c_mid = min(c_ml, c_mr)
                mid_note = f"跨中搭接區左緣={c_ml}, 右緣={c_mr}" + (" [搭接左右支數不等!]" if c_ml != c_mr else "")
                d_mid = d_ml if c_ml <= c_mr else d_mr
                mid_both = [c_ml, c_mr]
            else:
                c_mid, d_mid, _ = count_at_x(x_mid)
                mid_note, mid_both = "", [c_mid, c_mid]

            return {
                "counts": [c_left, c_mid, c_right], "mid_both_sides": mid_both, "mid_note": mid_note,
                "anchor_tails": {"left": t_left, "right": t_right},
                "details": {"left": d_left, "mid": d_mid, "right": d_right},
            }

        top_geom = calc_section_counts(top_bound, top_laps, "top")
        bot_geom = calc_section_counts(bot_bound, bot_laps, "bot")

        def calc_end_bars(bound_bars: list[dict[str, Any]], col: dict[str, Any], side: str) -> dict[str, Any]:
            ae_qty = ac_qty = through_qty = other_end_qty = 0
            ae_items, ac_items, through_items = [], [], []
            for b in bound_bars:
                tag = b["tag"]
                if side == "left":
                    if b["bar_x1"] <= col["x1"] + 4.0 or b["bar_x0"] > col["x1"] + 12.0:
                        continue
                    if (col.get("is_virtual") and not tag) or b["bar_x0"] < col["x0"] - 4.0:
                        through_qty += b["qty"]
                        through_items.append(b["raw"])
                    else:
                        is_ae = ("e" in tag) and (b["arrow_side"] in ("left", "both", None) or tag == "ee")
                        is_ac = ("c" in tag) and not is_ae
                        if is_ae:
                            ae_qty += b["qty"]; ae_items.append(b["raw"])
                        elif is_ac:
                            ac_qty += b["qty"]; ac_items.append(b["raw"])
                        else:
                            other_end_qty += b["qty"]
                else:
                    if b["bar_x0"] >= col["x0"] - 4.0 or b["bar_x1"] < col["x0"] - 12.0:
                        continue
                    if b["bar_x1"] > col["x1"] + 4.0:
                        through_qty += b["qty"]
                        through_items.append(b["raw"])
                    else:
                        is_ae = ("e" in tag) and (b["arrow_side"] in ("right", "both", None) or tag == "ee")
                        is_ac = ("c" in tag) and not is_ae
                        if is_ae:
                            ae_qty += b["qty"]; ae_items.append(b["raw"])
                        elif is_ac:
                            ac_qty += b["qty"]; ac_items.append(b["raw"])
                        else:
                            other_end_qty += b["qty"]
            return {"ae": ae_qty, "ac": ac_qty, "through": through_qty, "other_end": other_end_qty, "ae_items": ae_items, "ac_items": ac_items, "through_items": through_items}

        beam_spans.append({
            "building": building, "page": page_no, "sheet_code": sheet_code, "axis": axis_name,
            "span_idx": i + 1, "beam_name": beam_name, "span_len": span_len_str,
            "section_raw": f"{sec_w}X{sec_h}" if (sec_w and sec_h) else sec_str, "section_note": sec_note,
            "width": sec_w, "depth": sec_h, "main_rebar": main_rebar,
            "table_top_counts": top_cnt_list, "table_top_raw": top_cnt_raw,
            "table_bot_counts": bot_cnt_list, "table_bot_raw": bot_cnt_raw,
            "top_has_neg_lap": top_has_neg_lap, "bot_has_neg_lap": bot_has_neg_lap,
            "geom_top": top_geom, "geom_bot": bot_geom,
            "stirrup_raw": stir_raw, "stirrups": stirrups_parsed,
            "stirrup_spacings": spc_items, "stirrup_detail": spc_detail,
            "web_rebar": web_parsed,
            "left_end": {"col_axis": lc["axis"], "col_name": lc["name"], "top": calc_end_bars(top_bound, lc, "left"), "bot": calc_end_bars(bot_bound, lc, "left")},
            "right_end": {"col_axis": rc["axis"], "col_name": rc["name"], "top": calc_end_bars(top_bound, rc, "right"), "bot": calc_end_bars(bot_bound, rc, "right")},
        })

    if has_virtual_left and prev_page_res and prev_page_res.get("spans"):
        last_prev = prev_page_res["spans"][-1]
        if cross_page_top_through > 0:
            last_prev["geom_top"]["cross_page_added"] = cross_page_top_through
            if len(last_prev["table_top_counts"]) == 3 and last_prev["geom_top"]["counts"][2] + cross_page_top_through == last_prev["table_top_counts"][2]:
                last_prev["geom_top"]["counts"][2] += cross_page_top_through
            if len(last_prev["table_top_counts"]) == 3 and last_prev["geom_top"]["mid_both_sides"][1] + cross_page_top_through == last_prev["table_top_counts"][1]:
                last_prev["geom_top"]["mid_both_sides"][1] += cross_page_top_through
                last_prev["geom_top"]["counts"][1] = min(last_prev["geom_top"]["mid_both_sides"])
            last_prev["right_end"]["top"]["through"] += cross_page_top_through
        if cross_page_bot_through > 0:
            last_prev["geom_bot"]["cross_page_added"] = cross_page_bot_through
            if len(last_prev["table_bot_counts"]) == 3 and last_prev["geom_bot"]["counts"][2] + cross_page_bot_through == last_prev["table_bot_counts"][2]:
                last_prev["geom_bot"]["counts"][2] += cross_page_bot_through
            last_prev["right_end"]["bot"]["through"] += cross_page_bot_through

    return {
        "building": building, "page": page_no, "sheet_code": sheet_code, "axis": axis_name,
        "header_text": header_text, "detected_floor": detected_floor,
        "is_continuation_table_only": False, "has_virtual_left_col": has_virtual_left,
        "columns": columns_info, "spans": beam_spans, "warnings": warnings,
    }


def parse_shop_pdfs(pdf_specs: list[tuple[str, Path]]) -> dict[str, list[dict[str, Any]]]:
    """解析多個棟別的施工圖 PDF，回傳 {building_label: [page_dict, ...]}"""
    results: dict[str, list[dict[str, Any]]] = {}
    for label, pdf_path in pdf_specs:
        if not pdf_path.exists():
            raise FileNotFoundError(f"找不到施工圖 PDF: {pdf_path}")
        doc = fitz.open(str(pdf_path))
        pages = []
        prev_res = None
        for idx, page in enumerate(doc, start=1):
            res = parse_page(page, label, idx, prev_res)
            pages.append(res)
            if not res["is_continuation_table_only"]:
                prev_res = res
        results[label] = pages
        span_cnt = sum(len(p["spans"]) for p in pages)
        warn_cnt = sum(len(p["warnings"]) for p in pages)
        print(f"[parse_shop_pdf] {label} ({pdf_path.name}): {len(doc)} 頁, {span_cnt} 梁跨, 警告 {warn_cnt}")
    return results


def main() -> int:
    parser = argparse.ArgumentParser(description="解析鋼筋梁施工圖 PDF（向量與幾何追蹤）")
    parser.add_argument("--pdf", action="append", required=True, help="格式 '棟別=PDF路徑' 或單純 'PDF路徑'（可多次指定）")
    parser.add_argument("--output", "-o", required=True, help="輸出 JSON 路徑")
    args = parser.parse_args()

    specs: list[tuple[str, Path]] = []
    for item in args.pdf:
        if "=" in item:
            lbl, p = item.split("=", 1)
            specs.append((lbl.strip(), Path(p.strip())))
        else:
            p = Path(item.strip())
            specs.append((p.stem, p))

    data = parse_shop_pdfs(specs)
    out_p = Path(args.output)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[parse_shop_pdf] 已輸出 -> {out_p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
