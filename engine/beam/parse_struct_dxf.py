# -*- coding: utf-8 -*-
"""
通用結構設計圖 DXF 解析器
支援任意樓層（如 B2F, B1F, 1F, 2F, 3F...15F, R1F, RHF），適用於傳統 RC 與 SRC 建築：
- 解析任意多份梁配筋表 DXF（S4A 等）：以「邊界線 / 14」水平線段精準界定梁格邊界，
  擷取涵蓋目標樓層的每一支梁之斷面、主筋號數、上/下層左中右支數、箍筋號數/間距/組數（單箍/雙箍）。
- 解析結構平面圖 DXF（S1A 等）與選用之檢料流水號圖 DXF，取得目標樓層平面梁編號清單。
"""

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

import ezdxf

FLOOR_ORDER = [
    "B6F", "B5F", "B4F", "B3F", "B2F", "B1F",
    "1F", "2F", "3F", "4F", "5F", "6F", "7F", "8F", "9F", "10F",
    "11F", "12F", "13F", "14F", "15F", "16F", "17F", "18F", "19F", "20F",
    "21F", "22F", "23F", "24F", "25F", "26F", "27F", "28F", "29F", "30F",
    "R1F", "R2F", "R3F", "RF", "PR", "PRF", "PH1", "PH2", "RHF",
]


def norm_floor(token: str) -> str:
    t = token.upper().replace("FL", "F").strip()
    if re.fullmatch(r"\d+", t):
        t = t + "F"
    return t


def floor_rank(token: str) -> int | None:
    t = norm_floor(token)
    return FLOOR_ORDER.index(t) if t in FLOOR_ORDER else None


def floor_spec_includes(floor_str: str, target_floor: str) -> bool:
    """判斷結構圖樓層標示（如 '2F', '2F~15F', '1F~5F', '2F,4F'）是否包含 target_floor"""
    r_target = floor_rank(target_floor)
    if r_target is None:
        return norm_floor(target_floor) in norm_floor(floor_str)
    s = floor_str.upper().replace("FL", "F").strip()
    for part in re.split(r"[,、/]", s):
        part = part.strip()
        if not part:
            continue
        if "~" in part or "-" in part:
            bounds = re.split(r"[~-]", part)
            if len(bounds) == 2:
                r_a, r_b = floor_rank(bounds[0]), floor_rank(bounds[1])
                if r_a is not None and r_b is not None and min(r_a, r_b) <= r_target <= max(r_a, r_b):
                    return True
        else:
            if floor_rank(part) == r_target:
                return True
    return False


def parse_beam_title(txt: str, target_floor: str) -> dict[str, Any] | None:
    s = " ".join(txt.strip().split())
    m = re.match(
        r"^([A-Za-z0-9,~/-]+)\s+([A-Za-z][A-Za-z0-9a-z\-\']*)\s*\(\s*(\d+)\s*[xX×\*]\s*(\d+)\s*\)$",
        s,
    )
    if not m:
        return None
    floor_str, beam_name, w_s, h_s = m.group(1), m.group(2), m.group(3), m.group(4)
    return {
        "floor_spec": floor_str,
        "matches_floor": floor_spec_includes(floor_str, target_floor),
        "beam_name": beam_name,
        "width": int(w_s),
        "depth": int(h_s),
        "section_raw": f"{w_s}x{h_s}",
        "raw_title": s,
    }


def parse_rebar_token(txt: str) -> tuple[int, str] | None:
    s = txt.replace(" ", "")
    m = re.match(r"^(\d+)-?#(\d+)$", s)
    return (int(m.group(1)), f"#{m.group(2)}") if m else None


def parse_stirrup_token(txt: str) -> dict[str, Any] | None:
    s = txt.replace(" ", "")
    m = re.match(r"^(?:(\d+)-)?(\d+(?:\.\d+)?)?#(\d+)@(\d+)$", s)
    if not m:
        return None
    qty = int(m.group(1)) if m.group(1) else None
    sets = float(m.group(2)) if m.group(2) else 1.0
    if sets.is_integer():
        sets = int(sets)
    return {
        "raw": s, "qty": qty, "sets": sets,
        "size": f"#{m.group(3)}", "spacing": f"@{m.group(4)}", "spacing_val": int(m.group(4)),
    }


def collect_dxf_texts(
    doc: ezdxf.document.Drawing,
    expand_inserts: bool = False,
    max_depth: int = 6,
) -> list[dict[str, Any]]:
    """收集 DXF 文字；當 expand_inserts=True 時以矩陣遞迴展開圖塊（INSERT）內文字與屬性"""
    out: list[dict[str, Any]] = []

    def append_entity_text(entity: Any, mat: Any) -> None:
        et = entity.dxftype()
        if et == "TEXT":
            txt = entity.dxf.text.strip()
            p = entity.dxf.insert
        elif et == "MTEXT":
            txt = entity.plain_text().strip()
            p = entity.dxf.insert
        else:
            return
        if not txt:
            return
        if mat is not None:
            p = mat.transform((float(p.x), float(p.y), 0.0))
        out.append({"x": float(p.x), "y": float(p.y), "text": txt, "layer": entity.dxf.layer})

    def walk_entities(entities: Any, mat: Any = None, depth: int = 0) -> None:
        if depth > max_depth:
            return
        for e in entities:
            t = e.dxftype()
            if t in ("TEXT", "MTEXT"):
                append_entity_text(e, mat)
            elif expand_inserts and t == "INSERT":
                try:
                    # 讀取圖塊屬性文字（ATTRIB 已為外層座標系，僅需套用外層 mat）
                    for att in e.attribs:
                        txt = att.dxf.text.strip()
                        if not txt:
                            continue
                        ap = att.dxf.insert
                        if mat is not None:
                            ap = mat.transform((float(ap.x), float(ap.y), 0.0))
                        out.append({"x": float(ap.x), "y": float(ap.y), "text": txt, "layer": att.dxf.layer})
                except Exception:
                    pass
                try:
                    blk = doc.blocks.get(e.dxf.name)
                    if blk is not None:
                        # ezdxf Matrix44 為列向量慣例：先套用內層圖塊轉換再套用外層轉換
                        ins_mat = e.matrix44()
                        next_mat = ins_mat if mat is None else (ins_mat @ mat)
                        walk_entities(blk, next_mat, depth + 1)
                except Exception:
                    pass

    walk_entities(doc.modelspace())
    return out


def collect_beam_border_hlines(doc: ezdxf.document.Drawing) -> list[tuple[float, float, float, str]]:
    """收集梁配筋表中的梁頂/梁底水平邊界線（圖層 '邊界線' 或 '14' 或任何寬度 120..950 的水平框線）"""
    raw = []
    for e in doc.modelspace():
        ly = e.dxf.layer
        if ly not in ("邊界線", "14"):
            continue
        t = e.dxftype()
        if t == "LINE":
            p1, p2 = e.dxf.start, e.dxf.end
            if abs(p1.y - p2.y) <= 1.5 and abs(p2.x - p1.x) >= 60.0:
                raw.append(((p1.y + p2.y) / 2.0, min(p1.x, p2.x), max(p1.x, p2.x), ly))
        elif t == "LWPOLYLINE":
            pts = list(e.get_points("xy"))
            for i in range(len(pts) - 1):
                (x1, y1), (x2, y2) = pts[i], pts[i + 1]
                if abs(y1 - y2) <= 1.5 and abs(x2 - x1) >= 60.0:
                    raw.append(((y1 + y2) / 2.0, min(x1, x2), max(x1, x2), ly))

    raw.sort(key=lambda z: (z[3], round(z[0] / 2.0), z[1]))
    merged: list[tuple[float, float, float, str]] = []
    for y, x0, x1, ly in raw:
        if merged and merged[-1][3] == ly and abs(merged[-1][0] - y) <= 1.5 and x0 <= merged[-1][2] + 2.0:
            py, px0, px1, ply = merged[-1]
            merged[-1] = ((py + y) / 2.0, min(px0, x0), max(px1, x1), ply)
        else:
            merged.append((y, x0, x1, ly))
    return merged


def parse_schedule_dxf(dxf_path: Path, target_floor: str, source_tag: str | None = None) -> list[dict[str, Any]]:
    """解析單一結構梁配筋表 DXF，回傳涵蓋 target_floor 的所有梁規格"""
    doc = ezdxf.readfile(str(dxf_path))
    texts = collect_dxf_texts(doc)
    hlines = collect_beam_border_hlines(doc)
    tag = source_tag or dxf_path.stem

    all_titles = []
    for t in texts:
        parsed = parse_beam_title(t["text"], target_floor)
        if parsed:
            all_titles.append({**t, **parsed})

    all_titles.sort(key=lambda z: (round(z["y"] / 40.0), z["x"]))
    rows: list[list[dict[str, Any]]] = []
    for it in all_titles:
        if not rows or abs(it["y"] - rows[-1][0]["y"]) > 40.0:
            rows.append([it])
        else:
            rows[-1].append(it)

    beams: list[dict[str, Any]] = []
    for row in rows:
        row.sort(key=lambda z: z["x"])
        for idx, item in enumerate(row):
            if not item["matches_floor"]:
                continue
            bx, by = item["x"], item["y"]

            cand_hl = [
                (x0, x1, y - by, ly)
                for (y, x0, x1, ly) in hlines
                if (by + 80.0 <= y <= by + 175.0) and (x0 - 20.0 <= bx <= x1 + 20.0) and (150.0 <= x1 - x0 <= 950.0)
            ]
            used_hl = bool(cand_hl)
            if cand_hl:
                cell_x0 = min(c[0] for c in cand_hl)
                cell_x1 = max(c[1] for c in cand_hl)
                if idx > 0:
                    cell_x0 = max(cell_x0, row[idx - 1]["x"] + 20.0)
                if idx + 1 < len(row):
                    cell_x1 = min(cell_x1, row[idx + 1]["x"] - 20.0)
            else:
                # 梁標題基準點約位於梁格左起 35%~38% 處，依同列相鄰標題間距 62% 動態切分並設安全上下限
                if idx > 0:
                    gap_l = bx - row[idx - 1]["x"]
                    cell_x0 = max(bx - 340.0, row[idx - 1]["x"] + gap_l * 0.62)
                else:
                    cell_x0 = bx - 340.0
                if idx + 1 < len(row):
                    gap_r = row[idx + 1]["x"] - bx
                    cell_x1 = min(bx + 540.0, bx + gap_r * 0.62)
                else:
                    cell_x1 = bx + 540.0

            x_lo = (cell_x0 + 8.0) if used_hl else cell_x0
            x_hi = (cell_x1 - 5.0) if used_hl else cell_x1
            cell_texts = [
                t for t in texts
                if (x_lo <= t["x"] <= x_hi)
                and (by + 30.0 <= t["y"] <= by + 225.0)
                and (parse_rebar_token(t["text"]) is not None or parse_stirrup_token(t["text"]) is not None)
            ]

            top_items, bot_items, stir_items = [], [], []
            for ct in cell_texts:
                dy = ct["y"] - by
                rb = parse_rebar_token(ct["text"])
                st = parse_stirrup_token(ct["text"])
                if st is not None:
                    stir_items.append({**ct, **st, "dy": dy})
                elif rb is not None:
                    qty, size = rb
                    if dy >= 130.0:
                        top_items.append({**ct, "qty": qty, "size": size, "dy": dy})
                    elif dy <= 105.0:
                        bot_items.append({**ct, "qty": qty, "size": size, "dy": dy})

            def group_lr_mid(items: list[dict[str, Any]]) -> tuple[list[int], list[str], list[str], bool]:
                if not items:
                    return [], [], [], False
                items.sort(key=lambda z: (z["x"], -z["y"]))
                cols: list[list[dict[str, Any]]] = []
                for it in items:
                    if not cols or abs(it["x"] - cols[-1][0]["x"]) > 45.0:
                        cols.append([it])
                    else:
                        cols[-1].append(it)
                counts, raw_exprs, sizes = [], [], []
                for col in cols:
                    counts.append(sum(z["qty"] for z in col))
                    raw_exprs.append("+".join(str(z["qty"]) for z in col))
                    sizes.extend(z["size"] for z in col)
                mid_unspec = False
                if len(counts) == 1:
                    counts = [counts[0], counts[0], counts[0]]
                    raw_exprs = [raw_exprs[0], raw_exprs[0], raw_exprs[0]]
                elif len(counts) == 2:
                    mid_unspec = True
                    c_mid = min(counts[0], counts[1])
                    e_mid = raw_exprs[0] if counts[0] <= counts[1] else raw_exprs[1]
                    counts = [counts[0], c_mid, counts[1]]
                    raw_exprs = [raw_exprs[0], e_mid, raw_exprs[1]]
                return counts, raw_exprs, sorted(set(sizes)), mid_unspec

            top_cnts, top_exprs, top_sizes, top_mid_unspec = group_lr_mid(top_items)
            bot_cnts, bot_exprs, bot_sizes, bot_mid_unspec = group_lr_mid(bot_items)

            stir_items.sort(key=lambda z: z["x"])
            stir_list = [stir_items[0], stir_items[0], stir_items[0]] if len(stir_items) == 1 else stir_items

            beams.append({
                "source": tag,
                "beam_name": item["beam_name"],
                "floor_spec": item["floor_spec"],
                "raw_title": item["raw_title"],
                "width": item["width"],
                "depth": item["depth"],
                "section_raw": item["section_raw"],
                "main_rebar_sizes": sorted(set(top_sizes + bot_sizes)),
                "top_counts": top_cnts, "top_exprs": top_exprs, "top_mid_unspecified": top_mid_unspec,
                "bot_counts": bot_cnts, "bot_exprs": bot_exprs, "bot_mid_unspecified": bot_mid_unspec,
                "stirrups": [
                    {"raw": s["raw"], "qty": s["qty"], "sets": s["sets"], "size": s["size"], "spacing": s["spacing"], "spacing_val": s["spacing_val"]}
                    for s in stir_list
                ],
                "coord": [round(bx, 1), round(by, 1)],
                "cell_x": [round(cell_x0, 1), round(cell_x1, 1)],
            })
    return beams


def parse_plan_dxf(dxf_path: Path, target_floor: str, is_single_floor_file: bool = False) -> list[dict[str, Any]]:
    """
    從結構平面圖 DXF（或多層合圖如 S1A-01，或單層檢料流水號圖）擷取目標樓層之梁編號清單。
    自動遞迴展開 INSERT 圖塊，並支援單層與多層合標（如 '3F~5F'、'11,14F'、'2F 縮柱層'）。
    """
    if not dxf_path.exists():
        raise FileNotFoundError(f"找不到平面圖 DXF: {dxf_path}")
    try:
        doc = ezdxf.readfile(str(dxf_path))
    except Exception as exc:
        raise RuntimeError(f"無法讀取平面圖 DXF: {dxf_path} ({exc})") from exc

    texts = collect_dxf_texts(doc, expand_inserts=True)
    main_beam_layers = ("TC-TB", "TC-TG", "TB", "TG", "BEAM", "梁編號", "梁")
    beam_name_pat = re.compile(r"(?:[BGbg]|FB|FG|CB|CG|WB|SB)\d+[a-zA-Z0-9]*")
    floor_hdr_pat = re.compile(
        r"^((?:B\d+F?|\d+F?|R\d*F?|RHF|PRF)(?:\s*[,、/~-]\s*(?:B\d+F?|\d+F?|R\d*F?|RHF|PRF))*)(?:\s*[\u4e00-\u9fff]*)$"
    )

    y_min, y_max = -1e12, 1e12
    x_min, x_max = -1e12, 1e12

    if not is_single_floor_file:
        tf = norm_floor(target_floor)
        fl_pts: list[tuple[float, float, str, str]] = []
        for t in texts:
            first_line = t["text"].splitlines()[0].strip().upper()
            m_fl = floor_hdr_pat.match(first_line)
            if not m_fl:
                continue
            spec = m_fl.group(1)
            # 須包含 F 或 RHF/PRF，避免誤抓純數字或梁號（如 B101）
            if not ("F" in spec or spec in ("RHF", "PRF")):
                continue
            fl_pts.append((t["x"], t["y"], spec, t["layer"]))

        # 優先選取出現最多樓層標記的圖層（避免散落於註記圖層的文字干擾）
        if fl_pts:
            layer_counts: dict[str, int] = {}
            for _, _, _, ly in fl_pts:
                layer_counts[ly] = layer_counts.get(ly, 0) + 1
            best_layer = max(layer_counts.items(), key=lambda kv: kv[1])[0]
            best_pts = [p for p in fl_pts if p[3] == best_layer]
            if any(floor_spec_includes(spec, tf) for _, _, spec, _ in best_pts):
                active_pts = best_pts
            else:
                active_pts = fl_pts

            # 至少存在 2 個不同位置的樓層標記才執行切層；否則視為單層圖掃描全圖
            unique_pos = {(round(x / 500.0), round(y / 500.0)) for x, y, _, _ in active_pts}
            target_pts = [p for p in active_pts if floor_spec_includes(p[2], tf)]
            if len(unique_pos) >= 2 and target_pts:
                x_cur, y_cur, _, _ = sorted(target_pts, key=lambda z: (z[1], z[0]))[0]
                same_col = [p for p in active_pts if abs(p[0] - x_cur) <= 2000.0]
                below = [p[1] for p in same_col if p[1] < y_cur - 1500.0]
                above = [p[1] for p in same_col if p[1] > y_cur + 1500.0]
                y_min = (max(below) + y_cur) / 2.0 if below else (y_cur - 6000.0)
                y_max = (min(above) + y_cur) / 2.0 if above else (y_cur + 6000.0)

                # 若同一 Y 帶有多欄樓層標記（水平排版，如 11,14F 與 12,13F），依左右鄰標記中點切 X
                same_row = [p for p in active_pts if abs(p[1] - y_cur) <= 1500.0]
                left_xs = [p[0] for p in same_row if p[0] < x_cur - 1500.0]
                right_xs = [p[0] for p in same_row if p[0] > x_cur + 1500.0]
                if left_xs or right_xs:
                    x_min = (max(left_xs) + x_cur) / 2.0 if left_xs else -1e12
                    x_max = (min(right_xs) + x_cur) / 2.0 if right_xs else 1e12
                else:
                    # 純垂直排版：以該 Y 帶主力梁圖層實際分布範圍 + 500 餘裕決定 X 範圍（自動排除遠處圖說表）
                    band_beam_xs = [
                        t["x"] for t in texts
                        if y_min <= t["y"] <= y_max
                        and t["layer"] in main_beam_layers
                        and beam_name_pat.fullmatch(t["text"].strip())
                    ]
                    if len(band_beam_xs) >= 3:
                        x_min = min(band_beam_xs) - 500.0
                        x_max = max(band_beam_xs) + 500.0

    plan_beams = []
    for t in texts:
        if not (y_min <= t["y"] <= y_max and x_min <= t["x"] <= x_max):
            continue
        if not is_single_floor_file and t["layer"] not in main_beam_layers:
            continue
        tok = t["text"].strip()
        if not beam_name_pat.fullmatch(tok):
            continue
        plan_beams.append({
            "beam_name": tok,
            "layer": t["layer"],
            "x": round(t["x"], 1),
            "y": round(t["y"], 1),
        })
    return plan_beams


def main() -> int:
    parser = argparse.ArgumentParser(description="解析結構設計圖 DXF（梁配筋表與結構平面圖）")
    parser.add_argument("--floor", required=True, help="目標樓層，例如 2F、5F、B1F")
    parser.add_argument("--schedule", action="append", required=True, help="梁配筋表 DXF（可多次指定，如 S4A-01 / A01 / B01）")
    parser.add_argument("--plan", default=None, help="結構平面圖 DXF（如 S1A-01，選用）")
    parser.add_argument("--num-plan", default=None, help="單層檢料流水號圖 DXF（如 2FL梁-流水號.dxf，選用）")
    parser.add_argument("--output", "-o", required=True, help="輸出 JSON 路徑")
    args = parser.parse_args()

    schedules = []
    for sp in args.schedule:
        p = Path(sp)
        res = parse_schedule_dxf(p, args.floor)
        print(f"[parse_struct_dxf] {p.name}: 解析 {len(res)} 筆 {args.floor} 梁配筋")
        schedules.extend(res)

    plan_beams = parse_plan_dxf(Path(args.plan), args.floor, is_single_floor_file=False) if args.plan else []
    num_beams = parse_plan_dxf(Path(args.num_plan), args.floor, is_single_floor_file=True) if args.num_plan else []
    print(f"[parse_struct_dxf] 平面圖梁標註: 結構平面圖={len(plan_beams)} 筆, 流水號圖={len(num_beams)} 筆")

    out_p = Path(args.output)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(
        json.dumps({"floor": norm_floor(args.floor), "schedules": schedules, "plan_beams": plan_beams, "num_plan_beams": num_beams}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"[parse_struct_dxf] 已輸出 -> {out_p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
