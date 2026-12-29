# -*- coding: utf-8 -*-
"""
通用柱鋼筋施工圖 PDF 解析器與高解析裁圖工具 (rebar-column-audit)
支援單一 PDF（自動識別頁內棟別）或多個「棟別=路徑」PDF 輸入，解析每根柱之：
- 頁碼、序號、棟別、柱編號、柱長寬 (W x D)
- 表頭主筋規格、箍筋摘要、表頭繫筋排數
- 主筋明細表（各列號數、長度、支數、異徑母套筒如 母10、加總支數）
- 固定箍（上層縮柱固定箍或樓版固定箍）、本層主外箍、斜向拉筋、直／橫繫筋
- 右側立面參數（本層樓高、梁柱接頭高、表單圍束區長、次層樓高、四段間距與顆數、合計箍筋數）
- 並裁切每根柱之 full / top（上半主表） / sec（下半斷面）高解析 PNG 供視覺複檢與 PDF 報告使用。
"""

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

import fitz


def extract_spans(page: fitz.Page) -> list[dict[str, Any]]:
    """擷取 PDF 單頁所有文字區塊與座標"""
    spans: list[dict[str, Any]] = []
    for b in page.get_text("dict").get("blocks", []):
        if b.get("type") != 0:
            continue
        for line in b.get("lines", []):
            for s in line.get("spans", []):
                t = s.get("text", "").strip()
                if not t:
                    continue
                x0, y0, x1, y1 = s["bbox"]
                spans.append({
                    "text": t, "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                    "xc": (x0 + x1) / 2.0, "yc": (y0 + y1) / 2.0,
                    "size": s.get("size", 0.0),
                })
    return spans


def norm_floor(raw: str) -> str:
    """正規化樓層字串（如 '3' -> '3F'、'2fl' -> '2F'、'b1f' -> 'B1F'）"""
    fl = str(raw or "").strip().upper().replace("FL", "F")
    if not fl:
        return ""
    if re.fullmatch(r"\d+", fl):
        return f"{fl}F"
    return fl


def _parse_int_len(val: str) -> int:
    """自長度欄位文字安全擷取整數 cm"""
    t = str(val or "").strip()
    if re.fullmatch(r"\d+", t):
        return int(t)
    m = re.search(r"(\d+)", t)
    return int(m.group(1)) if m else 0


def extract_page_floor(spans: list[dict[str, Any]], full_text: str, source_name: str = "") -> str:
    """
    辨識單頁柱施工圖所屬樓層：
    1. 優先讀取左側標題欄『樓層』文字正下方之樓層字串
    2. 次之比對左側標題欄或全文之 '3F-柱' 樣式
    3. 最後退回以檔名辨識樓層
    """
    left_labels = [
        s for s in spans
        if s["x0"] < 140 and 180 <= s["yc"] <= 265 and "樓層" in s["text"]
    ]
    for lb in sorted(left_labels, key=lambda z: z["yc"]):
        below = sorted(
            [
                s for s in spans
                if s["x0"] < 140
                and (lb["yc"] + 6.0 <= s["yc"] <= lb["yc"] + 40.0)
                and re.fullmatch(r"(B\d+FL?|\d+FL?|R\d*FL?|PRF|RHF)", s["text"].strip(), re.IGNORECASE)
            ],
            key=lambda z: (z["yc"], z["x0"]),
        )
        if below:
            return norm_floor(below[0]["text"])

    left_txt = " ".join(s["text"] for s in spans if s["x0"] < 150)
    for txt in (left_txt, full_text):
        m = re.search(r"(B\d+FL?|\d+FL?|R\d*FL?|PRF|RHF)\s*[-－—]\s*柱", txt, re.IGNORECASE)
        if m:
            return norm_floor(m.group(1))

    if source_name:
        m_fn = re.search(
            r"(?:^|[^A-Za-z0-9])(B\d+FL?|\d+FL?|R\d*FL?|PRF|RHF)(?![A-Za-z0-9])",
            source_name,
            re.IGNORECASE,
        )
        if m_fn:
            return norm_floor(m_fn.group(1))
    return ""


def parse_column_page(
    page: fitz.Page,
    page_no: int,
    crop_dir: Path | None = None,
    default_building: str = "",
    source_name: str = "",
) -> dict[str, Any]:
    """解析柱施工圖單頁並選擇性輸出裁切 PNG"""
    spans = extract_spans(page)
    full_text = page.get_text("text")
    pdf_floor = extract_page_floor(spans, full_text, source_name)

    def spans_in(x0: float, x1: float, y0: float, y1: float) -> list[dict[str, Any]]:
        return sorted(
            [s for s in spans if x0 <= s["xc"] <= x1 and y0 <= s["yc"] <= y1],
            key=lambda z: (round(z["yc"] / 4.0), z["x0"]),
        )

    # 1. 基本表頭：柱號、序號、棟別
    col_id_cands = spans_in(300, 470, 12, 62)
    col_id = ""
    for s in col_id_cands:
        m = re.search(r"\b(C\d{1,4}[a-zA-Z]?)\b", s["text"])
        if m:
            col_id = m.group(1)
            break
    if not col_id:
        m = re.search(r"\b(C\d{1,4}[a-zA-Z]?)\b", full_text)
        col_id = m.group(1) if m else f"P{page_no}"

    seq_cands = spans_in(185, 255, 15, 55)
    seq_no = seq_cands[0]["text"] if seq_cands else ""

    bldg_m = re.search(r"([A-Z]棟)", full_text)
    if bldg_m:
        building = bldg_m.group(1)
    elif default_building:
        building = default_building
    else:
        building = "A棟" if col_id.startswith("C1") else ("B棟" if col_id.startswith("C2") else "全區")

    # 2. 柱長寬 (W x D)
    sec_str = " ".join(s["text"] for s in spans_in(180, 245, 56, 74)).replace(" ", "")
    m_sec = re.search(r"(\d{2,3})[xX×](\d{2,3})", sec_str)
    col_w = int(m_sec.group(1)) if m_sec else None
    col_h = int(m_sec.group(2)) if m_sec else None

    # 3. 表頭主筋 (#8 -24) 與箍筋摘要 (#4@10, #4@10)
    hdr_rb_str = " ".join(s["text"] for s in spans_in(245, 320, 56, 74)).replace(" ", "")
    m_rb = re.search(r"#(\d+)-(\d+)", hdr_rb_str)
    hdr_rebar_size = f"#{m_rb.group(1)}" if m_rb else ""
    hdr_rebar_qty = int(m_rb.group(2)) if m_rb else None

    hdr_stir_spcs = [s["text"] for s in spans_in(335, 432, 56, 74) if "@" in s["text"]]
    hdr_ties = [
        int(m.group(1))
        for s in spans_in(240, 335, 70, 92)
        for m in [re.search(r"x\s*(\d+)", s["text"])]
        if m
    ]

    # 4. 右側高程與樓高參數
    def right_param(y_min: float, y_max: float) -> int | None:
        toks = [s["text"] for s in spans_in(470, 520, y_min, y_max) if re.fullmatch(r"\d+", s["text"])]
        return int(toks[0]) if toks else None

    floor_h = right_param(58, 72)
    joint_h = right_param(72, 85)
    confine_h = right_param(84, 97)
    next_floor_h = right_param(96, 110)

    # 5. 解析主筋表與箍筋／繫筋明細表
    y_main_hdr = next((s["yc"] for s in spans if s["text"] == "主筋" and 95 <= s["yc"] <= 135), 116.0)
    y_stir_hdr = next((s["yc"] for s in spans if s["text"] == "箍筋" and 300 <= s["yc"] <= 370), 341.0)

    row_anchors = sorted(
        [
            s for s in spans
            if 138 <= s["x0"] <= 180 and y_main_hdr + 4 <= s["yc"] <= 405 and re.fullmatch(r"#\d+", s["text"])
        ],
        key=lambda z: z["yc"],
    )

    main_bars: list[dict[str, Any]] = []
    fixed_stirrups: list[dict[str, Any]] = []
    diag_ties: list[dict[str, Any]] = []
    outer_stirrups: list[dict[str, Any]] = []
    straight_ties: list[dict[str, Any]] = []

    for ra in row_anchors:
        yc = ra["yc"]
        sz = ra["text"]
        row_s = sorted(
            [s for s in spans if 138 <= s["xc"] <= 430 and abs(s["yc"] - yc) <= 5.5],
            key=lambda z: z["x0"],
        )
        shape_txt = " ".join(s["text"] for s in row_s if 178 <= s["xc"] < 252)
        col_a = " ".join(s["text"] for s in row_s if 250 <= s["xc"] < 295).replace(" ", "")
        col_b = " ".join(s["text"] for s in row_s if 295 <= s["xc"] < 325).replace(" ", "")
        col_qty = " ".join(s["text"] for s in row_s if 325 <= s["xc"] < 358).replace(" ", "")
        col_totlen = " ".join(s["text"] for s in row_s if 358 <= s["xc"] < 396).replace(" ", "")

        is_main = (ra["x0"] < 155.0) and (yc < y_stir_hdr - 5) and (int(sz[1:]) >= 6)

        if is_main:
            m_mu = re.search(r"母(\d+)", shape_txt)
            qty_v = int(col_qty) if re.fullmatch(r"\d+", col_qty) else 0
            a_int = _parse_int_len(col_a)
            b_int = _parse_int_len(col_b)
            tot_int = _parse_int_len(col_totlen)
            vert_len = max(a_int, b_int) if max(a_int, b_int) > 0 else tot_int
            len_v = b_int if re.fullmatch(r"\d+", col_b) else (tot_int if re.fullmatch(r"\d+", col_totlen) else 0)
            main_bars.append({
                "size": sz,
                "coupler_mother": f"#{m_mu.group(1)}" if m_mu else "",
                "a_len": col_a,
                "b_len": len_v,
                "vert_len": vert_len,
                "qty": qty_v,
                "total_len": col_totlen,
                "y": round(yc, 1),
            })
        else:
            ranks = int(col_b) if re.fullmatch(r"\d+", col_b) else 1
            layers = int(col_qty) if re.fullmatch(r"\d+", col_qty) else 0
            m_wh = re.match(r"^(\d+)[xX×](\d+)$", col_a)
            if m_wh:
                item = {
                    "size": sz, "w": int(m_wh.group(1)), "h": int(m_wh.group(2)),
                    "dim": f"{m_wh.group(1)}x{m_wh.group(2)}", "ranks": ranks, "layers": layers,
                    "total_len": col_totlen, "y": round(yc, 1),
                }
                if yc < y_stir_hdr:
                    fixed_stirrups.append(item)
                else:
                    outer_stirrups.append(item)
            elif re.fullmatch(r"\d+", col_a):
                item = {
                    "size": sz, "length": int(col_a), "ranks": ranks, "layers": layers,
                    "total_len": col_totlen, "y": round(yc, 1),
                }
                if yc < y_stir_hdr:
                    diag_ties.append(item)
                else:
                    straight_ties.append(item)

    # 6. 右側立面箍筋段落統計
    right_zone = spans_in(490, 565, 175, 420)
    fixed_note_m = re.search(r"固定箍\*(\d+)", " ".join(s["text"] for s in right_zone))
    fixed_note_qty = int(fixed_note_m.group(1)) if fixed_note_m else 0

    elev_spcs = sorted([s for s in right_zone if "@" in s["text"]], key=lambda z: z["yc"])
    elev_cnts = sorted([s for s in right_zone if re.fullmatch(r"\d+", s["text"]) and s["xc"] >= 505], key=lambda z: z["yc"])
    elev_segments: list[dict[str, Any]] = []
    for sp_s in elev_spcs:
        near_cnt = [c for c in elev_cnts if 2.0 <= (c["yc"] - sp_s["yc"]) <= 22.0]
        cnt_v = int(near_cnt[0]["text"]) if near_cnt else None
        elev_segments.append({"spec": sp_s["text"], "count": cnt_v, "y": round(sp_s["yc"], 1)})

    tot_stir_m = re.search(r"合計箍筋數\s*=\s*(\d+)", full_text)
    total_stirrup_reported = int(tot_stir_m.group(1)) if tot_stir_m else None

    main_qty_sum = sum(m["qty"] for m in main_bars)
    main_sizes = sorted(set(m["size"] for m in main_bars))
    mother_coupler_map: dict[str, int] = {}
    for m in main_bars:
        if m["coupler_mother"]:
            mother_coupler_map[m["coupler_mother"]] = mother_coupler_map.get(m["coupler_mother"], 0) + m["qty"]

    # 7. 輸出高解析裁切圖（full / top 上半主表 / sec 下半斷面）
    full_png = top_png = sec_png = ""
    if crop_dir is not None:
        crop_dir.mkdir(parents=True, exist_ok=True)
        r = page.rect
        p_full = crop_dir / f"{col_id}_full.png"
        p_top = crop_dir / f"{col_id}_top.png"
        p_sec = crop_dir / f"{col_id}_sec.png"
        page.get_pixmap(dpi=160).save(str(p_full))
        page.get_pixmap(dpi=220, clip=fitz.Rect(r.x0 + 10, r.y0 + 5, r.x1 - 10, r.y0 + r.height * 0.505)).save(str(p_top))
        page.get_pixmap(dpi=180, clip=fitz.Rect(145, 425, 560, 815)).save(str(p_sec))
        full_png, top_png, sec_png = str(p_full), str(p_top), str(p_sec)

    return {
        "page": page_no,
        "source_pdf": source_name,
        "pdf_floor": pdf_floor,
        "seq": seq_no,
        "building": building,
        "col_id": col_id,
        "width": col_w,
        "depth": col_h,
        "section_raw": f"{col_w}x{col_h}" if (col_w and col_h) else sec_str,
        "hdr_rebar_size": hdr_rebar_size,
        "hdr_rebar_qty": hdr_rebar_qty,
        "hdr_stirrup_spcs": hdr_stir_spcs,
        "hdr_ties": hdr_ties,
        "floor_h": floor_h,
        "joint_h": joint_h,
        "confine_h": confine_h,
        "next_floor_h": next_floor_h,
        "main_bars": main_bars,
        "main_qty_sum": main_qty_sum,
        "main_sizes": main_sizes,
        "mother_couplers": mother_coupler_map,
        "fixed_stirrups": fixed_stirrups,
        "fixed_note_qty": fixed_note_qty,
        "diag_ties": diag_ties,
        "diag_tie_count": sum(d["ranks"] for d in diag_ties),
        "outer_stirrups": outer_stirrups,
        "straight_ties": straight_ties,
        "elev_segments": elev_segments,
        "total_stirrup_reported": total_stirrup_reported,
        "full_png": full_png,
        "top_png": top_png,
        "sec_png": sec_png,
    }


def parse_shop_pdfs(
    pdf_specs: list[tuple[str, Path]],
    crop_dir: Path | None = None,
) -> list[dict[str, Any]]:
    """批次解析一或多份柱施工圖 PDF，每項格式為 (預設棟別標籤, PDF路徑)"""
    all_cols: list[dict[str, Any]] = []
    for default_bldg, pdf_path in pdf_specs:
        if not pdf_path.exists():
            raise FileNotFoundError(f"找不到柱施工圖 PDF：{pdf_path}")
        try:
            doc = fitz.open(str(pdf_path))
        except Exception as exc:
            raise RuntimeError(f"無法開啟柱施工圖 PDF：{pdf_path} ({exc})") from exc
        try:
            for idx, page in enumerate(doc, start=1):
                rec = parse_column_page(
                    page=page,
                    page_no=idx,
                    crop_dir=crop_dir,
                    default_building=default_bldg,
                    source_name=pdf_path.name,
                )
                all_cols.append(rec)
        finally:
            doc.close()
    return all_cols


def _split_spec(spec: str) -> tuple[str, Path]:
    """支援 'A棟=C:\\path\\file.pdf' 或純 'C:\\path\\file.pdf'"""
    if "=" in spec and not Path(spec).exists():
        bldg, p_str = spec.split("=", 1)
        return bldg.strip(), Path(p_str.strip())
    return "", Path(spec.strip())


def main() -> int:
    ap = argparse.ArgumentParser(description="通用柱鋼筋施工圖 PDF 解析器")
    ap.add_argument("--shop-pdf", action="append", required=True, help="施工圖 PDF（可重複，支援 '棟別=路徑'）")
    ap.add_argument("--crop-dir", default="", help="高解析裁圖輸出資料夾（選填）")
    ap.add_argument("--out-json", required=True, help="解析結果 JSON 輸出路徑")
    args = ap.parse_args()

    specs = [_split_spec(s) for s in args.shop_pdf]
    crop_dir = Path(args.crop_dir) if args.crop_dir else None
    cols = parse_shop_pdfs(specs, crop_dir=crop_dir)

    out_p = Path(args.out_json)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(cols, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[OK] 已解析 {len(cols)} 頁柱施工圖 -> {out_p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
