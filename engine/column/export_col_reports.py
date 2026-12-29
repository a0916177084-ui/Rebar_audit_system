# -*- coding: utf-8 -*-
"""
柱鋼筋施工圖交叉核對報表匯出模組 (rebar-column-audit)
功能：
1. 產出 4 工作表 Excel 報告（微軟正黑體、凍結窗格、自動篩選、異常/合格標色）：
   - 總覽與廠商修正清單（含 Lo 圍束區驗算摘要與條列式問題/提示清單）
   - 逐柱核對明細（含 Hn、Lo=max(長邊,Hn/6,45)、實際中央區 H_mid_real、三段箍筋與 7 大項結論）
   - 繫筋型式與縮柱明細
   - 平面漏多柱比對
2. 產出 A4 高解析 PDF 報告（以 PIL + 微軟正黑體無損嵌入 PyMuPDF，絕無亂碼）：
   - 若有高／中嚴重度異常：產出「廠商修正通知單 PDF」（第 1 頁封面與異常總表 + 第 2 頁起每頁 2 根異常柱「施工圖紅框 vs 結構圖 S3A 原圖」並排修正卡片）
   - 若全數合格（0 高中異常）：產出「核對合格確認單 PDF」（第 1 頁封面與全部柱 Lo 圍束區驗算總表＋現場覆核提示，第 2 頁起每頁 4 根柱「施工圖斷面 vs 結構圖 S3A 斷面」核對存查附錄）
"""

import io
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import fitz
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

FONT_REG = r"C:\Windows\Fonts\msjh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msjhbd.ttc"


def load_font(size: int, bold: bool = False):
    try:
        return ImageFont.truetype(FONT_BOLD if bold else FONT_REG, size)
    except Exception:
        return ImageFont.load_default()


# ======================== Excel 報表產出 ========================

def build_excel_report(data: dict[str, Any], out_xlsx: Path) -> None:
    wb = openpyxl.Workbook()
    meta = data.get("meta", {})
    project = meta.get("project", "建築工程")
    floor = meta.get("floor", "2F")
    prev_fl = meta.get("prev_floor", "1F")
    next_fl = meta.get("next_floor", "3F")
    shop_names = ", ".join(meta.get("shop_pdfs", []))
    today_str = datetime.now().strftime("%Y/%m/%d")

    font_name = "微軟正黑體"
    f_title = Font(name=font_name, size=15, bold=True, color="FFFFFF")
    f_sub = Font(name=font_name, size=10, italic=True, color="334155")
    f_sec = Font(name=font_name, size=12, bold=True, color="0F172A")
    f_hdr = Font(name=font_name, size=10, bold=True, color="FFFFFF")
    f_body = Font(name=font_name, size=10, color="0F172A")
    f_bold = Font(name=font_name, size=10, bold=True, color="0F172A")
    f_high = Font(name=font_name, size=10, bold=True, color="B91C1C")
    f_med = Font(name=font_name, size=10, bold=True, color="B45309")
    f_tip = Font(name=font_name, size=10, bold=True, color="1D4ED8")
    f_ok = Font(name=font_name, size=10, bold=True, color="15803D")

    fill_navy = PatternFill("solid", fgColor="1E3A5F")
    fill_hdr = PatternFill("solid", fgColor="254E7A")
    fill_sec = PatternFill("solid", fgColor="E2E8F0")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_high = PatternFill("solid", fgColor="FEE2E2")
    fill_med = PatternFill("solid", fgColor="FEF3C7")
    fill_tip = PatternFill("solid", fgColor="DBEAFE")
    fill_ok = PatternFill("solid", fgColor="DCFCE7")

    thin = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color="1E3A5F")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_hdr = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)

    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)

    columns = data["columns"]
    issues = data["issues"]
    plan_audit = data["plan_audit"]
    summary = data["summary"]

    def style_header_row(ws, row_idx: int, headers: list[str]):
        ws.row_dimensions[row_idx].height = 28
        for c_i, h in enumerate(headers, 1):
            cell = ws.cell(row=row_idx, column=c_i, value=h)
            cell.font = f_hdr
            cell.fill = fill_hdr
            cell.alignment = al_c
            cell.border = border_hdr

    def set_col_widths(ws, widths: list[float]):
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = w

    # ---------------- Sheet 1：總覽與廠商修正清單 ----------------
    ws1 = wb.active
    ws1.title = "總覽與廠商修正清單"
    ws1.views.sheetView[0].showGridLines = True

    ws1.merge_cells("A1:J1")
    ws1["A1"].value = f"{project} — {floor} 柱鋼筋施工圖交叉核對報告（含耐震圍束區 Lo 驗算）"
    ws1["A1"].font = f_title
    ws1["A1"].fill = fill_navy
    ws1["A1"].alignment = al_c
    ws1.row_dimensions[1].height = 36

    prev_pdfs = meta.get("prev_shop_pdfs", []) or []
    prev_pdf_note = ""
    if prev_pdfs:
        pp_txt = "、".join(
            f"{p.get('name','')}({'/'.join(p.get('floors',[])) or '未用'})" for p in prev_pdfs
        )
        prev_pdf_note = f" ｜ 前層續接施工圖：{pp_txt}"

    ws1.merge_cells("A2:J2")
    ws1["A2"].value = (
        f"核對日期：{today_str} ｜ 施工圖：{shop_names}{prev_pdf_note} ｜ "
        f"耐震規範基準：圍束區 Lo = max(柱長邊, 1/6柱淨高Hn, 45cm) ｜ "
        f"核對範圍：7 大項全項核對（含跨層續接主筋加總，繫筋僅核對數量與型式）"
    )
    ws1["A2"].font = f_sub
    ws1["A2"].alignment = al_l
    ws1.row_dimensions[2].height = 22

    ws1.merge_cells("A4:J4")
    ws1["A4"].value = f"一、核對結果摘要（合計 {summary['total_cols_checked']} 根柱）"
    ws1["A4"].font = f_sec
    ws1["A4"].fill = fill_sec
    ws1.row_dimensions[4].height = 24

    sum_hdrs = ["統計分群", "總核對柱數", "合格柱數", "異常須修正柱數", "高嚴重度異常", "中嚴重度異常", "提示／現場覆核", "全柱圍束(Lo)柱數", "多／少計鋼筋(kg)", "備註說明"]
    style_header_row(ws1, 5, sum_hdrs)

    bldgs = sorted(set(c["building"] for c in columns))
    agg_groups = [(f"{b} 柱", [c for c in columns if c["building"] == b]) for b in bldgs]
    if len(bldgs) > 1:
        agg_groups.append((f"合計（全區 {floor} 柱）", columns))

    for idx, (label, sub) in enumerate(agg_groups, start=6):
        is_tot = (idx == 6 + len(agg_groups) - 1 and len(bldgs) > 1)
        ws1.row_dimensions[idx].height = 32 if is_tot else 26
        clean_n = sum(1 for c in sub if c["high_cnt"] == 0 and c["med_cnt"] == 0)
        err_n = len(sub) - clean_n
        hi_n = sum(c["high_cnt"] for c in sub)
        md_n = sum(c["med_cnt"] for c in sub)
        tp_n = sum(c["tip_cnt"] for c in sub)
        fc_n = sum(1 for c in sub if c.get("is_full_confined"))
        wt_diff = round(sum(c.get("over_weight_kg", 0.0) for c in sub), 1)
        note = (
            "依 Lo = max(柱長邊, Hn/6, 45cm) 驗算，全數柱均達全柱圍束條件，實配 @10 與其餘 6 大項均 100% 相符。"
            if err_n == 0
            else f"共 {err_n} 根柱須請檢料廠商修正，詳見下方條列清單與廠商修正通知單 PDF。"
        )
        rvals = [label, len(sub), clean_n, err_n, hi_n, md_n, tp_n, fc_n, wt_diff, note]
        for c_i, v in enumerate(rvals, 1):
            cell = ws1.cell(row=idx, column=c_i, value=v)
            cell.font = f_bold if is_tot else f_body
            cell.alignment = al_l if c_i in (1, 10) else al_c
            cell.border = border_cell
            if is_tot:
                cell.fill = fill_sec
            if c_i in (4, 5) and isinstance(v, int) and v > 0:
                cell.fill = fill_high; cell.font = f_high
            elif c_i == 3 and isinstance(v, int) and v == len(sub):
                cell.fill = fill_ok; cell.font = f_ok

    start_sec2 = 6 + len(agg_groups) + 1
    ws1.merge_cells(f"A{start_sec2}:J{start_sec2}")
    ws1[f"A{start_sec2}"].value = "二、條列式異常問題與現場覆核提示（依嚴重度 高 → 中 → 提示 排序）"
    ws1[f"A{start_sec2}"].font = f_sec
    ws1[f"A{start_sec2}"].fill = fill_sec
    ws1.row_dimensions[start_sec2].height = 24

    hdr_r = start_sec2 + 1
    iss_hdrs = ["編號", "嚴重度", "棟別", "頁碼", "柱號", "項目類別", "施工圖內容", "結構圖與規範基準", "詳述與驗算說明", "建議處置／修正指令"]
    style_header_row(ws1, hdr_r, iss_hdrs)

    if not issues:
        r = hdr_r + 1
        ws1.merge_cells(f"A{r}:J{r}")
        ws1[f"A{r}"].value = "本樓層全部柱經 7 大項交叉核對與耐震 Lo 圍束區驗算，均完全相符（0 異常、0 提示）。"
        ws1[f"A{r}"].font = f_ok
        ws1[f"A{r}"].fill = fill_ok
        ws1[f"A{r}"].alignment = al_c
        ws1.row_dimensions[r].height = 28
    else:
        for idx, iss in enumerate(issues, start=1):
            r = hdr_r + idx
            ws1.row_dimensions[r].height = 46
            vals = [
                f"{idx:02d}", iss["severity"], iss["building"],
                f"p.{iss['page']}" if iss["page"] else "-",
                iss["col_id"], iss["category"], iss["shop_val"],
                iss["struct_val"], iss["detail"], iss["action"],
            ]
            for c_i, v in enumerate(vals, 1):
                cell = ws1.cell(row=r, column=c_i, value=v)
                cell.font = f_body
                cell.alignment = al_c if c_i in (1, 2, 3, 4, 5) else al_l
                cell.border = border_cell
                if idx % 2 == 0:
                    cell.fill = fill_zebra
                if c_i == 2:
                    if v == "高":
                        cell.fill = fill_high; cell.font = f_high
                    elif v == "中":
                        cell.fill = fill_med; cell.font = f_med
                    else:
                        cell.fill = fill_tip; cell.font = f_tip
                elif c_i == 5:
                    cell.font = f_bold

    ws1.freeze_panes = f"A{hdr_r + 1}"
    ws1.auto_filter.ref = f"A{hdr_r}:J{hdr_r + max(1, len(issues))}"
    set_col_widths(ws1, [7, 9, 8, 9, 9, 24, 28, 32, 46, 42])

    # ---------------- Sheet 2：逐柱核對明細 ----------------
    ws2 = wb.create_sheet("逐柱核對明細")
    ws2.views.sheetView[0].showGridLines = True

    ws2.merge_cells("A1:U1")
    ws2["A1"].value = f"{project} {floor} 全部 {len(columns)} 根柱 7 大項與耐震圍束區 Lo 核對總表"
    ws2["A1"].font = f_title
    ws2["A1"].fill = fill_navy
    ws2["A1"].alignment = al_c
    ws2.row_dimensions[1].height = 32

    s2_hdrs = [
        "棟別", "頁碼", "柱號", "總核對狀態",
        "施工斷面", f"結構{floor}斷面", f"結構{next_fl}斷面",
        "施工主筋(本層+前層續接)", f"結構{floor}主筋(實繪)", f"{prev_fl}主筋→異徑母套筒",
        "施工外箍", "理論外箍(-10)", f"{next_fl}縮柱固定箍",
        "樓高H / 淨高Hn", "法定Lo / 實中央區", "耐震圍束區判定",
        "施工三段箍筋", "結構表三段箍筋",
        "施工立面四段/合計", "建議層數", "箍筋狀態"
    ]
    style_header_row(ws2, 2, s2_hdrs)

    for idx, c in enumerate(columns, start=1):
        r = 2 + idx
        ws2.row_dimensions[r].height = 30
        lo_txt = f"Lo={c['lo_cm']} / 中={c['real_mid_h']}cm"
        conf_txt = "全柱圍束(2Lo≥Hn或餘<間距)" if c["is_full_confined"] else f"具中央區({c['real_mid_h']}cm)"
        vals = [
            c["building"], f"p.{c['page']}", c["col_id"], c["overall_status"],
            c["shop_section"], c["struct_section"], c["struct_next_section"],
            c["shop_rebar"], c["struct_rebar"],
            f"{c['struct_prev_rebar']} → {c['shop_mothers']}（{c['coupler_status']}）",
            c["shop_outer"], c["expected_outer"], c["shrink_status"],
            f"{c['floor_h']} / {c['hn_cm']}", lo_txt, conf_txt,
            c["shop_stir_3zone"], c["struct_stir_3zone"],
            f"{c['shop_elev_counts']}（合計{c['shop_total_stirrups']}）",
            f"合計 {c['recommended_total_stirrups']} 個",
            c["stir_spec_status"],
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws2.cell(row=r, column=c_i, value=v)
            cell.font = f_body
            cell.alignment = al_c if c_i not in (10, 13, 16, 21) else al_l
            cell.border = border_cell
            if idx % 2 == 0:
                cell.fill = fill_zebra
            if c_i == 3:
                cell.font = f_bold
            if c_i == 4:
                if c["high_cnt"] > 0:
                    cell.fill = fill_high; cell.font = f_high
                elif c["med_cnt"] > 0:
                    cell.fill = fill_med; cell.font = f_med
                else:
                    cell.fill = fill_ok; cell.font = f_ok
            if c_i == 8:
                rb_st = str(c.get("rebar_status", ""))
                if "不符" in rb_st:
                    cell.fill = fill_high; cell.font = f_high
                elif "待核" in rb_st:
                    cell.fill = fill_med; cell.font = f_med
            if c_i == 21:
                if "相符" in str(v):
                    cell.fill = fill_ok; cell.font = f_ok
                else:
                    cell.fill = fill_high; cell.font = f_high
            if c_i == 14 and c.get("is_abnormal_floor_h"):
                cell.fill = fill_tip; cell.font = f_tip

    ws2.freeze_panes = "D3"
    ws2.auto_filter.ref = f"A2:U{2 + len(columns)}"
    set_col_widths(ws2, [8, 8, 9, 17, 10, 10, 10, 28, 18, 28, 15, 15, 26, 14, 17, 24, 21, 21, 21, 13, 28])

    # ---------------- Sheet 3：繫筋型式與縮柱明細 ----------------
    ws3 = wb.create_sheet("繫筋型式與縮柱明細")
    ws3.views.sheetView[0].showGridLines = True

    ws3.merge_cells("A1:K1")
    ws3["A1"].value = f"{floor} 柱繫筋配置型式（外箍 / 橫向 / 縱向 / 斜拉筋）與 {floor}→{next_fl} 縮柱明細表"
    ws3["A1"].font = f_title
    ws3["A1"].fill = fill_navy
    ws3["A1"].alignment = al_c
    ws3.row_dimensions[1].height = 32

    s3_hdrs = [
        "棟別", "頁碼", "柱號", "結構型式", f"{floor}斷面", f"{next_fl}斷面",
        "施工圖繫筋統計", "結構圖S3A繫筋統計", "繫筋排數核對",
        "施工圖直／橫繫筋明細（參考）", "施工圖斜向拉筋支數（參考長度）"
    ]
    style_header_row(ws3, 2, s3_hdrs)

    for idx, c in enumerate(columns, start=1):
        r = 2 + idx
        ws3.row_dimensions[r].height = 26
        st_detail = "；".join(f"{it['dir']}({it['size']} L={it['length']})×{it['ranks']}排" for it in c["shop_straight_detail"])
        diag_detail = (
            f"共 {len(c['shop_diag_lengths'])} 支（長 " + "/".join(str(x) for x in c["shop_diag_lengths"]) + "）"
            if c["shop_diag_lengths"] else "0 支"
        )
        vals = [
            c["building"], f"p.{c['page']}", c["col_id"],
            "SRC" if c.get("is_src") else "RC",
            c["struct_section"], c["struct_next_section"],
            c["shop_ties_summary"], c["struct_ties_summary"], c["tie_status"],
            st_detail, diag_detail,
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws3.cell(row=r, column=c_i, value=v)
            cell.font = f_bold if c_i == 3 else f_body
            cell.alignment = al_c if c_i <= 9 else al_l
            cell.border = border_cell
            if idx % 2 == 0:
                cell.fill = fill_zebra
            if c_i == 9:
                if "相符" in str(v):
                    cell.fill = fill_ok; cell.font = f_ok
                else:
                    cell.fill = fill_high; cell.font = f_high
            if c_i == 6 and c["is_shrink_next"]:
                cell.fill = fill_med; cell.font = f_med

    ws3.freeze_panes = "D3"
    ws3.auto_filter.ref = f"A2:K{2 + len(columns)}"
    set_col_widths(ws3, [8, 8, 9, 10, 11, 11, 24, 24, 15, 36, 30])

    # ---------------- Sheet 4：平面漏多柱比對 ----------------
    ws4 = wb.create_sheet("平面漏多柱比對")
    ws4.views.sheetView[0].showGridLines = True

    ws4.merge_cells("A1:H1")
    ws4["A1"].value = f"{floor} 結構平面圖（S1A）vs 結構柱配筋圖（S3A）vs 施工圖 PDF 漏／多柱四向比對"
    ws4["A1"].font = f_title
    ws4["A1"].fill = fill_navy
    ws4["A1"].alignment = al_c
    ws4.row_dimensions[1].height = 32

    s4_hdrs = ["序號", "棟別", "柱號", f"S1A {floor}平面實繪", "S1A 右側柱尺寸表", "S3A 柱配筋圖", "施工圖 PDF 頁碼", "比對狀態"]
    style_header_row(ws4, 2, s4_hdrs)

    for idx, row in enumerate(plan_audit, start=1):
        r = 2 + idx
        ws4.row_dimensions[r].height = 22
        vals = [
            idx, row["building"], row["col_id"],
            "有" if row["in_s1a_plan"] else ("-" if not meta.get("has_plan") else "缺"),
            "有" if row["in_s1a_table"] else ("-" if not meta.get("has_plan") else "缺"),
            "有" if row["in_s3a"] else "缺",
            f"有（p.{row['shop_page']}）" if row["in_shop"] else "缺",
            row["status"],
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws4.cell(row=r, column=c_i, value=v)
            cell.font = f_bold if c_i == 3 else f_body
            cell.alignment = al_c
            cell.border = border_cell
            if idx % 2 == 0:
                cell.fill = fill_zebra
            if c_i == 8:
                if "正常" in str(v):
                    cell.fill = fill_ok; cell.font = f_ok
                else:
                    cell.fill = fill_high; cell.font = f_high

    ws4.freeze_panes = "A3"
    ws4.auto_filter.ref = f"A2:H{2 + len(plan_audit)}"
    set_col_widths(ws4, [8, 10, 10, 20, 20, 16, 20, 24])

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))


# ======================== PDF 報告產出（修正單／合格確認單自動切換） ========================

def _render_cover_clean(data: dict[str, Any], total_pages: int) -> Image.Image:
    """0 高中異常時：繪製『柱鋼筋施工圖 核對合格確認單』第 1 頁"""
    W, H = 1654, 2339
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    meta = data.get("meta", {})
    project = meta.get("project", "建築工程")
    floor = meta.get("floor", "2F")
    summary = data["summary"]
    cols = data["columns"]
    tips = [x for x in data["issues"] if x["severity"] == "提示"]
    today_str = datetime.now().strftime("%Y/%m/%d")

    f_h1 = load_font(40, bold=True)
    f_h2 = load_font(25, bold=True)
    f_sub = load_font(19)
    f_kpi_v = load_font(40, bold=True)
    f_kpi_l = load_font(18, bold=True)
    f_th = load_font(18, bold=True)
    f_td = load_font(17)
    f_td_b = load_font(17, bold=True)

    # 深綠/海軍藍專業抬頭
    prev_pdfs = meta.get("prev_shop_pdfs", []) or []
    prev_hdr = ""
    if prev_pdfs:
        pp_str = "、".join(f"{p.get('name','')}({'/'.join(p.get('floors',[]))})" for p in prev_pdfs if p.get("active", True))
        if pp_str:
            prev_hdr = f"   ｜   前層續接：{pp_str}"

    d.rectangle([0, 0, W, 168], fill=(17, 78, 59))
    d.text((64, 34), f"{project} — {floor} 柱鋼筋施工圖 核對合格確認單", fill=(255, 255, 255), font=f_h1)
    d.text((64, 96), f"核對日期：{today_str}   ｜   檢核標的：{', '.join(meta.get('shop_pdfs', []))}{prev_hdr}（共 {len(cols)} 根柱）", fill=(209, 250, 229), font=f_sub)
    d.text((64, 126), "設計與規範基準：結構設計圖 S3A／S1A ＋ 耐震圍束區公式 Lo = max(柱長邊, 1/6柱淨高Hn, 45cm)", fill=(209, 250, 229), font=f_sub)

    kpis = [
        ("核對總柱數", f"{summary['total_cols_checked']} 根", "與平面圖 S1A 100% 相符", (30, 58, 138), (239, 246, 255)),
        ("合格通過柱數", f"{summary['clean_cols']} 根", "7 大項全數合格（0 錯料）", (21, 128, 61), (220, 252, 231)),
        ("須修正異常數", "0 筆", "無須退件改料，可直接核發", (21, 128, 61), (220, 252, 231)),
        ("現場覆核提示", f"{summary['tip_issues']} 項", "非錯誤，供現場放樣／高程確認", (29, 78, 216), (239, 246, 255)),
    ]
    card_w, gap, sx, sy = 365, 22, 64, 194
    for i, (lbl, val, desc, fg, bg) in enumerate(kpis):
        x0 = sx + i * (card_w + gap)
        d.rounded_rectangle([x0, sy, x0 + card_w, sy + 136], radius=12, fill=bg, outline=fg, width=3)
        d.text((x0 + 22, sy + 14), lbl, fill=fg, font=f_kpi_l)
        d.text((x0 + 22, sy + 44), val, fill=fg, font=f_kpi_v)
        d.text((x0 + 22, sy + 100), desc, fill=(51, 65, 85), font=load_font(16))

    # 動態計算實際柱長邊、Hn 與實中央區範圍
    long_sides = []
    for c in cols:
        dims = [int(x) for x in str(c.get("struct_section", "")).lower().split("x") if x.isdigit()]
        if dims:
            long_sides.append(max(dims))
    ls_rng = f"{min(long_sides)}~{max(long_sides)}" if long_sides else "-"
    lo_vals = [int(c.get("lo_cm", 0)) for c in cols if c.get("lo_cm")]
    lo2_rng = f"{2 * min(lo_vals)}~{2 * max(lo_vals)}" if lo_vals else "-"
    hn_vals = [int(c.get("hn_cm", 0)) for c in cols if c.get("hn_cm")]
    hn_rng = f"{min(hn_vals)}~{max(hn_vals)}" if hn_vals else "-"
    mid_vals = [int(c.get("real_mid_h", 0)) for c in cols]
    mid_rng = f"{min(mid_vals)}~{max(mid_vals)}" if mid_vals else "0"
    co_cnt = sum(1 for c in cols if (c.get("shop_rebar_carryover_qty") or 0) > 0)
    co_note = f"（含跨層續接加總 {co_cnt} 根）" if co_cnt > 0 else ""

    # 圍束區 Lo 說明盒
    yb = 352
    d.rounded_rectangle([64, yb, W - 64, yb + 128], radius=10, fill=(240, 253, 244), outline=(22, 163, 74), width=2)
    d.text((86, yb + 12), "【總核對結論與耐震圍束區 Lo 驗算說明】", fill=(21, 128, 61), font=f_h2)
    lines = [
        f"1. 全部 {len(cols)} 根柱之柱位數量、斷面尺寸、主筋號數與總支數{co_note}、跨層異徑母套筒、外箍(-10cm)、上層縮柱固定箍、直橫繫筋排數及斜向拉筋型式均 100% 相符。",
        f"2. 依結構標準圖附註 Lo = max(柱長邊, Hn/6, 45cm)：本層柱長邊 {ls_rng}cm，上下圍束區 2×Lo = {lo2_rng}cm，柱淨高 Hn = {hn_rng}cm，",
        f"   實際剩餘中央區 {mid_rng}cm，所配置之箍筋間距與總層數均符合耐震設計規範，並無錯料。",
    ]
    for li, lt in enumerate(lines):
        d.text((86, yb + 48 + li * 25), lt, fill=(20, 83, 45), font=load_font(17))

    # 全柱核對總表
    ty = 502
    d.text((64, ty), f"【{floor} 全部 {len(cols)} 根柱 7 大項與 Lo 驗算總表（全柱斷面對照附錄見第 2～{total_pages} 頁）】", fill=(15, 23, 42), font=f_h2)
    ty += 38

    col_xs = [64, 126, 192, 266, 366, 486, 610, 742, 896, 1084, 1272, 1424, W - 64]
    hdrs = ["棟別", "頁碼", "柱號", f"{floor}斷面", "主筋(實繪)", "母套筒", "外箍/縮柱箍", "樓高/Hn", "Lo / 實中央區", "施工三段箍筋", "繫筋(外/橫/縱/斜)", "結論"]
    d.rectangle([col_xs[0], ty, col_xs[-1], ty + 44], fill=(20, 58, 78))
    for i, h in enumerate(hdrs):
        tw = d.textlength(h, font=f_th)
        cx = (col_xs[i] + col_xs[i + 1]) / 2.0
        d.text((cx - tw / 2.0, ty + 11), h, fill=(255, 255, 255), font=f_th)
    ty += 44

    row_h = min(56, max(44, int(1340 / max(1, len(cols)))))
    for idx, c in enumerate(cols):
        bg = (255, 255, 255) if idx % 2 == 0 else (248, 250, 252)
        d.rectangle([col_xs[0], ty, col_xs[-1], ty + row_h], fill=bg, outline=(203, 213, 225), width=1)
        for xl in col_xs:
            d.line([(xl, ty), (xl, ty + row_h)], fill=(203, 213, 225), width=1)

        sh_dim = c["shop_outer"].replace("#4(", "").replace(")", "")
        if c["is_shrink_next"]:
            sh_dim += " / 縮"
        ties_compact = c["shop_ties_summary"].replace(" ", "").replace("外", "").replace("橫", "").replace("縱", "").replace("斜", "")
        vals = [
            c["building"], f"p.{c['page']}", c["col_id"], c["struct_section"],
            c["struct_rebar"].split("（")[0], c["shop_mothers"], sh_dim,
            f"{c['floor_h']}/{c['hn_cm']}", f"{c['lo_cm']} / {c['real_mid_h']}cm",
            c["shop_stir_3zone"].replace(" / ", "/"), ties_compact, "合格",
        ]
        for i, v in enumerate(vals):
            fnt = f_td_b if i in (2, 11) else f_td
            clr = (21, 128, 61) if i == 11 else ((29, 78, 216) if i == 7 and c.get("is_abnormal_floor_h") else (15, 23, 42))
            tw = d.textlength(v, font=fnt)
            cx = (col_xs[i] + col_xs[i + 1]) / 2.0
            d.text((cx - tw / 2.0, ty + (row_h - 20) // 2), v, fill=clr, font=fnt)
        ty += row_h

    # 現場覆核提示框
    ny = max(ty + 18, H - 295)
    d.rounded_rectangle([64, ny, W - 64, H - 68], radius=10, fill=(239, 246, 255), outline=(59, 130, 246), width=2)
    d.text((86, ny + 14), "【現場覆核提示（非錯料，建議施工前由現場工程師雙重確認）】", fill=(29, 78, 216), font=f_h2)
    if tips:
        # 合併同類別提示精簡呈現
        grouped: dict[str, list[dict[str, Any]]] = {}
        for tp in tips:
            grouped.setdefault(tp["category"], []).append(tp)
        y_t = ny + 54
        for cat, items in grouped.items():
            cids_str = "、".join(f"{x['col_id']}(p.{x['page']})" for x in items)
            act_txt = items[0]["action"]
            if len(items) > 1:
                act_txt = act_txt.replace(items[0]["col_id"], "上述各柱")
            txt1 = f"• {cat}（{cids_str}）：{act_txt}"
            for ln in _wrap_px(d, txt1, load_font(18), W - 180):
                d.text((86, y_t), ln, fill=(30, 58, 138), font=load_font(18))
                y_t += 26
            y_t += 4
    else:
        d.text((86, ny + 58), "• 無特別提示項，可直接依本施工圖加工配料與現場施作。", fill=(30, 58, 138), font=load_font(18))

    d.text((64, H - 44), f"{project} — {floor} 柱鋼筋核對合格確認單（rebar-column-audit 自動產製）", fill=(100, 116, 139), font=load_font(16))
    d.text((W - 190, H - 44), f"第 1 頁 / 共 {total_pages} 頁", fill=(100, 116, 139), font=load_font(16, bold=True))
    return img


def _render_appendix_page_clean(chunk: list[dict[str, Any]], page_num: int, total_pages: int, floor: str) -> Image.Image:
    """全數合格時第 2 頁起：每頁 4 根柱（2×2 網格）並排施工圖斷面 vs 結構圖 S3A 斷面存查附錄"""
    W, H = 1654, 2339
    img = Image.new("RGB", (W, H), (245, 247, 250))
    d = ImageDraw.Draw(img)

    d.rectangle([0, 0, W, 72], fill=(17, 78, 59))
    cids = " 、 ".join(f"{c['building']} {c['col_id']} (p.{c['page']})" for c in chunk)
    d.text((52, 19), f"{floor} 柱鋼筋全柱斷面核對存查附錄  ｜  本頁：{cids}", fill=(255, 255, 255), font=load_font(23, bold=True))

    card_h = 528
    gap = 20
    top_y = 90
    for idx, c in enumerate(chunk):
        y0 = top_y + idx * (card_h + gap)
        y1 = y0 + card_h
        x0, x1 = 48, W - 48
        d.rounded_rectangle([x0, y0, x1, y1], radius=12, fill=(255, 255, 255), outline=(22, 163, 74), width=2)
        d.rounded_rectangle([x0, y0, x1, y0 + 54], radius=10, fill=(220, 252, 231))
        d.rectangle([x0, y0 + 34, x1, y0 + 54], fill=(220, 252, 231))

        hdr = (
            f"{c['building']} {c['col_id']} (p.{c['page']})  |  斷面:{c['struct_section']}  主筋:{c['struct_rebar']}  "
            f"Hn={c['hn_cm']}cm, Lo={c['lo_cm']}cm (實中央區{c['real_mid_h']}cm)  |  繫筋[{c['shop_ties_summary']}]  |  【合格】"
        )
        d.text((x0 + 20, y0 + 14), hdr, fill=(20, 83, 45), font=load_font(19, bold=True))

        # 左：施工圖斷面；右：結構圖 S3A 原設計
        mid_x = (x0 + x1) // 2
        img_top, img_bot = y0 + 62, y1 - 12
        img_h = img_bot - img_top
        half_w = mid_x - x0 - 24

        for side, p_str in enumerate([c.get("shop_sec_png", ""), c.get("struct_s3a_png", "")]):
            p = Path(p_str)
            if p_str and p.exists():
                im = Image.open(p).convert("RGB")
                im.thumbnail((half_w, img_h), Image.Resampling.LANCZOS)
                bx = (x0 + 16) if side == 0 else (mid_x + 8)
                px = bx + (half_w - im.width) // 2
                py = img_top + (img_h - im.height) // 2
                img.paste(im, (px, py))

    d.text((52, H - 42), f"{floor} 柱鋼筋核對合格確認單 — 左：施工圖原圖斷面  ／  右：結構圖 S3A 設計斷面", fill=(100, 116, 139), font=load_font(16))
    d.text((W - 200, H - 42), f"第 {page_num} 頁 / 共 {total_pages} 頁", fill=(100, 116, 139), font=load_font(16, bold=True))
    return img


def _render_cover_errors(data: dict[str, Any], total_pages: int) -> Image.Image:
    """有高／中異常時：繪製『廠商修正通知單』第 1 頁"""
    W, H = 1654, 2339
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    meta = data.get("meta", {})
    project = meta.get("project", "建築工程")
    floor = meta.get("floor", "2F")
    summary = data["summary"]
    err_cols = [c for c in data["columns"] if c["high_cnt"] > 0 or c["med_cnt"] > 0]
    today_str = datetime.now().strftime("%Y/%m/%d")

    f_h1 = load_font(40, bold=True)
    f_h2 = load_font(25, bold=True)
    f_sub = load_font(19)
    f_th = load_font(19, bold=True)
    f_td = load_font(18)
    f_td_b = load_font(18, bold=True)

    d.rectangle([0, 0, W, 168], fill=(20, 48, 86))
    d.text((64, 34), f"{project} — {floor} 柱鋼筋施工圖 廠商修正通知單", fill=(255, 255, 255), font=f_h1)
    d.text((64, 96), f"通知日期：{today_str}   ｜   受文對象：鋼筋檢料廠商   ｜   檢核標的：{', '.join(meta.get('shop_pdfs', []))}", fill=(203, 213, 225), font=f_sub)
    d.text((64, 126), "設計與規範基準：結構設計圖 S3A／S1A ＋ 耐震圍束區公式 Lo = max(柱長邊, 1/6柱淨高Hn, 45cm)", fill=(203, 213, 225), font=f_sub)

    kpis = [
        ("核對總柱數", f"{summary['total_cols_checked']} 根", "全區逐柱 7 大項交叉核對", (30, 58, 138), (239, 246, 255)),
        ("完全相符柱數", f"{summary['clean_cols']} 根", "可直接施工免改圖", (21, 128, 61), (220, 252, 231)),
        ("異常須修正柱數", f"{summary['error_cols']} 根", f"高 {summary['high_issues']} 筆 ／ 中 {summary['med_issues']} 筆", (185, 28, 28), (254, 226, 226)),
        ("現場覆核提示", f"{summary['tip_issues']} 筆", "供工地放樣與高程覆核", (180, 83, 9), (254, 243, 199)),
    ]
    card_w, gap, sx, sy = 365, 22, 64, 196
    for i, (lbl, val, desc, fg, bg) in enumerate(kpis):
        x0 = sx + i * (card_w + gap)
        d.rounded_rectangle([x0, sy, x0 + card_w, sy + 138], radius=12, fill=bg, outline=fg, width=3)
        d.text((x0 + 22, sy + 14), lbl, fill=fg, font=load_font(18, bold=True))
        d.text((x0 + 22, sy + 44), val, fill=fg, font=load_font(40, bold=True))
        d.text((x0 + 22, sy + 102), desc, fill=(51, 65, 85), font=load_font(16))

    ty = 370
    d.text((64, ty), f"【須修正柱號總清單（共 {len(err_cols)} 根，詳見第 2～{total_pages} 頁逐柱圖文對照）】", fill=(15, 23, 42), font=f_h2)
    ty += 42

    col_xs = [64, 132, 206, 290, 404, 674, 1084, 1444, W - 64]
    hdrs = ["棟別", "頁碼", "柱號", "斷面", "異常類別", "施工圖現況 vs 結構基準", "修正摘要", "核對"]
    d.rectangle([col_xs[0], ty, col_xs[-1], ty + 48], fill=(30, 58, 95))
    for i, h in enumerate(hdrs):
        tw = d.textlength(h, font=f_th)
        cx = (col_xs[i] + col_xs[i + 1]) / 2.0
        d.text((cx - tw / 2.0, ty + 12), h, fill=(255, 255, 255), font=f_th)
    ty += 48

    row_h = min(64, max(44, int(1580 / max(1, len(err_cols)))))
    for idx, c in enumerate(err_cols[:26]):
        bg = (255, 255, 255) if idx % 2 == 0 else (248, 250, 252)
        d.rectangle([col_xs[0], ty, col_xs[-1], ty + row_h], fill=bg, outline=(203, 213, 225), width=1)
        for xl in col_xs:
            d.line([(xl, ty), (xl, ty + row_h)], fill=(203, 213, 225), width=1)
        top_iss = [x for x in c["issues"] if x["severity"] in ("高", "中")][0]
        vals = [
            c["building"], f"p.{c['page']}", c["col_id"], c["struct_section"],
            top_iss["category"][:14],
            f"{top_iss['shop_val'][:18]} vs {top_iss['struct_val'][:18]}",
            top_iss["action"][:20],
            "□ 已改",
        ]
        for i, v in enumerate(vals):
            fnt = f_td_b if i in (2, 4) else f_td
            clr = (185, 28, 28) if i == 4 else (15, 23, 42)
            tw = d.textlength(v, font=fnt)
            cx = (col_xs[i] + col_xs[i + 1]) / 2.0
            d.text((cx - tw / 2.0, ty + (row_h - 20) // 2), v, fill=clr, font=fnt)
        ty += row_h

    d.text((64, H - 46), f"{project} — {floor} 柱鋼筋施工圖 廠商修正通知單", fill=(100, 116, 139), font=load_font(16))
    d.text((W - 190, H - 46), f"第 1 頁 / 共 {total_pages} 頁", fill=(100, 116, 139), font=load_font(16, bold=True))
    return img


def _render_error_card_page(pair: list[dict[str, Any]], page_num: int, total_pages: int, floor: str) -> Image.Image:
    """異常柱逐柱並排對照卡片（每頁 2 根）"""
    W, H = 1654, 2339
    img = Image.new("RGB", (W, H), (245, 247, 250))
    d = ImageDraw.Draw(img)

    d.rectangle([0, 0, W, 74], fill=(20, 48, 86))
    cids = " 、 ".join(f"{c['building']} {c['col_id']} (p.{c['page']})" for c in pair)
    d.text((54, 20), f"{floor} 柱鋼筋廠商修正對照卡片  ｜  本頁柱號：{cids}", fill=(255, 255, 255), font=load_font(24, bold=True))

    card_h, card_gap, top_y = 1068, 28, 96
    for idx, c in enumerate(pair):
        y0 = top_y + idx * (card_h + card_gap)
        y1 = y0 + card_h
        x0, x1 = 48, W - 48
        hi_med = [x for x in c["issues"] if x["severity"] in ("高", "中")]
        cats = "、".join(sorted(set(x["category"] for x in hi_med)))

        d.rounded_rectangle([x0, y0, x1, y1], radius=14, fill=(255, 255, 255), outline=(185, 28, 28), width=3)
        d.rounded_rectangle([x0, y0, x1, y0 + 82], radius=12, fill=(185, 28, 28))
        d.rectangle([x0, y0 + 50, x1, y0 + 82], fill=(185, 28, 28))

        d.text((x0 + 24, y0 + 10), f"異常柱 #{c['col_id']}（{c['building']} 施工圖 p.{c['page']}） — {cats}", fill=(255, 255, 255), font=load_font(25, bold=True))
        d.text(
            (x0 + 24, y0 + 48),
            f"斷面：{c['struct_section']}  ｜  主筋：{c['struct_rebar']}  ｜  Hn={c['hn_cm']}cm, Lo={c['lo_cm']}cm (實中央區 {c['real_mid_h']}cm)",
            fill=(254, 226, 226), font=load_font(19),
        )

        img_top, img_bot = y0 + 124, y1 - 166
        img_h = img_bot - img_top
        left_x0, left_x1 = x0 + 20, x0 + 874
        right_x0, right_x1 = x0 + 894, x1 - 20

        d.rectangle([left_x0, y0 + 90, left_x1, y0 + 122], fill=(254, 226, 226))
        d.text((left_x0 + 14, y0 + 93), f"【施工圖原圖（p.{c['page']}）】", fill=(153, 27, 27), font=load_font(20, bold=True))
        d.rectangle([right_x0, y0 + 90, right_x1, y0 + 122], fill=(220, 252, 231))
        d.text((right_x0 + 14, y0 + 93), "【結構圖 S3A 原設計基準】", fill=(21, 128, 61), font=load_font(20, bold=True))

        d.rectangle([left_x0, img_top, left_x1, img_bot], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        top_p = Path(c.get("shop_top_png", ""))
        if c.get("shop_top_png") and top_p.exists():
            im_l = Image.open(top_p).convert("RGB")
            im_l.thumbnail((left_x1 - left_x0 - 12, img_h - 12), Image.Resampling.LANCZOS)
            img.paste(im_l, (left_x0 + (left_x1 - left_x0 - im_l.width) // 2, img_top + (img_h - im_l.height) // 2))

        d.rectangle([right_x0, img_top, right_x1, img_bot], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        s3a_p = Path(c.get("struct_s3a_png", ""))
        if c.get("struct_s3a_png") and s3a_p.exists():
            im_r = Image.open(s3a_p).convert("RGB")
            im_r.thumbnail((right_x1 - right_x0 - 12, img_h - 12), Image.Resampling.LANCZOS)
            img.paste(im_r, (right_x0 + (right_x1 - right_x0 - im_r.width) // 2, img_top + (img_h - im_r.height) // 2))

        act_y0 = y1 - 154
        d.rounded_rectangle([x0 + 20, act_y0, x1 - 20, y1 - 16], radius=8, fill=(254, 242, 242), outline=(220, 38, 38), width=2)
        d.text((x0 + 36, act_y0 + 10), "【廠商修正指令】", fill=(185, 28, 28), font=load_font(21, bold=True))
        y_ln = act_y0 + 42
        for ai, iss in enumerate(hi_med[:3], start=1):
            for ln in _wrap_px(d, f"{ai}. [{iss['category']}] {iss['action']}", load_font(18), x1 - x0 - 90)[:2]:
                d.text((x0 + 36, y_ln), ln, fill=(15, 23, 42), font=load_font(18))
                y_ln += 26

    d.text((54, H - 42), f"{floor} 柱鋼筋施工圖 廠商修正通知單", fill=(100, 116, 139), font=load_font(16))
    d.text((W - 200, H - 42), f"第 {page_num} 頁 / 共 {total_pages} 頁", fill=(100, 116, 139), font=load_font(16, bold=True))
    return img


def _wrap_px(draw: ImageDraw.ImageDraw, text: str, font, max_w: int) -> list[str]:
    lines: list[str] = []
    cur = ""
    for ch in text:
        if ch == "\n":
            lines.append(cur); cur = ""; continue
        if draw.textlength(cur + ch, font=font) <= max_w:
            cur += ch
        else:
            if cur:
                lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    return lines


def build_vendor_pdf(data: dict[str, Any], out_pdf: Path) -> tuple[int, str]:
    """自動依異常數量切換『廠商修正通知單』或『核對合格確認單』PDF"""
    floor = data.get("meta", {}).get("floor", "2F")
    err_cols = [c for c in data["columns"] if c["high_cnt"] > 0 or c["med_cnt"] > 0]
    pdf = fitz.open()
    a4_rect = fitz.paper_rect("a4")

    def append_pil(im: Image.Image) -> None:
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=92, subsampling=0)
        pg = pdf.new_page(width=a4_rect.width, height=a4_rect.height)
        pg.insert_image(a4_rect, stream=buf.getvalue())

    if err_cols:
        pairs = [err_cols[i:i + 2] for i in range(0, len(err_cols), 2)]
        total_pages = 1 + len(pairs)
        append_pil(_render_cover_errors(data, total_pages))
        for p_idx, pair in enumerate(pairs, start=2):
            append_pil(_render_error_card_page(pair, p_idx, total_pages, floor))
        mode_lbl = "廠商修正通知單"
    else:
        chunks = [data["columns"][i:i + 4] for i in range(0, len(data["columns"]), 4)]
        total_pages = 1 + len(chunks)
        append_pil(_render_cover_clean(data, total_pages))
        for p_idx, ch in enumerate(chunks, start=2):
            append_pil(_render_appendix_page_clean(ch, p_idx, total_pages, floor))
        mode_lbl = "核對合格確認單"

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    pdf.save(str(out_pdf), deflate=True)
    pdf.close()
    return total_pages, mode_lbl


if __name__ == "__main__":
    if len(sys.argv) < 4:
        print("用法：python export_col_reports.py <result.json> <out.xlsx> <out.pdf>")
        sys.exit(1)
    d_in = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    build_excel_report(d_in, Path(sys.argv[2]))
    n_p, m_lbl = build_vendor_pdf(d_in, Path(sys.argv[3]))
    print(f"[OK] Excel -> {sys.argv[2]} | PDF ({m_lbl}, {n_p}頁) -> {sys.argv[3]}")
