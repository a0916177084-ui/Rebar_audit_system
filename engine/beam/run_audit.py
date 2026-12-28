# -*- coding: utf-8 -*-
"""
通用鋼筋梁施工圖交叉核對主控引擎（支援純 RC 與 SRC 雙模式）
整合：
  1. 施工圖 PDF（parse_shop_pdf）
  2. 結構設計圖 DXF（parse_struct_dxf，支援任意樓層與多份配筋表/平面圖）
  3. [選用] SRC 鋼柱製造圖 DXF（parse_steel_dxf）
自動依是否提供鋼構圖切換「純 RC 模式」與「SRC 複合模式」，並產出專業多工作表 Excel 報告。
若傳入的結構圖或鋼構圖為 .dwg，且有指定 --dxf-dir，將自動呼叫 dwg_to_dxf.py 轉檔。
"""

import argparse
import json
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from dwg_to_dxf import batch_convert
from parse_shop_pdf import parse_shop_pdfs
from parse_steel_dxf import parse_steel_dir
from parse_struct_dxf import norm_floor, parse_plan_dxf, parse_schedule_dxf

# ==================== Excel 共用樣式 ====================
FONT_NAME = "Microsoft JhengHei"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=11, bold=True, color="1F4E78")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_BODY = Font(name=FONT_NAME, size=10, color="1A1A1A")
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="1A1A1A")
F_ERR = Font(name=FONT_NAME, size=10, bold=True, color="9C0006")
F_WARN = Font(name=FONT_NAME, size=10, bold=True, color="9C6500")
F_INFO = Font(name=FONT_NAME, size=10, bold=True, color="1F4E78")
F_OK = Font(name=FONT_NAME, size=10, bold=True, color="375623")

FILL_NAVY = PatternFill("solid", fgColor="1F4E78")
FILL_HDR = PatternFill("solid", fgColor="2F5597")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
FILL_ZEBRA = PatternFill("solid", fgColor="F7F9FC")
FILL_ERR = PatternFill("solid", fgColor="FFC7CE")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")
FILL_INFO = PatternFill("solid", fgColor="E8F1FA")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")

THIN_SIDE = Side(style="thin", color="BFBFBF")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def base_beam_name(raw: str) -> str:
    return re.sub(r"\s*\([^)]*\)", "", raw).strip()


def ensure_dxf(path: Path, dxf_out_dir: Path | None) -> Path:
    """若傳入 .dwg，自動呼叫 AutoCAD 轉成 .dxf"""
    if path.suffix.lower() == ".dxf":
        return path
    if path.suffix.lower() == ".dwg":
        if dxf_out_dir is None:
            dxf_out_dir = path.parent / "_DXF轉換檔"
        ok_dxfs, fails = batch_convert([path], dxf_out_dir)
        if fails or not ok_dxfs:
            raise RuntimeError(f"DWG 轉檔失敗: {path} -> {fails}")
        return ok_dxfs[0]
    raise ValueError(f"不支援的圖檔格式: {path}")


def run_cross_check(
    shop_data: dict[str, list[dict[str, Any]]],
    schedules: list[dict[str, Any]],
    plan_beams: list[dict[str, Any]],
    num_plan_beams: list[dict[str, Any]],
    steel_data: list[dict[str, Any]] | None,
    mode: str,
    cover_deduct: int = 10,
    small_beam_width: int = 25,
    web_depth_threshold: int = 90,
    target_floor: str = "",
    allow_small_beam_8cm: bool = True,
) -> dict[str, Any]:
    """核心交叉核對引擎，支援純 RC 模式 (mode='rc') 與 SRC 模式 (mode='src')"""
    is_src = (mode == "src") and bool(steel_data)

    # 建立結構配筋查詢表（若有多份分棟表，依檔名/標籤優先比對同棟，再查通用表）
    sched_by_bldg: dict[tuple[str, str], dict[str, Any]] = {}
    sched_any: dict[str, dict[str, Any]] = {}
    bldg_keys = list(shop_data.keys())
    for r in schedules:
        bn = r["beam_name"]
        src_name = r["source"]
        for bk in bldg_keys:
            if bk in src_name:
                sched_by_bldg[(bk, bn)] = r
        sched_any[bn] = r

    def get_struct(bldg: str, bn: str) -> dict[str, Any] | None:
        return sched_by_bldg.get((bldg, bn)) or sched_any.get(bn)

    steel_cols_set = {c["col_id"] for c in (steel_data or [])}

    issues: list[dict[str, Any]] = []
    issue_seq = 0

    def add_issue(severity: str, building: str, page: Any, axis: str, beam_name: str, category: str, shop_val: str, ref_val: str, desc: str):
        nonlocal issue_seq
        issue_seq += 1
        issues.append({
            "id": f"ISS-{issue_seq:03d}",
            "severity": severity,
            "building": building,
            "page": page,
            "axis": axis,
            "beam_name": beam_name,
            "category": category,
            "shop_val": shop_val,
            "ref_val": ref_val,
            "desc": desc,
        })

    beam_rows: dict[str, list[dict[str, Any]]] = {bk: [] for bk in bldg_keys}
    shop_beam_names: dict[str, set[str]] = {bk: set() for bk in bldg_keys}
    shop_end_records: dict[tuple[str, str], dict[str, Any]] = {}
    floor_warnings: list[dict[str, str]] = []

    # 後端 PDF 頁首樓層複檢警示（防呆避免拿錯樓層配筋表比對）
    norm_target_fl = norm_floor(target_floor) if target_floor else ""
    if norm_target_fl:
        for bldg, pages in shop_data.items():
            fl_counter = Counter(p.get("detected_floor", "") for p in pages if p.get("detected_floor"))
            if not fl_counter:
                continue
            pdf_fl = fl_counter.most_common(1)[0][0]
            if norm_floor(pdf_fl) != norm_target_fl:
                msg = (
                    f"{bldg} 施工圖頁首標示為 '{norm_floor(pdf_fl)}'，但本次核對目標樓層設定為 '{norm_target_fl}'，"
                    f"請確認是否選錯樓層以免比對到錯誤配筋表"
                )
                print(f"[run_audit][WARNING] {msg}")
                floor_warnings.append({
                    "building": bldg,
                    "pdf_floor": norm_floor(pdf_fl),
                    "target_floor": norm_target_fl,
                    "message": msg,
                })
                add_issue(
                    "高", bldg, 1, "-", "(全棟)", "樓層設定疑似不符",
                    f"PDF頁首標示 {norm_floor(pdf_fl)}", f"目標樓層設定 {norm_target_fl}", msg,
                )

    for bldg, pages in shop_data.items():
        for pg in pages:
            if pg.get("is_continuation_table_only"):
                continue
            pno = pg["page"]
            axis = pg["axis"] or pg["sheet_code"]

            page_beam_counts = defaultdict(int)
            for _sp in pg["spans"]:
                page_beam_counts[base_beam_name(_sp["beam_name"])] += 1

            for sp in pg["spans"]:
                raw_bn = sp["beam_name"]
                bn = base_beam_name(raw_bn)
                shop_beam_names[bldg].add(bn)
                st = get_struct(bldg, bn)

                col_l = sp["left_end"]["col_name"]
                col_r = sp["right_end"]["col_name"]
                span_pos = f"{sp['left_end']['col_axis']}({col_l}) ~ {sp['right_end']['col_axis']}({col_r})"
                row_flags: dict[str, str] = {}
                row_notes: list[str] = []

                # 1. 斷面核對
                shop_sec = sp["section_raw"]
                if st is None:
                    row_flags["section"] = "異常"
                    add_issue("高", bldg, pno, axis, raw_bn, "結構圖查無梁號", shop_sec, "查無", f"結構梁配筋圖查無此樓層梁號 '{bn}'")
                else:
                    ref_sec = f"{st['width']}X{st['depth']}"
                    if sp["width"] != st["width"] or sp["depth"] != st["depth"]:
                        row_flags["section"] = "異常"
                        add_issue(
                            "高", bldg, pno, axis, raw_bn, "斷面不符", shop_sec, ref_sec,
                            f"施工圖斷面 {shop_sec} 與結構圖 {ref_sec} 不符" + (f"（施工圖註記：{sp.get('section_note')}）" if sp.get("section_note") else ""),
                        )
                        row_notes.append(f"斷面不符({shop_sec} vs {ref_sec})")
                    else:
                        row_flags["section"] = "相符"
                        if sp.get("section_note"):
                            add_issue("提示", bldg, pno, axis, raw_bn, "斷面附註提醒", sp["section_note"], ref_sec, f"施工圖斷面欄附註「{sp['section_note']}」，請確認")
                            row_notes.append(f"附註:{sp['section_note']}")

                # 2. 主筋號數與上下層支數（vs 結構圖）
                if st is not None:
                    ref_sizes = st["main_rebar_sizes"]
                    shop_size = sp["main_rebar"]
                    if len(ref_sizes) == 1 and shop_size == ref_sizes[0]:
                        row_flags["rebar_size"] = "相符"
                    else:
                        row_flags["rebar_size"] = "異常"
                        add_issue("高", bldg, pno, axis, raw_bn, "主筋號數不符", shop_size, "/".join(ref_sizes), f"施工圖主筋號數 {shop_size} 與結構圖 {'/'.join(ref_sizes)} 不符")
                        row_notes.append(f"主筋號數不符({shop_size} vs {'/'.join(ref_sizes)})")

                    st_top, sp_top = st["top_counts"], sp["table_top_counts"]
                    if sp_top == st_top:
                        row_flags["top_vs_struct"] = "相符"
                    elif len(sp_top) == 3 and len(st_top) == 3 and sp_top == list(reversed(st_top)):
                        if page_beam_counts[bn] >= 2:
                            row_flags["top_vs_struct"] = "相符(鏡像對稱)"
                            row_notes.append("對稱跨鏡像配置")
                        else:
                            row_flags["top_vs_struct"] = "異常(左右顛倒)"
                            add_issue("高", bldg, pno, axis, raw_bn, "上層支數左右顛倒", f"{sp_top}", f"{st_top}", f"施工圖上層支數 {sp_top} 與結構圖 {st_top} 左右相反")
                            row_notes.append("上層支數左右顛倒")
                    else:
                        row_flags["top_vs_struct"] = "異常"
                        add_issue("高", bldg, pno, axis, raw_bn, "上層支數不符", f"{sp_top} ({'/'.join(sp['table_top_raw'])})", f"{st_top} ({'/'.join(st['top_exprs'])})", f"施工圖上層支數(左/中/右) {sp_top} 與結構圖 {st_top} 不符")
                        row_notes.append(f"上層支數不符({sp_top} vs {st_top})")

                    st_bot, sp_bot = st["bot_counts"], sp["table_bot_counts"]
                    bot_env_ok = (
                        st.get("bot_mid_unspecified", False)
                        and len(sp_bot) == 3 and len(st_bot) == 3
                        and sp_bot[0] == st_bot[0] and sp_bot[2] == st_bot[2]
                        and min(st_bot[0], st_bot[2]) <= sp_bot[1] <= max(st_bot[0], st_bot[2])
                    )
                    if sp_bot == st_bot:
                        row_flags["bot_vs_struct"] = "相符"
                    elif bot_env_ok:
                        row_flags["bot_vs_struct"] = "相符(下層兩端包絡)"
                    elif len(sp_bot) == 3 and len(st_bot) == 3 and sp_bot == list(reversed(st_bot)):
                        if page_beam_counts[bn] >= 2:
                            row_flags["bot_vs_struct"] = "相符(鏡像對稱)"
                        else:
                            row_flags["bot_vs_struct"] = "異常(左右顛倒)"
                            add_issue("高", bldg, pno, axis, raw_bn, "下層支數左右顛倒", f"{sp_bot}", f"{st_bot}", f"施工圖下層支數 {sp_bot} 與結構圖 {st_bot} 左右相反")
                            row_notes.append("下層支數左右顛倒")
                    else:
                        row_flags["bot_vs_struct"] = "異常"
                        add_issue("高", bldg, pno, axis, raw_bn, "下層支數不符", f"{sp_bot} ({'/'.join(sp['table_bot_raw'])})", f"{st_bot} ({'/'.join(st['bot_exprs'])})", f"施工圖下層支數(左/中/右) {sp_bot} 與結構圖 {st_bot} 不符")
                        row_notes.append(f"下層支數不符({sp_bot} vs {st_bot})")

                # 3. 施工圖內部圖面主筋線段加總核對（含短跨負搭接重疊出料相符判定）
                def is_short_span_neg_lap_overlap(
                    geom: dict[str, Any],
                    tbl_cnt: list[int],
                    has_neg_lap: bool,
                    left_end_layer: dict[str, Any],
                    right_end_layer: dict[str, Any],
                ) -> bool:
                    if not has_neg_lap:
                        return False
                    g_cnt = geom["counts"]
                    if not (len(tbl_cnt) == 3 and len(g_cnt) == 3):
                        return False
                    if not all(t > 0 and g == 2 * t for g, t in zip(g_cnt, tbl_cnt)):
                        return False
                    if geom["mid_both_sides"][0] != geom["mid_both_sides"][1]:
                        return False
                    return left_end_layer["ac"] >= tbl_cnt[0] and right_end_layer["ac"] >= tbl_cnt[2]

                gt, gb = sp["geom_top"], sp["geom_bot"]
                top_sum_ok = (gt["counts"] == sp["table_top_counts"] and gt["mid_both_sides"][0] == gt["mid_both_sides"][1])
                top_neg_lap_ok = (not top_sum_ok) and is_short_span_neg_lap_overlap(
                    gt, sp["table_top_counts"], sp.get("top_has_neg_lap", False),
                    sp["left_end"]["top"], sp["right_end"]["top"],
                )
                if top_neg_lap_ok:
                    top_sum_ok = True
                    row_notes.append("上層短跨負搭接重疊出料(實繪2倍)")

                bot_sum_ok = (gb["counts"] == sp["table_bot_counts"] and gb["mid_both_sides"][0] == gb["mid_both_sides"][1])
                bot_neg_lap_ok = (not bot_sum_ok) and is_short_span_neg_lap_overlap(
                    gb, sp["table_bot_counts"], sp.get("bot_has_neg_lap", False),
                    sp["left_end"]["bot"], sp["right_end"]["bot"],
                )
                if bot_neg_lap_ok:
                    bot_sum_ok = True
                    row_notes.append("下層短跨負搭接重疊出料(實繪2倍)")

                if top_sum_ok and bot_sum_ok:
                    row_flags["geom_sum"] = "相符"
                else:
                    row_flags["geom_sum"] = "異常"
                    if not top_sum_ok:
                        add_issue("高", bldg, pno, axis, raw_bn, "圖面主筋加總不符(上層)", f"圖面實繪={gt['counts']} (搭接兩側={gt['mid_both_sides']})", f"表頭標示={sp['table_top_counts']}", f"上層圖面實際繪製鋼筋加總 {gt['counts']} 與表頭標示 {sp['table_top_counts']} 不符（若為相鄰大號數主筋貫穿等面積替代，請於圖面明確加註）")
                        row_notes.append(f"上層圖面加總不符({gt['counts']} vs {sp['table_top_counts']})")
                    if not bot_sum_ok:
                        add_issue("高", bldg, pno, axis, raw_bn, "圖面主筋加總不符(下層)", f"圖面實繪={gb['counts']} (搭接兩側={gb['mid_both_sides']})", f"表尾標示={sp['table_bot_counts']}", f"下層圖面實際繪製鋼筋加總 {gb['counts']} 與表尾標示 {sp['table_bot_counts']} 不符")
                        row_notes.append(f"下層圖面加總不符({gb['counts']} vs {sp['table_bot_counts']})")

                # 4. 箍筋尺寸（寬、深各減 cover_deduct）、號數、間距、單/雙箍核對
                stir_ok = True
                if sp["width"] and sp["depth"] and sp["stirrups"]:
                    exp_w, exp_h = sp["width"] - cover_deduct, sp["depth"] - cover_deduct
                    s0 = sp["stirrups"][0]
                    if s0["w"] != exp_w or s0["h"] != exp_h:
                        dw, dh = sp["width"] - s0["w"], sp["depth"] - s0["h"]
                        is_small_ex = (sp["width"] <= small_beam_width and dw == 8 and dh == cover_deduct)
                        if is_small_ex and allow_small_beam_8cm:
                            row_notes.append("小梁4cm保護層(寬減8cm)")
                        else:
                            stir_ok = False
                            sev = "中" if is_small_ex else "高"
                            ex_txt = "（小梁寬≤25cm採單邊4cm保護層減8cm，請確認是否符合工地標準）" if is_small_ex else ""
                            add_issue(sev, bldg, pno, axis, raw_bn, f"箍筋尺寸不符(-{cover_deduct}cm規則)", f"{s0['size']} ({s0['w']}x{s0['h']})", f"依斷面 {sp['width']}x{sp['depth']} 應為 ({exp_w}x{exp_h})", f"箍筋長寬差值為(寬減{dw}cm, 深減{dh}cm)，與「各減{cover_deduct}cm」不符{ex_txt}")
                            row_notes.append(f"箍筋尺寸({s0['w']}x{s0['h']} vs {exp_w}x{exp_h})")

                    if st is not None and st["stirrups"]:
                        ref_st_sizes = sorted(set(x["size"] for x in st["stirrups"]))
                        shop_st_sizes = sorted(set(x["size"] for x in sp["stirrups"]))
                        if shop_st_sizes != ref_st_sizes:
                            stir_ok = False
                            add_issue("高", bldg, pno, axis, raw_bn, "箍筋號數不符", "/".join(shop_st_sizes), "/".join(ref_st_sizes) + f" ({' / '.join(x['raw'] for x in st['stirrups'])})", f"施工圖箍筋號數 {'/'.join(shop_st_sizes)} 與結構圖要求 {'/'.join(ref_st_sizes)} 不符")
                            row_notes.append("箍筋號數不符")

                        ref_spcs = [(x["spacing"], x["sets"]) for x in st["stirrups"]]
                        shop_spcs = [(x["spacing"], x["sets"]) for x in sp["stirrup_detail"]]

                        def fmt_spcs(lst: list[tuple[str, int]]) -> str:
                            return " / ".join(f"{a}{'(雙)' if b > 1 else ''}" for a, b in lst)

                        spc_match = (
                            shop_spcs == ref_spcs
                            or (len(ref_spcs) == 3 and len(shop_spcs) == 2 and ((ref_spcs[0] == ref_spcs[1] and shop_spcs == [ref_spcs[0], ref_spcs[2]]) or (ref_spcs[1] == ref_spcs[2] and shop_spcs == [ref_spcs[0], ref_spcs[1]])))
                            or (len(ref_spcs) == 3 and len(shop_spcs) == 1 and ref_spcs[0] == ref_spcs[1] == ref_spcs[2] and shop_spcs[0] == ref_spcs[0])
                        )
                        is_cantilever = bool(re.match(r"^(?:CB|CG|Cb|Cg)\d*", bn))
                        spc_rev_match = (
                            len(shop_spcs) >= 2
                            and len(shop_spcs) == len(ref_spcs)
                            and shop_spcs == list(reversed(ref_spcs))
                            and (page_beam_counts[bn] >= 2 or is_cantilever)
                        )
                        if not spc_match and spc_rev_match:
                            row_notes.append("箍筋間距對稱鏡像")
                        elif not spc_match:
                            stir_ok = False
                            add_issue("高", bldg, pno, axis, raw_bn, "箍筋間距/雙箍形式不符", fmt_spcs(shop_spcs), fmt_spcs(ref_spcs), f"施工圖箍筋間距/單雙箍 {fmt_spcs(shop_spcs)} 與結構圖 {fmt_spcs(ref_spcs)} 不符")
                            row_notes.append("箍筋間距/雙箍不符")
                row_flags["stirrup"] = "相符" if stir_ok else "異常"

                # 5. 腰筋檢核
                web = sp["web_rebar"]
                web_status = "無(標準)"
                if web["raw"]:
                    web_status = f"有({web['size']} {web['layout'] or web['raw']})"
                elif (sp["depth"] or 0) > web_depth_threshold:
                    web_status = "異常(深梁未配腰筋)"
                    add_issue("高", bldg, pno, axis, raw_bn, "深梁漏配腰筋", "無腰筋", f"梁深>{web_depth_threshold}cm應配腰筋", f"本梁深度 {sp['depth']}cm 超過 {web_depth_threshold}cm 規定門檻，但施工圖未配置腰筋")
                    row_notes.append("深梁漏配腰筋")

                # 6. 端點 ae 檢核（SRC 模式進續接器雙向核對；純 RC 模式檢查是否誤標 ae）
                for side_zh, end_obj in [("左端", sp["left_end"]), ("右端", sp["right_end"])]:
                    cname = end_obj["col_name"]
                    ae_t, ae_b = end_obj["top"]["ae"], end_obj["bot"]["ae"]
                    if is_src:
                        cm = re.search(r"(C\d{2,4}[A-Za-z]?)", cname)
                        col_id = cm.group(1) if cm else cname
                        rec = {
                            "building": bldg, "page": pno, "axis": axis, "beam_name": bn, "beam_name_raw": raw_bn,
                            "side": side_zh, "col_axis": end_obj["col_axis"], "col_id": col_id, "col_raw": cname,
                            "ae_top": ae_t, "ae_bot": ae_b,
                            "ac_top": end_obj["top"]["ac"], "ac_bot": end_obj["bot"]["ac"],
                            "through_top": end_obj["top"]["through"], "through_bot": end_obj["bot"]["through"],
                            "section_raw": sp["section_raw"],
                        }
                        if col_id in steel_cols_set:
                            shop_end_records[(col_id, bn)] = rec
                        elif ae_t > 0 or ae_b > 0:
                            if re.match(r"^[BG]\d+", cname):
                                add_issue("提示", bldg, pno, axis, raw_bn, "小梁接SRC鋼梁腹板ae續接器(供覆核)", f"{side_zh}@{cname} ae=上{ae_t}/下{ae_b}", f"接於SRC鋼大梁 {cname}", f"梁 {raw_bn} {side_zh}接於大梁 {cname} 並標註 ae(上{ae_t}/下{ae_b})，建議併同鋼梁製造圖確認腹板續接孔數")
                            else:
                                add_issue("高", bldg, pno, axis, raw_bn, "非SRC鋼構卻標註ae續接器", f"{side_zh}@{cname} ae=上{ae_t}/下{ae_b}", "非SRC鋼柱/鋼梁", f"梁 {raw_bn} {side_zh}接於 {cname}（非SRC鋼構），卻標註 ae(上{ae_t}/下{ae_b})")
                                row_notes.append(f"{side_zh}@{cname}非鋼構標ae")
                    else:
                        # 純 RC 模式：出現 ae 標記提出確認警告
                        if ae_t > 0 or ae_b > 0:
                            add_issue("中", bldg, pno, axis, raw_bn, "純RC案標註ae續接器(請確認)", f"{side_zh}@{cname} ae=上{ae_t}/下{ae_b}", "純RC模式無鋼構續接器", f"本案以純 RC 模式核對，但梁 {raw_bn} {side_zh}@{cname} 標註 ae(上{ae_t}/下{ae_b})，請確認是否為機械續接器或檢料誤標")
                            row_notes.append(f"{side_zh}有ae(RC確認)")

                overall = "相符" if all(v.startswith("相符") for v in row_flags.values()) else "異常"
                beam_rows[bldg].append({
                    "building": bldg, "page": pno, "sheet_code": pg["sheet_code"], "axis": axis, "span_pos": span_pos,
                    "beam_name": raw_bn, "base_beam": bn,
                    "shop_section": shop_sec, "struct_section": f"{st['width']}X{st['depth']}" if st else "查無", "section_ok": row_flags.get("section", ""),
                    "shop_rebar": sp["main_rebar"], "struct_rebar": "/".join(st["main_rebar_sizes"]) if st else "查無", "rebar_ok": row_flags.get("rebar_size", ""),
                    "shop_top": "/".join(sp["table_top_raw"]), "struct_top": "/".join(st["top_exprs"]) if st else "查無", "top_vs_struct_ok": row_flags.get("top_vs_struct", ""), "geom_top": "/".join(str(x) for x in gt["counts"]),
                    "shop_bot": "/".join(sp["table_bot_raw"]), "struct_bot": "/".join(st["bot_exprs"]) if st else "查無", "bot_vs_struct_ok": row_flags.get("bot_vs_struct", ""), "geom_bot": "/".join(str(x) for x in gb["counts"]), "geom_sum_ok": row_flags.get("geom_sum", ""),
                    "shop_stirrup_dim": f"{sp['stirrups'][0]['size']}({sp['stirrups'][0]['w']}x{sp['stirrups'][0]['h']})" if sp["stirrups"] else sp["stirrup_raw"],
                    "exp_stirrup_dim": f"({sp['width']-cover_deduct}x{sp['depth']-cover_deduct})" if (sp["width"] and sp["depth"]) else "",
                    "shop_stirrup_spc": " / ".join(sp["stirrup_spacings"]),
                    "struct_stirrup": " / ".join(x["raw"] for x in st["stirrups"]) if st else "查無",
                    "stirrup_ok": row_flags.get("stirrup", ""),
                    "web_rebar": web["raw"] or "無", "web_status": web_status,
                    "left_end_ae": f"{col_l}: 上{sp['left_end']['top']['ae']}/下{sp['left_end']['bot']['ae']}",
                    "right_end_ae": f"{col_r}: 上{sp['right_end']['top']['ae']}/下{sp['right_end']['bot']['ae']}",
                    "overall": overall, "notes": "；".join(row_notes),
                })

    # ==================== SRC 模式：鋼構續接器雙向嚴格核對 ====================
    coupler_rows: list[dict[str, Any]] = []
    if is_src and steel_data:
        # 自動推認鋼柱圖偶發漏標梁號（某柱僅 1 視圖未標梁號，且施工圖該柱僅剩 1 支未配對之梁）
        steel_conns: dict[tuple[str, str], dict[str, Any]] = {}
        unlabeled_by_col: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for c in steel_data:
            for conn in c["connections"]:
                bn = conn["beam_name"]
                if bn:
                    steel_conns[(c["col_id"], bn)] = {**conn, "beam_inferred": False}
                else:
                    unlabeled_by_col[c["col_id"]].append(conn)

        for col_id, ul_list in unlabeled_by_col.items():
            matched_bns = {bn for (cid, bn) in steel_conns if cid == col_id}
            shop_bns = [bn for (cid, bn) in shop_end_records if cid == col_id and bn not in matched_bns]
            if len(ul_list) == 1 and len(shop_bns) == 1:
                bn_inf = shop_bns[0]
                steel_conns[(col_id, bn_inf)] = {**ul_list[0], "beam_name": bn_inf, "beam_inferred": True}
            else:
                for u in ul_list:
                    steel_conns[(col_id, f"(未標梁號-V{u['view_idx']})")] = {**u, "beam_inferred": False}

        for col_id, bn in sorted(set(steel_conns.keys()) | set(shop_end_records.keys())):
            sc = steel_conns.get((col_id, bn))
            sr = shop_end_records.get((col_id, bn))
            bldg = sr["building"] if sr else (bldg_keys[0] if len(bldg_keys) == 1 else ("A棟" if col_id.startswith("C1") else "B棟"))
            if sc and sr:
                top_ok = (sr["ae_top"] == sc["coupler_top"])
                bot_ok = (sr["ae_bot"] == sc["coupler_bot"])
                if top_ok and bot_ok:
                    status = "相符"
                    note = "鋼構圖漏標梁號(已自動推認)" if sc["beam_inferred"] else ""
                else:
                    status = "異常"
                    diffs = []
                    if not top_ok:
                        diffs.append(f"上層 ae={sr['ae_top']} vs 鋼構續接器={sc['coupler_top']}")
                    if not bot_ok:
                        diffs.append(f"下層 ae={sr['ae_bot']} vs 鋼構續接器={sc['coupler_bot']}")
                    note = "；".join(diffs) + ("（鋼構圖漏標梁號，已自動推認）" if sc["beam_inferred"] else "")
                    add_issue("高", bldg, sr["page"], sr["axis"], sr["beam_name_raw"], "鋼構續接器(ae)數量不符", f"{sr['side']}@{col_id} ae=上{sr['ae_top']}/下{sr['ae_bot']}", f"{col_id}[{sc['cp_code']}] 續接器=上{sc['coupler_top']}/下{sc['coupler_bot']}", f"柱 {col_id} 接梁 {bn}({sr['side']})：{'、'.join(diffs)}（ac=上{sr['ac_top']}/下{sr['ac_bot']}、貫穿=上{sr['through_top']}/下{sr['through_bot']}）")
                coupler_rows.append({
                    "building": bldg, "col_id": col_id, "cp_code": sc["cp_code"], "beam_name": bn,
                    "side": sr["side"], "page": sr["page"], "axis": sr["axis"], "steel_section": sc["steel_section"],
                    "steel_top": sc["coupler_top"], "steel_bot": sc["coupler_bot"],
                    "steel_red_top": sc["pass_red_top"], "steel_red_bot": sc["pass_red_bot"],
                    "shop_ae_top": sr["ae_top"], "shop_ae_bot": sr["ae_bot"],
                    "shop_ac_top": sr["ac_top"], "shop_ac_bot": sr["ac_bot"],
                    "shop_through_top": sr["through_top"], "shop_through_bot": sr["through_bot"],
                    "status": status, "note": note,
                })
            elif sc and not sr:
                add_issue("高", bldg, "-", "-", bn, "鋼構續接器端點在施工圖未對應", "施工圖未見對應柱號梁端", f"{col_id}[{sc['cp_code']}] 續接器=上{sc['coupler_top']}/下{sc['coupler_bot']}", f"鋼柱 {col_id} 配置了梁 {bn} 續接器，但施工圖未見對應柱號梁端")
                coupler_rows.append({
                    "building": bldg, "col_id": col_id, "cp_code": sc["cp_code"], "beam_name": bn,
                    "side": "-", "page": "-", "axis": "-", "steel_section": sc["steel_section"],
                    "steel_top": sc["coupler_top"], "steel_bot": sc["coupler_bot"],
                    "steel_red_top": sc["pass_red_top"], "steel_red_bot": sc["pass_red_bot"],
                    "shop_ae_top": "-", "shop_ae_bot": "-", "shop_ac_top": "-", "shop_ac_bot": "-",
                    "shop_through_top": "-", "shop_through_bot": "-",
                    "status": "異常(施工圖端點未對應)", "note": "鋼構圖有配置但施工圖未見對應柱號梁端",
                })
            elif sr and not sc:
                if sr["ae_top"] > 0 or sr["ae_bot"] > 0:
                    st_lbl = "異常(鋼構圖無續接器)"
                    add_issue("高", bldg, sr["page"], sr["axis"], sr["beam_name_raw"], "施工圖標ae但鋼構圖無續接器", f"{sr['side']}@{col_id} ae=上{sr['ae_top']}/下{sr['ae_bot']}", "鋼柱圖無此梁續接器", f"梁 {bn} {sr['side']}接於鋼柱 {col_id} 標註 ae，但鋼柱圖未繪製該梁續接器")
                else:
                    st_lbl = "相符(兩方皆0)"
                coupler_rows.append({
                    "building": bldg, "col_id": col_id, "cp_code": "-", "beam_name": bn,
                    "side": sr["side"], "page": sr["page"], "axis": sr["axis"], "steel_section": "-",
                    "steel_top": 0, "steel_bot": 0, "steel_red_top": 0, "steel_red_bot": 0,
                    "shop_ae_top": sr["ae_top"], "shop_ae_bot": sr["ae_bot"],
                    "shop_ac_top": sr["ac_top"], "shop_ac_bot": sr["ac_bot"],
                    "shop_through_top": sr["through_top"], "shop_through_bot": sr["through_bot"],
                    "status": st_lbl, "note": "鋼柱圖未見此梁連接面",
                })

    # ==================== 平面圖漏/多梁比對 ====================
    plan_compare_rows: list[dict[str, Any]] = []
    if plan_beams or num_plan_beams:
        s1a_set = {b["beam_name"] for b in plan_beams}
        num_set = {b["beam_name"] for b in num_plan_beams}
        all_shop_set = set().union(*shop_beam_names.values()) if shop_beam_names else set()
        for bn in sorted(s1a_set | num_set | all_shop_set):
            in_s1a, in_num, in_shop = bn in s1a_set, bn in num_set, bn in all_shop_set
            loc_pages = []
            for bk in bldg_keys:
                ps = sorted(set(r["page"] for r in beam_rows[bk] if r["base_beam"] == bn))
                if ps:
                    loc_pages.append(f"{bk}({','.join(f'p{p}' for p in ps)})")
            if in_shop and (in_s1a or in_num):
                st_lbl, note = "相符", ""
            elif (in_s1a or in_num) and not in_shop:
                st_lbl = "異常(施工圖漏畫)"
                note = "平面圖有此梁，但所有施工圖 PDF 均未繪製"
                add_issue("高", "全區", "-", "-", bn, "平面圖有但施工圖漏畫", "未繪製", "結構平面圖/流水號圖", f"平面圖標有梁號 '{bn}'，但施工圖查無此梁")
            else:
                st_lbl = "異常(平面圖未見)"
                note = f"施工圖 {'/'.join(loc_pages)} 有繪製，但平面圖未見此梁號"
                add_issue("中", "全區", "-", "-", bn, "施工圖多畫(平面圖未見)", "/".join(loc_pages), "平面圖未見", note)
            plan_compare_rows.append({
                "beam_name": bn,
                "in_s1a": "是" if in_s1a else "否",
                "in_num": "是" if in_num else "否",
                "in_shop": "是" if in_shop else "否",
                "shop_locs": "、".join(loc_pages) if loc_pages else "-",
                "in_s4a": "是" if (bn in sched_any) else "否",
                "status": st_lbl,
                "note": note,
            })

    return {
        "mode": "src" if is_src else "rc",
        "buildings": bldg_keys,
        "issues": issues,
        "beam_rows": beam_rows,
        "coupler_rows": coupler_rows,
        "plan_compare_rows": plan_compare_rows,
        "floor_warnings": floor_warnings,
    }


def _w(text: Any) -> int:
    s = str(text or "")
    return max((sum(2 if ord(ch) > 127 else 1 for ch in ln) for ln in s.splitlines()), default=0)


def _autofit(ws, min_w: int = 8, max_w: int = 58):
    for col in ws.columns:
        idx = col[0].column
        best = min_w
        for c in col:
            if c.row == 1 and ws.max_column > 4:
                continue
            if c.value is not None:
                best = max(best, _w(c.value) + 3)
        ws.column_dimensions[get_column_letter(idx)].width = min(best, max_w)


def _style_stat(cell, val: str):
    s = str(val or "")
    if s == "高" or "異常" in s:
        cell.fill, cell.font = FILL_ERR, F_ERR
    elif s == "中" or "確認" in s:
        cell.fill, cell.font = FILL_WARN, F_WARN
    elif s == "提示" or "提示" in s:
        cell.fill, cell.font = FILL_INFO, F_INFO
    elif "相符" in s or s == "無(標準)":
        cell.fill, cell.font = FILL_OK, F_OK


def export_excel(data: dict[str, Any], out_xlsx: Path, project_title: str, floor: str, cover_deduct: int):
    wb = Workbook()
    is_src = (data["mode"] == "src")
    mode_zh = "SRC 複合結構模式（含鋼構續接器核對）" if is_src else "傳統 RC 鋼筋模式（純 RC 檢料核對）"

    # 1. 總覽與問題清單
    ws = wb.active
    ws.title = "總覽與問題清單"
    ws.merge_cells("A1:J1")
    ws["A1"] = f"{project_title} — {floor} 梁鋼筋施工圖交叉核對報告"
    ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = F_TITLE, FILL_NAVY, AL_CENTER
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:J2")
    ws["A2"] = f"核對日期：{datetime.now().strftime('%Y/%m/%d %H:%M')}  ｜  核對模式：{mode_zh}  ｜  箍筋基準：斷面寬深各減 {cover_deduct}cm"
    ws["A2"].font, ws["A2"].fill, ws["A2"].alignment = F_BODY, FILL_SUB, AL_LEFT
    ws.row_dimensions[2].height = 22

    ws["A4"] = "一、核對統計摘要"
    ws["A4"].font = F_SUBTITLE
    stat_hdrs = ["檢核範圍", "總檢核數", "完全相符", "異常數", "高嚴重度", "中嚴重度", "提示覆核", "備註"]
    ws.row_dimensions[5].height = 24
    for ci, h in enumerate(stat_hdrs, 1):
        c = ws.cell(5, ci, h)
        c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, AL_CENTER, BORDER_ALL

    stat_rows = []
    for bk in data["buildings"]:
        rows = data["beam_rows"][bk]
        ok_n = sum(1 for r in rows if r["overall"] == "相符")
        err_n = len(rows) - ok_n
        stat_rows.append((
            f"{bk} 梁施工圖", len(rows), ok_n, err_n,
            sum(1 for i in data["issues"] if i["building"] == bk and i["severity"] == "高"),
            sum(1 for i in data["issues"] if i["building"] == bk and i["severity"] == "中"),
            sum(1 for i in data["issues"] if i["building"] == bk and i["severity"] == "提示"),
            f"共核對 {len(rows)} 個梁跨",
        ))
    if is_src:
        c_rows = data["coupler_rows"]
        c_ok = sum(1 for r in c_rows if r["status"].startswith("相符"))
        stat_rows.append((
            "SRC 鋼構續接器 (ae)", len(c_rows), c_ok, len(c_rows) - c_ok,
            sum(1 for i in data["issues"] if "續接器" in i["category"] and i["severity"] == "高"),
            sum(1 for i in data["issues"] if "續接器" in i["category"] and i["severity"] == "中"),
            sum(1 for i in data["issues"] if "續接器" in i["category"] and i["severity"] == "提示"),
            "鋼柱製造圖續接器雙向核對",
        ))

    r_cur = 6
    for sr in stat_rows:
        ws.row_dimensions[r_cur].height = 22
        for ci, v in enumerate(sr, 1):
            c = ws.cell(r_cur, ci, v)
            c.border, c.font = BORDER_ALL, F_BODY
            c.alignment = AL_LEFT if ci in (1, 8) else AL_CENTER
            if ci in (4, 5) and isinstance(v, int) and v > 0:
                c.fill, c.font = FILL_ERR, F_ERR
        r_cur += 1

    # 條列式問題清單
    r_cur += 1
    ws.cell(r_cur, 1, "二、條列式異常問題與覆核清單（依嚴重度排序）").font = F_SUBTITLE
    r_cur += 1
    iss_hdr_row = r_cur
    iss_hdrs = ["問題編號", "嚴重度", "棟別", "施工圖頁碼", "軸線", "梁號", "問題類別", "施工圖內容", "基準圖內容", "具體問題說明"]
    ws.row_dimensions[iss_hdr_row].height = 24
    for ci, h in enumerate(iss_hdrs, 1):
        c = ws.cell(iss_hdr_row, ci, h)
        c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, AL_CENTER, BORDER_ALL

    sev_rank = {"高": 0, "中": 1, "提示": 2}
    sorted_issues = sorted(
        data["issues"],
        key=lambda z: (sev_rank.get(z["severity"], 9), z["building"], int(z["page"]) if str(z["page"]).isdigit() else 999, z["beam_name"]),
    )
    for idx, iss in enumerate(sorted_issues, 1):
        ri = iss_hdr_row + idx
        ws.row_dimensions[ri].height = 30 if len(iss["desc"]) > 45 else 22
        vals = [
            f"P-{idx:03d}", iss["severity"], iss["building"],
            f"p{iss['page']}" if str(iss["page"]).isdigit() else str(iss["page"]),
            iss["axis"], iss["beam_name"], iss["category"], iss["shop_val"], iss["ref_val"], iss["desc"],
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(ri, ci, v)
            c.border, c.font = BORDER_ALL, F_BODY
            c.alignment = AL_CENTER if ci <= 6 else AL_LEFT
            if idx % 2 == 0:
                c.fill = FILL_ZEBRA
            if ci == 2:
                _style_stat(c, v)

    ws.freeze_panes = f"A{iss_hdr_row + 1}"
    ws.auto_filter.ref = f"A{iss_hdr_row}:J{iss_hdr_row + len(sorted_issues)}"
    _autofit(ws, max_w=64)
    ws.column_dimensions["J"].width = 66

    # 2. 各棟逐梁核對明細
    for bk in data["buildings"]:
        rows = data["beam_rows"][bk]
        sheet_title = f"{bk}-逐梁核對明細"[:31]
        ws_b = wb.create_sheet(title=sheet_title)
        hdrs = [
            "頁碼", "圖號", "軸線", "柱跨位置", "梁號",
            "施工圖斷面", "結構圖斷面", "斷面核對",
            "施工圖主筋", "結構圖主筋", "號數核對",
            "施工圖上層", "結構圖上層", "上層支數核對", "圖面實繪上層",
            "施工圖下層", "結構圖下層", "下層支數核對", "圖面實繪下層", "圖面加總核對",
            "施工圖箍筋尺寸", f"理論箍筋(-{cover_deduct}cm)", "施工圖箍筋間距/形式", "結構圖箍筋", "箍筋核對",
            "腰筋配置", "腰筋狀態",
        ]
        if is_src:
            hdrs.extend(["左端 ae (上/下)", "右端 ae (上/下)"])
        hdrs.extend(["整體判定", "異常與備註說明"])

        ws_b.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(hdrs))
        ws_b["A1"] = f"{project_title} {floor} — {sheet_title}（共 {len(rows)} 梁跨）"
        ws_b["A1"].font, ws_b["A1"].fill, ws_b["A1"].alignment = F_TITLE, FILL_NAVY, AL_CENTER
        ws_b.row_dimensions[1].height = 28
        ws_b.row_dimensions[2].height = 28
        for ci, h in enumerate(hdrs, 1):
            c = ws_b.cell(2, ci, h)
            c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, AL_CENTER, BORDER_ALL

        stat_cols = {8, 11, 14, 18, 20, 25, 27, len(hdrs) - 1}
        for idx, r in enumerate(rows, 1):
            ri = 2 + idx
            ws_b.row_dimensions[ri].height = 22
            vals = [
                f"p{r['page']}", r["sheet_code"], r["axis"], r["span_pos"], r["beam_name"],
                r["shop_section"], r["struct_section"], r["section_ok"],
                r["shop_rebar"], r["struct_rebar"], r["rebar_ok"],
                r["shop_top"], r["struct_top"], r["top_vs_struct_ok"], r["geom_top"],
                r["shop_bot"], r["struct_bot"], r["bot_vs_struct_ok"], r["geom_bot"], r["geom_sum_ok"],
                r["shop_stirrup_dim"], r["exp_stirrup_dim"], r["shop_stirrup_spc"], r["struct_stirrup"], r["stirrup_ok"],
                r["web_rebar"], r["web_status"],
            ]
            if is_src:
                vals.extend([r["left_end_ae"], r["right_end_ae"]])
            vals.extend([r["overall"], r["notes"]])
            for ci, v in enumerate(vals, 1):
                c = ws_b.cell(ri, ci, v)
                c.border, c.font = BORDER_ALL, F_BODY
                c.alignment = AL_LEFT if ci in (4, 23, 24, 26, len(hdrs)) else AL_CENTER
                if idx % 2 == 0:
                    c.fill = FILL_ZEBRA
                if ci in stat_cols:
                    _style_stat(c, v)

        ws_b.freeze_panes = "F3"
        ws_b.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}{2 + len(rows)}"
        _autofit(ws_b, max_w=42)

    # 3. [SRC 專用] 鋼構續接器核對明細
    if is_src and data["coupler_rows"]:
        ws_c = wb.create_sheet(title="鋼構續接器核對明細")
        hdrs = [
            "棟別", "SRC鋼柱", "連接板", "梁號", "梁端別", "頁碼", "軸線", "鋼構斷面",
            "鋼構上層續接器", "施工圖上層 ae", "鋼構下層續接器", "施工圖下層 ae",
            "鋼構紅點(上/下)", "施工圖 ac(上/下)", "施工圖貫穿(上/下)", "核對結果", "差異說明",
        ]
        ws_c.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(hdrs))
        ws_c["A1"] = f"{floor} SRC 鋼柱續接器（ae）雙向嚴格核對明細（共 {len(data['coupler_rows'])} 梁端）"
        ws_c["A1"].font, ws_c["A1"].fill, ws_c["A1"].alignment = F_TITLE, FILL_NAVY, AL_CENTER
        ws_c.row_dimensions[1].height = 28
        ws_c.row_dimensions[2].height = 28
        for ci, h in enumerate(hdrs, 1):
            c = ws_c.cell(2, ci, h)
            c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, AL_CENTER, BORDER_ALL

        for idx, r in enumerate(data["coupler_rows"], 1):
            ri = 2 + idx
            ws_c.row_dimensions[ri].height = 22
            vals = [
                r["building"], r["col_id"], r["cp_code"], r["beam_name"], r["side"],
                f"p{r['page']}" if str(r["page"]).isdigit() else str(r["page"]), r["axis"], r["steel_section"] or "-",
                r["steel_top"], r["shop_ae_top"], r["steel_bot"], r["shop_ae_bot"],
                f"上{r['steel_red_top']}/下{r['steel_red_bot']}",
                f"上{r['shop_ac_top']}/下{r['shop_ac_bot']}",
                f"上{r['shop_through_top']}/下{r['shop_through_bot']}",
                r["status"], r["note"],
            ]
            for ci, v in enumerate(vals, 1):
                c = ws_c.cell(ri, ci, v)
                c.border, c.font = BORDER_ALL, F_BODY
                c.alignment = AL_LEFT if ci == 17 else AL_CENTER
                if idx % 2 == 0:
                    c.fill = FILL_ZEBRA
                if ci == 16:
                    _style_stat(c, v)
                if ci in (9, 10) and r["steel_top"] != r["shop_ae_top"]:
                    c.fill, c.font = FILL_ERR, F_ERR
                if ci in (11, 12) and r["steel_bot"] != r["shop_ae_bot"]:
                    c.fill, c.font = FILL_ERR, F_ERR
        ws_c.freeze_panes = "E3"
        ws_c.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}{2 + len(data['coupler_rows'])}"
        _autofit(ws_c, max_w=46)

    # 4. 平面圖漏多梁比對（若有提供平面圖）
    if data["plan_compare_rows"]:
        ws_p = wb.create_sheet(title=f"{floor}平面圖漏多梁比對"[:31])
        hdrs = ["梁號", "結構平面圖", "檢料流水號圖", "鋼筋施工圖", "施工圖位置", "結構配筋表", "核對結果", "備註"]
        ws_p.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(hdrs))
        ws_p["A1"] = f"{floor} 結構平面圖 vs 鋼筋施工圖 漏畫 / 多畫梁比對表（共 {len(data['plan_compare_rows'])} 筆）"
        ws_p["A1"].font, ws_p["A1"].fill, ws_p["A1"].alignment = F_TITLE, FILL_NAVY, AL_CENTER
        ws_p.row_dimensions[1].height = 28
        ws_p.row_dimensions[2].height = 26
        for ci, h in enumerate(hdrs, 1):
            c = ws_p.cell(2, ci, h)
            c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, AL_CENTER, BORDER_ALL
        for idx, r in enumerate(data["plan_compare_rows"], 1):
            ri = 2 + idx
            ws_p.row_dimensions[ri].height = 21
            vals = [r["beam_name"], r["in_s1a"], r["in_num"], r["in_shop"], r["shop_locs"], r["in_s4a"], r["status"], r["note"]]
            for ci, v in enumerate(vals, 1):
                c = ws_p.cell(ri, ci, v)
                c.border, c.font = BORDER_ALL, F_BODY
                c.alignment = AL_LEFT if ci in (5, 8) else AL_CENTER
                if idx % 2 == 0:
                    c.fill = FILL_ZEBRA
                if ci == 7:
                    _style_stat(c, v)
        ws_p.freeze_panes = "B3"
        ws_p.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}{2 + len(data['plan_compare_rows'])}"
        _autofit(ws_p, max_w=54)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    print(f"[run_audit] 已輸出 Excel 報告 ({data['mode'].upper()} 模式, {len(wb.sheetnames)} 工作表) -> {out_xlsx}")


def main() -> int:
    parser = argparse.ArgumentParser(description="通用鋼筋梁施工圖交叉核對主控工具（支援純 RC 與 SRC 模式）")
    parser.add_argument("--project", default="工程專案", help="工程/專案名稱（顯示於 Excel 標題）")
    parser.add_argument("--floor", required=True, help="目標核對樓層，例如 2F、5F、B1F")
    parser.add_argument("--mode", choices=["auto", "rc", "src"], default="auto", help="核對模式：auto（依有無鋼構圖自動切換）/ rc / src")
    parser.add_argument("--shop-pdf", action="append", required=True, help="鋼筋施工圖 PDF，格式 '棟別=路徑' 或 '路徑'（可多次指定）")
    parser.add_argument("--schedule", action="append", required=True, help="結構梁配筋表 DXF 或 DWG（可多次指定）")
    parser.add_argument("--plan", default=None, help="結構平面圖 DXF 或 DWG（選用，用於漏/多梁檢查）")
    parser.add_argument("--num-plan", default=None, help="檢料單層梁流水號 DXF 或 DWG（選用）")
    parser.add_argument("--steel-dir", default=None, help="SRC 鋼柱製造圖資料夾（含 C*.dxf 或 C*.dwg；純 RC 案免填）")
    parser.add_argument("--dxf-dir", default=None, help="自動轉換 DWG 時之 DXF 輸出資料夾（選用）")
    parser.add_argument("--cover-deduct", type=int, default=10, help="箍筋長寬扣除值（cm，預設 10）")
    parser.add_argument("--small-beam-width", type=int, default=25, help="小梁寬度保護層例外門檻（cm，預設 25）")
    parser.add_argument("--web-depth", type=int, default=90, help="強制配置腰筋之梁深門檻（cm，預設 90）")
    parser.add_argument("--allow-small-beam-8cm", action=argparse.BooleanOptionalAction, default=True, help="小梁（寬<=small-beam-width）採寬減8cm/深減10cm是否直接視為相符（預設啟用）")
    parser.add_argument("--out-xlsx", required=True, help="輸出 Excel 報告完整路徑")
    parser.add_argument("--out-json", default=None, help="選用：輸出結構化 JSON 結果路徑")
    args = parser.parse_args()

    dxf_root = Path(args.dxf_dir) if args.dxf_dir else (Path(args.out_xlsx).parent / "_DXF轉換檔")
    floor = norm_floor(args.floor)

    # 1. 解析施工圖 PDF
    pdf_specs = []
    for item in args.shop_pdf:
        if "=" in item:
            lbl, p = item.split("=", 1)
            pdf_specs.append((lbl.strip(), Path(p.strip())))
        else:
            p = Path(item.strip())
            pdf_specs.append((p.stem, p))
    shop_data = parse_shop_pdfs(pdf_specs)

    # 2. 解析結構圖（若為 .dwg 自動轉 .dxf）
    schedules = []
    for s_path in args.schedule:
        dxf_p = ensure_dxf(Path(s_path), dxf_root / "結構圖")
        schedules.extend(parse_schedule_dxf(dxf_p, floor))
    plan_beams = parse_plan_dxf(ensure_dxf(Path(args.plan), dxf_root / "結構圖"), floor, False) if args.plan else []
    num_beams = parse_plan_dxf(ensure_dxf(Path(args.num_plan), dxf_root / "檢料圖"), floor, True) if args.num_plan else []

    # 3. 決定模式並解析 SRC 鋼柱製造圖（選用）
    steel_data = None
    eff_mode = args.mode
    if args.mode in ("auto", "src") and args.steel_dir:
        sdir = Path(args.steel_dir)
        # 若資料夾裡主要是 .dwg 且尚無 .dxf，自動轉檔到 dxf_root / 鋼柱製造圖
        existing_dxfs = list(sdir.glob("C*.dxf"))
        if existing_dxfs:
            steel_dxf_dir = sdir
        else:
            steel_dxf_dir = dxf_root / "鋼柱製造圖"
            batch_convert([sdir], steel_dxf_dir, pattern="C*.dwg")
        steel_data = parse_steel_dir(steel_dxf_dir, floor)
        eff_mode = "src" if steel_data else "rc"
    elif args.mode == "auto":
        eff_mode = "rc"

    print(f"[run_audit] 執行模式: {eff_mode.upper()} | 目標樓層: {floor} | 結構梁配筋數: {len(schedules)}")

    # 4. 交叉核對 + Excel 輸出
    result = run_cross_check(
        shop_data=shop_data,
        schedules=schedules,
        plan_beams=plan_beams,
        num_plan_beams=num_beams,
        steel_data=steel_data,
        mode=eff_mode,
        cover_deduct=args.cover_deduct,
        small_beam_width=args.small_beam_width,
        web_depth_threshold=args.web_depth,
        target_floor=floor,
        allow_small_beam_8cm=args.allow_small_beam_8cm,
    )
    export_excel(result, Path(args.out_xlsx), args.project, floor, args.cover_deduct)

    if args.out_json:
        jp = Path(args.out_json)
        jp.parent.mkdir(parents=True, exist_ok=True)
        jp.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    hi = sum(1 for i in result["issues"] if i["severity"] == "高")
    md = sum(1 for i in result["issues"] if i["severity"] == "中")
    inf = sum(1 for i in result["issues"] if i["severity"] == "提示")
    print(f"[run_audit] 核對完成！問題統計：高={hi}, 中={md}, 提示={inf}（總計 {len(result['issues'])} 筆）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
