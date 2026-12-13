# -*- coding: utf-8 -*-
import openpyxl
import io
import os

def is_valid_vc(vc_str):
    if not vc_str:
        return False
    vc_u = str(vc_str).strip().upper()
    invalid_keywords = ['COLUMN LABELS', 'ROW LABELS', 'GRAND TOTAL', 'COUNT OF', 'SUM OF', '(BLANK)', 'TOTAL', 'BATCH', 'LABEL', 'COLOUR', 'COLOR', 'VEHICLE CODE', 'VC NO']
    if any(kw in vc_u for kw in invalid_keywords):
        return False
    if vc_u.isdigit() and len(vc_u) < 8:
        return False
    if len(vc_u) < 4:
        return False
    return True


def _copy_row_style(ws, src_row, dst_row, max_col):
    from copy import copy
    if src_row in ws.row_dimensions and ws.row_dimensions[src_row].height is not None:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for c in range(1, max_col + 1):
        src = ws.cell(src_row, c)
        dst = ws.cell(dst_row, c)
        if src.has_style:
            dst.font = copy(src.font)
            dst.border = copy(src.border)
            dst.fill = copy(src.fill)
            dst.number_format = copy(src.number_format)
            dst.protection = copy(src.protection)
            dst.alignment = copy(src.alignment)


def _shift_rows_down(ws, start_row, n_insert, max_col):
    from copy import copy
    if n_insert <= 0:
        return
    orig_max_row = ws.max_row
    shifted_merges = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= start_row:
            shifted_merges.append((rng.min_col, rng.min_row + n_insert, rng.max_col, rng.max_row + n_insert))
            ws.unmerge_cells(str(rng))

    for r in range(orig_max_row, start_row - 1, -1):
        nr = r + n_insert
        if r in ws.row_dimensions and ws.row_dimensions[r].height is not None:
            ws.row_dimensions[nr].height = ws.row_dimensions[r].height
        for c in range(1, max_col + 1):
            src = ws.cell(r, c)
            dst = ws.cell(nr, c)
            dst.value = src.value
            if src.has_style:
                dst.font = copy(src.font)
                dst.border = copy(src.border)
                dst.fill = copy(src.fill)
                dst.number_format = copy(src.number_format)
                dst.protection = copy(src.protection)
                dst.alignment = copy(src.alignment)
            src.value = None

    for min_c, min_r, max_c, max_r in shifted_merges:
        ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)


def _infer_tcf1_metadata(vc, desc="", clr=""):
    vc_s = str(vc or "").strip().upper()
    d_s = str(desc or "").upper()
    clr_s = str(clr or "").strip().upper()
    svc = vc_s[:9] if len(vc_s) >= 9 else vc_s
    suf = vc_s[8:] if len(vc_s) >= 12 else ""

    dt_suffixes = {
        "APWR", "ARUR", "AR9R", "AQTR", "ARKR", "AQ7R", "AQ5R",
        "AKUR", "ANGR", "AR0R", "AR1R", "APPR", "AQIR", "ARAR", "ARIR", "ARJR",
    }
    if clr_s:
        stdt = "DT" if "-" in clr_s else "ST"
    elif suf in dt_suffixes:
        stdt = "DT"
    else:
        stdt = "ST"

    clr_out = clr_s if clr_s else ("PSW" if suf == "AIJR" else ("PSW-GBK" if suf == "APWR" else None))

    if vc_s.startswith("5442") or "ALTROZ" in d_s:
        ppl = "Altroz"
    elif vc_s.startswith("5468") or "PUNCH.EV" in d_s or "PUNCH EV" in d_s:
        ppl = "Nova MCE"
    elif vc_s.startswith("5485") or " SA" in d_s:
        ppl = "Punch SA"
    else:
        ppl = "Punch MCE"

    eng_short = None
    engine_code = None
    if ppl == "Nova MCE":
        eng_short = "LR"
        engine_code = 546880400101
    elif ppl == "Punch MCE":
        if "CNG" in d_s and "AMT" in d_s:
            eng_short, engine_code = "CNG AMT", "54970000PTP031"
        elif "CNG" in d_s or svc.startswith(("54971225", "549718", "549722", "549728", "549734", "549740", "549746")):
            eng_short, engine_code = "CNG", "54970000PTP005"
        elif "TC" in d_s:
            eng_short, engine_code = "TC", "54970000PTP002"
        elif "AMT" in d_s or "PAMT" in d_s:
            eng_short, engine_code = "AMT", "54970000PTP004"
        elif "PMT" in d_s or " MT" in d_s:
            eng_short, engine_code = "MT ESS", "54970000PTP003"
    elif ppl == "Punch SA":
        if "AMT" in d_s and vc_s.startswith("5485"):
            eng_short, engine_code = "AMT", "54850000PTP002"
        elif "TC" in d_s:
            eng_short, engine_code = "TC", "54970000PTP002"
        elif "PMT" in d_s or " MT" in d_s:
            eng_short, engine_code = "MT ESS", "54970000PTP006"
    elif ppl == "Altroz":
        if "DMT" in d_s:
            eng_short, engine_code = "DMT", "54420000PTD003"
        elif "CNG" in d_s:
            eng_short, engine_code = "CNG", "54420000PTP034"
        elif "DCT" in d_s or "PDCA" in d_s:
            eng_short, engine_code = "DCT", "54420000PTP025"
        elif "AMT" in d_s or "PAMT" in d_s:
            eng_short, engine_code = "AMT", "54420000PTP032"
        elif "PMT" in d_s or " MT" in d_s:
            eng_short, engine_code = "MT", "54420000PTP020"

    return eng_short, ppl, stdt, engine_code, svc, clr_out


def _infer_tcf2_metadata(vc, desc="", clr=""):
    vc_s = str(vc or "").strip().upper()
    d_s = str(desc or "").upper()
    clr_s = str(clr or "").strip().upper()
    svc = vc_s[:9] if len(vc_s) >= 9 else vc_s
    suf = vc_s[8:] if len(vc_s) >= 12 else ""

    if "HARRIER.EV" in d_s or vc_s.startswith(("5473", "5612")):
        ppl = "Harrier EV"
    elif "SAFARI.EV" in d_s or vc_s.startswith("5483"):
        ppl = "Safari EV"
    elif "HARRIER" in d_s or vc_s.startswith(("5465", "5478", "5604", "5609", "5618")):
        ppl = "Harrier"
    elif "SAFARI" in d_s or vc_s.startswith(("5466", "5479", "5605", "5608", "5610", "5620")):
        ppl = "Safari"
    else:
        ppl = None

    dt_suffixes = {
        "APWR", "APXR", "APYR", "APZR", "AQ3R", "AQ5R", "AQ6R", "AQ7R",
        "AQFR", "AQGR", "AQHR", "AQIR", "AQLR", "AQTR", "ARLR", "ARWR",
        "AQRR", "ARAR", "ASYR", "ASZR", "ATBR", "ATCR", "ATTR", "XXXX",
    }
    if clr_s:
        stdt = "DT" if "-" in clr_s else "ST"
    elif suf in dt_suffixes:
        stdt = "DT"
    else:
        stdt = "ST"

    eng_short = None
    engine_pn = None
    if ppl == "Harrier EV":
        eng_short = "4X2 LR"
        engine_pn = 547380400103
    elif ppl == "Safari EV":
        eng_short = "4X2 LR"
        engine_pn = "547380400103,"
    elif vc_s.startswith(("5478", "5479", "5609", "5610")) or " P " in d_s or " BS6 P" in d_s or " P2 P" in d_s:
        if " A " in d_s or " AT" in d_s:
            eng_short, engine_pn = "TGDi AT", "54780000PTP002"
        elif " M " in d_s or " MT" in d_s:
            eng_short, engine_pn = "TGDi MT", "54780000PTP001"
    elif vc_s.startswith(("5465", "5466", "5604", "5605", "5608", "5618", "5620")) or " D " in d_s or " BS6 D" in d_s or " P2 D" in d_s:
        if " A " in d_s or " AT" in d_s:
            eng_short, engine_pn = "AT", 572900000118
        elif " M " in d_s or " MT" in d_s:
            eng_short, engine_pn = "MT", 572900000120

    return eng_short, ppl, stdt, engine_pn, svc


def _find_total_row_color_plan(ws, data_start, is_tcf1):
    sum_col = 11 if is_tcf1 else 12
    for r in range(data_start, ws.max_row + 1):
        vc_val = ws.cell(r, 3).value
        fv = ws.cell(r, sum_col).value
        if (vc_val is None or str(vc_val).strip() == "") and isinstance(fv, str) and "=SUM(" in fv.upper():
            return r
    # Fallback: first blank Col C row after populated VCs
    last_vc = data_start - 1
    for r in range(data_start, ws.max_row + 1):
        if ws.cell(r, 3).value is not None and str(ws.cell(r, 3).value).strip() != "":
            last_vc = r
    return last_vc + 1


def repair_workbook_structure_and_formulas(wb, track, extra_vc_info=None, include_extra_vcs=False):
    """
    Keeps VIN Color Plan and Plan Summary resilient when new VCs are added manually or arrive
    in Today's VIN List / Paint Float / BIW / Day 1 Sequence:
    1. Auto-appends any active VC missing from VIN Color Plan / Vin Color Plan before Total row.
    2. Restores COUNTIF, LEFT, SUM, Model Ratio, Painting Ratio, and biw Next 2 days VLOOKUP formulas.
    3. Auto-adds missing active Short VCs to Plan Summary before the appropriate section subtotal.
    4. Replaces blank or accidentally hardcoded Actual VIN / Expected VIN / Day 1-4 cells with SUMIF formulas,
       and aligns section subtotals and Engine Summary SUMIF ranges.
    """
    from openpyxl.utils import get_column_letter

    is_tcf1 = (track == "TCF1")
    color_sheet_name = "VIN Color Plan" if "VIN Color Plan" in wb.sheetnames else ("Vin Color Plan" if "Vin Color Plan" in wb.sheetnames else None)
    if not color_sheet_name:
        return wb

    ve_sheet_name = "VIN & Expected VIN" if "VIN & Expected VIN" in wb.sheetnames else ("VIN & Expected VIN " if "VIN & Expected VIN " in wb.sheetnames else None)
    ve_ref_name = f"'{ve_sheet_name}'" if ve_sheet_name else "'VIN & Expected VIN'"
    vcp_ref_name = f"'{color_sheet_name}'"

    ws_vcp = wb[color_sheet_name]
    data_start = 3 if is_tcf1 else 2

    # Fix '#REF!' VLOOKUPs in biw Next 2 days (TCF-1)
    if "biw Next 2 days" in wb.sheetnames:
        ws_biw = wb["biw Next 2 days"]
        for r in range(2, ws_biw.max_row + 1):
            fv = ws_biw.cell(r, 5).value
            if isinstance(fv, str) and "#REF!" in fv.upper():
                ws_biw.cell(r, 5).value = f"=VLOOKUP(B{r},{vcp_ref_name}!C:E,3,0)"

    # Gather descriptions/colors & active VCs from workbook sheets + extra_vc_info
    observed_info = {}
    if extra_vc_info:
        for k, v in extra_vc_info.items():
            if k and is_valid_vc(k):
                vc_u = str(k).strip().upper()
                d_v, c_v = (v[0] if len(v) > 0 else ""), (v[1] if len(v) > 1 else "")
                observed_info[vc_u] = (d_v or "", c_v or "")

    active_vcs = []
    if include_extra_vcs and extra_vc_info:
        active_vcs.extend(k.strip().upper() for k in extra_vc_info.keys() if is_valid_vc(k))

    if ve_sheet_name:
        ws_ve = wb[ve_sheet_name]
        for r in range(3, ws_ve.max_row + 1):
            for vc_col, d_col, c_col in [(2, 3, 4), (7, 8, 9)]:
                v = ws_ve.cell(r, vc_col).value
                if v is not None and is_valid_vc(v):
                    vc_u = str(v).strip().upper()
                    active_vcs.append(vc_u)
                    d_val = str(ws_ve.cell(r, d_col).value or "").strip()
                    c_val = str(ws_ve.cell(r, c_col).value or "").strip()
                    prev_d, prev_c = observed_info.get(vc_u, ("", ""))
                    if d_val or c_val or vc_u not in observed_info:
                        observed_info[vc_u] = (d_val or prev_d, c_val or prev_c)

    if "Day 1 Sequence" in wb.sheetnames:
        ws_d1 = wb["Day 1 Sequence"]
        for r in range(3, ws_d1.max_row + 1):
            v = ws_d1.cell(r, 2).value
            if v is not None and is_valid_vc(v):
                vc_u = str(v).strip().upper()
                active_vcs.append(vc_u)
                d_val = str(ws_d1.cell(r, 3).value or "").strip()
                c_val = str(ws_d1.cell(r, 4).value or "").strip()
                prev_d, prev_c = observed_info.get(vc_u, ("", ""))
                if d_val or c_val or vc_u not in observed_info:
                    observed_info[vc_u] = (d_val or prev_d, c_val or prev_c)

    if "biw Next 2 days" in wb.sheetnames:
        ws_biw = wb["biw Next 2 days"]
        for c_idx in (2, 3, 4):
            for r in range(2, ws_biw.max_row + 1):
                v = ws_biw.cell(r, c_idx).value
                if v is not None and is_valid_vc(v):
                    active_vcs.append(str(v).strip().upper())

    total_row = _find_total_row_color_plan(ws_vcp, data_start, is_tcf1)
    existing_vcp = {}
    max_sr = 0
    for r in range(data_start, total_row):
        sr_v = ws_vcp.cell(r, 1).value
        if isinstance(sr_v, (int, float)):
            max_sr = max(max_sr, int(sr_v))
        vc_v = ws_vcp.cell(r, 3).value
        if vc_v is not None and str(vc_v).strip() != "":
            existing_vcp[str(vc_v).strip().upper()] = r

    # Preserve unique missing VCs in order of appearance
    missing_vcp_vcs = []
    seen_missing = set()
    for vc_u in active_vcs:
        if vc_u not in existing_vcp and vc_u not in seen_missing:
            missing_vcp_vcs.append(vc_u)
            seen_missing.add(vc_u)

    added_full_vcs = []
    if missing_vcp_vcs:
        max_col_vcp = max(ws_vcp.max_column, 18 if is_tcf1 else 21)
        _shift_rows_down(ws_vcp, total_row, len(missing_vcp_vcs), max_col_vcp)
        style_src = max(data_start, total_row - 1)
        for i, vc_u in enumerate(missing_vcp_vcs):
            nr = total_row + i
            _copy_row_style(ws_vcp, style_src, nr, max_col_vcp)
            d_val, c_val = observed_info.get(vc_u, ("", ""))
            ws_vcp.cell(nr, 1).value = max_sr + i + 1
            ws_vcp.cell(nr, 3).value = vc_u
            if is_tcf1:
                eng_s, ppl, stdt, _eng_cd, svc, clr_out = _infer_tcf1_metadata(vc_u, d_val, c_val)
                ws_vcp.cell(nr, 2).value = eng_s
                ws_vcp.cell(nr, 4).value = svc
                ws_vcp.cell(nr, 5).value = d_val or f"NEW VC ({svc})"
                ws_vcp.cell(nr, 6).value = clr_out
                ws_vcp.cell(nr, 8).value = ppl
                ws_vcp.cell(nr, 9).value = stdt
                ws_vcp.cell(nr, 16).value = 0
            else:
                eng_s, ppl, stdt, _eng_pn, svc = _infer_tcf2_metadata(vc_u, d_val, c_val)
                ws_vcp.cell(nr, 2).value = eng_s
                ws_vcp.cell(nr, 4).value = f"=LEFT(C{nr},9)"
                ws_vcp.cell(nr, 5).value = d_val or f"NEW VC ({svc})"
                ws_vcp.cell(nr, 6).value = c_val or None
                ws_vcp.cell(nr, 8).value = ppl
                ws_vcp.cell(nr, 9).value = stdt
                ws_vcp.cell(nr, 19).value = 0
            existing_vcp[vc_u] = nr
            added_full_vcs.append(vc_u)
        total_row += len(missing_vcp_vcs)

    last_data_row = total_row - 1
    active_short_vcs = set()
    vc_meta_by_short = {}
    for vc_u in active_vcs:
        if len(vc_u) >= 9:
            active_short_vcs.add(vc_u[:9])

    # Enforce formulas and missing metadata across all Color Plan data rows
    for r in range(data_start, last_data_row + 1):
        vc_raw = ws_vcp.cell(r, 3).value
        if not vc_raw:
            continue
        vc_u = str(vc_raw).strip().upper()
        desc_v = str(ws_vcp.cell(r, 5).value or "").strip()
        clr_v = str(ws_vcp.cell(r, 6).value or "").strip()

        if is_tcf1:
            eng_s, ppl, stdt, eng_cd, svc, clr_out = _infer_tcf1_metadata(vc_u, desc_v, clr_v)
            if not ws_vcp.cell(r, 4).value:
                ws_vcp.cell(r, 4).value = svc
            if ws_vcp.cell(r, 2).value is None and eng_s:
                ws_vcp.cell(r, 2).value = eng_s
            if ws_vcp.cell(r, 8).value is None and ppl:
                ws_vcp.cell(r, 8).value = ppl
            if ws_vcp.cell(r, 9).value is None and stdt:
                ws_vcp.cell(r, 9).value = stdt
            if ws_vcp.cell(r, 16).value is None:
                ws_vcp.cell(r, 16).value = 0

            ws_vcp.cell(r, 11).value = f"=COUNTIF('Day 1 Sequence'!B:B,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 12).value = f"=COUNTIF('biw Next 2 days'!B:B,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 13).value = f"=COUNTIF('biw Next 2 days'!C:C,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 14).value = f"=COUNTIF('biw Next 2 days'!D:D,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 17).value = f"=COUNTIF({ve_ref_name}!B:B,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 18).value = f"=COUNTIF({ve_ref_name}!G:G,{vcp_ref_name}!C{r})"
            if svc not in vc_meta_by_short:
                vc_meta_by_short[svc] = (desc_v or observed_info.get(vc_u, ("", ""))[0] or f"NEW VC ({svc})", eng_cd, ppl)
        else:
            eng_s, ppl, stdt, eng_pn, svc = _infer_tcf2_metadata(vc_u, desc_v, clr_v)
            ws_vcp.cell(r, 4).value = f"=LEFT(C{r},9)"
            ppl_cur = ws_vcp.cell(r, 8).value
            if ppl_cur is None or (ppl == "Safari EV" and ppl_cur != "Safari EV") or (ppl == "Harrier EV" and ppl_cur != "Harrier EV"):
                if ppl:
                    ws_vcp.cell(r, 8).value = ppl
            if ws_vcp.cell(r, 9).value is None and stdt:
                ws_vcp.cell(r, 9).value = stdt

            ws_vcp.cell(r, 12).value = f"=COUNTIF('Day 1 Sequence'!B:B,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 13).value = f"=COUNTIF('biw Next 2 days'!B:B,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 14).value = f"=COUNTIF('biw Next 2 days'!C:C,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 15).value = f"=COUNTIF('biw Next 2 days'!D:D,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 20).value = f"=COUNTIF({ve_ref_name}!B:B,{vcp_ref_name}!C{r})"
            ws_vcp.cell(r, 21).value = f"=COUNTIF({ve_ref_name}!G:G,{vcp_ref_name}!C{r})"
            if svc not in vc_meta_by_short:
                vc_meta_by_short[svc] = (desc_v or observed_info.get(vc_u, ("", ""))[0] or f"NEW VC ({svc})", eng_pn, ppl or "Harrier")

    # Fix Color Plan Total row and Ratio tables
    if is_tcf1:
        for col_idx in (11, 12, 13, 14, 17, 18):
            ltr = get_column_letter(col_idx)
            ws_vcp.cell(total_row, col_idx).value = f"=SUM({ltr}{data_start}:{ltr}{last_data_row})"
    else:
        tcf2_val_cols = (12, 13, 14, 15, 20, 21)
        for col_idx in tcf2_val_cols:
            ltr = get_column_letter(col_idx)
            ws_vcp.cell(total_row, col_idx).value = f"=SUM({ltr}{data_start}:{ltr}{last_data_row})"

        # Scan Model Ratio and Painting Ratio blocks below total_row
        model_rows = []
        paint_rows = []
        mode = None
        for r in range(total_row + 1, ws_vcp.max_row + 1):
            e_val = str(ws_vcp.cell(r, 5).value or "").strip().upper()
            f_val = str(ws_vcp.cell(r, 6).value or "").strip()
            has_sum = isinstance(ws_vcp.cell(r, 12).value, str) and "=SUM(" in ws_vcp.cell(r, 12).value.upper()
            if "MODEL RATIO" in e_val:
                mode = "MODEL"
            elif "PAINTING RATIO" in e_val:
                mode = "PAINT"

            if mode == "MODEL":
                if f_val:
                    model_rows.append(r)
                elif has_sum and model_rows:
                    for col_idx in tcf2_val_cols:
                        ltr = get_column_letter(col_idx)
                        ws_vcp.cell(r, col_idx).value = f"=SUM({ltr}{model_rows[0]}:{ltr}{model_rows[-1]})"
                    mode = None
            elif mode == "PAINT":
                if f_val:
                    paint_rows.append(r)
                elif has_sum and paint_rows:
                    for col_idx in tcf2_val_cols:
                        ltr = get_column_letter(col_idx)
                        ws_vcp.cell(r, col_idx).value = f"=SUM({ltr}{paint_rows[0]}:{ltr}{paint_rows[-1]})"
                    mode = None

        for r in model_rows:
            for col_idx in tcf2_val_cols:
                ltr = get_column_letter(col_idx)
                ws_vcp.cell(r, col_idx).value = f"=SUMIF($H${data_start}:$H${last_data_row},F{r},{ltr}${data_start}:{ltr}${last_data_row})"
        for r in paint_rows:
            for col_idx in tcf2_val_cols:
                ltr = get_column_letter(col_idx)
                ws_vcp.cell(r, col_idx).value = f"=SUMIF($I${data_start}:$I${last_data_row},F{r},{ltr}${data_start}:{ltr}${last_data_row})"

    added_short_vcs = []
    if "Plan Summary" in wb.sheetnames:
        ws_ps = wb["Plan Summary"]
        if is_tcf1:
            added_short_vcs = _sync_tcf1_plan_summary(ws_ps, vcp_ref_name, vc_meta_by_short, active_short_vcs)
        else:
            added_short_vcs = _sync_tcf2_plan_summary(ws_ps, vcp_ref_name, vc_meta_by_short, active_short_vcs)

    prev_rep = getattr(wb, "auto_repaired_info", None) or {}
    prev_full = list(prev_rep.get("added_vcs", []))
    prev_short = list(prev_rep.get("added_short_vcs", []))
    for vc_x in added_full_vcs:
        if vc_x not in prev_full:
            prev_full.append(vc_x)
    for sc_x in added_short_vcs:
        if sc_x not in prev_short:
            prev_short.append(sc_x)
    wb.auto_repaired_info = {
        "added_vcs": prev_full,
        "added_short_vcs": prev_short,
    }
    return wb


def _sync_tcf1_plan_summary(ws_ps, vcp_ref_name, vc_meta_by_short, active_short_vcs):
    from openpyxl.utils import get_column_letter

    def locate_structure():
        grand_total = None
        subtotals = []  # ordered list of (section_tag, row_idx)
        existing_shorts = set()
        sec_prefixes = []
        for r in range(4, ws_ps.max_row + 1):
            a_val = str(ws_ps.cell(r, 1).value or "").strip()
            a_up = a_val.upper()
            c_val = str(ws_ps.cell(r, 3).value or "").strip().upper()
            e_val = str(ws_ps.cell(r, 5).value or "").upper()
            h_val = str(ws_ps.cell(r, 8).value or "").upper()
            if a_up == "TOTAL" or ("TOTAL" in a_up and "+" in e_val):
                grand_total = r
                break
            is_sub_row = (c_val == "") and (
                "=SUM(" in e_val or "=SUM(" in h_val or
                any(k in a_up for k in ("ALTROZ ICE", "PUNCH ICE", "PUNCH SOUTH AFRICA")) or
                a_up.replace("  ", " ") == "PUNCH EV"
            )
            if is_sub_row:
                if "ALTROZ" in a_up or any(p.startswith("5442") for p in sec_prefixes):
                    tag = "ALTROZ"
                elif "SOUTH AFRICA" in a_up or any(p.startswith("5485") for p in sec_prefixes):
                    tag = "SA"
                elif "EV" in a_up or any(p.startswith("5468") for p in sec_prefixes):
                    tag = "EV"
                else:
                    tag = "PUNCH"
                subtotals.append((tag, r))
                sec_prefixes = []
            elif c_val:
                existing_shorts.add(c_val)
                sec_prefixes.append(c_val)
        return subtotals, grand_total, existing_shorts

    subtotals, grand_total, existing_shorts = locate_structure()
    if grand_total is None or not subtotals:
        return []

    sub_by_tag = {tag: sr for tag, sr in subtotals}
    missing_shorts = sorted(s for s in active_short_vcs if s not in existing_shorts)
    added_shorts = []
    for svc in missing_shorts:
        desc_v, eng_cd, ppl = vc_meta_by_short.get(svc, (f"NEW VC ({svc})", None, "Punch MCE"))
        if ppl == "Altroz" and "ALTROZ" in sub_by_tag:
            ins_row = sub_by_tag["ALTROZ"]
        elif ppl == "Nova MCE" and "EV" in sub_by_tag:
            ins_row = sub_by_tag["EV"]
        elif ppl == "Punch SA" and "SA" in sub_by_tag:
            ins_row = sub_by_tag["SA"]
        else:
            ins_row = sub_by_tag.get("PUNCH", subtotals[-1][1])

        _shift_rows_down(ws_ps, ins_row, 1, 11)
        style_src = max(4, ins_row - 1)
        _copy_row_style(ws_ps, style_src, ins_row, 11)
        ws_ps.cell(ins_row, 1).value = desc_v
        ws_ps.cell(ins_row, 2).value = eng_cd
        ws_ps.cell(ins_row, 3).value = svc
        ws_ps.cell(ins_row, 4).value = 0
        added_shorts.append(svc)
        subtotals, grand_total, existing_shorts = locate_structure()
        sub_by_tag = {tag: sr for tag, sr in subtotals}

    prev_end = 3
    tcf1_col_map = [(5, "Q"), (6, "R"), (8, "K"), (9, "L"), (10, "M"), (11, "N")]
    ev_last_row = subtotals[-1][1] - 1
    ev_sub_row = subtotals[-1][1]

    for tag, sub_r in subtotals:
        sec_start = prev_end + 1
        sec_end = sub_r - 1
        for r in range(sec_start, sec_end + 1):
            if ws_ps.cell(r, 3).value:
                for ps_col, vcp_col in tcf1_col_map:
                    ws_ps.cell(r, ps_col).value = f"=SUMIF({vcp_ref_name}!D:D,'Plan Summary'!C{r},{vcp_ref_name}!{vcp_col}:{vcp_col})"
        for c in (5, 6, 7, 8, 9, 10, 11):
            ltr = get_column_letter(c)
            ws_ps.cell(sub_r, c).value = f"=SUM({ltr}{sec_start}:{ltr}{sec_end})"
        if tag == "EV":
            ev_last_row = sec_end
            ev_sub_row = sub_r
        prev_end = sub_r

    sub_row_nums = [sr for _, sr in subtotals]
    for c in (4, 5, 6, 7, 8, 9, 10, 11):
        ltr = get_column_letter(c)
        refs = ",".join(f"{ltr}{sr}" for sr in sub_row_nums)
        ws_ps.cell(grand_total, c).value = f"=SUM({refs})"

    # Repair Engine Summary rows below grand_total
    eng_start = None
    eng_total_row = None
    battery_row = None
    for r in range(grand_total + 1, ws_ps.max_row + 1):
        a_val = str(ws_ps.cell(r, 1).value or "").strip()
        b_val = str(ws_ps.cell(r, 2).value or "").strip()
        c_val = str(ws_ps.cell(r, 3).value or "").strip()
        if "TOTAL" in a_val.upper() and "ENGINE" in a_val.upper():
            eng_total_row = r
            break
        if a_val:
            if eng_start is None:
                eng_start = r
            if "BATTERY" in c_val.upper() or a_val == "546880400101":
                battery_row = r

    if eng_start and eng_total_row:
        for r in range(eng_start, eng_total_row):
            if not ws_ps.cell(r, 1).value:
                continue
            if r == battery_row:
                ws_ps.cell(r, 5).value = f"=E{ev_sub_row}"
                ws_ps.cell(r, 6).value = f"=F{ev_sub_row}"
                ws_ps.cell(r, 8).value = f"=SUMIF($B$4:$B${ev_last_row},A{r},H$4:H${ev_last_row})"
                ws_ps.cell(r, 9).value = f"=SUMIF($B$4:$B${ev_last_row},A{r},I$4:I${ev_last_row})"
                ws_ps.cell(r, 10).value = f"=J{ev_sub_row}"
                ws_ps.cell(r, 11).value = f"=K{ev_sub_row}"
            else:
                for c in (5, 6, 8, 9, 10, 11):
                    ltr = get_column_letter(c)
                    ws_ps.cell(r, c).value = f"=SUMIF($B$4:$B${ev_last_row},A{r},{ltr}$4:{ltr}${ev_last_row})"

        # Determine whether Altroz engine rows (e.g. D=0) should be included: always sum all engine rows eng_start..eng_total_row-1
        for c in (4, 5, 6, 7, 8, 9, 10, 11):
            ltr = get_column_letter(c)
            ws_ps.cell(eng_total_row, c).value = f"=SUM({ltr}{eng_start}:{ltr}{eng_total_row - 1})"

    return added_shorts


def _sync_tcf2_plan_summary(ws_ps, vcp_ref_name, vc_meta_by_short, active_short_vcs):
    from openpyxl.utils import get_column_letter

    def locate_structure():
        subtotals = []
        grand_total = None
        existing_shorts = set()
        for r in range(4, ws_ps.max_row + 1):
            b_val = ws_ps.cell(r, 2).value
            d_val = ws_ps.cell(r, 4).value
            f_val = ws_ps.cell(r, 6).value
            i_val = ws_ps.cell(r, 9).value
            if b_val is None and d_val is None:
                is_sum_row = any(isinstance(x, str) and "=SUM(" in x.upper() for x in (f_val, i_val, ws_ps.cell(r, 5).value))
                is_add_row = any(isinstance(x, str) and x.startswith("=") and "+" in x for x in (f_val, i_val, ws_ps.cell(r, 12).value))
                if is_sum_row or is_add_row:
                    # Grand total has comma-separated args or '+' summing multiple subtotals, OR follows all section subtotals right before blank/Engine
                    fv_str = str(f_val or "").upper()
                    iv_str = str(i_val or "").upper()
                    if "," in fv_str or "," in iv_str or ("+" in fv_str) or ("+" in iv_str):
                        grand_total = r
                        break
                    subtotals.append(r)
            elif d_val is not None and str(d_val).strip() != "":
                existing_shorts.add(str(d_val).strip().upper())
            if isinstance(b_val, str) and "DIESEL" in b_val.upper():
                break
        return subtotals, grand_total, existing_shorts

    subtotals, grand_total, existing_shorts = locate_structure()
    if grand_total is None or not subtotals:
        return []

    available_engine_pns = set()
    for r in range(grand_total + 1, ws_ps.max_row + 1):
        b_v = ws_ps.cell(r, 2).value
        if b_v is not None:
            available_engine_pns.add(str(b_v).strip())

    missing_shorts = sorted(s for s in active_short_vcs if s not in existing_shorts)
    added_shorts = []
    for svc in missing_shorts:
        desc_v, eng_pn, ppl = vc_meta_by_short.get(svc, (f"NEW VC ({svc})", None, "Harrier"))
        if eng_pn == "547380400103," and "547380400103," not in available_engine_pns and "547380400103" in available_engine_pns:
            eng_pn = 547380400103
        if ppl == "Harrier":
            target_idx = 0
        elif ppl == "Safari":
            target_idx = min(1, len(subtotals) - 1)
        elif ppl == "Harrier EV":
            target_idx = min(2, len(subtotals) - 1)
        else:
            target_idx = len(subtotals) - 1

        ins_row = subtotals[target_idx]
        _shift_rows_down(ws_ps, ins_row, 1, 12)
        style_src = max(4, ins_row - 1)
        _copy_row_style(ws_ps, style_src, ins_row, 12)
        ws_ps.cell(ins_row, 2).value = desc_v
        ws_ps.cell(ins_row, 3).value = eng_pn
        ws_ps.cell(ins_row, 4).value = svc
        ws_ps.cell(ins_row, 5).value = 0
        added_shorts.append(svc)
        subtotals, grand_total, existing_shorts = locate_structure()

    tcf2_col_map = [(6, "T"), (7, "U"), (9, "L"), (10, "M"), (11, "N"), (12, "O")]
    prev_end = 3
    for sub_r in subtotals:
        sec_start = prev_end + 1
        sec_end = sub_r - 1
        for r in range(sec_start, sec_end + 1):
            if ws_ps.cell(r, 4).value:
                if ws_ps.cell(r, 5).value is None:
                    ws_ps.cell(r, 5).value = 0
                for ps_col, vcp_col in tcf2_col_map:
                    ws_ps.cell(r, ps_col).value = f"=SUMIF({vcp_ref_name}!D:D,'Plan Summary'!D{r},{vcp_ref_name}!{vcp_col}:{vcp_col})"
        for c in (5, 6, 7, 9, 10, 11, 12):
            ltr = get_column_letter(c)
            ws_ps.cell(sub_r, c).value = f"=SUM({ltr}{sec_start}:{ltr}{sec_end})"
        prev_end = sub_r

    last_model_end = subtotals[-1]
    for c in (5, 6, 7, 9, 10, 11, 12):
        ltr = get_column_letter(c)
        refs = ",".join(f"{ltr}{sr}" for sr in subtotals)
        ws_ps.cell(grand_total, c).value = f"=SUM({refs})"

    # Repair Engine Summary rows below grand_total
    eng_rows = []
    ev_rows = []
    ev_total_row = None
    eng_grand_row = None
    is_simple_eng_total = False
    for r in range(grand_total + 1, ws_ps.max_row + 1):
        b_val = ws_ps.cell(r, 2).value
        c_val = str(ws_ps.cell(r, 3).value or "").strip()
        b_up = str(b_val or "").strip().upper()
        if "EV TOTAL" in b_up:
            ev_total_row = r
        elif "GRAND TOTAL" in b_up:
            eng_grand_row = r
            break
        elif "TOTAL" in b_up and "ENGINE" in b_up and "ICE" not in b_up:
            eng_grand_row = r
            is_simple_eng_total = True
            break
        elif b_val is not None and c_val != "" and not any(k in b_up for k in ("ENGINE", "TOTAL")):
            eng_rows.append(r)
            for c in (6, 7, 8, 9, 10, 11, 12):
                ltr = get_column_letter(c)
                ws_ps.cell(r, c).value = f"=SUMIF($C$4:$C${last_model_end},$B{r},{ltr}$4:{ltr}${last_model_end})"
            if "EV" in c_val.upper() or "547380400103" in str(b_val):
                ev_rows.append(r)

    if ev_total_row and ev_rows:
        for c in (6, 7, 8, 9, 10, 11, 12):
            ltr = get_column_letter(c)
            ws_ps.cell(ev_total_row, c).value = f"=SUM({ltr}{ev_rows[0]}:{ltr}{ev_rows[-1]})"
    if eng_grand_row:
        if is_simple_eng_total and eng_rows:
            for c in (6, 7, 8, 9, 10, 11, 12):
                ltr = get_column_letter(c)
                ws_ps.cell(eng_grand_row, c).value = f"=SUM({ltr}{eng_rows[0]}:{ltr}{eng_rows[-1]})"
        else:
            # Dec-26 Grand Total sums Diesel Engine + TGDI Engine + EV Total
            f_grand = ws_ps.cell(eng_grand_row, 6).value
            if isinstance(f_grand, str) and f_grand.startswith("=SUM("):
                ws_ps.cell(eng_grand_row, 12).value = f_grand.replace("F", "L")

    return added_shorts

def parse_html_wip_vcs(file_like_or_path):
    """
    Parses HTML-based tables or Excel-based WIP files dynamically
    to extract VEHICLE CODE and PLATE PUNCH DATE.
    """
    import pandas as pd
    import io
    
    try:
        # Read prefix/content to detect format
        if hasattr(file_like_or_path, 'read'):
            if hasattr(file_like_or_path, 'seek'):
                file_like_or_path.seek(0)
            content = file_like_or_path.read()
            if hasattr(file_like_or_path, 'seek'):
                file_like_or_path.seek(0)
                
            prefix = content[:300].lower()
            if b'<table' in prefix or b'<style' in prefix or b'<html' in prefix:
                # HTML parser
                from bs4 import BeautifulSoup
                soup = BeautifulSoup(content, 'html.parser')
                rows = []
                for tr in soup.find_all('tr'):
                    cells = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
                    if cells:
                        rows.append(cells)
                if len(rows) < 2:
                    return []
                headers = rows[0]
                data = rows[1:]
                df = pd.DataFrame(data, columns=headers)
            else:
                # Excel reader
                filename = getattr(file_like_or_path, 'name', '').lower()
                if filename.endswith('.xlsb'):
                    df = pd.read_excel(io.BytesIO(content), engine='pyxlsb')
                else:
                    try:
                        df = pd.read_excel(io.BytesIO(content))
                    except Exception:
                        try:
                            dfs = pd.read_html(io.BytesIO(content), header=0)
                            df = dfs[0]
                        except Exception as e_inner:
                            raise ValueError(f"Could not read excel or HTML file: {e_inner}")
        else:
            # File path
            with open(file_like_or_path, 'rb') as f:
                prefix = f.read(300).lower()
                
            if b'<table' in prefix or b'<style' in prefix or b'<html' in prefix:
                from bs4 import BeautifulSoup
                with open(file_like_or_path, 'r', encoding='utf-8', errors='ignore') as f:
                    content = f.read()
                soup = BeautifulSoup(content, 'html.parser')
                rows = []
                for tr in soup.find_all('tr'):
                    cells = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
                    if cells:
                        rows.append(cells)
                if len(rows) < 2:
                    return []
                headers = rows[0]
                data = rows[1:]
                df = pd.DataFrame(data, columns=headers)
            else:
                filename = str(file_like_or_path).lower()
                if filename.endswith('.xlsb'):
                    df = pd.read_excel(file_like_or_path, engine='pyxlsb')
                else:
                    try:
                        df = pd.read_excel(file_like_or_path)
                    except Exception:
                        try:
                            dfs = pd.read_html(file_like_or_path, header=0)
                            df = dfs[0]
                        except Exception as e_inner:
                            raise ValueError(f"Could not read excel or HTML file: {e_inner}")
    except Exception as e:
        print(f"Failed to read WIP file: {e}")
        return []
        
    if df.empty:
        return []
        
    vc_col = None
    date_col = None
    for col in df.columns:
        col_clean = str(col).strip().upper()
        if 'VEHICLE CODE' in col_clean or 'VC' in col_clean:
            vc_col = col
        if 'PLATE PUNCH DATE' in col_clean or 'PUNCH' in col_clean:
            date_col = col
            
    if vc_col is None:
        vc_col = df.columns[4] if len(df.columns) > 4 else None
    if date_col is None:
        date_col = df.columns[8] if len(df.columns) > 8 else None
        
    # Detect description and color columns
    desc_col = None
    color_col = None
    for col in df.columns:
        col_clean = str(col).strip().upper()
        if 'SALES DESCRIPTION' in col_clean or 'DESC' in col_clean:
            desc_col = col
        if 'COLOR' in col_clean or 'COLOUR' in col_clean:
            color_col = col
            
    records = []
    for idx, row in df.iterrows():
        vc_val = row[vc_col] if vc_col is not None else None
        date_val = row[date_col] if date_col is not None else None
        desc_val = row[desc_col] if desc_col is not None else ''
        color_val = row[color_col] if color_col is not None else ''
        
        vc_str = str(vc_val).strip().upper() if vc_val is not None else ''
        desc_str = str(desc_val).strip().upper()
        color_str = str(color_val).strip().upper()
        
        # Apply Pune plant exclusions
        if vc_str.startswith('5442') or 'ALTROZ' in desc_str or color_str == '000' or '000' in color_str:
            continue
            
        if vc_val is not None and str(vc_val).strip() != '':
            records.append({
                'vc': vc_str,
                'date_str': str(date_val).strip() if date_val is not None else ''
            })
            
    return records

def initialize_tcf1_workbook(file_path_or_stream):
    """
    Initializes the TCF-1 workbook for the new day's planning run:
    1. Copies yesterday's Day 1 date and values (col H) to Today Plan date and values (col D) dynamically.
    2. Clears 'biw Next 2 days' columns B, C, and D.
    3. Clears 'VIN & Expected VIN' (or 'VIN & Expected VIN ') columns A–D and F–I from row 3 downwards.
    4. Clears 'Day 1 Sequence' columns B, C, D from row 3 downwards.
    """
    # 1. Handle dual load (data-only for values, formula-only for writing)
    if hasattr(file_path_or_stream, 'read'):
        if hasattr(file_path_or_stream, 'seek'):
            file_path_or_stream.seek(0)
        content = file_path_or_stream.read()
        if hasattr(file_path_or_stream, 'seek'):
            file_path_or_stream.seek(0)
        wb_val = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
        wb = openpyxl.load_workbook(io.BytesIO(content), data_only=False)
    else:
        wb_val = openpyxl.load_workbook(file_path_or_stream, data_only=True)
        wb = openpyxl.load_workbook(file_path_or_stream, data_only=False)
        
    # Copy H (Day 1) values to D (Today Plan) in Plan Summary
    if 'Plan Summary' in wb.sheetnames and 'Plan Summary' in wb_val.sheetnames:
        ws_val = wb_val['Plan Summary']
        ws = wb['Plan Summary']
        
        # Copy yesterday's Day 1 date (col H) to Today's Today Plan date (col D)
        yesterday_day1_date = ws_val.cell(row=2, column=8).value
        ws.cell(row=2, column=4).value = yesterday_day1_date
        
        # Calculate next 4 planning days skipping Sundays
        import datetime
        start_date = yesterday_day1_date
        if isinstance(start_date, datetime.datetime):
            start_date = start_date.date()
            
        def get_next_planning_days_t1(s_date, count=3):
            days = []
            curr = s_date
            while len(days) < count:
                curr += datetime.timedelta(days=1)
                if curr.weekday() == 6: # Sunday
                    continue
                days.append(curr)
            return days
            
        if start_date is not None and not isinstance(start_date, str):
            planning_days = get_next_planning_days_t1(start_date, 3)
            ws.cell(row=2, column=8).value = planning_days[0]
            ws.cell(row=2, column=9).value = planning_days[1]
            ws.cell(row=2, column=10).value = planning_days[2]
            ws.cell(row=2, column=11).value = None
        
        # Row-agnostic copy range
        for row in range(4, ws.max_row + 1):
            col1_val = str(ws.cell(row=row, column=1).value or '').strip().upper()
            if 'TOTAL' in col1_val or col1_val == '':
                continue
            # Read evaluated value from col H (8)
            day1_val = ws_val.cell(row=row, column=8).value
            # Write evaluated value to col D (4)
            ws.cell(row=row, column=4).value = day1_val
            
    # 2. biw Next 2 days: Clear B, C & D
    if 'biw Next 2 days' in wb.sheetnames:
        ws_biw = wb['biw Next 2 days']
        for r in range(2, ws_biw.max_row + 1):
            ws_biw.cell(row=r, column=2).value = None
            ws_biw.cell(row=r, column=3).value = None
            ws_biw.cell(row=r, column=4).value = None
            
    # 3. Stage wise Float: Clear B, D, E, F, G, H (backward compatibility)
    if 'Stage wise Float' in wb.sheetnames:
        ws_float = wb['Stage wise Float']
        cols_to_clear = [2, 4, 5, 6, 7, 8]  # B, D, E, F, G, H
        for r in range(2, ws_float.max_row + 1):
            for col in cols_to_clear:
                ws_float.cell(row=r, column=col).value = None
                
    # 4. Day 1 Sequence: Clear B, C, D
    if 'Day 1 Sequence' in wb.sheetnames:
        ws_seq = wb['Day 1 Sequence']
        cols_seq = [2, 3, 4]  # B, C, D
        for r in range(3, ws_seq.max_row + 1):
            for col in cols_seq:
                ws_seq.cell(row=r, column=col).value = None
                
    # 5. Vin Plan Check: Clear F (Expected to Drop) (backward compatibility)
    if 'Vin Plan Check' in wb.sheetnames:
        ws_check = wb['Vin Plan Check']
        for r in range(4, ws_check.max_row + 1):
            ws_check.cell(row=r, column=6).value = None
            
    # 6. VIN & Expected VIN: Clear columns A-D and F-I from Row 3 downwards
    expected_sheet_name = 'VIN & Expected VIN'
    if 'VIN & Expected VIN ' in wb.sheetnames:
        expected_sheet_name = 'VIN & Expected VIN '
    if expected_sheet_name in wb.sheetnames:
        ws_expected = wb[expected_sheet_name]
        for r in range(3, ws_expected.max_row + 1):
            for col in [1, 2, 3, 4, 6, 7, 8, 9]:
                ws_expected.cell(row=r, column=col).value = None
            
    repair_workbook_structure_and_formulas(wb, "TCF1")
    return wb

def initialize_tcf2_workbook(file_path_or_stream):
    """
    Initializes the TCF-2 workbook for the new day's planning run:
    1. Copies yesterday's Day 1 date and values (col I) to Days Plan date and values (col E) dynamically.
    2. Clears 'biw Next 2 days' columns B, C, and D.
    3. Clears 'VIN & Expected VIN' (or 'VIN & Expected VIN ') columns A–D and F–I from row 3 downwards.
    4. Clears 'Day 1 Sequence' columns B, C, D from row 3 downwards.
    """
    # 1. Handle dual load (data-only for values, formula-only for writing)
    if hasattr(file_path_or_stream, 'read'):
        if hasattr(file_path_or_stream, 'seek'):
            file_path_or_stream.seek(0)
        content = file_path_or_stream.read()
        if hasattr(file_path_or_stream, 'seek'):
            file_path_or_stream.seek(0)
        wb_val = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
        wb = openpyxl.load_workbook(io.BytesIO(content), data_only=False)
    else:
        wb_val = openpyxl.load_workbook(file_path_or_stream, data_only=True)
        wb = openpyxl.load_workbook(file_path_or_stream, data_only=False)
        
    # Copy I (Day 1) values to E (Days Plan) in Plan Summary
    if 'Plan Summary' in wb.sheetnames and 'Plan Summary' in wb_val.sheetnames:
        ws_val = wb_val['Plan Summary']
        ws = wb['Plan Summary']
        
        # Copy yesterday's Day 1 date (col I) to Today's Today Plan date (col E)
        yesterday_day1_date = ws_val.cell(row=2, column=9).value
        ws.cell(row=2, column=5).value = yesterday_day1_date
        
        # Calculate next 4 planning days skipping Sundays
        import datetime
        start_date = yesterday_day1_date
        if isinstance(start_date, datetime.datetime):
            start_date = start_date.date()
            
        def get_next_planning_days_t2(s_date, count=3):
            days = []
            curr = s_date
            while len(days) < count:
                curr += datetime.timedelta(days=1)
                if curr.weekday() == 6: # Sunday
                    continue
                days.append(curr)
            return days
            
        if start_date is not None and not isinstance(start_date, str):
            planning_days = get_next_planning_days_t2(start_date, 3)
            ws.cell(row=2, column=9).value = planning_days[0]
            ws.cell(row=2, column=10).value = planning_days[1]
            ws.cell(row=2, column=11).value = planning_days[2]
            ws.cell(row=2, column=12).value = None # Clear Day 4
        
        # Row-agnostic copy range
        for row in range(4, ws.max_row + 1):
            col2_val = str(ws.cell(row=row, column=2).value or '').strip().upper()
            col3_val = str(ws.cell(row=row, column=3).value or '').strip().upper()
            if 'TOTAL' in col2_val or 'TOTAL' in col3_val or (col2_val == '' and col3_val == ''):
                continue
            # Read evaluated value from col I (9)
            day1_val = ws_val.cell(row=row, column=9).value
            # Write evaluated value to col E (5)
            ws.cell(row=row, column=5).value = day1_val
            
    # 2. biw Next 2 days: Clear B, C & D
    if 'biw Next 2 days' in wb.sheetnames:
        ws_biw = wb['biw Next 2 days']
        for r in range(2, ws_biw.max_row + 1):
            ws_biw.cell(row=r, column=2).value = None
            ws_biw.cell(row=r, column=3).value = None
            ws_biw.cell(row=r, column=4).value = None
            
    # 3. Stage wise float: Clear B, D, E, F, G, H (backward compatibility)
    sheet_name = 'Stage wise float'
    if 'Stage wise float ' in wb.sheetnames:
        sheet_name = 'Stage wise float '
    if sheet_name in wb.sheetnames:
        ws_float = wb[sheet_name]
        cols_to_clear = [2, 4, 5, 6, 7, 8]  # B, D, E, F, G, H
        for r in range(2, ws_float.max_row + 1):
            for col in cols_to_clear:
                ws_float.cell(row=r, column=col).value = None
                
    # 4. Day 1 Sequence: Clear B, C, D
    if 'Day 1 Sequence' in wb.sheetnames:
        ws_seq = wb['Day 1 Sequence']
        cols_seq = [2, 3, 4]  # B, C, D
        for r in range(3, ws_seq.max_row + 1):
            for col in cols_seq:
                ws_seq.cell(row=r, column=col).value = None
                
    # 5. Vin plan check: Clear G (Expected Drop) (backward compatibility)
    sheet_name_check = 'Vin plan check'
    if 'Vin Plan Check' in wb.sheetnames:
        sheet_name_check = 'Vin Plan Check'
    if sheet_name_check in wb.sheetnames:
        ws_check = wb[sheet_name_check]
        for r in range(3, ws_check.max_row + 1):
            ws_check.cell(row=r, column=7).value = None
            
    # 6. VIN & Expected VIN: Clear columns A-D and F-I from Row 3 downwards
    expected_sheet_name = 'VIN & Expected VIN'
    if 'VIN & Expected VIN ' in wb.sheetnames:
        expected_sheet_name = 'VIN & Expected VIN '
    if expected_sheet_name in wb.sheetnames:
        ws_expected = wb[expected_sheet_name]
        for r in range(3, ws_expected.max_row + 1):
            for col in [1, 2, 3, 4, 6, 7, 8, 9]:
                ws_expected.cell(row=r, column=col).value = None
            
    repair_workbook_structure_and_formulas(wb, "TCF2")
    return wb

def update_today_vin_generation(wb, vin_list_file_or_stream, track):
    """
    Parses the Today's VIN List file and writes the VINs and details (Sr No, Vehicle Code,
    Sales Description, Color) to Table 1 (Columns A to D) of the 'VIN & Expected VIN' sheet,
    maintaining backwards-compatibility with the old float sheet.
    """
    import pandas as pd
    import io
    
    # 1. Read the VIN list file using pandas
    try:
        # Check if it's a file stream or a file path
        if hasattr(vin_list_file_or_stream, 'read'):
            # It's a stream (e.g. UploadedFile)
            if hasattr(vin_list_file_or_stream, 'seek'):
                vin_list_file_or_stream.seek(0)
            content = vin_list_file_or_stream.read()
            # Reset seek position just in case
            if hasattr(vin_list_file_or_stream, 'seek'):
                vin_list_file_or_stream.seek(0)
            
            # Check for HTML signature (for .xls files exported as HTML tables)
            prefix = content[:300].lower()
            if b'<table' in prefix or b'<style' in prefix or b'<html' in prefix:
                import re
                clean_content = re.sub(rb'colspan=["\']?0["\']?', b'', content)
                clean_content = re.sub(rb'rowspan=["\']?0["\']?', b'', clean_content)
                dfs = pd.read_html(io.BytesIO(clean_content), header=0)
                df = dfs[0]
            else:
                # Determine format based on name attribute
                filename = getattr(vin_list_file_or_stream, 'name', '').lower()
                if filename.endswith('.xlsb'):
                    df = pd.read_excel(io.BytesIO(content), engine='pyxlsb')
                elif filename.endswith(('.xlsx', '.xls', '.xlsm')):
                    try:
                        df = pd.read_excel(io.BytesIO(content))
                    except Exception:
                        try:
                            dfs = pd.read_html(io.BytesIO(content), header=0)
                            df = dfs[0]
                        except Exception as e_inner:
                            raise ValueError(f"Could not read excel or HTML file: {e_inner}")
                else:
                    # Fallback to CSV
                    try:
                        df = pd.read_csv(io.BytesIO(content), encoding='utf-8')
                    except Exception:
                        df = pd.read_csv(io.BytesIO(content), encoding='latin1')
        else:
            # It's a file path
            with open(vin_list_file_or_stream, 'rb') as f:
                prefix = f.read(300).lower()
            
            if b'<table' in prefix or b'<style' in prefix or b'<html' in prefix:
                dfs = pd.read_html(vin_list_file_or_stream, header=0)
                df = dfs[0]
            else:
                filename = str(vin_list_file_or_stream).lower()
                if filename.endswith('.xlsb'):
                    df = pd.read_excel(vin_list_file_or_stream, engine='pyxlsb')
                elif filename.endswith(('.xlsx', '.xls', '.xlsm')):
                    try:
                        df = pd.read_excel(vin_list_file_or_stream)
                    except Exception:
                        try:
                            dfs = pd.read_html(vin_list_file_or_stream, header=0)
                            df = dfs[0]
                        except Exception as e_inner:
                            raise ValueError(f"Could not read excel or HTML file: {e_inner}")
                else:
                    df = pd.read_csv(vin_list_file_or_stream)
    except Exception as e:
        raise ValueError(f"Failed to read VIN list file: {e}")
        
    # 2. Extract records from the dataframe
    records = []
    if not df.empty:
        # Find columns dynamically
        def find_col_in_df(patterns):
            for pattern in patterns:
                for col in df.columns:
                    if pattern.lower() in str(col).lower():
                        return col
            return None
            
        vc_col = find_col_in_df(['vehicle code', 'vehicle_code', 'vc', 'vin', 'chassis'])
        desc_col = find_col_in_df(['sales description', 'sales_description', 'desc', 'model'])
        color_col = find_col_in_df(['color', 'colour', 'clr'])
        
        # Fallbacks for VC column if not found
        if vc_col is None:
            for col in df.columns:
                if 'vehicle' in str(col).lower():
                    vc_col = col
                    break
        if vc_col is None:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'vin' in col_lower or 'chassis' in col_lower:
                    vc_col = col
                    break
        if vc_col is None:
            keywords = ['serial', 'number']
            for col in df.columns:
                col_str = str(col).lower()
                if any(k in col_str for k in keywords):
                    vc_col = col
                    break
        if vc_col is None:
            for col in df.columns:
                non_nulls = df[col].dropna()
                if not non_nulls.empty:
                    string_lengths = non_nulls.astype(str).str.len()
                    valid_len_pct = ((string_lengths >= 8) & (string_lengths <= 20)).mean()
                    if valid_len_pct >= 0.5:
                        vc_col = col
                        break
        if vc_col is None:
            vc_col = df.columns[0]
            
        # Parse rows
        for idx, row in df.iterrows():
            vc_val = str(row[vc_col]).strip() if vc_col is not None and pd.notna(row[vc_col]) else ""
            desc_val = str(row[desc_col]).strip() if desc_col is not None and pd.notna(row[desc_col]) else ""
            color_val = str(row[color_col]).strip() if color_col is not None and pd.notna(row[color_col]) else ""
            
            if vc_val != "":
                records.append({
                    'vc': vc_val.upper(),
                    'desc': desc_val,
                    'color': color_val
                })
                
    # 3. Write records to the sheet VIN & Expected VIN
    expected_sheet_name = 'VIN & Expected VIN'
    if 'VIN & Expected VIN ' in wb.sheetnames:
        expected_sheet_name = 'VIN & Expected VIN '
        
    if expected_sheet_name in wb.sheetnames:
        ws = wb[expected_sheet_name]
        for idx, rec in enumerate(records):
            row_idx = idx + 3
            ws.cell(row=row_idx, column=1).value = idx + 1  # Sr No
            ws.cell(row=row_idx, column=2).value = rec['vc']
            ws.cell(row=row_idx, column=3).value = rec['desc']
            ws.cell(row=row_idx, column=4).value = rec['color']
            
    # Extract records to feed new-VC discovery if any appear in Today's VIN List
    extra_vc_info = {rec['vc']: (rec['desc'], rec['color']) for rec in records}

    # Backwards-compatibility: write only VCs to old float sheet if present
    old_sheet_name = 'Stage wise Float' if track == 'TCF1' else 'Stage wise float'
    if old_sheet_name not in wb.sheetnames and track == 'TCF2':
        if 'Stage wise float ' in wb.sheetnames:
            old_sheet_name = 'Stage wise float '
    if old_sheet_name in wb.sheetnames:
        ws_old = wb[old_sheet_name]
        for idx, rec in enumerate(records):
            row_idx = idx + 2
            ws_old.cell(row=row_idx, column=2).value = rec['vc']

    repair_workbook_structure_and_formulas(wb, track, extra_vc_info=extra_vc_info)
    return wb

def extract_vcs_from_file(file_or_stream, track, vc_lookup, default_color='light_yellow'):
    vcs = []
    if file_or_stream is None:
        return vcs
        
    import io
    import pandas as pd
    import openpyxl
    
    try:
        if hasattr(file_or_stream, 'read'):
            if hasattr(file_or_stream, 'seek'):
                file_or_stream.seek(0)
            content = file_or_stream.read()
            if hasattr(file_or_stream, 'seek'):
                file_or_stream.seek(0)
        elif isinstance(file_or_stream, (str, bytes)):
            if isinstance(file_or_stream, str):
                with open(file_or_stream, 'rb') as f:
                    content = f.read()
            else:
                content = file_or_stream
        else:
            return vcs
    except Exception as e:
        print(f"Error reading stream content: {e}")
        return vcs

    if not content:
        return vcs

    lower_content = content[:500].lower()
    is_html = any(marker in lower_content for marker in [b'<table', b'<html', b'<style', b'<!doctype html', b'<?xml'])
    
    dfs = []
    wb = None

    if is_html:
        try:
            import re
            clean_content = re.sub(rb'colspan=["\']?0["\']?', b'', content)
            clean_content = re.sub(rb'rowspan=["\']?0["\']?', b'', clean_content)
            dfs = pd.read_html(io.BytesIO(clean_content), header=0)
        except Exception:
            try:
                dfs = pd.read_html(io.BytesIO(content), header=0)
            except Exception:
                pass

    if not dfs:
        try:
            wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
        except Exception:
            wb = None

    if not dfs and wb is None:
        try:
            filename = getattr(file_or_stream, 'name', str(file_or_stream)).lower()
            if filename.endswith('.xlsb'):
                df = pd.read_excel(io.BytesIO(content), engine='pyxlsb')
                dfs = [df]
            else:
                xl = pd.ExcelFile(io.BytesIO(content))
                dfs = [xl.parse(sheet_name) for sheet_name in xl.sheet_names]
        except Exception:
            try:
                df = pd.read_csv(io.BytesIO(content), encoding='utf-8')
                dfs = [df]
            except Exception:
                try:
                    df = pd.read_csv(io.BytesIO(content), encoding='latin1')
                    dfs = [df]
                except Exception:
                    pass

    # Extract VCs from Workbook (openpyxl)
    if wb is not None:
        if 'biw Next 2 days' in wb.sheetnames:
            ws = wb['biw Next 2 days']
            for col_idx in [2, 3, 4]:
                for r in range(2, ws.max_row + 1):
                    val = ws.cell(row=r, column=col_idx).value
                    if val is not None and str(val).strip() != '':
                        vc_str = str(val).strip().upper()
                        if is_valid_vc(vc_str):
                            vcs.append((vc_str, default_color))
        else:
            if track == 'TCF1':
                target_sheets = ['Punch Seq', 'NOVA', 'Sheet1', 'Sheet2']
            else:
                target_sheets = ['Q5', 'TGDI ', 'Eturna']
            
            matched_sheets = [s for s in wb.sheetnames if any(s.strip().upper() == t.strip().upper() for t in target_sheets)]
            if not matched_sheets:
                matched_sheets = wb.sheetnames

            for target_sh in matched_sheets:
                ws = wb[target_sh]
                if ws.max_row < 2:
                    continue
                headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
                vc_col_idx = None
                line_col_idx = None
                color_col_idx = None
                for idx, h in enumerate(headers):
                    if vc_col_idx is None and any(pat in h for pat in ['ITEMCODE', 'ITEM CODE', 'ITEM_CODE', 'VEHICLE CODE', 'VEHICLE_CODE', 'VC']):
                        vc_col_idx = idx + 1
                    if line_col_idx is None and 'LINE' in h:
                        line_col_idx = idx + 1
                    if color_col_idx is None and ('COLOR' in h or 'COLOUR' in h):
                        color_col_idx = idx + 1
                if vc_col_idx is None:
                    vc_col_idx = 2 if ws.max_column >= 2 else 1

                for r in range(2, ws.max_row + 1):
                    val = ws.cell(row=r, column=vc_col_idx).value
                    if val is not None:
                        vc_str = str(val).strip().upper()
                        if is_valid_vc(vc_str):
                            if line_col_idx is not None:
                                line_val = str(ws.cell(row=r, column=line_col_idx).value or '').strip().upper()
                                if line_val:
                                    if line_val == 'X1' or 'X1' in line_val:
                                        continue
                                    if track == 'TCF1' and not any(pat in line_val for pat in ['X451', 'NOVA']):
                                        continue
                                    if track == 'TCF2' and 'Q5' not in line_val:
                                        continue

                            if color_col_idx is not None:
                                file_col_val = str(ws.cell(row=r, column=color_col_idx).value or '').strip().upper()
                                if file_col_val == '000' or '000' in file_col_val:
                                    continue

                            desc_val, col_val, svc_val = vc_lookup.get(vc_str, (None, None, ""))
                            desc_str = str(desc_val).strip().upper() if desc_val is not None else ''
                            color_str = str(col_val).strip().upper() if col_val is not None else ''
                            if vc_str.startswith('5442') or 'ALTROZ' in desc_str or color_str == '000' or '000' in color_str:
                                continue

                            if track == 'TCF1':
                                if not (vc_str.startswith('5497') or vc_str.startswith('5468') or 'PUNCH' in desc_str or 'NOVA' in desc_str):
                                    if len(matched_sheets) == len(wb.sheetnames) and (vc_str.startswith('5604') or vc_str.startswith('5479') or vc_str.startswith('5473') or 'HARRIER' in desc_str or 'SAFARI' in desc_str):
                                        continue
                            elif track == 'TCF2':
                                if not (vc_str.startswith('5604') or vc_str.startswith('5479') or vc_str.startswith('5473') or 'HARRIER' in desc_str or 'SAFARI' in desc_str):
                                    if len(matched_sheets) == len(wb.sheetnames) and (vc_str.startswith('5497') or vc_str.startswith('5468') or 'PUNCH' in desc_str or 'NOVA' in desc_str):
                                        continue

                            vcs.append((vc_str, default_color))

    # Extract VCs from DataFrames (pandas)
    elif dfs:
        for df in dfs:
            if df.empty:
                continue
            if all(isinstance(c, int) for c in df.columns) or all(str(c).isdigit() for c in df.columns):
                if any('vehicle' in str(v).lower() or 'item' in str(v).lower() or 'vc' in str(v).lower() for v in df.iloc[0].values if pd.notna(v)):
                    df.columns = [str(v).strip() for v in df.iloc[0].values]
                    df = df[1:].reset_index(drop=True)
            vc_col = None
            line_col = None
            color_col = None

            for c in df.columns:
                c_upper = str(c).strip().upper()
                if vc_col is None and any(pat in c_upper for pat in ['ITEMCODE', 'ITEM CODE', 'ITEM_CODE', 'VEHICLE CODE', 'VEHICLE_CODE', 'VC']):
                    vc_col = c
                if line_col is None and 'LINE' in c_upper:
                    line_col = c
                if color_col is None and ('COLOR' in c_upper or 'COLOUR' in c_upper):
                    color_col = c

            if vc_col is None and len(df.columns) >= 2:
                vc_col = df.columns[1]
            elif vc_col is None and len(df.columns) >= 1:
                vc_col = df.columns[0]
            
            if vc_col is not None:
                for idx, row in df.iterrows():
                    val = row[vc_col]
                    if pd.isna(val):
                        continue
                    vc_str = str(val).strip().upper()
                    if is_valid_vc(vc_str):
                        if line_col is not None and pd.notna(row[line_col]):
                            line_val = str(row[line_col]).strip().upper()
                            if line_val:
                                if line_val == 'X1' or 'X1' in line_val:
                                    continue
                                if track == 'TCF1' and not any(pat in line_val for pat in ['X451', 'NOVA']):
                                    continue
                                if track == 'TCF2' and 'Q5' not in line_val:
                                    continue

                        if color_col is not None and pd.notna(row[color_col]):
                            file_col_val = str(row[color_col]).strip().upper()
                            if file_col_val == '000' or '000' in file_col_val:
                                continue

                        desc_val, col_val, svc_val = vc_lookup.get(vc_str, (None, None, ""))
                        desc_str = str(desc_val).strip().upper() if desc_val is not None else ''
                        color_str = str(col_val).strip().upper() if col_val is not None else ''
                        if vc_str.startswith('5442') or 'ALTROZ' in desc_str or color_str == '000' or '000' in color_str:
                            continue
                        if track == 'TCF1' and not (vc_str.startswith('5497') or vc_str.startswith('5468') or 'PUNCH' in desc_str or 'NOVA' in desc_str):
                            if (vc_str.startswith('5604') or vc_str.startswith('5479') or vc_str.startswith('5473') or 'HARRIER' in desc_str or 'SAFARI' in desc_str):
                                continue
                        elif track == 'TCF2' and not (vc_str.startswith('5604') or vc_str.startswith('5479') or vc_str.startswith('5473') or 'HARRIER' in desc_str or 'SAFARI' in desc_str):
                            if (vc_str.startswith('5497') or vc_str.startswith('5468') or 'PUNCH' in desc_str or 'NOVA' in desc_str):
                                continue
                        vcs.append((vc_str, default_color))
                        
    return vcs

def update_paint_float_data(wb, paint_float_file_or_stream, track, expected_qty=None,
                            wip_files=None, yest_plan_file_or_stream=None,
                            pending_plan_biw=None, next_3days_biw_plan=None,
                            daily_capacities=None, sub_limits_1=None, sub_limits_2=None):
    """
    Parses the Paint Float Report, updates Table 2 of 'VIN & Expected VIN' (or 'VIN & Expected VIN ') sheet,
    populates the old 'Stage wise Float' and 'Vin Plan Check' sheets (if present) for backwards-compatibility,
    and runs the 4-day plan sequencing for both tracks.
    """
    import pandas as pd
    import io
    
    # 1. Read the Paint Float Report using pandas
    try:
        if hasattr(paint_float_file_or_stream, 'read'):
            if hasattr(paint_float_file_or_stream, 'seek'):
                paint_float_file_or_stream.seek(0)
            content = paint_float_file_or_stream.read()
            if hasattr(paint_float_file_or_stream, 'seek'):
                paint_float_file_or_stream.seek(0)
            
            prefix = content[:300].lower()
            if b'<table' in prefix or b'<style' in prefix or b'<html' in prefix:
                import re
                clean_content = re.sub(rb'colspan=["\']?0["\']?', b'', content)
                clean_content = re.sub(rb'rowspan=["\']?0["\']?', b'', clean_content)
                dfs = pd.read_html(io.BytesIO(clean_content), header=0)
                df = dfs[0]
            else:
                filename = getattr(paint_float_file_or_stream, 'name', '').lower()
                if filename.endswith('.xlsb'):
                    df = pd.read_excel(io.BytesIO(content), engine='pyxlsb')
                elif filename.endswith(('.xlsx', '.xls', '.xlsm')):
                    try:
                        df = pd.read_excel(io.BytesIO(content))
                    except Exception:
                        try:
                            dfs = pd.read_html(io.BytesIO(content), header=0)
                            df = dfs[0]
                        except Exception as e_inner:
                            raise ValueError(f"Could not read excel or HTML file: {e_inner}")
                else:
                    try:
                        df = pd.read_csv(io.BytesIO(content), encoding='utf-8')
                    except Exception:
                        df = pd.read_csv(io.BytesIO(content), encoding='latin1')
        else:
            with open(paint_float_file_or_stream, 'rb') as f:
                prefix = f.read(300).lower()
            
            if b'<table' in prefix or b'<style' in prefix or b'<html' in prefix:
                dfs = pd.read_html(paint_float_file_or_stream, header=0)
                df = dfs[0]
            else:
                filename = str(paint_float_file_or_stream).lower()
                if filename.endswith('.xlsb'):
                    df = pd.read_excel(paint_float_file_or_stream, engine='pyxlsb')
                elif filename.endswith(('.xlsx', '.xls', '.xlsm')):
                    try:
                        df = pd.read_excel(paint_float_file_or_stream)
                    except Exception:
                        try:
                            dfs = pd.read_html(paint_float_file_or_stream, header=0)
                            df = dfs[0]
                        except Exception as e_inner:
                            raise ValueError(f"Could not read excel or HTML file: {e_inner}")
                else:
                    df = pd.read_csv(paint_float_file_or_stream)
    except Exception as e:
        raise ValueError(f"Failed to read Paint Float Report file: {e}")
        
    if df.empty:
        repair_workbook_structure_and_formulas(wb, track)
        return wb

    if all(isinstance(c, int) for c in df.columns) or all(str(c).isdigit() for c in df.columns):
        if any('vehicle' in str(v).lower() or 'shop' in str(v).lower() for v in df.iloc[0].values if pd.notna(v)):
            df.columns = [str(v).strip() for v in df.iloc[0].values]
            df = df[1:].reset_index(drop=True)
        
    # Helper to find column dynamically
    def find_col(patterns):
        for pattern in patterns:
            for col in df.columns:
                if pattern.lower() in str(col).lower():
                    return col
        return None
        
    # Find key columns
    vin_col = find_col(['vehicle code', 'vehicle_code', 'vc', 'vin', 'chassis'])
    shop_col = find_col(['shop'])
    
    if not vin_col or not shop_col:
        raise ValueError("Paint Float Report must contain 'VEHICLE CODE' and 'SHOP' columns.")
        
    # Filter by track/shop (TCF1 or TCF2)
    shop_val = 'TCF1' if track == 'TCF1' else 'TCF2'
    df_filtered = df[df[shop_col].astype(str).str.strip().str.upper() == shop_val.upper()]
    
    # Stage mappings
    stage_mappings = [
        (['pbs lift', 'pbs', 'pbs_lift'], 4),        # Col D (4)
        (['topcoat', 'top coat', 'top_coat'], 5),    # Col E (5)
        (['sealant', 'seal'], 6),                    # Col F (6)
        (['ptced', 'ptc'], 7),                       # Col G (7)
        (['biw lifting', 'biw lift', 'biw_lifting'], 8) # Col H (8)
    ]
    
    available_df = df_filtered.copy()
    stage_vcs_dict = {}
    
    for patterns, col_idx in stage_mappings:
        src_col = find_col(patterns)
        if src_col and not available_df.empty:
            valid_rows = available_df[
                available_df[src_col].notna() & 
                (available_df[src_col].astype(str).str.strip() != '')
            ]
            stage_vins = valid_rows[vin_col].dropna().astype(str).str.strip().tolist()
            stage_vcs_dict[col_idx] = stage_vins
            available_df = available_df.drop(valid_rows.index)
        else:
            stage_vcs_dict[col_idx] = []
            
    # Collect any metadata present in the Paint Float Report for new VCs
    paint_vc_info = {}
    paint_desc_col = find_col(['sales description', 'sales_description', 'desc', 'model'])
    paint_clr_col = find_col(['color', 'colour', 'clr'])
    for _, p_row in df_filtered.iterrows():
        p_vc = str(p_row[vin_col]).strip().upper() if pd.notna(p_row[vin_col]) else ""
        if p_vc and is_valid_vc(p_vc):
            p_desc = str(p_row[paint_desc_col]).strip() if paint_desc_col is not None and pd.notna(p_row[paint_desc_col]) else ""
            p_clr = str(p_row[paint_clr_col]).strip() if paint_clr_col is not None and pd.notna(p_row[paint_clr_col]) else ""
            if p_desc or p_clr or p_vc not in paint_vc_info:
                paint_vc_info[p_vc] = (p_desc, p_clr)

    # Pre-sync Paint Float VCs (excluding Altroz/000 handled below) so vc_lookup sees new VCs
    pre_sync_info = {
        vc_k: info_v for vc_k, info_v in paint_vc_info.items()
        if not (vc_k.startswith('5442') or 'ALTROZ' in info_v[0].upper() or '000' in info_v[1].upper())
    }
    if pre_sync_info:
        repair_workbook_structure_and_formulas(wb, track, extra_vc_info=pre_sync_info, include_extra_vcs=True)

    # Load VIN Color Plan to check Pune plant exclusions
    color_sheet_name = 'VIN Color Plan' if 'VIN Color Plan' in wb.sheetnames else 'Vin Color Plan'
    if color_sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{color_sheet_name}' not found in the workbook.")
    color_ws = wb[color_sheet_name]
    
    data_start_row = 3 if track == 'TCF1' else 2
    
    vc_lookup = {}
    for r_color in range(data_start_row, color_ws.max_row + 1):
        vc_val = color_ws.cell(row=r_color, column=3).value  # Col C is Vehicle Code
        if vc_val is not None:
            vc_str = str(vc_val).strip().upper()
            sales_desc = color_ws.cell(row=r_color, column=5).value  # Col E is Description
            colour_val = color_ws.cell(row=r_color, column=6).value  # Col F is Clr
            short_vc = color_ws.cell(row=r_color, column=4).value  # Col D is Short VC
            if not short_vc or (isinstance(short_vc, str) and short_vc.startswith('=')):
                short_vc = vc_str[:9] if len(vc_str) >= 9 else vc_str
            vc_lookup[vc_str] = (sales_desc, colour_val, short_vc)

    # Flatten stages column-by-column and apply exclusions
    all_stage_vcs = []
    for col_idx in [4, 5, 6, 7, 8]:
        for vin in stage_vcs_dict[col_idx]:
            val_clean = vin.upper()
            
            # Retrieve from lookup to check Pune plant exclusions
            desc_val, col_val, svc_val = vc_lookup.get(val_clean, (None, None, ""))
            desc_str = str(desc_val).strip().upper() if desc_val is not None else ''
            color_str = str(col_val).strip().upper() if col_val is not None else ''
            
            if val_clean.startswith('5442') or 'ALTROZ' in desc_str or color_str == '000' or '000' in color_str:
                continue
                
            all_stage_vcs.append(val_clean)

    # Resolve target quantity
    if expected_qty is not None:
        try:
            expected_qty = int(expected_qty)
        except Exception:
            expected_qty = 500 if track == 'TCF1' else 100
    else:
        expected_qty = 500 if track == 'TCF1' else 100

    # Pick expected drops
    picked_vcs = all_stage_vcs[:expected_qty]
    remaining_vcs = all_stage_vcs[expected_qty:]

    # Write expected drops details to VIN & Expected VIN sheet
    expected_sheet_name = 'VIN & Expected VIN'
    if 'VIN & Expected VIN ' in wb.sheetnames:
        expected_sheet_name = 'VIN & Expected VIN '
    if expected_sheet_name in wb.sheetnames:
        ws_expected = wb[expected_sheet_name]
        for idx, vc in enumerate(picked_vcs):
            row_idx = idx + 3
            ws_expected.cell(row=row_idx, column=6).value = idx + 1 # Sr No
            ws_expected.cell(row=row_idx, column=7).value = vc
            
            desc_val, col_val, svc_val = vc_lookup.get(vc, ("", "", ""))
            ws_expected.cell(row=row_idx, column=8).value = desc_val
            ws_expected.cell(row=row_idx, column=9).value = col_val

    # Backwards-compatibility: write stages to old Stage wise Float sheet if present
    old_float_name = 'Stage wise Float' if track == 'TCF1' else 'Stage wise float'
    if old_float_name not in wb.sheetnames and track == 'TCF2':
        if 'Stage wise float ' in wb.sheetnames:
            old_float_name = 'Stage wise float '
    if old_float_name in wb.sheetnames:
        ws_float_old = wb[old_float_name]
        from openpyxl.styles import PatternFill
        light_green_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
        
        # Write back to stages columns D-H
        picked_set = set(picked_vcs)
        for col_idx in [4, 5, 6, 7, 8]:
            stage_vins = stage_vcs_dict[col_idx]
            for idx, vin in enumerate(stage_vins):
                row_idx = idx + 2
                ws_float_old.cell(row=row_idx, column=col_idx).value = vin
                
                # Exclude from highlight if Pune plant excluded
                val_clean = vin.upper()
                desc_val, col_val, svc_val = vc_lookup.get(val_clean, (None, None, ""))
                desc_str = str(desc_val).strip().upper() if desc_val is not None else ''
                color_str = str(col_val).strip().upper() if col_val is not None else ''
                if val_clean.startswith('5442') or 'ALTROZ' in desc_str or color_str == '000' or '000' in color_str:
                    ws_float_old.cell(row=row_idx, column=col_idx).fill = PatternFill(fill_type=None)
                    continue
                
                if val_clean in picked_set:
                    ws_float_old.cell(row=row_idx, column=col_idx).fill = light_green_fill
                else:
                    ws_float_old.cell(row=row_idx, column=col_idx).fill = PatternFill(fill_type=None)

    # Backwards-compatibility: Write counts to old Vin Plan Check / Vin plan check if present
    from collections import Counter
    vc_counts = Counter(picked_vcs)
    check_sheet_name = 'Vin Plan Check' if track == 'TCF1' else 'Vin plan check'
    if check_sheet_name not in wb.sheetnames and track == 'TCF2':
        if 'Vin Plan Check' in wb.sheetnames:
            check_sheet_name = 'Vin Plan Check'
    if check_sheet_name in wb.sheetnames:
        check_ws = wb[check_sheet_name]
        start_row = 4 if track == 'TCF1' else 3
        vc_col_idx = 2 if track == 'TCF1' else 3
        drop_col_idx = 6 if track == 'TCF1' else 7
        
        r = start_row
        while True:
            sr_no_val = check_ws.cell(row=r, column=1).value
            if r_val := check_ws.cell(row=r, column=1).value:
                sr_no_val = r_val
            else:
                break
            try:
                int(float(str(sr_no_val).strip()))
            except ValueError:
                break
                
            vc_val = check_ws.cell(row=r, column=vc_col_idx).value
            if vc_val is not None:
                vc_str = str(vc_val).strip().upper()
                count = vc_counts.get(vc_str, 0)
                check_ws.cell(row=r, column=drop_col_idx).value = count
            else:
                check_ws.cell(row=r, column=drop_col_idx).value = 0
            r += 1

    # Day 1 Sequence sheet setup
    day1_sheet_name = 'Day 1 Sequence'
    if day1_sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{day1_sheet_name}' not found in the workbook.")
    day1_ws = wb[day1_sheet_name]
    
    wip_vcs = []
    if wip_files is not None:
        wip_records = []
        if isinstance(wip_files, list):
            for wip_file in wip_files:
                if wip_file is not None:
                    wip_records.extend(parse_html_wip_vcs(wip_file))
        elif wip_files is not None:
            wip_records.extend(parse_html_wip_vcs(wip_files))
            
        for rec in wip_records:
            try:
                rec['datetime'] = pd.to_datetime(rec['date_str'], format='%d/%m/%Y %I:%M:%S %p')
            except Exception:
                try:
                    rec['datetime'] = pd.to_datetime(rec['date_str'])
                except Exception:
                    rec['datetime'] = pd.Timestamp.min
        wip_records.sort(key=lambda x: x['datetime'])
        wip_vcs = [(x['vc'], 'light_blue') for x in wip_records]
        
    master_yest_queue = []
    if pending_plan_biw is not None:
        master_yest_queue = extract_vcs_from_file(pending_plan_biw, track, vc_lookup, default_color='light_yellow')
        
    if len(master_yest_queue) == 0 and yest_plan_file_or_stream is not None:
        master_yest_queue = extract_vcs_from_file(yest_plan_file_or_stream, track, vc_lookup, default_color='light_yellow')
        
    if next_3days_biw_plan is not None:
        biw_vcs = extract_vcs_from_file(next_3days_biw_plan, track, vc_lookup, default_color='light_pink')
        master_yest_queue.extend(biw_vcs)
                            
    def identify_vehicle_type(vc, desc, svc=""):
        vc_upper = str(vc).upper()
        desc_upper = str(desc or '').upper()
        svc_upper = str(svc or '').strip().upper()
        
        # TCF-1 Nova (EV)
        if svc_upper.startswith('5468') or 'PUNCH.EV' in desc_upper or 'PUNCH EV' in desc_upper or 'PUNCH.EV' in vc_upper or 'PUNCH EV' in vc_upper:
            return 'NOVA'
        # TCF-1 CNG
        if 'CNG' in desc_upper or 'CNG' in vc_upper or svc_upper.startswith(('54971225', '549718', '549722', '549728')):
            return 'CNG'
            
        # TCF-2 Eturna (EV)
        if svc_upper.startswith(('5473', '5483', '5612')) or 'HARRIER.EV' in desc_upper or 'HARRIER EV' in desc_upper or 'SAFARI.EV' in desc_upper or 'SAFARI EV' in desc_upper or 'HARRIER.EV' in vc_upper or 'SAFARI.EV' in vc_upper:
            return 'ETURNA'
        # TCF-2 TGDI (Petrol)
        if svc_upper.startswith(('5478', '5479', '5609', '5610')) or 'TGDI' in desc_upper or 'TGDI' in vc_upper:
            return 'TGDI'
        if ' BS6 P' in desc_upper or ' BS6 P2 P' in desc_upper or 'BS6 P2 P' in desc_upper or ' A P ' in desc_upper or ' M P ' in desc_upper:
            if 'BS6 D' not in desc_upper and 'P2 D' not in desc_upper and ' A D ' not in desc_upper and ' M D ' not in desc_upper:
                return 'TGDI'
                
        return 'OTHER'

    def build_day_sequence(indexed_queue, max_capacity, lim1_val, lim2_val, is_tcf1=True):
        if max_capacity <= 0:
            return [], indexed_queue, 0, 0
            
        ev_list = []
        c2_list = []
        other_list = []
        
        for orig_idx, item in indexed_queue:
            vc, color_key = item
            desc_val, col_val, svc_val = vc_lookup.get(vc, (None, None, ""))
            v_type = identify_vehicle_type(vc, desc_val, svc_val)
            
            if is_tcf1:
                if v_type == 'NOVA':
                    ev_list.append((orig_idx, item))
                elif v_type == 'CNG':
                    c2_list.append((orig_idx, item))
                else:
                    other_list.append((orig_idx, item))
            else:
                if v_type == 'ETURNA':
                    ev_list.append((orig_idx, item))
                elif v_type == 'TGDI':
                    c2_list.append((orig_idx, item))
                else:
                    other_list.append((orig_idx, item))
        
        rem_val = max(0, max_capacity - lim1_val - lim2_val)
        
        selected_ev = ev_list[:lim1_val]
        selected_c2 = c2_list[:lim2_val]
        selected_other = other_list[:rem_val]
        
        selected_combined = selected_ev + selected_c2 + selected_other
        selected_combined.sort(key=lambda x: x[0])
        
        day_list = [item for orig_idx, item in selected_combined]
        selected_orig_indices = set(orig_idx for orig_idx, item in selected_combined)
        postponed = [(orig_idx, item) for orig_idx, item in indexed_queue if orig_idx not in selected_orig_indices]
        
        c1_count = len(selected_ev)
        c2_count = len(selected_c2)
        
        return day_list, postponed, c1_count, c2_count

    picked_n, picked_c, picked_e, picked_t = 0, 0, 0, 0
    for vc in picked_vcs:
        desc_val, col_val, svc_val = vc_lookup.get(vc, (None, None, ""))
        v_type = identify_vehicle_type(vc, desc_val, svc_val)
        if v_type == 'NOVA':
            picked_n += 1
        elif v_type == 'CNG':
            picked_c += 1
        elif v_type == 'ETURNA':
            picked_e += 1
        elif v_type == 'TGDI':
            picked_t += 1

    master_queue = []
    master_queue.extend([(vc, 'light_green') for vc in remaining_vcs])
    master_queue.extend(wip_vcs)
    master_queue.extend(master_yest_queue)
    
    indexed_master_queue = list(enumerate(master_queue))
    
    is_tcf1 = (track == 'TCF1')
    if daily_capacities is None:
        caps = [900, 900, 900] if is_tcf1 else [300, 300, 300]
    else:
        caps = list(daily_capacities)[:3]
        expected_len = 3
        while len(caps) < expected_len:
            caps.append(900 if is_tcf1 else 300)
            
    if sub_limits_1 is None:
        lim1 = [220, 220, 220] if is_tcf1 else [100, 100, 100]
    else:
        lim1 = list(sub_limits_1)[:3]
        expected_len = 3
        def_lim1 = 220 if is_tcf1 else 100
        while len(lim1) < expected_len:
            lim1.append(def_lim1)
            
    if sub_limits_2 is None:
        lim2 = [350, 350, 350] if is_tcf1 else [40, 40, 40]
    else:
        lim2 = list(sub_limits_2)[:3]
        expected_len = 3
        def_lim2 = 350 if is_tcf1 else 40
        while len(lim2) < expected_len:
            lim2.append(def_lim2)
    
    day1_list, remaining_queue, d1_c1, d1_c2 = build_day_sequence(indexed_master_queue, caps[0], lim1[0], lim2[0], is_tcf1)
    day2_list, remaining_queue, d2_c1, d2_c2 = build_day_sequence(remaining_queue, caps[1], lim1[1], lim2[1], is_tcf1)
    day3_list, remaining_queue, d3_c1, d3_c2 = build_day_sequence(remaining_queue, caps[2], lim1[2], lim2[2], is_tcf1)
        
    all_planned_items = day1_list + day2_list + day3_list
    color_counts = {
        'light_green': 0,
        'light_blue': 0,
        'light_yellow': 0,
        'light_pink': 0
    }
    vc_lists = {
        'light_green': [],
        'light_blue': [],
        'light_yellow': [],
        'light_pink': []
    }
    for item in all_planned_items:
        vc, color_key = item
        if color_key in color_counts:
            color_counts[color_key] += 1
        if color_key in vc_lists:
            vc_lists[color_key].append(vc)
            
    if is_tcf1:
        wb.summary_counts = {
            'picked': {'nova': picked_n, 'cng': picked_c, 'eturna': 0, 'tgdi': 0},
            'day1': {'nova': d1_c1, 'cng': d1_c2, 'eturna': 0, 'tgdi': 0},
            'day2': {'nova': d2_c1, 'cng': d2_c2, 'eturna': 0, 'tgdi': 0},
            'day3': {'nova': d3_c1, 'cng': d3_c2, 'eturna': 0, 'tgdi': 0},
            'targets': {
                'day1': {'nova': lim1[0], 'cng': lim2[0], 'eturna': 0, 'tgdi': 0},
                'day2': {'nova': lim1[1], 'cng': lim2[1], 'eturna': 0, 'tgdi': 0},
                'day3': {'nova': lim1[2], 'cng': lim2[2], 'eturna': 0, 'tgdi': 0},
            },
            'colors': color_counts,
            'vc_lists': vc_lists
        }
    else:
        wb.summary_counts = {
            'picked': {'nova': 0, 'cng': 0, 'eturna': picked_e, 'tgdi': picked_t},
            'day1': {'nova': 0, 'cng': 0, 'eturna': d1_c1, 'tgdi': d1_c2},
            'day2': {'nova': 0, 'cng': 0, 'eturna': d2_c1, 'tgdi': d2_c2},
            'day3': {'nova': 0, 'cng': 0, 'eturna': d3_c1, 'tgdi': d3_c2},
            'targets': {
                'day1': {'nova': 0, 'cng': 0, 'eturna': lim1[0], 'tgdi': lim2[0]},
                'day2': {'nova': 0, 'cng': 0, 'eturna': lim1[1], 'tgdi': lim2[1]},
                'day3': {'nova': 0, 'cng': 0, 'eturna': lim1[2], 'tgdi': lim2[2]},
            },
            'colors': color_counts,
            'vc_lists': vc_lists
        }
    
    from openpyxl.styles import PatternFill
    fills = {
        'light_green': PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid'),
        'light_blue': PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid'),
        'light_yellow': PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid'),
        'light_pink': PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
    }
    
    # Write Day 1 Sequence
    for idx, item in enumerate(day1_list):
        vc, color_key = item
        row_idx = idx + 3
        if row_idx <= day1_ws.max_row:
            day1_ws.cell(row=row_idx, column=2).value = vc
            desc_val, col_val, svc_val = vc_lookup.get(vc, (None, None, ""))
            day1_ws.cell(row=row_idx, column=3).value = desc_val
            day1_ws.cell(row=row_idx, column=4).value = col_val
            if day1_ws.cell(row=row_idx, column=1).value is None:
                day1_ws.cell(row=row_idx, column=1).value = idx + 1
            if color_key in fills:
                day1_ws.cell(row=row_idx, column=2).fill = fills[color_key]
                
    # Write Day 2, Day 3 to biw Next 2 days sheet
    if 'biw Next 2 days' in wb.sheetnames:
        biw_ws = wb['biw Next 2 days']
        # Day 2 -> B (2)
        for idx, item in enumerate(day2_list):
            vc, color_key = item
            row_idx = idx + 2
            if row_idx <= biw_ws.max_row:
                biw_ws.cell(row=row_idx, column=2).value = vc
                if biw_ws.cell(row=row_idx, column=1).value is None:
                    biw_ws.cell(row=row_idx, column=1).value = idx + 1
                if color_key in fills:
                    biw_ws.cell(row=row_idx, column=2).fill = fills[color_key]
        # Day 3 -> C (3)
        for idx, item in enumerate(day3_list):
            vc, color_key = item
            row_idx = idx + 2
            if row_idx <= biw_ws.max_row:
                biw_ws.cell(row=row_idx, column=3).value = vc
                if biw_ws.cell(row=row_idx, column=1).value is None:
                    biw_ws.cell(row=row_idx, column=1).value = idx + 1
                if color_key in fills:
                    biw_ws.cell(row=row_idx, column=3).fill = fills[color_key]
    repair_workbook_structure_and_formulas(wb, track, extra_vc_info=paint_vc_info)
    return wb
