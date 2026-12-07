import io
import json
import math
from datetime import datetime
from typing import List, Dict, Any, Tuple, Optional
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from ui_theme import (
    render_page_banner,
    render_html,
    queue_popup,
    format_status_badge_html,
    persistent_selectbox,
    render_step_lock_header,
)
from database import (
    get_all_results_joined,
    get_all_iqc_lots,
    get_all_tea_standards,
    get_all_annual_reviews,
    save_annual_review_records,
    delete_annual_review_by_test,
    parse_ym_tuple,
)

METHOD_GROUPS = [
    "Hóa sinh / Miễn dịch / HbA1c (SD pooled)",
    "Huyết học (Average Weighted CV%)",
]

HEMATOLOGY_TESTS = {
    "HB", "HGB", "RBC", "RBC-OPT", "RBC-IMP",
    "WBC", "WBC-OPT", "WBC-IMP",
    "PLT", "PLT-OPT", "PLT-IMP",
    "HCT", "MCV", "MCH", "MCHC", "RDW", "MPV",
}


def _is_pos(val: Any) -> bool:
    if val is None or pd.isna(val):
        return False
    try:
        return float(val) > 0
    except (ValueError, TypeError):
        return False


def _sanitize_filename(text: str) -> str:
    s = str(text or "").strip()
    for ch in ("\\", "/", ":", "*", "?", '"', "<", ">", "|"):
        s = s.replace(ch, "-")
    return " ".join(s.split())


def _is_default_hematology(instrument_name: str, test_code: str) -> bool:
    inst_l = str(instrument_name or "").lower()
    if any(k in inst_l for k in ("ruby", "hema", "cell-dyn", "celldyn", "sysmex")):
        return True
    return str(test_code or "").strip().upper() in HEMATOLOGY_TESTS


def _extract_lot_segments_and_cv(row: pd.Series) -> Tuple[List[Tuple[float, int]], Optional[float], float, Optional[int]]:
    """
    Trả về:
      - segments: danh sách (sd, n) của các đợt set range trong lot (rỗng nếu thiếu SD/n)
      - mean_val: giá trị trung bình của lot (hoặc None)
      - cv_raw: CV% nguyên gốc của lot (tính từ SD_pooled/Mean nếu có segments)
      - n_eff: tổng số điểm n của lot (hoặc None)
    """
    mean_v = float(row["mean_val"]) if _is_pos(row.get("mean_val")) else None
    sd_v = float(row["sd_val"]) if _is_pos(row.get("sd_val")) else None
    cv_v = float(row["cv_pct"]) if _is_pos(row.get("cv_pct")) else 0.0
    n_v = int(round(float(row["n_points"]))) if _is_pos(row.get("n_points")) else None
    raw_seg = str(row.get("sd_segments", "") or "").strip()

    seg_list: List[Tuple[float, int]] = []
    if raw_seg:
        try:
            loaded = json.loads(raw_seg)
            if isinstance(loaded, list):
                for item in loaded:
                    if isinstance(item, dict) and _is_pos(item.get("sd")) and _is_pos(item.get("n")):
                        n_i = int(round(float(item["n"])))
                        if n_i > 1:
                            seg_list.append((float(item["sd"]), n_i))
        except Exception:
            seg_list = []

    if seg_list:
        k = len(seg_list)
        tot_n = sum(n_i for _, n_i in seg_list)
        df_tot = tot_n - k
        if df_tot > 0 and mean_v:
            sd_p = math.sqrt(sum((n_i - 1) * (sd_i ** 2) for sd_i, n_i in seg_list) / df_tot)
            return seg_list, mean_v, (sd_p / mean_v) * 100.0, tot_n
        return seg_list, mean_v, cv_v, tot_n

    if sd_v and n_v and n_v > 1:
        seg_list = [(sd_v, n_v)]
        cv_raw = (sd_v / mean_v) * 100.0 if mean_v else cv_v
        return seg_list, mean_v, cv_raw, n_v

    if sd_v and mean_v:
        return [], mean_v, (sd_v / mean_v) * 100.0, n_v

    return [], mean_v, cv_v, n_v


def _calc_annual_precision(df_selected_lots: pd.DataFrame, method_group: str) -> Dict[str, Any]:
    """
    Tính CV% cộng dồn theo Quy trình Đánh giá lại độ chụm & độ đúng hằng năm (v5):
    - Hóa sinh / Miễn dịch / HbA1c: SD_pooled qua k giai đoạn/lô chia Mean chung (trọng số theo n).
    - Huyết học: Average Weighted CV% = sum(n_i * CV_i) / sum(n_i) (fallback TB cộng nếu n = Null).
    """
    if df_selected_lots.empty:
        return {
            "has_valid": False,
            "n_lots": 0,
            "total_points": None,
            "pooled_mean": None,
            "pooled_sd": None,
            "cum_cv_raw": 0.0,
            "lots_str": "-",
            "formula_note": "-",
        }

    is_heme = (method_group == METHOD_GROUPS[1])
    all_segments: List[Tuple[float, int]] = []
    mean_pairs: List[Tuple[float, int]] = []
    cv_list: List[float] = []
    n_list: List[Optional[int]] = []
    lot_labels: List[str] = []

    for _, r in df_selected_lots.iterrows():
        segs, m_val, cv_raw, n_eff = _extract_lot_segments_and_cv(r)
        if cv_raw <= 0 and not segs:
            continue
        all_segments.extend(segs)
        cv_list.append(cv_raw)
        n_list.append(n_eff)
        if m_val is not None:
            mean_pairs.append((m_val, n_eff if n_eff else 1))
        seg_tag = f" ({len(segs)} đợt SR)" if len(segs) > 1 else ""
        lot_labels.append(f"{str(r.get('lot_no', '')).strip()}{seg_tag}")

    n_lots = len(cv_list)
    if n_lots == 0:
        return {
            "has_valid": False,
            "n_lots": 0,
            "total_points": None,
            "pooled_mean": None,
            "pooled_sd": None,
            "cum_cv_raw": 0.0,
            "lots_str": "-",
            "formula_note": "-",
        }

    all_have_n = all(n is not None and n > 0 for n in n_list)
    total_pts = sum(n for n in n_list if n is not None) if all_have_n else None

    pooled_mean = None
    if mean_pairs:
        w_sum = sum(w for _, w in mean_pairs)
        pooled_mean = sum(m * w for m, w in mean_pairs) / w_sum if w_sum > 0 else None

    pooled_sd = None
    if not is_heme and len(all_segments) > 0 and pooled_mean and pooled_mean > 0:
        k_seg = len(all_segments)
        tot_n_seg = sum(n_i for _, n_i in all_segments)
        df_tot = tot_n_seg - k_seg
        if df_tot > 0:
            pooled_sd = math.sqrt(sum((n_i - 1) * (sd_i ** 2) for sd_i, n_i in all_segments) / df_tot)
            cum_cv_raw = (pooled_sd / pooled_mean) * 100.0
            total_pts = tot_n_seg
            if k_seg == 1:
                note = f"SD/Mean = {pooled_sd:.4f}/{pooled_mean:.3f} × 100 = {cum_cv_raw:.3f}% (N={tot_n_seg})"
            else:
                note = f"SD_pooled ({k_seg} đợt/lô, ΣN={tot_n_seg}) = {pooled_sd:.4f} ÷ Mean {pooled_mean:.3f} = {cum_cv_raw:.3f}%"
            return {
                "has_valid": True,
                "n_lots": n_lots,
                "total_points": total_pts,
                "pooled_mean": pooled_mean,
                "pooled_sd": pooled_sd,
                "cum_cv_raw": cum_cv_raw,
                "lots_str": ", ".join(lot_labels),
                "formula_note": note,
            }

    # Nhóm Huyết học (Average Weighted CV%) hoặc fallback khi thiếu SD/Mean
    if all_have_n and total_pts and total_pts > 0:
        cum_cv_raw = sum(c * n for c, n in zip(cv_list, n_list)) / total_pts
        note = f"Average Weighted CV% ({n_lots} lô, ΣN={total_pts}) = {cum_cv_raw:.3f}%"
    else:
        cum_cv_raw = sum(cv_list) / n_lots
        note = f"TB cộng CV% ({n_lots} lô, n=Null) = {cum_cv_raw:.3f}%"

    return {
        "has_valid": True,
        "n_lots": n_lots,
        "total_points": total_pts,
        "pooled_mean": pooled_mean,
        "pooled_sd": pooled_sd,
        "cum_cv_raw": cum_cv_raw,
        "lots_str": ", ".join(lot_labels),
        "formula_note": note,
    }


def _is_eqa_row_pass(row: pd.Series) -> bool:
    st_str = str(row.get("eval_status", "") or "").strip().upper()
    if st_str in ("PASS", "ĐẠT"):
        return True
    if st_str in ("FAIL", "WARN", "KHÔNG ĐẠT", "TRƯỢT"):
        return False
    z_v = row.get("z_score")
    if pd.notna(z_v):
        try:
            return abs(float(z_v)) <= 2.0
        except (ValueError, TypeError):
            return False
    return True


def _calc_annual_trueness(df_selected_eqa: pd.DataFrame) -> Dict[str, Any]:
    """Tính độ chệch trung bình tuyệt đối |Bias%|_TB và số kỳ EQA đạt chuẩn (Quy trình v5 Bước 2)."""
    if df_selected_eqa.empty:
        return {
            "has_valid": False,
            "m": 0,
            "pass_cnt": 0,
            "all_eqa_pass": False,
            "mean_abs_bias_raw": 0.0,
            "months_str": "-",
            "failed_months": [],
        }

    abs_biases: List[float] = []
    months: List[str] = []
    failed_months: List[str] = []
    pass_cnt = 0

    for _, r in df_selected_eqa.iterrows():
        x_lab = r.get("lab_result")
        x_ref = r.get("assigned_value")
        m_str = str(r.get("month_year", "")).strip()
        if not (_is_pos(x_ref) and pd.notna(x_lab)):
            continue
        b_abs = abs((float(x_lab) - float(x_ref)) / float(x_ref)) * 100.0
        abs_biases.append(b_abs)
        months.append(m_str)
        if _is_eqa_row_pass(r):
            pass_cnt += 1
        else:
            failed_months.append(m_str)

    m = len(abs_biases)
    if m == 0:
        return {
            "has_valid": False,
            "m": 0,
            "pass_cnt": 0,
            "all_eqa_pass": False,
            "mean_abs_bias_raw": 0.0,
            "months_str": "-",
            "failed_months": [],
        }

    return {
        "has_valid": True,
        "m": m,
        "pass_cnt": pass_cnt,
        "all_eqa_pass": (pass_cnt == m),
        "mean_abs_bias_raw": sum(abs_biases) / m,
        "months_str": ", ".join(months),
        "failed_months": failed_months,
    }


def _evaluate_annual_level(
    tea_pct: float,
    cum_cv_raw: float,
    cv_nsx_pct: float,
    mean_abs_bias_raw: float,
    all_eqa_pass: bool,
) -> Dict[str, Any]:
    """
    Áp dụng đúng cây quyết định 3 bước của Quy trình Đánh giá lại độ chụm & độ đúng (v5):
    - Độ chụm Đạt: CV <= 0.33*TEa HOẶC (CV_NSX > 0 và CV <= CV_NSX).
    - Độ đúng Đạt: |Bias|_TB <= 0.5*TEa HOẶC 100% kỳ EQA đạt chuẩn.
    - Luôn tính Six Sigma để hiển thị; nếu Độ chụm hoặc Độ đúng không đạt đơn lẻ:
        sigma >= 3.0 -> ĐẠT (Six Sigma >= 3.0)
        sigma < 3.0  -> KHÔNG ĐẠT (SKPH/HĐKP)
    """
    prec_lim = 0.33 * tea_pct
    true_lim = 0.5 * tea_pct

    prec_pass_tea = cum_cv_raw <= prec_lim
    prec_pass_nsx = (cv_nsx_pct > 0) and (cum_cv_raw <= cv_nsx_pct)
    prec_ok = prec_pass_tea or prec_pass_nsx

    if prec_pass_tea and prec_pass_nsx:
        prec_status = "ĐẠT (≤ 0.33×TEa & NSX)"
    elif prec_pass_tea:
        prec_status = "ĐẠT (≤ 0.33×TEa)"
    elif prec_pass_nsx:
        prec_status = "ĐẠT (≤ CV% NSX)"
    else:
        prec_status = "KHÔNG ĐẠT ĐƠN LẺ"

    true_pass_tea = mean_abs_bias_raw <= true_lim
    true_ok = true_pass_tea or all_eqa_pass
    if true_pass_tea and all_eqa_pass:
        true_status = "ĐẠT (≤ 0.5×TEa & 100% EQA)"
    elif true_pass_tea:
        true_status = "ĐẠT (≤ 0.5×TEa)"
    elif all_eqa_pass:
        true_status = "ĐẠT (100% EQA đạt)"
    else:
        true_status = "KHÔNG ĐẠT ĐƠN LẺ"

    sigma_val = (tea_pct - mean_abs_bias_raw) / cum_cv_raw if cum_cv_raw > 0 else 0.0
    sigma_2dec = round(sigma_val, 2)

    if prec_ok and true_ok:
        final_status = "ĐẠT"
        badge_key = "PASS"
        box_cls = "eval-result-pass"
    elif sigma_2dec >= 3.0:
        final_status = "ĐẠT (Six Sigma ≥ 3.0)"
        badge_key = "PASS"
        box_cls = "eval-result-pass"
    else:
        final_status = "KHÔNG ĐẠT (SKPH/HĐKP)"
        badge_key = "FAIL"
        box_cls = "eval-result-fail"

    return {
        "prec_limit": prec_lim,
        "true_limit": true_lim,
        "prec_ok": prec_ok,
        "prec_status": prec_status,
        "true_ok": true_ok,
        "true_status": true_status,
        "sigma_val": sigma_2dec,
        "final_status": final_status,
        "badge_key": badge_key,
        "box_cls": box_cls,
    }


def _style_annual_excel_sheet(ws, df_sheet: pd.DataFrame):
    header_fill = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
    pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    sigma_pass_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FBF9", end_color="F8FBF9", fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0A2540")
    pass_font = Font(name="Calibri", size=10, bold=True, color="006100")
    sigma_pass_font = Font(name="Calibri", size=10, bold=True, color="7F6000")
    fail_font = Font(name="Calibri", size=10, bold=True, color="9C0006")
    thin_side = Side(style="thin", color="D0D7DE")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    col_names = list(df_sheet.columns)
    n_cols = len(col_names)
    n_rows = len(df_sheet) + 1

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 26
    if n_cols > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{max(n_rows, 1)}"

    for c_idx in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    final_col_idx = col_names.index("Kết luận cuối") + 1 if "Kết luận cuối" in col_names else None
    for r_idx in range(2, n_rows + 1):
        ws.row_dimensions[r_idx].height = 20
        f_val = str(ws.cell(row=r_idx, column=final_col_idx).value or "").upper() if final_col_idx else ""
        is_zebra = (r_idx % 2 == 1)

        for c_idx, col_name in enumerate(col_names, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.border = border
            if col_name == "Kết luận cuối":
                if f_val == "ĐẠT":
                    cell.fill, cell.font = pass_fill, pass_font
                elif "SIX SIGMA" in f_val:
                    cell.fill, cell.font = sigma_pass_fill, sigma_pass_font
                else:
                    cell.fill, cell.font = fail_fill, fail_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = body_font
                if is_zebra:
                    cell.fill = zebra_fill
                if col_name == "TEa %":
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if cell.value is not None and cell.value != "":
                        cell.number_format = '0.00"%"'
                elif col_name in ("CV% NSX", "CV% cộng dồn", "Ngưỡng 0.33×TEa", "|Bias%| TB", "Ngưỡng 0.5×TEa"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if cell.value is not None and cell.value != "":
                        cell.number_format = '0.000"%"'
                elif col_name == "Sigma (σ)":
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if cell.value is not None and cell.value != "":
                        cell.number_format = '0.00" σ"'
                elif col_name == "Mean chung":
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if cell.value is not None and cell.value != "":
                        cell.number_format = "0.000"
                elif col_name == "SD pooled":
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if cell.value is not None and cell.value != "":
                        cell.number_format = "0.0000"
                elif col_name in ("Year", "Analyte", "Unit", "TEa Source", "N điểm", "Kỳ EQA đạt"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

    for c_idx, col_name in enumerate(col_names, start=1):
        max_len = len(str(col_name))
        if not df_sheet.empty:
            for val in df_sheet[col_name]:
                if pd.notna(val):
                    max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 11), 42)


def render_annual_review_page():
    render_page_banner(
        "Annual Precision & Trueness Re-verification",
        "Quy trình Đánh giá lại Độ chụm & Độ đúng định kỳ hằng năm (v5) — IQC 12 tháng, EQA & Six Sigma",
    )

    df_eqa = get_all_results_joined()
    df_lots = get_all_iqc_lots()
    df_tea = get_all_tea_standards()
    df_annual_all = get_all_annual_reviews()

    if df_eqa.empty and df_lots.empty:
        with st.container(border=True):
            st.markdown("#### :material/info: Chưa có dữ liệu IQC / EQA")
            st.write("Vui lòng nhập dữ liệu EQA và IQC Lots bên ứng dụng Sigma trước.")
        return

    ym_parsed = (
        [parse_ym_tuple(m) for m in df_eqa["month_year"].dropna().unique().tolist()]
        if not df_eqa.empty
        else []
    )
    years_in_db = sorted(list({yr for yr, _ in ym_parsed if yr > 2000} | {datetime.now().year, 2026}), reverse=True)

    tab_calc, tab_saved = st.tabs([
        "🧮 1. Precision & Trueness Review",
        "📋 2. Saved Annual Review Summary",
    ])

    with tab_calc:
        # ======================================================================
        # STEP 1: CONFIGURATION
        # ======================================================================
        with st.container(border=True):
            step1_locked = render_step_lock_header(
                title_md="#### :material/tune: 1. Configuration",
                lock_key="_lock_ar_step1",
                step_label="Step 1",
                unlock_also_keys=["_lock_ar_step2"],
            )

            c_yr, c_inst, c_test, c_lv, c_grp = st.columns([0.65, 1.50, 1.70, 0.75, 1.60], vertical_alignment="bottom")

            def _unlock_step2(_val=None):
                st.session_state["_lock_ar_step2"] = False

            sel_year = persistent_selectbox(
                c_yr,
                label="Review Year",
                options=years_in_db,
                persist_key="_persist_ar_year",
                default_value=years_in_db[0],
                disabled=step1_locked,
                on_value_change=_unlock_step2,
            )

            inst_set = set()
            for df_src in (df_eqa, df_lots, df_tea):
                if not df_src.empty and "instrument_name" in df_src.columns:
                    inst_set.update(df_src["instrument_name"].dropna().unique().tolist())
            inst_list = sorted([str(x).strip() for x in inst_set if str(x).strip()])

            sel_inst = persistent_selectbox(
                c_inst,
                label="Instrument",
                options=inst_list,
                persist_key="_persist_ar_inst",
                default_value=inst_list[0],
                disabled=step1_locked,
                on_value_change=_unlock_step2,
            )

            catalog_map: Dict[str, Tuple[str, str, str]] = {}
            if not df_eqa.empty:
                for t_code, grp in df_eqa[df_eqa["instrument_name"] == sel_inst].groupby("test_code"):
                    c_str = str(t_code).strip()
                    f_str = str(grp["test_full_name"].iloc[0]).strip() if not grp.empty else c_str
                    u_str = str(grp["unit"].dropna().iloc[0]).strip() if not grp["unit"].dropna().empty else ""
                    catalog_map[c_str.upper()] = (c_str, f_str, u_str)

            for df_src in (df_lots, df_tea):
                if not df_src.empty:
                    sub_s = df_src[df_src["instrument_name"].astype(str).str.lower() == sel_inst.lower()]
                    for _, r in sub_s.iterrows():
                        c_str = str(r.get("test_code", "")).strip()
                        if c_str and c_str.upper() not in catalog_map:
                            catalog_map[c_str.upper()] = (
                                c_str,
                                str(r.get("test_full_name", "") or c_str).strip(),
                                str(r.get("unit", "") or "").strip(),
                            )

            test_items = sorted(catalog_map.values(), key=lambda x: x[0].upper())
            test_codes_list = [x[0] for x in test_items]
            test_label_map = {x[0]: f"{x[0]} — {x[1]}" for x in test_items}

            saved_in_year = set()
            if not df_annual_all.empty:
                sub_a_yr = df_annual_all[
                    (df_annual_all["instrument_name"].astype(str).str.strip().str.lower() == sel_inst.lower())
                    & (df_annual_all["review_year"].astype(str).str.strip() == str(sel_year))
                ]
                saved_in_year = set(sub_a_yr["test_code"].astype(str).str.strip().str.upper().tolist())

            sel_test = persistent_selectbox(
                c_test,
                label="Analyte",
                options=test_codes_list,
                persist_key=f"_persist_ar_test::{sel_inst}",
                default_value=test_codes_list[0],
                format_func=lambda k: ("✅ " if k.strip().upper() in saved_in_year else "") + test_label_map.get(k, k),
                disabled=step1_locked,
                on_value_change=_unlock_step2,
            )

            num_levels = persistent_selectbox(
                c_lv,
                label="Levels",
                options=[2, 3, 1],
                persist_key=f"_persist_ar_levels::{sel_inst}",
                default_value=2,
                format_func=lambda x: f"{x} Levels" if x > 1 else "1 Level",
                disabled=step1_locked,
                on_value_change=_unlock_step2,
            )

            default_grp = METHOD_GROUPS[1] if _is_default_hematology(sel_inst, sel_test) else METHOD_GROUPS[0]
            method_group = persistent_selectbox(
                c_grp,
                label="Method Group (CV Formula)",
                options=METHOD_GROUPS,
                persist_key=f"_persist_ar_grp::{sel_inst}::{sel_test}",
                default_value=default_grp,
                disabled=step1_locked,
            )

            cur_info = catalog_map.get(sel_test.upper(), (sel_test, sel_test, ""))
            full_name_str, unit_str = cur_info[1], cur_info[2]
            level_names = (
                ["Level 1 (LOW)", "Level 2 (HIGH)"]
                if num_levels == 2
                else (["Level 1 (LOW)", "Level 2 (MID)", "Level 3 (HIGH)"] if num_levels == 3 else ["Level 1"])
            )
            short_eqa_labels = (
                ["☑️ L1 (LOW)", "☑️ L2 (HIGH)"]
                if num_levels == 2
                else (["☑️ L1 (LOW)", "☑️ L2 (MID)", "☑️ L3 (HIGH)"] if num_levels == 3 else ["☑️ Chọn"])
            )

            render_html(f"""
            <div class="history-meta-bar" style="margin-top:4px; margin-bottom:2px;">
                <span>📌 <b>Year:</b> <span class="date-pill">{sel_year}</span></span>
                <span>🔬 <b>Instrument:</b> <code>{sel_inst}</code></span>
                <span>🧪 <b>Analyte:</b> <b>{sel_test}</b> ({unit_str or '-'})</span>
                <span>✅ <b>Saved ({sel_year}):</b> <b>{len(saved_in_year)}/{len(test_codes_list)}</b></span>
            </div>
            """)

        # Tra cứu dữ liệu đã lưu trong năm hiện tại & tự động kế thừa CV% NSX đã nhập từ các lần trước
        state_sig = f"{sel_year}_{sel_inst}_{sel_test}"
        data_ver = int(st.session_state.get("_ar_data_ver", 0))

        saved_eqa_by_lv: Dict[int, set] = {}
        saved_lots_by_lv: Dict[int, set] = {}
        saved_cv_nsx_by_lv: Dict[int, float] = {}
        saved_capa_note = ""

        if not df_annual_all.empty:
            sub_inst_test = df_annual_all[
                (df_annual_all["instrument_name"].astype(str).str.strip().str.lower() == sel_inst.lower())
                & (df_annual_all["test_code"].astype(str).str.strip().str.upper() == sel_test.upper())
            ]
            # Lấy CV% NSX gần nhất đã lưu (kế thừa xuyên năm để không phải nhập lại)
            for _, pr in sub_inst_test.iterrows():
                lv_no_p = int(pr.get("level_no", 1) or 1)
                if lv_no_p not in saved_cv_nsx_by_lv and _is_pos(pr.get("cv_nsx_pct")):
                    saved_cv_nsx_by_lv[lv_no_p] = float(pr["cv_nsx_pct"])

            sub_prev = sub_inst_test[sub_inst_test["review_year"].astype(str).str.strip() == str(sel_year)]
            for _, pr in sub_prev.iterrows():
                lv_no_p = int(pr.get("level_no", 1) or 1)
                e_raw = str(pr.get("selected_eqa", ""))
                e_items = {x.strip() for x in e_raw.split(",") if x.strip() and x.strip() != "-"}
                if e_items:
                    saved_eqa_by_lv[lv_no_p] = e_items
                l_raw = str(pr.get("selected_lots", ""))
                l_items = {x.split("(")[0].strip() for x in l_raw.split(",") if x.strip() and x.strip() != "-"}
                if l_items:
                    saved_lots_by_lv[lv_no_p] = l_items
                if _is_pos(pr.get("cv_nsx_pct")):
                    saved_cv_nsx_by_lv[lv_no_p] = float(pr["cv_nsx_pct"])
                note_p = str(pr.get("capa_notes", "") or "").strip()
                if note_p and not saved_capa_note:
                    saved_capa_note = note_p

        # ======================================================================
        # STEP 2: TRUENESS (ĐỘ ĐÚNG TỪ EQA — GOM THEO TỪNG NĂM, CHỌN THEO MỨC)
        # ======================================================================
        trueness_by_lv: Dict[int, Dict[str, Any]] = {
            lv_i: {
                "has_valid": False,
                "m": 0,
                "pass_cnt": 0,
                "all_eqa_pass": False,
                "mean_abs_bias_raw": 0.0,
                "months_str": "-",
                "failed_months": [],
            }
            for lv_i in range(1, num_levels + 1)
        }

        if "_lock_ar_step2" not in st.session_state:
            st.session_state["_lock_ar_step2"] = False
        step2_locked = bool(st.session_state["_lock_ar_step2"])

        if "_persist_ar_eqa" not in st.session_state:
            st.session_state["_persist_ar_eqa"] = {}
        eqa_reset_key = f"_ar_eqa_rst_{state_sig}"
        if eqa_reset_key not in st.session_state:
            st.session_state[eqa_reset_key] = 0

        with st.container(border=True):
            def _toggle_ar_step2():
                new_st = not bool(st.session_state.get("_lock_ar_step2", False))
                st.session_state["_lock_ar_step2"] = new_st
                if new_st:
                    st.session_state["_lock_ar_step1"] = True

            h2_1, h2_2, h2_3 = st.columns([2.9, 1.05, 1.05], vertical_alignment="center")
            with h2_1:
                lock2_badge = " &nbsp; `🔒 Locked`" if step2_locked else ""
                st.markdown(f"#### :material/balance: 2. Trueness Evaluation (EQA) — **{sel_test}**{lock2_badge}")
            with h2_2:
                if st.button(
                    ":material/restart_alt: Clear Selection",
                    type="secondary",
                    use_container_width=True,
                    disabled=step2_locked,
                    key="ar_clear_eqa_btn",
                ):
                    st.session_state["_persist_ar_eqa"][state_sig] = {
                        lv_i: set() for lv_i in range(1, num_levels + 1)
                    }
                    st.session_state[eqa_reset_key] += 1
                    st.rerun()
            with h2_3:
                st.button(
                    ":material/lock_open: Unlock Step 2" if step2_locked else ":material/lock: Lock Step 2",
                    key="_btn_lock_ar_step2",
                    type="primary" if step2_locked else "secondary",
                    use_container_width=True,
                    on_click=_toggle_ar_step2,
                )

            df_eqa_test = pd.DataFrame()
            if not df_eqa.empty:
                df_eqa_test = df_eqa[
                    (df_eqa["instrument_name"].astype(str).str.lower() == sel_inst.lower())
                    & (df_eqa["test_code"].astype(str).str.upper() == sel_test.upper())
                ].copy()

            if df_eqa_test.empty:
                render_html('<div class="search-result-pill">Không tìm thấy dữ liệu EQA cho xét nghiệm này.</div>')
            else:
                for num_c in ("lab_result", "assigned_value", "z_score"):
                    if num_c in df_eqa_test.columns:
                        df_eqa_test[num_c] = pd.to_numeric(df_eqa_test[num_c], errors="coerce")

                ym_list = df_eqa_test["month_year"].apply(parse_ym_tuple)
                df_eqa_test["_yr"] = [t[0] for t in ym_list]
                df_eqa_test["_mo"] = [t[1] for t in ym_list]
                sort_cols = ["_yr", "_mo"] + (["batch_no"] if "batch_no" in df_eqa_test.columns else [])
                sort_asc = [False, True] + ([True] if "batch_no" in df_eqa_test.columns else [])
                df_eqa_test = df_eqa_test.sort_values(by=sort_cols, ascending=sort_asc).reset_index(drop=True)

                abs_b_list, status_list = [], []
                for _, r in df_eqa_test.iterrows():
                    xr, xl = r.get("assigned_value"), r.get("lab_result")
                    abs_b_list.append(abs((float(xl) - float(xr)) / float(xr)) * 100.0 if (_is_pos(xr) and pd.notna(xl)) else float("nan"))
                    status_list.append("PASS" if _is_eqa_row_pass(r) else "FAIL/WARN")
                df_eqa_test["abs_bias_pct"] = abs_b_list
                df_eqa_test["eqa_pass_lbl"] = status_list

                share_lv1_eqa = False
                if num_levels > 1:
                    share_lv1_eqa = st.checkbox(
                        "🔗 Dùng chung kỳ EQA (Độ đúng) của Level 1 cho tất cả các mức",
                        value=False,
                        disabled=step2_locked,
                        key=f"ar_share_lv1_eqa_{state_sig}",
                    )

                persisted_map = st.session_state["_persist_ar_eqa"].get(state_sig)
                init_eqa_by_lv: Dict[int, set] = {}
                for lv_i in range(1, num_levels + 1):
                    if isinstance(persisted_map, dict) and lv_i in persisted_map:
                        init_eqa_by_lv[lv_i] = persisted_map[lv_i]
                    else:
                        init_eqa_by_lv[lv_i] = saved_eqa_by_lv.get(lv_i, set())

                avail_years = sorted(df_eqa_test["_yr"].unique().tolist(), reverse=True)
                selected_frames_by_lv: Dict[int, List[pd.DataFrame]] = {lv_i: [] for lv_i in range(1, num_levels + 1)}
                current_checked_by_lv: Dict[int, set] = {lv_i: set() for lv_i in range(1, num_levels + 1)}

                active_check_lvs = [1] if share_lv1_eqa else list(range(1, num_levels + 1))
                eqa_ed_cols = (
                    ["month_year"]
                    + [f"use_lv{lv_i}" for lv_i in active_check_lvs]
                    + ["lab_result", "assigned_value", "abs_bias_pct", "z_score", "eqa_pass_lbl"]
                )

                col_cfg_eqa = {
                    "month_year": st.column_config.TextColumn("Tháng", width="small", disabled=True),
                    "lab_result": st.column_config.NumberColumn("Lab (X_PXN)", format="%.3f", width="small", disabled=True),
                    "assigned_value": st.column_config.NumberColumn("Đích (X_đích)", format="%.3f", width="small", disabled=True),
                    "abs_bias_pct": st.column_config.NumberColumn("|Bias %|", format="%.3f%%", width="small", disabled=True),
                    "z_score": st.column_config.NumberColumn("z-score / SDI", format="%+.2f", width="small", disabled=True),
                    "eqa_pass_lbl": st.column_config.TextColumn("EQA", width="small", disabled=True),
                }
                for lv_i in active_check_lvs:
                    lbl_chk = "☑️ Chọn chung" if share_lv1_eqa else short_eqa_labels[lv_i - 1]
                    col_cfg_eqa[f"use_lv{lv_i}"] = st.column_config.CheckboxColumn(
                        lbl_chk, width="small", disabled=step2_locked
                    )

                for yr_val in avail_years:
                    sub_sort = ["_mo"] + (["batch_no"] if "batch_no" in df_eqa_test.columns else [])
                    df_yr = df_eqa_test[df_eqa_test["_yr"] == yr_val].sort_values(by=sub_sort).reset_index(drop=True)
                    ed_key = (
                        f"ar_eqa_ed_{state_sig}_{yr_val}_{num_levels}_{int(share_lv1_eqa)}"
                        f"_{st.session_state[eqa_reset_key]}_{int(step2_locked)}_{data_ver}"
                    )
                    seed_key = f"_seed_{ed_key}"

                    if seed_key not in st.session_state or len(st.session_state[seed_key]) != len(df_yr):
                        df_seed = df_yr.copy()
                        for lv_i in active_check_lvs:
                            df_seed[f"use_lv{lv_i}"] = [
                                str(m).strip() in init_eqa_by_lv[lv_i] for m in df_seed["month_year"].tolist()
                            ]
                        st.session_state[seed_key] = df_seed[eqa_ed_cols].copy()

                    yr_label = f"Năm {yr_val}" if yr_val > 0 else "Chưa rõ năm"
                    exp_title = f"📅 {yr_label} — {len(df_yr)} kỳ EQA (bấm để mở chọn tháng)"

                    with st.expander(exp_title, expanded=False):
                        edited_yr = st.data_editor(
                            st.session_state[seed_key],
                            column_config=col_cfg_eqa,
                            use_container_width=True,
                            hide_index=True,
                            key=ed_key,
                        )

                    for lv_i in active_check_lvs:
                        sel_mask = edited_yr[f"use_lv{lv_i}"] == True
                        if sel_mask.any():
                            sub_sel = df_yr.loc[sel_mask.index[sel_mask]]
                            selected_frames_by_lv[lv_i].append(sub_sel)
                            current_checked_by_lv[lv_i].update(
                                sub_sel["month_year"].astype(str).str.strip().tolist()
                            )

                if share_lv1_eqa:
                    for lv_i in range(2, num_levels + 1):
                        selected_frames_by_lv[lv_i] = list(selected_frames_by_lv[1])
                        current_checked_by_lv[lv_i] = set(current_checked_by_lv[1])

                st.session_state["_persist_ar_eqa"][state_sig] = current_checked_by_lv

                b_cols = st.columns(num_levels)
                for idx_lv in range(num_levels):
                    lv_i = idx_lv + 1
                    lv_title = level_names[idx_lv]
                    frames_lv = selected_frames_by_lv[lv_i]
                    df_sel_lv = (
                        pd.concat(frames_lv, ignore_index=True)
                        .sort_values(by=["_yr", "_mo"])
                        .reset_index(drop=True)
                        if frames_lv
                        else pd.DataFrame()
                    )
                    res_t = _calc_annual_trueness(df_sel_lv)
                    trueness_by_lv[lv_i] = res_t

                    with b_cols[idx_lv]:
                        shared_tag = " *(dùng chung L1)*" if (share_lv1_eqa and lv_i > 1) else ""
                        st.markdown(f"##### 📌 {lv_title}{shared_tag}")
                        tm1, tm2 = st.columns(2)
                        tm1.metric("|Bias%| TB", f"{res_t['mean_abs_bias_raw']:.3f}%")
                        tm2.metric("Kỳ EQA đạt", f"{res_t['pass_cnt']}/{res_t['m']}")

                        fail_str = (
                            f" &nbsp;|&nbsp; <span style='color:#B91C1C;'><b>Kỳ không đạt:</b> {', '.join(res_t['failed_months'])}</span>"
                            if res_t["failed_months"]
                            else ""
                        )
                        render_html(f"""
                        <div class="history-meta-bar">
                            <span><b>Kỳ chọn:</b> <code>{res_t['months_str']}</code>{fail_str}</span>
                        </div>
                        """)

        # ======================================================================
        # STEP 3: PRECISION (IQC LOTS), CV% NSX, SIX SIGMA & SAVE
        # ======================================================================
        sub_tea = pd.DataFrame()
        if not df_tea.empty:
            sub_tea = df_tea[
                (df_tea["instrument_name"].astype(str).str.strip().str.lower() == sel_inst.lower())
                & (df_tea["test_code"].astype(str).str.strip().str.upper() == sel_test.upper())
            ].sort_values(by=["is_default", "tea_pct"], ascending=[False, False]).reset_index(drop=True)

        df_test_lots = (
            df_lots[
                (df_lots["instrument_name"].astype(str).str.lower() == sel_inst.lower())
                & (df_lots["test_code"].astype(str).str.upper() == sel_test.upper())
            ].copy()
            if not df_lots.empty
            else pd.DataFrame()
        )

        if "_persist_ar_lots" not in st.session_state:
            st.session_state["_persist_ar_lots"] = {}

        with st.container(border=True):
            st.markdown(f"#### :material/fact_check: 3. Precision (IQC), Six Sigma & Conclusion — **{sel_year}**")

            tea_opts_map: Dict[str, Tuple[str, float]] = {}
            if not sub_tea.empty:
                for _, r in sub_tea.iterrows():
                    src_n = str(r["tea_source"]).strip()
                    val_p = float(r["tea_pct"])
                    star = "★ " if bool(r.get("is_default")) else ""
                    tea_opts_map[f"{star}{src_n} — TEa = {val_p:.2f}%"] = (src_n, val_p)

            tea_opts_list = list(tea_opts_map.keys()) + ["✏️ Manual / Custom TEa%"]
            tc1, tc2, tc3 = st.columns([2.2, 1.1, 1.7], vertical_alignment="bottom")
            sel_tea_lbl = persistent_selectbox(
                tc1,
                label="TEa% Criterion (XN.QL.BM.035/05)",
                options=tea_opts_list,
                persist_key=f"_persist_ar_tea::{sel_inst}::{sel_test}",
                default_value=tea_opts_list[0],
            )
            if sel_tea_lbl != "✏️ Manual / Custom TEa%":
                def_src, def_tea = tea_opts_map[sel_tea_lbl]
            else:
                def_src, def_tea = "Custom", 10.0

            chosen_tea_pct = float(
                tc2.number_input(
                    "Applied TEa %",
                    min_value=0.01,
                    max_value=300.0,
                    value=float(def_tea),
                    step=0.5,
                    format="%.2f",
                    key=f"ar_tea_val_{sel_inst}_{sel_test}_{sel_tea_lbl}",
                )
            )
            chosen_tea_src = tc3.text_input(
                "TEa Source",
                value=def_src,
                key=f"ar_tea_src_{sel_inst}_{sel_test}_{sel_tea_lbl}",
            ).strip() or "Custom"

            render_html(f"""
            <div class="history-meta-bar" style="margin-top:4px;">
                <span>🎯 <b>Ngưỡng Độ chụm (0.33 × TEa):</b> <code>≤ {0.33 * chosen_tea_pct:.3f}%</code> (hoặc ≤ CV% NSX)</span>
                <span>🎯 <b>Ngưỡng Độ đúng (0.50 × TEa):</b> <code>≤ {0.50 * chosen_tea_pct:.3f}%</code> (hoặc 100% kỳ EQA đạt)</span>
                <span>📐 <b>Six Sigma bổ sung:</b> <code>σ ≥ 3.00</code></span>
            </div>
            """)

            lv_cols = st.columns(num_levels)
            records_to_save = []
            missing_eqa_levels: List[str] = []

            for idx in range(num_levels):
                lv_no = idx + 1
                lv_title = level_names[idx]
                res_t = trueness_by_lv[lv_no]

                df_lv_lots = (
                    df_test_lots[df_test_lots["level_no"] == lv_no].copy().reset_index(drop=True)
                    if not df_test_lots.empty
                    else pd.DataFrame()
                )

                with lv_cols[idx]:
                    st.markdown(f"##### 📌 {lv_title}")

                    # Ô nhập CV% NSX tự kế thừa giá trị đã lưu từ các lần trước
                    default_nsx = float(saved_cv_nsx_by_lv.get(lv_no, 0.0))
                    cv_nsx_in = float(
                        st.number_input(
                            "CV% NSX (IFU — 0 nếu không áp dụng)",
                            min_value=0.0,
                            max_value=200.0,
                            value=default_nsx,
                            step=0.1,
                            format="%.3f",
                            key=f"ar_cv_nsx_{sel_inst}_{sel_test}_lv{lv_no}_{data_ver}",
                        )
                    )

                    if df_lv_lots.empty:
                        render_html('<div class="search-result-pill">Chưa có lô IQC cho mức này bên app Sigma.</div>')
                        continue

                    lot_sig = f"{state_sig}_lv{lv_no}"
                    lot_ed_key = f"ar_lot_ed_{lot_sig}_{data_ver}"
                    lot_seed_key = f"_seed_{lot_ed_key}"

                    persisted_l = st.session_state["_persist_ar_lots"].get(lot_sig)
                    init_lset = persisted_l if persisted_l is not None else saved_lots_by_lv.get(lv_no, set())

                    if lot_seed_key not in st.session_state or len(st.session_state[lot_seed_key]) != len(df_lv_lots):
                        df_l_seed = df_lv_lots.copy()
                        df_l_seed["use_lot"] = [
                            str(l_no).strip() in init_lset for l_no in df_l_seed["lot_no"].tolist()
                        ]
                        df_l_seed["period"] = [
                            f"{str(r.get('start_date', '')).strip()} – {str(r.get('cutoff_date', '')).strip()}".strip(" –")
                            for _, r in df_l_seed.iterrows()
                        ]
                        sr_cnts = []
                        for _, r in df_l_seed.iterrows():
                            segs_r, _, _, _ = _extract_lot_segments_and_cv(r)
                            sr_cnts.append(f"{len(segs_r)} đợt" if len(segs_r) > 1 else "1")
                        df_l_seed["sr_cnt"] = sr_cnts
                        st.session_state[lot_seed_key] = df_l_seed[
                            ["use_lot", "lot_no", "period", "sr_cnt", "mean_val", "sd_val", "cv_pct", "n_points"]
                        ].copy()

                    ed_lots = st.data_editor(
                        st.session_state[lot_seed_key],
                        column_config={
                            "use_lot": st.column_config.CheckboxColumn("☑️", width="small"),
                            "lot_no": st.column_config.TextColumn("Lot", width="small", disabled=True),
                            "period": st.column_config.TextColumn("Period", width="medium", disabled=True),
                            "sr_cnt": st.column_config.TextColumn("Đợt SR", width="small", disabled=True),
                            "mean_val": st.column_config.NumberColumn("Mean", format="%.2f", width="small", disabled=True),
                            "sd_val": st.column_config.NumberColumn("SD Pool", format="%.4f", width="small", disabled=True),
                            "cv_pct": st.column_config.NumberColumn("CV%", format="%.3f%%", width="small", disabled=True),
                            "n_points": st.column_config.NumberColumn("n", format="%d", width="small", disabled=True),
                        },
                        use_container_width=True,
                        hide_index=True,
                        key=lot_ed_key,
                    )

                    sel_l_mask = ed_lots["use_lot"] == True
                    sub_sel_lots = df_lv_lots.loc[sel_l_mask.index[sel_l_mask]]
                    st.session_state["_persist_ar_lots"][lot_sig] = set(
                        sub_sel_lots["lot_no"].astype(str).str.strip().tolist()
                    )

                    prec_res = _calc_annual_precision(sub_sel_lots, method_group)
                    if not prec_res["has_valid"]:
                        render_html('<div class="search-result-pill">Tích chọn 1 hoặc nhiều lô IQC ở bảng trên để tính Độ chụm.</div>')
                        continue

                    if not res_t["has_valid"]:
                        missing_eqa_levels.append(lv_title)

                    eval_res = _evaluate_annual_level(
                        tea_pct=chosen_tea_pct,
                        cum_cv_raw=prec_res["cum_cv_raw"],
                        cv_nsx_pct=cv_nsx_in,
                        mean_abs_bias_raw=res_t["mean_abs_bias_raw"],
                        all_eqa_pass=res_t["all_eqa_pass"],
                    )

                    badge_html = format_status_badge_html(eval_res["badge_key"])
                    render_html(f"""
                    <div class="eval-result-box {eval_res['box_cls']}" style="margin-bottom:8px;">
                        <span><b>{eval_res['final_status']}</b></span>
                        {badge_html}
                    </div>
                    """)

                    k1, k2, k3 = st.columns(3)
                    k1.metric("CV% cộng dồn", f"{prec_res['cum_cv_raw']:.3f}%")
                    k2.metric("|Bias%| TB", f"{res_t['mean_abs_bias_raw']:.3f}%")
                    k3.metric("Sigma (σ)", f"{eval_res['sigma_val']:.2f} σ")

                    nsx_disp = f" | CV% NSX: <code>{cv_nsx_in:.3f}%</code>" if cv_nsx_in > 0 else ""
                    render_html(f"""
                    <div class="history-meta-bar">
                        <span><b>Độ chụm:</b> <b>{eval_res['prec_status']}</b>{nsx_disp}</span>
                        <span><b>Độ đúng:</b> <b>{eval_res['true_status']}</b> ({res_t['pass_cnt']}/{res_t['m']} EQA đạt)</span>
                        <span><b>Công thức CV:</b> <code>{prec_res['formula_note']}</code></span>
                    </div>
                    """)

                    records_to_save.append({
                        "instrument_name": sel_inst,
                        "test_code": sel_test,
                        "test_full_name": full_name_str,
                        "unit": unit_str,
                        "level_no": lv_no,
                        "level_name": lv_title,
                        "method_group": method_group,
                        "tea_source": chosen_tea_src,
                        "tea_pct": chosen_tea_pct,
                        "cv_nsx_pct": cv_nsx_in,
                        "selected_lots": prec_res["lots_str"],
                        "total_points": prec_res["total_points"],
                        "pooled_mean": prec_res["pooled_mean"],
                        "pooled_sd": prec_res["pooled_sd"],
                        "cum_cv_pct": prec_res["cum_cv_raw"],
                        "prec_limit_pct": eval_res["prec_limit"],
                        "prec_status": eval_res["prec_status"],
                        "selected_eqa": res_t["months_str"],
                        "eqa_count": res_t["m"],
                        "eqa_pass_count": res_t["pass_cnt"],
                        "mean_abs_bias_pct": res_t["mean_abs_bias_raw"],
                        "true_limit_pct": eval_res["true_limit"],
                        "true_status": eval_res["true_status"],
                        "sigma_val": eval_res["sigma_val"],
                        "final_status": eval_res["final_status"],
                    })

            render_html('<hr style="border:none; border-top:1px dashed #C8E6C9; margin:10px 0 8px 0;">')

            n_col, b_col = st.columns([3.2, 1.8], vertical_alignment="bottom")
            capa_notes_in = n_col.text_input(
                "Ghi chú / Mã hồ sơ HĐKP (nếu có kỳ EQA không đạt hoặc σ < 3.0)",
                value=saved_capa_note,
                placeholder="VD: Đã mở phiếu SKPH/HĐKP số 05/2026 cho kỳ EQA 04/2026...",
                key=f"ar_capa_notes_{state_sig}_{data_ver}",
            )

            if b_col.button(
                f":material/save: Save Annual Review ({sel_year})",
                type="primary",
                use_container_width=True,
            ):
                if not records_to_save:
                    queue_popup("Chưa chọn lô IQC", "Vui lòng chọn ít nhất 1 lô IQC trước khi lưu.", "warning")
                elif missing_eqa_levels:
                    queue_popup(
                        "Chưa chọn kỳ EQA",
                        f"Các mức chưa chọn kỳ EQA ở Step 2: {', '.join(missing_eqa_levels)} (hoặc tích 'Dùng chung kỳ EQA của Level 1').",
                        "warning",
                    )
                else:
                    clean_note = str(capa_notes_in or "").strip()
                    for rec in records_to_save:
                        rec["capa_notes"] = clean_note
                    save_annual_review_records(
                        instrument_name=sel_inst,
                        test_code=sel_test,
                        level_records=records_to_save,
                        review_year=str(sel_year),
                    )
                    queue_popup(
                        "Saved Successfully",
                        f"Đã lưu kết quả Đánh giá lại Độ chụm & Độ đúng cho {sel_test} ({sel_inst}) — Năm {sel_year}.",
                        "success",
                    )
                st.rerun()

    # ==========================================================================
    # TAB 2: SAVED ANNUAL REVIEW SUMMARY & EXCEL EXPORT
    # ==========================================================================
    with tab_saved:
        df_saved = get_all_annual_reviews()
        with st.container(border=True):
            st.markdown("#### :material/table_chart: Saved Annual Precision & Trueness Summary")

            if df_saved.empty:
                st.write("Chưa có bản ghi đánh giá lại Độ chụm & Độ đúng nào được lưu.")
            else:
                f1, f2, f3 = st.columns([1.0, 1.8, 1.4], vertical_alignment="bottom")
                yr_opts = ["All Years"] + sorted(df_saved["review_year"].astype(str).unique().tolist(), reverse=True)
                sel_v_yr = f1.selectbox("Review Year", options=yr_opts, key="ar_saved_yr_sel")

                inst_opts = ["All Instruments"] + sorted(df_saved["instrument_name"].dropna().unique().tolist())
                sel_v_inst = f2.selectbox("Instrument", options=inst_opts, key="ar_saved_inst_sel")

                df_f = df_saved.copy()
                if sel_v_yr != "All Years":
                    df_f = df_f[df_f["review_year"].astype(str) == str(sel_v_yr)]
                if sel_v_inst != "All Instruments":
                    df_f = df_f[df_f["instrument_name"] == sel_v_inst]

                tot_cnt = len(df_f)
                pass_direct = int((df_f["final_status"] == "ĐẠT").sum())
                pass_sigma = int(df_f["final_status"].astype(str).str.contains("Six Sigma", case=False, na=False).sum())
                fail_cnt = tot_cnt - pass_direct - pass_sigma

                mc1, mc2, mc3, mc4 = st.columns(4)
                mc1.metric("Total Levels", f"{tot_cnt}")
                mc2.metric("🟢 ĐẠT đơn lẻ", f"{pass_direct}/{tot_cnt}")
                mc3.metric("🟡 ĐẠT (Six Sigma ≥ 3σ)", f"{pass_sigma}/{tot_cnt}")
                mc4.metric("🔴 KHÔNG ĐẠT (< 3σ)", f"{fail_cnt}/{tot_cnt}")

                df_export_prep = df_f.copy()
                df_export_prep["eqa_pass_ratio"] = [
                    f"{int(r['eqa_pass_count'] or 0)}/{int(r['eqa_count'] or 0)}"
                    for _, r in df_export_prep.iterrows()
                ]

                df_disp = df_export_prep[[
                    "review_year", "instrument_name", "test_code", "unit", "level_name",
                    "tea_source", "tea_pct", "cv_nsx_pct", "pooled_mean", "pooled_sd",
                    "total_points", "cum_cv_pct", "prec_limit_pct", "prec_status",
                    "eqa_pass_ratio", "mean_abs_bias_pct", "true_limit_pct", "true_status",
                    "sigma_val", "final_status", "selected_lots", "selected_eqa",
                    "capa_notes", "updated_at"
                ]].rename(columns={
                    "review_year": "Year",
                    "instrument_name": "Instrument",
                    "test_code": "Analyte",
                    "unit": "Unit",
                    "level_name": "Level",
                    "tea_source": "TEa Source",
                    "tea_pct": "TEa %",
                    "cv_nsx_pct": "CV% NSX",
                    "pooled_mean": "Mean chung",
                    "pooled_sd": "SD pooled",
                    "total_points": "N điểm",
                    "cum_cv_pct": "CV% cộng dồn",
                    "prec_limit_pct": "Ngưỡng 0.33×TEa",
                    "prec_status": "Đánh giá Độ chụm",
                    "eqa_pass_ratio": "Kỳ EQA đạt",
                    "mean_abs_bias_pct": "|Bias%| TB",
                    "true_limit_pct": "Ngưỡng 0.5×TEa",
                    "true_status": "Đánh giá Độ đúng",
                    "sigma_val": "Sigma (σ)",
                    "final_status": "Kết luận cuối",
                    "selected_lots": "Selected IQC Lots",
                    "selected_eqa": "Selected EQA",
                    "capa_notes": "Ghi chú / HĐKP",
                    "updated_at": "Updated",
                })

                st.dataframe(
                    df_disp,
                    column_config={
                        "TEa %": st.column_config.NumberColumn(format="%.2f%%"),
                        "CV% NSX": st.column_config.NumberColumn(format="%.3f%%"),
                        "Mean chung": st.column_config.NumberColumn(format="%.3f"),
                        "SD pooled": st.column_config.NumberColumn(format="%.4f"),
                        "N điểm": st.column_config.NumberColumn(format="%d"),
                        "CV% cộng dồn": st.column_config.NumberColumn(format="%.3f%%"),
                        "Ngưỡng 0.33×TEa": st.column_config.NumberColumn(format="%.3f%%"),
                        "|Bias%| TB": st.column_config.NumberColumn(format="%.3f%%"),
                        "Ngưỡng 0.5×TEa": st.column_config.NumberColumn(format="%.3f%%"),
                        "Sigma (σ)": st.column_config.NumberColumn(format="%.2f σ"),
                    },
                    use_container_width=True,
                    hide_index=True,
                    key="ar_saved_table",
                )

                excel_buf = io.BytesIO()
                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    df_disp.to_excel(writer, index=False, sheet_name="Annual_Review")
                    _style_annual_excel_sheet(writer.sheets["Annual_Review"], df_disp)

                inst_part = sel_v_inst if sel_v_inst != "All Instruments" else "Tất cả dòng máy"
                yr_part = sel_v_yr if sel_v_yr != "All Years" else "All"
                f3.download_button(
                    ":material/table_view: Export Excel Summary",
                    data=excel_buf.getvalue(),
                    file_name=f"{_sanitize_filename(inst_part)} - {yr_part} - DoChum_DoDung.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_ar_excel_btn",
                )

                if not df_f.empty:
                    d1, d2 = st.columns([2.8, 1.2], vertical_alignment="bottom")
                    del_opts = [
                        f"{r['review_year']} | {r['instrument_name']} | {r['test_code']}"
                        for _, r in df_f[["review_year", "instrument_name", "test_code"]].drop_duplicates().iterrows()
                    ]
                    del_sel = d1.selectbox("Record to delete", del_opts, label_visibility="collapsed", key="ar_del_sel")
                    if d2.button(":material/delete: Delete Record", type="secondary", use_container_width=True, key="ar_del_btn"):
                        p_yr, p_inst, p_test = [x.strip() for x in del_sel.split("|", 2)]
                        delete_annual_review_by_test(p_test, instrument_name=p_inst, review_year=p_yr)
                        st.session_state["_persist_ar_eqa"].pop(f"{p_yr}_{p_inst}_{p_test}", None)
                        st.session_state["_ar_data_ver"] = int(st.session_state.get("_ar_data_ver", 0)) + 1
                        queue_popup("Deleted", f"Đã xóa bản ghi Độ chụm & Độ đúng của {p_test} ({p_inst}) — {p_yr}.", "error")
                        st.rerun()
