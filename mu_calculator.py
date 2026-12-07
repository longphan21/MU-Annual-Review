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
    get_all_mu_summaries,
    save_mu_summary_records,
    delete_mu_summary_by_test,
    parse_ym_tuple,
)

MU_METHODS = [
    "EQA + IQC (Nordtest TR 537)",
    "No EQA — u_cal% (ISO/TS 20914)",
    "No EQA — No u_cal (Exemption)",
]

EXEMPTION_NOTE = (
    "Giá trị MU chưa bao gồm thành phần độ không đảm bảo đo của chất hiệu chuẩn (ucal) "
    "do nhà sản xuất không công bố thông số"
)


def _ceil_2dec(val: float) -> float:
    """Chỉ làm tròn lên 2 chữ số thập phân ở bước UE cuối cùng (MCM.XN.QTQL.037)."""
    return math.ceil(round(float(val), 10) * 100.0) / 100.0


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


def _extract_lot_unrounded_metrics(row: pd.Series) -> Tuple[float, Optional[int], int]:
    """
    Lấy CV% nguyên gốc (không làm tròn trung gian) và tổng số điểm n của 1 lot QC.
    Nếu lot có nhiều đợt set range lưu trong sd_segments -> tính lại SD_pooled raw trước khi chia Mean.
    """
    mean_v = row.get("mean_val")
    sd_v = row.get("sd_val")
    cv_v = row.get("cv_pct")
    n_v = row.get("n_points")
    raw_seg = str(row.get("sd_segments", "") or "").strip()

    seg_list = []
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

    if seg_list and _is_pos(mean_v):
        k = len(seg_list)
        total_n = sum(n_i for _, n_i in seg_list)
        df_tot = total_n - k
        if df_tot > 0:
            sd_pool_raw = math.sqrt(sum((n_i - 1) * (sd_i ** 2) for sd_i, n_i in seg_list) / df_tot)
            cv_raw = (sd_pool_raw / float(mean_v)) * 100.0
            return cv_raw, total_n, k

    n_out = int(round(float(n_v))) if _is_pos(n_v) else None
    if _is_pos(sd_v) and _is_pos(mean_v):
        cv_raw = (float(sd_v) / float(mean_v)) * 100.0
        return cv_raw, n_out, max(len(seg_list), 1)

    cv_out = float(cv_v) if _is_pos(cv_v) else 0.0
    return cv_out, n_out, max(len(seg_list), 1)


def _calc_uprec_from_lots(df_selected_lots: pd.DataFrame) -> Dict[str, Any]:
    """
    Tính Uprec% không làm tròn trung gian theo MCM.XN.QTQL.037 Bước 1:
    - 1 lot: Uprec% = CV_raw của lot đó (đã tính SD_pooled nếu có nhiều đợt set range).
    - >= 2 lots (đủ n > 1): Uprec% = sqrt( sum((N_i - 1) * CV_i^2) / sum(N_i - 1) ).
    - >= 2 lots (nhóm Huyết học n = Null): fallback RMS đồng trọng số sqrt( sum(CV_i^2) / p ).
    """
    if df_selected_lots.empty:
        return {
            "has_valid": False,
            "uprec_raw": 0.0,
            "n_lots": 0,
            "total_n": None,
            "mean_ref": None,
            "lots_str": "-",
            "formula_note": "-",
        }

    cv_list: List[float] = []
    n_list: List[Optional[int]] = []
    mean_pairs: List[Tuple[float, int]] = []
    lot_labels: List[str] = []

    for _, r in df_selected_lots.iterrows():
        cv_raw, n_eff, k_seg = _extract_lot_unrounded_metrics(r)
        if cv_raw <= 0:
            continue
        cv_list.append(cv_raw)
        n_list.append(n_eff)
        if _is_pos(r.get("mean_val")):
            mean_pairs.append((float(r["mean_val"]), n_eff if n_eff else 1))
        seg_tag = f" ({k_seg} đợt SR)" if k_seg > 1 else ""
        lot_labels.append(f"{str(r.get('lot_no', '')).strip()}{seg_tag}")

    p = len(cv_list)
    if p == 0:
        return {
            "has_valid": False,
            "uprec_raw": 0.0,
            "n_lots": 0,
            "total_n": None,
            "mean_ref": None,
            "lots_str": "-",
            "formula_note": "-",
        }

    all_have_n = all(n is not None and n > 1 for n in n_list)
    total_n = sum(n for n in n_list if n is not None) if all_have_n else None

    if p == 1:
        uprec_raw = cv_list[0]
        note = f"1 lot trực tiếp: CV = {uprec_raw:.4f}%" + (f" (N={n_list[0]})" if n_list[0] else " (N=Null)")
    elif all_have_n:
        num = sum((n_i - 1) * (cv_i ** 2) for cv_i, n_i in zip(cv_list, n_list))
        den = sum((n_i - 1) for n_i in n_list)
        uprec_raw = math.sqrt(num / den) if den > 0 else 0.0
        note = f"Gộp bậc tự do {p} lots (ΣN={total_n}): Uprec = {uprec_raw:.4f}%"
    else:
        uprec_raw = math.sqrt(sum(cv_i ** 2 for cv_i in cv_list) / p)
        note = f"Gộp {p} lots đồng trọng số (do N=Null): Uprec = {uprec_raw:.4f}%"

    mean_ref = None
    if mean_pairs:
        w_sum = sum(w for _, w in mean_pairs)
        mean_ref = sum(m * w for m, w in mean_pairs) / w_sum if w_sum > 0 else None

    return {
        "has_valid": True,
        "uprec_raw": uprec_raw,
        "n_lots": p,
        "total_n": total_n,
        "mean_ref": mean_ref,
        "lots_str": ", ".join(lot_labels),
        "formula_note": note,
    }


def _calc_ubias_from_eqa(df_selected_eqa: pd.DataFrame) -> Dict[str, Any]:
    """Tính RMS_bias%, Uref_RMS% và Ubias% không làm tròn trung gian theo Nordtest TR 537."""
    if df_selected_eqa.empty:
        return {
            "has_valid": False,
            "m": 0,
            "rms_bias_raw": 0.0,
            "uref_rms_raw": 0.0,
            "ubias_raw": 0.0,
            "months_str": "-",
            "missing_peer_months": [],
        }

    biases: List[float] = []
    urefs: List[float] = []
    months: List[str] = []
    missing_peer: List[str] = []

    for _, r in df_selected_eqa.iterrows():
        x_lab = r.get("lab_result")
        x_ref = r.get("assigned_value")
        sd_peer = r.get("peer_sd")
        n_peer = r.get("peer_n")
        m_str = str(r.get("month_year", "")).strip()

        if not (_is_pos(x_ref) and pd.notna(x_lab)):
            continue
        x_lab_f = float(x_lab)
        x_ref_f = float(x_ref)
        bias_j = ((x_lab_f - x_ref_f) / x_ref_f) * 100.0

        if _is_pos(sd_peer) and _is_pos(n_peer):
            uref_j = (float(sd_peer) * 100.0) / (math.sqrt(float(n_peer)) * x_ref_f)
        else:
            uref_j = 0.0
            missing_peer.append(m_str)

        biases.append(bias_j)
        urefs.append(uref_j)
        months.append(m_str)

    m = len(biases)
    if m == 0:
        return {
            "has_valid": False,
            "m": 0,
            "rms_bias_raw": 0.0,
            "uref_rms_raw": 0.0,
            "ubias_raw": 0.0,
            "months_str": "-",
            "missing_peer_months": [],
        }

    rms_bias = math.sqrt(sum(b ** 2 for b in biases) / m)
    uref_rms = math.sqrt(sum(u ** 2 for u in urefs) / m)
    ubias = math.sqrt(rms_bias ** 2 + uref_rms ** 2)

    return {
        "has_valid": True,
        "m": m,
        "rms_bias_raw": rms_bias,
        "uref_rms_raw": uref_rms,
        "ubias_raw": ubias,
        "months_str": ", ".join(months),
        "missing_peer_months": missing_peer,
    }


def _style_mu_excel_sheet(ws, df_sheet: pd.DataFrame):
    header_fill = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
    pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FBF9", end_color="F8FBF9", fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0A2540")
    pass_font = Font(name="Calibri", size=10, bold=True, color="006100")
    fail_font = Font(name="Calibri", size=10, bold=True, color="9C0006")
    thin_side = Side(style="thin", color="D0D7DE")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    col_names = list(df_sheet.columns)
    n_cols = len(col_names)
    n_rows = len(df_sheet) + 1

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 25
    if n_cols > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{max(n_rows, 1)}"

    for c_idx in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    status_col_idx = col_names.index("Kết luận") + 1 if "Kết luận" in col_names else None
    for r_idx in range(2, n_rows + 1):
        ws.row_dimensions[r_idx].height = 20
        st_val = str(ws.cell(row=r_idx, column=status_col_idx).value or "").upper() if status_col_idx else ""
        is_zebra = (r_idx % 2 == 1)

        for c_idx, col_name in enumerate(col_names, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.border = border
            if col_name == "Kết luận":
                cell.fill = pass_fill if st_val == "ĐẠT" else fail_fill
                cell.font = pass_font if st_val == "ĐẠT" else fail_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = body_font
                if is_zebra:
                    cell.fill = zebra_fill
                if col_name in ("Uprec %", "RMS Bias %", "Uref RMS %", "Ubias %", "Uc %"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if cell.value is not None and cell.value != "":
                        cell.number_format = '0.0000"%"'
                elif col_name in ("UE % (k=2)", "TEa %"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if cell.value is not None and cell.value != "":
                        cell.number_format = '0.00"%"'
                elif col_name in ("Year", "Analyte", "Unit", "TEa Source"):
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


def render_mu_calculator_page():
    render_page_banner(
        "Measurement Uncertainty (MU) Calculator",
        "MCM.XN.QTQL.037 (Lần 04) — Top-down IQC & EQA (Nordtest TR 537 / ISO/TS 20914) • k = 2",
    )

    df_eqa = get_all_results_joined()
    df_lots = get_all_iqc_lots()
    df_tea = get_all_tea_standards()
    df_mu_all = get_all_mu_summaries()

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
        "🧮 1. MU Calculator (QTQL.037)",
        "📋 2. Saved MU Summary (XN.QL.BM.037/10)",
    ])

    with tab_calc:
        # ======================================================================
        # STEP 1: CONFIGURATION
        # ======================================================================
        with st.container(border=True):
            step1_locked = render_step_lock_header(
                title_md="#### :material/tune: 1. Configuration",
                lock_key="_lock_mu_step1",
                step_label="Step 1",
                unlock_also_keys=["_lock_mu_step2"],
            )

            c_yr, c_inst, c_test, c_lv, c_mode = st.columns([0.65, 1.55, 1.75, 0.75, 1.45], vertical_alignment="bottom")

            def _unlock_step2(_val=None):
                st.session_state["_lock_mu_step2"] = False

            sel_year = persistent_selectbox(
                c_yr,
                label="Review Year",
                options=years_in_db,
                persist_key="_persist_mu_year",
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
                persist_key="_persist_mu_inst",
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
            if not df_mu_all.empty:
                sub_m_yr = df_mu_all[
                    (df_mu_all["instrument_name"].astype(str).str.strip().str.lower() == sel_inst.lower())
                    & (df_mu_all["review_year"].astype(str).str.strip() == str(sel_year))
                ]
                saved_in_year = set(sub_m_yr["test_code"].astype(str).str.strip().str.upper().tolist())

            sel_test = persistent_selectbox(
                c_test,
                label="Analyte",
                options=test_codes_list,
                persist_key=f"_persist_mu_test::{sel_inst}",
                default_value=test_codes_list[0],
                format_func=lambda k: ("✅ " if k.strip().upper() in saved_in_year else "") + test_label_map.get(k, k),
                disabled=step1_locked,
                on_value_change=_unlock_step2,
            )

            num_levels = persistent_selectbox(
                c_lv,
                label="Levels",
                options=[2, 3, 1],
                persist_key=f"_persist_mu_levels::{sel_inst}",
                default_value=2,
                format_func=lambda x: f"{x} Levels" if x > 1 else "1 Level",
                disabled=step1_locked,
                on_value_change=_unlock_step2,
            )

            mu_method = persistent_selectbox(
                c_mode,
                label="MU Method",
                options=MU_METHODS,
                persist_key=f"_persist_mu_method::{sel_inst}::{sel_test}",
                default_value=MU_METHODS[0],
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

        # Tra cứu dữ liệu đã lưu trước đó theo từng mức nồng độ
        state_sig = f"{sel_year}_{sel_inst}_{sel_test}"
        data_ver = int(st.session_state.get("_mu_data_ver", 0))

        saved_eqa_by_lv: Dict[int, set] = {}
        saved_lots_by_lv: Dict[int, set] = {}
        if not df_mu_all.empty:
            sub_prev = df_mu_all[
                (df_mu_all["instrument_name"].astype(str).str.strip().str.lower() == sel_inst.lower())
                & (df_mu_all["test_code"].astype(str).str.strip().str.upper() == sel_test.upper())
                & (df_mu_all["review_year"].astype(str).str.strip() == str(sel_year))
            ]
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

        # ======================================================================
        # STEP 2: Ubias% THEO TỪNG MỨC NỒNG ĐỘ (EQA GOM THEO TỪNG NĂM)
        # ======================================================================
        ubias_by_lv: Dict[int, Dict[str, Any]] = {
            lv_i: {
                "has_valid": False,
                "m": 0,
                "rms_bias_raw": 0.0,
                "uref_rms_raw": 0.0,
                "ubias_raw": 0.0,
                "months_str": "-",
                "missing_peer_months": [],
            }
            for lv_i in range(1, num_levels + 1)
        }
        method_note = ""

        if "_lock_mu_step2" not in st.session_state:
            st.session_state["_lock_mu_step2"] = False
        step2_locked = bool(st.session_state["_lock_mu_step2"])

        if "_persist_mu_eqa" not in st.session_state:
            st.session_state["_persist_mu_eqa"] = {}
        eqa_reset_key = f"_mu_eqa_rst_{state_sig}"
        if eqa_reset_key not in st.session_state:
            st.session_state[eqa_reset_key] = 0

        with st.container(border=True):
            def _toggle_mu_step2():
                new_st = not bool(st.session_state.get("_lock_mu_step2", False))
                st.session_state["_lock_mu_step2"] = new_st
                if new_st:
                    st.session_state["_lock_mu_step1"] = True

            h2_1, h2_2, h2_3 = st.columns([2.9, 1.05, 1.05], vertical_alignment="center")
            with h2_1:
                lock2_badge = " &nbsp; `🔒 Locked`" if step2_locked else ""
                st.markdown(f"#### :material/balance: 2. Bias Component (Ubias%) — **{sel_test}**{lock2_badge}")
            with h2_2:
                if mu_method == MU_METHODS[0]:
                    if st.button(
                        ":material/restart_alt: Clear Selection",
                        type="secondary",
                        use_container_width=True,
                        disabled=step2_locked,
                        key="mu_clear_eqa_btn",
                    ):
                        st.session_state["_persist_mu_eqa"][state_sig] = {
                            lv_i: set() for lv_i in range(1, num_levels + 1)
                        }
                        st.session_state[eqa_reset_key] += 1
                        st.rerun()
            with h2_3:
                st.button(
                    ":material/lock_open: Unlock Step 2" if step2_locked else ":material/lock: Lock Step 2",
                    key="_btn_lock_mu_step2",
                    type="primary" if step2_locked else "secondary",
                    use_container_width=True,
                    on_click=_toggle_mu_step2,
                )

            if mu_method == MU_METHODS[0]:
                df_eqa_test = pd.DataFrame()
                if not df_eqa.empty:
                    df_eqa_test = df_eqa[
                        (df_eqa["instrument_name"].astype(str).str.lower() == sel_inst.lower())
                        & (df_eqa["test_code"].astype(str).str.upper() == sel_test.upper())
                    ].copy()

                if df_eqa_test.empty:
                    render_html(
                        '<div class="search-result-pill">Không tìm thấy dữ liệu EQA cho xét nghiệm này. '
                        'Nếu chưa có chương trình EQA, hãy đổi MU Method ở Step 1 sang phương án ISO/TS 20914.</div>'
                    )
                else:
                    for num_c in ("lab_result", "assigned_value", "peer_sd", "peer_n"):
                        if num_c in df_eqa_test.columns:
                            df_eqa_test[num_c] = pd.to_numeric(df_eqa_test[num_c], errors="coerce")

                    ym_list = df_eqa_test["month_year"].apply(parse_ym_tuple)
                    df_eqa_test["_yr"] = [t[0] for t in ym_list]
                    df_eqa_test["_mo"] = [t[1] for t in ym_list]
                    sort_cols = ["_yr", "_mo"] + (["batch_no"] if "batch_no" in df_eqa_test.columns else [])
                    sort_asc = [False, True] + ([True] if "batch_no" in df_eqa_test.columns else [])
                    df_eqa_test = df_eqa_test.sort_values(by=sort_cols, ascending=sort_asc).reset_index(drop=True)

                    bias_preview, uref_preview = [], []
                    for _, r in df_eqa_test.iterrows():
                        xr, xl = r.get("assigned_value"), r.get("lab_result")
                        sd_p, n_p = r.get("peer_sd"), r.get("peer_n")
                        b_val = ((float(xl) - float(xr)) / float(xr)) * 100.0 if (_is_pos(xr) and pd.notna(xl)) else float("nan")
                        u_val = (float(sd_p) * 100.0) / (math.sqrt(float(n_p)) * float(xr)) if (_is_pos(xr) and _is_pos(sd_p) and _is_pos(n_p)) else float("nan")
                        bias_preview.append(b_val)
                        uref_preview.append(u_val)

                    df_eqa_test["bias_j_pct"] = bias_preview
                    df_eqa_test["uref_j_pct"] = uref_preview

                    # Tùy chọn dùng chung kỳ EQA của Level 1 cho tất cả các mức (khi EQA không sát từng mức IQC)
                    share_lv1_bias = False
                    if num_levels > 1:
                        share_lv1_bias = st.checkbox(
                            "🔗 Dùng chung kỳ EQA (Ubias%) của Level 1 cho tất cả các mức",
                            value=False,
                            disabled=step2_locked,
                            key=f"mu_share_lv1_bias_{state_sig}",
                        )

                    persisted_map = st.session_state["_persist_mu_eqa"].get(state_sig)
                    init_eqa_by_lv: Dict[int, set] = {}
                    for lv_i in range(1, num_levels + 1):
                        if isinstance(persisted_map, dict) and lv_i in persisted_map:
                            init_eqa_by_lv[lv_i] = persisted_map[lv_i]
                        else:
                            init_eqa_by_lv[lv_i] = saved_eqa_by_lv.get(lv_i, set())

                    avail_years = sorted(df_eqa_test["_yr"].unique().tolist(), reverse=True)
                    selected_frames_by_lv: Dict[int, List[pd.DataFrame]] = {
                        lv_i: [] for lv_i in range(1, num_levels + 1)
                    }
                    current_checked_by_lv: Dict[int, set] = {
                        lv_i: set() for lv_i in range(1, num_levels + 1)
                    }

                    active_check_lvs = [1] if share_lv1_bias else list(range(1, num_levels + 1))
                    eqa_ed_cols = (
                        ["month_year"]
                        + [f"use_lv{lv_i}" for lv_i in active_check_lvs]
                        + [
                            "lab_result", "assigned_value", "peer_sd", "peer_n",
                            "bias_j_pct", "uref_j_pct", "z_score"
                        ]
                    )

                    col_cfg_eqa = {
                        "month_year": st.column_config.TextColumn("Tháng", width="small", disabled=True),
                        "lab_result": st.column_config.NumberColumn("Lab (X_PXN)", format="%.3f", width="small", disabled=True),
                        "assigned_value": st.column_config.NumberColumn("Assigned (X_ref)", format="%.3f", width="small", disabled=True),
                        "peer_sd": st.column_config.NumberColumn("Peer SD", format="%.4f", width="small", disabled=True),
                        "peer_n": st.column_config.NumberColumn("Peer N", format="%d", width="small", disabled=True),
                        "bias_j_pct": st.column_config.NumberColumn("Bias_j %", format="%+.4f%%", width="small", disabled=True),
                        "uref_j_pct": st.column_config.NumberColumn("Uref_j %", format="%.4f%%", width="small", disabled=True),
                        "z_score": st.column_config.NumberColumn("z-score", format="%+.2f", width="small", disabled=True),
                    }
                    for lv_i in active_check_lvs:
                        lbl_chk = "☑️ Chọn chung" if share_lv1_bias else short_eqa_labels[lv_i - 1]
                        col_cfg_eqa[f"use_lv{lv_i}"] = st.column_config.CheckboxColumn(
                            lbl_chk, width="small", disabled=step2_locked
                        )

                    for yr_val in avail_years:
                        sub_sort = ["_mo"] + (["batch_no"] if "batch_no" in df_eqa_test.columns else [])
                        df_yr = df_eqa_test[df_eqa_test["_yr"] == yr_val].sort_values(by=sub_sort).reset_index(drop=True)
                        ed_key = (
                            f"mu_eqa_ed_{state_sig}_{yr_val}_{num_levels}_{int(share_lv1_bias)}"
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

                    # Nếu bật dùng chung Level 1 -> gán kết quả của Level 1 sang các mức còn lại
                    if share_lv1_bias:
                        for lv_i in range(2, num_levels + 1):
                            selected_frames_by_lv[lv_i] = list(selected_frames_by_lv[1])
                            current_checked_by_lv[lv_i] = set(current_checked_by_lv[1])

                    st.session_state["_persist_mu_eqa"][state_sig] = current_checked_by_lv

                    # Tính và hiển thị Ubias% riêng cho từng mức nồng độ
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
                        res_lv = _calc_ubias_from_eqa(df_sel_lv)
                        ubias_by_lv[lv_i] = res_lv

                        with b_cols[idx_lv]:
                            shared_tag = " *(dùng chung L1)*" if (share_lv1_bias and lv_i > 1) else ""
                            st.markdown(f"##### 📌 {lv_title}{shared_tag}")
                            bm1, bm2 = st.columns(2)
                            bm1.metric("Selected EQA (m)", f"{res_lv['m']} kỳ")
                            bm2.metric("Ubias % (Full Float)", f"{res_lv['ubias_raw']:.4f}%")

                            warn_peer = ""
                            if res_lv["missing_peer_months"]:
                                warn_peer = f" &nbsp;|&nbsp; <span style='color:#B45309;'><b>⚠️ Thiếu Peer SD/N:</b> {', '.join(res_lv['missing_peer_months'])}</span>"
                            render_html(f"""
                            <div class="history-meta-bar">
                                <span><b>RMS_bias:</b> <code>{res_lv['rms_bias_raw']:.4f}%</code></span>
                                <span><b>Uref_RMS:</b> <code>{res_lv['uref_rms_raw']:.4f}%</code></span>
                                <span><b>Kỳ chọn:</b> <code>{res_lv['months_str']}</code>{warn_peer}</span>
                            </div>
                            """)

            elif mu_method == MU_METHODS[1]:
                ucal_c1, ucal_c2 = st.columns([1.4, 3.6], vertical_alignment="bottom")
                ucal_val = float(
                    ucal_c1.number_input(
                        "u_cal % (từ NSX)",
                        min_value=0.0,
                        max_value=100.0,
                        value=0.50,
                        step=0.05,
                        format="%.4f",
                        key=f"mu_ucal_{sel_inst}_{sel_test}",
                        disabled=step2_locked,
                    )
                )
                for lv_i in range(1, num_levels + 1):
                    ubias_by_lv[lv_i] = {
                        "has_valid": True,
                        "m": 1,
                        "rms_bias_raw": 0.0,
                        "uref_rms_raw": 0.0,
                        "ubias_raw": ucal_val,
                        "months_str": f"u_cal={ucal_val:.4f}%",
                        "missing_peer_months": [],
                    }
                ucal_c2.info("Áp dụng ISO/TS 20914:2019 (Hình 3): Uc% = √(Uprec%² + ucal%²).")

            else:
                method_note = EXEMPTION_NOTE
                for lv_i in range(1, num_levels + 1):
                    ubias_by_lv[lv_i] = {
                        "has_valid": True,
                        "m": 0,
                        "rms_bias_raw": 0.0,
                        "uref_rms_raw": 0.0,
                        "ubias_raw": 0.0,
                        "months_str": "None (Exemption)",
                        "missing_peer_months": [],
                    }
                st.warning(f"Chế độ miễn trừ (ISO/TS 20914 & ILAC-G17): **{EXEMPTION_NOTE}**")

        # ======================================================================
        # STEP 3: TEa%, IQC LOTS SELECTION (Uprec%) & FINAL MU (k = 2)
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

        if "_persist_mu_lots" not in st.session_state:
            st.session_state["_persist_mu_lots"] = {}

        with st.container(border=True):
            st.markdown(f"#### :material/straighten: 3. Select IQC Lots (Uprec%) & Final MU — **{sel_year}**")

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
                persist_key=f"_persist_mu_tea::{sel_inst}::{sel_test}",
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
                    key=f"mu_tea_val_{sel_inst}_{sel_test}_{sel_tea_lbl}",
                )
            )
            chosen_tea_src = tc3.text_input(
                "TEa Source",
                value=def_src,
                key=f"mu_tea_src_{sel_inst}_{sel_test}_{sel_tea_lbl}",
            ).strip() or "Custom"

            render_html('<hr style="border:none; border-top:1px dashed #C8E6C9; margin:10px 0 8px 0;">')

            lv_cols = st.columns(num_levels)
            records_to_save = []
            missing_eqa_levels: List[str] = []

            for idx in range(num_levels):
                lv_no = idx + 1
                lv_title = level_names[idx]
                lv_bias = ubias_by_lv[lv_no]
                ubias_lv_raw = lv_bias["ubias_raw"]

                df_lv_lots = (
                    df_test_lots[df_test_lots["level_no"] == lv_no].copy().reset_index(drop=True)
                    if not df_test_lots.empty
                    else pd.DataFrame()
                )

                with lv_cols[idx]:
                    st.markdown(f"##### 📌 {lv_title}")

                    use_cvwrl = st.checkbox(
                        "Phương pháp mới (nhập CV_wrl%)",
                        value=df_lv_lots.empty,
                        key=f"mu_new_method_{state_sig}_lv{lv_no}",
                    )

                    if use_cvwrl:
                        uprec_raw = float(
                            st.number_input(
                                "CV_wrl % (từ BM.037/05 hoặc IFU)",
                                min_value=0.001,
                                max_value=200.0,
                                value=2.0,
                                step=0.05,
                                format="%.4f",
                                key=f"mu_cvwrl_in_{state_sig}_lv{lv_no}",
                            )
                        )
                        has_uprec = uprec_raw > 0
                        lots_used_str = f"CV_wrl={uprec_raw:.4f}% (BM.037/05)"
                        uprec_note = "Ước lượng sơ bộ từ hồ sơ XNPP (tính lại sau 6 tháng)"
                        mean_ref_lv = None
                    else:
                        lot_sig = f"{state_sig}_lv{lv_no}"
                        lot_ed_key = f"mu_lot_ed_{lot_sig}_{data_ver}"
                        lot_seed_key = f"_seed_{lot_ed_key}"

                        persisted_l = st.session_state["_persist_mu_lots"].get(lot_sig)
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
                                _, _, k_s = _extract_lot_unrounded_metrics(r)
                                sr_cnts.append(f"{k_s} đợt" if k_s > 1 else "1")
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
                        st.session_state["_persist_mu_lots"][lot_sig] = set(
                            sub_sel_lots["lot_no"].astype(str).str.strip().tolist()
                        )

                        uprec_res = _calc_uprec_from_lots(sub_sel_lots)
                        has_uprec = uprec_res["has_valid"]
                        uprec_raw = uprec_res["uprec_raw"]
                        lots_used_str = uprec_res["lots_str"]
                        uprec_note = uprec_res["formula_note"]
                        mean_ref_lv = uprec_res["mean_ref"]

                    if has_uprec:
                        if mu_method == MU_METHODS[0] and lv_bias["m"] == 0:
                            missing_eqa_levels.append(lv_title)

                        uc_raw = math.sqrt(uprec_raw ** 2 + ubias_lv_raw ** 2)
                        ue_raw = 2.0 * uc_raw
                        ue_final = _ceil_2dec(ue_raw)
                        is_pass = ue_final <= chosen_tea_pct
                        eval_txt = "ĐẠT" if is_pass else "KHÔNG ĐẠT"
                        badge_html = format_status_badge_html("PASS" if is_pass else "FAIL")
                        box_cls = "eval-result-pass" if is_pass else "eval-result-fail"

                        abs_str = ""
                        if mean_ref_lv is not None and mean_ref_lv > 0:
                            ue_abs = (ue_final * mean_ref_lv) / 100.0
                            abs_str = f" | Tại Mean {mean_ref_lv:.3f}: <code>± {ue_abs:.3f} {unit_str}</code>"

                        render_html(f"""
                        <div class="eval-result-box {box_cls}" style="margin-bottom:8px;">
                            <span><b>Giá trị đo ± {ue_final:.2f}%</b> (TEa = {chosen_tea_pct:.2f}%)</span>
                            {badge_html}
                        </div>
                        """)

                        k1, k2, k3, k4 = st.columns(4)
                        k1.metric("Uprec %", f"{uprec_raw:.4f}%")
                        k2.metric("Ubias %", f"{ubias_lv_raw:.4f}%")
                        k3.metric("Uc %", f"{uc_raw:.4f}%")
                        k4.metric("UE % (k=2)", f"{ue_final:.2f}%")

                        render_html(f"""
                        <div class="history-meta-bar">
                            <span><b>UE gốc:</b> <code>{ue_raw:.6f}%</code> → làm tròn lên <b>{ue_final:.2f}%</b>{abs_str}</span>
                            <span><b>IQC:</b> <code>{uprec_note}</code></span>
                            <span><b>EQA ({lv_bias['m']} kỳ):</b> <code>{lv_bias['months_str']}</code></span>
                        </div>
                        """)

                        records_to_save.append({
                            "instrument_name": sel_inst,
                            "test_code": sel_test,
                            "test_full_name": full_name_str,
                            "unit": unit_str,
                            "level_no": lv_no,
                            "level_name": lv_title,
                            "mu_method": mu_method,
                            "selected_lots": lots_used_str,
                            "selected_eqa": lv_bias["months_str"],
                            "uprec_pct": uprec_raw,
                            "rms_bias_pct": lv_bias["rms_bias_raw"],
                            "uref_rms_pct": lv_bias["uref_rms_raw"],
                            "ubias_pct": ubias_lv_raw,
                            "uc_pct": uc_raw,
                            "ue_pct": ue_final,
                            "tea_source": chosen_tea_src,
                            "tea_pct": chosen_tea_pct,
                            "eval_status": eval_txt,
                            "notes": method_note,
                        })
                    else:
                        render_html('<div class="search-result-pill">Tích chọn 1 hoặc nhiều lô IQC ở bảng trên để tính Uprec%.</div>')

            save_c1, _ = st.columns([1.6, 3.4])
            if save_c1.button(
                f":material/save: Save MU Result ({sel_year})",
                type="primary",
                use_container_width=True,
            ):
                if not records_to_save:
                    queue_popup("Chưa chọn lô IQC", "Vui lòng chọn ít nhất 1 lô IQC trước khi lưu.", "warning")
                elif mu_method == MU_METHODS[0] and missing_eqa_levels:
                    queue_popup(
                        "Chưa chọn kỳ EQA",
                        f"Các mức chưa chọn kỳ EQA ở Step 2: {', '.join(missing_eqa_levels)} (hoặc tích 'Dùng chung kỳ EQA của Level 1').",
                        "warning",
                    )
                else:
                    save_mu_summary_records(
                        instrument_name=sel_inst,
                        test_code=sel_test,
                        level_records=records_to_save,
                        review_year=str(sel_year),
                    )
                    queue_popup("Saved Successfully", f"Đã lưu kết quả MU cho {sel_test} ({sel_inst}) — Năm {sel_year}.", "success")
                st.rerun()

    # ==========================================================================
    # TAB 2: SAVED MU SUMMARY & SUMMARY EXCEL EXPORT
    # ==========================================================================
    with tab_saved:
        df_saved = get_all_mu_summaries()
        with st.container(border=True):
            st.markdown("#### :material/table_chart: Saved Measurement Uncertainty Summary")

            if df_saved.empty:
                st.write("Chưa có bản ghi MU nào được lưu.")
            else:
                f1, f2, f3 = st.columns([1.0, 1.8, 1.4], vertical_alignment="bottom")
                yr_opts = ["All Years"] + sorted(df_saved["review_year"].astype(str).unique().tolist(), reverse=True)
                sel_v_yr = f1.selectbox("Review Year", options=yr_opts, key="mu_saved_yr_sel")

                inst_opts = ["All Instruments"] + sorted(df_saved["instrument_name"].dropna().unique().tolist())
                sel_v_inst = f2.selectbox("Instrument", options=inst_opts, key="mu_saved_inst_sel")

                df_f = df_saved.copy()
                if sel_v_yr != "All Years":
                    df_f = df_f[df_f["review_year"].astype(str) == str(sel_v_yr)]
                if sel_v_inst != "All Instruments":
                    df_f = df_f[df_f["instrument_name"] == sel_v_inst]

                tot_cnt = len(df_f)
                pass_cnt = int((df_f["eval_status"] == "ĐẠT").sum())
                fail_cnt = tot_cnt - pass_cnt

                mc1, mc2, mc3 = st.columns(3)
                mc1.metric("Total Levels Evaluated", f"{tot_cnt}")
                mc2.metric("🟢 ĐẠT (UE% ≤ TEa%)", f"{pass_cnt}/{tot_cnt}")
                mc3.metric("🔴 KHÔNG ĐẠT (UE% > TEa%)", f"{fail_cnt}/{tot_cnt}")

                df_disp = df_f[[
                    "review_year", "instrument_name", "test_code", "unit", "level_name",
                    "uprec_pct", "rms_bias_pct", "uref_rms_pct", "ubias_pct", "uc_pct",
                    "ue_pct", "tea_source", "tea_pct", "eval_status", "selected_lots",
                    "selected_eqa", "notes", "updated_at"
                ]].rename(columns={
                    "review_year": "Year",
                    "instrument_name": "Instrument",
                    "test_code": "Analyte",
                    "unit": "Unit",
                    "level_name": "Level",
                    "uprec_pct": "Uprec %",
                    "rms_bias_pct": "RMS Bias %",
                    "uref_rms_pct": "Uref RMS %",
                    "ubias_pct": "Ubias %",
                    "uc_pct": "Uc %",
                    "ue_pct": "UE % (k=2)",
                    "tea_source": "TEa Source",
                    "tea_pct": "TEa %",
                    "eval_status": "Kết luận",
                    "selected_lots": "Selected IQC Lots",
                    "selected_eqa": "Selected EQA",
                    "notes": "Notes",
                    "updated_at": "Updated",
                })

                st.dataframe(
                    df_disp,
                    column_config={
                        "Uprec %": st.column_config.NumberColumn(format="%.4f%%"),
                        "RMS Bias %": st.column_config.NumberColumn(format="%.4f%%"),
                        "Uref RMS %": st.column_config.NumberColumn(format="%.4f%%"),
                        "Ubias %": st.column_config.NumberColumn(format="%.4f%%"),
                        "Uc %": st.column_config.NumberColumn(format="%.4f%%"),
                        "UE % (k=2)": st.column_config.NumberColumn(format="%.2f%%"),
                        "TEa %": st.column_config.NumberColumn(format="%.2f%%"),
                    },
                    use_container_width=True,
                    hide_index=True,
                    key="mu_saved_table",
                )

                excel_buf = io.BytesIO()
                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    df_disp.to_excel(writer, index=False, sheet_name="MU_Summary")
                    _style_mu_excel_sheet(writer.sheets["MU_Summary"], df_disp)

                inst_part = sel_v_inst if sel_v_inst != "All Instruments" else "Tất cả dòng máy"
                yr_part = sel_v_yr if sel_v_yr != "All Years" else "All"
                f3.download_button(
                    ":material/table_view: Export Excel Summary",
                    data=excel_buf.getvalue(),
                    file_name=f"{_sanitize_filename(inst_part)} - {yr_part} - MU.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_mu_excel_btn",
                )

                if not df_f.empty:
                    d1, d2 = st.columns([2.8, 1.2], vertical_alignment="bottom")
                    del_opts = [
                        f"{r['review_year']} | {r['instrument_name']} | {r['test_code']}"
                        for _, r in df_f[["review_year", "instrument_name", "test_code"]].drop_duplicates().iterrows()
                    ]
                    del_sel = d1.selectbox("Record to delete", del_opts, label_visibility="collapsed", key="mu_del_sel")
                    if d2.button(":material/delete: Delete Record", type="secondary", use_container_width=True, key="mu_del_btn"):
                        p_yr, p_inst, p_test = [x.strip() for x in del_sel.split("|", 2)]
                        delete_mu_summary_by_test(p_test, instrument_name=p_inst, review_year=p_yr)
                        st.session_state["_persist_mu_eqa"].pop(f"{p_yr}_{p_inst}_{p_test}", None)
                        st.session_state["_mu_data_ver"] = int(st.session_state.get("_mu_data_ver", 0)) + 1
                        queue_popup("Deleted", f"Đã xóa kết quả MU của {p_test} ({p_inst}) — {p_yr}.", "error")
                        st.rerun()
