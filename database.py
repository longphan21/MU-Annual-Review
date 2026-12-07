import re
import time
import gspread
import streamlit as st
import pandas as pd
from datetime import datetime
from typing import List, Dict, Any, Optional, Tuple
from connection import get_sigma_spreadsheet, get_mu_spreadsheet

MU_SUMMARY_HEADERS = [
    "id", "review_year", "instrument_name", "test_code", "test_full_name", "unit",
    "level_no", "level_name", "mu_method", "selected_lots", "selected_eqa",
    "uprec_pct", "rms_bias_pct", "uref_rms_pct", "ubias_pct", "uc_pct",
    "ue_pct", "tea_source", "tea_pct", "eval_status", "notes", "updated_at"
]


def normalize_test_info(test_code: str, test_full_name: str = "") -> Tuple[str, str]:
    """Đồng nhất GOT -> AST và GPT -> ALT khớp với app Sigma."""
    c_up = str(test_code or "").strip().upper()
    f_up = str(test_full_name or "").strip().upper()
    if c_up in ("GPT", "ALT", "ALAT") or "ALT (GPT)" in f_up or "ALANINE AMINOTRANSFERASE" in f_up:
        return "ALT", "Alanine Aminotransferase (ALT)"
    if c_up in ("GOT", "AST", "ASAT") or "AST (GOT)" in f_up or "ASPARTATE AMINOTRANSFERASE" in f_up:
        return "AST", "Aspartate Aminotransferase (AST)"
    return str(test_code or "").strip(), str(test_full_name or "").strip()


def parse_ym_tuple(ym_str: Any) -> Tuple[int, int]:
    """Chuyển 'MM/YYYY' sang (YYYY, MM) để nhóm theo năm và sắp xếp."""
    s = str(ym_str or "").strip()
    m = re.search(r"(\d{1,2})[-/](\d{4})", s)
    if m:
        return int(m.group(2)), int(m.group(1))
    m2 = re.search(r"(\d{4})[-/](\d{1,2})", s)
    if m2:
        return int(m2.group(1)), int(m2.group(2))
    return (0, 0)


def _retry_gspread(func, *args, **kwargs):
    delays = [1.2, 2.5, 4.5]
    for delay in delays:
        try:
            return func(*args, **kwargs)
        except gspread.exceptions.APIError as e:
            status_code = getattr(getattr(e, "response", None), "status_code", None)
            err_str = str(e)
            if status_code in (429, 500, 502, 503) or "429" in err_str or "Quota" in err_str or "503" in err_str:
                time.sleep(delay)
            else:
                raise
    return func(*args, **kwargs)


@st.cache_resource(show_spinner=False)
def _get_readonly_ws(name: str):
    """Mở sheet sẵn có của app Sigma ở chế độ chỉ đọc (không tạo mới hay sửa cấu trúc)."""
    doc = _retry_gspread(get_sigma_spreadsheet)
    try:
        return _retry_gspread(doc.worksheet, name)
    except gspread.exceptions.WorksheetNotFound:
        return None


@st.cache_resource(show_spinner=False)
def _get_writable_ws(name: str, headers_tuple: tuple):
    """Mở hoặc tự tạo sheet lưu kết quả trên file Google Sheets mới của app MU."""
    doc = _retry_gspread(get_mu_spreadsheet)
    try:
        ws = _retry_gspread(doc.worksheet, name)
    except gspread.exceptions.WorksheetNotFound:
        ws = _retry_gspread(doc.add_worksheet, title=name, rows=3000, cols=max(len(headers_tuple), 24))
        _retry_gspread(ws.append_row, list(headers_tuple))
    return ws


def _ensure_ws_capacity(ws, target_rows: int):
    try:
        if ws.row_count < target_rows + 500:
            _retry_gspread(ws.add_rows, max(1500, target_rows + 500))
    except Exception:
        pass


def _ensure_ws_headers(ws, expected_headers: List[str]) -> List[List[Any]]:
    if ws.col_count < len(expected_headers):
        _retry_gspread(ws.resize, rows=max(ws.row_count, 1000), cols=max(len(expected_headers), 24))

    all_vals = _retry_gspread(ws.get_all_values)
    if not all_vals:
        _retry_gspread(ws.append_row, list(expected_headers))
        return [list(expected_headers)]

    first_row = [str(c).strip() for c in all_vals[0]]
    if not any(first_row):
        _retry_gspread(ws.delete_rows, 1)
        return _ensure_ws_headers(ws, expected_headers)

    if first_row[0].lower() != "id":
        _retry_gspread(ws.insert_row, list(expected_headers), 1)
        all_vals.insert(0, list(expected_headers))
        return all_vals

    if first_row != expected_headers:
        _retry_gspread(ws.insert_row, list(expected_headers), 1)
        _retry_gspread(ws.delete_rows, 2)
        all_vals[0] = list(expected_headers)

    return all_vals


def _values_to_records(all_values: List[List[Any]]) -> List[Dict[str, Any]]:
    if not all_values or len(all_values) < 2:
        return []
    headers = [str(h).strip() for h in all_values[0]]
    records: List[Dict[str, Any]] = []
    for row in all_values[1:]:
        if not any(str(cell).strip() for cell in row):
            continue
        rec: Dict[str, Any] = {}
        for idx, h in enumerate(headers):
            if not h:
                continue
            rec[h] = row[idx] if idx < len(row) else ""
        records.append(rec)
    return records


def clear_db_cache():
    st.cache_data.clear()


@st.cache_resource(show_spinner=False)
def init_database():
    _get_writable_ws("mu_summary", tuple(MU_SUMMARY_HEADERS))
    return True


# ==============================================================================
# READ-ONLY LOADERS FROM SIGMA SHEETS (eqa_batches, eqa_results, iqc_lots, tea_standards)
# ==============================================================================
@st.cache_data(ttl=300, show_spinner=False)
def get_all_results_joined() -> pd.DataFrame:
    ws_b = _get_readonly_ws("eqa_batches")
    ws_r = _get_readonly_ws("eqa_results")
    if ws_b is None or ws_r is None:
        return pd.DataFrame()

    batches = _values_to_records(_retry_gspread(ws_b.get_all_values))
    results = _values_to_records(_retry_gspread(ws_r.get_all_values))
    if not batches or not results:
        return pd.DataFrame()

    for r in results:
        norm_c, norm_n = normalize_test_info(r.get("test_code", ""), r.get("test_full_name", ""))
        r["test_code"] = norm_c
        r["test_full_name"] = norm_n

    df_b = pd.DataFrame(batches).rename(columns={"id": "batch_id"})
    df_r = pd.DataFrame(results).rename(columns={"id": "result_id"})
    df_b["batch_id"] = df_b["batch_id"].astype(str)
    df_r["batch_id"] = df_r["batch_id"].astype(str)

    df = pd.merge(df_r, df_b, on="batch_id", how="inner")
    for col in ("lab_result", "assigned_value", "peer_sd", "peer_n", "peer_cv", "z_score"):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    ym_tuples = df["month_year"].apply(parse_ym_tuple)
    df["_ym_year"] = [t[0] for t in ym_tuples]
    df["_ym_month"] = [t[1] for t in ym_tuples]
    sort_cols = ["_ym_year", "_ym_month"] + (["batch_no"] if "batch_no" in df.columns else [])
    sort_asc = [False, True] + ([True] if "batch_no" in df.columns else [])
    df = df.sort_values(by=sort_cols, ascending=sort_asc)
    return df.drop(columns=["_ym_year", "_ym_month"]).reset_index(drop=True)


@st.cache_data(ttl=300, show_spinner=False)
def get_all_iqc_lots() -> pd.DataFrame:
    ws = _get_readonly_ws("iqc_lots")
    if ws is None:
        return pd.DataFrame()

    records = _values_to_records(_retry_gspread(ws.get_all_values))
    if not records:
        return pd.DataFrame()

    for r in records:
        norm_c, norm_n = normalize_test_info(r.get("test_code", ""), r.get("test_full_name", ""))
        r["test_code"] = norm_c
        r["test_full_name"] = norm_n or norm_c

    df = pd.DataFrame(records)
    for col in (
        "id", "instrument_name", "test_code", "test_full_name", "unit", "level_no",
        "level_name", "lot_no", "start_date", "cutoff_date", "lot_status",
        "mean_val", "sd_val", "cv_pct", "n_points", "sd_segments"
    ):
        if col not in df.columns:
            df[col] = ""

    for c in ("id", "level_no", "mean_val", "sd_val", "cv_pct", "n_points"):
        df[c] = pd.to_numeric(df[c], errors="coerce")

    df["id"] = df["id"].fillna(0).astype(int)
    df["level_no"] = df["level_no"].fillna(1).astype(int)
    df["sd_segments"] = df["sd_segments"].fillna("").astype(str)
    return df.sort_values(
        by=["instrument_name", "test_code", "level_no", "id"],
        ascending=[True, True, True, False],
    ).reset_index(drop=True)


@st.cache_data(ttl=300, show_spinner=False)
def get_all_tea_standards() -> pd.DataFrame:
    ws = _get_readonly_ws("tea_standards")
    if ws is None:
        return pd.DataFrame()

    records = _values_to_records(_retry_gspread(ws.get_all_values))
    if not records:
        return pd.DataFrame()

    for r in records:
        r["instrument_name"] = str(r.get("instrument_name", "") or "").strip()
        norm_c, norm_n = normalize_test_info(r.get("test_code", ""), r.get("test_full_name", ""))
        r["test_code"] = norm_c
        r["test_full_name"] = norm_n or norm_c
        r["is_default"] = str(r.get("is_default", "")).strip().upper() in ("TRUE", "1", "YES")

    df = pd.DataFrame(records)
    if "tea_pct" in df.columns:
        df["tea_pct"] = pd.to_numeric(df["tea_pct"], errors="coerce")
    return df.sort_values(
        by=["instrument_name", "test_code", "is_default", "tea_source"],
        ascending=[True, True, False, True],
    ).reset_index(drop=True)


# ==============================================================================
# MEASUREMENT UNCERTAINTY SUMMARY STORAGE (mu_summary trên file Google Sheets mới)
# ==============================================================================
def save_mu_summary_records(
    instrument_name: str,
    test_code: str,
    level_records: List[Dict[str, Any]],
    review_year: str = "2026",
):
    ws = _get_writable_ws("mu_summary", tuple(MU_SUMMARY_HEADERS))
    all_vals = _ensure_ws_headers(ws, MU_SUMMARY_HEADERS)
    norm_code, norm_name = normalize_test_info(test_code, "")
    yr_clean = str(review_year).strip()

    if len(all_vals) > 1:
        headers = all_vals[0]
        yr_idx = headers.index("review_year") if "review_year" in headers else 1
        inst_idx = headers.index("instrument_name") if "instrument_name" in headers else 2
        test_idx = headers.index("test_code") if "test_code" in headers else 3

        rows_to_del = []
        for i in range(len(all_vals) - 1, 0, -1):
            row_i = all_vals[i]
            r_yr = str(row_i[yr_idx]).strip() if yr_idx < len(row_i) else ""
            r_inst = str(row_i[inst_idx]).strip().lower() if inst_idx < len(row_i) else ""
            r_test, _ = normalize_test_info(row_i[test_idx] if test_idx < len(row_i) else "", "")
            if (
                r_yr == yr_clean
                and r_inst == instrument_name.strip().lower()
                and r_test.upper() == norm_code.upper()
            ):
                rows_to_del.append(i + 1)

        if rows_to_del:
            min_r, max_r = min(rows_to_del), max(rows_to_del)
            if max_r - min_r + 1 == len(rows_to_del):
                _retry_gspread(ws.delete_rows, min_r, max_r)
            else:
                for r_idx in rows_to_del:
                    _retry_gspread(ws.delete_rows, r_idx)

    after_vals = _ensure_ws_headers(ws, MU_SUMMARY_HEADERS)
    existing = _values_to_records(after_vals)
    next_id = max([int(r["id"]) for r in existing if str(r.get("id", "")).isdigit()], default=0)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rows_to_add = []
    for rec in level_records:
        next_id += 1
        rows_to_add.append([
            next_id,
            yr_clean,
            rec.get("instrument_name", instrument_name),
            norm_code,
            rec.get("test_full_name", norm_name or norm_code),
            rec.get("unit", ""),
            int(rec.get("level_no", 1) or 1),
            rec.get("level_name", "Level 1 (LOW)"),
            rec.get("mu_method", ""),
            rec.get("selected_lots", ""),
            rec.get("selected_eqa", ""),
            float(rec.get("uprec_pct", 0.0) or 0.0),
            float(rec.get("rms_bias_pct", 0.0) or 0.0),
            float(rec.get("uref_rms_pct", 0.0) or 0.0),
            float(rec.get("ubias_pct", 0.0) or 0.0),
            float(rec.get("uc_pct", 0.0) or 0.0),
            round(float(rec.get("ue_pct", 0.0) or 0.0), 2),
            rec.get("tea_source", ""),
            round(float(rec.get("tea_pct", 0.0) or 0.0), 2),
            rec.get("eval_status", ""),
            rec.get("notes", ""),
            now_str,
        ])

    if rows_to_add:
        _ensure_ws_capacity(ws, len(existing) + len(rows_to_add) + 10)
        _retry_gspread(ws.append_rows, rows_to_add)
    clear_db_cache()


@st.cache_data(ttl=300, show_spinner=False)
def get_all_mu_summaries() -> pd.DataFrame:
    ws = _get_writable_ws("mu_summary", tuple(MU_SUMMARY_HEADERS))
    all_vals = _ensure_ws_headers(ws, MU_SUMMARY_HEADERS)
    records = _values_to_records(all_vals)
    if not records:
        return pd.DataFrame(columns=MU_SUMMARY_HEADERS)

    for r in records:
        norm_c, norm_n = normalize_test_info(r.get("test_code", ""), r.get("test_full_name", ""))
        r["test_code"] = norm_c
        r["test_full_name"] = norm_n or norm_c

    df = pd.DataFrame(records)
    for col in MU_SUMMARY_HEADERS:
        if col not in df.columns:
            df[col] = ""
    for c in ("level_no", "uprec_pct", "rms_bias_pct", "uref_rms_pct", "ubias_pct", "uc_pct", "ue_pct", "tea_pct"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    return df[MU_SUMMARY_HEADERS].sort_values(
        by=["review_year", "instrument_name", "test_code", "level_no"],
        ascending=[False, True, True, True],
    ).reset_index(drop=True)


def delete_mu_summary_by_test(
    test_code: str,
    instrument_name: Optional[str] = None,
    review_year: Optional[str] = None,
):
    ws = _get_writable_ws("mu_summary", tuple(MU_SUMMARY_HEADERS))
    all_vals = _retry_gspread(ws.get_all_values)
    norm_code, _ = normalize_test_info(test_code, "")
    target_yr = str(review_year).strip() if review_year else None

    if len(all_vals) > 1:
        headers = all_vals[0]
        yr_idx = headers.index("review_year") if "review_year" in headers else 1
        inst_idx = headers.index("instrument_name") if "instrument_name" in headers else 2
        test_idx = headers.index("test_code") if "test_code" in headers else 3

        for i in range(len(all_vals) - 1, 0, -1):
            row_i = all_vals[i]
            r_test, _ = normalize_test_info(row_i[test_idx] if test_idx < len(row_i) else "", "")
            match_test = r_test.upper() == norm_code.upper()
            match_inst = (
                True
                if not instrument_name
                else str(row_i[inst_idx]).strip().lower() == instrument_name.strip().lower()
            )
            match_yr = True if not target_yr else str(row_i[yr_idx]).strip() == target_yr
            if match_test and match_inst and match_yr:
                _retry_gspread(ws.delete_rows, i + 1)
    clear_db_cache()
