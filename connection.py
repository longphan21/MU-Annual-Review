import streamlit as st
import gspread

# File Google Sheets nguồn của app Sigma (chỉ đọc dữ liệu EQA, IQC, TEa)
DEFAULT_SIGMA_SHEET_URL = "https://docs.google.com/spreadsheets/d/1GJ-uOc8nrUrEK42PQwJhoFc1xWQmH19fbkCgIwHIUxI/edit?gid=0#gid=0"

# File Google Sheets riêng để lưu kết quả MU & Đánh giá định kỳ năm (đọc/ghi)
DEFAULT_MU_SHEET_URL = "https://docs.google.com/spreadsheets/d/1JCteQwMwMzz0GnhnVxoxOqoxQ8c6jiUgw6vtxdr3W10/edit?usp=drive_link"


@st.cache_resource(show_spinner=False)
def get_gsheet_client():
    """Xác thực: Ưu tiên Streamlit Cloud Secrets, fallback về credentials.json ở Local."""
    if hasattr(st, "secrets") and "gcp_service_account" in st.secrets:
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
        return gspread.service_account_from_dict(creds_dict)
    return gspread.service_account(filename="credentials.json")


@st.cache_resource(show_spinner=False)
def get_sigma_spreadsheet():
    """Mở file Google Sheets của app Sigma (chỉ đọc dữ liệu gốc)."""
    client = get_gsheet_client()
    sheet_url = (
        st.secrets.get("SIGMA_SHEET_URL", DEFAULT_SIGMA_SHEET_URL)
        if hasattr(st, "secrets")
        else DEFAULT_SIGMA_SHEET_URL
    )
    return client.open_by_url(sheet_url)


@st.cache_resource(show_spinner=False)
def get_mu_spreadsheet():
    """Mở file Google Sheets mới để lưu kết quả MU và Đánh giá định kỳ."""
    client = get_gsheet_client()
    sheet_url = (
        st.secrets.get("MU_SHEET_URL", DEFAULT_MU_SHEET_URL)
        if hasattr(st, "secrets")
        else DEFAULT_MU_SHEET_URL
    )
    return client.open_by_url(sheet_url)
