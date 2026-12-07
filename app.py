from ui_theme import init_theme, render_sidebar_menu
from database import init_database
from mu_calculator import render_mu_calculator_page
from annual_review import render_annual_review_page

init_theme(page_title="MU & Annual Review System")
init_database()

MENU_ITEMS = [
    ("1. Measurement Uncertainty", ":material/straighten:"),
    ("2. Annual Precision & Trueness", ":material/fact_check:"),
]

page = render_sidebar_menu(
    brand_title="🔬 LAB SYSTEM",
    brand_subtitle="MU & Annual Review Module",
    menu_items=MENU_ITEMS,
)

if page == "1. Measurement Uncertainty":
    render_mu_calculator_page()
elif page == "2. Annual Precision & Trueness":
    render_annual_review_page()
