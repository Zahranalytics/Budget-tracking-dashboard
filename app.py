"""
Project Cost Dashboard
======================
Streamlit app that loads an Excel file, cleans messy column names,
displays a dashboard, and lets users add new entries.

Confirmed column mapping from your file:
  Emp.ID      -> emp_id
  Emp Name    -> emp_name
  Date        -> date
  Month       -> month
  Year        -> year
  Project     -> project
  Cost Head   -> cost_head
  Cost        -> cost
  Remarks     -> remarks

Usage:
    streamlit run app.py
"""

import streamlit as st
import pandas as pd
import os
import sqlite3
from datetime import date, datetime
from pathlib import Path

BASE_DIR = Path(__file__).parent
DB_FILE = BASE_DIR / "budget_tracking.db"
# ─────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Project Cost Dashboard",
    page_icon="📊",
    layout="wide",
)

# ─────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────
MONTH_ORDER = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

REQUIRED_COLS = ["emp_id", "emp_name", "date", "month", "year",
                 "project", "cost_head", "cost", "remarks"]

# ─────────────────────────────────────────────────────────────
# HELPER: CLEAN COLUMN NAMES
# Handles the exact messy names in your file:
#   'Emp.ID' -> 'emp_id'   |   'Emp Name' -> 'emp_name'
#   'Cost Head' -> 'cost_head'   |   'Remarks' -> 'remarks'  etc.
# ─────────────────────────────────────────────────────────────
def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    new_cols = []
    for col in df.columns:
        c = str(col).strip()     # strip surrounding spaces
        c = c.lower()             # lowercase
        c = c.replace(".", "_")  # 'Emp.ID' -> 'emp_id'
        c = c.replace(" ", "_")  # 'Emp Name' -> 'emp_name'
        c = c.replace("-", "_")  # handle any hyphens
        while "__" in c:
            c = c.replace("__", "_")   # collapse double underscores
        c = c.strip("_")
        new_cols.append(c)
    df.columns = new_cols
    return df

# ─────────────────────────────────────────────────────────────
# HELPER: LOAD DATA
# ─────────────────────────────────────────────────────────────
def load_data(filepath: str) -> pd.DataFrame:
    """Load Excel, clean columns, coerce types."""
    # Normalize path: strips surrounding quotes and fixes Windows backslashes
    filepath = os.path.normpath(filepath.strip().strip(chr(34)).strip(chr(39)))
    if not os.path.exists(filepath):
        st.error(f"File not found: {filepath}")
        return pd.DataFrame(columns=REQUIRED_COLS)

    try:
        df = pd.read_excel(filepath)
    except Exception as e:
        st.error(f"Could not read file: {e}")
        return pd.DataFrame(columns=REQUIRED_COLS)

    df = clean_columns(df)

    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"], errors="coerce")
    if "year" in df.columns:
        df["year"] = pd.to_numeric(df["year"], errors="coerce")
    if "cost" in df.columns:
        df["cost"] = pd.to_numeric(df["cost"], errors="coerce").fillna(0)

    for col in ["emp_id", "emp_name", "month", "project", "cost_head", "remarks"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().replace("nan", "")

    # Ensure remarks column always exists
    if "remarks" not in df.columns:
        df["remarks"] = ""

    return df

# ─────────────────────────────────────────────────────────────
# HELPER: SAVE DATA
# ─────────────────────────────────────────────────────────────
def save_data(df: pd.DataFrame, filepath: str) -> bool:
    try:
        df.to_excel(filepath, index=False)
        return True
    except Exception as e:
        st.error(f"Could not save file: {e}")
        return False
def init_db():
    conn = sqlite3.connect(DB_FILE)

    conn.execute("""
    CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        emp_id TEXT,
        emp_name TEXT,
        date TEXT,
        month TEXT,
        year INTEGER,
        project TEXT,
        cost_head TEXT,
        cost REAL,
        remarks TEXT
    )
    """)

    conn.commit()
    conn.close()


def load_from_db():
    conn = sqlite3.connect(DB_FILE)

    try:
        df = pd.read_sql_query(
            "SELECT emp_id, emp_name, date, month, year, project, cost_head, cost, remarks FROM expenses",
            conn
        )

        if not df.empty:
            df["date"] = pd.to_datetime(df["date"], errors="coerce")

        return df

    except Exception:
        return pd.DataFrame(columns=REQUIRED_COLS)

    finally:
        conn.close()


def insert_row(row):
    conn = sqlite3.connect(DB_FILE)

    conn.execute("""
    INSERT INTO expenses
    (emp_id, emp_name, date, month, year,
     project, cost_head, cost, remarks)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        row["emp_id"],
        row["emp_name"],
        str(row["date"]),
        row["month"],
        row["year"],
        row["project"],
        row["cost_head"],
        row["cost"],
        row["remarks"]
    ))

    conn.commit()
    conn.close()


init_db()
# ─────────────────────────────────────────────────────────────
# SESSION STATE
# ─────────────────────────────────────────────────────────────
# ── Auto-load: set your Excel file path here ──────────────────
# No need to paste path in sidebar every time - it loads automatically
if "df" not in st.session_state:
    st.session_state.df = load_from_db()
# ─────────────────────────────────────────────────────────────
# SIDEBAR: FILE PATH + FILTERS
# ─────────────────────────────────────────────────────────────
with st.sidebar:

    st.markdown("## 📁 Upload Budget File")

    uploaded_file = st.file_uploader(
        "Choose Excel File",
        type=["xlsx", "xls"]
    )

    if uploaded_file is not None:

        df = pd.read_excel(uploaded_file)

        df = clean_columns(df)

        conn = sqlite3.connect(DB_FILE)

        df.to_sql(
            "expenses",
            conn,
            if_exists="replace",
            index=False
        )

        conn.close()

        st.session_state.df = load_from_db()

        st.success(f"Imported {len(df)} rows into database!")

    st.markdown("---")

    df_loaded = st.session_state.df
    if not df_loaded.empty:
        st.markdown("### 🔍 Filters")

        # Year filter
        years = sorted(df_loaded["year"].dropna().unique().tolist()) \
                if "year" in df_loaded.columns else []
        sel_years = st.multiselect(
            "📅 Year",
            options=[int(y) for y in years],
            default=[int(y) for y in years],
        )

        # Month filter
        months_in_data = [m for m in MONTH_ORDER if m in df_loaded["month"].unique()] \
                         if "month" in df_loaded.columns else []
        sel_months = st.multiselect(
            "🗓️ Month",
            options=months_in_data,
            default=months_in_data,
        )

        # Project filter — strip whitespace to de-dupe 'Mavilon ' vs 'Mavilon'
        projects = sorted(set(
            p.strip() for p in df_loaded["project"].dropna().unique()
            if p.strip() and p.strip().lower() != "nan"
        )) if "project" in df_loaded.columns else []
        sel_projects = st.multiselect(
            "📁 Project",
            options=projects,
            default=projects,
        )

        # Employee filter
        emp_names = sorted(df_loaded["emp_name"].dropna().unique().tolist()) \
                    if "emp_name" in df_loaded.columns else []
        emp_names = [e for e in emp_names if e and e.lower() != "nan"]
        sel_emps = st.multiselect(
            "👤 Employee",
            options=emp_names,
            default=emp_names,
        )
    else:
        sel_years, sel_months, sel_projects, sel_emps = [], [], [], []

    st.markdown("---")
    st.caption("Upload an Excel file to load the dashboard.")

# ─────────────────────────────────────────────────────────────
# MAIN HEADER
# ─────────────────────────────────────────────────────────────
st.title("📊 Project Cost Dashboard")
st.caption("Auto column cleaning · Live data entry · Instant dashboard refresh")
if st.session_state.df.empty:
    st.info("👈 Upload an Excel file from the sidebar to begin.")
    st.stop()
# ─────────────────────────────────────────────────────────────
# APPLY FILTERS
# ─────────────────────────────────────────────────────────────
df = st.session_state.df.copy()

# Normalise project column for filtering (handle trailing spaces in source)
if "project" in df.columns:
    df["project"] = df["project"].str.strip()

if not df.empty:
    if sel_years    and "year"     in df.columns: df = df[df["year"].isin(sel_years)]
    if sel_months   and "month"    in df.columns: df = df[df["month"].isin(sel_months)]
    if sel_projects and "project"  in df.columns: df = df[df["project"].isin(sel_projects)]
    if sel_emps     and "emp_name" in df.columns: df = df[df["emp_name"].isin(sel_emps)]

# ─────────────────────────────────────────────────────────────
# KEY METRICS
# ─────────────────────────────────────────────────────────────
st.markdown("### 📈 Key Metrics")
m1, m2, m3, m4 = st.columns(4)
m1.metric("📋 Total Rows",      f"{len(df):,}")
m2.metric("💰 Total Cost",      f"₹{df['cost'].sum():,.0f}"       if "cost"     in df.columns else "—")
m3.metric("📁 Total Projects",  str(df["project"].nunique())       if "project"  in df.columns else "—")
m4.metric("👥 Employees",       str(df["emp_name"].nunique())      if "emp_name" in df.columns else "—")

st.divider()

# ─────────────────────────────────────────────────────────────
# CHARTS
# ─────────────────────────────────────────────────────────────
if df.empty:
    st.warning("No data matches the selected filters.")
else:
    col_bar, col_line = st.columns(2)

    # Bar chart: cost by project
    with col_bar:
        st.markdown("**Cost by Project**")
        if "project" in df.columns and "cost" in df.columns:
            df_proj = (df.groupby("project", as_index=False)["cost"]
                         .sum().sort_values("cost", ascending=False))
            st.bar_chart(df_proj.set_index("project")["cost"])

    # Line chart: cost over month (ordered Jan→Dec)
    with col_line:
        st.markdown("**Cost Over Month**")
        if "month" in df.columns and "cost" in df.columns:
            df_mon = df[df["month"].isin(MONTH_ORDER)].copy()
            df_mon["month_num"] = df_mon["month"].apply(
                lambda m: MONTH_ORDER.index(m) + 1)
            df_mon = (df_mon.groupby(["month_num", "month"], as_index=False)["cost"]
                            .sum().sort_values("month_num"))
            st.line_chart(df_mon.set_index("month")["cost"])

    # Second row: cost by cost head + top 10 employees
    col_pie, col_emp = st.columns(2)

    with col_pie:
        st.markdown("**Cost by Cost Head**")
        if "cost_head" in df.columns and "cost" in df.columns:
            df_head = (df[df["cost_head"].str.lower() != "nan"]
                         .groupby("cost_head", as_index=False)["cost"]
                         .sum().sort_values("cost", ascending=False))
            st.bar_chart(df_head.set_index("cost_head")["cost"])

    with col_emp:
        st.markdown("**Top 10 Employees by Cost**")
        if "emp_name" in df.columns and "cost" in df.columns:
            df_emp = (df.groupby("emp_name", as_index=False)["cost"]
                        .sum().sort_values("cost", ascending=False).head(10))
            st.bar_chart(df_emp.set_index("emp_name")["cost"])

st.divider()

# ─────────────────────────────────────────────────────────────
# DATA TABLE
# ─────────────────────────────────────────────────────────────
st.markdown("### 📋 Filtered Data Table")
if not df.empty:
    df_display = df.copy()
    if "date" in df_display.columns:
        df_display["date"] = (pd.to_datetime(df_display["date"], errors="coerce")
                                .dt.strftime("%d %b %Y"))
    # Show clean column order
    show_cols = [c for c in REQUIRED_COLS if c in df_display.columns]
    st.dataframe(df_display[show_cols], use_container_width=True, height=300)

    # CSV download
    import io
    buf = io.StringIO()
    df_display[show_cols].to_csv(buf, index=False)
    st.download_button(
        "⬇️ Download filtered data as CSV",
        data=buf.getvalue(),
        file_name=f"filtered_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
        mime="text/csv",
    )
else:
    st.info("No records to display.")

st.divider()

# ─────────────────────────────────────────────────────────────
# DATA ENTRY FORM
# ─────────────────────────────────────────────────────────────
st.markdown("### ➕ Add New Entry")
df_full = st.session_state.df

# Dropdown options derived from existing data
existing_projects = sorted(set(
    p.strip() for p in df_full["project"].dropna().unique()
    if p.strip() and p.strip().lower() != "nan"
)) if "project" in df_full.columns else []

existing_costheads = sorted(set(
    c.strip() for c in df_full["cost_head"].dropna().unique()
    if c.strip() and c.strip().lower() != "nan"
)) if "cost_head" in df_full.columns else []

with st.form("add_entry_form", clear_on_submit=True):
    r1 = st.columns(3)
    with r1[0]: f_emp_id   = st.text_input("Emp ID *",   placeholder="e.g. DA074")
    with r1[1]: f_emp_name = st.text_input("Emp Name *", placeholder="e.g. Ravi Kumar")
    with r1[2]: f_date     = st.date_input("Date *", value=date.today())

    r2 = st.columns(3)
    with r2[0]:
        f_month = st.selectbox("Month *", MONTH_ORDER,
                               index=MONTH_ORDER.index(datetime.now().strftime("%b")))
    with r2[1]:
        f_year  = st.number_input("Year *", min_value=2000, max_value=2099,
                                  value=datetime.now().year, step=1)
    with r2[2]:
        f_cost  = st.number_input("Cost *", min_value=0.0, step=1.0, format="%.2f")

    r3 = st.columns(2)
    with r3[0]:
        proj_opts = existing_projects + ["-- Type new project --"]
        proj_sel  = st.selectbox("Project *", proj_opts)
        f_project = st.text_input("New project name") \
                    if proj_sel == "-- Type new project --" else proj_sel
    with r3[1]:
        head_opts  = existing_costheads + ["-- Type new cost head --"]
        head_sel   = st.selectbox("Cost Head *", head_opts)
        f_cost_head = st.text_input("New cost head name") \
                      if head_sel == "-- Type new cost head --" else head_sel

    f_remarks = st.text_input("Remarks (optional)", placeholder="Any notes…")

    submitted = st.form_submit_button("💾 Save Entry", type="primary", use_container_width=True)

    if submitted:
        errors = []
        if not f_emp_id.strip():    errors.append("Emp ID is required.")
        if not f_emp_name.strip():  errors.append("Emp Name is required.")
        if not f_project.strip():   errors.append("Project is required.")
        if not f_cost_head.strip(): errors.append("Cost Head is required.")

        if errors:
            for err in errors: st.error(err)
        else:
            new_row = {
                "emp_id":    f_emp_id.strip(),
                "emp_name":  f_emp_name.strip(),
                "date":      pd.Timestamp(f_date),
                "month":     f_month,
                "year":      int(f_year),
                "project":   f_project.strip(),
                "cost_head": f_cost_head.strip(),
                "cost":      float(f_cost),
                "remarks":   f_remarks.strip(),
            }

            insert_row(new_row)

            st.session_state.df = load_from_db()

            st.success(
                f"✅ Saved entry for {f_emp_name.strip()} — ₹{f_cost:,.0f}"
            )

            st.rerun()

st.divider()

# ─────────────────────────────────────────────────────────────
# DEBUG SECTION
# ─────────────────────────────────────────────────────────────
with st.expander("🛠️ Debug Info", expanded=False):
    raw = st.session_state.df
    st.markdown(f"**Shape:** `{raw.shape[0]:,} rows × {raw.shape[1]} columns`")
    st.markdown(f"**Cleaned columns:** `{list(raw.columns)}`")
    st.markdown("**df.head(5):**")
    st.dataframe(raw.head(5), use_container_width=True)
    st.markdown(f"**Database:** `{DB_FILE}`")
st.caption("Project Cost Dashboard  •  Streamlit + pandas  •  Auto column cleaning")
