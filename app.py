import hashlib
import hmac
import os
import re
import secrets
import sqlite3
from contextlib import contextmanager
from datetime import date

import openpyxl
import pandas as pd
import streamlit as st

EXCEL_FILE = "MEPA_Standardized_Register_Template.xlsx"
AUTH_DB = os.getenv("MEPA_AUTH_DB", "mepa_accounts.sqlite3")
PASSWORD_ITERATIONS = 600_000
OWNER_COLUMN = 24
OWNER_HEADER = "Submitted By"

@contextmanager
def account_database():
    connection = sqlite3.connect(AUTH_DB, timeout=30)
    try:
        yield connection
        connection.commit()
    finally:
        connection.close()


def password_digest(password: str, salt: bytes) -> bytes:
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt, PASSWORD_ITERATIONS
    )


def initialize_accounts() -> str | None:
    with account_database() as db:
        db.execute(
            """
            CREATE TABLE IF NOT EXISTS accounts (
                username TEXT PRIMARY KEY COLLATE NOCASE,
                password_salt BLOB NOT NULL,
                password_hash BLOB NOT NULL,
                role TEXT NOT NULL CHECK (role IN ('admin', 'user')),
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        db.execute("BEGIN IMMEDIATE")
        account_count = db.execute("SELECT COUNT(*) FROM accounts").fetchone()[0]
        if account_count:
            return None

        username = os.getenv("MEPA_ADMIN_USERNAME", "admin").strip()
        password = os.getenv("MEPA_ADMIN_PASSWORD", "blessingsmulimA1234..")
        if not username or not password:
            return (
                "No accounts exist yet. Set the MEPA_ADMIN_USERNAME and "
                "MEPA_ADMIN_PASSWORD environment variables, then restart the app "
                "to create the initial administrator."
            )
        if not re.fullmatch(r"[A-Za-z0-9._-]{3,32}", username):
            return "MEPA_ADMIN_USERNAME must be 3–32 letters, numbers, dots, underscores, or hyphens."
        if len(password) < 12:
            return "MEPA_ADMIN_PASSWORD must be at least 12 characters long."

        salt = secrets.token_bytes(16)
        db.execute(
            """
            INSERT INTO accounts (username, password_salt, password_hash, role)
            VALUES (?, ?, ?, 'admin')
            """,
            (username, salt, password_digest(password, salt)),
        )
    return None


def authenticate(username: str, password: str) -> dict | None:
    with account_database() as db:
        account = db.execute(
            """
            SELECT username, password_salt, password_hash, role
            FROM accounts
            WHERE username = ? COLLATE NOCASE
            """,
            (username.strip(),),
        ).fetchone()

    salt = account[1] if account else bytes(16)
    expected_hash = account[2] if account else bytes(32)
    password_matches = hmac.compare_digest(password_digest(password, salt), expected_hash)
    if not account or not password_matches:
        return None
    return {"username": account[0], "role": account[3]}


def create_account(username: str, password: str) -> None:
    salt = secrets.token_bytes(16)
    with account_database() as db:
        db.execute(
            """
            INSERT INTO accounts (username, password_salt, password_hash, role)
            VALUES (?, ?, ?, 'user')
            """,
            (username, salt, password_digest(password, salt)),
        )


def list_accounts() -> pd.DataFrame:
    with account_database() as db:
        return pd.read_sql_query(
            "SELECT username, role, created_at AS 'Created At' FROM accounts ORDER BY username",
            db,
        )


def load_lists_and_directories():
    lists_df = pd.read_excel(EXCEL_FILE, sheet_name="Lists")
    dir_df = pd.read_excel(EXCEL_FILE, sheet_name="Directories", skiprows=1)

    doc_types = lists_df["Document_Type"].dropna().tolist()
    sectors = lists_df["Sector"].dropna().tolist()
    districts = lists_df["District"].dropna().tolist()
    officers = lists_df["Officer"].dropna().tolist()
    statuses = lists_df["Review_Status"].dropna().tolist()

    prop_lookup = {}
    for _, row in dir_df.iloc[:, 0:4].dropna(subset=[dir_df.columns[0]]).iterrows():
        name = str(row.iloc[0]).strip()
        prop_lookup[name] = {
            "email": "" if pd.isna(row.iloc[2]) else str(row.iloc[2]).strip(),
            "phone": "" if pd.isna(row.iloc[3]) else str(row.iloc[3]).strip(),
        }

    cons_lookup = {}
    for _, row in dir_df.iloc[:, 5:9].dropna(subset=[dir_df.columns[5]]).iterrows():
        name = str(row.iloc[0]).strip()
        cons_lookup[name] = {
            "email": "" if pd.isna(row.iloc[2]) else str(row.iloc[2]).strip(),
            "phone": "" if pd.isna(row.iloc[3]) else str(row.iloc[3]).strip(),
        }

    return doc_types, sectors, districts, officers, statuses, prop_lookup, cons_lookup


def append_to_register(record: dict, username: str) -> int:
    with account_database() as db:
        db.execute("BEGIN IMMEDIATE")
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Register"]

        owner_header = ws.cell(row=5, column=OWNER_COLUMN)
        if owner_header.value in (None, ""):
            owner_header.value = OWNER_HEADER
        elif owner_header.value != OWNER_HEADER:
            raise ValueError(
                f"Register column {OWNER_COLUMN} is already in use; "
                f"cannot safely store account attribution."
            )

        target_row = 6
        while ws.cell(row=target_row, column=2).value not in (None, ""):
            target_row += 1

        ws.cell(row=target_row, column=2, value=record["project_name"])
        ws.cell(row=target_row, column=3, value=record["doc_type"])
        ws.cell(row=target_row, column=4, value=record["proponent_name"])
        ws.cell(row=target_row, column=7, value=record["consultant_name"])
        ws.cell(row=target_row, column=10, value=record["sector"])
        ws.cell(row=target_row, column=11, value=record["district"])
        ws.cell(row=target_row, column=12, value=record["extra_districts"])
        ws.cell(row=target_row, column=13, value=record["date_received"])
        ws.cell(row=target_row, column=14, value=record["officer"])
        ws.cell(row=target_row, column=17, value=record["status"])
        ws.cell(row=target_row, column=21, value=record["remarks"])
        ws.cell(row=target_row, column=OWNER_COLUMN, value=username)

        wb.save(EXCEL_FILE)
    return target_row


def load_register():
    register = pd.read_excel(EXCEL_FILE, sheet_name="Register", skiprows=4)
    if OWNER_HEADER not in register.columns:
        register[OWNER_HEADER] = None
    register = register[register["Project Name *"].notna()].copy()
    return register


def render_intake(doc_types, sectors, districts, officers, statuses, prop_lookup, cons_lookup, username):
    st.subheader("Project & Proponent Details")

    prop_options = ["-- Select Existing --", "-- Add New Proponent --"] + sorted(prop_lookup.keys())
    selected_prop = st.selectbox("Proponent Name *", prop_options)

    if selected_prop == "-- Add New Proponent --":
        proponent_name = st.text_input("Enter New Proponent Name *")
        st.caption("Contact details can be added later to the Directories tab.")
    elif selected_prop != "-- Select Existing --":
        proponent_name = selected_prop
        info = prop_lookup[selected_prop]
        st.info(
            f"Auto-filled Email: **{info['email'] or 'Not on file'}** | "
            f"Phone: **{info['phone'] or 'Not on file'}**"
        )
    else:
        proponent_name = ""

    cons_options = ["-- None / Not Applicable --", "-- Add New Consultant --"] + sorted(cons_lookup.keys())
    selected_cons = st.selectbox("Consultant Name (Optional)", cons_options)

    if selected_cons == "-- Add New Consultant --":
        consultant_name = st.text_input("Enter New Consultant Name")
    elif selected_cons != "-- None / Not Applicable --":
        consultant_name = selected_cons
        c_info = cons_lookup[selected_cons]
        st.info(
            f"Auto-filled Email: **{c_info['email'] or 'Not on file'}** | "
            f"Phone: **{c_info['phone'] or 'Not on file'}**"
        )
    else:
        consultant_name = ""

    with st.form("intake_form", clear_on_submit=True):
        project_name = st.text_input(
            "Project Name *", placeholder="e.g., ESIA for solar plant in Salima"
        )

        col1, col2 = st.columns(2)
        with col1:
            doc_type = st.selectbox("Document Type *", doc_types)
            sector = st.selectbox("Sector *", sectors)
            date_received = st.date_input("Date Received *", value=date.today())
        with col2:
            district = st.selectbox("Primary District *", districts)
            officer = st.selectbox("Responsible Officer *", officers)
            status = st.selectbox("Initial Status", statuses, index=0)

        extra_districts = st.text_input(
            "Extra Districts / Coverage Note (Optional)", placeholder="e.g., Dedza & Ntcheu"
        )
        remarks = st.text_area("Remarks / Notes (Optional)", height=70)
        submitted = st.form_submit_button(
            "Save Submission", type="primary", use_container_width=True
        )

        if submitted:
            if not project_name.strip() or not proponent_name.strip():
                st.error("Please fill in both **Project Name** and **Proponent Name** before saving.")
            else:
                row_num = append_to_register(
                    {
                        "project_name": project_name.strip(),
                        "doc_type": doc_type,
                        "proponent_name": proponent_name.strip(),
                        "consultant_name": consultant_name.strip(),
                        "sector": sector,
                        "district": district,
                        "extra_districts": extra_districts.strip(),
                        "date_received": date_received.strftime("%Y-%m-%d"),
                        "officer": officer,
                        "status": status,
                        "remarks": remarks.strip(),
                    },
                    username,
                )
                st.cache_data.clear()
                st.success(f"Saved successfully to row {row_num} in the Register!")


def render_admin_dashboard(register):
    st.subheader("Register Summary")
    st.caption("Summary includes all register entries, including historical records without account attribution.")

    total = len(register)
    pending = int(register["Review Status *"].astype(str).str.contains(
        "pending|review", case=False, na=False
    ).sum())
    submitted_by = register[OWNER_HEADER].fillna("Legacy / unattributed").replace("", "Legacy / unattributed")
    col1, col2, col3 = st.columns(3)
    col1.metric("Total submissions", total)
    col2.metric("Pending / under review", pending)
    col3.metric("Accounts", len(list_accounts()))

    status_counts = (
        register["Review Status *"].fillna("Unspecified").value_counts().rename_axis("Status").to_frame("Entries")
    )
    sector_counts = (
        register["Sector *"].fillna("Unspecified").value_counts().rename_axis("Sector").to_frame("Entries")
    )
    account_counts = submitted_by.value_counts().rename_axis("Account").to_frame("Entries")

    status_col, sector_col = st.columns(2)
    with status_col:
        st.markdown("**Entries by review status**")
        st.bar_chart(status_counts)
    with sector_col:
        st.markdown("**Entries by sector**")
        st.bar_chart(sector_counts)

    st.markdown("**Entries by account**")
    st.dataframe(account_counts, use_container_width=True)
    st.markdown("**Recent submissions**")
    recent_columns = [
        "Project Name *",
        "Document Type *",
        "Sector *",
        "Date Received *",
        "Review Status *",
        OWNER_HEADER,
    ]
    st.dataframe(
        register[recent_columns].tail(10).iloc[::-1],
        use_container_width=True,
        hide_index=True,
    )


def render_account_management():
    st.subheader("User Accounts")
    st.caption("Create one login for each staff member. Passwords are stored as salted hashes.")
    with st.form("create_account_form", clear_on_submit=True):
        username = st.text_input("Username")
        password = st.text_input("Temporary password", type="password")
        confirm_password = st.text_input("Confirm password", type="password")
        create = st.form_submit_button("Create user account", type="primary")

        if create:
            username = username.strip()
            if not re.fullmatch(r"[A-Za-z0-9._-]{3,32}", username):
                st.error("Use a username with 3–32 letters, numbers, dots, underscores, or hyphens.")
            elif len(password) < 12:
                st.error("Passwords must be at least 12 characters long.")
            elif password != confirm_password:
                st.error("The passwords do not match.")
            else:
                try:
                    create_account(username, password)
                except sqlite3.IntegrityError:
                    st.error("That username already exists.")
                else:
                    st.success(f"Created the account for {username}.")

    st.dataframe(list_accounts(), use_container_width=True, hide_index=True)


def render_login(setup_error):
    if setup_error:
        st.error(setup_error)
        st.code(
            '$env:MEPA_ADMIN_USERNAME = "admin"\n'
            '$env:MEPA_ADMIN_PASSWORD = "choose-a-unique-password-at-least-12-characters"\n'
            "streamlit run app.py",
            language="powershell",
        )
        return

    st.subheader("Sign in")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Sign in", type="primary")
    if submitted:
        account = authenticate(username, password)
        if account is None:
            st.error("Invalid username or password.")
        else:
            st.session_state["account"] = account
            st.rerun()


def run_app():
    st.set_page_config(page_title="MEPA Register Intake", layout="wide")
    st.title("MEPA Environmental & Social Assessment Register")
    st.caption(
        "Quick Intake Form — syncs directly with MEPA_Standardized_Register_Template.xlsx"
    )

    setup_error = initialize_accounts()
    account = st.session_state.get("account")

    if not account:
        render_login(setup_error)
        st.stop()

    with st.sidebar:
        st.write(f"Signed in as **{account['username']}** ({account['role']})")
        if st.button("Sign out"):
            st.session_state.pop("account", None)
            st.rerun()

    doc_types, sectors, districts, officers, statuses, prop_lookup, cons_lookup = (
        load_lists_and_directories()
    )
    register = load_register()

    if account["role"] == "admin":
        tab_intake, tab_entries, tab_dashboard, tab_accounts = st.tabs(
            ["New Submission", "All Entries", "Admin Dashboard", "User Accounts"]
        )
    else:
        tab_intake, tab_entries = st.tabs(["New Submission", "My Submissions"])

    with tab_intake:
        render_intake(
            doc_types,
            sectors,
            districts,
            officers,
            statuses,
            prop_lookup,
            cons_lookup,
            account["username"],
        )

    with tab_entries:
        visible_register = (
            register
            if account["role"] == "admin"
            else register[register[OWNER_HEADER].fillna("") == account["username"]]
        )
        if account["role"] != "admin":
            st.caption(
                "Only your own submissions are shown. Historical entries without an account owner are admin-only."
            )
        filter_officer = st.multiselect("Filter by Officer", officers)
        if filter_officer:
            visible_register = visible_register[
                visible_register["Responsible Officer *"].isin(filter_officer)
            ]
        cols_to_show = [
            "No.",
            "Project Name *",
            "Document Type *",
            "Proponent Name *",
            "Sector *",
            "Primary District *",
            "Date Received *",
            "Responsible Officer *",
            "Review Status *",
        ]
        st.dataframe(
            visible_register[cols_to_show],
            use_container_width=True,
            hide_index=True,
        )

    if account["role"] == "admin":
        with tab_dashboard:
            render_admin_dashboard(register)
        with tab_accounts:
            render_account_management()


if __name__ == "__main__":
    run_app()
