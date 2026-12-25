"""SFCU expense ratio review — synthetic-data public demonstration only."""
import hashlib
import io
import tempfile
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from uuid import uuid4

import pandas as pd
import streamlit as st
from sfcu_expense_export import export_sfcu
from pdf_statement_reader import extract_pdf

st.set_page_config(page_title="SFCU | Expense Ratio Review", page_icon="📊", layout="wide")
st.title("SFCU · Expense Ratio Review")
st.caption("DEMO ONLY · Use synthetic data or fully de-identified files. Never upload real borrower information to this public app.")

COLUMNS = ["Date", "Description", "Amount", "Type", "Category"]
KINDS = ["Income", "Expense", "Excluded", "Review"]
REFUNDS = {"refund or return", "reimbursement", "reimbursements", "refund", "refunds"}
DEMO = [
    ("2026-09-02", "Payroll deposit", 3200, "Income", "Payroll"),
    ("2026-09-03", "Apartment rent", -1250, "Expense", "Housing"),
    ("2026-09-05", "Groceries", -245, "Expense", "Groceries"),
    ("2026-09-08", "Utility bill", -105, "Expense", "Utilities"),
    ("2026-09-11", "Transit pass", -85, "Expense", "Transportation"),
    ("2026-09-15", "Restaurant", -95, "Expense", "Dining"),
    ("2026-09-19", "Online purchase", -110, "Expense", "Shopping"),
    ("2026-09-20", "Returned purchase", 60, "Excluded", "Refund or return"),
    ("2026-09-25", "Student loan payment", -180, "Expense", "Debt payment"),
    ("2026-10-02", "Payroll deposit", 3200, "Income", "Payroll"),
    ("2026-10-03", "Apartment rent", -1250, "Expense", "Housing"),
    ("2026-10-05", "Groceries", -265, "Expense", "Groceries"),
    ("2026-10-08", "Utility bill", -110, "Expense", "Utilities"),
    ("2026-10-11", "Transit pass", -85, "Expense", "Transportation"),
    ("2026-10-15", "Restaurant", -125, "Expense", "Dining"),
    ("2026-10-19", "Online purchase", -90, "Expense", "Shopping"),
    ("2026-10-20", "Purchase reimbursement", 45, "Excluded", "Reimbursement"),
    ("2026-10-25", "Student loan payment", -180, "Expense", "Debt payment"),
    ("2026-11-02", "Payroll deposit", 3200, "Income", "Payroll"),
    ("2026-11-03", "Apartment rent", -1250, "Expense", "Housing"),
    ("2026-11-05", "Groceries", -250, "Expense", "Groceries"),
    ("2026-11-08", "Utility bill", -108, "Expense", "Utilities"),
    ("2026-11-11", "Transit pass", -85, "Expense", "Transportation"),
    ("2026-11-15", "Restaurant", -105, "Expense", "Dining"),
    ("2026-11-19", "Online purchase", -100, "Expense", "Shopping"),
    ("2026-11-20", "Returned purchase", 50, "Excluded", "Refund or return"),
    ("2026-11-25", "Student loan payment", -180, "Expense", "Debt payment"),
    ("2026-11-27", "Unidentified incoming transfer", 120, "Review", ""),
    ("2026-11-28", "Unidentified outgoing payment", -75, "Review", ""),
]


def new_filename(stem: str, extension: str) -> str:
    return f"{stem}_{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex[:8]}.{extension}"


def replace_case(frame: pd.DataFrame) -> None:
    st.session_state.transactions = frame.reset_index(drop=True)
    st.session_state.editor_version += 1
    st.session_state.pop("excel_bytes", None)
    st.session_state.pop("excel_filename", None)
    st.session_state.pop("excel_fingerprint", None)
    st.session_state.pop("csv_filename", None)
    st.session_state.pop("csv_fingerprint", None)
    st.session_state.pop("review_prompted_for", None)


def normalize(frame: pd.DataFrame) -> pd.DataFrame:
    data = frame[COLUMNS].copy()
    if data.empty:
        raise ValueError("Add at least one transaction.")
    if data[COLUMNS[:3]].isna().any().any():
        raise ValueError("Every transaction needs a date, description, and amount.")
    data["Date"] = pd.to_datetime(data["Date"], errors="raise")
    data["Amount"] = pd.to_numeric(data["Amount"], errors="raise")
    if not data["Amount"].map(lambda x: pd.notna(x) and abs(x) != float("inf")).all():
        raise ValueError("Amounts must be finite numbers.")
    data["Type"] = data["Type"].fillna("Review")
    data["Category"] = data["Category"].fillna("").astype(str)
    if not data["Type"].isin(KINDS).all():
        raise ValueError("Type must be Income, Expense, Excluded, or Review.")
    data["month"] = data["Date"].dt.strftime("%Y-%m")
    return data


def fingerprint(data: pd.DataFrame, months: list[str], applicant: str, note: str, template_bytes: bytes | None) -> str:
    canonical = data[COLUMNS].copy()
    canonical["Date"] = canonical["Date"].dt.strftime("%Y-%m-%d")
    content = canonical.to_csv(index=False).encode("utf-8")
    content += repr((sorted(months), applicant, note)).encode("utf-8")
    if template_bytes is not None:
        content += hashlib.sha256(template_bytes).digest()
    return hashlib.sha256(content).hexdigest()


if "transactions" not in st.session_state:
    st.session_state.transactions = pd.DataFrame(DEMO, columns=COLUMNS)
if "editor_version" not in st.session_state:
    st.session_state.editor_version = 0
if "review_notes" not in st.session_state:
    st.session_state.review_notes = {}


@st.dialog("Review uncertain transaction")
def review_dialog():
    """One transaction at a time; never assume whether a transfer is income."""
    data = st.session_state.transactions
    pending = data.index[data["Type"].eq("Review")].tolist()
    if not pending:
        st.success("No transactions marked Review.")
        if st.button("Close"):
            st.rerun()
        return
    idx = pending[0]
    r = data.loc[idx]
    st.write(f"**{r['Description']}** · {r['Date']} · ${float(r['Amount']):,.2f}")
    st.caption(f"{len(pending)} transaction(s) still need a decision. Verify against supporting documentation.")
    decision = st.selectbox("How should this transaction be treated?", [
        "Keep for review", "Income", "Expense", "Excluded"
    ])
    categories = {
        "Income": ["Payroll", "Benefits or pension", "Interest", "Other verified income"],
        "Expense": ["Housing", "Groceries", "Dining", "Utilities", "Transportation", "Insurance", "Medical", "Shopping", "Subscriptions", "Debt payment", "Other spending"],
        "Excluded": ["Transfer between own accounts", "Refund or return", "Reimbursement", "Duplicate", "Other excluded"],
    }
    category = st.selectbox("Reason / category", categories.get(decision, ["Unresolved"]))
    note = st.text_input("Reviewer note (recommended)", placeholder="Why was this classification selected?")
    amount = float(r["Amount"])
    valid = not ((decision == "Income" and amount <= 0) or (decision == "Expense" and amount >= 0)
                 or (decision == "Excluded" and category in ("Refund or return", "Reimbursement") and amount <= 0))
    if not valid:
        st.error("The selected classification conflicts with the transaction's amount sign.")
    if st.button("Save decision and continue", type="primary", disabled=not valid):
        if decision != "Keep for review":
            st.session_state.transactions.at[idx, "Type"] = decision
            st.session_state.transactions.at[idx, "Category"] = category
            st.session_state.review_notes[str(idx)] = note
            st.session_state.editor_version += 1
            for key in ("excel_bytes", "excel_filename", "excel_fingerprint"):
                st.session_state.pop(key, None)
        st.session_state.review_prompted_for = None
        st.rerun()
    if st.button("Review later"):
        st.rerun()


with st.sidebar:
    st.header("Case setup")
    applicant = st.text_input("Applicant label", "Demo Applicant")
    note = st.text_input("Note number", "DEMO-001")
    st.info("Public demo: do not enter identifying names, account numbers, or actual borrower records.")
    if st.button("Reset synthetic sample"):
        st.session_state.pop("pdf_diagnostics", None)
        st.session_state.pop("pdf_needs_verification", None)
        replace_case(pd.DataFrame(DEMO, columns=COLUMNS))
        st.rerun()

    st.divider()
    st.subheader("PDF statements (experimental)")
    st.caption("Text-based PDFs only. The reader deliberately skips ambiguous amounts rather than guessing.")
    pdfs = st.file_uploader("Upload synthetic or de-identified PDFs", type=["pdf"], accept_multiple_files=True, key="pdf_upload")
    year = st.number_input("Year for dates without a year", min_value=2000, max_value=2100, value=2026)
    if pdfs and st.button("Extract PDF transactions"):
        try:
            if len(pdfs)>6: raise ValueError("Upload at most six PDFs per batch.")
            frames=[]; diagnostics=[]
            for file in pdfs:
                if len(file.getvalue())>8_000_000: raise ValueError("Each PDF must be under 8 MB.")
                frame, info = extract_pdf(file.getvalue(), file.name, int(year))
                frames.append(frame); diagnostics.append(info)
            combined = pd.concat(frames, ignore_index=True)
            if combined.empty: raise ValueError("No unambiguous transactions were extracted. Try a supported text-based PDF or use CSV.")
            st.session_state.pdf_diagnostics=diagnostics
            st.session_state.pdf_needs_verification=True
            st.session_state.pdf_verified=False
            replace_case(combined)
            st.rerun()
        except Exception as exc:
            st.error(f"PDF extraction failed: {exc}")

    uploaded = st.file_uploader(
        "Optional de-identified transactions CSV",
        type=["csv"],
        help="Columns: Date, Description, Amount, Type, Category. Negative amounts represent expenses.",
    )
    if uploaded is not None and st.button("Load CSV"):
        try:
            incoming = pd.read_csv(io.BytesIO(uploaded.getvalue()))
            missing = set(COLUMNS) - set(incoming.columns)
            if missing:
                raise ValueError("Missing required columns: " + ", ".join(sorted(missing)))
            validated = normalize(incoming[COLUMNS])
            validated["Date"] = validated["Date"].dt.strftime("%Y-%m-%d")
            st.session_state.pop("pdf_diagnostics", None)
            st.session_state.pop("pdf_needs_verification", None)
            replace_case(validated[COLUMNS])
            st.rerun()
        except Exception as exc:
            st.error(f"Could not load CSV: {exc}")

if st.session_state.get("pdf_diagnostics"):
    st.subheader("PDF extraction audit")
    for info in st.session_state.pdf_diagnostics:
        with st.expander(f"{info['filename']}: {info['imported']} imported / {info['dated_lines']} date-like lines", expanded=True):
            st.write(f"Pages: {info['pages']}. Imported rows are **candidates**, not a verified complete statement.")
            for warning in info['warnings'][:30]: st.warning(warning)
            if len(info['warnings'])>30: st.warning(f"{len(info['warnings'])-30} more warnings not shown.")
    st.error("PDF extraction is experimental. Compare every imported row and missing transaction against the original statement; check statement totals and date coverage.")
    st.checkbox("I verified the extracted transactions against the original statement(s), corrected missing/incorrect rows, and reconciled totals.", key="pdf_verified")

st.subheader("1 · Review and classify transactions")
st.write("Edit **Type** and **Category** directly. Expenses are negative; positive refunds/reimbursements are classified as Excluded.")
edited = st.data_editor(
    st.session_state.transactions,
    num_rows="dynamic",
    hide_index=True,
    use_container_width=True,
    key=f"editor_{st.session_state.editor_version}",
    column_config={
        "Type": st.column_config.SelectboxColumn("Type", options=KINDS, required=True),
        "Amount": st.column_config.NumberColumn("Amount", format="$%.2f"),
    },
)

# Synchronize the current editor before opening a review dialog.
# Preserve the edited table when a modal decision causes a rerun.
if not edited.reset_index(drop=True).equals(st.session_state.transactions.reset_index(drop=True)):
    st.session_state.transactions = edited.reset_index(drop=True).copy()

if st.button("Review uncertain transactions", type="primary"):
    review_dialog()

try:
    df = normalize(edited)
    allmonths = sorted(df["month"].unique().tolist())
    selected = st.multiselect("2 · Months to average", allmonths, default=allmonths)
    if not selected:
        st.warning("Select at least one month.")
        st.stop()

    sub = df[df["month"].isin(selected)].copy()
    income = sub.loc[(sub.Type == "Income") & (sub.Amount > 0), "Amount"].sum() / len(selected)
    gross_exp = -sub.loc[(sub.Type == "Expense") & (sub.Amount < 0), "Amount"].sum() / len(selected)
    refunds = sub.loc[
        (sub.Type == "Excluded") & (sub.Amount > 0) & sub.Category.str.strip().str.lower().isin(REFUNDS),
        "Amount",
    ].sum() / len(selected)
    net_exp = gross_exp - refunds
    surplus = income - net_exp
    ratio = net_exp / income if income > 0 else None
    review = int((
        (sub.Type == "Review")
        | ((sub.Type == "Expense") & (sub.Amount >= 0))
        | ((sub.Type == "Income") & (sub.Amount <= 0))
    ).sum())

    st.subheader("3 · Monthly averages")
    a, b, c, d = st.columns(4)
    a.metric("Monthly income", f"${income:,.2f}")
    b.metric("Expenses after refunds", f"${net_exp:,.2f}")
    c.metric("Monthly surplus", f"${surplus:,.2f}")
    d.metric("Expense / income", f"{ratio:.1%}" if ratio is not None else "N/A")
    st.caption(
        f"Gross expenses ${gross_exp:,.2f} − refunds/reimbursements ${refunds:,.2f} "
        f"= adjusted expenses ${net_exp:,.2f}. {review} transaction(s) require review. "
        f"Figures are monthly averages over {len(selected)} selected month(s)."
    )
    if net_exp < 0:
        st.warning("Refunds exceed recorded expenses. Verify the transaction classifications.")
    if review:
        st.warning("Unresolved or inconsistent transactions remain. Resolve them before relying on the export.")
    excluded_other = sub.loc[(sub.Type == "Excluded") & ~sub.Category.str.strip().str.lower().isin(REFUNDS)]
    if not excluded_other.empty:
        st.info(f"{len(excluded_other)} excluded transaction(s) are not refunds/reimbursements. These are excluded from income and expenses; verify that their categories (such as internal transfers) are appropriate.")

    st.subheader("4 · Export")
    csv_data = df.drop(columns="month").copy()
    csv_data["Date"] = csv_data["Date"].dt.strftime("%Y-%m-%d")
    csv_bytes = csv_data.to_csv(index=False).encode("utf-8-sig")
    csv_hash = hashlib.sha256(csv_bytes).hexdigest()
    if st.session_state.get("csv_fingerprint") != csv_hash:
        st.session_state.csv_filename = new_filename("SFCU_reviewed_transactions", "csv")
        st.session_state.csv_fingerprint = csv_hash
    st.download_button(
        "Download reviewed transactions (CSV)",
        data=csv_bytes,
        file_name=st.session_state.csv_filename,
        mime="text/csv",
    )

    st.caption("For the original SFCU Excel layout, upload a **blank** copy of the SFCU loan application workbook.")
    template = st.file_uploader("Blank SFCU template (.xlsx)", type=["xlsx"], key="template_upload")
    template_bytes = template.getvalue() if template is not None else None
    current_fingerprint = fingerprint(df, selected, applicant, note, template_bytes)

    # Never offer a previously prepared workbook after any relevant input changes.
    if st.session_state.get("excel_fingerprint") != current_fingerprint:
        for key in ("excel_bytes", "excel_filename", "excel_fingerprint"):
            st.session_state.pop(key, None)

    pdf_blocked = bool(
        st.session_state.get("pdf_needs_verification")
        and not st.session_state.get("pdf_verified", False)
    )
    if pdf_blocked:
        st.error("Confirm PDF extraction verification above before preparing Excel.")
    st.caption(f"Export checks: PDF verification {'pending' if pdf_blocked else 'complete / not required'}; {review} unresolved or inconsistent transaction(s).")
    if template_bytes is not None:
        if st.button("Prepare SFCU Expense Ratio Excel", disabled=pdf_blocked or review > 0):
            try:
                with tempfile.TemporaryDirectory() as tmp:
                    template_path = Path(tmp) / "blank_template.xlsx"
                    template_path.write_bytes(template_bytes)
                    txns = [
                        SimpleNamespace(
                            when=r.Date.to_pydatetime(),
                            description=r.Description,
                            amount=float(r.Amount),
                            kind=r.Type,
                            category=r.Category,
                            sign_known=True,
                        )
                        for r in df.itertuples(index=False)
                    ]
                    output_path = export_sfcu(
                        txns, selected, Path(tmp), [], applicant, note, template=template_path
                    )
                    workbook_bytes = Path(output_path).read_bytes()
                st.session_state.excel_bytes = workbook_bytes
                st.session_state.excel_filename = new_filename("SFCU_Expense_Ratio", "xlsx")
                st.session_state.excel_fingerprint = current_fingerprint
                st.success("Excel export prepared. Click Prepare again for a new filename.")
            except Exception as exc:
                st.error(f"Export could not be created: {exc}")
    else:
        st.info("Upload the blank SFCU template to enable the Excel export.")

    if not pdf_blocked and review==0 and st.session_state.get("excel_fingerprint") == current_fingerprint and "excel_bytes" in st.session_state:
        st.download_button(
            "Download SFCU Expense Ratio (.xlsx)",
            data=st.session_state.excel_bytes,
            file_name=st.session_state.excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.warning(
        "This demo is a calculation/review aid, not a lending decision system. "
        "Independently verify income, classifications, statement completeness, and debt obligations."
    )
except Exception as exc:
    st.error(f"Please correct the transaction table: {exc}")
