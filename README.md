[README.md](https://github.com/user-attachments/files/36849711/README.md)
# SFCU Expense Ratio Dashboard — Public Demo

**Demo only.** This app is public and unauthenticated. Never upload real borrower statements, PII, or confidential account information.

## Deploy to Streamlit Community Cloud
1. Create a GitHub repository and upload `app.py`, `sfcu_expense_export.py`, and `requirements.txt` to its root.
2. Visit https://share.streamlit.io and choose **Create app**.
3. Select your repository, branch, and `app.py` as the entrypoint.
4. Deploy and copy the generated `*.streamlit.app` URL to share.

## What works
- Starts with synthetic September–November 2026 transactions.
- Optional de-identified CSV import: `Date,Description,Amount,Type,Category`.
- Editable classifications; monthly averages and expense ratio.
- Refunds/reimbursements classified `Excluded` reduce expenses.
- Download reviewed CSV.
- Download Excel in the existing SFCU format when a **blank** workbook containing `2.1 Expense Ratio (L)` is uploaded. Original formatting is preserved by the included export module. The Excel export contains draft values and requires human review.

## Important limitations
- No PDF statement parsing in this first web demo (the old notebook's statement parser is not bundled).
- No login, secure borrower storage, audit log, or persistent edits. Session changes may disappear on refresh/restart.
- Never treat the generated ratios as a loan approval or compliance determination.
- For production: add authentication, role-based access, encrypted storage, audit logs, and an SFCU-approved hosting/data-retention policy.
