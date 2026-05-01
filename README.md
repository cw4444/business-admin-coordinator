# Business Admin Coordinator

Small local desktop tool for the repeatable parts of the Business Administration Coordinator job description.

It works with CSV and Excel exports and creates reviewable outputs beside the source file. It does not log in to Salesforce, fill websites, or send emails automatically.

## Workflows

- Validate sales orders: checks missing order references, customer/account names, invalid amounts, duplicate order IDs, date parsing issues, and missing purchase orders.
- Generate weekly KPI report: creates workbook summaries by status, owner/team, and week when those columns exist.
- Clean CRM data: normalises whitespace, email casing, phone formatting, duplicate candidates, and basic quality issues.
- Create follow-up drafts: writes customer follow-up email drafts for missing purchase orders or documentation.

## Run From Source

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

## Build A Desktop App

```bash
pyinstaller BusinessAdminBot.spec
```

The built executable will be created in `dist/`.

## Notes

Input files can use common column names such as `Order ID`, `Customer`, `Amount`, `Status`, `Owner`, `PO Number`, `Email`, and `Created Date`. The app uses fuzzy matching, so exact names are helpful but not mandatory.

Outputs are written to a `business_admin_outputs` folder next to the selected spreadsheet.
