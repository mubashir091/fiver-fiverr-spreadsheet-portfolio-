Business Finance Manager

A professional, formula-driven financial management workbook designed to help small businesses organize transactions, monitor budgets, review profitability and track cash flow.

Primary platform: Microsoft Excel
Secondary compatibility: WPS Office, where practical.

This project is a portfolio demonstration and a reusable starting point. Client-provided templates, branding, layouts and workflow requirements take priority when preparing a customized deliverable.

Key Features

1. Financial Dashboard

- Total income, total expenses and net profit.
- Profit margin.
- Budget remaining and planned budget.
- Budget usage percentage.
- Closing cash balance.
- Custom Start Date and End Date selectors.
- Category dropdown filter.
- Monthly income-versus-expenses chart.
- Monthly net-profit chart.
- Formula-driven KPIs and chart data that respond to supported filters and transaction changes.

2. Transaction Register

- Structured transaction table with capacity for 1,000 transaction-entry rows.
- Income and expense tracking.
- Transaction dates, categories, descriptions and payment methods.
- Automatic Month calculation.
- Dropdown validation for transaction type, category and payment method.
- Positive-amount and 2026 date validation.
- Table filters and frozen header row.

3. Monthly Budget

- Monthly planned budgets for expense categories.
- Actual expenses calculated from the transaction register.
- Budget variance.
- Spending status.
- Budget usage percentage.
- Conditional formatting for budget status.

4. Profit & Loss

- Monthly income and expenses.
- Monthly net profit.
- Profit margin.
- Expense ratio.
- Annual totals.

5. Cash Flow

- Editable January opening cash balance.
- Monthly cash inflows and outflows.
- Net cash flow.
- Monthly opening and closing cash balances.
- Arithmetic consistency check confirming closing cash equals opening cash plus net cash flow.

6. Instructions

- Workbook usage guidance.
- Transaction-entry instructions.
- Budget and reporting explanations.
- Platform and model limitations.

Workbook Structure

Sheet| Purpose
Dashboard| Financial KPIs, filters and charts
Transactions| Income and expense register
Monthly Budget| Planned versus actual expenses
Profit & Loss| Monthly profitability reporting
Cash Flow| Monthly cash movement
Instructions| User guide and limitations

Dashboard Calculation Notes

- Income, expenses, profit, margin and monthly charts respond to the selected date range and category.
- Budget KPIs compare complete calendar months touched by the selected dates, using full-month budget and actual expense figures.
- Budget KPIs show N/A when Sales or Services is selected because these are income categories.
- Closing cash is cumulative from January 1 through the selected End Date and is not category-filtered.
- Dashboard date selections are restricted to 2026 in this demonstration workbook.

Technology

- Python
- OpenPyXL
- ReportLab
- Microsoft Excel
- WPS Office (secondary compatibility)

Generate the Files

Run these commands from the repository root:

pip install -r requirements.txt
python projects/business-finance-manager/generate.py

The generator creates:

projects/business-finance-manager/output/
    business_finance_manager.xlsx
    business_finance_report.pdf

Sample Data

- The generator includes fictional business transactions.
- The demonstration reporting year is 2026.
- The reporting currency is USD.
- The included sample transactions cover January through May 2026.
- The January opening cash balance is an illustrative $5,000.
- Replace the fictional records and opening balance with appropriate business information before using the workbook.

Important Limitations

- Dashboard filters use formula-driven dropdowns, not native Excel slicers.
- This version does not include separate account, customer, supplier or payment-status filters.
- Budget comparisons use full calendar months touched by the selected date range.
- The cash-flow model assumes recorded income and expenses affect cash in the same period. It does not model unpaid invoices, unpaid bills, payment timing or bank reconciliation.
- It does not currently provide accounts receivable, accounts payable, loans, depreciation, inventory valuation, tax or payroll accounting.
- The PDF is a static sample report generated from the embedded sample transactions. It is not linked live to the Excel workbook.
- Microsoft Excel is the primary target platform. WPS compatibility is secondary; formulas, charts, validations and formatting should be checked in the intended application.

This is a management template, not a replacement for professional accounting, tax or audit software.

Client Customization

The workbook is a demonstration, not a fixed format. It can be adapted to a client's:

- Existing Excel or spreadsheet template.
- Preferred layout, colors and branding.
- Required financial categories and reporting structure.
- Business-specific budget and cash-flow requirements.
- Additional formulas, dashboards and reporting needs.

Client requirements and the agreed project brief take priority over the default sample design.
