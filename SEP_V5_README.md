# SEP V5 – simple input preview
Deploy **sep_v5.py** from branch `sep-v5-simple-input` as a separate Streamlit app. Existing production `main/app.py` remains unchanged. No corporate workbook is committed.

Download the five-sheet template from the app. Required sheets: REVENUE (one cumulative row per year incl. Months_Closed), MANPOWER_COST (one row per year/department, rupiah by component), HEADCOUNT (one row per year/department, average HC; status ACTUAL only when verified). PROJECT and TARGET are optional. TARGET uses decimal ratios: MCR_Max, Gross_Margin_Min and numeric Revenue_Target. Input must cover the same closing period. Unknown headcount may be blank or UNVERIFIED. Blank payroll components are excluded from the sum, not proof of zero expense.

Upload V4 to migrate annual records into a separate simple workbook. Verify all migrated figures, in particular headcount, prior-year sample data, payroll definitions and project detail. Actual, prorated YTD and linear annual projection are explicitly distinguished. Capacity risk and hiring decisions are withheld when evidence is missing. AI/voice presentation and advanced V4 dashboards remain available in the original app; migration of these features is a subsequent phase, not included in this preview.

The repo is public: do not commit internal payroll or financial statements. Upload data privately in a session and restrict access to the deployed app as appropriate.
