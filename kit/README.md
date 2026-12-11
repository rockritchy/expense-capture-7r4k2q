# Expense report kit scripts

Used by Claude in the shared Pacificor Expense Report project. Claude downloads these
files at build time; people do not need to touch them.

- import_capture.py: phone app export (.json) -> receipt files + intake sheet
- fill_expense_report.py: intake sheet -> filled T&E form
- annotate_card_statement.py: company card statement PDF -> annotated statement + personal summary

These files contain processing logic only, no expense data.

This folder is the source of truth for the scripts. Local copies may be out of date.
