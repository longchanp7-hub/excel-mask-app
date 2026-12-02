# Synthetic workbook fixture

`openpyxl-delivery.xlsx` contains only invented company, item and person names.
It was generated with the independent openpyxl writer for the 2026-12-02 review,
then reopened with that writer to verify the stored amount `2401.5`.

The fixture has one plain worksheet, seven columns, two detail rows, Excel date
cells with `yyyy/mm/dd`, and numeric amounts with `#,##0.00`. It exercises a
normal writer's ZIP, relationships, styles, dates and inline strings instead of
only the application's handcrafted XML fixtures. It is not an actual business
document, and does not establish compatibility with every Microsoft Excel file.

CI reads this committed fixture. openpyxl is not an application dependency and
does not need to be installed to run the browser tests.
