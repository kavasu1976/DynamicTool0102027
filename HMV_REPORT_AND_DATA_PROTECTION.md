# HMV memo/report and data protection update

## Individual HTML memo layout

- One A4 landscape page is generated per pending HMV memo.
- The page is split into two equal panels: Half Margin Memo (left) and Sub Divisional Head reply (right).
- A red vertical line separates the panels.
- India Post logo appears at the top-right of each panel; the KAVASU logo is omitted.
- Transaction-dependent values (amount, account number, transaction ID, BO, SO, date, depositor name and address) are underlined.
- Memo wording is fixed and the Setup > Memo wording editor has been removed.
- Footer includes the Postmaster/Inspector signatures, addressee blocks, the 10/30-day return note, and the updated designer credit: Umesha H N LSGPA Hassan Division Karnataka 573201.
- Browser print uses A4 landscape.

## Financial-year serials

- Financial year is 1 April through 31 March.
- Displayed memo serials are unique within each financial year and restart at 1 in a new financial year.
- The internal SQLite `ser` primary key remains stable.
- The register view and register HTML report now show the financial year alongside the serial.
- Legacy duplicate or missing FY serials are repaired during database migration.
- Access imports use `TodayDate` (memo date) to determine the financial year, falling back to the transaction date.

## Access import

- Previous HMV data import accepts `.mdb`, `.accdb`, and `.accde` tables through the Microsoft Access Database Engine (ACE) ODBC driver and `pyodbc`.
- The one-time import lock remains in place; the unlock passcode is verified using a salted PBKDF2 hash.
- ACCDE support depends on its tables being readable by ACE; compiled forms/macros are not imported.

## Delete protection

- Deleting imported transaction text and clearing the HMV register/ledger requires passcode `06051976` in the application UI.
- A database backup is created before either deletion operation.
- Other non-destructive HMV operations remain available without the delete passcode.
