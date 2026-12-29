# Previous HMV Access import

The HMV Import menu now offers a one-time historical import from `.mdb`, `.accdb`, or `.accde`.
After a successful import, the import command is disabled. The separate unlock command re-enables
it after passcode verification; it locks again after the next successful import.

The importer recognizes the supplied K_HMV field names including TodayDate, Date, TransID,
AccountNo, BOName, Amount, ToWhomMemoIsSent, Signature_PM, DateOfReceiptBackMemo, Result,
InitialOfPM, ReminderIssuedDate, Remarks, Name, Address, SOName, SOLID, sEQ, and Ser.
It maps the source Ser to the displayed FY serial where available, derives FY from transaction
Date (1 April to 31 March), preserves original transaction data, and skips duplicate sEQ keys.

## Required on target Windows PCs

- Install the Microsoft Access Database Engine (ACE) ODBC driver matching the application
  architecture (the universal Windows 7-compatible build is planned as x86).
- The source Access file must be readable by ACE. ACCDE is supported when its tables are exposed
  and not otherwise protected. An ACCDE does not expose editable Access forms/reports, but that
  is not required for table data import.
- If the Access file is encrypted/password-protected, a database password prompt/connection
  option may be needed; the application's import-unlock passcode is separate from any Access
  file password.

## Scope limitation

The Access import above is HMV-only. PBNR was rebuilt from the Access form "Interest addition"
(Fetch Account / Post) and the new `AddInt` table; it has no Access import because no PBNR
table was supplied. The old per-year columns of that Access database (`Posted2025_26` etc.) are
replaced by one `AddInt` row per account per financial year.
