# KAVASU Dynamic Tool for PostOffice Work

Half Margin Verification and PBNR Interest Addition. Standalone Windows program;
no Microsoft Access needed. Data is kept in SQLite on the user's PC.

## Main Menu
Upload the account master (Excel / CSV) once with **Upload Shared Excel / CSV**, then open
**Half Margin Verification** or **PBNR - Interest Addition**. Every tool has
**File > Back to Main Menu**. Reports are HTML files saved in the folder **KAVASU Reports** on
the Desktop; backups are saved in the folder **KAVASU**.

## Half Margin Memo Generator
Rebuilt from the K_HMV Access database; tables `hmv_*`, carried by every backup.

1. **Setup** - office name, SOL id, Sub Division, BO list, designation, contact details, and the
   signature of each official with **Valid from / Valid to**. Saving a new official closes the
   previous open-ended entry on the day before. Periods may not overlap.
2. **Account list** - uploaded from the Main Menu; accounts of every status are kept (`hmv_index`).
3. **Import > Transactions** - the *Financial Transactions Inquiry* text, from a file or pasted.
   Every line is stored in its own table, `hmv_import_text` (batches in `hmv_import_batch`).
   The SOL id is read from the report header. A transaction imported twice is skipped. A warning
   lists any account number that is not stored in the account list.
4. **Generate register** - matches each withdrawal with its account (`hmv_ledger`) and adds it to
   the register (`hmv_register`) with a serial number. Credit entries are skipped; transactions
   whose account is not in the account list wait and are matched on the next run.
5. **Reports > Memos for verification** - one memo per withdrawal not yet sent, grouped by
   Sub Division, with the particulars in the margin and the reply text at the foot.
6. **Register > Enter RL number** - after posting; then *Issue reminders*, *Replies received*
   and *Record reply*. Reports: Register, **HMV-Paste**, Memos awaiting reply.

Register tables show Ser, MemoDate, TransDate first. Each *Initial of PM* cell carries the
signature valid on the reply date (else the MemoDate, else today). Memos and reminder letters
carry the signature valid today. **HMV-Paste** is the register table only, in landscape, with
the *Developed by* sentence.

## PBNR - Interest Addition (SB and SSA accounts)
Same SQLite file; tables `AddInt` (one row per account per interest year), `FY` (interest per
financial year 2022-23 ... 2029-30) and `BalanceText` (the last balance upload), all linked to the
central master (`hmv_index`). *Delete imported data* never touches them and every backup carries
them. There is no account import here - upload the shared master once from the Main Menu.

- **Tools > Balance > Update Balance from text file** - the Finacle Balancing Report (only SB and
  SSA schemes are read; balance = Credit - Debit; the report's scheme totals are checked) or any
  file with an account number and a balance. Fills `BalanceText`; on the `AddInt` entries the
  balance is written only where Int Added Date is empty.
- **Tools > Interest Upload > Upload Interest from text file** - every row whose remark holds
  *Consolidated*: its amount goes into the `FY` column of the financial year of the row's date
  (1 April - 31 March; amounts of the same account and year are added). Uploading the same file
  again changes nothing.
- **Account screen** - type the account number (Enter / *Fetch Account*). The screen is the INNER
  JOIN of central master, `FY` and `BalanceText`: Name, Scheme, BO Name on the left, the interest of
  FY 2022-23 ... 2029-30 on the right; if the account is missing from one of the three the screen
  says which. **Interest Posted** writes today's date into Int Added for the interest year at the
  top (the *last* financial year, e.g. 2025-26 now). It is written once; a second posting is locked.
- **Only schemes starting with SB or SSA** are accepted (also enforced by the database).
- **Records** - PB called / received / returned (RL number, Initial of PM), Remarks, RL number for
  every returned passbook without one, taking back a wrong date (reversing an Int Added date needs
  the owner passcode). Passbooks received outside 1 April - 30 June ask for a confirmation.
- **Report buttons** (a block below the account details; also in the Reports menu):
  - *PBNR Ledger* - every entry of the interest year, BO-wise, with balance and the FY interest.
  - *Interest Added Accounts* - the accounts whose Int Added Date is written.
  - *List of PB Returned to BO* - asks for a date; only the passbooks returned on that date are
    listed (leave the date empty for every date of the year).
  - *Reports to SDH* - a letter to the Sub Divisional Head (taken from the HMV settings): the
    passbooks **not received** for interest addition, a BO-wise summary and then a page for every BO.
  - The menu also has PBs to be Called, PBs Not Received, PBs Received - Interest Not Added and the
    Statement of Passbooks Received from B.O.

## Run from source
```
pip install -r requirements.txt
python main.py
```

## Build the .exe on GitHub
Push to GitHub; the workflow in `.github/workflows/build.yml` builds `KAVASU-x64.exe` and
`KAVASU-x86.exe` (Python 3.8, so it also runs on Windows 7). Download them from the **Actions** tab.

## Privacy
The data contains real names, addresses and account numbers. **Never commit data to GitHub.**

## Developer
SRI Umesha H N, LSGPA, Hassan Division, Karnataka Circle 573201.
Issues: eMail skpumesha@gmail.com

## Previous HMV Access data

Use Import > Import previous HMV data (Access) for `.mdb`, `.accdb` or `.accde` files.
The import menu locks after a successful import; the separate Unlock command requires the
passcode. The Microsoft Access Database Engine (ACE) ODBC driver must be installed and
match the application's architecture.
