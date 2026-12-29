# Central shared account master

Use Main Menu -> Upload Shared Excel / CSV. The upload refreshes the `hmv_index` table
(every status) in the application database (`paths.db_path()`). No account-data import is
exposed inside the individual tools.

PBNR (Interest Addition) uses the same central master and links its own table `AddInt` to it:
`AddInt.account_no` -> `hmv_index.account_number`. The upload also stores the date of last
transaction in `hmv_index.last_txn_date`, which PBNR shows as DLT. PBNR has no account import
of its own; only the balance text file is read by PBNR.
