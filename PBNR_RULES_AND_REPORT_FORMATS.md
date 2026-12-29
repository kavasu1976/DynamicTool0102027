# PBNR – POSB CBS Manual 2026 report alignment

**Reference:** POSB CBS Manual, 2026 (corrected up to 31.03.2026), Part I, Chapter 5,
Topics 79 and 80. The manual was circulated by SB Order 13/2026 dated 17.11.2026.

## Procedural dates

- After 31 March, BPMs collect SB, PPF and SSA passbooks whether or not presented for a
  transaction, issue SB-28 receipts, and forward passbooks to the Account Office for interest
  entry. Topic 79 also describes duplicate scheme-wise lists and the BO movement register.
- 30 June is the point by which passbooks not received for interest entry are identified and
  the Topic 80 collection procedure is initiated. Topics 79/80 do not prescribe forfeiture of
  depositor interest merely because a passbook was not received by 30 June.
- Under Topic 80(1)(ii), BPMs send passbooks not presented for transactions by 30 June, with a
  duplicate list, to the HO/Account Office by 15 July at the latest.
- Under Topic 80(1)(iii), the Account Office scrutinises its BO-wise passbook receipt register
  on 20 July. Missing receipt date/official initials identify passbooks not received; such
  account numbers are reported to the SDI/ASP for inspection/Mail Overseer checks.
- Under Topic 80(1)(vii), Divisional Heads furnish the completion certificate to the Head of
  Circle by 30 September.

## Prescribed formats added to the Reports menu

1. **Topic 79 – BO Passbook Movement Register** – BO-wise, separate SB and SSA sheets, with
   columns for serial number, account number, depositor name, date received from depositor,
   date sent to Account Office, date received back from Account Office, date delivered to
   depositor / returned to Account Office for safe custody, and depositor acquittance. Print
   two copies. The application currently records the return-to-BO date; fields it does not
   capture are intentionally blank for manual completion. PPF is not included because this
   PBNR module currently handles SB and SSA only.
2. **Topic 80 – Account Office BO-wise Register** – BO-wise account list with serial number,
   account number, and five financial-year groups. Each group has the prescribed date-of-receipt
   and official-initials columns. Receipt dates are populated from the PBNR records where
   available; initials remain blank for the responsible official to enter.
3. **Topic 80 – BPM List of Accounts** – BO-wise serial number and savings account number,
   with BPM signature/date and Account Office PM/SPM completeness certification fields.

## Existing PBNR reports

The PBNR ledger, interest-added, returned, not-received, received-pending-interest, statement
of passbooks received, and SDH reports remain available. Late receipt is labelled for follow-up;
it is not labelled as loss or forfeiture of interest. The SDH report now states the 15 July,
20 July and 30 September procedural milestones and clarifies the 30 June distinction.

## Scope and data-entry limitations

- This module's account scope is SB and SSA. Topic 79 also covers PPF; PPF reporting must be
  handled separately unless PPF data and workflow are added to this application.
- The app does not presently capture every Topic 79 movement field (SB-28 handover date,
  dispatch date, depositor delivery date/acquittance) or Topic 80 staff initials. Those cells
  are left blank on the printable forms rather than inferred from unrelated dates.
- The Topic 80 register is generated from the central account master and current open-account
  statuses. It should be kept updated as accounts open, transfer in, close or transfer out.
- Interest calculation/credit is governed separately (including Topic 60 and the relevant
  scheme rules). PBNR's passbook-receipt date is a verification/record-tracking field, not an
  interest-eligibility switch.
