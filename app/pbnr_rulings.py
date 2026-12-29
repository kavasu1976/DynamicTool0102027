"""Current PBNR procedural reference displayed from the application's Rulings button."""

RULINGS_TEXT = r"""
PBNR – APPLICABLE RULES AND PROCEDURE
POSB CBS Manual, 2026 (corrected up to 31.03.2026)
Part I – Chapter 5 – Topics 79 and 80
Circulated by SB Order No. 13/2026 dated 17.11.2026

IMPORTANT CLARIFICATION
30 June is the date by which the Account Office identifies passbooks not received for
annual interest entry and initiates the prescribed collection/verification procedure.
It is NOT a date after which the depositor forfeits interest. Pending physical passbook
entry must not be treated as cancellation of interest entitlement. Interest calculation
and credit are governed separately by the applicable scheme rules and relevant manual
provisions.

TOPIC 79 – ENTRY OF ANNUAL INTEREST IN PASSBOOKS OF BO ACCOUNTS (PAGE 150)

79(1) – BPM responsibility
• After 31 March every year, the BPM should collect all SB, PPF and SSA passbooks,
  whether or not they were presented for a transaction.
• Issue Form SB-28 receipt to the depositor.
• Send the passbooks to the Account Office for interest entry.
• Prepare duplicate lists separately for SB, PPF and SSA; retain one copy in the BO.

Prescribed BO Passbook Movement Register particulars:
1. Serial number.
2. Account number.
3. Name of depositor.
4. Date of receipt of passbook.
5. Date passbook sent to Account Office.
6. Date passbook received back from Account Office.
7. Date of delivery to depositor or return to Account Office for safe custody.
8. Acquittance of depositor.

79(2) – Account Office action
• Verify passbook balance with Finacle CBS / Sanchaya Post balance.
• Print transactions from 31 March (interest date) up to the date of printing.
• Identify balance differences immediately and send such passbooks to the Divisional
  Head for further inquiry.
• Return passbooks with no balance difference to the BO through BO Slip for delivery
  to the depositors.

TOPIC 80 – VERIFICATION OF BALANCES (PAGES 151–152)

80(1)(i)
Passbooks of BO savings accounts should be received at the HO/SO at least once a year
for posting interest. If passbooks are not received for interest entry by 30 June, the
prescribed procedure for collecting them from depositors must be followed.

80(1)(ii) – BPM action by 15 July
The BPM should collect passbooks of all savings accounts not presented for transaction
by 30 June and send them to the HO/Account Office with a duplicate list for interest
entry, by 15 July at the latest.

80(1)(iii) – Account Office monitoring register
• The Account Office must maintain a register of accounts open at each BO to monitor
  receipt of passbooks from 1 April onwards.
• Each Counter PA/SPM maintains the register for BOs under their charge. One register
  may cover several BOs.
• Record the date each passbook is received and the initials of the official concerned.
• The register may be maintained for a minimum of five years.
• Scrutinise the register on 20 July. Missing receipt date/official initials indicate
  that the passbook has not been received for interest entry.
• List the account numbers and send them to the SDI/ASP. The SDI/ASP checks them during
  inspections and arranges Mail Overseer checks during BO visits.

80(1)(iv) to 80(1)(vi) – BO account lists and register maintenance
• Every BPM prepares a duplicate list of every account standing at the BO, signs it,
  and sends one copy to the Account Office.
• The PM/SPM checks that no account is omitted and certifies completeness.
• The HO/SO prepares a BO-wise register from these lists.
• Add new and transferred-in accounts; remove closed and transferred-out accounts.
• Initial preparation is a one-time exercise; thereafter keep the records current.

80(1)(vii) – Completion certificate
The Divisional Head furnishes a certificate to the Head of Circle by 30 September,
confirming completion of verification of balances of all accounts in the prescribed
manner.

IMPORTANT DATE-WISE ACTION
After 31 March: BPM collects SB, PPF and SSA passbooks, whether or not presented for
transactions, and issues SB-28 receipts.
30 June: Account Office identifies passbooks not received and initiates collection.
15 July: BPM sends unpresented passbooks with duplicate list to HO/Account Office.
20 July: SPM/Counter PA scrutinises the BO-wise register and reports missing passbooks
to SDI/ASP.
30 September: Divisional Head submits completion certificate to Head of Circle.

INTEREST IS NOT FORFEITED FOR NON-RECEIPT OF PASSBOOK BY 30 JUNE
Topics 79 and 80 prescribe physical passbook updating, collection and balance
verification. They do not state that interest is forfeited merely because a passbook
was not received by 30 June. Interest calculation/credit and physical passbook
verification are separate processes.

RESPONSIBILITY MATRIX
BPM: Collect passbooks, issue SB-28 receipts, prepare duplicate lists and forward
passbooks to the Account Office.
SPM/Counter PA: Maintain and scrutinise the BO-wise passbook receipt register.
SDI/ASP: Check accounts reported as not received and arrange inspection follow-up.
Mail Overseer: Check passbooks during BO visits.
Divisional Head: Ensure completion and submit the certificate by 30 September.

PBNR APPLICATION IMPLEMENTATION SCOPE
This application processes SB and SSA accounts with a non-blank BO name in the
uploaded account index. The present PBNR workflow does not process PPF. The application
can print the prescribed register formats, but fields not captured electronically
(e.g. SB-28 handover, dispatch, depositor acquittance and official initials) must be
completed from the original records.

LATER 2026 INSTRUCTION – SB ORDER NO. 11/2026 (29.09.2026)
The Department also issued SB Order No. 11/2026 (File FS-10/8/2022-FS-DOP) revising
the HIARM procedure for interest adjustment in Finacle CBS. It introduces strengthened
system controls, including second-level verification and jurisdiction-based controls.
This is an interest-adjustment procedure; it does not replace the Topic 79/80 physical
passbook collection, receipt-register scrutiny or the 15 July / 20 July / 30 September
timelines described above. Interest adjustment cases must follow that separate order.

OFFICIAL REFERENCES
1. India Post, SB Order No. 13/2026 dated 17.11.2026, File No. 116-17/2017-SB,
   circulating the POSB CBS Manual, 2026 corrected up to 31.03.2026. Part-I and Part-II
   are to be read together.
2. India Post, SB Order No. 11/2026 dated 29.09.2026, File No. FS-10/8/2022-FS-DOP,
   revised procedure for interest adjustment through HIARM menu in Finacle CBS.
Use any later departmental orders/instructions applicable to the transaction.
"""
