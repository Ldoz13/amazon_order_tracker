
 * Amazon Seller Central Email Tracker  (Google Apps Script)  v4
 * --------------------------------------------------------------
 * Tabs it builds in your Google Sheet:
 *   Summary       – counts per status: today / 7 days / this month / all time
 *   Order Status  – ONE ROW PER ORDER: dispatched on, tracking, refund/return, reason, ₹, latest status
 *   Order Events  – every order-related email event (one row per order item)
 *   Other Emails  – FBA inbound shipments, removals, Seller Support cases, buyer messages, etc.
 *
 * HOW TO USE (script.google.com project, or Sheet -> Extensions -> Apps Script)
 *  1. Replace all code with this file, Save.
 *  2. Run "findSellerEmails"  – checks that your dispatch + refund emails are found.
 *  3. Run "setup"             – builds the tabs + hourly timer (removes the old "Email Log" tab).
 *  4. Run "backfill"          – loads older emails (re-run if it says time limit reached).
 *  Lost the sheet? Run "showSheetLink".   Start over? Run "resetAll", then "backfill".
 */
