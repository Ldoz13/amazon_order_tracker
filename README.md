# Amazon Seller Central Email Tracker v4

A Google Apps Script that automatically tracks Amazon Seller Central emails and organizes order-related information in Google Sheets.

### Tabs Created

- **Summary** – Counts per status: today, last 7 days, this month, and all time.
- **Order Status** – One row per order, including dispatch date, tracking, refund/return, reason, amount (₹), and latest status.
- **Order Events** – Every order-related email event (one row per order item).
- **Other Emails** – FBA inbound shipments, removals, Seller Support cases, buyer messages, etc.

### How to Use

1. Open [Google Apps Script](https://script.google.com/) or navigate to **Google Sheets → Extensions → Apps Script**.
2. Replace all existing code with this script and save.
3. Run `findSellerEmails` – checks whether dispatch and refund emails are found.
4. Run `setup` – builds the tabs and configures the hourly trigger. Removes the old **Email Log** tab.
5. Run `backfill` – imports older emails. Re-run if execution reaches the time limit.

### Utility Functions

- `showSheetLink` – Retrieves the spreadsheet link if you lose it.
- `resetAll` – Resets the tracker. Run `backfill` afterward to start over.
