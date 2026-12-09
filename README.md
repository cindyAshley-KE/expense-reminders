# Expense reminders

A Google Sheets script that emails you before monthly due dates, sends a weekly list of routine spending, and keeps a simple log of what was paid. No servers and no paid tools. Your data stays in your own Google account.

## What it does

| When | What you get by email |
|---|---|
| 3 days before a monthly due date, and again on the day | A reminder with the item and amount |
| 1st of each month | An overview of everything due that month, plus any item with no due date |
| Every Monday at 7am | Your weekly expense list, its total, and what you logged as spent in the last 7 days |

It reads two tabs exactly as they are:

- **MONTHLY EXPENSES:** `ITEM`, `AMOUNT`, `DUE DATES` (for example `27th each month`)
- **WEEKLY EXPENSES:** `ITEM`, `AMOUNT`

It also creates one new tab, **EXPENSE LOG**, for recording payments.

## Set it up

1. Make a Google Sheet with the two tabs above. You can import `sample-monthly-expenses.csv` and `sample-weekly-expenses.csv` to try it with made-up data.
2. Open **Extensions > Apps Script** and delete the sample code.
3. Paste in the contents of `expense-reminders.gs` and save.
4. Run **setup** once and approve the permissions. Google may warn that the app is unverified, which is normal for your own scripts.
5. Run **sendTestEmail** to confirm the email arrives (check Spam).

## Settings (top of the file)

- `NOTIFY_EMAIL`: one address, or several separated by commas. Leave blank to use your own Google account.
- `CURRENCY`: for example `KES`
- `REMIND_DAYS_BEFORE`: when reminders go out
- `WEEKLY_DAY` and `SEND_HOUR`: when the weekly email is sent

## Good to know

- Items without a number in the due date column get no reminders. The monthly overview lists them so you can fix them.
- A due date such as the 31st becomes the last day of shorter months.
- Each reminder is sent once. Running `setup` again replaces the old schedule, so you won't get duplicates.

## Author

Cindy Ashley, IT Support and Operations Officer. Part of my product operations portfolio: https://cindyashley-ke.github.io/
