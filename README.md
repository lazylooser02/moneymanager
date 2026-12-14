# Money Tracker

| File | Purpose |
|---|---|
| `index.html` | The whole app (UI, logic, logo embedded). Host it on GitHub Pages. |
| `Code.gs` | Apps Script backend. It builds one sheet per month in your Google Sheet. |
| `apple-touch-icon.png` (180px), `icon-192.png`, `icon-512.png`, `logo.svg` | Logo files. Put `apple-touch-icon.png` next to `index.html` too. |

## The Google Sheet
Each month gets its own tab, named like `2026 Jan` and `2026 Feb`. Columns:

`Date | Description | Category | Account | Type (income/out) | Amount | Bank 1 | Bank 2 | … | Cash`

- The balance columns show the running balance of every account after each transaction. Their names and number come from your accounts in Settings.
- The first row is the **Opening balance** (carried over from the previous month).
- The last rows are **Closing balance**, **Total income** and **TOTAL EXPENSE** for that month.
- Transfers between accounts (for example an ATM withdrawal) move money between balance columns and don't count as income or expense.
- Two extra tabs, `Data` and `Settings`, hold the app's records. The month tabs are rebuilt from them, so make changes in the app, not by editing the month tabs.

## Setup
1. Go to script.google.com, create a project and paste in `Code.gs`.
2. Run `setup()` and approve the permissions. It creates the Sheet and a random sync token.
3. Run `showToken()` and copy the token from the execution log.
4. Deploy → New deployment → Web app. Execute as **Me**. Who has access: **Anyone**. Copy the URL ending in `/exec`.
5. Publish `index.html` on GitHub Pages and open it in Safari.
6. Open **Settings → Google Sheet sync**, paste the URL and token, then tap **Save & sync**. If the Sheet is empty and the phone already has data, the app offers to upload it.
7. Share → **Add to Home Screen**.

Without a URL and token the app works on the phone only.

## Features
- **Home:** total balance, month income, total expense and net, a balance card for every account, budget progress and top spending categories.
- **Activity:** every transaction grouped by day, with filters (type, account, category), search, and a month total. Tap one to edit, duplicate or delete.
- **Add:** Expense, Income or Transfer, with the description remembered (it fills in category, account and amount next time).
- **Months:** previous and next arrows, plus a month picker. You can add entries to past months, and balances after them update.
- **Budgets:** an overall monthly limit and one per category, with warnings at 80% and when over.
- **Repeating transactions:** tick "Repeat every month" for rent, salary or subscriptions. They are added automatically each month, and deleting one skips only that month.
- **Insights:** spending by category, a daily spending chart, income versus expense for the last 6 months, biggest expenses, spending by account, average per day and savings rate.
- **Settings:** accounts and opening balances (add or rename), categories, budgets, currency symbol, CSV export (month or everything), JSON backup and restore.
- Amounts are in rupees (₹) with Indian digit grouping (for example ₹1,25,000.50). You can switch the symbol in Settings.
- Navy and royal-blue light theme with gold accents (different from the pink and purple of the other apps), colored category icons, a daily spending allowance when you set an overall budget, a bottom tab bar on the phone and a left sidebar on laptops, safe-area padding for iPhone, and offline use with changes queued until you're back online.

## Security
- The token is stored in the browser on each device. Anyone with it can read and change the Sheet data, so don't share it or commit it. Run `rotateToken()` to replace it.
- "Anyone" access is needed so GitHub Pages can reach the script. Every read and write needs the token.
- Don't put anything sensitive, like account numbers, in descriptions or notes.
