# Net worth dashboard

Turn a spreadsheet of account balances into a single self-contained HTML
dashboard. No server, no build step, no dependencies, no data leaving your
machine — the whole thing is one `.html` file you open by double-clicking.

You keep tracking balances in Excel (or Numbers, or LibreOffice) the way you
already do. This reads the workbook and renders it.

![The Overview tab: net worth, this month's money in and card spending, net worth over time, and where it sits](docs/overview.png)

<details>
<summary><b>See every tab</b> (all numbers are the invented sample data)</summary>

**Projection.** Where today's balances could be in 30 years, or by your retirement year, with an
estimate of each group's return from your own history.

![Projection tab](docs/projection.png)

**Goals.** An emergency fund held in two accounts, a trip, a car loan paid off by a date, a net worth
target, and a target mix of assets with how much to move to reach it.

![Goals tab](docs/goals.png)

**Transactions (beta).** Bank and card statements read in the browser, transfers between your own
accounts matched, categories and rules, and rent added once as a recurring transaction.

![Transactions tab](docs/transactions.png)

**Spending (beta).** Money in and card spending month by month, worked out from your balances.

![Spending tab](docs/spending.png)

**Accounts** and **Update balances.** Each account's details, and every snapshot, editable in the page
and written back to your workbook with **Save to workbook**.

![Accounts tab](docs/accounts.png)

![Update balances tab](docs/update-balances.png)

**Dark mode.**

![The Overview in dark mode](docs/overview-dark.png)

Remake these after a change with `python3 docs/make_screenshots.py` (uses the sample workbook only).

</details>

## Quick start

```bash
git clone https://github.com/sjojoa/networth-dashboard.git
cd networth-dashboard
python3 build_dashboard.py
open NetWorth_Dashboard.html      # or just double-click it
```

On macOS you can skip the command line from here on — see
[One-click refresh](#one-click-refresh-on-macos).

The repo ships with `NetWorthTracker.xlsx` — two years of **invented** weekly
data for three fictional people — so you can see the whole thing working before
pointing it at your own numbers. Regenerate it any time:

```bash
python3 make_demo_workbook.py                       # the shipped sample
python3 make_demo_workbook.py --scale 4             # a larger portfolio
python3 make_demo_workbook.py --weeks 260 --seed 3  # five years, different draw
```

| Flag | Effect |
|---|---|
| `--weeks N` | How many weekly snapshots (default 105, about two years) |
| `--seed N` | Change the random draw (default 7, so results are reproducible) |
| `--scale N` | Multiply every balance — the sample is deliberately modest |
| `--max-total N` | Fail if net worth would ever exceed N (off unless you pass it) |

These only shape the fabricated sample. **Nothing in the dashboard caps the
values it will display** — point it at a workbook of any size and it renders what
it finds.

**Requirements:** Python 3.6+. That's it — standard library only, so the
`python3` already on your machine will do, including the one Apple ships.

### One-click refresh on macOS

Skip the Terminal entirely after a one-time setup step.

**Once, to set it up:**

```bash
./launcher/build_launcher.sh
```

That compiles `Net Worth Dashboard.app` into this folder. You never need to run
it again.

**Every time after that: just double-click `Net Worth Dashboard.app`.** It checks
whether the spreadsheet changed since the last build, rebuilds only if it did,
and opens the dashboard in your browser. No commands, no Terminal.

So the day-to-day loop is: update balances in Excel → save → double-click the app.
Or add them in the dashboard itself and press **Save to workbook**; see
[Editing in the dashboard](#editing-in-the-dashboard).

Two notes:

- The first double-click may ask for permission to read the folder your
  spreadsheet is in (more likely if it's in iCloud, Dropbox or similar). Allow it
  once and it won't ask again.
- Keep the app next to the scripts. It finds its own folder at launch, so you can
  move or rename the directory without rebuilding.

On Windows and Linux there's no equivalent one-click wrapper — run
`python3 build_dashboard.py --if-needed` and open the HTML, or wire that pair into
a shortcut or shell alias.

## What you get

**A filter bar that scopes the whole page**

- **Range** — All · 1y · YTD · 180d · 90d · 30d · 7d · Custom. Snapshots are
  usually weekly, so a custom date that isn't a snapshot snaps *back* to the
  nearest one on or before it, and says so.
- **Owner** — everyone, or one person. Read from the spreadsheet's legend.
- **Values: $ / %** — one switch for every figure on the page (see below).
- **Closed accounts** — show or hide accounts you no longer hold.
- **Exclude** — leave chosen accounts out of every total, chart, debt ratio and
  the projection, with a box at the top to tick or untick them all; see
  [Excluding accounts](#excluding-accounts).
- **Table view** — every number in the workbook, for the current filters.

**A net worth chart you can put anything on**

Plot up to four series alongside — or instead of — net worth: individual
accounts, a total per person, or a total per category. Switch the net worth line
off and the smaller lines get the full axis. Hover for values at any snapshot, or
focus the chart and walk it with ← →.

Next to net worth: **money in**, **card spending** and **what's left after
spending** this month (beta, worked out from balances; hover the `?` on each).

**Then:** stat tiles per category · assets stacked by category over time ·
balances owed · debt-to-assets and debt-to-liquid ratios (hover the `?` for what
each counts) · each account's contribution to net worth over the range, with a dot
for each account's owner · and a card per account with its balance, change, share
and sparkline.

Light and dark themes, with the choice remembered.

**A Projection tab**

Starts from your latest balances and compounds three groups forward —
**Investments** (`Taxable investing`), **Retirement** and **Bonds** — each with
its own monthly contribution and average annual return (defaults 7% / 7% / 4%).
Cash, property, custom categories and debt are held at today's balance.

- **Set per account** — tick it on any group to give each of its accounts its
  own monthly contribution and return (say, a 401(k) with an employer match
  next to an IRA in bond funds). Each group switches independently; the rest
  keep one shared setting. Switching on starts every account at the group's
  return and an even share of its contribution, so nothing moves until you
  edit. Per-account settings stay with the account across owner views.
- **Increase contributions each year** — one checkbox for every contribution
  on the page, group and per-account alike. Each year's deposits are the
  previous year's plus the percentage you set (3% by default), stepping up
  once a year like a raise.
- **Model as a loan** — any loan except a credit card can be paid down month
  by month instead of held flat. Enter the **interest rate** and either your
  **monthly payment** (principal + interest only, not escrow) or the **years
  left**, plus any **extra principal** per month. It starts from the balance in
  your sheet, so it works at any point in the loan with no original loan amount
  needed. You see the payoff date, the interest still to pay, and what the
  extra payment saves; a payment too small to cover a month's interest is
  flagged. Fixed-rate loans only.
- **After payoff, invest the payment** — once a loan is paid off, its payment
  (plus any extra) becomes a monthly contribution to Investments, or another
  group or account you choose, from the following month. It stays at the old
  payment amount rather than rising each year, since it's money you were
  already spending. Change the extra payment to compare paying the loan down
  faster against investing sooner.
- **Property value change** — each Property account gets its own yearly rate:
  appreciation for a home, or a negative number for a car.
- Pick how many years to project, and switch between nominal dollars and
  **today's dollars** (deflated by the inflation rate you set).
- Tiles break the result into today's balance + contributions + loan
  principal paid down + growth, which always add up to the projected total.
- Hover the chart for any year; the table below lists every year.
- The Owner filter applies, and contributions are saved separately per owner
  view. Inputs are remembered in the browser, so rebuilding the dashboard keeps them.

Compounding is monthly, with contributions landing at month end. It's a
straight-line average-return model — real returns vary year to year, so treat
the output as a rough guide rather than a forecast.

**A Spending tab (beta)**

Month by month from your balances: card spending (every rise in a card's
balance from one snapshot to the next, so never negative), money in (the change
in cash accounts plus what was paid off on cards) and what's left, for every
month with a snapshot before it, plus complete-month averages. Click a month for
each account's part. A monthly **budget per credit card** runs from each card's
last payment, with a forecast to the next one. **Export summary** downloads the
monthly figures and the breakdown as a spreadsheet. Transfers between accounts
blur these figures, and the tab says so.

**A Transactions tab (beta)**

Add a bank or card statement as **CSV** or **OFX/QFX**. The browser reads it;
only each row's date, description and amount are kept, and long digit runs in
descriptions (card or account numbers) are cut to their last 4. CSV columns are
mapped once per layout and remembered. The account is picked from the
statement's last 4 digits or bank when they match one of yours, and every row
is shown before it's added. Adding the same statement again skips rows already
there (same account, date, amount and description). The same amount leaving
one account and arriving in another within a few days is matched as an
internal transfer and counted as neither income nor spending. Categories per
row, rules ("description contains *Whole Foods* → Groceries"), filters, search,
**Export CSV**, a check of each statement's ending balance against the snapshot
that day, and Delete per statement. PDF statements aren't read yet.

**+ Add transaction** types one in by hand (cash, a card you don't export), or
one that repeats every week, month or year, like rent or a subscription. A
recurring one is recorded as a transaction on each of its dates, up to today.
When a statement you upload for that account has the same amount within 3 days
of one, the statement's row replaces it and keeps its category, so nothing is
counted twice. The tab is a stand-alone look: nothing on it feeds the
Overview, Spending, Goals or Projection, which use your balance snapshots.

Transactions are saved to the workbook with **Save to workbook**, on a
**Transactions** sheet (one row each: date, account, description, amount,
category, kind, statement, recurring), a small **Statements** sheet (one row per
file added, plus one "Added by hand" per account) and a **Recurring** sheet (one
row per recurring transaction, with the last date already recorded). Rules and remembered CSV layouts are kept in this browser, like goals.

**Built but not thoroughly tested:** so far it has only been tried with made-up
statements like the one in `test/statements/`, so check each statement's
preview and compare totals with your bank's. The tab says so too.

**A Goals tab**

Savings goals (held in one or more accounts, each with its own amount set aside
or its whole balance, or in all cash accounts together), a debt paid off by a
date (using the Projection tab's loan model, or the goal's own monthly plan),
and a net worth target (using the projection). Each goal shows its progress,
target date, monthly plan and a status: on track, how much more a month it
needs, or reached. A plan can be split by person ("Building it together"), the
goal furthest behind gets a suggested monthly amount checked against your
average left after spending, and accounts holding goals show what's assigned
and what isn't. Every field in the goal form has a `?` that explains it.

Goals and card budgets are kept in this browser, like the Projection settings.
**Settings → Kept in this browser** backs them up to a file (with Projection
settings, exclusions and any changes not saved to the workbook yet) and
restores them, to move them to another browser or keep them safe.

### The $ / % switch

Percent means something specific to each chart, so each one says which in its
subtitle:

| Where | What `%` shows |
|---|---|
| Headline and stat tiles | Change over the range, percentage first |
| Net worth chart | Each line's change since the range started — so a $2k account and a $150k one are comparable on one axis |
| Assets by category | Each category's **share of total assets** (columns become 100% tall) |
| Balances owed | Each account's **share of everything owed** |
| Change by account | Each account's **own** percent change |

Anything starting at $0 in the range has no percentage; it drops out of that view
and the note names it. Account cards always show both, `▲ +$2,558.02 (+25.1%)`.

Amounts carry cents everywhere except axis labels, which stay rounded (`$150k`) —
those are a scale to read positions against, not a figure to reconcile.

## Your own data

Point it at any workbook:

```bash
python3 build_dashboard.py ~/Documents/MyTracker.xlsx
```

Or name yours `NetWorthTracker.xlsx` and drop it in this folder.

### Spreadsheet layout

| Row | Holds |
|---|---|
| 1 | **Legend** — one coloured cell per owner. The text is the name. |
| 2 | *(free)* |
| 3 | **Category** per account — optional, see below |
| 4 | **Headers** — `Date`, one column per account, then `Total` |
| 5+ | One row per snapshot: the date, then each balance |

Rules worth knowing:

- **Ownership comes from the header cell's fill colour**, matched against the
  legend in row 1. Colour a header like `User1`'s legend cell and that account is
  User1's. A legend entry with no accounts yet still shows in the Owner filter,
  greyed out, holding its colour.
- **The `Total` column is ignored.** Totals are recomputed from the accounts, so
  the dashboard can't drift from the underlying numbers. Anything to the right of
  `Total` is ignored too, so notes there are safe.
- **Liabilities are negative numbers.** They show in red, count against net
  worth, and appear in the "balances owed" chart as positive amounts so a shorter
  bar plainly means less debt.
- Snapshots don't have to be weekly or evenly spaced, or even in date order:
  they're sorted by date. Blank rows are skipped.
- **A blank cell means "not updated this time"**, so people can update on
  different schedules — one weekly, one monthly — on the same sheet. A blank
  carries the account's last entered balance forward (blanks before its first
  entry count as $0). The account card then says `Updated Jul 31`, and the
  table shows carried values in grey italics. A typed `0` is still a real $0.

### The Accounts sheet (optional)

A second sheet named **Accounts** holds what the balances sheet doesn't: one row
per account, matched by name, with any of these headings in row 1:

| Heading | Holds |
|---|---|
| `Name` | The account, exactly as in row 4 of the balances sheet |
| `Type` | `Cash`, `Bonds`, `Retirement`, `Taxable investing`, `Property`, `Other assets`, `Credit card`, `Loan` or `Mortgage` (or a category of your own). Used for the category when row 3 is blank |
| `Institution`, `Last 4`, `Notes` | Shown on the Accounts tab. Never the full account number |
| `Status` | `Open` or `Closed`. Blank: decided by the balances (see below) |
| `Credit limit`, `Interest rate` | For cards; the rate for cash and loans too |

The **Transactions**, **Statements** and **Recurring** sheets work the same way: written by
Save to workbook from the Transactions tab, and read back when the dashboard is
built.

You don't have to make it yourself: the dashboard writes it when you save
account details (see below).

### Editing in the dashboard

**Update balances** adds, changes and deletes snapshots, **Accounts** edits each
account's details, **Transactions** adds statements and their categories, and
**Settings → Closed and hidden accounts** keeps an account showing that the
rules would hide. Changes show at once and stay in
this browser until you press **Save to workbook** in the bar at the top:

- **Close the workbook in Excel first.**
- **Chrome and Edge** ask once for the folder the workbook is in, then save
  straight into it. The previous file is kept in a `Workbook backups` folder
  beside it, one copy per save.
- **Other browsers** download the updated workbook; put it in place of the old one.
- Then rebuild the dashboard (double-click the app, or run `build_dashboard.py`).
  Once it's built from the saved workbook, the changes are no longer kept
  separately. Until then, further edits wait, so nothing is saved twice.

Only the cells that changed are written: the balances sheet keeps its
formatting, formulas and anything else in it, and a new snapshot goes below the
last row with that row's formats and `Total` formula. If the workbook was
changed in Excel after the dashboard was built, saving stops and asks you to
rebuild first, so it never writes over your edits. Owners, their colours, new
accounts and the column order are still set in the workbook itself.

### Categorising an account

Four things are tried, in order:

1. **Row 3** — type the category above the account name. Anything you type
   works: `Cash`, `Bonds`, `Retirement`, `Taxable investing`, `Property`,
   `Liabilities` (or `Debt`), or something of your own like `Crypto`, which
   becomes a new category with its own colour, tile, chart segment and section.
2. **`CATEGORY_OVERRIDES`** in `build_dashboard.py`, for names no keyword catches.
3. **The account name.** `401k` `403b` `IRA` `Roth` `pension` → Retirement ·
   `brokerage` `taxable` `ETF` `crypto` → Taxable investing · `checking`
   `savings` `cash` `HYSA` → Cash · `bond` `treasury` → Bonds · `home` `car` →
   Property · `card` `loan` `mortgage` `debt` → Liabilities.
   Matching is whole-word, so `September bonus` doesn't become retirement.
4. **The sign.** A column that is never positive is treated as money owed.

Anything unmatched lands in "Other assets" and still appears everywhere.

### Retiring an account

Leave the column in place and enter `0` (or set it to `Closed` on the Accounts
sheet) — a blank won't do it, since blanks carry the last balance forward. After three consecutive `$0`
snapshots following a real balance, it's marked closed: it disappears from the
cards, table columns, change chart and series picker, but **keeps counting toward
every total for the period it existed**, so history never changes. The filter bar
grows a button to show them again, tagged with the date last held.

An account that has **never held a balance** is hidden by the same rule: once
it has sat at $0 for three snapshots, it moves behind that button, tagged
*Never funded*. The count starts from the first value you type in its column —
`0` included — not from the top of the sheet, so a column added to a workbook
with years of history isn't hidden the day you add it. A column with nothing
typed in it at all stays visible. Either kind comes back on its own the first
time you enter a balance.

A credit card paid off in full every month can look closed when it isn't. Set
it to `Open` on the Accounts sheet, or untick it in **Settings → Closed and
hidden accounts**, and it stays visible.

### Excluding accounts

Sometimes you want two answers: where you stand *with* a big debt, and where you
stand without it. Open **Exclude** in the filter bar and tick the accounts to
leave out — debts are listed first.

- Every figure on the page recalculates without them: the headline, tiles,
  charts, debt-to-assets and debt-to-liquid, and the Projection tab.
- Both answers stay on screen. The headline reads *Net worth · excluding
  Mortgage*, with *Including Mortgage: …* underneath, and the net worth chart
  adds a dashed line for the full figure.
- Excluded accounts keep their cards, dimmed and tagged *Excluded*, with an
  **Include** button to put them back. The note under the filter bar always
  says what's left out.
- Your choice is remembered in this browser, so it survives a rebuild.

Excluding is a view, not an edit — the workbook is never changed.

### Tracking a home and its mortgage

Give each property **two columns**: one for the home's value and one for what
you still owe on it.

| Column | Header example | What to enter |
|---|---|---|
| Value | `Home` | The price you bought at, in the first row. After that, leave it blank and update it only when you want to — after an appraisal, or once a year from a valuation site. |
| Debt | `Mortgage` | The balance owed, as a negative number, on your usual schedule. |

This works because a blank cell carries the last value forward: you enter the
purchase price once and the home holds that value every week until you change
it, while the mortgage tracks the weekly paydown. The home's card says when its value
was last entered (*Updated Oct 17, 2025*), so it's clear how fresh the figure is.

Names like `Home`, `House` or `Condo` land in **Property**, and anything with
`mortgage` in it lands in **Liabilities**, so you usually don't need row 3 —
type the category there if your names are unusual. Net worth then includes your
**equity** (value minus mortgage), and the Liabilities heading shows the
mortgage against your assets.

Three useful views with **Exclude**:

- **Nothing excluded** — net worth including your home equity.
- **Home and Mortgage excluded** — where you stand apart from the house. This
  is usually the number people mean by "without the mortgage".
- **Mortgage only** — counts the home as if it were paid off. It overstates
  what you have, so use it knowingly.

If you don't track the home's value at all, just exclude the mortgage.

On the Projection tab, tick **Model as a loan** on the mortgage to pay it down
month by month, give the home a **value change** rate, and optionally invest
the mortgage payment once it's paid off — see [A Projection tab](#what-you-get).

## How it works

```
NetWorthTracker.xlsx ─→ build_dashboard.py ─→ NetWorth_Dashboard.html
        ↑                     ↑                    (data baked in)
        │           template.html + model.js              │
        └──────────── Save to workbook ───────────────────┘
```

| File | Role |
|---|---|
| `build_dashboard.py` | Reads the workbook, classifies accounts, injects JSON into the template |
| `xlsx_reader.py` | Minimal `.xlsx` parser — an xlsx is a zip of XML, and this reads the few parts needed |
| `template.html` | All the layout, CSS and chart code, editing and Save to workbook. Edit this to change how it looks |
| `model.js` | The same rules as `build_dashboard.py` in JavaScript, so the page can redo them after an edit |
| `test/local_check.py` | Checks editing and Save to workbook in headless Chrome, with the sample workbook |
| `make_demo_workbook.py` | Generates the fabricated sample workbook |
| `NetWorth_Dashboard.html` | Generated output — don't edit by hand |
| `launcher/` | AppleScript source for the macOS one-click launcher, and its build script |

There's no dependency on `openpyxl` or any other package, which is what lets the
macOS launcher work with the system Python.

### A note on the chart colours

The palettes in `template.html` were checked against colourblind-separation and
contrast thresholds in both light and dark mode, and the **order** of the colour
slots is part of what keeps adjacent series distinguishable. If you change them,
change them as a set and re-check. The four-series cap on the chart is there for
the same reason: past that, hue stops being a reliable way to tell lines apart.

## Privacy

Everything runs locally. The generated HTML has no scripts from anywhere else, no
network calls, and no analytics — open it with the wifi off and it works
identically. Your balances only ever exist in your workbook, in the HTML file
next to it, and, for edits not yet saved to the workbook, in your browser's own
storage for this page. Don't commit the workbook or the HTML to a public repo.

## Licence

MIT — see [LICENSE](LICENSE).
