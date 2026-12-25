# Changelog

Changes since the first release, newest first. Each entry gives the problem that came up in everyday use and what changed to solve it.

## December 25, 2026

### The workbook on a phone
- **Problem:** Checking a budget or clearing the review queue away from a computer meant pinching and scrolling through a spreadsheet.
- **Change:** An API lets an iPhone web app use the workbook: month and year dashboards, review, transactions, categories and budgets, rules, imports, pay stubs, bank connections, the assistant, themes and options.
- **Design note:** The first version was a simplified summary. Everyday use showed that a different layout and different steps on the phone were harder to follow than the sheet, so each screen was rebuilt to match its tab or sidebar, with editing in the tables themselves.

### One set of rules for the sheet and the phone
- **Problem:** A second way in could easily drift from the first, with its own steps, wording and results.
- **Change:** Menu, sidebar and edit functions were split so that the spreadsheet and the API call the same code. One shared lock keeps edits, bank syncs and the phone from writing at the same time.

### Safe to use on a poor connection
- **Problem:** A phone can lose its connection after a change is sent but before the answer arrives.
- **Change:** Repeating a request applies it once, and a change based on an out-of-date value is turned away instead of overwriting the newer one.

## December 23, 2026

### Approve or group several transactions at once
- **Problem:** Clearing a long review queue, or putting a trip together, meant opening transactions one by one.
- **Change:** Rows in the Review list can be ticked, then approved or added to a new or existing group together. The group screen says before saving which picks will count as spending, which will be linked as repayments and which cannot join.

## December 22, 2026

### Review transfers and card payments
- **Problem:** Transfers and card payments were left out of the review queue to keep it short, so one filed in the wrong category was hard to find.
- **Change:** Review has two links: **Show reviewed** lists what is already approved, and **Show transactions** lists everything still waiting, transfers included. The everyday queue stays short.
- **Design note:** This began as a dropdown of filters, became a single toggle, and settled on two links that each do one thing.

## December 17, 2026

### Transaction groups
- **Problem:** The cost of a trip was scattered across flights, hotels, meals and rides, on different dates and in different categories.
- **Change:** Related transactions can be grouped under one named row with one category and one total. Each keeps its own date and merchant, and a repayment can be linked to one purchase or to the whole group.

### Rules for a single account
- **Problem:** The same merchant can mean different things on different accounts, such as a subscription on a card and a transfer from a bank account. One rule per merchant could not express that.
- **Change:** A rule can be limited to one account, and it wins over a general rule. The account is picked from a dropdown of accounts already in the workbook, or by choosing **This merchant from this account only** in Review.

### A clearer Budget card
- **Problem:** Spending and money set aside for savings or investments are different kinds of outflow, and a budget figure covering both was hard to act on.
- **Change:** The Budget card on each month tab compares spending with the expenses budget only.

## November 5, 2026

### Dates that stay corrected
- **Problem:** Banks often post a purchase days after it happened, sometimes in the next month, and a corrected date was replaced at the next sync.
- **Change:** A date changed by hand is kept through later syncs, while the amount and pending state still update. Dates can be edited in Review, and **Use bank date** restores the original.

### Repayments that follow their expense
- **Problem:** When an expense changed category, the repayment linked to it had to be moved separately to keep both totals right.
- **Change:** A linked repayment or refund always takes the category of its expense. Refund suggestions list purchases from the same merchant first, and transactions already reviewed can be reopened.

### An assistant that knows the whole workbook, in fewer words
- **Problem:** The assistant could not answer questions about rules, settings or bank connections, and its replies ran long.
- **Change:** It can read rules, settings, connection status and the log, and it answers concisely. API keys, bank access tokens and the web app URL remain out of its reach.

## October 10, 2026

### First release
- Bank sync through Plaid, and statement import from CSV, OFX, QFX and PDF files.
- Monthly dashboards, a year overview and budgets by category.
- Rules that learn from edits, a review queue, shared costs, pay stubs and estimated tax.
- An optional AI assistant, color themes and a read-only template that can be copied without a terminal.
