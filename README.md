# Chama calculator

An Excel workbook for a real savings group. Type in your members, what you pay and what your bank charges, and it shows what
each turn is worth, what a fair pot would be, and who still owes.

**[Download chama-calculator.xlsx](chama-calculator.xlsx)** and change the yellow cells.

![The first sheet](preview.png)

| Sheet | What it answers |
|---|---|
| **Chama** | What is each turn worth against a bank? What could be lost if people stop paying? What pot would be fair to everyone? |
| **Payments** | Who has paid, who is short, and by how much? |
| **Bank** | The working, month by month, so nothing is hidden |

With twelve members, KES 10,000 a month and Kenya's average 2024 bank rates, the first turn is worth about KES 9,258 and the
last costs about KES 6,454. A group could make it fair by growing the pot from KES 111,957 to 126,454 over the year.

## How it is built

- Every result is a live formula: 585 of them, no macros, nothing that needs a new version of Excel.
- [`build.py`](build.py) lays the workbook out, so every change to it can be seen and reviewed.
- The tests change the yellow cells, recalculate the workbook and compare all of it with a separate calculation in Python, for
  groups of 2, 8, 12 and 20.

The idea comes from my [SQL project](https://github.com/StacyJelagat/sql-portfolio), and the risk of people quitting from [this one](https://github.com/StacyJelagat/chama-default-risk).

## What this cannot say

- The chance of someone quitting is your guess. There is no public figure to use.
- It compares a chama with a bank account. It cannot price trust, discipline or company.
- The names and payments in it are examples.
