# UK Retirement Workbook Architecture

Formulas flow one way: **Assumptions → everything else**, through defined names. Plan tabs
share the same columns: column B is the first plan tax year (`StartYr`), each column to the
right is the next tax year. Row 3 holds the tax year's starting calendar year (2035 =
6 April 2035 to 5 April 2036); row 2 shows it as "2035/36".

## Tabs

| Tab | Content |
|---|---|
| Cover | Key figures (from Comparison column B), milestones, guide, legend |
| Assumptions | Every input and rule; blue = input, yellow = update each April |
| Pre-Retirement | Working years only: balances from the valuation date to the plan start, one column per tax year, including any early tax-free cash and the Lump Sum Allowance; columns from the plan start are blank and grey (retirement years are on Phase Plan and Drawdown & ISA) |
| Phase Plan | Income by source, income tax, National Insurance, spending, surplus, lump sums, shortfall |
| Tax Calculator | Per person: non-savings and savings income, personal allowance taper, Scottish or rest-of-UK bands, starting rate for savings, personal savings allowance, property and savings rates from 2027, National Insurance |
| Pensions & Annuities | Per person: Lump Sum Allowance, pots A–C, drawdown fund, drawdown split, 3 annuity purchases, purchased life annuity |
| Drawdown & ISA | Drawdown method, hidden solver rows (expand with +), **shaded override row per person**, household ISAs and cash |
| Net Worth | Assets, guaranteed income, tax-free cash, indicative inheritance tax, chart |
| Comparison | 10 measures × 6 strategies |
| Scn_* (hidden) | Full recalculation of the plan for each comparison strategy |

## Assumptions — defined names

Person names end in `_1` (You, column B) or `_2` (Partner, column C). Every label for one
person is a formula on `Name_1` or `Name_2` ("Alex — State Pension"; "You — …" and "Partner — …"
until names are entered). Pot names end in
`_n_X` (X = A, B, C); annuity slots in `_n_k` (k = 1, 2, 3).

- **About you:** `Name`, `Inc` (1/0), `Birth`, `BirthM`, `PlanAge` (reporting age),
  `AccAge`, `AccYr`*, `SPA`, `SPAm`, `Defer`, `SPDate`*, `SPYr`*, `SPFrac`*, `SPFcst`,
  `SPAmt`*, `DB`, `DBAge`, `DBIdx`, `RentShare`, `Oth`, `OthEnd`, `LSAUsed`;
  household `FirstSPYr`*, `AllAccYr`*.
- **Work and pots:** `ValDate` (date), `StopDate_n` (date, last day of work), `Salary_n`,
  `SalG_n`; per pot `PotName`, `PotVal`, `PotMth` (£/month paid), `PotRelief` (25% for
  relief at source), `PotEe`, `PotEr` (% of pay), `PotBasis` ("Full salary" or
  "Qualifying earnings"), early tax-free cash `EYr_n_X_j` (tax year) and `EPct_n_X_j` (% of the
  part not yet crystallised), j = 1–3, `PotPS`* (value at plan start); `ISAVal`, `ISAAdd`, `CashVal`,
  `CashAdd`, `ISAStart`*, `CashStart`*.
- **Household:** `StartYr`* (tax year containing the day after the first stop date),
  `BaseYr`* (tax year of `ValDate`; "today's terms" base), `FirstFrac`* (share of the first
  plan year modelled: valuation date to 5 April when `StartYr` = `BaseYr`, otherwise 1), `HorizonAge` (100),
  `ReportYr`*, `EndYr`*, `Region`, `Spend`, `EssSpend` (essential part; default for `AnnTarget`), `Infl`, `SpendAge`, `SpendChg`, `MortPay`,
  `MortEnd`, `MortBal`, `Rent`, `RentG`, `GrowPen`, `GrowISA`, `GrowCash`, `Buffer`,
  `MoveCash`, `SPUp`, `Home`, `HomeG`, `HomeDesc`, `Other`, `OtherG`, `OOYr_j`,
  `OOAmt_j` (j = 1–3).
- **Order of spending:** `DrawPre` (before) and `DrawPost` (after each person's State Pension
  starts): "Pensions first", "Cash and ISAs first", "Pension to personal allowance", "Pension
  to basic-rate band", "Custom target" (uses `Target_n`), "Fixed amount" (uses `Fixed_n`). The
  questionnaire offers the first 3 of each; the last 2 are for people editing the workbook.
- **Annuities:** see `annuities.md`. `AnnMode` ("Fixed %" or "Automatic") and `AnnTarget`
  (after-tax target in today's money, formula default `=EssSpend`, may be overwritten);
  the sizing rows sit at the top of Pensions & Annuities (solver rows hidden).
  Rate table: `RateTbl` (ages 55–75 × Level, 3%, 5%, Inflation-linked; 80 and 85 extrapolated)
  and `RateSource` (its source and date); replace both together. Comparison settings: `RateMult`, `RateLow`,
  `RateHigh`, `CmpRise`, `CmpYr_n` (formula default; may be overwritten).
- **Rules:** `PA`, `Taper`, `FreezeEnd`, `ThrIdx`, `rUK_Band1/2`, `rUK_Rate1–3`, `PropUp`,
  `PropYr`, `Scot_Band1–5`, `Scot_Rate1–6`, `Sav_Rate1–3`, `SavUp`, `SavUpYr`, `SRS`,
  `PSA1`, `PSA2`, `NI_PT`, `NI_UEL`, `NI_R1`, `NI_R2`, `QEL`, `QEU`, `TFCPct`, `LSA`,
  `ISAAllow`, `DeferRate`, `NRB`, `RNRB`, `RNRBTaper`, `IHTRate`, `PenIHTYr`.

\* = formula; do not overwrite (except `CmpYr_n`).

## Calculation order within a year (no circular references)

Part-year first column: when the plan starts in the tax year of the valuation date, the row
"Share of the tax year modelled" (Phase Plan) holds `FirstFrac` in the first column. Spending,
mortgage, State Pension, defined benefit, annuity, rental and other income, investment growth, cash
interest, and the tax and National Insurance thresholds (personal allowance, bands, starting rate
for savings, personal savings allowance) are scaled by it. Earnings and contributions already run
from the valuation date. One-off costs and lump sums are not scaled.

1. Pots start = last year's end. Early tax-free cash first: the chosen % of the part not yet
   crystallised moves into drawdown, 25% of it is paid into cash and 75% stays in the pot as
   crystallised (the Pre-Retirement tab does the same before the plan starts). Annuity
   purchases are then taken from the rest of the pot; their tax-free cash applies only to the
   share not yet crystallised. Tax-free cash is capped by the Lump Sum Allowance left.
   Drawdown takes the drawdown fund first, then crystallised parts (fully taxable), then the
   rest of the pots (25% tax-free).
2. Annuity incomes, State Pension (part-year in the first year), defined benefit, earnings
   (part-year while working), rent, other income.
3. Drawdown: the chosen method, unless the override row holds a number; capped by the
   money available and zero before the access year. Whatever the order, pensions cover any need
   that cash above the buffer and ISAs cannot (including one-off costs). The solver uses 5 Newton steps to
   find the gross withdrawal whose after-tax value covers the spending gap; it ignores
   savings and property tax, so any small difference comes from cash.
4. Tax and National Insurance on the year's income; cash interest is earned on the
   start-of-year balance.
5. Net cash flow = net income − regular spending + tax-free cash − purchased life annuity
   purchases − one-off spending. A surplus goes to ISAs (allowance) then cash; a deficit is
   covered from cash above the buffer, then ISAs, then the buffer; the rest is an
   unfunded shortfall.

## Changing the structure

Edit `scripts/build_template.py`, not the workbook: the comparison strategies are built
from the same engine code, so a change made there reaches every strategy. Rebuild, set
the inputs again and rerun `check_workbook.py`.
