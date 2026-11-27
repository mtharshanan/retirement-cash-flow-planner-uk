# UK Retirement Cash Flow Planner

A Claude plugin that builds a personalised UK retirement plan as an Excel workbook. Every
tab is driven by formulas from 1 Assumptions tab, so the plan recalculates when any input
changes, including the last day of work, so you can test stopping earlier.

## What it does

1. Asks 6 quick choices in one message: real plan or test, single or couple, tax region,
   annuity / drawdown / mix / compare, final salary pension, and whether the home passes
   to children or grandchildren.
2. Sends a Word questionnaire tailored to those choices (a "Person 1" and "Person 2"
   column for couples), with numbered questions (A1, B2 ... the same on every form), tick boxes, required questions marked
   and defaults shown. Fill it in on screen, or print it and attach a scan. Pension
   statements and payslips can be attached too. The questions can be put in the chat
   instead, on request.
3. Reads the answers back in a short table and builds only after they are confirmed.
4. Builds the workbook with scripts, recalculates it, checks every formula, and hands
   over the file with a short summary. For a mix, the workbook sizes the annuity itself
   to cover essential spending (or another target), and resizes it whenever an input
   changes, such as the last day of work.

## The workbook

| Tab | What it shows |
|---|---|
| Cover | Key figures and milestones |
| Assumptions | Every input: dates, pots, contributions, annuity purchases, purchased life annuity, drawdown method, UK rules |
| Pre-Retirement | Working years only: today's balances and contributions carried forward to the last day of work |
| Phase Plan | Income, tax, spending and lump sums for each tax year (6 April to 5 April) |
| Tax Calculator | Income tax and National Insurance per person, including savings income |
| Pensions & Annuities | Up to 3 pots and 3 annuity purchases per person, Lump Sum Allowance |
| Drawdown & ISA | Drawdown with a year-by-year override row, ISA and cash balances |
| Net Worth | Wealth, guaranteed income, indicative inheritance tax |
| Comparison | Your plan against drawdown only, annuity only (level and rising), and lower or higher annuity rates |

Every workbook comes with a Word user guide, `Retirement-Plan-Workbook-Guide.docx`: the key
input cells, where to read each result, and step-by-step tasks such as testing an earlier last
day of work or a redundancy, finding the highest affordable spending, adding a one-off cost,
entering a real annuity quote and the yearly April update.

Annuity options: lifetime or fixed-term (with maturity amount), level or rising (3%, 5%,
inflation-linked), take or forgo the 25% tax-free cash, guarantee period, value
protection, joint life, enhanced rates, quoted rates, staged purchases, and a purchased
life annuity bought with the tax-free cash. Tax-free cash can also be taken early from any
pot, up to 3 times per pot, while the rest stays invested in drawdown. Order of spending,
chosen separately for before and after the State Pension: pensions first (default), cash and ISAs first, or pension up
to the personal allowance (before) or the basic-rate band (after), then cash and ISAs.
Pensions are always used once cash and ISAs run out. The plan runs to age 100 and reports at a
chosen planning age.

### Limitations

The workbook simplifies some rules, so read the results with these in mind:

- Earnings are taxed in full, and the first year's tax is approximate when the plan starts
  part-way through a tax year.
- Redundancy pay, the Money Purchase Annual Allowance and the higher pensioner personal
  allowance to April 2030 are not modelled.
- Rental income gets no finance cost relief; other assets grow at a fixed rate with no
  capital gains or dividend tax.
- Automatic annuity sizing covers the lifetime purchases in 1 tax year, and annuity rates are
  indicative until real quotes are obtained.
- Deaths are not modelled (no survivor scenario), and inheritance tax is indicative: no gifts,
  trusts, reliefs or 36% charity rate.
- Care costs are included only if entered as spending or one-off costs.

The Workbook Guide lists them in full (section 1.1).

## Installation

**claude.ai or the Claude desktop app:** Customize › Plugins › Add, then either
**Add marketplace** with `mtharshanan/retirement-cash-flow-planner-uk`, or
**Upload plugin** with a `.zip` of this folder. Then turn on
**Settings › Capabilities › Create and edit files**. Turning on "Use the internet while
making files" lets Claude check the current year's tax rules.

**Claude Code (terminal):**

```
/plugin marketplace add mtharshanan/retirement-cash-flow-planner-uk
/plugin install retirement-cash-flow-planner-uk
```

The bundled `scripts/check_workbook.py` recalculates the workbook with LibreOffice, so
Claude Code needs LibreOffice installed.

## Usage

> "Build me a UK retirement plan."

Claude asks the 6 choices, sends the questionnaire, confirms the answers and produces a
downloadable `.xlsx` file. Answering the 6 choices in the first message saves a step.

## Important

This produces a planning model, not regulated financial advice. Annuity rates in the
workbook are indicative until replaced by real quotes, and tax rules change every April.
Review any plan with a regulated financial adviser before acting on it.

## Licence

MIT — see [LICENSE](LICENSE).

## Credits

Created by Vithy Tharan. Published by Mahendra Tharshanan, whose US Retirement Cash Flow Planner inspired it.
