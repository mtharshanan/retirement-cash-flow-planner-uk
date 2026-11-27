# Annuities — options and how to set them

Read this when the person chose an annuity (4a), a mix (4c) or "not sure" (4d).

The questions are in the questionnaire's Annuity section (IDs C1–C11; the short section
for 4d keeps C2, C5, C6, C9 and C10; C2, what the guaranteed income should cover, appears
only for 4c and 4d). `questionnaire-mapping.md` maps each answer to its input.

**Sizing a mix (4c, 4d):** set the chosen lifetime purchase slots at 100% of their pots
(the maximum) and `AnnMode` = "Automatic". In the first lifetime purchase year the workbook
scales those purchases by one common share so that the State Pension, any final salary
pension, any purchased life annuity and the annuities, after income tax, cover `AnnTarget`
(default: essential spending) in the first full year after every State Pension has started
(or the purchase year, if later). Each % is rounded up to a whole per cent. Later or
fixed-term purchases keep their fixed %, so in Automatic mode put every lifetime purchase
in the same year (for a couple, the year the second State Pension starts). The Cover shows the % used and whether the target
is covered; it resizes itself when any input changes.

## Setting the inputs (per person `_n`, purchase slot `_k` = 1, 2, 3)

| Choice | Defined names |
|---|---|
| Year, pot, % of pot | `AYr_n_k`, `APot_n_k` ("A", "B", "C"), `APct_n_k` (1 = 100%) |
| Type | `AType_n_k` = "Lifetime" or "Fixed-term"; `ATerm_n_k`; `AMat_n_k` (maturity, % of price); `AMatUse_n_k` = "Buy lifetime annuity" or "Move to drawdown fund" |
| Tax-free cash | `ATFC_n_k` = "Yes" or "No". To keep part of a pot invested, set `APct_n_k` below 100% |
| Increase | `AInc_n_k` = "Level", "3% a year", "5% a year", "Inflation-linked" |
| Rate | `AQuote_n_k` = income per £100,000 from a quote (0 uses the table); `AAdj_n_k` = adjustment (+ enhanced, − guarantee, protection or joint life) |
| Death benefits | `AGuar_n_k` years; `AVP_n_k` % of price; `AJoint_n_k` % to partner (reference only) |
| Purchased life annuity | `PLAYr_n`, `PLAAmt_n`, `PLAQuote_n`, `PLAInc_n`, `PLACap_n` (tax-free share), `PLAGuar_n` |
| Rate table | `RateTbl` (Assumptions, ages 55–85, 4 increase types); `FTRate` for fixed-term without a quote |

Each slot uses one pot; to buy from 2 pots in the same year use 2 slots. Purchases from
the same pot in the same year must not exceed 100% in total. Leave unused slots at
`APct` = 0.

Without a quote, use these standard adjustments (`AAdj`), added together when several apply, so
that the same answers always give the same plan: guarantee of 5 years −1%, 10 years −3%;
value protection −2%; joint life at 50% −8%, at 100% −15% (other shares in proportion).
Example: a 5-year guarantee with 50% joint life = −9%. Say in the read-back that these are
rough until replaced by a quote. If web search is available,
look up current indicative rates. Replace the table only as a whole (`RateTbl`: 5 ages × 4
types from one dated source) and set `RateSource`; if no single source gives every figure,
keep the stored table and say so.

## How the workbook treats them

- **Lifetime annuity:** income = price × rate for the age reached in the purchase year,
  rising each year by the chosen increase; paid for life. Income is taxable (non-savings).
- **Tax-free cash:** 25% of the part of the amount taken that is not yet crystallised
  (after early tax-free cash, `EYr`/`EPct`, part of a pot may already have had its tax-free
  cash), capped by the Lump Sum Allowance; it goes to cash, then ISAs (up to the allowance each year; spare cash above
  the buffer moves into ISAs if `MoveCash` = "Yes").
- **Fixed-term:** income for the term (from a quote, or level payments at `FTRate` that
  leave the maturity amount); the maturity amount then buys a lifetime annuity at the
  table rate for that age, or moves to a drawdown fund (fully taxable when withdrawn).
- **Purchased life annuity:** bought from cash, then ISAs; the capital part of each payment
  is tax-free, the interest part is savings income (personal savings allowance applies).
- **Inheritance tax:** guarantee payments still due, value protection and fixed-term
  maturity amounts count towards the estate from April 2027; a purchased life annuity's
  guaranteed payments always count. Beneficiaries are nominated with the provider; a will
  only decides when there is no nominee. Nieces and nephews are not direct descendants,
  so a home left to them gets no residence nil-rate band.
- **The model does not model deaths.** Joint-life and guarantee choices affect the rate
  (through a quote or `AAdj`) and the inheritance tax estimate only.

## Facts to share when relevant (checked November 2026)

- Indicative best rates, single life, £100,000, age 65 (Retirement Line, 1 October 2026):
  level £8,186; 3% rising £6,481; RPI-linked £6,001; 5% rising £5,307.
- Aviva, Scottish Widows and others offer rising annuities; Canada Life, Just and Aviva
  offer fixed-term annuities of 3 to 25 years; Legal & General 5 to 15 years.
- Buying an annuity cannot be undone. Compare quotes, for example with MoneyHelper's
  annuity comparison tool, or through a regulated adviser.
- Purchased life annuities: Canada Life sells them through advisers; rates are usually
  80% to 90% of pension annuity rates; a minimum of about £20,000 is common.
