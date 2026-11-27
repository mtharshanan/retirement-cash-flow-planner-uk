# UK Tax and Pension Rules — tax year 2026/27

Checked November 2026, including the Budget of 28 October 2026. Update every April; confirm on gov.uk when web access is available.

## Income tax (rest of UK: England, Wales, Northern Ireland)

| Item | 2026/27 |
|---|---|
| Personal allowance | £12,570, reduced by £1 for every £2 of income above £100,000 |
| Basic rate 20% | first £37,700 of income above the allowance |
| Higher rate 40% | £37,701 to £125,140 |
| Additional rate 45% | above £125,140 |
| Threshold freeze | Extended to April 2031 (Autumn Budget 2025): 2030/31 is the last frozen year |
| Property income | From April 2027: 24% / 44% / 49% (Budget 28 October 2026; Scotland and Wales set their own) |
| Savings income | From April 2027: 24% / 44% / 49% UK-wide (Budget 28 October 2026); starting rate for savings 0% on first £5,000 |
| Dividends | 10.75% / 35.75% / 39.35%; dividend allowance £500 |

Source: gov.uk Income Tax rates and allowances; LITRG Budget 2025 summary.

## Income tax (Scotland, non-savings non-dividend income)

Bands are income above the personal allowance.

| Band | Rate | Income above the allowance |
|---|---|---|
| Starter | 19% | up to £3,967 |
| Basic | 20% | £3,968 to £16,956 |
| Intermediate | 21% | £16,957 to £31,092 |
| Higher | 42% | £31,093 to £62,430 |
| Advanced | 45% | £62,431 to £125,140 |
| Top | 48% | above £125,140 |

Source: gov.uk Income Tax rates and allowances. Savings and dividends use UK rates.

## Pensions

- **Normal minimum pension age:** 55, rising to 57 on 6 April 2028. Born on or after
  6 April 1973: 57. Born before 6 April 1971: 55. Born 6 April 1971 to 5 April 1973:
  transitional — money already in drawdown can still be taken, but nothing new can be
  moved into drawdown until 57 (per draft regulations). Some schemes give a protected
  pension age; check with the provider.
- **Tax-free cash:** normally 25% of each withdrawal (uncrystallised funds pension lump
  sum) or 25% when funds move into drawdown, capped by the **Lump Sum Allowance of
  £268,275** per person. The model treats every drawdown withdrawal from the part of a pot
  not yet crystallised as 25% tax-free until the allowance is used. Early tax-free cash
  (`EYr_n_X_j`, `EPct_n_X_j`, up to 3 times per pot) takes 25% of a share of that part as a
  lump sum into cash; the other 75% stays in the pot as crystallised and is drawn first, fully
  taxable. Taking only tax-free cash does not trigger the Money Purchase Annual Allowance;
  taxable withdrawals do (£10,000 a year); the allowance is not modelled. When an annuity is bought, 25% of the amount used
  can be taken first as cash; if it is not taken then, it is lost for that money (AJ Bell,
  "How will I be taxed if I use my SIPP pot to buy an annuity?"). Annuity income is
  fully taxable.
- **No National Insurance** on pension income. No required minimum withdrawals.
- **Inheritance tax on pensions:** unused pension funds and most death benefits count
  towards the estate for deaths on or after 6 April 2027. Death-in-service benefits and
  dependants' scheme pensions are excluded. Separately, beneficiaries pay income tax on
  inherited pensions when the member dies at 75 or over.

Source: gov.uk policy paper "Inheritance Tax on unused pension funds and death benefits";
AJ Bell "Turning 55 before 2028?".

## State Pension

- Full new State Pension 2026/27: **£241.30 a week (£12,548 a year)**; 2027/28: £250.70 a week
  (£13,036.40 a year). The triple lock (highest of earnings growth, Consumer Prices Index (CPI)
  or 2.5%) applies until April 2030; from then the highest of CPI, 2.5% or the amount needed to
  keep the State Pension's value relative to earnings (gov.uk triple lock reform factsheet,
  2026). The model assumes 3% a year.
- Budget 28 October 2026: pensioners whose total income is no more than the full new State
  Pension get a higher personal allowance until 5 April 2030, so they pay no tax on it. Not
  modelled (a difference of under £500 a year).
- From 2027/28 the full new State Pension is expected to exceed the frozen personal
  allowance, so even a person with no other income may owe a little tax.
- State Pension age rises from 66 to 67 between April 2026 and April 2028; 67 for people
  born 6 March 1961 to 5 April 1977. No confirmed age for people born after April 1977.
- Deferral adds 1% for every 9 weeks (about 5.8% a year).
- Each person has their own State Pension; use each person's gov.uk forecast.

Source: Which? "New State Pension".

## Individual Savings Accounts (ISAs)

- Overall allowance **£20,000 per person per year**, unchanged.
- The planned cut of the cash ISA limit to £12,000 was scrapped in the Budget of 28 October
  2026: the limit stays £20,000 for all ISAs. The model treats ISA contributions as
  investment ISAs.
- ISA income and withdrawals are tax-free.

Source: gov.uk "Cash Individual Savings Account (ISA) limit reduction".

## Inheritance tax

- Nil-rate band £325,000 and residence nil-rate band £175,000 per person, frozen to
  April 2031 (Autumn Budget 2025); unused bands transfer to a surviving spouse or civil partner.
- The residence nil-rate band only applies when the home passes to **direct descendants**
  (children, stepchildren, adopted or foster children, grandchildren). Nieces, nephews and
  siblings do not qualify. It tapers by £1 for every £2 the estate exceeds £2,000,000.
- Rate 40% (36% when 10% or more of the net estate goes to charity).
- From 6 April 2027 unused pensions and pension death benefits (annuity guarantee
  payments, value protection, fixed-term maturity amounts) count, except when paid to a
  spouse, civil partner or charity.

## National Insurance and workplace pensions (2026/27)

- Employee Class 1: 8% on earnings between £12,570 and £50,270 a year, 2% above; none
  from State Pension age. Source: gov.uk Rates and allowances: National Insurance.
- Automatic enrolment qualifying earnings: £6,240 to £50,270, frozen for 2026/27.
  Nest and many workplace schemes apply contribution % to this band only.
  Source: gov.uk Review of the automatic enrolment earnings trigger and qualifying
  earnings band for 2026/27.

## Modelling simplifications to tell the person about

- When the plan starts in the tax year of the valuation date, the first year runs from the
  valuation date to 5 April: spending, income, growth, interest and tax thresholds are scaled by
  that share. Income received earlier in that tax year is not known, so the tax for that year is
  approximate.
- Ages are the age reached during the tax year; the State Pension is paid for part of the
  first year from the State Pension date (mid-month approximation).
- Earnings are taxed in full: pension contributions are not deducted from taxable pay.
- Cash interest is earned on the start-of-year balance and taxed as savings income;
  ISA growth is tax-free.
- General investment accounts are not modelled separately; add them to "Other assets".
- Rental income is taxed as non-savings income plus the property uplift; mortgage
  interest relief (20% credit) is not modelled.
- Deaths are not modelled; inheritance tax is shown as if the last death happened in each year.
- The cash buffer is not indexed. Thresholds rise with CPI after the freeze; nil-rate
  bands stay frozen.
