# Questionnaire answers → workbook inputs

Each question has a fixed ID, shown in the "No." column of every form (A1, B2, C5 ...) and used
in the read-back. IDs never change; they skip where a question does not apply. `_n` = 1 for person 1, 2 for the partner.
On a scanned paper form or answers typed in the chat, match by question text.

## The 6 decisions

| Decision | Input |
|---|---|
| 2a just me / 2b couple | `Inc_2` = 0 / 1 |
| 3a / 3b | `Region` = "Rest of UK" / "Scotland" |
| 4a–4d | Strategy settings: see SKILL.md Step 6 |
| 6a / 6b | `HomeDesc` = "Yes" / "No" |

## About you

| ID | Input | Notes |
|---|---|---|
| A1 | `Birth_n`, `BirthM_n` | |
| A2 | `StopDate_n` ("YYYY-MM-DD") | Already retired: the actual last day |
| A3 | `SPFcst_n` = £ a week × 52 | |
| A4 | `SPA_n`, `SPAm_n` | Default 67 for births 6 March 1961 to 5 April 1977; earlier births: check gov.uk |
| A5 | `PlanAge_n` | |
| A6 | `Salary_n` | 0 if not working |
| A7 | `SalG_n` | |
| A8 | `Oth_n` (today's money), `OthEnd_n` | |

## Pension pots (pot 1 = A, pot 2 = B, pot 3 = C)

| ID | Input | Notes |
|---|---|---|
| B1, B5, B9 | `PotName_n_X` | |
| B2, B6, B10 | `PotVal_n_X`; `ValDate` | Statement dates differ: use the latest as `ValDate` and say so |
| B3, B7, B11 | `PotMth_n_X`; `PotRelief_n_X` | 0.25 when the provider adds relief (most SIPPs and personal pensions); 0 when gross. "Not sure": check a payslip or statement; net pay workplace schemes = 0 |
| B4, B8, B12 | `PotEe_n_X`, `PotEr_n_X`, `PotBasis_n_X` | A payslip shows the basis: % of full pay or of pay between £6,240 and £50,270 |
| B13 | `LSAUsed_n` | |
| B14–B16 | `DB_n`, `DBAge_n`, `DBIdx_n` | |
| B17 | `EYr_n_X_j`, `EPct_n_X_j` | Early tax-free cash. Pot 1/2/3 = X A/B/C; j = 1–3, the events for that pot in date order (at most 3 per pot). "2028" = the 2028/29 tax year; a date = the tax year containing it. % = share of the part of the pot not yet crystallised (100% = all the rest). Not applied before `AccYr_n`. "Not sure" or "No": leave all at 0 and mention the guide's task in the handover |

## Annuity (slots `_n_k`, k = 1–3; one pot per slot)

| ID | Input | Notes |
|---|---|---|
| C1 | `APot_n_k`, `APct_n_k`; `AnnMode`, `AnnTarget` | 4a: fixed %, default 100% of each pot. 4c/4d: 100% as the maximum, `AnnMode` = "Automatic", `AnnTarget` = the amount to cover (default essential spending) |
| C2 | `AnnTarget` | 4c/4d only. Essential spending: leave the formula default (`=EssSpend`). All spending: the `Spend` amount. A set amount: that amount (today's money) |
| C3 | `AYr_n_k` | An age → tax year = birth year + age − (1 if birth month is January to March) |
| C4 | `AType_n_k`, `ATerm_n_k`, `AMatUse_n_k` | `AMat_n_k` from a quote; otherwise keep 50% and say so |
| C5 | `AInc_n_k` | |
| C6 | `ATFC_n_k` | "Use only part of the pot" → `ATFC` = "Yes" and `APct` below 100% (ask how much if not stated) |
| C7 | `AGuar_n_k`, `AVP_n_k`; `AAdj_n_k` | Without a quote, standard adjustments: guarantee 5 years −1%, 10 years −3%; value protection −2% (added to C8) |
| C8 | `AJoint_n_k`; `AAdj_n_k` | Without a quote, standard adjustments: 50% −8%, 100% −15%, other shares in proportion (added to C7) |
| C9 | `AAdj_n_k` | Without a quote: roughly +5% to +15%; a quote is much better |
| C10 | `AQuote_n_k` | Income per £100,000 |
| C11 | `PLAAmt_n`, `PLAYr_n` | Year = the annuity purchase year |

## Drawdown, savings and spending

| ID | Input | Notes |
|---|---|---|
| D1 | `DrawPre` | "Pensions first" (default) / "Cash and ISAs first" / "Pension to personal allowance" |
| D2 | `DrawPost` | "Pensions first" (default) / "Cash and ISAs first" / "Pension to basic-rate band" |
| E1, E2 | `ISAVal`, `CashVal` | Sum the providers |
| E3 | `ISAAdd`, `CashAdd` | |
| E4 | `Buffer` | |
| E5 | `Spend` | **Required. Never estimate**; ask. Suggest a figure only if asked, and wait for agreement |
| E6 | `EssSpend` | Required for 4a, 4c, 4d |
| E7 | `SpendAge`, `SpendChg` | |
| E8 | `OOYr_j`, `OOAmt_j` | Today's money |
| E9 | `MortPay` = £ a month × 12, `MortEnd`, `MortBal` | |
| E10 | `Home` | |
| E11 | `Rent`, `RentShare_n` | Single form: the person's share only, so `RentShare_1` = 1 |
| E12 | `Other`, `OtherG` | Rental property equity (value − loan) is added to `Other`; growth combined with E13 by value; loan payments go in `MortPay` with E9 |
| E13 | `Other`, `OtherG` | An investment paying income: treat the return as growth and say so, or add it to `Oth_n` |
| E14 | — | Not modelled; 10% or more of the estate to charity cuts inheritance tax from 40% to 36%. Mention in the handover |
| E15 | judgement | |
| F1 | — | Read the attached documents; their figures override typed ones only when the person agrees |
