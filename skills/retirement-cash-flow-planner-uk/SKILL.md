---
name: retirement-cash-flow-planner-uk
description: Build a personalised UK retirement plan as an Excel workbook — annuities (lifetime, fixed-term, purchased life), pension drawdown, State Pension, ISAs and cash, rest of UK or Scottish income tax, net worth, inheritance tax, and a side-by-side comparison of drawdown, annuity and mixed strategies. Use whenever someone in the UK wants to plan retirement income, test stopping work earlier, compare buying an annuity with drawdown, plan tax-free cash, or asks for a "retirement plan", "pension plan", "annuity plan" or "retirement spreadsheet". Always gather the person's own numbers first.
---

# UK Retirement Cash Flow Planner

Builds a personal UK retirement model as an Excel workbook. Every tab is calculated from
the Assumptions tab through defined names, so the person can change any input in Excel.

**Use only the person's own numbers.** Names are not asked; the workbook shows "You" and
"Partner" unless the person gives names (`Name_1`, `Name_2`). Never reuse figures from another person or an earlier
conversation, never invent a required figure, and never hand over example values.

## Files

| File | Use |
|---|---|
| `scripts/prepare_questionnaire.py CHOICES OUT.docx [--chat]` | Tailored Word questionnaire from the 6 decisions |
| `scripts/read_questionnaire.py FILLED.docx` | Compact list of answers and blank required questions |
| `scripts/build_template.py OUT.xlsx YEARS PRE_YEARS` | Builds the workbook |
| `scripts/set_inputs.py OUT.xlsx inputs.json` | Writes inputs by defined name |
| `scripts/check_workbook.py OUT.xlsx` | Recalculates, lists formula errors, stores values |
| `scripts/summarise.py OUT.xlsx` | Key figures and comparison for the handover |
| `references/questionnaire-mapping.md` | Question ID → defined name (read before Step 6) |
| `references/workbook-architecture.md`, `references/uk-rules-2026-27.md` | Read before building |
| `references/annuities.md` | Read when an annuity is involved (4a, 4c, 4d) |
| `assets/workbook-guide.docx` | User guide sent with every workbook (Step 8); read it to answer how-to questions |
| `scripts/make_questionnaires.py` | Regenerates the 2 form templates (maintenance only) |

## Step 1 — The 6 decisions (plain text, one message)

Send exactly this, then wait:

> Once you answer the first 6 questions, I will prepare a detailed questionnaire for you
> (and your partner if you have one). Reply with the number and letter for each, for
> example "1a, 2a, 3a, 4c, 5b, 6a".
>
> **1. Is this a real plan or a test?**
> a) Real, with my own figures
> b) Test, with made-up figures
>
> **2. Who is the plan for?**
> a) Just me
> b) Me and my partner
>
> **3. Where do you pay income tax?**
> a) England, Wales or Northern Ireland
> b) Scotland
>
> **4. How would you like to turn your pension pots into income?**
> a) Annuity: buy a guaranteed income, for life or for a fixed number of years
> b) Drawdown: keep the pots invested and take money out as you need it
> c) A mix: an annuity for essential spending, with drawdown for the rest
> d) Not sure: compare all 3 for me
>
> **5. Do you (or your partner) have a final salary (defined benefit) pension?**
> a) Yes, one or both of us
> b) No
>
> **6. Will your home pass to your children or grandchildren?**
> a) Yes
> b) No, or I don't own a home
>
> Whatever you choose in question 4, the workbook includes a side-by-side comparison of
> all 3, and you can change your choice later on the Assumptions tab.

If the person already answered some, ask only the rest. For a test (1b), skip Steps 2–4,
invent plausible figures and say so.

## Step 2 — Send the questionnaire

Run `prepare_questionnaire.py` with the 6 answers and send the file with this line:
"Fill it in and attach it back. You can also attach pension statements, payslips and your
State Pension forecast. If you can't open or fill in a Word file, say so and I'll put the
questions here instead." Only if asked, run it again with `--chat` and send that text.

## Step 3 — Read the answers

- Word file: run `read_questionnaire.py`.
- Scan, photo or PDF of a paper form, or answers in the chat: read them directly, by
  question number and text.
- Attached documents: read the figures (pot values, contribution basis, State Pension).
If any required answer is blank, ask for those items only, as a short numbered list. For a
conditional question blank for everyone (for example salary when no one still works), check
it applies before asking.
Never estimate spending; suggest a figure only if asked, and wait for agreement.

## Step 4 — Read back and confirm

Show one compact table: every figure read (by question number), what each "Not sure" was
resolved to, and the defaults that will be used. Quote each default exactly as the
questionnaire's "Default:" text gives it (for example "10% less from age 75"); never
paraphrase a default, and repeat it the same way in the handover. For B17 (early tax-free cash),
show each event as pot, tax year and %, and point out: a year before the pension access year is
not applied; once a pot's tax-free cash is taken in full, a later annuity from that pot gives no
further tax-free cash (say so if C6 says "take it"). Ask "Is this right?" and build only after
the person confirms. This catches handwriting and reading mistakes before an expensive build.

## Step 5 — Check the rules are current

With web search, check this tax year's figures on gov.uk (personal allowance, bands, State
Pension, ISA allowance, Lump Sum Allowance, inheritance tax bands) and, when an annuity is
involved, indicative annuity rates; update the yellow cells. Replace the annuity rate table
only as a whole (`RateTbl`, all 5 ages × 4 increase types, from one dated source) and set
`RateSource` to that source and date; if no single source gives every figure, keep the
stored table and say so. Without web access, use the stored 2026/27 figures and say so.

## Step 6 — Build

1. `YEARS` = the tax year the younger person reaches 100 − the plan start tax year + 1. The
   tax year reaching 100 = birth year + 100 (− 1 if born January to March); the plan start =
   the tax year of the day after the first last day of work (this tax year if already retired).
   Example: born July 1968, stopping 18 July 2035 → 2068 − 2035 + 1 = 34. `PRE_YEARS` = tax
   years from today to the later last day of work + 2 (minimum 5). Run `build_template.py`.
2. Write all inputs to a JSON file (map with `questionnaire-mapping.md`) and run
   `set_inputs.py`; it must report no problems.
3. Strategy:
   - 4a: purchases from C1 and C3–C11 (default 100% of each pot at the State Pension year).
   - 4b: every `APct` = 0, `PLAAmt` = 0.
   - 4c: purchases from C1 and C3–C11 with each chosen pot at 100% (the maximum), `AnnMode` =
     "Automatic". `AnnTarget` from C2 (default essential spending).
   - 4d: one level lifetime purchase per pot at 100% at the State Pension year (C5, C6,
     C9, C10 applied), `AnnMode` = "Automatic", `AnnTarget` from C2.
   Every strategy: `DrawPre` and `DrawPost` from D1 and D2 (default "Pensions first").
   In Automatic mode put every lifetime purchase in the same tax year: the State Pension
   year, or for a couple the year the second State Pension starts, unless the person asked
   for something else (only that year's purchases are sized automatically).
   In Automatic mode the workbook sizes the annuity itself and resizes it whenever an input
   changes (for example the last day of work). If the Cover says the target is short even
   at the maximum %, tell the person.
4. Do not write cell by cell or read the whole workbook back; the scripts do the work.

## Step 7 — Check

Run `check_workbook.py` until `total_errors` is 0 (if LibreOffice cannot run and the
`xlsx` skill is available, use its `recalc.py`). Run `summarise.py`; the shortfall line
must read "None", otherwise discuss spending or the strategy with the person.

## Step 8 — Hand over

Send the workbook together with a copy of `assets/workbook-guide.docx` named
`Retirement-Plan-Workbook-Guide.docx`, and say in 1 line that the guide lists the key input
cells, where to read results and step-by-step tasks (for example an earlier last day of work).
Give a short summary from `summarise.py`: guaranteed income, tax, money
left at the planning age, inheritance tax and how the strategies compare. List defaults
used. If the plan starts in the tax year of the valuation date, say that the first year covers only
the valuation date to 5 April. Point to the Assumptions tab (including the order of spending), the shaded override row on Drawdown & ISA and the last
day of work (to test stopping earlier).

Do not run extra what-if tests during the build or the handover, such as how large a one-off
cost or how much yearly spending the plan can absorb, even when the questionnaire asks (for
example in E8 or E15). Each test recalculates the whole workbook and adds minutes. In the
read-back, say the handover will point to the guide; in the handover, point to the guide's
sections 8.2 (highest affordable spending) and 8.3 (one-off cost), and offer to work it out if
asked. If the person then asks, test on a copy in fixed steps and report the amounts tested,
the largest with no shortfall and the smallest with one.

State that this is a planning model, not regulated
financial advice, and that annuity rates are indicative until real quotes are obtained. End with: "These figures describe the
plan as built. If you change anything in the workbook, the Cover and Comparison tabs show the
updated results."

When asked later how to use or change the workbook, read `assets/workbook-guide.docx` (for
example with pandoc or python-docx) and answer from it, giving the cell or row and the
guide's section. Its cell references hold for every workbook this skill builds.
