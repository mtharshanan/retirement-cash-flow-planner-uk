"""Build the UK retirement plan workbook (template or a person's plan).

Usage:
    python build_template.py OUTPUT.xlsx [YEARS] [PRE_YEARS]

YEARS      number of plan tax years (columns). Use 100 minus the younger person's
           age today, plus 1, so that any stop-work date up to now is covered. Default 45.
PRE_YEARS  number of tax years on the Pre-Retirement tab (today until the plan
           starts). Default 20.

Every input lives on the Assumptions tab and is referenced by a defined name.
Fill in a person's figures afterwards with set_inputs.py.
"""
import re
import sys
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule

OUT = sys.argv[1]
YEARS = int(sys.argv[2]) if len(sys.argv) > 2 else 45
PRE = int(sys.argv[3]) if len(sys.argv) > 3 else 20

# ------------------------------------------------------------------ styles
FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=14, bold=True)
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_NOTE = Font(name=FONT, size=9, italic=True, color="595959")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_RED = Font(name=FONT, size=10, bold=True, color="C00000")
FILL_HEAD = PatternFill("solid", start_color="1F3864")
FILL_SECTION = PatternFill("solid", start_color="D9E1F2")
FILL_YELLOW = PatternFill("solid", start_color="FFFF00")
FILL_TOTAL = PatternFill("solid", start_color="F2F2F2")
FILL_OVR = PatternFill("solid", start_color="FFF2CC")
THIN_TOP = Border(top=Side(style="thin", color="808080"))
GBP = '£#,##0;(£#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
YR = "0"
NUM = "0"
DATEF = "dd mmm yyyy"

wb = Workbook()
NAMES = {}


def add_name(ws, name, coord):
    col = "".join(c for c in coord if c.isalpha())
    row = "".join(c for c in coord if c.isdigit())
    ref = f"'{ws.title}'!${col}${row}"
    wb.defined_names[name] = DefinedName(name, attr_text=ref)
    NAMES[name] = ref


def add_range_name(ws, name, rng):
    a, b = rng.split(":")
    ca = "".join(c for c in a if c.isalpha()); ra = "".join(c for c in a if c.isdigit())
    cb = "".join(c for c in b if c.isalpha()); rb = "".join(c for c in b if c.isdigit())
    ref = f"'{ws.title}'!${ca}${ra}:${cb}${rb}"
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


# ------------------------------------------------------------------ shared formula snippets
def ty_of(date_expr):
    """Tax year (starting calendar year) that contains a date."""
    return f"(YEAR({date_expr})-IF({date_expr}<DATE(YEAR({date_expr}),4,6),1,0))"


def esc(t):
    return f'IF({t}="Level",0,IF({t}="3% a year",0.03,IF({t}="5% a year",0.05,Infl)))'


def tbl(age, t):
    """Indicative lifetime annuity rate (income per £1) for an age and increase type."""
    a = f"MIN(MAX({age},55),85)"
    i = f"MATCH({a},RateAges,1)"
    c = f"MATCH({t},IncTypes,0)"
    lo = f"INDEX(RateTbl,{i},{c})"
    hi = f"INDEX(RateTbl,MIN({i}+1,7),{c})"
    return f"(({lo})+(({hi})-({lo}))*({a}-INDEX(RateAges,{i}))/5)/100000"


def nstax(x, f):
    """Income tax on non-savings income x (rest of UK or Scottish), personal allowance taper included."""
    pa = f"MAX(0,PA*{f}-MAX(0,{x}-Taper)/2)"
    t = f"MAX(0,{x}-{pa})"
    ruk = (f"rUK_Rate1*MIN({t},rUK_Band1*{f})+rUK_Rate2*MAX(0,MIN({t},rUK_Band2*{f})-rUK_Band1*{f})"
           f"+rUK_Rate3*MAX(0,{t}-rUK_Band2*{f})")
    sc = (f"Scot_Rate1*MIN({t},Scot_Band1*{f})"
          f"+Scot_Rate2*MAX(0,MIN({t},Scot_Band2*{f})-Scot_Band1*{f})"
          f"+Scot_Rate3*MAX(0,MIN({t},Scot_Band3*{f})-Scot_Band2*{f})"
          f"+Scot_Rate4*MAX(0,MIN({t},Scot_Band4*{f})-Scot_Band3*{f})"
          f"+Scot_Rate5*MAX(0,MIN({t},Scot_Band5*{f})-Scot_Band4*{f})"
          f"+Scot_Rate6*MAX(0,{t}-Scot_Band5*{f})")
    return f'IF(Region="Scotland",{sc},{ruk})'


def workfrac(n, y):
    """Share of tax year y worked by person n (0 to 1)."""
    return (f"MAX(0,MIN(1,(MIN(DATE({y}+1,4,6),StopDate_{n}+1)-MAX(DATE({y},4,6),ValDate))/365))")


def salary(n, y):
    return f"Salary_{n}*(1+SalG_{n})^({y}-BaseYr)"


def contrib(n, X, y):
    sal = salary(n, y)
    base = f'IF(PotBasis_{n}_{X}="Qualifying earnings",MAX(0,MIN({sal},QEU)-QEL),{sal})'
    return (f"(PotMth_{n}_{X}*12*(1+PotRelief_{n}_{X})+(PotEe_{n}_{X}+PotEr_{n}_{X})*{base})"
            f"*{workfrac(n, y)}")


POTS = ("A", "B", "C")
EVENTS = (1, 2, 3)   # early tax-free cash events per pot


def early_pct(n, X, yr):
    """Share of the not-yet-crystallised part moved into drawdown in tax year yr (max 100%)."""
    return "MIN(1," + "+".join(f"IF(EYr_{n}_{X}_{j}={yr},EPct_{n}_{X}_{j},0)" for j in EVENTS) + ")"
SLOTS = (1, 2, 3)
PERS = (1, 2)

# ================================================================== ASSUMPTIONS
A = wb.active
A.title = "Assumptions"
A["A1"] = "ASSUMPTIONS & INPUTS — every other tab is calculated from this page"
A["A1"].font = F_TITLE
A["A2"] = ("Blue text = input · Yellow fill = check or update every April · Black = formula · Green = from another tab. "
           "Money in £. 'Today's terms' = prices in the tax year of the valuation date. "
           "Tax year 2035 means 6 April 2035 to 5 April 2036.")
A["A2"].font = F_NOTE
arow = [4]
VALIDATIONS = {}


def dv_list(options):
    key = options
    if key not in VALIDATIONS:
        dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
        A.add_data_validation(dv)
        VALIDATIONS[key] = dv
    return VALIDATIONS[key]


HEAD_RE = re.compile(r"^(\s*)(YOU|PARTNER)(?: — (.*))?$", re.S)
PERSON_RE = re.compile(r"^(\s*)(Your|You:|You —|Partner:|Partner —|Partner)\s+(.*)$", re.S)


def person_label(label):
    """A label for one person becomes a formula that follows the name on Assumptions:
    "Your age" -> =Name_1&" — age" (shows "You — age" until a name is entered)."""
    u = HEAD_RE.match(label) if isinstance(label, str) else None
    if u:  # section headings in capitals: "YOU — POT A" -> =UPPER(Name_1)&" — POT A"
        n = 1 if u.group(2) == "YOU" else 2
        pre = f'"{u.group(1)}"&' if u.group(1) else ""
        rest = f'&" — {u.group(3).replace(chr(34), chr(34) * 2)}"' if u.group(3) else ""
        return f"={pre}UPPER(Name_{n}){rest}"
    m = PERSON_RE.match(label) if isinstance(label, str) else None
    if not m or m.group(3).startswith("plan"):
        return label
    n = 1 if m.group(2).startswith("You") else 2
    rest = m.group(3).replace('"', '""')
    pre = f'"{m.group(1)}"&' if m.group(1) else ""
    return f'={pre}Name_{n}&" — {rest}"'


def a_section(title, person=True):
    r = arow[0]
    heads = ("=Name_1", "=Name_2", "Notes and sources") if person else ("Value", "", "Notes and sources")
    A.cell(r, 1, "  " + title).font = F_HEAD
    for i, h in enumerate(heads, start=2):
        A.cell(r, i, h).font = F_HEAD
    for i in range(1, 5):
        A.cell(r, i).fill = FILL_HEAD
    arow[0] += 1


def a_person(label, name, v1, v2, fmt, note="", yellow=False, formula=False, options=None):
    r = arow[0]
    A.cell(r, 1, label)
    for col, v, n in ((2, v1, 1), (3, v2, 2)):
        c = A.cell(r, col, v)
        c.number_format = fmt
        c.font = F_BASE if formula else F_INPUT
        if yellow:
            c.fill = FILL_YELLOW
        if options:
            dv_list(options).add(c)
        add_name(A, name.replace("#", str(n)) if "#" in name else f"{name}_{n}", c.coordinate)
    if note:
        A.cell(r, 4, note).font = F_NOTE
    arow[0] += 1


def a_hh(label, name, v, fmt, note="", yellow=False, formula=False, options=None, link=False):
    r = arow[0]
    A.cell(r, 1, label)
    c = A.cell(r, 2, v)
    c.number_format = fmt
    c.font = F_LINK if link else (F_BASE if formula else F_INPUT)
    if yellow:
        c.fill = FILL_YELLOW
    if options:
        dv_list(options).add(c)
    add_name(A, name, c.coordinate)
    if note:
        A.cell(r, 4, note).font = F_NOTE
    arow[0] += 1
    return c


def a_gap():
    arow[0] += 1


YESNO = ("Yes", "No")
INCT = ("Level", "3% a year", "5% a year", "Inflation-linked")

# ---- About you
a_section("ABOUT YOU")
r = arow[0]
A.cell(r, 1, "Name")
for col, v, n in ((2, "You", 1), (3, "Partner", 2)):
    A.cell(r, col, v).font = F_INPUT
    add_name(A, f"Name_{n}", A.cell(r, col).coordinate)
arow[0] += 1
a_person("Include in plan (1 = yes, 0 = no)", "Inc", 1, 1, NUM, "Set Partner to 0 for a single-person plan")
a_person("Birth year", "Birth", 1966, 1970, YR)
a_person("Birth month (1 to 12)", "BirthM", 5, 9, NUM, "Used for ages, pension access and the first State Pension year")
a_person("Planning age to report on", "PlanAge", 85, 85, NUM,
         "Results are shown at this age and at the plan's end age (Household section)")
a_person("Earliest pension access age", "AccAge", None, None, NUM,
         "Leave blank to work it out from the date of birth: born before 6 April 1971: 55; otherwise 57 "
         "(normal minimum pension age rises from 55 to 57 on 6 April 2028; births 6 April 1971 to "
         "5 April 1973 are transitional and use 57). Enter an age to override, e.g. a protected pension age "
         "confirmed by the provider.", yellow=True)
_acc = ("IF(AccAge_{n}=\"\",IF(OR(Birth_{n}<1971,AND(Birth_{n}=1971,BirthM_{n}<4)),55,57),AccAge_{n})")
a_person("Pension access tax year (calculated)", "AccYr",
         "=Birth_1+" + _acc.format(n=1) + "-IF(BirthM_1<4,1,0)",
         "=Birth_2+" + _acc.format(n=2) + "-IF(BirthM_2<4,1,0)", YR, formula=True)
a_person("State Pension age (years)", "SPA", 67, 67, NUM,
         "Check at gov.uk/state-pension-age. 67 for people born 6 March 1961 to 5 April 1977", yellow=True)
a_person("State Pension age (extra months)", "SPAm", 0, 0, NUM, "For ages such as 66 years and 10 months")
a_person("State Pension deferral (whole years)", "Defer", 0, 0, NUM, "Each year of deferral adds about 5.8%")
a_person("State Pension start date (calculated)", "SPDate",
         "=DATE(Birth_1+SPA_1+Defer_1,BirthM_1+SPAm_1,15)", "=DATE(Birth_2+SPA_2+Defer_2,BirthM_2+SPAm_2,15)",
         DATEF, formula=True, note="Mid-month approximation")
a_person("State Pension start tax year (calculated)", "SPYr",
         "=" + ty_of("SPDate_1"), "=" + ty_of("SPDate_2"), YR, formula=True)
a_person("Share of the first State Pension year paid (calculated)", "SPFrac",
         "=MAX(0,MIN(1,(DATE(SPYr_1+1,4,6)-SPDate_1)/365))", "=MAX(0,MIN(1,(DATE(SPYr_2+1,4,6)-SPDate_2)/365))",
         PCT, formula=True)
a_person("State Pension forecast (£/year, today's terms)", "SPFcst", 12548, 11200, GBP,
         "From gov.uk/check-state-pension. Full new State Pension 2026/27 = £241.30/week = £12,548/year; 2027/28 = £250.70/week = £13,036.40/year", yellow=True)
a_person("State Pension after deferral (calculated)", "SPAmt",
         "=SPFcst_1*(1+DeferRate*Defer_1)", "=SPFcst_2*(1+DeferRate*Defer_2)", GBP, formula=True)
a_person("Defined benefit (final salary) pension (£/year, today's terms)", "DB", 0, 6000, GBP, "0 if none")
a_person("Defined benefit pension start age", "DBAge", 65, 65, NUM)
a_person("Defined benefit indexation (%/year)", "DBIdx", 0.025, 0.025, PCT, "Scheme rule, e.g. CPI capped at 2.5% or 5%")
a_person("Share of rental income taxed on this person (%)", "RentShare", 0.5, 0.5, PCT,
         "Normally the ownership share. Rescaled automatically if a person is excluded")
a_person("Other taxable income after stopping work (£/year, today's terms)", "Oth", 0, 0, GBP,
         "e.g. consultancy or part-time work")
a_person("Other taxable income: last tax year received", "OthEnd", 2036, 2036, YR)
a_person("Lump Sum Allowance already used (£)", "LSAUsed", 0, 0, GBP, "Tax-free cash already taken from any pension")
a_hh("Household: first State Pension tax year (calculated)", "FirstSPYr",
     "=MIN(IF(Inc_1=1,SPYr_1,9999),IF(Inc_2=1,SPYr_2,9999))", YR, formula=True)
a_hh("Household: all pensions accessible from (calculated)", "AllAccYr",
     "=MAX(IF(Inc_1=1,AccYr_1,0),IF(Inc_2=1,AccYr_2,0))", YR, formula=True)
a_gap()

# ---- Work and pension pots
a_section("WORK, SAVINGS AND PENSION POTS TODAY (projected on the Pre-Retirement tab)")
a_hh("Valuation date of the balances below", "ValDate", datetime(2026, 11, 17), DATEF,
     "Date of the pension statements and balances")
a_person("Last day of work (change this to test stopping earlier)", "StopDate",
         datetime(2032, 3, 31), datetime(2034, 3, 31), DATEF,
         "The plan starts in the tax year containing the day after the first person stops work")
a_person("Salary (£/year, today)", "Salary", 48000, 32000, GBP)
a_person("Salary growth until stopping work (%/year)", "SalG", 0.025, 0.025, PCT)
for X in POTS:
    ex = {"A": ("[Pot A, e.g. SIPP]", 210000, 250, 0.25, 0, 0, "Full salary"),
          "B": ("[Pot B, e.g. workplace pension]", 55000, 0, 0, 0.05, 0.03, "Full salary"),
          "C": ("[Pot C]", 0, 0, 0, 0, 0, "Full salary")}[X]
    a_person(f"Pot {X}: name and provider", f"PotName_#_{X}", ex[0], "[Partner pot]" if X == "A" else "",
             "@", "Defined contribution pension (workplace, SIPP or personal)")
    a_person(f"Pot {X}: value on the valuation date (£)", f"PotVal_#_{X}", ex[1], 90000 if X == "A" else 0,
             GBP, yellow=True)
    a_person(f"Pot {X}: personal contribution you pay (£/month)", f"PotMth_#_{X}", ex[2], 0, GBP)
    a_person(f"Pot {X}: tax relief added to that contribution (%)", f"PotRelief_#_{X}", ex[3], 0, PCT,
             "25% if you pay net and the provider claims basic-rate relief (most SIPPs); 0% if already gross")
    a_person(f"Pot {X}: employee contribution (% of pay)", f"PotEe_#_{X}", ex[4], 0.05 if X == "A" else 0, PCT)
    a_person(f"Pot {X}: employer contribution (% of pay)", f"PotEr_#_{X}", ex[5], 0.03 if X == "A" else 0, PCT)
    a_person(f"Pot {X}: % applies to", f"PotBasis_#_{X}", ex[6], "Qualifying earnings", "@",
             "'Qualifying earnings' = pay between £6,240 and £50,270 (Nest and many workplace schemes)",
             options=("Full salary", "Qualifying earnings"))
    for j in EVENTS:
        a_person(f"Pot {X}: early tax-free cash {j}: tax year", f"EYr_#_{X}_{j}", 0, 0, YR,
                 "Tax year in which tax-free cash is taken from this pot without buying an annuity "
                 "(0 = none). 2028 = the 2028/29 tax year" if j == 1 else "")
        a_person(f"Pot {X}: early tax-free cash {j}: % of the part not yet crystallised", f"EPct_#_{X}_{j}", 0, 0,
                 PCT, "25% of that part is paid tax-free (within the Lump Sum Allowance) into cash; the rest stays "
                      "in the pot as crystallised and is fully taxable when drawn. 100% = all the rest"
                 if j == 1 else "")
    a_person(f"Pot {X}: value at plan start (calculated)", f"PotPS_#_{X}", None, None, GBP, formula=True)
a_hh("ISA balances on the valuation date (household, £)", "ISAVal", 45000, GBP, yellow=True)
a_hh("New ISA savings each year until the plan starts (£)", "ISAAdd", 0, GBP)
a_hh("Cash savings on the valuation date (household, £)", "CashVal", 25000, GBP, yellow=True)
a_hh("New cash savings each year until the plan starts (£)", "CashAdd", 0, GBP)
a_hh("ISA balances at plan start (calculated)", "ISAStart", None, GBP, link=True)
a_hh("Cash at plan start (calculated)", "CashStart", None, GBP, link=True)
a_gap()

# ---- Household & economic
a_section("HOUSEHOLD & ECONOMIC", person=False)
a_hh("Plan start tax year (calculated from the stop-work dates; not before the current tax year)", "StartYr",
     "=MAX(BaseYr," + ty_of("MIN(IF(Inc_1=1,StopDate_1,DATE(2200,1,1)),IF(Inc_2=1,StopDate_2,DATE(2200,1,1)))+1")
     + ")", YR, formula=True)
a_hh("Base tax year for 'today's terms' (calculated)", "BaseYr", "=" + ty_of("ValDate"), YR, formula=True)
a_hh("Share of the first plan year modelled (calculated)", "FirstFrac",
     "=IF(StartYr=BaseYr,MAX(0,MIN(1,(DATE(BaseYr+1,4,6)-ValDate)/365)),1)", PCT, formula=True,
     note="When the plan starts in the tax year of the valuation date: the part from that date to 5 April")
a_hh("Plan end age (lifelong income is shown to this age)", "HorizonAge", 100, NUM)
a_hh("Reporting tax year (calculated: planning age)", "ReportYr",
     "=MAX(IF(Inc_1=1,Birth_1+PlanAge_1-IF(BirthM_1<4,1,0),0),IF(Inc_2=1,Birth_2+PlanAge_2-IF(BirthM_2<4,1,0),0))",
     YR, formula=True)
a_hh("Plan end tax year (calculated)", "EndYr",
     f"=MIN(StartYr+{YEARS - 1},MAX(IF(Inc_1=1,Birth_1+HorizonAge-IF(BirthM_1<4,1,0),0),"
     f"IF(Inc_2=1,Birth_2+HorizonAge-IF(BirthM_2<4,1,0),0)))", YR, formula=True,
     note=f"The workbook has {YEARS} plan years; columns after this year are ignored in totals")
a_hh("Tax region", "Region", "Rest of UK", "@", "'Rest of UK' (England, Wales, Northern Ireland) or 'Scotland'",
     yellow=True, options=("Rest of UK", "Scotland"))
a_hh("Living expenses (£/year, today's terms)", "Spend", 32000, GBP, "Household spending excluding mortgage")
a_hh("Essential part of that spending (£/year, today's terms)", "EssSpend", 22000, GBP,
     "Food, bills, council tax, insurance, transport. Default target for automatic annuity sizing")
a_hh("Inflation (Consumer Prices Index (CPI), %/year)", "Infl", 0.025, PCT)
a_hh("Spending changes from your age", "SpendAge", 75, NUM, "Set the change to 0% to switch off")
a_hh("Spending change from that age (%)", "SpendChg", -0.1, PCT)
a_hh("Mortgage or loan payments (£/year)", "MortPay", 0, GBP)
a_hh("Last tax year of mortgage payments", "MortEnd", 2030, YR)
a_hh("Mortgage balance at plan start (£)", "MortBal", 0, GBP)
a_hh("Net rental income (£/year, today's terms)", "Rent", 0, GBP, "After letting costs; 0 if none")
a_hh("Rental income growth (%/year)", "RentG", 0.025, PCT)
a_hh("Pension investment growth (%/year)", "GrowPen", 0.05, PCT, "Nominal, after charges")
a_hh("Individual Savings Account (ISA) growth (%/year)", "GrowISA", 0.05, PCT)
a_hh("Cash savings interest (%/year)", "GrowCash", 0.035, PCT, "Interest is taxed as savings income")
a_hh("Minimum cash buffer (£)", "Buffer", 10000, GBP, "Cash is drawn down to this level before ISAs are used")
a_hh("Move spare cash above the buffer into ISAs each year", "MoveCash", "Yes", "@",
     "Uses any ISA allowance left after the year's surplus", options=YESNO)
a_hh("State Pension uprating (%/year)", "SPUp", 0.03, PCT,
     "Triple lock to April 2030; then the highest of inflation, 2.5% or keeping pace with earnings "
     "(gov.uk triple lock reform factsheet, 2026). Long-run assumption", yellow=True)
a_hh("Main home value (£, today)", "Home", 375000, GBP, "0 if renting")
a_hh("Main home growth (%/year)", "HomeG", 0.03, PCT)
a_hh("Home passes to children, stepchildren or grandchildren", "HomeDesc", "Yes", "@",
     "Only direct descendants get the residence nil-rate band; nieces and nephews do not", options=YESNO)
a_hh("Other assets value (£, today)", "Other", 0, GBP, "e.g. a business or partnership interest, gold")
a_hh("Other assets growth (%/year)", "OtherG", 0.0, PCT)
for j in (1, 2, 3):
    a_hh(f"One-off spending {j}: tax year", f"OOYr_{j}", 0, YR, "e.g. a car or home repairs; 0 = none" if j == 1 else "")
    a_hh(f"One-off spending {j}: amount (£, today's terms)", f"OOAmt_{j}", 0, GBP)
a_gap()

# ---- Drawing an income
DRAW_OPTS = ("Pensions first", "Cash and ISAs first", "Pension to personal allowance", "Pension to basic-rate band",
             "Custom target", "Fixed amount")
a_section("ORDER OF SPENDING: which money pays for spending first", person=False)
a_hh("Before the State Pension starts", "DrawPre", "Pensions first", "@",
     "Pensions first = draw only what spending needs after tax. Cash and ISAs first = pensions only once cash above "
     "the buffer and ISAs are used up. Pension to personal allowance = about £16,760 a year tax-free, the rest from "
     "cash and ISAs", options=DRAW_OPTS)
a_hh("After the State Pension starts", "DrawPost", "Pensions first", "@",
     "Pension to basic-rate band = draw up to the top of the 20% band (Scotland: the 21% band) each year. "
     "Whatever the order, pensions are used once cash and ISAs run out. Each person switches in the tax year "
     "their own State Pension starts; any year can be overridden on the Drawdown & ISA tab", options=DRAW_OPTS)
a_person("Taxable income to draw up to (£/year, option 'Custom target')", "Target", 50270, 30000, GBP,
         "Rises with thresholds after the freeze")
a_person("Fixed withdrawal (£/year, today's terms, option 'Fixed amount')", "Fixed", 10000, 5000, GBP)
a_gap()

# ---- Annuity purchases
a_section("ANNUITY PURCHASES (up to 3 per person; leave '% of pot' at 0% when not used)")
A.cell(arow[0], 1, ("An annuity converts part of a pension pot into a guaranteed income. Lifetime = for life; "
                    "Fixed-term = for a set number of years, then a maturity amount. Rates change daily: "
                    "replace the indicative table with a real quote (MoneyHelper annuity comparison tool or an adviser)."
                    )).font = F_NOTE
arow[0] += 1
a_hh("Annuity size", "AnnMode", "Fixed %", "@",
     "Fixed % = use each purchase's % of pot as entered. Automatic = in the first lifetime purchase year, scale the "
     "lifetime purchases made that year (their % becomes the maximum) so the State Pension, any final salary pension "
     "and the annuities, after income tax, cover the target below. Resizes itself when any input changes",
     options=("Fixed %", "Automatic"))
a_hh("Target guaranteed income after tax (£/year, today's terms; Automatic only)", "AnnTarget", "=EssSpend", GBP,
     "Formula default = essential spending; overwrite with another amount, e.g. full spending")
for k in SLOTS:
    dflt = (k == 1)
    a_person(f"Purchase {k}: tax year", f"AYr_#_{k}", 2033 if dflt else 0, 0, YR)
    a_person(f"Purchase {k}: from pot", f"APot_#_{k}", "A" if dflt else "A", "A", "@", options=POTS)
    a_person(f"Purchase {k}: % of that pot used", f"APct_#_{k}", 0.5 if dflt else 0, 0, PCT,
             "Purchases from the same pot in the same year must not add to more than 100%")
    a_person(f"Purchase {k}: type", f"AType_#_{k}", "Lifetime", "Lifetime", "@", options=("Lifetime", "Fixed-term"))
    a_person(f"Purchase {k}: fixed term (years)", f"ATerm_#_{k}", 5, 5, NUM, "Fixed-term only (3 to 25 years typical)")
    a_person(f"Purchase {k}: maturity amount (% of price)", f"AMat_#_{k}", 0.5, 0.5, PCT,
             "Fixed-term only: guaranteed amount at the end of the term, from the quote")
    a_person(f"Purchase {k}: at maturity", f"AMatUse_#_{k}", "Buy lifetime annuity", "Buy lifetime annuity", "@",
             options=("Buy lifetime annuity", "Move to drawdown fund"))
    a_person(f"Purchase {k}: take 25% tax-free cash first", f"ATFC_#_{k}", "Yes", "Yes", "@",
             "'No' buys a bigger annuity, but the tax-free cash on that money is lost for good", options=YESNO)
    a_person(f"Purchase {k}: yearly increase", f"AInc_#_{k}", "Level", "Level", "@", options=INCT)
    a_person(f"Purchase {k}: quoted rate (£/year per £100,000; 0 = table)", f"AQuote_#_{k}", 0, 0, GBP,
             "From a real quote. 0 uses the indicative table below")
    a_person(f"Purchase {k}: rate adjustment (%)", f"AAdj_#_{k}", 0, 0, PCT,
             "+ for an enhanced annuity (health or lifestyle); − for a guarantee, value protection or joint life")
    a_person(f"Purchase {k}: guarantee period (years)", f"AGuar_#_{k}", 0, 0, NUM,
             "Income continues to your nominated beneficiary until the period ends")
    a_person(f"Purchase {k}: value protection (% of price)", f"AVP_#_{k}", 0, 0, PCT,
             "On death, pays this % of the price less income already paid")
    a_person(f"Purchase {k}: partner's share after death (%)", f"AJoint_#_{k}", 0, 0, PCT,
             "Joint life (couples). Recorded for reference; reflect it in the rate or quote")
a_gap()

# ---- Purchased life annuity
a_section("PURCHASED LIFE ANNUITY (bought with your own money, e.g. the tax-free cash; amount 0 = not used)")
a_person("Tax year of purchase", "PLAYr", 0, 0, YR)
a_person("Amount used (£, paid from cash, then ISAs)", "PLAAmt", 0, 0, GBP)
a_person("Quoted rate (£/year per £100,000; 0 = estimate)", "PLAQuote", 0, 0, GBP)
a_person("Yearly increase", "PLAInc", "Level", "Level", "@", options=INCT)
a_person("Tax-free share of each payment (capital element, %)", "PLACap", 0.8, 0.8, PCT,
         "Set by HM Revenue & Customs from your age; the provider states it. About 77% to 85% at ages 65 to 70")
a_person("Guarantee period (years)", "PLAGuar", 0, 0, NUM)
a_hh("Estimate: purchased life annuity rate as % of pension annuity rate", "PLAPct", 0.85, PCT,
     "Usually 80% to 90% of a pension annuity rate")
a_gap()

# ---- Annuity rate table
a_section("INDICATIVE ANNUITY RATES (£/year per £100,000, single life, no guarantee)", person=False)
r0 = arow[0]
for i, h in enumerate(("Age", "Level", "3% a year", "5% a year", "Inflation-linked"), start=1):
    c = A.cell(r0, i, h)
    c.font = F_BOLD
add_range_name(A, "IncTypes", f"B{r0}:E{r0}")
rates = [(55, 7061, 5089, 3895, 4553), (60, 7469, 5633, 4453, 5089), (65, 8186, 6481, 5307, 6001),
         (70, 8952, 7471, 6291, 6949), (75, 10106, 8706, 7542, 8308)]
for i, rr in enumerate(rates):
    for j, v in enumerate(rr):
        c = A.cell(r0 + 1 + i, j + 1, v)
        c.font = F_INPUT if j else F_BASE
        c.number_format = GBP if j else NUM
        if j:
            c.fill = FILL_YELLOW
for i, age in enumerate((80, 85)):
    rr = r0 + 6 + i
    A.cell(rr, 1, age)
    for j in range(2, 6):
        L = get_column_letter(j)
        c = A.cell(rr, j, f"={L}{rr-1}+({L}{r0+5}-{L}{r0+4})")
        c.number_format = GBP
add_range_name(A, "RateAges", f"A{r0+1}:A{r0+7}")
add_range_name(A, "RateTbl", f"B{r0+1}:E{r0+7}")
A.cell(r0 + 1, 6, "Retirement Line best-buy tables, 1 October 2026").font = F_INPUT
add_name(A, "RateSource", f"F{r0 + 1}")
A.cell(r0 + 2, 6, ("Source of the rates above (update with the table). Ages 80 and 85 are extrapolated. "
                   "Inflation-linked = RPI-linked.")).font = F_NOTE
arow[0] = r0 + 9
a_hh("Fixed-term annuity interest rate (used when there is no quote)", "FTRate", 0.045, PCT, yellow=True,
     note="Assumption: income = level payments plus the maturity amount, at this rate")
a_hh("Annuity rate multiplier (1 = table or quote as entered)", "RateMult", 1, "0.00")
a_hh("Comparison: lower annuity rates (multiplier)", "RateLow", 0.8, "0.00",
     note="Purchases are years away, so rates are uncertain")
a_hh("Comparison: higher annuity rates (multiplier)", "RateHigh", 1.2, "0.00")
a_hh("Comparison: increase type for the rising annuity", "CmpRise", "3% a year", "@", options=INCT[1:])
a_person("Comparison: annuity-only purchase tax year", "CmpYr", "=MAX(StartYr,AccYr_1)", "=MAX(StartYr,AccYr_2)",
         YR, formula=True, note="Formula default; overwrite with a year to change")
a_gap()

# ---- Rules
a_section("UK TAX & PENSION RULES — tax year 2026/27 (update every April)", person=False)
rules = [
    ("Personal allowance (£)", "PA", 12570, GBP, "gov.uk Income Tax rates and allowances, 2026 to 2027"),
    ("Personal allowance taper starts at income of (£)", "Taper", 100000, GBP, "£1 lost for every £2 above"),
    ("Thresholds frozen up to and including tax year", "FreezeEnd", 2030, YR, "Frozen to April 2031 (Autumn Budget 2025)"),
    ("Threshold growth after the freeze (%/year)", "ThrIdx", 0.025, PCT, "Assumption: CPI"),
    ("Rest of UK: basic-rate band (£ of taxable income)", "rUK_Band1", 37700, GBP, ""),
    ("Rest of UK: higher-rate limit (£ of taxable income)", "rUK_Band2", 125140, GBP, ""),
    ("Rest of UK: basic rate", "rUK_Rate1", 0.20, PCT, ""),
    ("Rest of UK: higher rate", "rUK_Rate2", 0.40, PCT, ""),
    ("Rest of UK: additional rate", "rUK_Rate3", 0.45, PCT, ""),
    ("Property income rate increase (rest of UK)", "PropUp", 0.04, PCT, "24%/44%/49% from April 2027 (Budget 28 October 2026)"),
    ("Property income increase starts in tax year", "PropYr", 2027, YR, ""),
    ("Scotland: starter band top (£ of taxable income)", "Scot_Band1", 3967, GBP, "Bands above the personal allowance"),
    ("Scotland: basic band top", "Scot_Band2", 16956, GBP, ""),
    ("Scotland: intermediate band top", "Scot_Band3", 31092, GBP, ""),
    ("Scotland: higher band top", "Scot_Band4", 62430, GBP, ""),
    ("Scotland: advanced band top", "Scot_Band5", 125140, GBP, ""),
    ("Scotland: starter rate", "Scot_Rate1", 0.19, PCT, ""),
    ("Scotland: basic rate", "Scot_Rate2", 0.20, PCT, ""),
    ("Scotland: intermediate rate", "Scot_Rate3", 0.21, PCT, ""),
    ("Scotland: higher rate", "Scot_Rate4", 0.42, PCT, ""),
    ("Scotland: advanced rate", "Scot_Rate5", 0.45, PCT, ""),
    ("Scotland: top rate", "Scot_Rate6", 0.48, PCT, ""),
    ("Savings income: basic rate", "Sav_Rate1", 0.20, PCT, "UK-wide, also in Scotland"),
    ("Savings income: higher rate", "Sav_Rate2", 0.40, PCT, ""),
    ("Savings income: additional rate", "Sav_Rate3", 0.45, PCT, ""),
    ("Savings income rate increase", "SavUp", 0.04, PCT, "24%/44%/49% from April 2027 (Budget 28 October 2026)"),
    ("Savings income increase starts in tax year", "SavUpYr", 2027, YR, ""),
    ("Starting rate for savings band (£)", "SRS", 5000, GBP, "0% band, reduced by other taxable income"),
    ("Personal savings allowance: basic-rate taxpayer (£)", "PSA1", 1000, GBP, ""),
    ("Personal savings allowance: higher-rate taxpayer (£)", "PSA2", 500, GBP, "£0 for additional-rate taxpayers"),
    ("National Insurance: primary threshold (£/year)", "NI_PT", 12570, GBP, "Employees under State Pension age"),
    ("National Insurance: upper earnings limit (£/year)", "NI_UEL", 50270, GBP, ""),
    ("National Insurance: main rate", "NI_R1", 0.08, PCT, ""),
    ("National Insurance: rate above the upper limit", "NI_R2", 0.02, PCT, ""),
    ("Qualifying earnings: lower limit (£)", "QEL", 6240, GBP, "Automatic enrolment, frozen for 2026/27"),
    ("Qualifying earnings: upper limit (£)", "QEU", 50270, GBP, ""),
    ("Tax-free part of each pension withdrawal", "TFCPct", 0.25, PCT, "Until the Lump Sum Allowance is used"),
    ("Lump Sum Allowance per person (£)", "LSA", 268275, GBP, "Lifetime cap on tax-free pension cash"),
    ("ISA allowance per person (£/year)", "ISAAllow", 20000, GBP,
     "Cash ISA cut to £12,000 scrapped (Budget 28 October 2026): £20,000 for all ISAs"),
    ("State Pension deferral increase per year (%)", "DeferRate", 0.0578, PCT, "1% per 9 weeks"),
    ("Inheritance tax nil-rate band per person (£)", "NRB", 325000, GBP, "Frozen to April 2031"),
    ("Residence nil-rate band per person (£)", "RNRB", 175000, GBP, "Direct descendants only"),
    ("Residence nil-rate band taper starts at estate of (£)", "RNRBTaper", 2000000, GBP, ""),
    ("Inheritance tax rate", "IHTRate", 0.40, PCT, ""),
    ("Unused pensions count for inheritance tax from tax year", "PenIHTYr", 2027, YR, "Deaths on or after 6 April 2027"),
]
for label, nm, v, fmt, note in rules:
    a_hh(label, nm, v, fmt, note, yellow=True)

A.column_dimensions["A"].width = 62
A.column_dimensions["B"].width = 22
A.column_dimensions["C"].width = 22
A.column_dimensions["D"].width = 18
A.column_dimensions["E"].width = 18
A.column_dimensions["F"].width = 60
A.freeze_panes = "B4"
# notes in column D overflow; widen D only where the table is not
A.column_dimensions["D"].width = 18

# ================================================================== PRE-RETIREMENT
PR = wb.create_sheet("Pre-Retirement")
PR["A1"] = "PRE-RETIREMENT PROJECTION: balances from the valuation date to the start of the plan"
PR["A1"].font = F_TITLE
PR["A2"] = "Tax year"
PR["A2"].font = F_HEAD
PR["A2"].fill = FILL_HEAD
PR["A3"] = "Tax year starting"
pre_first, pre_last = 2, 1 + PRE
PL = get_column_letter(pre_last)
for ci in range(pre_first, pre_last + 1):
    L = get_column_letter(ci)
    PR[f"{L}3"] = "=BaseYr" if ci == pre_first else f"={get_column_letter(ci-1)}3+1"
    PR[f"{L}3"].number_format = YR
    PR[f"{L}2"] = f'={L}3&"/"&RIGHT({L}3+1,2)'
    PR[f"{L}2"].font = F_HEAD
    PR[f"{L}2"].fill = FILL_HEAD
    PR[f"{L}2"].alignment = Alignment(horizontal="center")
    PR.column_dimensions[L].width = 11
PR.column_dimensions["A"].width = 46
PR.freeze_panes = "B4"
prow = [5]


def pr_row(label, fn, fmt=GBP, bold=False, total=False):
    r = prow[0]
    PR.cell(r, 1, label).font = F_BOLD if bold else F_BASE
    for ci in range(pre_first, pre_last + 1):
        L = get_column_letter(ci)
        P = get_column_letter(ci - 1) if ci > pre_first else None
        c = PR[f"{L}{r}"]
        c.value = f'=IF({L}$3>=StartYr,"",{fn(L, P)[1:]})'   # blank once the plan has started
        c.number_format = fmt
        c.font = F_BOLD if bold else F_BASE
        if total:
            c.fill = FILL_TOTAL
    prow[0] += 1
    return r


def pr_sec(title):
    r = prow[0]
    PR.cell(r, 1, person_label(title)).font = F_BOLD
    for ci in range(1, pre_last + 1):
        PR.cell(r, ci).fill = FILL_SECTION
    prow[0] += 1


g_row = pr_row("Share of the year before the plan starts",
               lambda L, P: f"=IF({L}$3<StartYr,MAX(0,(DATE({L}$3+1,4,6)-MAX(DATE({L}$3,4,6),ValDate))/365),0)", PCT)
end_rows = {}
t_rows = []          # early tax-free cash rows (all people, all pots)
lsa_end_rows = {}
cr_end_rows = {}
for n in PERS:
    pr_sec(f"  {'YOU' if n == 1 else 'PARTNER'}")
    pr_row("Share of the year worked", lambda L, P, n=n: f"=IF({L}$3<StartYr,{workfrac(n, f'{L}$3')},0)*Inc_{n}", PCT)
    ls = prow[0]
    le = ls + 1 + 7 * len(POTS)            # row of "Lump Sum Allowance left at end of year"
    pr_row("Lump Sum Allowance left at start of year",
           lambda L, P, n=n, le=le: f"=MAX(0,LSA-LSAUsed_{n})*Inc_{n}" if P is None else f"={P}{le}")
    pot_t = []
    for X in POTS:
        rs = prow[0]
        pr_row(f"Pot {X}: start", lambda L, P, n=n, X=X, rs=rs: f"=PotVal_{n}_{X}*Inc_{n}" if P is None else f"={P}{rs+5}")
        pr_row(f"Pot {X}: contributions",
               lambda L, P, n=n, X=X: f"=IF({L}$3<StartYr,{contrib(n, X, f'{L}$3')},0)*Inc_{n}")
        pr_row(f"Pot {X}: moved into drawdown (early tax-free cash)",
               lambda L, P, n=n, X=X, rs=rs: (f"=IF(AND(Inc_{n}=1,{L}$3>=AccYr_{n}),MAX(0,{L}{rs}"
                                              + (f"-{P}{rs+6}" if P else "") + f")*{early_pct(n, X, f'{L}$3')},0)"))
        pr_row(f"Pot {X}: early tax-free cash (25%, within the Lump Sum Allowance)",
               lambda L, P, rs=rs, ls=ls, prev=tuple(pot_t): (
                   f"=MIN({L}{rs+2}*TFCPct,MAX(0,{L}{ls}" + "".join(f"-{L}{r}" for r in prev) + "))"))
        pot_t.append(rs + 3)
        t_rows.append(rs + 3)
        pr_row(f"Pot {X}: growth",
               lambda L, P, rs=rs: (f"=({L}{rs}-{L}{rs+3})*((1+GrowPen)^{L}${g_row}-1)"
                                    f"+{L}{rs+1}*((1+GrowPen)^({L}${g_row}/2)-1)"))
        er = pr_row(f"Pot {X}: end", lambda L, P, rs=rs: f"={L}{rs}+{L}{rs+1}-{L}{rs+3}+{L}{rs+4}",
                    bold=True, total=True)
        end_rows[(n, X)] = er
        cr_end_rows[(n, X)] = pr_row(
            f"Pot {X}: crystallised part at end (tax-free cash already taken)",
            lambda L, P, rs=rs: (f"=(" + (f"{P}{rs+6}+" if P else "") + f"{L}{rs+2}-{L}{rs+3})"
                                 f"*(1+GrowPen)^{L}${g_row}"))
    lsa_end_rows[n] = pr_row("Lump Sum Allowance left at end of year",
                             lambda L, P, ls=ls, pt=tuple(pot_t): f"={L}{ls}" + "".join(f"-{L}{r}" for r in pt))
    assert lsa_end_rows[n] == le
for nm, val, add, gr in (("ISA", "ISAVal", "ISAAdd", "GrowISA"), ("Cash", "CashVal", "CashAdd", "GrowCash")):
    pr_sec(f"  {nm.upper()} (household)")
    rs = prow[0]
    cash = nm == "Cash"
    endo = 4 if cash else 3                      # offset of the end row
    pr_row(f"{nm}: start", lambda L, P, val=val, rs=rs, endo=endo: f"={val}" if P is None else f"={P}{rs+endo}")
    pr_row(f"{nm}: additions", lambda L, P, add=add: f"={add}*{L}${g_row}")
    if cash:
        pr_row("Cash: early tax-free cash from pensions",
               lambda L, P: "=" + "+".join(f"{L}{r}" for r in t_rows))
    inflow = (lambda L, rs=rs: f"({L}{rs+1}+{L}{rs+2})") if cash else (lambda L, rs=rs: f"{L}{rs+1}")
    pr_row(f"{nm}: growth",
           lambda L, P, rs=rs, gr=gr, inflow=inflow: (f"={L}{rs}*((1+{gr})^{L}${g_row}-1)"
                                                      f"+{inflow(L)}*((1+{gr})^({L}${g_row}/2)-1)"))
    end_rows[nm] = pr_row(f"{nm}: end",
                          lambda L, P, rs=rs, endo=endo: "=" + "+".join(f"{L}{rs+i}" for i in range(endo)),
                          bold=True, total=True)
chk = prow[0] + 1
PR.cell(chk, 1, "Check")
PR.cell(chk, 2, f'=IF(StartYr-1<={PL}3,"OK: the projection reaches the plan start",'
                f'"Extend this tab: rebuild with more pre-retirement years")')
PR.cell(chk + 1, 1, ("Contributions run until the last day of work; growth runs until the plan starts. "
                     "Salary used for contributions grows at the salary growth rate.")).font = F_NOTE

# link plan-start values back to Assumptions
for n in PERS:
    for X in POTS:
        ref = NAMES[f"PotPS_{n}_{X}"].split("!")[1].replace("$", "")
        er = end_rows[(n, X)]
        A[ref] = (f"=IF(StartYr<=BaseYr,PotVal_{n}_{X}*Inc_{n},INDEX('Pre-Retirement'!$B${er}:${PL}${er},"
                  f"MATCH(StartYr-1,'Pre-Retirement'!$B$3:${PL}$3,0)))")
        A[ref].font = F_LINK
for nm, key, val in (("ISAStart", "ISA", "ISAVal"), ("CashStart", "Cash", "CashVal")):
    ref = NAMES[nm].split("!")[1].replace("$", "")
    er = end_rows[key]
    A[ref] = (f"=IF(StartYr<=BaseYr,{val},INDEX('Pre-Retirement'!$B${er}:${PL}${er},"
              f"MATCH(StartYr-1,'Pre-Retirement'!$B$3:${PL}$3,0)))")
    A[ref].font = F_LINK
PR["A4"] = ("Covers the working years only. From the day after the last day of work, including any years "
            "before the State Pension, see Phase Plan and Drawdown & ISA. Grey columns = plan has started.")
PR["A4"].font = F_NOTE
PR.conditional_formatting.add(f"B3:{PL}{prow[0]}", FormulaRule(formula=["B$3>=StartYr"],
                              fill=PatternFill("solid", start_color="D9D9D9", end_color="D9D9D9")))

def pre_start(row):
    """Value of a Pre-Retirement row in the last tax year before the plan starts."""
    return f"INDEX('Pre-Retirement'!$B${row}:${PL}${row},MATCH(StartYr-1,'Pre-Retirement'!$B$3:${PL}$3,0))"


# ================================================================== ENGINE
first_col, last_col = 2, 1 + YEARS
LAST = get_column_letter(last_col)
COLS = [get_column_letter(c) for c in range(first_col, last_col + 1)]


class Engine:
    def __init__(self, sheets, over=None, main=True):
        self.sheets = sheets          # section -> worksheet
        self.over = over or {}        # name -> absolute ref
        self.main = main
        self.specs = []
        self.loc = {}
        self.cur = None

    # parameter lookup with scenario overrides
    def p(self, name):
        return self.over.get(name, name)

    def r(self, key, L):
        ws, row = self.loc[key]
        if ws is self.cur:
            return f"{L}{row}"
        return f"'{ws.title}'!{L}{row}"

    def rng(self, key):
        ws, row = self.loc[key]
        return f"'{ws.title}'!$B${row}:${LAST}${row}"

    def add(self, sec, key, label, fn, fmt=GBP, style=""):
        self.specs.append(("row", sec, key, label, fn, fmt, style))

    def head(self, sec, title):
        self.specs.append(("head", sec, None, title, None, None, None))

    def gap(self, sec):
        self.specs.append(("gap", sec, None, None, None, None, None))

    def note(self, sec, text):
        self.specs.append(("note", sec, None, text, None, None, None))

    def layout(self, start_rows):
        nxt = dict(start_rows)       # ws -> next row
        self.rowof = []
        for kind, sec, key, *_ in self.specs:
            ws = self.sheets[sec]
            row = nxt[ws]
            nxt[ws] += 1
            self.rowof.append((ws, row))
            if key:
                self.loc[key] = (ws, row)
        return nxt

    def write(self):
        for (kind, sec, key, label, fn, fmt, style), (ws, row) in zip(self.specs, self.rowof):
            self.cur = ws
            if kind == "gap":
                continue
            label = person_label(label)
            if kind == "note":
                ws.cell(row, 1, label).font = F_NOTE
                continue
            if kind == "head":
                ws.cell(row, 1, person_label("  " + label) if not label.startswith("=") else label).font = F_BOLD
                for ci in range(1, last_col + 1):
                    ws.cell(row, ci).fill = FILL_SECTION
                continue
            bold = "b" in style
            font = (F_RED if "red" in style else F_LINK if "link" in style else F_INPUT if "input" in style
                    else F_NOTE if "note" in style else F_BOLD if bold else F_BASE)
            ws.cell(row, 1, label).font = F_BOLD if bold else (F_NOTE if "note" in style else F_BASE)
            for i, L in enumerate(COLS):
                P = COLS[i - 1] if i else None
                c = ws[f"{L}{row}"]
                if fn is not None:
                    c.value = fn(L, P)
                c.number_format = fmt
                c.font = font
                if "input" in style:
                    c.fill = FILL_OVR
                if "t" in style.split(","):
                    c.fill = FILL_TOTAL
                    c.border = THIN_TOP
            if "t" in style.split(","):
                ws.cell(row, 1).fill = FILL_TOTAL
                ws.cell(row, 1).border = THIN_TOP
            if "solver" in style:
                ws.row_dimensions[row].outlineLevel = 1
                ws.row_dimensions[row].hidden = True


def build_engine(e):
    p = e.p
    Y = lambda L: f"{L}$3"
    yrs = lambda L: f"({L}$3-BaseYr)"
    R = e.r
    S = lambda keys, L: "+".join(R(k, L) for k in keys)

    def prevv(key, P, L, default="0"):
        return R(key, P) if P else default

    # ------------------------------------------------ PLAN: ages, phase
    for n in PERS:
        e.add("plan", f"age_{n}", "Your age" if n == 1 else "Partner age",
              lambda L, P, n=n: f"=IF(Inc_{n}=1,{Y(L)}-Birth_{n}+IF(BirthM_{n}<4,1,0),0)", NUM)
    e.add("plan", "phase", "PHASE",
          lambda L, P: (f'=IF({R("age_1",L)}>=75,"4 Later life",IF({Y(L)}>=FirstSPYr,"3 State Pension",'
                        f'IF({Y(L)}>=AllAccYr,"2 Before State Pension","1 Bridge")))'), "@", "b")
    e.add("plan", "yf", "Share of the tax year modelled (first year: from the valuation date to 5 April)",
          lambda L, P: f"=IF(AND({Y(L)}=BaseYr,StartYr=BaseYr),FirstFrac,1)", PCT)
    e.gap("plan")
    e.head("plan", "INCOME (gross)")
    for n in PERS:
        e.add("plan", f"sp_{n}", f"{'Your' if n == 1 else 'Partner'} State Pension",
              lambda L, P, n=n: (f"=IF(AND(Inc_{n}=1,{Y(L)}>=SPYr_{n}),SPAmt_{n}*(1+SPUp)^{yrs(L)}"
                                 f"*IF({Y(L)}=SPYr_{n},SPFrac_{n},1)*{R('yf',L)},0)"))
    for n in PERS:
        e.add("plan", f"db_{n}", f"{'Your' if n == 1 else 'Partner'} defined benefit pension",
              lambda L, P, n=n: f"=IF(AND(Inc_{n}=1,{R(f'age_{n}',L)}>=DBAge_{n}),DB_{n}*(1+DBIdx_{n})^{yrs(L)}*{R('yf',L)},0)")
    for n in PERS:
        e.add("plan", f"earn_{n}", f"{'Your' if n == 1 else 'Partner'} earnings (part-year while working)",
              lambda L, P, n=n: f"=IF(Inc_{n}=1,{salary(n, Y(L))}*{workfrac(n, Y(L))},0)")
    for n in PERS:
        e.add("plan", f"ann_{n}", f"{'Your' if n == 1 else 'Partner'} pension annuity income",
              lambda L, P, n=n: "=(" + "+".join(f"{R(f'inc_{n}_{k}',L)}+{R(f'matinc_{n}_{k}',L)}" for k in SLOTS)
              + f")*{R('yf',L)}",
              style="link")
    for n in PERS:
        e.add("plan", f"pla_{n}", f"{'Your' if n == 1 else 'Partner'} purchased life annuity income",
              lambda L, P, n=n: f"={R(f'plai_{n}',L)}*{R('yf',L)}", style="link")
    e.add("plan", "rent", "Net rental income", lambda L, P: f"=Rent*(1+RentG)^{yrs(L)}*{R('yf',L)}")
    for n in PERS:
        e.add("plan", f"oth_{n}", f"{'Your' if n == 1 else 'Partner'} other taxable income",
              lambda L, P, n=n: f"=IF(AND(Inc_{n}=1,{Y(L)}<=OthEnd_{n}),Oth_{n}*(1+Infl)^{yrs(L)}*{R('yf',L)},0)")
    for n in PERS:
        e.add("plan", f"wd_{n}", f"{'Your' if n == 1 else 'Partner'} pension drawdown (gross)",
              lambda L, P, n=n: f"={R(f'W_{n}',L)}", style="link")
    e.add("plan", "gross", "TOTAL GROSS INCOME",
          lambda L, P: f"=SUM({R('sp_1',L)}:{R('wd_2',L)})", style="b,t")
    e.add("plan", "itax", "Income tax", lambda L, P: f"=-({R('tt_1',L)}+{R('tt_2',L)})", style="link")
    e.add("plan", "ni", "National Insurance", lambda L, P: f"=-({R('ni_1',L)}+{R('ni_2',L)})", style="link")
    e.add("plan", "net", "NET INCOME AFTER TAX", lambda L, P: f"={R('gross',L)}+{R('itax',L)}+{R('ni',L)}", style="b,t")
    e.gap("plan")
    e.head("plan", "SPENDING")
    e.add("plan", "living", "Living expenses (inflation-adjusted)",
          lambda L, P: f"=-Spend*(1+Infl)^{yrs(L)}*IF({R('age_1',L)}>=SpendAge,1+SpendChg,1)*{R('yf',L)}")
    e.add("plan", "mort", "Mortgage or loan payments", lambda L, P: f"=-IF({Y(L)}<=MortEnd,MortPay,0)*{R('yf',L)}")
    e.add("plan", "regexp", "TOTAL REGULAR SPENDING", lambda L, P: f"={R('living',L)}+{R('mort',L)}", style="b,t")
    e.add("plan", "surplus", "Surplus / (deficit) from regular income and spending",
          lambda L, P: f"={R('net',L)}+{R('regexp',L)}", style="b")
    e.gap("plan")
    e.head("plan", "LUMP SUMS & FUNDING")
    e.add("plan", "tfcin", "Tax-free cash (annuity purchases and early lump sums)",
          lambda L, P: "=" + "+".join([R(f"tfc_{n}_{k}", L) for n in PERS for k in SLOTS]
                                      + [R(f"etft_{n}", L) for n in PERS]), style="link")
    e.add("plan", "plaout", "Purchased life annuity purchases",
          lambda L, P: f"=-({R('plap_1',L)}+{R('plap_2',L)})", style="link")
    e.add("plan", "oneoff", "One-off spending",
          lambda L, P: "=-(" + "+".join(f"IF(AND(OOYr_{j}>0,{Y(L)}=OOYr_{j}),OOAmt_{j}*(1+Infl)^{yrs(L)},0)"
                                       for j in (1, 2, 3)) + ")")
    e.add("plan", "flow", "NET CASH FLOW FOR THE YEAR",
          lambda L, P: f"={R('surplus',L)}+{R('tfcin',L)}+{R('plaout',L)}+{R('oneoff',L)}", style="b,t")
    e.add("plan", "funded", "Shortfall covered from cash and ISAs",
          lambda L, P: f"={R('fcash',L)}+{R('fisa',L)}+{R('fbuf',L)}", style="link")
    e.add("plan", "unf_p", "UNFUNDED SHORTFALL (change the plan if not zero)",
          lambda L, P: f"={R('unf',L)}", style="red")

    # ------------------------------------------------ TAX
    e.add("tax", "thr", "Threshold factor (1 while thresholds are frozen; part-year share in a part first year)",
          lambda L, P: f"=(1+ThrIdx)^MAX(0,{Y(L)}-FreezeEnd)*{R('yf',L)}", "0.000")
    for n in PERS:
        who = "YOU" if n == 1 else "PARTNER"
        e.gap("tax")
        e.head("tax", who)
        e.add("tax", f"t_sp_{n}", "State Pension", lambda L, P, n=n: f"={R(f'sp_{n}',L)}", style="link")
        e.add("tax", f"t_db_{n}", "Defined benefit pension", lambda L, P, n=n: f"={R(f'db_{n}',L)}", style="link")
        e.add("tax", f"t_earn_{n}", "Earnings", lambda L, P, n=n: f"={R(f'earn_{n}',L)}", style="link")
        e.add("tax", f"t_ann_{n}", "Pension annuity income", lambda L, P, n=n: f"={R(f'ann_{n}',L)}", style="link")
        e.add("tax", f"t_rent_{n}", "Share of rental income",
              lambda L, P, n=n: (f"={R('rent',L)}*IFERROR(RentShare_{n}*Inc_{n}/(RentShare_1*Inc_1+RentShare_2*Inc_2),0)"),
              style="link")
        e.add("tax", f"t_oth_{n}", "Other taxable income", lambda L, P, n=n: f"={R(f'oth_{n}',L)}", style="link")
        e.add("tax", f"t_wd_{n}", "Taxable part of drawdown", lambda L, P, n=n: f"={R(f'wtax_{n}',L)}", style="link")
        e.add("tax", f"t_ns_{n}", "Non-savings income",
              lambda L, P, n=n: f"=SUM({R(f't_sp_{n}',L)}:{R(f't_wd_{n}',L)})", style="b")
        e.add("tax", f"t_int_{n}", "Cash interest (share)",
              lambda L, P, n=n: f"={R('cint',L)}*IFERROR(Inc_{n}/(Inc_1+Inc_2),0)", style="link")
        e.add("tax", f"t_plai_{n}", "Purchased life annuity: taxable interest part",
              lambda L, P, n=n: f"={R(f'plaint_{n}',L)}*{R('yf',L)}", style="link")
        e.add("tax", f"t_s_{n}", "Savings income", lambda L, P, n=n: f"={R(f't_int_{n}',L)}+{R(f't_plai_{n}',L)}", style="b")
        e.add("tax", f"t_pa_{n}", "Personal allowance (after any taper)",
              lambda L, P, n=n: f"=MAX(0,PA*{R('thr',L)}-MAX(0,{R(f't_ns_{n}',L)}+{R(f't_s_{n}',L)}-Taper)/2)")
        e.add("tax", f"t_nst_{n}", "Taxable non-savings income",
              lambda L, P, n=n: f"=MAX(0,{R(f't_ns_{n}',L)}-{R(f't_pa_{n}',L)})")
        e.add("tax", f"t_sap_{n}", "Savings income after any unused allowance",
              lambda L, P, n=n: f"=MAX(0,{R(f't_s_{n}',L)}-MAX(0,{R(f't_pa_{n}',L)}-{R(f't_ns_{n}',L)}))")
        e.add("tax", f"t_s0_{n}", "  taxed at 0%: starting rate for savings",
              lambda L, P, n=n: f"=MIN({R(f't_sap_{n}',L)},MAX(0,SRS*{R('yf',L)}-{R(f't_nst_{n}',L)}))")
        e.add("tax", f"t_s1_{n}", "  taxed at 0%: personal savings allowance",
              lambda L, P, n=n: (f"=MIN({R(f't_sap_{n}',L)}-{R(f't_s0_{n}',L)},"
                                 f"IF({R(f't_nst_{n}',L)}+{R(f't_sap_{n}',L)}<=rUK_Band1*{R('thr',L)},PSA1*{R('yf',L)},"
                                 f"IF({R(f't_nst_{n}',L)}+{R(f't_sap_{n}',L)}<=rUK_Band2*{R('thr',L)},PSA2*{R('yf',L)},0)))"))

        def nst_tax(L, P, n=n):
            t = R(f"t_nst_{n}", L)
            f = R("thr", L)
            ruk = (f"rUK_Rate1*MIN({t},rUK_Band1*{f})+rUK_Rate2*MAX(0,MIN({t},rUK_Band2*{f})-rUK_Band1*{f})"
                   f"+rUK_Rate3*MAX(0,{t}-rUK_Band2*{f})")
            sc = (f"Scot_Rate1*MIN({t},Scot_Band1*{f})+Scot_Rate2*MAX(0,MIN({t},Scot_Band2*{f})-Scot_Band1*{f})"
                  f"+Scot_Rate3*MAX(0,MIN({t},Scot_Band3*{f})-Scot_Band2*{f})"
                  f"+Scot_Rate4*MAX(0,MIN({t},Scot_Band4*{f})-Scot_Band3*{f})"
                  f"+Scot_Rate5*MAX(0,MIN({t},Scot_Band5*{f})-Scot_Band4*{f})+Scot_Rate6*MAX(0,{t}-Scot_Band5*{f})")
            return f'=IF(Region="Scotland",{sc},{ruk})'
        e.add("tax", f"t_nstax_{n}", "Tax on non-savings income", nst_tax)
        e.add("tax", f"t_prop_{n}", "Extra tax on rental income (property rates)",
              lambda L, P, n=n: (f'=IF(AND(Region<>"Scotland",{Y(L)}>=PropYr),'
                                 f"PropUp*MIN({R(f't_rent_{n}',L)},{R(f't_nst_{n}',L)}),0)"))

        def sav_tax(L, P, n=n):
            p0 = f"({R(f't_nst_{n}',L)}+{R(f't_s0_{n}',L)}+{R(f't_s1_{n}',L)})"
            top = f"({R(f't_nst_{n}',L)}+{R(f't_sap_{n}',L)})"
            f = R("thr", L)
            b1, b2 = f"rUK_Band1*{f}", f"rUK_Band2*{f}"
            up = f"IF({Y(L)}>=SavUpYr,SavUp,0)"
            return (f"=(Sav_Rate1+{up})*MAX(0,MIN({top},{b1})-{p0})"
                    f"+(Sav_Rate2+{up})*MAX(0,MIN({top},{b2})-MAX({p0},{b1}))"
                    f"+(Sav_Rate3+{up})*MAX(0,{top}-MAX({p0},{b2}))")
        e.add("tax", f"t_stax_{n}", "Tax on savings income", sav_tax)
        e.add("tax", f"tt_{n}", "TOTAL INCOME TAX",
              lambda L, P, n=n: f"={R(f't_nstax_{n}',L)}+{R(f't_prop_{n}',L)}+{R(f't_stax_{n}',L)}", style="b,t")
        e.add("tax", f"ni_{n}", "National Insurance on earnings",
              lambda L, P, n=n: (f"=IF({Y(L)}<SPYr_{n},NI_R1*MAX(0,MIN({R(f'earn_{n}',L)},NI_UEL*{R('yf',L)})-NI_PT*{R('yf',L)})"
                                 f"+NI_R2*MAX(0,{R(f'earn_{n}',L)}-NI_UEL*{R('yf',L)}),0)"))
        e.add("tax", f"teff_{n}", "Effective income tax rate",
              lambda L, P, n=n: f"=IFERROR({R(f'tt_{n}',L)}/({R(f't_ns_{n}',L)}+{R(f't_s_{n}',L)}),0)", PCT)
    e.gap("tax")
    e.add("tax", "tth", "TOTAL HOUSEHOLD INCOME TAX", lambda L, P: f"={R('tt_1',L)}+{R('tt_2',L)}", style="b,t")

    # ------------------------------------------------ ANNUITY SIZING (Automatic)
    def life_active(n, k):
        return f'AND(Inc_{n}=1,{p(f"APct_{n}_{k}")}>0,{p(f"AType_{n}_{k}")}="Lifetime")'
    e.head("pen", "AUTOMATIC ANNUITY SIZING (used when 'Annuity size' is Automatic; worked out in the purchase year)")
    e.add("pen", "sz_fay", "First lifetime annuity purchase year (9999 = none)",
          lambda L, P: "=MIN(" + ",".join(f'IF({life_active(n, k)},{p(f"AYr_{n}_{k}")},9999)'
                                          for n in PERS for k in SLOTS) + ")", YR)
    e.add("pen", "sz_y", "Tax year the target is measured in",
          lambda L, P: f"=MAX(MAX(IF(Inc_1=1,SPYr_1,0),IF(Inc_2=1,SPYr_2,0))+1,{R('sz_fay',L)})", YR)
    e.add("pen", "sz_need", "Target after tax in that year (nominal)",
          lambda L, P: f"={p('AnnTarget')}*(1+Infl)^({R('sz_y',L)}-BaseYr)")
    e.add("pen", "sz_thr", "Threshold growth factor in that year",
          lambda L, P: f"=(1+ThrIdx)^MAX(0,{R('sz_y',L)}-FreezeEnd)", "0.000")
    for n in PERS:
        who = "You" if n == 1 else "Partner"

        def base_fn(L, P, n=n):
            ys = R("sz_y", L)
            sp = (f"IF(AND(Inc_{n}=1,{ys}>=SPYr_{n}),SPAmt_{n}*(1+SPUp)^({ys}-BaseYr)"
                  f"*IF({ys}=SPYr_{n},SPFrac_{n},1),0)")
            db = (f"IF(AND(Inc_{n}=1,{ys}-Birth_{n}+IF(BirthM_{n}<4,1,0)>=DBAge_{n}),"
                  f"DB_{n}*(1+DBIdx_{n})^({ys}-BaseYr),0)")
            pla = f"IFERROR(INDEX({e.rng(f'plai_{n}')},1,{ys}-StartYr+1),0)"
            return f"={sp}+{db}+{pla}"
        e.add("pen", f"sz_b_{n}", f"{who}: State Pension, final salary and purchased life annuity in that year", base_fn)

        def ann_fn(L, P, n=n):
            parts = []
            for k in SLOTS:
                AY, APc, AI = p(f"AYr_{n}_{k}"), p(f"APct_{n}_{k}"), p(f"AInc_{n}_{k}")
                AQ, AA, ATF, APo = p(f"AQuote_{n}_{k}"), p(f"AAdj_{n}_{k}"), p(f"ATFC_{n}_{k}"), p(f"APot_{n}_{k}")
                pot = (f'IF({APo}="A",{R(f"pAs_{n}",L)}-{R(f"pAt_{n}",L)},IF({APo}="B",{R(f"pBs_{n}",L)}'
                       f'-{R(f"pBt_{n}",L)},{R(f"pCs_{n}",L)}-{R(f"pCt_{n}",L)}))')
                ushare = (f'IF({APo}="A",{R(f"pAu_{n}",L)},IF({APo}="B",{R(f"pBu_{n}",L)},{R(f"pCu_{n}",L)}))')
                rate = f"IF({AQ}>0,{AQ}/100000,{tbl(R(f'age_{n}', L), AI)})*{p('RateMult')}*(1+{AA})"
                parts.append(f'IF(AND({life_active(n, k)},{AY}={R("sz_fay",L)}),{APc}*{pot}'
                             f'*(1-IF({ATF}="Yes",TFCPct*{ushare},0))*{rate}*(1+{esc(AI)})^({R("sz_y",L)}-{AY}),0)')
            return f"=IF({Y(L)}<>{R('sz_fay',L)},0," + "+".join(parts) + ")"
        e.add("pen", f"sz_a_{n}", f"{who}: annuity income in that year at the maximum %", ann_fn)
    e.add("pen", "sz_s0", "Solver: share of the maximum, try 1", lambda L, P: "=1", "0.0000", style="solver")
    for it in range(4):
        for n in PERS:
            e.add("pen", f"sz_x{it}_{n}", f"Solver: guaranteed income, person {n}",
                  lambda L, P, n=n, it=it: f"={R(f'sz_b_{n}',L)}+{R(f'sz_s{it}',L)}*{R(f'sz_a_{n}',L)}", style="solver")
            e.add("pen", f"sz_xp{it}_{n}", f"Solver: guaranteed income +1%, person {n}",
                  lambda L, P, n=n, it=it: f"={R(f'sz_b_{n}',L)}+({R(f'sz_s{it}',L)}+0.01)*{R(f'sz_a_{n}',L)}",
                  style="solver")
            e.add("pen", f"sz_t{it}_{n}", f"Solver: tax, person {n}",
                  lambda L, P, n=n, it=it: "=" + nstax(R(f"sz_x{it}_{n}", L), R("sz_thr", L)), style="solver")
            e.add("pen", f"sz_tp{it}_{n}", f"Solver: tax +1%, person {n}",
                  lambda L, P, n=n, it=it: "=" + nstax(R(f"sz_xp{it}_{n}", L), R("sz_thr", L)), style="solver")
        e.add("pen", f"sz_f{it}", "Solver: after-tax income less target",
              lambda L, P, it=it: "=" + "+".join(f"{R(f'sz_x{it}_{n}',L)}-{R(f'sz_t{it}_{n}',L)}" for n in PERS)
              + f"-{R('sz_need',L)}", style="solver")
        e.add("pen", f"sz_fp{it}", "Solver: after-tax income less target, +1%",
              lambda L, P, it=it: "=" + "+".join(f"{R(f'sz_xp{it}_{n}',L)}-{R(f'sz_tp{it}_{n}',L)}" for n in PERS)
              + f"-{R('sz_need',L)}", style="solver")
        e.add("pen", f"sz_s{it+1}", f"Solver: share of the maximum, try {it+2}",
              lambda L, P, it=it: (f"=MIN(1,MAX(0,IF({R(f'sz_fp{it}',L)}-{R(f'sz_f{it}',L)}<=0.000001,"
                                   f"{R(f'sz_s{it}',L)},{R(f'sz_s{it}',L)}-{R(f'sz_f{it}',L)}*0.01/"
                                   f"({R(f'sz_fp{it}',L)}-{R(f'sz_f{it}',L)}))))"), "0.0000", style="solver")
    e.add("pen", "sz_s", "Share of the maximum % used (Automatic; meaningful in the purchase year)",
          lambda L, P: f'=IF({p("AnnMode")}="Automatic",{R("sz_s4",L)},1)', PCT)
    for n in PERS:
        e.add("pen", f"sz_x4_{n}", f"Solver: guaranteed income at the result, person {n}",
              lambda L, P, n=n: f"={R(f'sz_b_{n}',L)}+{R('sz_s4',L)}*{R(f'sz_a_{n}',L)}", style="solver")
        e.add("pen", f"sz_t4_{n}", f"Solver: tax at the result, person {n}",
              lambda L, P, n=n: "=" + nstax(R(f"sz_x4_{n}", L), R("sz_thr", L)), style="solver")
    e.add("pen", "sz_gap", "After-tax guaranteed income less target in the measured year (− = short)",
          lambda L, P: "=" + "+".join(f"{R(f'sz_x4_{n}',L)}-{R(f'sz_t4_{n}',L)}" for n in PERS)
          + f"-{R('sz_need',L)}")

    # ------------------------------------------------ PENSIONS & ANNUITIES
    for n in PERS:
        who = "YOU" if n == 1 else "PARTNER"
        e.gap("pen")
        e.head("pen", f"{who} — LUMP SUM ALLOWANCE")
        e.add("pen", f"lsa_s_{n}", "Lump Sum Allowance left at start of year",
              lambda L, P, n=n: (f"=IF(StartYr<=BaseYr,MAX(0,LSA-LSAUsed_{n}),{pre_start(lsa_end_rows[n])})*Inc_{n}"
                                 if P is None else f"={R(f'lsa_e_{n}',P)}"))
        e.add("pen", f"etft_{n}", "Early tax-free cash taken this year (all pots)",
              lambda L, P, n=n: "=" + "+".join(R(f"p{X}t_{n}", L) for X in POTS))
        for X in POTS:
            e.head("pen", f"{who} — POT {X}")
            e.add("pen", f"p{X}s_{n}", "Pot at start of year",
                  lambda L, P, n=n, X=X: f"=PotPS_{n}_{X}*Inc_{n}" if P is None else f"={R(f'p{X}e_{n}',P)}")
            e.add("pen", f"p{X}k_{n}", "  of which crystallised (tax-free cash already taken)",
                  lambda L, P, n=n, X=X: (f"=IF(StartYr<=BaseYr,0,{pre_start(cr_end_rows[(n, X)])})*Inc_{n}"
                                          if P is None else f"={R(f'p{X}ke_{n}',P)}"))
            e.add("pen", f"p{X}c_{n}", "Contributions (while still working)",
                  lambda L, P, n=n, X=X: f"=IF(Inc_{n}=1,{contrib(n, X, Y(L))},0)")
            e.add("pen", f"p{X}x_{n}", "Moved into drawdown (early tax-free cash)",
                  lambda L, P, n=n, X=X: (f"=IF(AND(Inc_{n}=1,{Y(L)}>=AccYr_{n}),MAX(0,{R(f'p{X}s_{n}',L)}"
                                          f"-{R(f'p{X}k_{n}',L)})*{early_pct(n, X, Y(L))},0)"))
            e.add("pen", f"p{X}t_{n}", "Early tax-free cash taken (25%, within the Lump Sum Allowance)",
                  lambda L, P, n=n, X=X: (f"=MIN({R(f'p{X}x_{n}',L)}*TFCPct,MAX(0,{R(f'lsa_s_{n}',L)}"
                                          + "".join(f"-{R(f'p{Z}t_{n}',L)}" for Z in POTS[:POTS.index(X)]) + "))"))
            e.add("pen", f"p{X}u_{n}", "Share not yet crystallised (tax-free cash on annuities applies to it)",
                  lambda L, P, n=n, X=X: (f"=IF({R(f'p{X}s_{n}',L)}-{R(f'p{X}t_{n}',L)}>0,1-({R(f'p{X}k_{n}',L)}"
                                          f"+{R(f'p{X}x_{n}',L)}-{R(f'p{X}t_{n}',L)})/({R(f'p{X}s_{n}',L)}"
                                          f"-{R(f'p{X}t_{n}',L)}),1)"), PCT)
            e.add("pen", f"p{X}b_{n}", "Used to buy annuities",
                  lambda L, P, n=n, X=X: (f"=MIN({R(f'p{X}s_{n}',L)}-{R(f'p{X}t_{n}',L)},"
                                          + "+".join(f'IF({p(f"APot_{n}_{k}")}="{X}",{R(f"pg_{n}_{k}",L)},0)'
                                                     for k in SLOTS) + ")"))
            e.add("pen", f"p{X}q_{n}", "Crystallised part available after annuity purchases",
                  lambda L, P, n=n, X=X: (f"=MAX(0,({R(f'p{X}s_{n}',L)}-{R(f'p{X}t_{n}',L)}-{R(f'p{X}b_{n}',L)})"
                                          f"*(1-{R(f'p{X}u_{n}',L)}))"))
            e.add("pen", f"p{X}y_{n}", "Drawdown from the crystallised part (fully taxable)",
                  lambda L, P, n=n, X=X: (f"=IF({R(f'crav_{n}',L)}>0,{R(f'wcr_{n}',L)}*{R(f'p{X}q_{n}',L)}"
                                          f"/{R(f'crav_{n}',L)},0)"))
            e.add("pen", f"p{X}w_{n}", "Drawdown withdrawals (all)",
                  lambda L, P, n=n, X=X: (f"={R(f'p{X}y_{n}',L)}+IF({R(f'ufav_{n}',L)}-{R(f'crav_{n}',L)}>0,"
                                          f"({R(f'wuf_{n}',L)}-{R(f'wcr_{n}',L)})*({R(f'p{X}s_{n}',L)}"
                                          f"-{R(f'p{X}t_{n}',L)}+{R(f'p{X}c_{n}',L)}-{R(f'p{X}b_{n}',L)}"
                                          f"-{R(f'p{X}q_{n}',L)})/({R(f'ufav_{n}',L)}-{R(f'crav_{n}',L)}),0)"))
            e.add("pen", f"p{X}g_{n}", "Investment growth",
                  lambda L, P, n=n, X=X: (f"=({R(f'p{X}s_{n}',L)}-{R(f'p{X}t_{n}',L)}-{R(f'p{X}b_{n}',L)}"
                                          f"-{R(f'p{X}w_{n}',L)}+{R(f'p{X}c_{n}',L)}/2)*GrowPen*{R('yf',L)}"))
            e.add("pen", f"p{X}e_{n}", "Pot at end of year",
                  lambda L, P, n=n, X=X: (f"={R(f'p{X}s_{n}',L)}-{R(f'p{X}t_{n}',L)}+{R(f'p{X}c_{n}',L)}"
                                          f"-{R(f'p{X}b_{n}',L)}-{R(f'p{X}w_{n}',L)}+{R(f'p{X}g_{n}',L)}"),
                  style="b,t")
            e.add("pen", f"p{X}ke_{n}", "  of which crystallised",
                  lambda L, P, n=n, X=X: (f"=({R(f'p{X}q_{n}',L)}-{R(f'p{X}y_{n}',L)})"
                                          f"*(1+GrowPen*{R('yf',L)})"))
        e.head("pen", f"{who} — DRAWDOWN FUND (fixed-term maturities moved to drawdown; fully taxable)")
        e.add("pen", f"cfs_{n}", "Drawdown fund at start of year (after maturities)",
              lambda L, P, n=n: ("=" + (f"{R(f'cfe_{n}',P)}+" if P else "")
                                 + "+".join(f'IF({p(f"AMatUse_{n}_{k}")}="Move to drawdown fund",{R(f"mat_{n}_{k}",L)},0)'
                                            for k in SLOTS)))
        e.add("pen", f"cfw_{n}", "Withdrawals (taken first)",
              lambda L, P, n=n: f"=MIN({R(f'W_{n}',L)},{R(f'cfs_{n}',L)})")
        e.add("pen", f"cfg_{n}", "Investment growth",
              lambda L, P, n=n: f"=({R(f'cfs_{n}',L)}-{R(f'cfw_{n}',L)})*GrowPen*{R('yf',L)}")
        e.add("pen", f"cfe_{n}", "Drawdown fund at end of year",
              lambda L, P, n=n: f"={R(f'cfs_{n}',L)}-{R(f'cfw_{n}',L)}+{R(f'cfg_{n}',L)}", style="b,t")
        e.head("pen", f"{who} — DRAWDOWN SPLIT")
        e.add("pen", f"ufav_{n}", "Pots available after annuity purchases",
              lambda L, P, n=n: "=" + "+".join(f"{R(f'p{X}s_{n}',L)}-{R(f'p{X}t_{n}',L)}+{R(f'p{X}c_{n}',L)}"
                                              f"-{R(f'p{X}b_{n}',L)}" for X in POTS))
        e.add("pen", f"crav_{n}", "  of which crystallised (fully taxable when drawn)",
              lambda L, P, n=n: "=" + "+".join(R(f"p{X}q_{n}", L) for X in POTS))
        e.add("pen", f"wuf_{n}", "Drawdown taken from pots", lambda L, P, n=n: f"={R(f'W_{n}',L)}-{R(f'cfw_{n}',L)}")
        e.add("pen", f"wcr_{n}", "  from crystallised parts first (fully taxable)",
              lambda L, P, n=n: f"=MIN({R(f'wuf_{n}',L)},{R(f'crav_{n}',L)})")
        e.add("pen", f"wtfc_{n}", "  tax-free part (25% of the rest, within the Lump Sum Allowance)",
              lambda L, P, n=n: (f"=MIN(({R(f'wuf_{n}',L)}-{R(f'wcr_{n}',L)})*TFCPct,MAX(0,{R(f'lsa_s_{n}',L)}"
                                 f"-{R(f'etft_{n}',L)}-(" + "+".join(R(f"tfc_{n}_{k}", L) for k in SLOTS) + ")))"))
        e.add("pen", f"wtax_{n}", "Taxable drawdown", lambda L, P, n=n: f"={R(f'W_{n}',L)}-{R(f'wtfc_{n}',L)}")
        e.add("pen", f"lsa_e_{n}", "Lump Sum Allowance left at end of year",
              lambda L, P, n=n: (f"=MAX(0,{R(f'lsa_s_{n}',L)}-{R(f'etft_{n}',L)}-("
                                 + "+".join(R(f"tfc_{n}_{k}", L) for k in SLOTS) + f")-{R(f'wtfc_{n}',L)})"))
        for k in SLOTS:
            AY, APc, AT, ATm = p(f"AYr_{n}_{k}"), p(f"APct_{n}_{k}"), p(f"AType_{n}_{k}"), p(f"ATerm_{n}_{k}")
            AM, AMU, ATF, AI = p(f"AMat_{n}_{k}"), p(f"AMatUse_{n}_{k}"), p(f"ATFC_{n}_{k}"), p(f"AInc_{n}_{k}")
            AQ, AA, AG, AV = p(f"AQuote_{n}_{k}"), p(f"AAdj_{n}_{k}"), p(f"AGuar_{n}_{k}"), p(f"AVP_{n}_{k}")
            RM = p("RateMult")
            e.head("pen", f"{who} — ANNUITY PURCHASE {k}")
            e.add("pen", f"pg_{n}_{k}", "Amount taken from the pot",
                  lambda L, P, n=n, AY=AY, APc=APc, AT=AT, k=k: (
                      f"=IF(AND(Inc_{n}=1,{Y(L)}={AY},{APc}>0),"
                      f'IF(AND({p("AnnMode")}="Automatic",{AT}="Lifetime",{AY}={R("sz_fay",L)}),'
                      f'MIN({APc},CEILING({APc}*{R("sz_s",L)},0.01)),{APc})'
                      f"*IF({p(f'APot_{n}_{k}')}=\"A\",{R(f'pAs_{n}',L)}-{R(f'pAt_{n}',L)},"
                      f"IF({p(f'APot_{n}_{k}')}=\"B\",{R(f'pBs_{n}',L)}-{R(f'pBt_{n}',L)},"
                      f"{R(f'pCs_{n}',L)}-{R(f'pCt_{n}',L)})),0)"))
            e.add("pen", f"tfc_{n}_{k}", "Tax-free cash taken",
                  lambda L, P, n=n, k=k, ATF=ATF: (
                      f'=IF({ATF}="Yes",MIN({R(f"pg_{n}_{k}",L)}*TFCPct*'
                      f'IF({p(f"APot_{n}_{k}")}="A",{R(f"pAu_{n}",L)},IF({p(f"APot_{n}_{k}")}="B",'
                      f'{R(f"pBu_{n}",L)},{R(f"pCu_{n}",L)})),MAX(0,{R(f"lsa_s_{n}",L)}-{R(f"etft_{n}",L)}'
                      + "".join(f"-{R(f'tfc_{n}_{j}',L)}" for j in SLOTS if j < k) + ")),0)"))
            e.add("pen", f"prem_{n}_{k}", "Annuity price paid",
                  lambda L, P, n=n, k=k: f"={R(f'pg_{n}_{k}',L)}-{R(f'tfc_{n}_{k}',L)}")
            e.add("pen", f"price_{n}_{k}", "Annuity price (carried forward)",
                  lambda L, P, n=n, k=k, AY=AY: (f"=IF({Y(L)}={AY},{R(f'prem_{n}_{k}',L)},"
                                                 f"{prevv(f'price_{n}_{k}', P, L)})"))

            def inc_fn(L, P, n=n, k=k, AY=AY, AT=AT, ATm=ATm, AM=AM, AI=AI, AQ=AQ, AA=AA, RM=RM):
                life_rate = f"IF({AQ}>0,{AQ}/100000,{tbl(R(f'age_{n}', L), AI)})*{RM}*(1+{AA})"
                ft = f"(1-{AM}*(1+FTRate)^(-{ATm}))*FTRate/(1-(1+FTRate)^(-{ATm}))"
                ft_rate = f"IF({AQ}>0,{AQ}/100000,{ft})*{RM}*(1+{AA})"
                first = f'{R(f"prem_{n}_{k}",L)}*IF({AT}="Fixed-term",{ft_rate},{life_rate})'
                prev = prevv(f"inc_{n}_{k}", P, L)
                cont = f'IF(AND({Y(L)}>{AY},OR({AT}="Lifetime",{Y(L)}<{AY}+{ATm})),{prev}*(1+{esc(AI)}),0)'
                return f"=IF(AND({Y(L)}={AY},{R(f'prem_{n}_{k}',L)}>0),{first},{cont})"
            e.add("pen", f"inc_{n}_{k}", "Annuity income", inc_fn, style="b")
            e.add("pen", f"mat_{n}_{k}", "Fixed-term maturity amount (paid this year)",
                  lambda L, P, n=n, k=k, AY=AY, AT=AT, ATm=ATm, AM=AM: (
                      f'=IF(AND({AT}="Fixed-term",{Y(L)}={AY}+{ATm}),{AM}*{R(f"price_{n}_{k}",L)},0)'))

            def matinc_fn(L, P, n=n, k=k, AMU=AMU, AI=AI, RM=RM):
                prev = prevv(f"matinc_{n}_{k}", P, L)
                return (f'=IF(AND({AMU}="Buy lifetime annuity",{R(f"mat_{n}_{k}",L)}>0),'
                        f"{R(f'mat_{n}_{k}',L)}*{tbl(R(f'age_{n}', L), AI)}*{RM},{prev}*(1+{esc(AI)}))")
            e.add("pen", f"matinc_{n}_{k}", "Lifetime annuity bought at maturity: income", matinc_fn)
            e.add("pen", f"cum_{n}_{k}", "Annuity income paid to date",
                  lambda L, P, n=n, k=k: f"={prevv(f'cum_{n}_{k}', P, L)}+{R(f'inc_{n}_{k}',L)}")
            e.add("pen", f"ftd_{n}_{k}", "Fixed-term maturity amount still due",
                  lambda L, P, n=n, k=k, AY=AY, AT=AT, ATm=ATm, AM=AM: (
                      f'=IF(AND({AT}="Fixed-term",{Y(L)}>={AY},{Y(L)}<{AY}+{ATm}),{AM}*{R(f"price_{n}_{k}",L)},0)'))
            e.add("pen", f"dv_{n}_{k}", "Value paid on death (guarantee + protection + maturity due)",
                  lambda L, P, n=n, k=k, AY=AY, AT=AT, AG=AG, AV=AV: (
                      f"={R(f'inc_{n}_{k}',L)}*MAX(0,{AY}+{AG}-{Y(L)}-1)"
                      f'+IF(AND({AT}="Lifetime",{R(f"price_{n}_{k}",L)}>0),MAX(0,{AV}*{R(f"price_{n}_{k}",L)}'
                      f"-{R(f'cum_{n}_{k}',L)}),0)+{R(f'ftd_{n}_{k}',L)}"))
        PY, PA_, PQ, PI, PC, PG = (p(f"PLAYr_{n}"), p(f"PLAAmt_{n}"), p(f"PLAQuote_{n}"), p(f"PLAInc_{n}"),
                                   p(f"PLACap_{n}"), p(f"PLAGuar_{n}"))
        e.head("pen", f"{who} — PURCHASED LIFE ANNUITY")
        e.add("pen", f"plap_{n}", "Amount paid (from cash, then ISAs)",
              lambda L, P, n=n, PY=PY, PA_=PA_: f"=IF(AND(Inc_{n}=1,{Y(L)}={PY},{PA_}>0),{PA_},0)")
        e.add("pen", f"plai_{n}", "Income",
              lambda L, P, n=n, PQ=PQ, PI=PI: (
                  f"=IF({R(f'plap_{n}',L)}>0,{R(f'plap_{n}',L)}*IF({PQ}>0,{PQ}/100000,"
                  f"{tbl(R(f'age_{n}',L), PI)}*PLAPct)*{p('RateMult')},{prevv(f'plai_{n}', P, L)}*(1+{esc(PI)}))"),
              style="b")
        e.add("pen", f"plac_{n}", "  of which tax-free capital part",
              lambda L, P, n=n, PC=PC: f"={R(f'plai_{n}',L)}*{PC}")
        e.add("pen", f"plaint_{n}", "  of which taxable interest part (savings income)",
              lambda L, P, n=n: f"={R(f'plai_{n}',L)}-{R(f'plac_{n}',L)}")
        e.add("pen", f"pladv_{n}", "Guaranteed payments still due on death",
              lambda L, P, n=n, PY=PY, PG=PG: f"={R(f'plai_{n}',L)}*MAX(0,{PY}+{PG}-{Y(L)}-1)")

    # ------------------------------------------------ DRAWDOWN & HOUSEHOLD SAVINGS
    e.head("dd", "DRAWDOWN FROM PENSION POTS")
    for n in PERS:
        who = "You" if n == 1 else "Partner"
        e.add("dd", f"acc_{n}", f"{who}: pensions accessible this year (1 = yes)",
              lambda L, P, n=n: f"=IF(AND(Inc_{n}=1,{Y(L)}>=AccYr_{n}),1,0)", NUM)
        e.add("dd", f"rule_{n}", f"{who}: order of spending this year",
              lambda L, P, n=n: f"=IF({Y(L)}<SPYr_{n},DrawPre,DrawPost)", "@")
        e.add("dd", f"avail_{n}", f"{who}: available for drawdown",
              lambda L, P, n=n: f"={R(f'cfs_{n}',L)}+{R(f'ufav_{n}',L)}")
        e.add("dd", f"i0_{n}", f"{who}: other taxable income (excluding drawdown and savings)",
              lambda L, P, n=n: (f"={R(f't_sp_{n}',L)}+{R(f't_db_{n}',L)}+{R(f't_earn_{n}',L)}+{R(f't_ann_{n}',L)}"
                                 f"+{R(f't_rent_{n}',L)}+{R(f't_oth_{n}',L)}"))
        e.add("dd", f"t0_{n}", f"{who}: income tax on that income (estimate)",
              lambda L, P, n=n: "=" + nstax(R(f"i0_{n}", L), R("thr", L)))
    e.add("dd", "need", "Household: spending not covered by other income after tax",
          lambda L, P: ("=MAX(0,-" + R("regexp", L) + "-("
                        + "+".join(f"{R(f'i0_{n}',L)}+{R(f'pla_{n}',L)}-{R(f't0_{n}',L)}-{R(f'ni_{n}',L)}"
                                   for n in PERS) + "))"))
    e.add("dd", "savav", "Household: cash above the buffer and ISAs available, after this year's lump sums",
          lambda L, P: (f"=MAX(0,{R('cashs',L)}+{R('cint',L)}-Buffer)+{R('isas',L)}+{R('tfcin',L)}"
                        f"+{R('plaout',L)}+{R('oneoff',L)}"))
    e.add("dd", "needsav", "Household: need left once cash and ISAs are used",
          lambda L, P: f"=MAX(0,{R('need',L)}-{R('savav',L)})")
    for n in PERS:
        who = "You" if n == 1 else "Partner"
        e.add("dd", f"share_{n}", f"{who}: share of the need drawn from your pots",
              lambda L, P, n=n: (f"=IFERROR({R(f'acc_{n}',L)}*{R(f'avail_{n}',L)}/({R('acc_1',L)}*{R('avail_1',L)}"
                                 f"+{R('acc_2',L)}*{R('avail_2',L)}),0)"), PCT)
        e.add("dd", f"lsaav_{n}", f"{who}: Lump Sum Allowance available for drawdown",
              lambda L, P, n=n: (f"=MAX(0,{R(f'lsa_s_{n}',L)}-{R(f'etft_{n}',L)}-("
                                 + "+".join(R(f"tfc_{n}_{k}", L) for k in SLOTS) + "))"))
        # solver (Newton iterations), hidden rows
        e.add("dd", f"sN_{n}", f"{who}: solver — net amount needed",
              lambda L, P, n=n: (f'=IF({R(f"rule_{n}",L)}="Pensions first",MAX({R("need",L)},{R("needsav",L)}),'
                                 f'{R("needsav",L)})*{R(f"share_{n}",L)}'), style="solver")

        def xexpr(L, w, n):
            return (f"{R(f'i0_{n}',L)}+{w}-MIN(MAX(0,{w}-{R(f'cfs_{n}',L)}-{R(f'crav_{n}',L)})*TFCPct,"
                    f"{R(f'lsaav_{n}',L)})")
        for it in range(5):
            if it == 0:
                e.add("dd", f"sW{it}_{n}", f"{who}: solver — gross withdrawal, try {it+1}",
                      lambda L, P, n=n: f"={R(f'sN_{n}',L)}", style="solver")
            else:
                e.add("dd", f"sW{it}_{n}", f"{who}: solver — gross withdrawal, try {it+1}",
                      lambda L, P, n=n, it=it: (
                          f"=MAX(0,{R(f'sW{it-1}_{n}',L)}+({R(f'sN_{n}',L)}-({R(f'sW{it-1}_{n}',L)}"
                          f"-({R(f'sT{it-1}_{n}',L)}-{R(f't0_{n}',L)})))*100/MAX(1,100-({R(f'sTp{it-1}_{n}',L)}"
                          f"-{R(f'sT{it-1}_{n}',L)})))"), style="solver")
            e.add("dd", f"sX{it}_{n}", f"{who}: solver — taxable income",
                  lambda L, P, n=n, it=it: "=" + xexpr(L, R(f"sW{it}_{n}", L), n), style="solver")
            e.add("dd", f"sT{it}_{n}", f"{who}: solver — tax",
                  lambda L, P, n=n, it=it: "=" + nstax(R(f"sX{it}_{n}", L), R("thr", L)), style="solver")
            e.add("dd", f"sXp{it}_{n}", f"{who}: solver — taxable income +£100",
                  lambda L, P, n=n, it=it: "=" + xexpr(L, f"({R(f'sW{it}_{n}',L)}+100)", n), style="solver")
            e.add("dd", f"sTp{it}_{n}", f"{who}: solver — tax +£100",
                  lambda L, P, n=n, it=it: "=" + nstax(R(f"sXp{it}_{n}", L), R("thr", L)), style="solver")
        e.add("dd", f"sW_{n}", f"{who}: solver — result",
              lambda L, P, n=n: (f"=MAX(0,{R(f'sW4_{n}',L)}+({R(f'sN_{n}',L)}-({R(f'sW4_{n}',L)}"
                                 f"-({R(f'sT4_{n}',L)}-{R(f't0_{n}',L)})))*100/MAX(1,100-({R(f'sTp4_{n}',L)}"
                                 f"-{R(f'sT4_{n}',L)})))"), style="solver")

        def method_fn(L, P, n=n):
            cf = f"({R(f'cfs_{n}', L)}+{R(f'crav_{n}', L)})"   # fully taxable sources
            thr = R("thr", L)

            def tgt(target):
                gap = f"MAX(0,{target}-{R(f'i0_{n}',L)})"
                return f"IF({gap}<={cf},{gap},{cf}+({gap}-{cf})/(1-IF({R(f'lsaav_{n}',L)}>0,TFCPct,0)))"
            rule = R(f"rule_{n}", L)
            band = f'(PA+IF(Region="Scotland",Scot_Band3,rUK_Band1))*{thr}'
            other = (f'IF({rule}="Pension to personal allowance",{tgt(f"PA*{thr}")},'
                     f'IF({rule}="Pension to basic-rate band",{tgt(band)},'
                     f'IF({rule}="Custom target",{tgt(f"Target_{n}*{thr}")},Fixed_{n}*(1+Infl)^{yrs(L)})))')
            return (f'=IF(OR({rule}="Pensions first",{rule}="Cash and ISAs first"),{R(f"sW_{n}",L)},'
                    f'MAX({R(f"sW_{n}",L)},{other}))')
        e.add("dd", f"wm_{n}", f"{who}: withdrawal from the chosen order of spending", method_fn)
        if e.main:
            e.add("dd", f"ovr_{n}", f"{who}: OVERRIDE — type an amount to replace the method for that year",
                  None, style="input")
            e.add("dd", f"W_{n}", f"{who}: PENSION DRAWDOWN (gross)",
                  lambda L, P, n=n: (f"=IF({R(f'acc_{n}',L)}=1,MIN({R(f'avail_{n}',L)},MAX(0,"
                                     f"IF(ISNUMBER({R(f'ovr_{n}',L)}),{R(f'ovr_{n}',L)},{R(f'wm_{n}',L)}))),0)"),
                  style="b,t")
        else:
            e.add("dd", f"W_{n}", f"{who}: PENSION DRAWDOWN (gross)",
                  lambda L, P, n=n: f"=IF({R(f'acc_{n}',L)}=1,MIN({R(f'avail_{n}',L)},MAX(0,{R(f'wm_{n}',L)})),0)",
                  style="b,t")
    e.gap("dd")
    e.head("dd", "HOUSEHOLD ISAs & CASH")
    e.add("dd", "isas", "ISAs at start of year", lambda L, P: "=ISAStart" if P is None else f"={R('isae',P)}")
    e.add("dd", "cashs", "Cash at start of year", lambda L, P: "=CashStart" if P is None else f"={R('cashe',P)}")
    e.add("dd", "cint", "Cash interest (on the start-of-year balance; taxed as savings)",
          lambda L, P: f"={R('cashs',L)}*GrowCash*{R('yf',L)}")
    e.add("dd", "flow_d", "Net cash flow (from Phase Plan)", lambda L, P: f"={R('flow',L)}", style="link")
    e.add("dd", "toisa", "Surplus paid into ISAs (up to the allowances)",
          lambda L, P: f"=MIN(MAX(0,{R('flow_d',L)}),ISAAllow*(Inc_1+Inc_2))")
    e.add("dd", "tocash", "Surplus paid into cash", lambda L, P: f"=MAX(0,{R('flow_d',L)})-{R('toisa',L)}")
    e.add("dd", "deficit", "Shortfall to cover", lambda L, P: f"=MAX(0,-{R('flow_d',L)})")
    e.add("dd", "fcash", "Taken from cash above the buffer",
          lambda L, P: f"=MIN({R('deficit',L)},MAX(0,{R('cashs',L)}+{R('cint',L)}-Buffer))")
    e.add("dd", "fisa", "Taken from ISAs",
          lambda L, P: f"=MIN({R('isas',L)},{R('deficit',L)}-{R('fcash',L)})")
    e.add("dd", "fbuf", "Taken from the cash buffer",
          lambda L, P: (f"=MAX(0,MIN({R('cashs',L)}+{R('cint',L)}-{R('fcash',L)},"
                        f"{R('deficit',L)}-{R('fcash',L)}-{R('fisa',L)}))"))
    e.add("dd", "unf", "UNFUNDED SHORTFALL",
          lambda L, P: f"={R('deficit',L)}-{R('fcash',L)}-{R('fisa',L)}-{R('fbuf',L)}", style="red")
    e.add("dd", "spare", "Spare cash moved into ISAs",
          lambda L, P: (f'=IF(MoveCash="Yes",MIN(MAX(0,ISAAllow*(Inc_1+Inc_2)-{R("toisa",L)}),'
                        f"MAX(0,{R('cashs',L)}+{R('cint',L)}+{R('tocash',L)}-{R('fcash',L)}-{R('fbuf',L)}-Buffer)),0)"))
    e.add("dd", "isag", "ISA growth (tax-free)",
          lambda L, P: f"=({R('isas',L)}+{R('toisa',L)}+{R('spare',L)}-{R('fisa',L)})*GrowISA*{R('yf',L)}")
    e.add("dd", "isae", "ISAs at end of year",
          lambda L, P: f"={R('isas',L)}+{R('toisa',L)}+{R('spare',L)}-{R('fisa',L)}+{R('isag',L)}", style="b,t")
    e.add("dd", "cashe", "Cash at end of year",
          lambda L, P: (f"={R('cashs',L)}+{R('cint',L)}+{R('tocash',L)}-{R('fcash',L)}-{R('fbuf',L)}"
                        f"-{R('spare',L)}"), style="b,t")
    e.add("dd", "flag", "Helper: tax year if there is a shortfall, else 9999",
          lambda L, P: f"=IF({R('unf',L)}>0.5,{Y(L)},9999)", YR, style="note")

    # ------------------------------------------------ NET WORTH
    e.head("nw", "ASSETS (end of year)")
    for n in PERS:
        e.add("nw", f"nwp_{n}", f"{'Your' if n == 1 else 'Partner'} pension pots and drawdown fund",
              lambda L, P, n=n: "=" + "+".join(R(f"p{X}e_{n}", L) for X in POTS) + f"+{R(f'cfe_{n}',L)}",
              style="link")
    e.add("nw", "nwftm", "Fixed-term annuity maturity amounts still due",
          lambda L, P: "=" + "+".join(R(f"ftd_{n}_{k}", L) for n in PERS for k in SLOTS), style="link")
    e.add("nw", "nwisa", "ISAs", lambda L, P: f"={R('isae',L)}", style="link")
    e.add("nw", "nwcash", "Cash savings", lambda L, P: f"={R('cashe',L)}", style="link")
    e.add("nw", "nwhome", "Main home equity (value less mortgage, approx.)",
          lambda L, P: f"=Home*(1+HomeG)^{yrs(L)}-MortBal*MAX(0,MortEnd-{Y(L)})/MAX(1,MortEnd-StartYr+1)")
    e.add("nw", "nwoth", "Other assets", lambda L, P: f"=Other*(1+OtherG)^{yrs(L)}")
    e.add("nw", "nwtot", "TOTAL NET WORTH", lambda L, P: f"=SUM({R('nwp_1',L)}:{R('nwoth',L)})", style="b,t")
    e.add("nw", "nwreal", "Total net worth in today's money", lambda L, P: f"={R('nwtot',L)}/(1+Infl)^{yrs(L)}")
    e.gap("nw")
    e.head("nw", "GUARANTEED INCOME")
    e.add("nw", "gi", "State Pension + defined benefit + annuities (household)",
          lambda L, P: "=" + "+".join(f"{R(f'sp_{n}',L)}+{R(f'db_{n}',L)}+{R(f'ann_{n}',L)}+{R(f'pla_{n}',L)}"
                                      for n in PERS))
    e.add("nw", "gireal", "Guaranteed income in today's money", lambda L, P: f"={R('gi',L)}/(1+Infl)^{yrs(L)}")
    e.add("nw", "tfcall", "Tax-free cash taken this year (annuities, early lump sums and drawdown)",
          lambda L, P: f"={R('tfcin',L)}+{R('wtfc_1',L)}+{R('wtfc_2',L)}")
    e.gap("nw")
    e.head("nw", "INHERITANCE TAX — indicative only")
    e.add("nw", "estpen", "Pensions and annuity death benefits counted in the estate",
          lambda L, P: (f"=IF({Y(L)}>=PenIHTYr,{R('nwp_1',L)}+{R('nwp_2',L)}+"
                        + "+".join(R(f"dv_{n}_{k}", L) for n in PERS for k in SLOTS) + ",0)"))
    e.add("nw", "estate", "Estate for inheritance tax",
          lambda L, P: (f"={R('nwtot',L)}-{R('nwp_1',L)}-{R('nwp_2',L)}-{R('nwftm',L)}+{R('estpen',L)}"
                        f"+{R('pladv_1',L)}+{R('pladv_2',L)}"))
    e.add("nw", "nrb", "Nil-rate bands", lambda L, P: "=NRB*(Inc_1+Inc_2)")
    e.add("nw", "rnrb", "Residence nil-rate bands (after taper)",
          lambda L, P: (f'=IF(AND(HomeDesc="Yes",Home>0),MIN({R("nwhome",L)},MAX(0,RNRB*(Inc_1+Inc_2)'
                        f"-MAX(0,{R('estate',L)}-RNRBTaper)/2)),0)"))
    e.add("nw", "iht", "INDICATIVE INHERITANCE TAX",
          lambda L, P: f"=MAX(0,{R('estate',L)}-{R('nrb',L)}-{R('rnrb',L)})*IHTRate", style="b,t")


def year_header(ws, title, self_years):
    ws["A1"] = title
    ws["A1"].font = F_TITLE
    ws["A2"] = "Tax year"
    ws["A3"] = "Tax year starting"
    ws["A2"].font = F_HEAD
    ws["A2"].fill = FILL_HEAD
    for i, L in enumerate(COLS):
        if self_years:
            ws[f"{L}3"] = "=StartYr" if i == 0 else f"={COLS[i-1]}3+1"
        else:
            ws[f"{L}3"] = f"='Phase Plan'!{L}3"
            ws[f"{L}3"].font = F_LINK
        ws[f"{L}3"].number_format = YR
        ws[f"{L}2"] = f'={L}3&"/"&RIGHT({L}3+1,2)'
        ws[f"{L}2"].font = F_HEAD
        ws[f"{L}2"].fill = FILL_HEAD
        ws[f"{L}2"].alignment = Alignment(horizontal="center")
        ws.column_dimensions[L].width = 11
    ws.column_dimensions["A"].width = 58
    ws.freeze_panes = "B4"


# ---- main engine
Pp = wb.create_sheet("Phase Plan")
Tt = wb.create_sheet("Tax Calculator")
Pn = wb.create_sheet("Pensions & Annuities")
Dd = wb.create_sheet("Drawdown & ISA")
Nw = wb.create_sheet("Net Worth")
year_header(Pp, "ANNUAL CASH FLOW PLAN (nominal £, one column per tax year)", True)
year_header(Tt, "INCOME TAX & NATIONAL INSURANCE (each person taxed separately)", False)
year_header(Pn, "PENSION POTS, ANNUITIES AND THE LUMP SUM ALLOWANCE", False)
year_header(Dd, "DRAWDOWN, ISAs & CASH", False)
year_header(Nw, "NET WORTH, GUARANTEED INCOME AND INHERITANCE TAX (end of each tax year, nominal £)", False)
main = Engine({"plan": Pp, "tax": Tt, "pen": Pn, "dd": Dd, "nw": Nw}, main=True)
build_engine(main)
nxt = main.layout({Pp: 5, Tt: 5, Pn: 5, Dd: 5, Nw: 5})
main.write()
Pp.cell(nxt[Pp] + 1, 1, ("Phases: 1 Bridge = not every pension can be accessed yet · 2 Before State Pension · "
                          "3 State Pension = at least one State Pension paid · 4 Later life = you are 75 or over.")).font = F_NOTE
Dd.cell(nxt[Dd] + 1, 1, (
    "Drawdown is taken first from any drawdown fund, then from the pots in proportion to their size; 25% of pot "
    "withdrawals is tax-free until the Lump Sum Allowance is used. The order of spending (Assumptions) decides whether "
    "pensions or cash and ISAs are used first; pensions are always used once cash and ISAs run out. The solver finds the gross amount "
    "that leaves enough after tax (the hidden solver rows can be expanded with the + at the left). Overrides: type an "
    "amount in the shaded row for any year; delete it to return to the method.")).font = F_NOTE
Tt.cell(nxt[Tt] + 1, 1, (
    "Simplifications: earnings are taxed in full (pension contributions are not deducted); the drawdown solver "
    "ignores savings and property tax, so any difference is covered from cash; ages are the age reached during "
    "the tax year.")).font = F_NOTE
Nw.cell(nxt[Nw] + 1, 1, (
    "Indicative only: assumes everything passes on the last death with full transfer of unused bands; ignores gifts, "
    "trusts, reliefs and income tax beneficiaries pay on inherited pensions. Use with a solicitor or adviser.")).font = F_NOTE
chart = BarChart()
chart.type = "col"
chart.grouping = "stacked"
chart.overlap = 100
chart.title = "Net worth by asset (nominal £)"
chart.y_axis.title = "£"
chart.y_axis.numFmt = "£#,##0"
r1 = main.loc["nwp_1"][1]
r2 = main.loc["nwoth"][1]
chart.add_data(Reference(Nw, min_col=1, max_col=last_col, min_row=r1, max_row=r2), from_rows=True,
               titles_from_data=True)
chart.set_categories(Reference(Nw, min_col=first_col, max_col=last_col, min_row=2, max_row=2))
chart.roundedCorners = False
chart.legend.position = "b"
chart.legend.overlay = False
chart.title.overlay = False
chart.y_axis.title.overlay = False
chart.x_axis.delete = False
chart.y_axis.delete = False
chart.height = 9
chart.width = 28
Nw.add_chart(chart, f"B{nxt[Nw] + 4}")

# ---- comparison scenarios
SCEN = []


def annuity_only(rise):
    o = {}
    for n in PERS:
        for k, X in zip(SLOTS, POTS):
            o.update({f"AYr_{n}_{k}": f"=CmpYr_{n}", f"APot_{n}_{k}": X, f"APct_{n}_{k}": 1,
                      f"AType_{n}_{k}": "Lifetime", f"ATFC_{n}_{k}": "Yes",
                      f"AInc_{n}_{k}": "=CmpRise" if rise else "Level",
                      f"AQuote_{n}_{k}": 0, f"AAdj_{n}_{k}": 0, f"AGuar_{n}_{k}": 0, f"AVP_{n}_{k}": 0})
        o[f"PLAAmt_{n}"] = 0
    o["AnnMode"] = "Fixed %"
    return o


drawdown_only = {f"APct_{n}_{k}": 0 for n in PERS for k in SLOTS}
drawdown_only.update({f"PLAAmt_{n}": 0 for n in PERS})
scen_defs = [
    ("Your plan, lower annuity rates", "Scn_Low", {"RateMult": "=RateLow"}),
    ("Your plan, higher annuity rates", "Scn_High", {"RateMult": "=RateHigh"}),
    ("Drawdown only (no annuities)", "Scn_Drawdown", drawdown_only),
    ("Annuity only, level income", "Scn_AnnLevel", annuity_only(False)),
    ("Annuity only, rising income", "Scn_AnnRising", annuity_only(True)),
]
for title, sname, ov in scen_defs:
    ws = wb.create_sheet(sname)
    year_header(ws, f"COMPARISON SCENARIO: {title} (calculation sheet)", True)
    ws["A4"] = "Settings that differ from your plan:"
    ws["A4"].font = F_BOLD
    over = {}
    r = 5
    for nm, val in ov.items():
        ws.cell(r, 1, nm).font = F_NOTE
        c = ws.cell(r, 2, val)
        c.font = F_BASE
        over[nm] = f"'{sname}'!$B${r}"
        r += 1
    eng = Engine({s: ws for s in ("plan", "tax", "pen", "dd", "nw")}, over=over, main=False)
    build_engine(eng)
    eng.layout({ws: r + 1})
    eng.write()
    ws.sheet_state = "hidden"
    SCEN.append((title, eng))

# ================================================================== COMPARISON
Cm = wb.create_sheet("Comparison")
Cm["A1"] = "STRATEGY COMPARISON — the same inputs, worked out different ways"
Cm["A1"].font = F_TITLE
Cm["A2"] = ("Your plan uses your settings on Assumptions. Annuity-only strategies use every pot at the comparison "
            "purchase year with the 25% tax-free cash taken. Lower and higher rates show your plan with annuity "
            "rates 20% lower or higher. Amounts in today's money are deflated by the inflation assumption.")
Cm["A2"].font = F_NOTE
engines = [("Your plan", main)] + SCEN
heads = ["Measure"] + [t for t, _ in engines]
for i, h in enumerate(heads, start=1):
    c = Cm.cell(4, i, h)
    c.font = F_HEAD
    c.fill = FILL_HEAD
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center" if i > 1 else "left")
Cm.row_dimensions[4].height = 42


def yrs_rng(e):
    ws = e.sheets["plan"]
    return f"'{ws.title}'!$B$3:${LAST}$3"


metrics = [
    ("Tax-free cash taken by the planning age", lambda e: f"=SUMIFS({e.rng('tfcall')},{yrs_rng(e)},\"<=\"&ReportYr)", GBP),
    ("Guaranteed income a year, first full year with every State Pension (today's money)",
     lambda e: (f"=IFERROR(INDEX({e.rng('gireal')},MATCH(MAX(IF(Inc_1=1,SPYr_1,0),IF(Inc_2=1,SPYr_2,0))+1,"
                f"{yrs_rng(e)},0)),\"n/a\")"), GBP),
    ("Guaranteed income a year at the planning age (today's money)",
     lambda e: f"=IFERROR(INDEX({e.rng('gireal')},MATCH(ReportYr,{yrs_rng(e)},0)),\"n/a\")", GBP),
    ("Income tax paid to the planning age", lambda e: f"=SUMIFS({e.rng('tth')},{yrs_rng(e)},\"<=\"&ReportYr)", GBP),
    ("Income tax paid to the plan end age", lambda e: f"=SUMIFS({e.rng('tth')},{yrs_rng(e)},\"<=\"&EndYr)", GBP),
    ("Pension pots left at the planning age",
     lambda e: f"=IFERROR(INDEX({e.rng('nwp_1')},MATCH(ReportYr,{yrs_rng(e)},0))+INDEX({e.rng('nwp_2')},"
               f"MATCH(ReportYr,{yrs_rng(e)},0)),\"n/a\")", GBP),
    ("Net worth at the planning age (today's money)",
     lambda e: f"=IFERROR(INDEX({e.rng('nwreal')},MATCH(ReportYr,{yrs_rng(e)},0)),\"n/a\")", GBP),
    ("Net worth at the plan end age (today's money)",
     lambda e: f"=IFERROR(INDEX({e.rng('nwreal')},MATCH(EndYr,{yrs_rng(e)},0)),\"n/a\")", GBP),
    ("Indicative inheritance tax at the planning age",
     lambda e: f"=IFERROR(INDEX({e.rng('iht')},MATCH(ReportYr,{yrs_rng(e)},0)),\"n/a\")", GBP),
    ("First tax year with an unfunded shortfall",
     lambda e: (f"=IF(MINIFS({e.rng('flag')},{yrs_rng(e)},\"<=\"&EndYr)=9999,\"None\","
                f"MINIFS({e.rng('flag')},{yrs_rng(e)},\"<=\"&EndYr))"), "@"),
]
for i, (label, fn, fmt) in enumerate(metrics):
    r = 5 + i
    Cm.cell(r, 1, label)
    for j, (_, e) in enumerate(engines):
        c = Cm.cell(r, 2 + j, fn(e).replace("MINIFS(", "_xlfn.MINIFS("))
        c.number_format = fmt
        c.font = F_LINK
        c.alignment = Alignment(horizontal="right")
rr = 5 + len(metrics) + 1
Cm.cell(rr, 1, "Reading the table").font = F_BOLD
notes = [
    "Guaranteed income lasts for life (except fixed-term annuities); drawdown income lasts only while the pots last.",
    "An annuity normally stops on death, so less is left to pass on, but it also stops counting for inheritance tax.",
    "Buying an annuity cannot be undone. Rates on the day of purchase decide the income; get real quotes first.",
    "The planning age and plan end age are set on Assumptions. This is a planning model, not financial advice.",
]
for i, t in enumerate(notes):
    Cm.cell(rr + 1 + i, 1, "• " + t).font = F_NOTE
Cm.column_dimensions["A"].width = 64
for j in range(len(engines)):
    Cm.column_dimensions[get_column_letter(2 + j)].width = 17

# ================================================================== COVER
C = wb.create_sheet("Cover", 0)
C["A1"] = "PERSONAL RETIREMENT CASH FLOW PLAN — UNITED KINGDOM"
C["A1"].font = F_TITLE
C["A2"] = '=Name_1&IF(Inc_2=1," & "&Name_2,"")&"  |  Plan starts tax year "&StartYr&"/"&RIGHT(StartYr+1,2)'
C["A3"] = ("Prepared [Month Year]  |  A planning model, not regulated financial advice. "
           "Review with a regulated financial adviser before acting.")
C["A3"].font = F_NOTE


def cov(r, label, formula, fmt=GBP):
    C.cell(r, 2, label)
    c = C.cell(r, 3, formula)
    c.number_format = fmt
    c.font = F_LINK
    c.alignment = Alignment(horizontal="left")


C.cell(5, 2, "KEY FIGURES").font = F_BOLD
cov(6, "Pension pots at plan start", "=" + "+".join(f"PotPS_{n}_{X}*Inc_{n}" for n in PERS for X in POTS))
cov(7, "ISAs and cash at plan start", "=ISAStart+CashStart")
cov(8, "Guaranteed income a year, first full year with every State Pension (today's money)", "=Comparison!B6")
cov(9, "Income tax paid to the planning age", "=Comparison!B8")
cov(10, "Net worth at the planning age (today's money)", "=Comparison!B11")
cov(11, "Net worth at the plan end age (today's money)", "=Comparison!B12")
cov(12, "Indicative inheritance tax at the planning age", "=Comparison!B13")
cov(13, "First tax year with an unfunded shortfall", "=Comparison!B14", "@")
cov(14, "Order of spending (before / after State Pension)", '=DrawPre&" / "&DrawPost', "@")
cov(15, "Tax region", "=Region", "@")
_fay = f"INDEX({main.rng('sz_fay')},1,1)"
_col = f"{_fay}-StartYr+1"
cov(16, "Annuity size",
    f'=IF({_fay}=9999,"No lifetime annuity",IF(AnnMode="Automatic","Automatic: "&TEXT(CEILING(INDEX({main.rng("sz_s")},1,{_col}),0.01),"0%")'
    f'&" of each chosen pot (of its maximum % on Assumptions), bought in "&{_fay}&"/"&RIGHT({_fay}+1,2),"Fixed % (set on Assumptions)"))', "@")
cov(17, "Guaranteed income after tax against the target (Automatic)",
    f'=IF(OR(AnnMode<>"Automatic",{_fay}=9999),"n/a",IF(INDEX({main.rng("sz_gap")},1,{_col})>=-1,'
    f'"Target of £"&TEXT(AnnTarget,"#,##0")&" a year (today\'s money) is covered",'
    f'"Short by £"&TEXT(-INDEX({main.rng("sz_gap")},1,{_col})/(1+Infl)^(INDEX({main.rng("sz_y")},1,1)-BaseYr),"#,##0")'
    f'&" a year (today\'s money) even at the maximum %"))', "@")
C.cell(19, 2, "KEY MILESTONES (tax year)").font = F_BOLD
ms = [("You — last day of work", "StopDate_1", 1, "date"), ("Partner — last day of work", "StopDate_2", 2, "date"),
      ("You — pension access", "AccYr_1", 1, "ty"), ("Partner — pension access", "AccYr_2", 2, "ty"),
      ("You — State Pension starts", "SPDate_1", 1, "date"), ("Partner — State Pension starts", "SPDate_2", 2, "date")]
r = 20
for label, nm, n, kind in ms:
    C.cell(r, 2, person_label(label))
    if kind == "date":
        f = f'=IF(Inc_{n}=1,TEXT({nm},"d mmm yyyy"),"n/a")'
    else:
        f = f'=IF(Inc_{n}=1,{nm}&"/"&RIGHT({nm}+1,2),"n/a")'
    c = C.cell(r, 3, f)
    c.font = F_LINK
    r += 1
C.cell(r, 2, "Unused pensions count for inheritance tax")
C.cell(r, 3, '=PenIHTYr&"/"&RIGHT(PenIHTYr+1,2)').font = F_LINK
r += 2
C.cell(r, 2, "WORKBOOK GUIDE").font = F_BOLD
r += 1
C.cell(r, 2, "Full guide: Retirement-Plan-Workbook-Guide.docx, sent with this workbook "
             "(key input cells, where to read results, step-by-step tasks)").font = F_NOTE
guide = [("1. Cover", "Key figures and milestones"),
         ("2. Assumptions", "Every input: dates, pots, annuities, drawdown method and UK rules (yellow = update each April)"),
         ("3. Pre-Retirement", "Today's balances and contributions carried forward to the plan start"),
         ("4. Phase Plan", "Income, tax, spending and lump sums for each tax year, with the phase"),
         ("5. Tax Calculator", "Income tax and National Insurance for each person, including savings income"),
         ("6. Pensions & Annuities", "Each pot, annuity purchases, purchased life annuity and Lump Sum Allowance"),
         ("7. Drawdown & ISA", "Drawdown (with a year-by-year override row), ISA and cash balances"),
         ("8. Net Worth", "Wealth, guaranteed income and an indicative inheritance tax estimate"),
         ("9. Comparison", "Your plan against drawdown only, annuity only and lower or higher annuity rates")]
for a, b in guide:
    r += 1
    C.cell(r, 2, a)
    C.cell(r, 3, b)
r += 2
C.cell(r, 2, "LEGEND").font = F_BOLD
for label, font, fill, text in (("Blue text", F_INPUT, None, "Input you can change"),
                                ("Yellow fill", F_BASE, FILL_YELLOW, "Check or update every April"),
                                ("Shaded row", F_BASE, FILL_OVR, "Optional year-by-year override (Drawdown & ISA)"),
                                ("Green text", F_LINK, None, "Value pulled from another tab"),
                                ("Black text", F_BASE, None, "Formula")):
    r += 1
    c = C.cell(r, 2, label)
    c.font = font
    if fill:
        c.fill = fill
    C.cell(r, 3, text)
C.column_dimensions["A"].width = 3
C.column_dimensions["B"].width = 66
C.column_dimensions["C"].width = 80

# ---- order tabs: Cover, Assumptions, Pre-Retirement, plan tabs, Comparison, hidden scenarios
order = ["Cover", "Assumptions", "Pre-Retirement", "Phase Plan", "Tax Calculator", "Pensions & Annuities",
         "Drawdown & ISA", "Net Worth", "Comparison"] + [s for _, s, _ in scen_defs]
wb._sheets = [wb[s] for s in order]

for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and (c.font is None or c.font.name != FONT):
                c.font = F_BASE
    ws.sheet_view.showGridLines = ws.title != "Cover"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    if ws.sheet_properties.outlinePr is not None:
        ws.sheet_properties.outlinePr.summaryBelow = False
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print(f"saved {OUT}: {YEARS} plan years, {PRE} pre-retirement years, {len(NAMES)} named inputs")
