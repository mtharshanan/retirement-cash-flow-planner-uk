"""Generate the 2 questionnaire templates (single and couple) in assets/.

Usage:
    python make_questionnaires.py ASSETS_DIR

Only needed when the questions change. Each question row carries a hidden ID
(for example [[id=C5|short]]) that prepare_questionnaire.py and
read_questionnaire.py use; the same ID is shown in the "No." column.
Flags: short = kept in the short annuity section (choice 4d); db = final salary
pension only (choice 5a); ann = only when an annuity is involved (4a, 4c, 4d);
hh = one household answer (couple form); mix = only for a mix or "not sure" (4c, 4d).
"""
import sys
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

GREY = RGBColor(0x59, 0x59, 0x59)
BOX = "☐"

OPT_RELIEF = ["£ ____ a month", "Provider adds 25% tax relief", "No relief added (gross)", "Not sure"]
OPT_BASIS = ["Employee ____ %", "Employer ____ %", "Full salary", "Qualifying earnings", "Not sure (payslip attached)"]

# (id, question, default or None, required marker, options or None, flags)
SECTIONS = [
    ("A", "About you", None, [
        ("A1", "Month and year of birth", None, "*", None, ""),
        ("A2", "Last day of work, actual or planned (other dates can be tested later in the workbook)", None, "*", None, ""),
        ("A3", "State Pension forecast, £ a week (from gov.uk/check-state-pension)", None, "*", None, ""),
        ("A4", "State Pension age", "worked out from the date of birth", "", None, ""),
        ("A5", "Age at which to report results", "85; the plan always runs to age 100", "", None, ""),
        ("A6", "Current salary before tax, £ a year", None, "* if still working", None, ""),
        ("A7", "Expected yearly pay rise until the last day of work", "2.5%", "", None, ""),
        ("A8", "Other taxable income after stopping work: £ a year and last year received (for example consultancy)",
         "none", "", None, ""),
    ]),
    ("B", "Pension pots", "Up to 3 defined contribution pots per person (workplace pensions, SIPPs, personal pensions). "
                          "Leave pot 2 or 3 blank if there is no further pot.", [
        ("B1", "Pot 1: name and provider", None, "*", None, ""),
        ("B2", "Pot 1: value and statement date", None, "*", None, ""),
        ("B3", "Pot 1: personal contribution, £ a month as paid", "no contributions", "", OPT_RELIEF, ""),
        ("B4", "Pot 1: workplace contributions, employee % and employer % of pay", "none", "", OPT_BASIS, ""),
        ("B5", "Pot 2: name and provider", None, "", None, ""),
        ("B6", "Pot 2: value and statement date", None, "", None, ""),
        ("B7", "Pot 2: personal contribution, £ a month as paid", "no contributions", "", OPT_RELIEF, ""),
        ("B8", "Pot 2: workplace contributions, employee % and employer % of pay", "none", "", OPT_BASIS, ""),
        ("B9", "Pot 3: name and provider", None, "", None, ""),
        ("B10", "Pot 3: value and statement date", None, "", None, ""),
        ("B11", "Pot 3: personal contribution, £ a month as paid", "no contributions", "", OPT_RELIEF, ""),
        ("B12", "Pot 3: workplace contributions, employee % and employer % of pay", "none", "", OPT_BASIS, ""),
        ("B13", "Tax-free cash already taken from any pension, £", "none", "", None, ""),
        ("B14", "Final salary pension: scheme name and yearly amount, £ in today's money", None,
         "* for anyone who has one", None, "db"),
        ("B15", "Final salary pension: age it starts", "65", "", None, "db"),
        ("B16", "Final salary pension: yearly increase rule", "CPI capped at 2.5%", "", None, "db"),
        ("B17", "Tax-free cash taken early from a pot, before buying an annuity or drawing income "
                "(25% tax-free; the rest stays invested and is taxable when drawn)", "No", "",
         ["No", "Yes, for each time: pot, tax year and % (e.g. Pot 1, 2028, 100%): ____", "Not sure"], ""),
    ]),
    ("C", "Annuity", "An annuity converts part of a pension pot into a guaranteed income. Buying one cannot be undone.", [
        ("C1", "Pots and % of each to use for annuities",
         "Annuity: 100% of each pot. Mix: just enough to cover essential spending together with the State Pension",
         "", None, ""),
        ("C2", "What should the guaranteed income (State Pension plus annuity) cover?", "essential spending", "",
         ["Essential spending", "All spending", "A set amount, £ ____ a year in today's money"], "short,mix,hh"),
        ("C3", "When to buy: tax year or age, and whether in stages (for example part at 67, the rest at 75)",
         "the year the State Pension starts", "", None, ""),
        ("C4", "Type of annuity", "lifetime", "",
         ["Lifetime", "Fixed-term, number of years: ____", "At the end of a fixed term: buy a lifetime annuity",
          "At the end of a fixed term: move the money to drawdown"], ""),
        ("C5", "Income each year", "level", "", ["Level", "Rising 3% a year", "Rising 5% a year",
                                                  "Inflation-linked (Retail Prices Index)"], "short"),
        ("C6", "The 25% tax-free cash", "take it", "",
         ["Take it", "Use only part of the pot (the rest stays invested)",
          "Use the whole pot for a bigger annuity (tax-free cash lost)"], "short"),
        ("C7", "Guarantee period (years) or value protection (% of price) for beneficiaries", "none", "", None, ""),
        ("C8", "Joint life: % of income continuing to the partner", "single life", "", None, "couple"),
        ("C9", "Health conditions or smoking (may qualify for a higher “enhanced” rate)", "no", "",
         ["No", "Yes, details: ____"], "short"),
        ("C10", "Real annuity quote, if any: yearly income per £100,000, provider and date", "indicative rates", "",
         None, "short"),
        ("C11", "Purchased life annuity bought with the tax-free cash: amount, £", "none", "", None, ""),
    ]),
    ("D", "Order of spending", "Which money pays for spending first. Once the State Pension starts it uses most of the "
                               "tax-free personal allowance, so the best order can change. Whatever the choice, "
                               "pensions are used once cash and ISAs run out.", [
        ("D1", "Before the State Pension starts, which money pays for spending first?", "pensions first", "",
         ["Pensions first, then cash and ISAs", "Cash and ISAs first, then pensions",
          "Pension up to the tax-free personal allowance each year, then cash and ISAs"], "hh"),
        ("D2", "After the State Pension starts, which money pays for spending first?", "pensions first", "",
         ["Pensions first, then cash and ISAs", "Cash and ISAs first, then pensions",
          "Pension up to the top of the basic-rate band each year (taxed at 20%), then cash and ISAs"], "hh"),
    ]),
    ("E", "Savings, home and spending", None, [
        ("E1", "ISA balances: provider, value and date", None, "*", None, "hh"),
        ("E2", "Cash savings and current accounts, £", None, "*", None, "hh"),
        ("E3", "Savings added each year until the last day of work: ISA £ and cash £", "none", "", None, "hh"),
        ("E4", "Minimum cash to keep at all times, £", "£10,000", "", None, "hh"),
        ("E5", "Yearly spending in retirement in today's money, excluding any mortgage, £", None, "*", None, "hh"),
        ("E6", "Essential part of that spending (food, bills, council tax, insurance, transport), £ a year",
         None, "*", None, "hh,ann"),
        ("E7", "Expected change in spending in later life", "10% less from age 75", "", None, "hh"),
        ("E8", "One-off costs: year and amount, up to 3 (for example a car, a roof, travel)", "none", "", None, "hh"),
        ("E9", "Mortgage or loans: £ a month, end year and balance", "none", "", None, "hh"),
        ("E10", "Home value, £ (0 if renting)", None, "*", None, "hh"),
        ("E11", "Rental property: net rental income £ a year, and % owned by each person", "none", "", None, "hh"),
        ("E12", "Rental property: value £, any loan on it £, and expected yearly growth in value", "none", "",
         None, "hh"),
        ("E13", "Other assets: value and expected yearly growth or income (for example business or "
                "partnership interests, gold)", "none", "", None, "hh"),
        ("E14", "Planned gifts to charity in a will", "none", "", None, "hh"),
        ("E15", "Anything else relevant (for example an expected inheritance or a planned move)", "none", "", None,
         "hh"),
    ]),
    ("F", "Documents attached", None, [
        ("F1", "Documents attached with this form (for example pension statements, payslips, "
               "State Pension forecast)", "none", "", None, "hh"),
    ]),
]


# Wording for the single form where the couple wording does not fit (same ID, same mapping).
SINGLE_TEXT = {
    "E11": "Rental property: net rental income £ a year (your share, if the property is owned with someone else)",
    "E12": ("Rental property: value £, any loan on it £, and expected yearly growth in value "
            "(your share, if owned with someone else)"),
}


def set_cell_width(cell, cm):
    cell.width = Cm(cm)
    tcPr = cell._tc.get_or_add_tcPr()
    w = tcPr.find(qn("w:tcW"))
    if w is None:
        w = OxmlElement("w:tcW")
        tcPr.append(w)
    w.set(qn("w:w"), str(int(cm * 567)))
    w.set(qn("w:type"), "dxa")


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:color"), "auto")
    s.set(qn("w:fill"), fill)
    tcPr.append(s)


def hidden_run(par, text):
    r = par.add_run(text)
    rPr = r._r.get_or_add_rPr()
    rPr.append(OxmlElement("w:vanish"))
    return r


def checkbox(par, label):
    """Clickable Word check box (content control) followed by its label."""
    sdt = OxmlElement("w:sdt")
    pr = OxmlElement("w:sdtPr")
    cb = OxmlElement("w14:checkbox")
    ch = OxmlElement("w14:checked")
    ch.set(qn("w14:val"), "0")
    cs = OxmlElement("w14:checkedState")
    cs.set(qn("w14:val"), "2612")
    cs.set(qn("w14:font"), "MS Gothic")
    us = OxmlElement("w14:uncheckedState")
    us.set(qn("w14:val"), "2610")
    us.set(qn("w14:font"), "MS Gothic")
    for el in (ch, cs, us):
        cb.append(el)
    pr.append(cb)
    sdt.append(pr)
    content = OxmlElement("w:sdtContent")
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        fonts.set(qn(a), "MS Gothic")
    rPr.append(fonts)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = BOX
    r.append(t)
    content.append(r)
    sdt.append(content)
    par._p.append(sdt)
    par.add_run(" " + label)


def no_split(row, header=False):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    if header:
        trPr.append(OxmlElement("w:tblHeader"))


def style_doc(doc):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Cm(2))
    st = doc.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(10)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.space_after = Pt(3)
    for name, size in (("Title", 14), ("Heading 1", 12), ("Heading 2", 10)):
        h = doc.styles[name]
        h.font.name = "Arial"
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = RGBColor(0, 0, 0)
        rpr = h.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.append(rf)
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rf.set(qn(a), "Arial")
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rf.get(qn(a)) is not None:
                del rf.attrib[qn(a)]
        h.paragraph_format.space_before = Pt(6)
        h.paragraph_format.space_after = Pt(6)


def build(couple: bool, out: Path):
    doc = Document()
    style_doc(doc)
    doc.add_paragraph("Retirement plan questionnaire (United Kingdom)", style="Title")
    p = doc.add_paragraph()
    hidden_run(p, "[[choices]]")
    p.add_run("Choices: (filled in when the form is prepared)").italic = True
    doc.add_paragraph("How to fill in", style="Heading 1")
    for t in ("Type answers in the answer column" + (" (one column per person; shaded rows take one answer "
                                                         "for the household)" if couple else "") +
              ". Click a box ☐ to tick it.",
              "Questions marked * are required. Leave any other answer blank to use the default shown in grey.",
              "Pension statements, payslips and the State Pension forecast can be attached instead of typing "
              "those figures.",
              "Save the file and attach it to the chat. On paper: print, write clearly in black ink, then attach "
              "a scan or photo of each page.",
              "Money is in pounds (£). “Today's money” means prices now, before future inflation.",
              "Each question keeps the same number on every form, so numbers skip where a question does not apply."):
        doc.add_paragraph(t, style="List Bullet")

    widths = [1.3, 6.7, 4.5, 4.5] if couple else [1.3, 8.2, 7.5]
    heads = ["No.", "Question", "Person 1", "Person 2 (partner)"] if couple else ["No.", "Question", "Answer"]
    num = 0
    for key, title, intro, rows in SECTIONS:
        h = doc.add_paragraph(style="Heading 1")
        hidden_run(h, f"[[sec={key}]]")
        h.add_run(title)
        if intro:
            ip = doc.add_paragraph(intro)
            ip.runs[0].font.color.rgb = GREY
            hidden_run(ip, f"[[sec={key}]]")
        tbl = doc.add_table(rows=1, cols=len(widths))
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        lay = OxmlElement("w:tblLayout")
        lay.set(qn("w:type"), "fixed")
        tblPr.append(lay)
        for col, w in zip(tbl.columns, widths):
            col.width = Cm(w)
        hdr = tbl.rows[0]
        no_split(hdr, header=True)
        shown = [r for r in rows if couple or "couple" not in r[5].split(",")]
        all_hh = couple and all("hh" in r[5].split(",") for r in shown)
        for c, w in enumerate(widths):
            set_cell_width(hdr.cells[c], w)
        if all_hh:                              # one household answer per row: one header column
            hdr.cells[2].merge(hdr.cells[3])
            set_cell_width(hdr.cells[2], widths[2] + widths[3])
            texts = heads[:2] + ["Answer (household)"]
        else:
            texts = heads
        for c, txt in enumerate(texts):
            cell = hdr.cells[c]
            shade(cell, "D9D9D9")
            cell.paragraphs[0].add_run(txt).bold = True
        for qid, text, default, req, opts, flags in rows:
            flagset = set(f for f in flags.split(",") if f)
            if "couple" in flagset and not couple:
                continue
            if not couple:
                text = SINGLE_TEXT.get(qid, text)
            num += 1
            row = tbl.add_row()
            no_split(row)
            cells = row.cells
            for c, w in enumerate(widths):
                set_cell_width(cells[c], w)
            p0 = cells[0].paragraphs[0]
            p0.add_run(qid)
            hidden_run(p0, f"[[id={qid}|{flags}]]")
            q = cells[1].paragraphs[0]
            if req:
                rr = q.add_run(("* " if req == "*" else f"{req}: "))
                rr.bold = True
            q.add_run(text)
            if default:
                d = cells[1].add_paragraph()
                dr = d.add_run(f"Default: {default}")
                dr.font.color.rgb = GREY
                dr.font.size = Pt(9)
            answer_cells = cells[2:]
            if couple and "hh" in flagset:
                merged = cells[2].merge(cells[3])
                shade(merged, "F2F2F2")
                set_cell_width(merged, widths[2] + widths[3])
                answer_cells = [merged]
            for ac in answer_cells:
                if opts:
                    first = True
                    for o in opts:
                        par = ac.paragraphs[0] if first else ac.add_paragraph()
                        first = False
                        if "____" in o and not o.startswith(("Fixed", "Yes", "A set")):
                            par.add_run(o)      # a line to write a value on, not a choice
                        else:
                            checkbox(par, o)
        doc.add_paragraph()
    end = doc.add_paragraph("End of questionnaire. Save the file and attach it to the chat.")
    end.runs[0].bold = True
    doc.core_properties.title = "Retirement plan questionnaire"
    doc.core_properties.author = "UK Retirement Cash Flow Planner"
    doc.save(out)
    return num


if __name__ == "__main__":
    outdir = Path(sys.argv[1])
    n1 = build(False, outdir / "questionnaire-single.docx")
    n2 = build(True, outdir / "questionnaire-couple.docx")
    print(f"single: {n1} questions; couple: {n2} questions")
