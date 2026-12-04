#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Publikacja sektorowa: greenwashing w komunikacji energetycznej.

Źródło: skrócone audyty 20 publicznych witryn, stan na 18 listopada 2026 r.
Tekst nie wymienia nazw przedsiębiorców, domen ani znaków towarowych.
"""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn, nsdecls
from docx.shared import Cm, Emu, Mm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parent
LOGO = ROOT.parent / "ESG" / "esg_logo_white.png"
OUT = ROOT / "Greenwashing_w_komunikacji_sektora_energetycznego_Polska.docx"

NAVY = "08181F"
INK = "243038"
MUTED = "5C6B73"
BLUE = "2F8DBC"
BURGUNDY = "BE123C"
BURGUNDY_BG = "FDF2F4"
AMBER = "8A5A00"
AMBER_BG = "FBF6EB"
GREEN = "1B5E45"
GREEN_BG = "F3F7F4"
PALE = "F4F7F8"
LINE = "D5DEE3"
WHITE = "FFFFFF"


def RGB(value):
    return RGBColor.from_string(value)


def set_run_font(run, name, size, bold=False, italic=False, color=INK):
    run.font.name = name
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.color.rgb = RGB(color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), name)
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "pl-PL")
    lang.set(qn("w:eastAsia"), "pl-PL")


def set_paragraph_spacing(p, before=0, after=8, line=240, align="justify"):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line / 240
    mapping = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
    }
    pf.alignment = mapping[align]
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pPr = p._p.get_or_add_pPr()
    widow = pPr.find(qn("w:widowControl"))
    if widow is None:
        widow = OxmlElement("w:widowControl")
        pPr.append(widow)
    widow.set(qn("w:val"), "true")


def shade_cell(cell, fill):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_borders(cell, color=LINE, sz="4", edges=("top", "left", "bottom", "right")):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        element = OxmlElement(f"w:{edge}")
        if edge in edges:
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), sz)
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), color)
        else:
            element.set(qn("w:val"), "nil")
        borders.append(element)
    tcPr.append(borders)


def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    mar = OxmlElement("w:tcMar")
    for name, value in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{name}")
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tcPr.append(mar)


def set_valign(cell, value="center"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:vAlign")):
        tcPr.remove(old)
    v = OxmlElement("w:vAlign")
    v.set(qn("w:val"), value)
    tcPr.append(v)


def prevent_row_split(row):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    trPr.append(cant)


CONTENT_W = 9860


def set_table_widths(table, widths):
    table.autofit = False
    table.allow_autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    for old in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    total = sum(widths)
    tblW.set(qn("w:w"), str(total))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    for old in tblPr.findall(qn("w:tblInd")):
        tblPr.remove(old)
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), "0")
    ind.set(qn("w:type"), "dxa")
    tblPr.append(ind)
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        tbl.remove(grid)
    grid = OxmlElement("w:tblGrid")
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    tblPr.addnext(grid)
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            for old in tcPr.findall(qn("w:tcW")):
                tcPr.remove(old)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(widths[idx]))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)


def clear_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "nil")
        borders.append(element)
    tblPr.append(borders)


def keep_with_next(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    kwn = OxmlElement("w:keepNext")
    pPr.append(kwn)


def add_text(paragraph, text, size=11, bold=False, italic=False, color=INK, name="Calibri"):
    run = paragraph.add_run(text)
    set_run_font(run, name, size, bold, italic, color)
    return run


def add_page_number(paragraph):
    run_1 = paragraph.add_run()
    set_run_font(run_1, "Calibri", 9, color=MUTED)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run_1._r.append(fld_begin)
    run_2 = paragraph.add_run()
    set_run_font(run_2, "Calibri", 9, color=MUTED)
    run_2._r.append(instr)
    run_3 = paragraph.add_run()
    set_run_font(run_3, "Calibri", 9, color=MUTED)
    run_3._r.append(fld_end)


def body(doc, text, after=8, before=0, size=11):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=before, after=after, line=264, align="justify")
    add_text(p, text, size=size)
    return p


def h1(doc, text):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=18, after=8, line=240, align="left")
    add_text(p, text, size=16, bold=True, color=NAVY)
    keep_with_next(p)
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=14, after=4, line=240, align="left")
    add_text(p, text, size=13, bold=True, color=NAVY)
    keep_with_next(p)
    return p


def example(doc, problem, fix):
    table = doc.add_table(rows=1, cols=1)
    set_table_widths(table, [CONTENT_W])
    clear_table_borders(table)
    cell = table.cell(0, 0)
    shade_cell(cell, PALE)
    set_cell_borders(cell, BLUE, "12", edges=("left",))
    set_cell_margins(cell, 80, 90, 140, 120)
    cell.paragraphs[0].clear()
    p1 = cell.paragraphs[0]
    set_paragraph_spacing(p1, before=0, after=2, line=220, align="left")
    add_text(p1, "Ustalenie", size=9, bold=True, color=BLUE)
    p2 = cell.add_paragraph()
    set_paragraph_spacing(p2, before=0, after=6, line=236, align="left")
    add_text(p2, problem, size=10.5, italic=True, color=NAVY)
    p3 = cell.add_paragraph()
    set_paragraph_spacing(p3, before=2, after=2, line=220, align="left")
    add_text(p3, "Sformułowanie dopuszczalne", size=9, bold=True, color=BLUE)
    p4 = cell.add_paragraph()
    set_paragraph_spacing(p4, before=0, after=0, line=236, align="left")
    add_text(p4, fix, size=10.5, color=INK)
    prevent_row_split(table.rows[0])
    spacer = doc.add_paragraph()
    set_paragraph_spacing(spacer, before=0, after=6, line=200, align="left")
    return table


def callout(doc, label, text, fill, accent):
    table = doc.add_table(rows=1, cols=1)
    set_table_widths(table, [CONTENT_W])
    clear_table_borders(table)
    cell = table.cell(0, 0)
    shade_cell(cell, fill)
    set_cell_borders(cell, accent, "12", edges=("left",))
    set_cell_margins(cell, 90, 90, 140, 120)
    p1 = cell.paragraphs[0]
    set_paragraph_spacing(p1, before=0, after=2, line=220, align="left")
    add_text(p1, label, size=9, bold=True, color=accent)
    p2 = cell.add_paragraph()
    set_paragraph_spacing(p2, before=0, after=0, line=236, align="justify")
    add_text(p2, text, size=10.5, color=INK)
    prevent_row_split(table.rows[0])
    spacer = doc.add_paragraph()
    set_paragraph_spacing(spacer, before=0, after=6, line=200, align="left")
    return table


def simple_table(doc, headers, rows, col_widths):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    set_table_widths(table, col_widths)
    clear_table_borders(table)
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        shade_cell(cell, NAVY)
        set_cell_margins(cell, 50, 50, 70, 70)
        set_valign(cell, "center")
        p = cell.paragraphs[0]
        set_paragraph_spacing(p, before=0, after=0, line=216, align="left")
        add_text(p, header, size=9, bold=True, color=WHITE)
    prevent_row_split(table.rows[0])
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            cell = table.rows[r + 1].cells[c]
            shade_cell(cell, WHITE if r % 2 == 0 else PALE)
            set_cell_borders(cell, LINE, "4")
            set_cell_margins(cell, 50, 50, 70, 70)
            set_valign(cell, "top")
            p = cell.paragraphs[0]
            set_paragraph_spacing(p, before=0, after=0, line=216, align="left")
            add_text(p, value, size=9, bold=(c == 0), color=INK)
        prevent_row_split(table.rows[r + 1])
    spacer = doc.add_paragraph()
    set_paragraph_spacing(spacer, before=2, after=6, line=200, align="left")
    return table


def bullet(doc, text):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=1, after=3, line=240, align="justify")
    pf = p.paragraph_format
    pf.left_indent = Cm(0.75)
    pf.first_line_indent = Cm(-0.4)
    add_text(p, "–  " + text, size=11)
    return p


def footer_setup(section):
    section.different_first_page_header_footer = True
    section.header_distance = Cm(0.6)
    section.footer_distance = Cm(0.5)
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    set_paragraph_spacing(p, before=0, after=0, line=200, align="left")
    add_text(p, "ESG Institute  ·  Publikacja sektorowa  ·  grudzień 2026", size=9, color=MUTED)
    add_text(p, "          ", size=9, color=MUTED)
    add_page_number(p)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), "6")
    top.set(qn("w:space"), "6")
    top.set(qn("w:color"), LINE)
    pBdr.append(top)
    pPr.append(pBdr)
    first = section.first_page_footer
    first.is_linked_to_previous = False
    fp = first.paragraphs[0]
    set_paragraph_spacing(fp, before=0, after=0, line=200, align="left")
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    set_paragraph_spacing(hp, before=0, after=0, line=200, align="left")
    first_header = section.first_page_header
    first_header.is_linked_to_previous = False
    fhp = first_header.paragraphs[0]
    set_paragraph_spacing(fhp, before=0, after=0, line=200, align="left")


def build_cover(doc):
    band = doc.add_table(rows=1, cols=1)
    set_table_widths(band, [CONTENT_W])
    clear_table_borders(band)
    cell = band.cell(0, 0)
    shade_cell(cell, NAVY)
    set_cell_margins(cell, 160, 180, 200, 200)
    p = cell.paragraphs[0]
    set_paragraph_spacing(p, before=0, after=8, line=200, align="left")
    run = p.add_run()
    run.add_picture(str(LOGO), width=Cm(5.2))

    kicker = cell.add_paragraph()
    set_paragraph_spacing(kicker, before=10, after=2, line=200, align="left")
    add_text(kicker, "PUBLIKACJA SEKTOROWA", size=10, bold=True, color="8EC4DC")

    title = cell.add_paragraph()
    set_paragraph_spacing(title, before=2, after=6, line=216, align="left")
    add_text(title, "Greenwashing w komunikacji spółek energetycznych w Polsce", size=26, bold=True, color=WHITE)

    sub = cell.add_paragraph()
    set_paragraph_spacing(sub, before=2, after=2, line=230, align="left")
    add_text(
        sub,
        "Wnioski ze skróconych audytów dwudziestu publicznych witryn. "
        "Stan materiału: 18 listopada 2026 r.",
        size=12,
        color="D5E4EC",
    )

    gap = doc.add_paragraph()
    set_paragraph_spacing(gap, before=10, after=4, line=200, align="left")

    stats = doc.add_table(rows=1, cols=3)
    set_table_widths(stats, [3286, 3286, 3288])
    clear_table_borders(stats)
    cards = [
        ("7 z 20", "35 proc.", "Ryzyko wysokie", "Wstrzymanie publikacji i korekta treści", BURGUNDY_BG, BURGUNDY),
        ("8 z 20", "40 proc.", "Publikacja warunkowa", "Korekta przed dalszym użyciem obecnego brzmienia", AMBER_BG, AMBER),
        ("5 z 20", "25 proc.", "Dopuszczone do publikacji", "Brak istotnego naruszenia prawa obowiązującego", GREEN_BG, GREEN),
    ]
    for idx, (n, share, label, note, fill, accent) in enumerate(cards):
        c = stats.cell(0, idx)
        shade_cell(c, fill)
        set_cell_borders(c, accent, "12", edges=("top",))
        set_cell_margins(c, 80, 80, 90, 80)
        set_valign(c, "top")
        p1 = c.paragraphs[0]
        set_paragraph_spacing(p1, before=0, after=0, line=200, align="left")
        add_text(p1, n, size=18, bold=True, color=accent)
        p2 = c.add_paragraph()
        set_paragraph_spacing(p2, before=0, after=2, line=200, align="left")
        add_text(p2, share, size=10, color=accent)
        p3 = c.add_paragraph()
        set_paragraph_spacing(p3, before=2, after=1, line=210, align="left")
        add_text(p3, label, size=10, bold=True, color=NAVY)
        p4 = c.add_paragraph()
        set_paragraph_spacing(p4, before=0, after=0, line=210, align="left")
        add_text(p4, note, size=9, color=INK)

    lead = doc.add_paragraph()
    set_paragraph_spacing(lead, before=12, after=6, line=246, align="justify")
    add_text(
        lead,
        "W siedmiu witrynach sporny przekaz wymaga wstrzymania publikacji i korekty, "
        "ponieważ wprowadza w błąd na gruncie prawa już obowiązującego. Osiem witryn "
        "może utrzymać treść po korekcie obecnego brzmienia. Pięć witryn nie wykazuje "
        "istotnego naruszenia prawa obowiązującego. Opracowanie opisuje mechanizmy "
        "ustaleń i nie wskazuje przedsiębiorców. Przy każdym mechanizmie podano "
        "sformułowanie dopuszczalne do publikacji.",
        size=11.5,
    )

    meta = doc.add_paragraph()
    set_paragraph_spacing(meta, before=2, after=2, line=220, align="left")
    add_text(meta, "ESG Institute  ·  Warszawa  ·  2 grudnia 2026 r.", size=10, color=MUTED)

    note = doc.add_paragraph()
    set_paragraph_spacing(note, before=2, after=0, line=220, align="left")
    add_text(
        note,
        "Materiał: strony publiczne spółek z wytwarzania, obrotu energią, ciepła, paliw i infrastruktury.",
        size=10,
        color=MUTED,
    )


def build():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Mm(18)
    section.right_margin = Mm(18)
    section.top_margin = Mm(16)
    section.bottom_margin = Mm(16)
    footer_setup(section)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGB(INK)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), "Calibri")

    core = doc.core_properties
    core.author = "ESG Institute"
    core.title = "Greenwashing w komunikacji spółek energetycznych w Polsce"
    core.subject = "Publikacja sektorowa na podstawie audytów z 18 listopada 2026 r."
    core.category = "Publikacja sektorowa"
    core.language = "pl-PL"
    core.comments = (
        "Opracowanie nie wymienia nazw przedsiębiorców. "
        "Źródło: skrócone audyty dwudziestu publicznych witryn."
    )

    build_cover(doc)

    h1(doc, "Jak czytać to opracowanie")
    body(
        doc,
        "Przykłady przedstawiają mechanizm ustalenia, bez wskazania przedsiębiorcy. "
        "Zdanie skrócono tam, gdzie dosłowne brzmienie, nazwa produktu, lokalizacja albo "
        "pojedyncza liczba pozwalałyby zidentyfikować spółkę. Pełny cytat pozostaje "
        "w raporcie z audytu. W publikacji pozostaje wzorzec powtarzający się w próbie.",
    )
    body(
        doc,
        "Przedmiotem badania była publiczna witryna: strona główna, oferta, sekcja "
        "środowiskowa oraz plik, do którego ta sekcja odsyła. Badanie nie obejmowało "
        "umów, aplikacji ani kampanii prowadzonych poza serwisem. Drobna nieścisłość, "
        "która nie wpływa na decyzję dotyczącą transakcji, nie podnosi werdyktu.",
    )
    body(
        doc,
        "Układ opracowania jest następujący: prawo obowiązujące oraz standard wchodzący "
        "w życie 27 września 2027 r.; charakterystyka próby; siedem powtarzalnych błędów "
        "wraz ze sformułowaniem dopuszczalnym; ustalenia pozytywne; wnioski oraz kierunki zmian.",
    )

    h1(doc, "1. Wstęp")
    body(
        doc,
        "Komunikacja spółek energetycznych w Polsce często wyprzedza to, co można wykazać "
        "w miejscu poboru energii, na fakturze i w inwentaryzacji emisji. W dniu "
        "18 listopada 2026 r. zbadano dwadzieścia publicznych witryn. Niniejsza publikacja "
        "przedstawia wnioski z tego badania.",
    )
    body(
        doc,
        "Siedem witryn, czyli 35 proc. próby, otrzymało werdykt o ryzyku wysokim: sporny "
        "przekaz wymaga wstrzymania i korekty. Osiem witryn, 40 proc., może utrzymać "
        "publikację po korekcie obecnego brzmienia. Pięć witryn, 25 proc., dopuszczono "
        "do publikacji, ponieważ w dniu badania nie stwierdzono istotnego naruszenia "
        "prawa obowiązującego.",
    )
    body(
        doc,
        "Werdykt o ryzyku wysokim zapadł wyłącznie na witrynach kierowanych do gospodarstwa "
        "domowego, do kierowcy albo jednocześnie do odbiorcy indywidualnego i do przedsiębiorstwa. "
        "W pięciu z tych siedmi przypadków ustalenie o najwyższym ciężarze dotyczyło oferty "
        "detalicznej. W dwóch przypadkach dotyczyło oferty dla przedsiębiorstw: gwarancji "
        "pochodzenia przedstawionej jako ograniczenie emisji oraz certyfikatu dla flot. "
        "Obie te witryny prowadzą równolegle komunikację wobec gospodarstw domowych albo kierowców.",
    )
    body(
        doc,
        "Pięć witryn dopuszczonych do publikacji kieruje przekaz wyłącznie do odbiorcy "
        "profesjonalnego. Ograniczenie komunikacji do obrotu profesjonalnego nie zwalnia "
        "z wymogu rzetelności. Cztery witryny skierowane głównie do przedsiębiorstw lub "
        "samorządów również wymagają korekty. Od 27 września 2027 r. powtórzenie cudzego "
        "twierdzenia w relacji z konsumentem stanowić będzie odrębne obciążenie dla podmiotu, "
        "który twierdzenie dalej rozpowszechni.",
    )
    body(
        doc,
        "Najczęstszy błąd nie polega na zmyśleniu liczby w raporcie zrównoważonego rozwoju. "
        "Polega na przeniesieniu cechy. Cecha instrumentu, urządzenia, celu na 2050 rok "
        "albo działania ubocznego zostaje przedstawiona jako cecha energii w miejscu poboru, "
        "pojazdu, budynku, floty albo całej działalności. Czytelnik odnosi wrażenie, że "
        "zakres korzyści jest szerszy niż dowód przedstawiony przez spółkę.",
    )

    h1(doc, "2. Środowisko regulacyjne w Polsce")
    body(
        doc,
        "Daty wejścia w życie przepisów dotyczących greenwashingu należy rozdzielić. "
        "Część reżimu obowiązywała już w dniu badania. Standard wynikający z dyrektywy "
        "EmpCo zacznie obowiązywać w Polsce 27 września 2027 r. Werdykt o ryzyku wysokim "
        "opiera się wyłącznie na prawie obowiązującym 18 listopada 2026 r.",
    )

    h2(doc, "Co obowiązuje już dziś")
    body(
        doc,
        "Gdy mówicie do klienta indywidualnego, liczą się art. 5 i art. 6 ustawy "
        "o przeciwdziałaniu nieuczciwym praktykom rynkowym (tekst jednolity: Dz.U. z 2023 r. "
        "poz. 845). Artykuł 5 dotyczy zdania, które wprowadza w błąd, także wtedy, gdy "
        "informacja jest prawdziwa, ale podana tak, że klient może ją źle zrozumieć. "
        "Artykuł 6 dotyczy przemilczenia: brakuje informacji, bez której przeciętny "
        "klient nie podejmie decyzji świadomie.",
    )
    body(
        doc,
        "Oba przepisy mają jeden test. Zdanie ma móc skłonić klienta do decyzji, której "
        "inaczej by nie podjął. Nie trzeba wykazywać, że ktoś faktycznie kupił. Drobna "
        "nieścisłość, nieaktualna liczba albo brak przypisu w tym samym akapicie same "
        "z siebie jeszcze nie są naruszeniem.",
    )
    body(
        doc,
        "Gdy praktyka dotyka zbiorowych interesów konsumentów, wchodzi ustawa o ochronie "
        "konkurencji i konsumentów (Dz.U. z 2025 r. poz. 1714). Prezes UOKiK może uznać "
        "ją za praktykę z art. 24 i nałożyć karę z art. 106, do 10 proc. obrotu. W tych "
        "audytach ten próg pojawia się przy ofercie dla domu. Uwaga o przyszłym standardzie "
        "sama tej kary nie otwiera.",
    )
    body(
        doc,
        "Gdy mówicie do firmy, samorządu albo inwestora, patrzymy na art. 16 ustawy "
        "o zwalczaniu nieuczciwej konkurencji (Dz.U. z 2026 r. poz. 85). Reklama, która "
        "wprowadza w błąd, także przez przemilczenie istotnej cechy, jest czynem nieuczciwej "
        "konkurencji. Brak oferty dla gospodarstwa domowego nie daje swobody haseł. "
        "Zmienia adresata i przepis. Wymóg rzetelności zostaje.",
    )

    h2(doc, "Co wejdzie 27 września 2027 r.")
    body(
        doc,
        "Dyrektywa Parlamentu Europejskiego i Rady (UE) 2024/825 z 28 lutego 2024 r., "
        "nazywana EmpCo, zmienia unijne przepisy konsumenckie. Jej art. 4 ust. 1 wyznacza "
        "27 września 2026 r. jako datę, od której państwa mają stosować własne przepisy "
        "wdrażające dyrektywę. Polska ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) "
        "wchodzi w życie później: 27 września 2027 r. Do 26 września 2027 r. włącznie "
        "nowa czarna lista nie jest jeszcze naruszeniem prawa polskiego. Od tej daty "
        "obejmie także treści, które na stronie wisiały wcześniej.",
    )
    body(
        doc,
        "Dla energii, ciepła i paliw praktycznie znaczą cztery rzeczy. Sami z siebie "
        "nie dawały w tym audycie werdyktu wysokiego:",
    )
    bullet(
        doc,
        "ogólne hasło środowiskowe, które nie mówi, czego dotyczy, i za którym nie stoi "
        "uznana, wysoka efektywność istotna właśnie dla tego hasła;",
    )
    bullet(
        doc,
        "zdanie o całym produkcie albo o całej firmie, podczas gdy dowód dotyczy jednego "
        "elementu albo jednej linii działalności;",
    )
    bullet(
        doc,
        "zdanie o neutralnym, mniejszym albo dodatnim wpływie na emisje, oparte na kompensacji;",
    )
    bullet(
        doc,
        "własny znak „zrównoważone”, który nie wynika z systemu certyfikacji "
        "ani z decyzji organu publicznego.",
    )
    body(
        doc,
        "Jeżeli twierdzenie już dziś spełnia art. 5, art. 6 albo art. 16, ocenia się je na tych "
        "przepisach. Wejście tego samego zdania w czarną listę od września 2027 r. odnotowuje się "
        "obok, jako przyszły standard. Twierdzenie, które dziś przesłanek nie spełnia, a jedynie "
        "zbliża się do przyszłego zakazu, nie stanowi osobnego naruszenia. W audytach obniżało to werdykt co najwyżej "
        "do publikacji warunkowej, gdy przed tą datą zdanie trzeba zawęzić.",
        before=4,
    )

    h2(doc, "Trzy werdykty, których używamy")
    body(
        doc,
        "Do 26 września 2027 r. etykiety z audytów znaczą tyle:",
    )
    bullet(
        doc,
        "Ryzyko wysokie: co najmniej jedno zdanie narusza prawo, które już obowiązuje, "
        "na tyle, że sporny przekaz trzeba wstrzymać i poprawić. Sam nadchodzący standard EmpCo tego werdyktu nie daje.",
    )
    bullet(
        doc,
        "Publikacja warunkowa: takiego naruszenia nie ma, ale zdanie da się naprawić "
        "doprecyzowaniem albo od 27 września 2027 r. wejdzie w nowy zakaz i wcześniej trzeba je zawęzić.",
    )
    bullet(
        doc,
        "Dopuszczone do publikacji: brak istotnego naruszenia prawa obowiązującego. "
        "Krótka uwaga o przyszłym standardzie, która nie wymaga zdjęcia tekstu, tego werdyktu nie blokuje.",
    )
    body(
        doc,
        "Wytyczne OECD dla przedsiębiorstw wielonarodowych, edycja 2023, zostają zaleceniami. "
        "Ich niedochowanie może trafić do Krajowego Punktu Kontaktowego i skończyć się "
        "publiczną oceną oraz skutkiem wizerunkowym. To nie jest sprawa sądowa i nie jest "
        "wyrok. Same wytyczne nie dają werdyktu wysokiego ani publikacji warunkowej.",
    )

    h1(doc, "3. Branża objęta audytami")
    body(
        doc,
        "W próbie jest dwadzieścia spółek działających w Polsce. Wybraliśmy te, których "
        "strona dociera do domu, samorządu, firmy albo rynku kapitałowego i które mają "
        "istotną rolę w krajowym systemie energii lub paliw. To nie jest losowanie "
        "wszystkich koncesjonariuszy. Wnioski dotyczą tej dwudziestki.",
    )
    body(
        doc,
        "Na stronach powtarzają się cztery role. Często w jednej grupie naraz.",
    )
    body(
        doc,
        "Pierwsza to grupy zintegrowane. Wytwarzają z węgla, gazu i źródeł odnawialnych, "
        "dystrybuują i sprzedają energię domom oraz firmom. Ta sama witryna sprzedaje "
        "taryfę i opowiada strategię do 2035 albo 2050 roku.",
    )
    body(
        doc,
        "Druga to sprzedaż i urządzenia u klienta: prąd dla domu i firmy, fotowoltaika, "
        "pompy ciepła, klimatyzacja, ładowanie aut. Tu zdanie stoi przy przycisku zakupu.",
    )
    body(
        doc,
        "Trzecia to ciepło systemowe i obrót paliwami, w tym sieć stacji. Zdanie dotyczy "
        "albo sieci ciepłowniczej i jej miksu, albo paliwa, certyfikatu i akcji obok "
        "sprzedaży paliw kopalnych.",
    )
    body(
        doc,
        "Czwarta to infrastruktura i wytwórcy, którzy prawie nie mówią do gospodarstwa "
        "domowego: operator sieci przesyłowej, operator gazociągów, operator logistyki "
        "ropy i paliw, niezależni wytwórcy odnawialni, deweloperzy i wykonawcy farm, "
        "sprzedawcy energii dla biznesu. Czyta ich kontrahent, gmina, bank albo regulator.",
    )
    body(
        doc,
        "Część stron działa w obu światach. Oferta dla domu podlega ustawie o nieuczciwych "
        "praktykach. Ta sama grupa w sekcji dla inwestora i w umowie z firmą podlega "
        "ustawie o zwalczaniu nieuczciwej konkurencji. Błąd często wygląda tak, że zdanie "
        "napisane dla jednej relacji ląduje w drugiej.",
    )
    body(
        doc,
        "Jest jedno tło techniczne, bez którego te strony łatwo źle odczytać. Prąd "
        "w gniazdku pochodzi z krajowego systemu. W danej godzinie jest mieszanką źródeł, "
        "które akurat pracują. Gwarancja pochodzenia, fizyczna umowa z wytwórcą i umowa "
        "wirtualna, która rozlicza różnicę ceny, są zapisem kontraktowym. Pokazują, że "
        "określona ilość energii weszła do sieci, albo rozliczają finansowo kontrakt. "
        "Nie zmieniają tego, co płynie z gniazdka. Ciepło sieciowe ma miks paliw danej "
        "sieci i danego roku. Auto, dom i flota mają emisje cyklu życia albo emisje "
        "ze spalania. Jeden atrybut energii użytej do ładowania, ogrzewania albo zapisu "
        "księgowego tych emisji nie kasuje.",
    )
    body(
        doc,
        "Czytaliśmy hasło razem z tym tłem. Czytaliśmy też plik, do którego strona odsyła, "
        "jeśli od tego pliku zależało zdanie. Sam przycisk „pobierz raport” nie zdejmuje "
        "wrażenia, które zostawia pierwsze zdanie na stronie.",
    )

    h1(doc, "4. Najczęstsze błędy")
    body(
        doc,
        "Siedem mechanizmów powtarza się w próbie z częstością albo ciężarem, które "
        "wyznaczają obraz badanych witryn. Kolejność prowadzi od mechanizmu najszerzej "
        "występującego. Przy każdym podano przykład bez nazwy spółki oraz sformułowanie "
        "dopuszczalne do publikacji.",
    )
    simple_table(
        doc,
        ["Mechanizm", "Natężenie w próbie", "Ciężar w dniu audytu"],
        [
            [
                "Instrument księgowy jako cecha energii albo jako redukcja emisji",
                "Co najmniej pięć ustaleń średnich lub wysokich",
                "Wysokie albo średnie",
            ],
            [
                "Hasło ogólne bez cechy, punktu odniesienia i metody",
                "Większość witryn bez dopuszczenia",
                "Średnie albo przyszły standard",
            ],
            [
                "Cel na 2050 rok bez ścieżki widocznej przy haśle",
                "Cztery witryny",
                "Średnie albo przyszły standard",
            ],
            [
                "Cecha jednego elementu przeniesiona na cały produkt, budynek albo pojazd",
                "Trzy ustalenia bardzo wysokie oraz wariant w obrocie profesjonalnym",
                "Bardzo wysokie albo średnie",
            ],
            [
                "Fałszywa cecha taryfy, czynnika chłodniczego albo akcji ubocznej",
                "Kilka witryn, w tym taryfa o ryzyku wysokim",
                "Wysokie albo średnie",
            ],
            [
                "Certyfikat księgowy jako redukcja własnej floty",
                "Jeden ostry przypadek w obrocie paliwami",
                "Wysokie",
            ],
            [
                "Porównanie, ranking albo własny znak bez podstawy",
                "Ustalenia rozproszone po kilku witrynach",
                "Od wysokiego do przyszłego standardu",
            ],
        ],
        [3700, 3080, 3080],
    )

    h2(doc, "4.1. Instrument księgowy przedstawiony jako cecha energii w miejscu poboru")
    body(
        doc,
        "To najczęstszy błąd w ofertach prądu, i dla domu, i dla firmy. W co najmniej "
        "pięciu witrynach średnie albo wysokie ryzyko dotyczyło gwarancji pochodzenia, "
        "fizycznej umowy z wytwórcą albo umowy wirtualnej, czyli kontraktu, który "
        "rozlicza różnicę ceny. Mechanizm jest podobny: zapis księgowy dostaje brzmienie fizycznej dostawy.",
    )
    example(
        doc,
        "W ofercie dla domu na pierwszym ekranie widać zakup energii odnawialnej, "
        "umorzenie gwarancji i czasem potwierdzenie zewnętrznej firmy. Brakuje zdania, "
        "że prąd w gniazdku i tak pochodzi ze wspólnej sieci, a gwarancja jest zapisem, "
        "że określona ilość energii odnawialnej weszła do systemu.",
        "Sprzedawca umarza gwarancje w wolumenie odpowiadającym zużyciu odbiorcy. "
        "Gwarancja potwierdza wprowadzenie takiej ilości energii odnawialnej do sieci. "
        "Energia pobierana w miejscu poboru pochodzi ze wspólnej sieci.",
    )
    example(
        doc,
        "Hasło dla firm łączy kupno gwarancji z „ograniczeniem emisji CO2” i z obrazem "
        "firmy, która „działa odpowiedzialnie”. Przy haśle nie ma rozróżnienia między "
        "metodą liczenia opartą na certyfikatach a tym, co faktycznie płynie z sieci.",
        "Gwarancja dokumentuje atrybut energii wprowadzonej do sieci. To, czy i jak "
        "ująć ją w raporcie emisji, zależy od zakresu i metody. Sam zakup certyfikatu "
        "nie obniża emisji w miejscu poboru i sam nie buduje nowej mocy.",
    )
    example(
        doc,
        "Opis umowy wirtualnej zapewnia odbiorcę, że kontrakt finansowy przypisuje mu "
        "wytwarzanie w źródle bezemisyjnym. Pomija różnicę między rozliczeniem ceny "
        "a dostawą prądu do zakładu. Pomija też ślad powstania samej instalacji.",
        "Umowa wirtualna rozlicza różnicę ceny i może iść w parze z gwarancją pochodzenia. "
        "Prąd do zakładu dostarcza umowa fizyczna. Instalacja ma też ślad swojego powstania.",
    )
    example(
        doc,
        "Obok hasła „100 proc. energii z OZE” ta sama półka obejmuje gwarancje z kogeneracji. "
        "Kogeneracja w Polsce bywa na gazie albo węglu. Na stronie dla kierowców pada "
        "„pewność”, że energia na ładowarce pochodzi ze źródeł odnawialnych, bez słowa o wspólnej sieci.",
        "Gwarancje pochodzenia z odnawialnych źródeł i gwarancje z kogeneracji opisuje się "
        "osobno. Przy ładowaniu podaje się wolumen pokryty gwarancją oraz informację, "
        "że pobór ze stacji następuje ze wspólnej sieci.",
    )
    body(
        doc,
        "W ofercie dla domu taki skrót może zmienić wybór sprzedawcy albo taryfy. Wtedy "
        "wchodzi test decyzji z art. 5 i 6 ustawy o nieuczciwych praktykach i może wejść "
        "praktyka z art. 24 ustawy o ochronie konkurencji i konsumentów. W ofercie dla "
        "firmy ten sam skrót wprowadza w błąd co do tego, co klient kupuje. To już art. 16 "
        "ustawy o zwalczaniu nieuczciwej konkurencji, szczególnie gdy odbiorca ma wkleić "
        "twierdzenie dostawcy do własnego raportu albo przedstawić je swojemu klientowi.",
    )

    h2(doc, "4.2. Ogólne hasło środowiskowe bez cechy, punktu odniesienia i metody")
    body(
        doc,
        "Na większości stron, które nie dostały zielonego światła, stoją słowa „eko”, "
        "„zielony”, „przyjazny dla środowiska”, „zrównoważony rozwój”, „chroń środowisko”, "
        "„być eko”. Sam przymiotnik 18 listopada 2026 r. nie był jeszcze zakazany. "
        "Problemem staje się wtedy, gdy zastępuje odpowiedź na trzy pytania: co się zmienia, "
        "względem czego i w jakim zakresie.",
    )
    example(
        doc,
        "Nowy produkt albo obiekt nazwano „bardziej przyjaznym” albo „o obniżonej emisyjności”, "
        "bez punktu odniesienia, metody i bez listy paliw albo obiektów, których zdanie dotyczy. "
        "Na innej stronie „chroń środowisko” dopisano do samej e-faktury. Na kolejnej "
        "grupa nazywa się liderem transformacji ekologicznej, bez kryterium i bez źródła porównania.",
        "W miejsce ogólnego hasła należy podać, co dokładnie jest niższe, względem jakiego roku albo "
        "jakiego produktu, jaką metodą i czego zdanie nie obejmuje. E-faktura może zostać "
        "wygodą dla klienta. Nie musi nieść obietnicy ochrony środowiska.",
    )
    body(
        doc,
        "Czytelnik odnosi wrażenie, że spółka albo produkt ma ogólną przewagę środowiskową. Dowód, jeśli jest, "
        "dotyczy jednego procesu, jednego roku albo jednej linii i nie stoi przy haśle. "
        "Dziś takie zdanie dostaje ocenę średnią, gdy brak informacji może zmienić decyzję. "
        "Gdy jest tylko ogólnikiem, zostaje przy przyszłym standardzie. Od 27 września "
        "2027 r. ogólne hasło środowiskowe bez uznanej, wysokiej efektywności istotnej "
        "dla tego hasła wejdzie w czarną listę. „Eko” i „zielony” jako cecha oferty trzeba "
        "będzie wymagało doprecyzowania albo wycofania. Odkładanie korekty na ostatnie tygodnie przed tą datą utrzymuje przekaz, który już dziś jest nieprecyzyjny.",
    )

    h2(doc, "4.3. Cel neutralności na 2050 rok bez ścieżki możliwej do weryfikacji")
    body(
        doc,
        "Cztery strony stawiały neutralność albo zeroemisyjność na 2050 rok tam, gdzie "
        "klient nie dostaje naraz roku bazowego, celów po drodze, zakresów emisji i linku "
        "do planu, który ktoś z zewnątrz może przejrzeć. Dla porządku: zakres 1 to emisje "
        "bezpośrednie, zakres 2 to energia kupiona, zakres 3 to łańcuch wartości. "
        "W energii i paliwach zakres 3 to przede wszystkim to, co klient spali.",
    )
    example(
        doc,
        "Grupa, której podstawą działalności pozostaje obrót paliwami kopalnymi, umieszcza na stronie "
        "klimatu „zeroemisyjność do 2050”. Nie ma celów pośrednich dla emisji ze sprzedanych "
        "paliw ani zewnętrznego przeglądu planu. Jest odesłanie do nakładów na kilka najbliższych lat.",
        "Komunikat dotyczy kierunku dla emisji własnych, zakresy 1 i 2, w horyzoncie strategii, "
        "która jest opisana. Emisje ze sprzedanego paliwa ujmuje się osobnym zdaniem, "
        "jako temat do policzenia, nie jako problem już rozwiązany.",
    )
    example(
        doc,
        "Inna grupa publikuje cele procentowe na 2030 i 2035 rok, rok bazowy i ślad "
        "w zakresach 1–3. Obok tego strona główna powtarza neutralność do 2050 roku, "
        "opartą w dużej części na wychwycie CO2. Przy haśle końcowym brakuje niezależnego "
        "przeglądu drogi między ostatnim celem pośrednim a rokiem 2050.",
        "Cele na 2030 i 2035 rok pozostawia się, z rokiem bazowym i zakresem. Rok 2050 "
        "podaje się razem ze ścieżką: rola wychwytu, elementy pozostające poza celem oraz podmiot i termin przeglądu ścieżki.",
    )
    example(
        doc,
        "Spółka ciepłownicza uczciwie pisze, że pierwszy etap odejścia od węgla zastępuje "
        "go gazem i biomasą. Nad tym etapem stoi „neutralność do 2050”, bez udziału węgla "
        "dziś, bez ścieżki na kolejne dekady i bez sprawdzenia, co ma być po etapie gazowym.",
        "Zostawiamy zdanie o gazie i biomasie: to etap zmiany paliwa. Neutralność "
        "dostaje osobną ścieżkę albo schodzi ze strony głównej, dopóki tej ścieżki nie ma.",
    )
    body(
        doc,
        "W jednej z tych czterech stron komunikacja inwestycyjna już mówi wprost, że moce "
        "węglowe zostają, a moce gazowe są budowane, obok celu zerowej emisji netto "
        "z wytwarzania. To jest mocniejsza strona przekazu. Luka, którą oznaczyliśmy "
        "jako przyszły standard, dotyczy przeglądu drogi po tym horyzoncie i oferty dla domu z punktu 4.1.",
    )
    body(
        doc,
        "Cel na odległy rok jest ambicją, nie wynikiem. Prawo pozwala taką ambicję "
        "publikować. Ocenia, czy klient może wziąć ją za cechę dzisiejszej oferty, "
        "gdy przy haśle nie widać drogi, zakresu i metody. Od 27 września 2027 r. zdanie "
        "o całej firmie oparte na jednym elemencie albo na planie bez weryfikacji zbliży "
        "się do zakazu twierdzeń o całości. W audytach brak weryfikacji przy haśle 2050 "
        "dostawał ryzyko średnie albo etykietę przyszłego standardu. Zależało to od tego, "
        "ile liczb stało obok.",
    )

    h2(doc, "4.4. Cecha jednego elementu rozciągnięta na cały produkt")
    body(
        doc,
        "Tu leżą najcięższe ustalenia. Na trzech stronach przekaz fałszuje charakter "
        "produktu w sposób, który może zmienić decyzję klienta. Werdykt tych witryn "
        "jest wysoki, a samo ustalenie oceniliśmy jako bardzo wysokie.",
    )
    example(
        doc,
        "Program dopłat do wymiany ogrzewania stoi w ścieżce „produktów odnawialnych” "
        "i pod hasłem „bądź eko”. W puli jest pompa ciepła na gaz ziemny oraz elektryczny "
        "podgrzewacz zasilany z sieci.",
        "Dopłata obejmuje pompę elektryczną, pompę gazową albo kocioł na biomasę. "
        "Emisja zależy od nośnika i od tego, czym urządzenie jest zasilane. "
        "Hasło „eko” i ścieżka „OZE” schodzą albo zostają tylko przy urządzeniu, którego cecha jest prawdziwa.",
    )
    body(
        doc,
        "Czytelnik odnosi wrażenie, że dotowane urządzenie jest odnawialnym źródłem energii albo że gaz w tej ofercie "
        "jest „eko”. Gaz ziemny jest paliwem kopalnym. Grzałka z sieci ma emisyjność "
        "miksu, z którego czerpie. Dopłatę można zostawić. Nazwę ścieżki już nie.",
    )
    example(
        doc,
        "Strona dla kierowcy zapewnia, że samochód jest w pełni ekologiczny, bo napędza "
        "go zielona energia, i mówi o energii zeroemisyjnej.",
        "Podczas jazdy auto elektryczne nie emituje spalin. Energię na stacji rozliczamy "
        "osobno: wolumen i gwarancje. Cykl życia pojazdu, produkcja, opony, hamulce, zostaje poza tym zdaniem.",
    )
    example(
        doc,
        "Dom z fotowoltaiką i pompą ciepła, podłączony do sieci, opisano tak, jakby "
        "nie potrzebował energii z zewnątrz, miał bilans zero i nie emitował CO2 ani innych substancji.",
        "Instalacja zmniejsza pobór z sieci i zwiększa zużycie własnego prądu. "
        "Gdy produkcja nie pokrywa zapotrzebowania, dom nadal pobiera energię z sieci. "
        "Przy urządzeniu podaje się klasę z karty produktu.",
    )
    body(
        doc,
        "W relacji z firmą ten sam skrót ma ciężar średni. Autobus wodorowy nazwano "
        "zeroemisyjnym bez granic analizy i bez źródła wodoru. Odbiorca oferty, często samorząd, odnosi wrażenie, "
        "że zero dotyczy całego paliwa, a nie tylko rury wydechowej. Współspalanie biomasy "
        "w zwykłym bloku utożsamiono z „zieloną energią”, bez słowa o skutkach tego spalania. "
        "Oba zdania stoją na stronie, z której łatwo przejść do komunikacji gminy z mieszkańcem.",
    )
    example(
        doc,
        "Autobus wodorowy bez zastrzeżenia cyklu paliwa. Biomasa w bloku konwencjonalnym "
        "nazwana zieloną energią.",
        "Zerowa emisja spalin w trakcie jazdy. Ślad cyklu paliwa zależy od tego, jak "
        "powstał wodór. Przy biomasie piszemy, jaki udział ma w miksie i czego to zdanie nie obejmuje.",
    )
    body(
        doc,
        "Wspólna figura jest jedna. Prawdziwy fragment, brak spalin w trakcie jazdy, "
        "dopłata, prąd z dachu, udział biomasy, zostaje rozciągnięty na całość. "
        "Od 27 września 2027 r. takie zdanie o całym produkcie albo o całej firmie "
        "wejdzie w zakaz. Trzy przypadki o ryzyku bardzo wysokim na tę datę nie czekają. "
        "Już dziś spełniają test wprowadzenia w błąd.",
    )

    h2(doc, "4.5. Cecha środowiskowa przypisana taryfie, czynnikowi chłodniczemu albo działaniu ubocznemu")
    body(
        doc,
        "Kolejna grupa dokleja cechę ekologiczną do ceny, do chemii albo do akcji obok głównego biznesu.",
    )
    example(
        doc,
        "W ofercie dla domu tańszą strefę taryfy dwustrefowej opisano tak, jakby prąd "
        "w nocy był bardziej ekologiczny.",
        "Taryfa dwustrefowa rozdziela cenę i pozwala przesunąć zużycie. Pochodzenia "
        "energii nie opisuje. Nocą w polskim systemie nie pracuje fotowoltaika, "
        "a obciążenie pokrywają źródła, które zostają w ruchu, z wysokim udziałem węgla.",
    )
    body(
        doc,
        "Czytelnik odnosi wrażenie, że niższa cena oznacza czystsze pochodzenie energii. To ustalenie, ocenione "
        "jako wysokie, współdecydowało o werdykcie całej strony. Na plus tej samej "
        "witryny: wprost wskazano, że nabywcą gwarancji jest sprzedawca, nie odbiorca. To rozróżnienie należy utrzymać.",
    )
    example(
        doc,
        "Klimatyzator z czynnikiem R32 pokazano od strony środowiskowej. W jednym audycie "
        "pominięto, że to fluorowany gaz cieplarniany. W drugim nazwano go wprost czynnikiem "
        "ekologicznym i zapewniono, że urządzenie jest przyjazne dla środowiska.",
        "Przy haśle stoją nazwa substancji, wskaźnik GWP 675 i klasa efektywności z karty "
        "produktu. R32 ma niższy wskaźnik niż starszy R410A i podlega ograniczeniom "
        "rozporządzenia (UE) 2024/573. Niższy wskaźnik nie robi z niego czynnika obojętnego dla klimatu.",
    )
    example(
        doc,
        "Na jednej stronie „proekologiczne technologie” i potwierdzanie pochodzenia "
        "energii stoją obok rabatu na paliwo kopalne, bez zdania, które to rozdziela. "
        "W sieci stacji sadzenie drzew opisano jako aktywne przeciwdziałanie skutkom "
        "zmiany klimatu, bez proporcji wobec skali sprzedawanego paliwa.",
        "Rabat paliwowy opisuje się jako rabat. Sadzenie drzew opisuje się jako akcję, "
        "która została przeprowadzona, wraz ze skalą. Nie stanowi ona odpowiedzi na emisje "
        "ze sprzedaży paliw, dopóki proporcja nie zostanie obliczona i pokazana.",
    )
    body(
        doc,
        "Sadzenie drzew oceniliśmy jako ryzyko średnie. Od 27 września 2027 r. zdanie "
        "o dodatnim wpływie na emisje oparte na kompensacji wejdzie w czarną listę, "
        "jeśli zostanie w dzisiejszym skrócie.",
    )

    h2(doc, "4.6. Certyfikat księgowy przedstawiony jako redukcja emisji floty")
    body(
        doc,
        "W paliwach jeden audyt dał werdykt wysoki przez konstrukcję, w której certyfikat "
        "jest oderwany od paliwa, które klient naprawdę tankuje. Taki model księgowy "
        "nazywa się book-and-claim. Firma sprzedaje certyfikat związany z wprowadzeniem "
        "odnawialnego składnika na rynek hurtowy. Auta klienta dalej jadą na paliwie konwencjonalnym.",
    )
    example(
        doc,
        "Komunikat obiecuje wysoką redukcję emisji, bez wymiany pojazdów i bez zmian "
        "w codziennej pracy floty. Dokłada, że dokument jest gotowy do raportu ESG, audytu i przetargu.",
        "Program finansuje wolumen paliwa odnawialnego wprowadzony na rynek, niezależnie "
        "od paliwa tankowanego przez flotę uczestnika. To, czy zapis wolno ująć w emisjach "
        "bezpośrednich floty, czyli w zakresie 1, zależy od zasad raportu i przetargu. "
        "Automatycznej zgody z tego komunikatu nie wynika.",
    )
    body(
        doc,
        "Czytelnik oferty, czyli przedsiębiorca transportowy albo osoba przygotowująca przetarg, odnosi wrażenie, że certyfikat "
        "obniża emisje jej własnych aut. Emisja z rury diesla nie zmienia się przez to, "
        "że dostawca wprowadził inne paliwo u innego odbiorcy i przekazał zapis księgowy.",
    )

    h2(doc, "4.7. Porównanie, ranking i własny znak bez punktu odniesienia")
    body(
        doc,
        "Ostatnia grupa jest redakcyjnie prostsza. Rozsiana po kilku stronach. Wspólny brak: nie wiadomo, względem czego.",
    )
    example(
        doc,
        "Oferta ciepła sieciowego zapowiada ograniczenie emisji CO2 o wysoką, konkretną "
        "wartość procentową. Nie mówi, względem jakiego źródła: kotła węglowego, gazowego "
        "czy innego. Nie rozdziela paliw sieci, w której obok biomasy i paliwa z odpadów bywa węgiel.",
        "Przy procencie stoją układ odniesienia, rok i miks danej sieci. Jedna liczba "
        "na całą grupę, przy różnych miastach i różnych paliwach, tego warunku nie spełnia.",
    )
    example(
        doc,
        "Na stronach padają superlatywy: najlepsze moduły, najlepsza firma w fotowoltaice, "
        "lider transformacji. Bez kryterium, roku i źródła. W ofercie dla domu doszedł "
        "do tego „rachunek zero”. Warunek, że gwarancja dotyczy puli zużycia i nie obejmuje "
        "opłat stałych, stał poza hasłem.",
        "Superlatyw albo schodzi, albo dostaje kryterium, rok i źródło w tym samym widoku. "
        "Obietnica rachunku mówi w haśle, czego dotyczy: jakiej puli zużycia i których opłat nie obejmuje.",
    )
    body(
        doc,
        "Czytelnik odnosi wrażenie, że pozycja rynkowa albo zanik rachunku są cechą już stwierdzoną. "
        "Obietnica zerowego rachunku, razem z opisem domu z punktu 4.4, utrzymała werdykt "
        "wysoki. Superlatyw techniczny w ofercie dla firm został uwagą niższą: da się "
        "go zastąpić kryterium albo usunąć i oferta nie traci treści.",
    )
    body(
        doc,
        "Dwie strony promowały własny standard albo świadectwo środowiskowe jako wyróżnik. "
        "Dziś pytanie brzmi, czy znaczek udaje certyfikację, której nie ma. Od 27 września "
        "2027 r. znak zrównoważonego charakteru bez systemu certyfikacji i bez organu "
        "publicznego wejdzie w zakaz. Zostaje albo prawdziwy system, albo zwykła nazwa handlowa, bez obietnicy środowiskowej.",
    )
    body(
        doc,
        "Przeliczenie produkcji farmy na „tyle gospodarstw” werdyktu nie podnosiło. "
        "Zostało uwagą niską tam, gdzie obok liczby domów zabrakło przyjętego średniego "
        "zużycia. Liczba może zostać. Założenie stawiamy przy niej.",
    )

    h1(doc, "5. Pozytywne wnioski")
    body(
        doc,
        "Ta sama dwudziestka pokazuje, jak wygląda komunikacja, która się obroniła. "
        "Pięć stron dopuściliśmy do publikacji. Żadna z nich nie sprzedaje prądu ani "
        "paliwa do domu. Wszystkie opisują rolę, którą naprawdę pełnią, i nie podnoszą "
        "tej roli do obietnicy „jesteśmy eko”.",
    )
    body(
        doc,
        "Operator sieci przesyłowej publikuje cel neutralności własnych operacji: "
        "z rokiem bazowym, z celem pośrednim w zakresach 1 i 2 i z nazwaniem głównego "
        "źródła własnych emisji, czyli strat na sieci, pokrywanych kontraktem na energię "
        "odnawialną. Kompensacja nie jest tu dowodem celu. Zostały drobne uwagi: zakres 3 "
        "i rocznik liczb na stronie raportu. Werdykt został dopuszczający, bo zdanie "
        "jest węższe niż „cała energetyka” i da się je sprawdzić.",
    )
    body(
        doc,
        "Operator gazociągów nie nazywa gazu ziemnego paliwem ekologicznym ani "
        "zeroemisyjnym. Prowadzi wieloletnią serię raportów. Biometan nazywa biometanem. "
        "Uwaga redakcyjna dotyczy użycia skrótu paliwa kopalnego w miejscu sprężonego "
        "biometanu. Program grantowy o nazwie środowiskowej wymaga, przed 2027 rokiem, "
        "rozdzielenia od infrastruktury gazu ziemnego. Rdzeń przekazu ma charakter techniczny i został utrzymany.",
    )
    body(
        doc,
        "Operator logistyki ropy i paliw nie przedstawia transportu paliw jako działalności "
        "neutralnej klimatycznie. Mówi o bezpieczeństwie dostaw i o akredytowanych badaniach "
        "środowiska. Zdanie o zrównoważonym rozwoju w misji jest ostrożne i nie niesie liczby, "
        "której spółka nie przedstawia. Wskazane jest wyniesienie kilku wskaźników "
        "z pliku PDF na stronę. Zdania do zdjęcia nie było.",
    )
    body(
        doc,
        "Wykonawca i deweloper farm opublikował sprawozdanie za 2025 rok według europejskich "
        "standardów ESRS, z planem przejścia i celami, sprawdzone przez firmę audytorską. "
        "W opisie operacji sam przyznaje wpływ budownictwa i logistyki: transport, odpady, "
        "bioróżnorodność. Hasło o neutralności ma zaplecze w raporcie. Zostały dwie uwagi: "
        "żeby kluczowe liczby stały też w treści strony, i żeby angielskie zdanie nie wiązało "
        "certyfikatu BHP z uprawnieniem dostawcy energii.",
    )
    body(
        doc,
        "Niezależny wytwórca odnawialny mówi o dostawach ciągłych w czasie przyszłym: "
        "dąży do takiego pokrycia, nie ogłasza, że dostawa bez przerw już jest. Podaje "
        "moce portfela. Do ram zielonego finansowania dokłada niezależną opinię drugiej "
        "strony, zaktualizowaną w roku audytu. Uwaga redakcyjna: czasownik „dostarczamy” obejmuje naraz "
        "przy umowie fizycznej i przy kontrakcie finansowym, a przeliczenie na gospodarstwa "
        "domowe nie podaje przyjętego zużycia.",
    )
    body(
        doc,
        "Na stronach, które zielonego światła nie dostały, też są zdania warte zachowania. "
        "Są dokładniejsze niż hasło, które zdecydowało o werdykcie.",
    )
    bullet(
        doc,
        "Sprzedawca, który wprost pisze, że to on, a nie klient, kupuje gwarancje pochodzenia. "
        "Ta jasność nie uratowała sąsiedniego zdania o „ekologicznej” strefie nocnej. Sam rozdział ról jest wzorem.",
    )
    bullet(
        doc,
        "Grupa, która przy celu na 2050 rok w komunikacji inwestycyjnej mówi, że moce węglowe "
        "zostają, a moce gazowe są budowane. Luka dotyczyła oferty dla domu i przeglądu "
        "ścieżki po ogłoszonym horyzoncie. Nazwanie węgla i gazu jest tu mocniejszą stroną.",
    )
    bullet(
        doc,
        "Grupa paliwowa, która publikuje cele procentowe na 2030 i 2035 rok, rok bazowy "
        "i ślad w zakresach 1–3. Do dopisania został przegląd skoku do neutralności w 2050 roku. Kamienie milowe zostają.",
    )
    bullet(
        doc,
        "Spółka ciepłownicza, która pisze, że etap do 2030 roku zastępuje węgiel gazem "
        "i biomasą. To zdanie jest dokładniejsze niż hasło neutralności postawione nad nim.",
    )
    bullet(
        doc,
        "Sprzedawca energii dla biznesu, który na podstronie technicznej tłumaczy, jak "
        "działa rozliczenie profilu i czym jest gwarancja. Werdykt warunkowy wziął się "
        "z referencji i z godła „100 proc. OZE”, które tę precyzję przykrywają.",
    )
    body(
        doc,
        "Strony dopuszczone do publikacji łączyły trzy nawyki. Zdanie jest węższe niż cała "
        "firma. Liczba ma rok i zakres. Paliwo kopalne nie dostaje przymiotnika „ekologiczne”. "
        "Portfel odnawialny sam z siebie z tego nie zwalnia. W próbie wytwórca i sprzedawca "
        "energii odnawialnej dostawali werdykt wysoki albo warunkowy, gdy hasło absolutne "
        "było szersze niż portfel i niż instrument. Ostrożne „dążymy” i opinia z zewnątrz "
        "broniły wytwórcę o podobnym profilu.",
    )

    h1(doc, "6. Ogólne wnioski")
    body(
        doc,
        "Po dwudziestu audytach obraz badanej części sektora można ująć w kilku ustaleniach.",
    )
    body(
        doc,
        "Sekcje ESG na witrynach są. Rozjazd leży między nimi a stroną oferty. Raport "
        "częściej rozróżnia zakresy, paliwa i lata. Strona główna i konfigurator taryfy "
        "częściej zostawiają jeden przymiotnik. Przycisk do pliku PDF nie zdejmuje hasła, "
        "które klient widzi jako pierwsze.",
    )
    body(
        doc,
        "Prawny ciężar skupia się przy decyzji domu i kierowcy oraz przy ofercie dla flot, "
        "którą klient ma przenieść do własnego raportu. Oferta detaliczna rozstrzygnęła "
        "pięć z siedmiu werdyktów wysokich. Oferta dla firm rozstrzygnęła dwa pozostałe, "
        "na stronach, które równolegle mówią do domu albo do kierowcy. Pięć dopuszczeń "
        "dotyczy wyłącznie odbiorcy profesjonalnego, który dostaje opis roli, nie obietnicę "
        "ekologiczną. Pośrodku jest osiem stron. Część ma liczby, ale hasło końcowe tych "
        "liczb nie udźwignie. Część uczciwie opisuje etap gazowy i przykrywa go neutralnością. "
        "Część sprzedaje zapis księgowy językiem redukcji.",
    )
    body(
        doc,
        "Wspólna figura z rozdziału 4 to przeniesienie cechy. Certyfikat staje się cechą "
        "kilowatogodziny w gniazdku. Cel na 2050 rok staje się cechą dzisiejszej oferty. "
        "Brak spalin w trakcie jazdy staje się cechą całego auta. Dopłata staje się cechą "
        "„odnawialności” gazu. Niższa cena w nocy staje się cechą czystszego prądu. "
        "Certyfikat wprowadzenia paliwa na rynek hurtowy staje się cechą floty, która "
        "tego paliwa nie tankuje. Drzewo staje się cechą sieci stacji. Niższy GWP czynnika "
        "staje się cechą „ekologiczności”. W każdym z tych zdań jest jądro, które da się "
        "zostawić. Błąd zaczyna się w chwili, w której jądro zastępuje całość.",
    )
    body(
        doc,
        "Termin wejścia w życie czarnej listy nie uzasadnia zwłoki tam, gdzie prawo już "
        "obowiązuje. Do 26 września 2027 r. czarna lista z ustawy z 4 września 2026 r. "
        "nie jest prawem polskim i sama nie daje werdyktu wysokiego. Siedem witryn narusza "
        "przepisy obowiązujące już w dniu badania. Osiem kolejnych wymaga zawężenia treści "
        "przed wrześniem 2027 r.: albo twierdzenie jest już dziś nieweryfikowalne, albo od "
        "tej daty wejdzie w zakaz haseł ogólnych, twierdzeń o całości, kompensacji albo znaków prywatnych.",
    )
    body(
        doc,
        "Ryzyko wykracza poza własną witrynę. Zapewnienie przedsiębiorcy transportowego, "
        "samorządu albo operatora ładowania, że energia, pojazd albo certyfikat są gotowe "
        "do rozliczenia środowiskowego, przenosi twierdzenie do komunikacji z mieszkańcem "
        "i z konsumentem. Od 27 września 2027 r. podmiot, który twierdzenie powtórzy, "
        "poniesie za nie odpowiedzialność. Już dziś wprowadzenie kontrahenta w błąd co do "
        "cech świadczenia jest czynem nieuczciwej konkurencji.",
    )
    body(
        doc,
        "Ta próba mówi o zgodności zdania z tym, co firma jest w stanie pokazać. "
        "Nie rozstrzyga, czy krajowa droga odejścia od węgla jest wystarczająca. Część "
        "spółek publikuje realne kamienie milowe, realny etap gazowy, realny portfel "
        "odnawialny i realne straty na sieci. Rzetelna komunikacja transformacji obejmuje "
        "też zdanie, że węgiel jeszcze pracuje, a gaz jest paliwem etapu. Schowanie tego "
        "zdania pod przymiotnikiem „eko” jest greenwashingiem. Samo jego wypowiedzenie greenwashingiem nie jest.",
    )

    h1(doc, "7. Proponowane kierunki zmian")
    body(
        doc,
        "Kierunki wynikają z mechanizmów z rozdziału 4. Zamiana „eko” na bliskoznaczny "
        "synonim oferty nie usuwa ryzyka. Wymagane jest, aby zdanie publiczne było tak wąskie, jak dowód, którym spółka dysponuje.",
    )

    h2(doc, "Trzy warstwy w tym samym widoku co hasło")
    body(
        doc,
        "Każde zdanie ofertowe o pochodzeniu albo o emisjach rozdziela trzy warstwy "
        "tam, gdzie klient podejmuje decyzję. Nie w pliku otwieranym następnym przyciskiem.",
    )
    simple_table(
        doc,
        ["Warstwa", "Co zdanie ma powiedzieć", "Czego z tej warstwy nie wynika"],
        [
            [
                "Fizyczna",
                "Skąd bierze się energia, ciepło albo paliwo, które odbiorca faktycznie pobiera: wspólna sieć, miks danej sieci ciepłowniczej, paliwo w baku.",
                "Że kilowatogodzina w gniazdku pochodzi z konkretnej farmy tylko dlatego, że spółka umorzyła gwarancję.",
            ],
            [
                "Instrument",
                "Co spółka kupuje, umarza albo rozlicza: gwarancję pochodzenia, umowę fizyczną, umowę wirtualną, zapis księgowy paliwa.",
                "Że instrument sam obniża emisję w miejscu spalania albo poboru.",
            ],
            [
                "Inwentaryzacja",
                "Do jakiego zakresu emisji i jakiej metody raportowej wolno ten instrument przenieść.",
                "Że cel na 2050 rok jest wynikiem już osiągniętym albo że certyfikat obniża zakres 1 floty klienta.",
            ],
        ],
        [2150, 3855, 3855],
    )
    body(
        doc,
        "Zdania, które w audytach dało się zostawić, składają się właśnie z tych warstw. "
        "Obywają się bez przymiotnika ogólnego. Poniższe zestawienie może stanowić wzór redakcyjny.",
    )
    simple_table(
        doc,
        ["Skrót spotykany na witrynach", "Zdanie, które da się utrzymać"],
        [
            [
                "„Zielona energia” w konfiguratorze taryfy",
                "Sprzedawca umarza gwarancje w wolumenie zużycia. Gwarancja dokumentuje wprowadzenie energii odnawialnej do sieci. Energia w gniazdku pochodzi ze wspólnej sieci.",
            ],
            [
                "Gwarancja „ogranicza emisje CO2”",
                "Gwarancja dokumentuje atrybut wprowadzonej energii. Wpływ na inwentaryzację zależy od zakresu i metody. Fizycznej redukcji w miejscu poboru z tego zdania nie wynika.",
            ],
            [
                "Strefa nocna „bardziej ekologiczna”",
                "Taryfa dwustrefowa rozdziela cenę i pozwala przesunąć zużycie. Pochodzenia energii nie opisuje.",
            ],
            [
                "„Bądź eko” przy urządzeniu na gaz, w ścieżce produktów odnawialnych",
                "Dopłata obejmuje pompę elektryczną, pompę gazową albo kocioł na biomasę. Emisja zależy od nośnika i od źródła zasilania.",
            ],
            [
                "Samochód „w pełni ekologiczny”",
                "Podczas jazdy pojazd elektryczny nie emituje spalin. Rozliczenie energii na stacji opisuje się osobno. Cykl życia pojazdu zostaje poza tym zdaniem.",
            ],
            [
                "Dom „bez energii z zewnątrz” i „bez emisji”",
                "Instalacja zmniejsza pobór z sieci i zwiększa autokonsumpcję. Budynek podłączony do sieci nadal pobiera energię, gdy własna produkcja nie pokrywa zapotrzebowania.",
            ],
            [
                "„Ekologiczny czynnik” chłodniczy",
                "Przy haśle stoją nazwa substancji, wskaźnik GWP i klasa efektywności z karty produktu.",
            ],
            [
                "Autobus wodorowy „zeroemisyjny”",
                "Zerowa emisja spalin w trakcie jazdy. Ślad cyklu paliwa zależy od sposobu wytworzenia wodoru.",
            ],
            [
                "Certyfikat „gotowy do ESG” bez zmiany floty",
                "Zapis księgowy dotyczy wolumenu paliwa wprowadzonego na rynek. Paliwa w pojeździe uczestnika nie zmienia. Ujęcie w zakresie 1 zależy od zasad raportu.",
            ],
            [
                "„Neutralność 2050” bez ścieżki przy haśle",
                "Cel podaje zakres, rok bazowy, cel pośredni i źródło redukcji. Rok 2050 stoi razem ze ścieżką i ze sposobem jej przeglądu.",
            ],
        ],
        [3520, 6340],
    )

    h2(doc, "Co schodzi ze strony, a co zostaje w raporcie")
    body(
        doc,
        "Hasło ogólne, które nie niesie żadnej z trzech warstw, schodzi z oferty. "
        "Dotyczy to „bądź eko” i „chroń środowisko” dopisanych do e-faktury, rabatu "
        "paliwowego albo całej grupy. Nazwa handlowa może zostać, jeśli nie obiecuje cechy środowiskowej.",
    )
    body(
        doc,
        "Cel na 2050 rok na stronie dla klienta albo na stronie głównej potrzebuje tego "
        "samego widoku co cel na 2030 rok: co wchodzi do zakresu, co zostaje poza nim, "
        "jaka jest rola gazu, wychwytu i kompensacji, kto i kiedy przegląda ścieżkę. "
        "Ambicja bez tych elementów zostaje w sprawozdaniu dla inwestora, dopóki strona "
        "publiczna nie jest w stanie jej udźwignąć. Kompensacja i sadzenie drzew opisują "
        "akcję, która się odbyła. Neutralności firmy z nich nie wynika, dopóki nie pokażecie "
        "proporcji wobec sprzedaży paliw.",
    )
    body(
        doc,
        "Własny znaczek środowiskowy do 27 września 2027 r. albo dostaje system certyfikacji, "
        "albo decyzję organu publicznego, albo przestaje udawać poświadczenie. Inaczej "
        "od tej daty sam znak wejdzie w czarną listę, niezależnie od tego, jak starannie "
        "napisany jest regulamin w stopce.",
    )

    h2(doc, "Kto w firmie pilnuje zdania")
    body(
        doc,
        "Właściciel zdania jest jeden. Ten sam zespół puszcza tekst na stronę oferty, "
        "do raportu i do materiału, który handlowiec powtarza klientowi. Przegląd samych "
        "plików ESG nie obejmuje konfiguratora taryfy, strony ładowania i certyfikatu "
        "dla floty. To tam zapadły werdykty wysokie.",
    )
    body(
        doc,
        "Liczba, która niesie hasło, stoi w treści strony, nie tylko w pliku do pobrania. "
        "Rok liczby widać przy liczbie. Gdy strategia jest nowsza niż moduł na stronie "
        "głównej, moduł dostaje datę albo schodzi.",
    )
    body(
        doc,
        "Porównanie i ranking mają kryterium, rok i źródło w tym samym widoku. "
        "„Tyle gospodarstw” ma przyjęte zużycie. Superlatyw bez tego widoku jest zbędny: "
        "oferty nie wzbogaca, a podnosi ryzyko z art. 16 w relacji z firmą i z art. 5 w ofercie dla domu.",
    )
    body(
        doc,
        "Przed 27 września 2027 r. wskazany jest inwentarz twierdzeń, nie nowa kampania. "
        "Na liście są cztery przyszłe zakazy: hasło ogólne, zdanie o całości oparte na "
        "jednym elemencie, wpływ na emisje oparty na kompensacji, prywatny znaczek. "
        "Zdania, które już dziś naruszają art. 5, art. 6 albo art. 16, schodzą wcześniej. "
        "Kolejność wyznacza prawo, które już działa. Data wejścia ustawy z 4 września 2026 r. tej kolejności nie odwraca.",
    )

    h2(doc, "Jeśli powtarzacie cudze zdanie")
    body(
        doc,
        "Samorząd kupujący autobus wodorowy, firma wpisująca certyfikat do zakresu 1, "
        "sieć ładowania cytująca dostawcę i wspólnota przyłączana do ciepła potrzebują "
        "granicy zdania, zanim je powtórzą. Pytanie do dostawcy jest konkretne. Czy chodzi "
        "o rurę wydechową, czy o cykl paliwa. Czy o instrument, czy o miks w gniazdku. "
        "Czy o etap gazowy, czy o neutralność. Czy certyfikat wolno przenieść do zakresu 1. "
        "Dostawca, który tej granicy nie umie postawić w jednym akapicie, przekazuje ryzyko "
        "dalej. Od 27 września 2027 r. powtórzenie hasła wobec mieszkańca albo konsumenta "
        "będzie oceniane u tego, kto hasło pokazał.",
    )

    h2(doc, "Trzy luki wspólne dla rynku")
    body(
        doc,
        "Najbardziej brakuje krótkiego, wspólnego wzoru zdania o gwarancji pochodzenia "
        "w ofercie dla domu. Trzy linie z tabeli warstw mieszczą się przy cenie taryfy. "
        "Taki wzór może wydać organizacja branżowa albo może go utrwalić praktyka nadzorcza. "
        "Dopóki go nie ma, każda strona układa zdanie po swojemu i część tych zdań kończy się werdyktem wysokim.",
    )
    body(
        doc,
        "Druga luka to ciepło. Porównanie emisyjności przyłącza podaje układ odniesienia "
        "i miks sieci w roku, którego dotyczy liczba. Jedna liczba procentowa na całą grupę, "
        "przy różnych miastach i różnych paliwach, tego warunku nie spełnia.",
    )
    body(
        doc,
        "Trzecia luka to paliwa i floty. Komunikat certyfikatu księgowego, który obiecuje "
        "gotowość do audytu ESG i przetargu, potrzebuje zdania o tym, czego certyfikat "
        "nie zmienia w baku. Bez tego zdania produkt jest sprzedawany jako redukcja, "
        "której raport emisji bezpośrednich nie potwierdza.",
    )
    body(
        doc,
        "Żaden z tych kierunków nie wymaga nowego hasła transformacji. Wymaga, aby zdanie "
        "publiczne było tak wąskie, jak dowód, którym spółka dysponuje. W tej próbie pięć "
        "witryn pokazuje, że taki standard jest osiągalny. Piętnaście pokazuje, że "
        "w listopadzie 2026 r. nie był on jeszcze standardem rynku.",
    )
    body(
        doc,
        "ESG Institute prowadzi audyty komunikacji środowiskowej oraz wspiera przygotowanie "
        "sformułowań zgodnych z prawem obowiązującym.",
    )

    h1(doc, "Nota o źródle")
    body(
        doc,
        "Tekst przygotował ESG Institute na podstawie skróconych audytów publicznych "
        "witryn z 18 listopada 2026 r. Werdykty pojedynczych spółek i cytaty źródłowe "
        "zostają w raportach z tych audytów. Ta publikacja nie zastępuje audytu umowy, "
        "aplikacji, kampanii ani pełnego sprawozdania. Prawo z rozdziału o regulacjach "
        "jest stanem na dzień badania. Czarna lista z ustawy z 4 września 2026 r. "
        "(Dz.U. z 2026 r. poz. 1353) staje się prawem polskim 27 września 2027 r.",
    )
    body(
        doc,
        "ESG Institute, Rondo ONZ 1, 00-124 Warszawa · esginstitute.eu · info@esginstitute.eu",
        after=0,
    )

    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
