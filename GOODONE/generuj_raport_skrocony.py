#!/usr/bin/env python3
"""Raport skrócony audytu greenwashingu Good One (https://goodone.co/).

Skład: build_short_report() z MOWI/generuj_raporty_mowi_com.py oraz
generuj_raport_skrocony.py. Treść: INSTRUKCJA_GENEROWANIA_RAPORTOW.md.
Stan witryny: 4 grudnia 2026 r.

Werdykt: dopuszczone do publikacji. Brak twierdzenia, które spełnia
warunki przepisu obowiązującego. Tabeli trzech ustaleń nie drukuje się.
"""

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import docx
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

from generuj_raport_skrocony import (
    BLUE,
    CYAN_SOFT,
    DARK,
    GREEN_TXT,
    MUTED,
    NAVY,
    PAGE_W,
    WHITE,
    _borders,
    _cant_split,
    _cell_p,
    _clear_paragraph,
    _field,
    _lock,
    _mar,
    _nil_cell_borders,
    _nil_table_borders,
    _p_border_bottom,
    _row_height,
    _run,
    _shd,
    _widow,
)
from sklad_raportu import VERDICT_GREEN, default_logo

GOODONE = Path(__file__).resolve().parent
SHOT = GOODONE / "zrzut_goodone_co.png"
OUT = GOODONE / "Raport_Skrocony_Audytu_Greenwashingu_Good_One.docx"
AUDIT_DATE = "4 grudnia 2026 r."


def build():
    doc = docx.Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = DARK
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), "Arial")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(2.55)
    section.bottom_margin = Cm(1.95)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.header_distance = Cm(0.42)
    section.footer_distance = Cm(0.45)

    grid = section._sectPr.find(qn("w:docGrid"))
    if grid is None:
        grid = OxmlElement("w:docGrid")
        section._sectPr.append(grid)
    grid.set(qn("w:type"), "default")
    grid.set(qn("w:linePitch"), "360")

    settings = doc.settings.element
    for el in settings.findall(".//" + qn("w:compatSetting")):
        if el.get(qn("w:name")) == "compatibilityMode":
            el.set(qn("w:val"), "15")
    theme_lang = settings.find(qn("w:themeFontLang"))
    if theme_lang is not None:
        theme_lang.set(qn("w:val"), "pl-PL")
    compat = settings.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        settings.append(compat)
    compat.append(OxmlElement("w:doNotUseHTMLParagraphAutoSpacing"))

    props = doc.core_properties
    props.author = "ESG Institute"
    props.category = "Audyt greenwashingu"
    props.subject = "Raport skrócony audytu ryzyk greenwashingu — Good One (goodone.co)"
    props.title = "Raport skrócony audytu ryzyk greenwashingu — Good One"
    props.comments = "ESG Institute · esginstitute.eu · raport skrócony · 4 grudnia 2026 r."

    def para(
        text,
        size=10.5,
        bold=False,
        italic=False,
        color=DARK,
        before=0,
        after=8,
        align="left",
        keep_next=False,
        keep_lines=False,
        page_break=False,
        left=0,
        right=0,
        first=0,
        lang="pl-PL",
        tracking=None,
        space=1.15,
    ):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.line_spacing = space
        if left:
            fmt.left_indent = Cm(left)
        if right:
            fmt.right_indent = Cm(right)
        if first:
            fmt.first_line_indent = Cm(first)
        if align == "justify":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif align == "center":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == "right":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _widow(paragraph, keep_next, keep_lines, page_break)
        _run(paragraph.add_run(text), size, bold, italic, color, lang=lang, tracking=tracking)
        return paragraph

    def body(text, size=10.5, color=DARK, before=2, after=8, keep_next=False, keep_lines=True, first=0.75, lang="pl-PL"):
        return para(
            text,
            size=size,
            color=color,
            before=before,
            after=after,
            align="justify",
            keep_next=keep_next,
            keep_lines=keep_lines,
            first=first,
            lang=lang,
        )

    def start_page():
        paragraph = doc.add_paragraph()
        _clear_paragraph(paragraph)
        _widow(paragraph, page_break=True)
        spacing = paragraph._p.get_or_add_pPr().find(qn("w:spacing"))
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")
        spacing.set(qn("w:line"), "40")
        spacing.set(qn("w:lineRule"), "exact")
        return paragraph

    def heading(number, title, new_page=False):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0 if new_page else 16)
        fmt.space_after = Pt(8)
        fmt.line_spacing = 1.05
        _widow(paragraph, keep_next=True, keep_lines=True, page_break=new_page)
        _run(paragraph.add_run(number + ".  " + title), 14, True, False, NAVY)
        _p_border_bottom(paragraph, "D5DDE3", "12", "8")
        return paragraph

    logo_path = default_logo()
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    _clear_paragraph(hp)
    htable = header.add_table(2, 2, Cm(PAGE_W))
    _lock(htable, [8.4, PAGE_W - 8.4])
    _nil_table_borders(htable)
    left, right = htable.rows[0].cells
    for cell in (left, right):
        _shd(cell, "08181F")
        _mar(cell, 80, 70, 140, 140)
        _nil_cell_borders(cell)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    lp = _cell_p(left)
    if logo_path and logo_path.exists():
        lp.add_run().add_picture(str(logo_path), width=Cm(4.15))
    else:
        _run(lp.add_run("ESG INSTITUTE"), 11, True, False, WHITE)
    rp = _cell_p(right)
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _run(rp.add_run("Raport skrócony"), 8, True, False, CYAN_SOFT)
    rp2 = right.add_paragraph()
    _clear_paragraph(rp2)
    rp2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _run(rp2.add_run("GOOD ONE"), 8, True, False, WHITE)
    _run(rp2.add_run("   ·   esginstitute.eu"), 8, False, False, CYAN_SOFT)

    stripe_a, stripe_b = htable.rows[1].cells
    stripe_a.merge(stripe_b)
    stripe = htable.rows[1].cells[0]
    _shd(stripe, "2F8DBC")
    _mar(stripe, 0, 0, 0, 0)
    _nil_cell_borders(stripe)
    _clear_paragraph(stripe.paragraphs[0])
    _row_height(htable.rows[1], 70, "exact")

    hp_el = hp._p
    if hp_el.getparent() is not None and not hp_el.xpath(".//w:drawing"):
        hp_el.getparent().remove(hp_el)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    _clear_paragraph(fp)
    fp.paragraph_format.space_before = Pt(4)
    p_pr = fp._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:pos"), str(int(round(PAGE_W / 2.54 * 1440))))
    tabs.append(tab)
    p_pr.append(tabs)
    p_bdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), "12")
    top.set(qn("w:space"), "8")
    top.set(qn("w:color"), "D5DDE3")
    p_bdr.append(top)
    p_pr.append(p_bdr)
    _run(fp.add_run("ESG Institute Sp. z o.o.   ·   esginstitute.eu   ·   raport skrócony   ·   Good One"), 8, False, False, MUTED)
    _run(fp.add_run("\t"), 8, False, False, MUTED)
    _field(fp, "PAGE")
    _run(fp.add_run("  /  "), 8, False, False, MUTED)
    _field(fp, "NUMPAGES")

    para(
        "ESG INSTITUTE   ·   RAPORT AUDYTU REGULACYJNEGO I ŚRODOWISKOWEGO",
        size=8.5,
        bold=True,
        color=BLUE,
        before=4,
        after=4,
        keep_next=True,
        keep_lines=True,
        tracking=18,
    )
    para(
        "Audyt Ryzyk Greenwashingu: GOOD ONE",
        size=20,
        bold=True,
        color=NAVY,
        before=0,
        after=8,
        keep_next=True,
        keep_lines=True,
        space=1.05,
    )
    para(
        "Raport skrócony. Weryfikacja publicznej witryny https://goodone.co/ oraz strony agencji https://www.goodonepr.pl/ tej samej spółki, stan na 4 grudnia 2026 r. "
        "Werdykt opiera się na ustawie o przeciwdziałaniu nieuczciwym praktykom rynkowym oraz na ustawie o zwalczaniu nieuczciwej konkurencji. "
        "Czarna lista dyrektywy (UE) 2024/825 wchodzi w życie w Polsce 27 września 2027 r.",
        size=10.5,
        italic=True,
        color=MUTED,
        before=2,
        after=10,
        space=1.2,
    )

    frame = doc.add_table(rows=1, cols=1)
    _lock(frame, [PAGE_W])
    _nil_table_borders(frame)
    fcell = frame.cell(0, 0)
    _shd(fcell, "FFFFFF")
    _mar(fcell, 60, 40, 70, 70)
    _borders(fcell, "E4E8EC", "6")
    fpict = _cell_p(fcell)
    fpict.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fpict.add_run().add_picture(str(SHOT), width=Cm(PAGE_W - 0.7))
    cap = fcell.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap.paragraph_format.space_before = Pt(4)
    cap.paragraph_format.space_after = Pt(0)
    cap.paragraph_format.line_spacing = 1.05
    _run(
        cap.add_run(
            "Strona główna https://goodone.co/ z 4 grudnia 2026 r. Witryna przedstawia Good One jako polską grupę marketingowo-doradczą i otwiera przekaz hasłem o wsparciu klientów w rozwoju biznesu."
        ),
        8,
        False,
        True,
        MUTED,
    )
    after_frame = doc.add_paragraph()
    _clear_paragraph(after_frame)
    after_frame.paragraph_format.space_after = Pt(10)

    meta = [
        (
            "Badany podmiot",
            "Good One PR Sp. z o.o. Polityka prywatności: ul. Edwarda Jelinka 38, 01-646 Warszawa, KRS 0000952410, NIP 525-289-53-06. "
            "Strona kontaktu: ul. Płocka 9/11B, 01-231 Warszawa, REGON 521212641. Komunikacja prowadzona jest jako Good One i Grupa Good One. "
            "Strona agencji podaje biuro we Wrocławiu, ul. Januszowicka 5/121.",
        ),
        (
            "Przedmiot audytu",
            "Witryna https://goodone.co/: strona główna, menu, stopka, mapa stron, /uslugi/, /komunikacja-i-pr/, /strategie-i-audyty/, /csr-ngo/, /kariera/, /kontakt/, /polityka-prywatnosci/ oraz wersja angielska /en/csr-ngo/. "
            "Wyszukiwanie w witrynie: ESG, zrównoważony, środowisko, ekolog, klimat, certyfikat. "
            "Pliki: oświadczenie laureata konkursu oraz regulaminy konkursów. Nie zawierają twierdzeń środowiskowych. "
            "Strona agencji tej samej spółki: https://www.goodonepr.pl/ oraz https://www.goodonepr.pl/usluga-csr-i-esg (także wersja angielska). "
            "Artykuły: „Neutralność klimatyczna i ESG” z 19 września 2025 r., „ESG jako kluczowy element budowania wizerunku odpowiedzialnego pracodawcy” z 15 kwietnia 2025 r., "
            "„Jak ESG wpływa na wizerunek firmy i zaangażowanie pracowników?” z 12 marca 2024 r., case study „Olejomaty – piąty wymiar recyklingu” z 23 stycznia 2026 r. "
            "Dla zdania o progach sprawozdawczości odczytano dyrektywę (UE) 2026/470 w EUR-Lex. Dla odsetka 84% odczytano raport badania Ariadna opublikowany przy kampanii Olejomatów.",
        ),
        (
            "Sektor działalności",
            "Grupa marketingowo-doradcza: public relations, social media, marketing cyfrowy, kampanie SEO i SEM oraz reklama. Osobna oferta obejmuje komunikację projektów CSR i ESG oraz redakcję raportów zrównoważonego rozwoju.",
        ),
        (
            "Reżim prawny",
            "Prawo obowiązujące: ustawa z 23 sierpnia 2007 r. o przeciwdziałaniu nieuczciwym praktykom rynkowym (Dz.U. z 2023 r. poz. 845), art. 5 i art. 6; "
            "ustawa z 16 kwietnia 1993 r. o zwalczaniu nieuczciwej konkurencji (Dz.U. z 2026 r. poz. 85), wobec oferty kierowanej do przedsiębiorców. "
            "Ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) wchodzi w życie 27 września 2027 r. W dniu audytu czarna lista EmpCo nie jest jeszcze prawem polskim.",
        ),
        ("Data audytu", AUDIT_DATE),
        ("Werdykt operacyjny", VERDICT_GREEN),
    ]
    meta_table = doc.add_table(rows=len(meta), cols=2)
    _lock(meta_table, [3.9, PAGE_W - 3.9])
    _nil_table_borders(meta_table)
    for i, (m_field, m_val) in enumerate(meta):
        ck, cv = meta_table.rows[i].cells
        last = i == len(meta) - 1
        _shd(ck, "F4F7F8")
        _shd(cv, "FFFFFF")
        _mar(ck, 60, 60, 120, 80)
        _mar(cv, 60, 60, 120, 120)
        _borders(ck, "E4E8EC", "4")
        _borders(cv, "E4E8EC", "4")
        ck.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        pk, pv = _cell_p(ck), _cell_p(cv)
        pk.paragraph_format.space_after = Pt(0)
        pv.paragraph_format.space_after = Pt(0)
        pv.paragraph_format.line_spacing = 1.12
        pv.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _run(pk.add_run(m_field), 8, True, False, NAVY)
        _run(pv.add_run(m_val), 8.5, last, False, GREEN_TXT if last else DARK)
        _cant_split(meta_table.rows[i])

    start_page()

    def band(fill, left_color, paragraphs, gap_after=8):
        table = doc.add_table(rows=1, cols=2)
        _lock(table, [0.18, PAGE_W - 0.18])
        _nil_table_borders(table)
        rail, body_cell = table.rows[0].cells
        _shd(rail, left_color)
        _shd(body_cell, fill)
        _mar(rail, 0, 0, 0, 0)
        _mar(body_cell, 100, 100, 160, 150)
        _borders(rail, left_color, "2", "2", left_color)
        _borders(body_cell, fill, "2", "2", fill)
        _clear_paragraph(rail.paragraphs[0])
        first = True
        for text, size, bold, italic, color, lang in paragraphs:
            if first:
                p = body_cell.paragraphs[0]
                _clear_paragraph(p)
                first = False
            else:
                p = body_cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (bold or italic) else WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.widow_control = True
            _run(p.add_run(text), size, bold, italic, color, lang=lang)
        if body_cell.paragraphs:
            body_cell.paragraphs[-1].paragraph_format.space_after = Pt(0)
        _cant_split(table.rows[0])
        gap = doc.add_paragraph()
        _clear_paragraph(gap)
        gap.paragraph_format.space_after = Pt(gap_after)

    band(
        "FDF2F4",
        "BE123C",
        [
            ("Werdykt. " + VERDICT_GREEN + ".", 12, True, False, NAVY, "pl-PL"),
            (
                "Witryna https://goodone.co/ oraz strona agencji https://www.goodonepr.pl/ mogą pozostać opublikowane. "
                "Przekaz sprzedaje usługi komunikacji marketingowej. Twierdzenia o projektach CSR, o redakcji raportów zrównoważonego rozwoju i o kampanii zbiórki oleju spożywczego mieszczą się w zakresie, który materiał sam podaje. "
                "Żadne z nich nie przypisuje grupie ani usłudze wyniku środowiskowego, którego te strony nie pokazują.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
            (
                "Należy rozdzielić dwie daty regulacyjne. Art. 4 ust. 1 dyrektywy (UE) 2024/825 wyznaczył 27 września 2026 r. dla stosowania transpozycji w państwach UE, natomiast polska ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) wchodzi w życie 27 września 2027 r. "
                "W dniu audytu czarna lista EmpCo opisuje przyszły standard i nie stanowi jeszcze naruszenia krajowej czarnej listy. "
                "Artykuł z 19 września 2025 r. opisuje neutralność klimatyczną jako równowagę emisji i kompensacji. Nie nazywa w ten sposób usługi Good One ani nazwanego produktu. "
                "Od 27 września 2027 r. twierdzenie o neutralnym wpływie na emisje oparte na kompensacji, opublikowane jako cecha klienta albo agencji, wejdzie w ten standard. Obecne zdanie nie wymaga wstrzymania publikacji.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
        ],
        gap_after=6,
    )

    heading("1", "Analiza wstępna")
    body(
        "Good One PR Sp. z o.o. prowadzi witrynę grupy marketingowo-doradczej. Strona główna otwiera się hasłem „Od ponad 17 lat wspieramy Klientów w rozwoju biznesu”. "
        "Menu obejmuje usługi, branże, aktualności, blog, zespół i kontakt. Stopka powtarza opis grupy: public relations, social media, marketing cyfrowy, SEO, SEM i reklama. "
        "Zakładka CSR opisuje obsługę projektów klientów oraz projekty pro bono grupy. Nie podaje roku, udziału ani wskaźnika środowiskowego działalności własnej."
    )
    body(
        "Czytelnik strony https://goodone.co/csr-ngo/ odnosi wrażenie, że grupa podejmuje projekty pro bono w ramach własnej odpowiedzialności społecznej i promuje projekty bliskie jej wartościom. "
        "Zdanie o działaniach proekologicznych jest w tym akapicie przypisane polskim firmom, a nie wynikowi grupy. "
        "Strona agencji, do której witryna grupy odsyła, otwiera ofertę zdaniem o komunikacji projektów ESG i o tworzeniu raportów zrównoważonego rozwoju. "
        "Ta sama oferta zapisuje, że agencja układa narrację z danych klienta, nie zastępuje audytora ani kancelarii i nie uzupełnia wyników środowiskowych."
    )
    body(
        "Sprawdzone liczby zgadzają się ze źródłem, do którego odsyła materiał. Progi na stronie usługi CSR i ESG — przychody netto powyżej 450 mln euro oraz średnie zatrudnienie powyżej 1 000 osób — są progami art. 19a ust. 1 dyrektywy 2013/34/UE w brzmieniu nadanym dyrektywą (UE) 2026/470 z 24 lutego 2026 r. "
        "Case study Olejomatów, zrealizowane dla EMKA S.A., podaje, że 84% Polaków uważa recykling zużytego oleju za istotny dla środowiska. "
        "Raport badania Ariadna z 30 kwietnia–3 maja 2025 r., na próbie 1 129 osób, podaje 84% odpowiedzi twierdzących przy pytaniu, czy właściwe gospodarowanie zużytym olejem spożywczym ma pozytywny wpływ na środowisko. "
        "Skrót do słowa „recykling” nie zmienia liczby ani kierunku odpowiedzi."
    )

    heading("2", "Ustalenia")
    body(
        "Ustalenie powstaje tylko wtedy, gdy twierdzenie spełnia warunki art. 5 albo art. 6 ustawy o przeciwdziałaniu nieuczciwym praktykom rynkowym i może zmienić wybór usługi, której odbiorca inaczej by nie wybrał. "
        "W przejrzanym materiale takiego twierdzenia nie ma. Tabeli trzech pozycji nie drukuje się, bo nie ma twierdzenia, które rozstrzygałoby werdykt inaczej niż dopuszczenie do publikacji. "
        "Raport pełny z tego samego materiału również nie ma listy ustaleń do rozwinięcia."
    )
    body(
        "Poza listą zostają sformułowania, które opisują usługę w granicach podanych na stronie. "
        "Hasło o tworzeniu raportów zrównoważonego rozwoju stoi obok zdania, że obliczenia środowiskowe oraz rola audytora i kancelarii pozostają poza agencją. "
        "Artykuł o neutralności klimatycznej podaje przykłady inwestycji nazwanych firm i nie przenosi ich wyniku na Good One. "
        "Od 27 września 2027 r. ogólne hasło środowiskowe oraz twierdzenie o neutralnym wpływie oparte na kompensacji będą wymagały zawężenia, jeżeli agencja opublikuje je jako cechę klienta albo własnej działalności. W dniu audytu takiego zdania w ofercie nie ma."
    )

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT))
    return OUT


if __name__ == "__main__":
    print(build())
