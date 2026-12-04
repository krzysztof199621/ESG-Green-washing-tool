#!/usr/bin/env python3
"""Raport skrócony audytu greenwashingu Grupy Impel (https://impel.pl/).

Skład: build_short_report() z MOWI/generuj_raporty_mowi_com.py oraz
generuj_raport_skrocony.py. Treść: INSTRUKCJA_GENEROWANIA_RAPORTOW.md.
Stan witryny: 3 grudnia 2026 r.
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
    DANGER,
    DARK,
    MUTED,
    NAVY,
    PAGE_W,
    WARNING,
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
    _no_snap,
    _p_border_bottom,
    _row_height,
    _run,
    _shd,
    _widow,
)
from sklad_raportu import VERDICT_RED, default_logo

IMPEL = Path(__file__).resolve().parent
SHOT = IMPEL / "zrzut_impel_pl.png"
OUT = IMPEL / "Raport_Skrocony_Audytu_Greenwashingu_Grupa_Impel.docx"
AUDIT_DATE = "3 grudnia 2026 r."

CASES = [
    {
        "no": "01",
        "title": "Zezwolenie EU Ecolabel przedstawione jako wyłączny certyfikat całej usługi utrzymania czystości",
        "short_claim": "Jedyna firma usługowa z certyfikatami EU Ecolabel i EcoVadis dla utrzymania czystości",
        "short_basis": "Rozp. (WE) 66/2010 art. 9 i 10; dec. (UE) 2018/680 art. 3 ust. 2; UZNK art. 14 i 16; UPNPR art. 5 i 6",
        "case_basis": (
            "Rozporządzenie (WE) nr 66/2010 art. 9 ust. 2 i 11 oraz art. 10 ust. 1; decyzja Komisji (UE) 2018/680 "
            "art. 1 ust. 3 i art. 3 ust. 2; art. 14 ust. 1 i ust. 3 pkt 4 oraz art. 16 ust. 1 pkt 2 i ust. 3 ustawy "
            "z 16 kwietnia 1993 r. o zwalczaniu nieuczciwej konkurencji (Dz.U. z 2026 r. poz. 85); art. 5 ust. 1 "
            "i ust. 3 pkt 2 i 6 oraz art. 6 ust. 1 ustawy z 23 sierpnia 2007 r. o przeciwdziałaniu nieuczciwym "
            "praktykom rynkowym (Dz.U. z 2023 r. poz. 845). Od 27 września 2027 r. ten sam przekaz wchodzi dodatkowo "
            "w przyszły standard EmpCo dla ogólnego hasła środowiskowego i dla hasła o całej usłudze opartego na jej "
            "części. W dniu audytu nie jest to naruszenie krajowej czarnej listy"
        ),
        "risk": "BARDZO WYSOKIE",
        "issue": "Zezwolenie obejmuje wycinek usługi Działu Kontraktów EKO, bez dezynfekcji. Raport grupy nazywa ją drugą, nie jedyną. EcoVadis jest oceną spółki, nie certyfikatem usługi.",
        "quotes": [
            "„Jesteśmy jedyną firmą usługową posiadającą certyfikaty EU Ecolabel oraz Ecovadis dla usług utrzymania czystości.”",
            "„Wśród rozwiązań, które możemy zrealizować w Twojej firmie lub instytucji są także usługi DDD, czyli profesjonalna dezynfekcja, deratyzacja i dezynsekcja.”",
            "„Utrzymanie czystości w obiektach handlowych oraz biurowych wyłączając dezynfekcję oraz aromatyzację realizowane przez Dział Kontraktów EKO. (…) Ważny od 16.07.2025 r. do 31.12.2027 r. (…) Niniejszy certyfikat jest ważny wyłącznie z umową nr: PL/052/002.”",
            "„Grupa Impel jest drugą firmą w Polsce z branży usług utrzymania czystości, która legitymuje się tym certyfikatem.”",
        ],
        "assessment": [
            "Czytelnik strony https://czystosc.impel.pl/ odnosi wrażenie, że utrzymanie czystości oferowane przez Grupę Impel jest jedyną w Polsce usługą z certyfikatem EU Ecolabel i z certyfikatem EcoVadis.",
            "Pogrubione zdanie nie podaje numeru zezwolenia, dat ważności, spółki ani działu. Nie wskazuje też, że znak dotyczy obiektów handlowych i biurowych. Ta sama strona sprzedaje dezynfekcję, deratyzację i dezynsekcję.",
            "Oznakowania ekologicznego UE wolno używać przy usłudze, która dostała zezwolenie, i w materiałach tej usługi. Innej usługi, w tym dezynfekcji i innego sprzątania, nie przedstawia się jako objętej tym znakiem. Reklama, która nazywa własną usługę jedyną certyfikowaną, wprowadza klienta w błąd co do oznaczenia i może wpłynąć na wybór wykonawcy.",
            "Zezwolenie nr PL/052/002, ważne od 16 lipca 2025 r. do 31 grudnia 2027 r., obejmuje utrzymanie czystości w obiektach handlowych i biurowych, bez dezynfekcji i aromatyzacji, realizowane przez Dział Kontraktów EKO spółki Impel Facility Services Sp. z o.o. Raport ESG 2025 nazywa grupę drugą firmą w Polsce z tym certyfikatem, nie jedyną. Na stronie EcoVadis srebrny medal jest oceną spółki Impel Facility Services, a nie certyfikatem usługi sprzątania. Odesłanie „Zobacz więcej” do strony standardów jakości nie poprawia pogrubionego zdania.",
        ],
        "remediation": (
            "Ze strony https://czystosc.impel.pl/ należy zdjąć zdanie o jedynej firmie z certyfikatami EU Ecolabel oraz EcoVadis. "
            "Znaku nie stawia się przy dezynfekcji, deratyzacji, dezynsekcji, sprzątaniu hal produkcyjnych, terenach zewnętrznych ani przy ogólnej ofercie utrzymania czystości. "
            "Jeżeli zezwolenie zostaje w komunikacji, stoi wyłącznie przy usłudze Działu Kontraktów EKO i w brzmieniu wzoru poniżej. "
            "Medalu EcoVadis nie nazywa się certyfikatem usługi sprzątania. "
            "W raporcie ESG numer zezwolenia doprowadza się do umowy PL/052/002. Certyfikat PL/052/002/001-1 dotyczy obiektu mBank, a certyfikat główny ma numer PL/052/002/005-1. "
            "Pozycji „jedyna” albo „druga” nie publikuje się bez daty i źródła zestawienia."
        ),
        "allowed": (
            "Utrzymanie czystości w obiektach handlowych i biurowych, bez dezynfekcji i aromatyzacji, realizowane przez Dział Kontraktów EKO spółki Impel Facility Services Sp. z o.o., jest objęte zezwoleniem EU Ecolabel nr PL/052/002 ważnym od 16 lipca 2025 r. do 31 grudnia 2027 r. Wykaz obiektów znajduje się w załącznikach do certyfikatów opublikowanych na stronie standardów jakości. Impel Facility Services Sp. z o.o. ma srebrny medal w ratingu EcoVadis."
        ),
        "card": (
            "Strona czystości nazywa grupę jedyną firmą usługową z certyfikatami EU Ecolabel i EcoVadis dla utrzymania czystości. "
            "Zezwolenie PL/052/002, ważne do 31 grudnia 2027 r., obejmuje obiekty handlowe i biurowe Działu Kontraktów EKO, bez dezynfekcji i aromatyzacji. "
            "Raport ESG 2025 nazywa grupę drugą firmą z tym certyfikatem. Ta sama strona sprzedaje usługi DDD."
        ),
    },
    {
        "no": "02",
        "title": "Liczby emisji i cel obniżenia o 20% do 2030 r. sprzeczne z raportem ESG",
        "short_claim": "Emisje spółek i cel obniżenia o 20% do 2030 r. wobec roku bazowego 2025",
        "short_basis": "UZNK art. 14 ust. 1 i ust. 3 pkt 3; UPNPR art. 5 ust. 1 i ust. 2 pkt 1",
        "case_basis": "",
        "risk": "BARDZO WYSOKIE",
        "issue": "Liczby podane jako pochodzące z raportu nie występują w tabeli 4. Raport stwierdza brak celów łagodzenia zmiany klimatu.",
        "quotes": [],
        "assessment": [],
        "remediation": "",
        "allowed": "",
        "card": (
            "Przy Impel Facility Services strona EcoVadis podaje za 2024 r. zakres 1: 2 065 tCO2e i zakres 2: 1 477 tCO2e oraz cel obniżenia o 20% do 2030 r. wobec roku 2025. "
            "Przy Praxima Krakpol podaje 6 501,59 tCO2e i redukcję o 1 300 tCO2e. Tabeli 4 raportu ESG 2025 tych liczb nie zawiera. "
            "Dla Grupy Impel zakres 1 wynosi 16 730,0 MgCO2e, a zakres 2 location-based wynosi 10 798,1 MgCO2e. MgCO2e i tCO2e oznaczają tę samą tonę. "
            "W rozdziale E1-4 raport stwierdza, że grupa nie posiada celów łagodzenia zmiany klimatu."
        ),
    },
    {
        "no": "03",
        "title": "„Usługi przyjazne środowisku” jako cecha całej oferty sprzątania",
        "short_claim": "Środki bezpieczne dla środowiska jako cecha wyróżniająca całe sprzątanie",
        "short_basis": "UZNK art. 16 ust. 1 pkt 2 i ust. 2; UPNPR art. 5 ust. 1 i art. 6 ust. 1",
        "case_basis": "",
        "risk": "WYSOKIE",
        "issue": "Hasło wyróżnia cały outsourcing. Potwierdzona chemia o niższym oddziaływaniu dotyczy zezwolenia EU Ecolabel dla części obiektów.",
        "quotes": [],
        "assessment": [],
        "remediation": "",
        "allowed": "",
        "card": (
            "Strona główna wymienia „Usługi przyjazne środowisku” wśród cech wyróżniających outsourcing i zapowiada, że w usługach sprzątania wykorzystane zostaną środki bezpieczne dla środowiska. "
            "Zdanie nie wskazuje spółki, roku, udziału usług ani zezwolenia. "
            "Kryterium chemii o obniżonym oddziaływaniu, opisane w raporcie ESG przy zezwoleniu EU Ecolabel, dotyczy usługi Działu Kontraktów EKO w obiektach handlowych i biurowych, a nie całej oferty sprzątania."
        ),
    },
]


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
    props.subject = "Raport skrócony audytu ryzyk greenwashingu — Grupa Impel (impel.pl)"
    props.title = "Raport skrócony audytu ryzyk greenwashingu — Grupa Impel"
    props.comments = "ESG Institute · esginstitute.eu · raport skrócony · 3 grudnia 2026 r."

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

    def rich(parts, size=10.5, before=0, after=8, align="left", keep_next=False, keep_lines=False, space=1.15):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.line_spacing = space
        _widow(paragraph, keep_next, keep_lines, False)
        for text, bold, italic, color, lang in parts:
            _run(paragraph.add_run(text), size, bold, italic, color, lang=lang)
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

    def label(text):
        return para(text, size=9, bold=True, color=BLUE, before=12, after=5, keep_next=True, keep_lines=True, tracking=32)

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
                _no_snap(p)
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
    _run(rp2.add_run("GRUPA IMPEL"), 8, True, False, WHITE)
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
    _run(fp.add_run("ESG Institute Sp. z o.o.   ·   esginstitute.eu   ·   raport skrócony   ·   Grupa Impel"), 8, False, False, MUTED)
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
        "Audyt Ryzyk Greenwashingu: GRUPA IMPEL",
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
        "Raport skrócony. Weryfikacja publicznej witryny https://impel.pl/ oraz powiązanej strony usługi czystości, stan na 3 grudnia 2026 r. "
        "Werdykt opiera się na rozporządzeniu (WE) nr 66/2010, decyzji Komisji (UE) 2018/680, ustawie o zwalczaniu nieuczciwej konkurencji i ustawie o przeciwdziałaniu nieuczciwym praktykom rynkowym. "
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
            "Strona główna https://impel.pl/ z 3 grudnia 2026 r. Witryna przedstawia Grupę Impel jako firmę outsourcingową dla biznesu i otwiera przekaz hasłem „Napędza nas technologia”."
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
            "Impel S.A., ul. A. Słonimskiego 1, 50-304 Wrocław, KRS 0000004185, NIP 899-01-06-769. Spółka posiadająca status dużego przedsiębiorcy. Komunikacja prowadzona jest jako Grupa Impel.",
        ),
        (
            "Przedmiot audytu",
            "Witryna https://impel.pl/ (strona główna, mapa strony, /esg/, /esg/raport-esg/, /esg/strategia/, /esg/dzialania/, /esg/zrownowazony-lancuch-wartosci/, /esg/polityki/, /esg/ecovadis/, /esg/organizacje/, /jak-dzialamy/standardy-jakosci/, /o-nas/grupa-impel/) oraz https://czystosc.impel.pl/. "
            "Pliki: ESG_Impel_raport_2025.pdf (rozdziały E1, w tym E1-3, E1-4, E1-5, E1-6 i tabela 4 emisji za 2025 r.), Polityka środowiskowa GI/POL/2025/07, certyfikat główny EU Ecolabel PL/052/002/005-1, certyfikaty obiektowe PL/052/002/001-1 (mBank) i PL/052/002/006 (Smyk), certyfikaty ISO 14001 Climbex Sp. z o.o. oraz Impel Rental Sp. z o.o. i Praxima Krakpol Sp. z o.o.",
        ),
        (
            "Sektor działalności",
            "Outsourcing usług dla firm i instytucji: utrzymanie czystości, bezpieczeństwo, serwis techniczny, catering, BHP i obsługa procesów biznesowych.",
        ),
        (
            "Reżim prawny",
            "Prawo obowiązujące: rozporządzenie (WE) nr 66/2010; decyzja Komisji (UE) 2018/680; ustawa o zwalczaniu nieuczciwej konkurencji (Dz.U. z 2026 r. poz. 85); ustawa o przeciwdziałaniu nieuczciwym praktykom rynkowym (Dz.U. z 2023 r. poz. 845). "
            "Ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) wchodzi w życie 27 września 2027 r. W dniu audytu czarna lista EmpCo nie jest jeszcze prawem polskim.",
        ),
        ("Data audytu", AUDIT_DATE),
        ("Werdykt operacyjny", VERDICT_RED),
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
        _run(pv.add_run(m_val), 8.5, last, False, DANGER if last else DARK)
        _cant_split(meta_table.rows[i])

    start_page()
    band(
        "FDF2F4",
        "BE123C",
        [
            ("Werdykt. " + VERDICT_RED + ".", 12, True, False, NAVY, "pl-PL"),
            (
                "Witryna https://impel.pl/ oraz strona usługi czystości wprowadzają klienta w błąd co do zakresu zezwolenia EU Ecolabel i co do emisji grupy. "
                "Oferta jest kierowana do firm i instytucji, więc rozstrzyga ustawa o zwalczaniu nieuczciwej konkurencji, razem z rozporządzeniem (WE) nr 66/2010 i decyzją Komisji (UE) 2018/680. "
                "Ten sam tekst stoi na stronach publicznych, a formularz kontaktu przewiduje także osobę fizyczną, dlatego przekaz oceniono również na art. 5 i 6 ustawy o przeciwdziałaniu nieuczciwym praktykom rynkowym.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
            (
                "Należy rozdzielić dwie daty regulacyjne. Art. 4 ust. 1 dyrektywy (UE) 2024/825 wyznaczył 27 września 2026 r. dla stosowania transpozycji w państwach UE, natomiast polska ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) wchodzi w życie 27 września 2027 r. "
                "W dniu audytu czarna lista EmpCo opisuje przyszły standard i nie stanowi jeszcze naruszenia krajowej czarnej listy. Cel obniżenia emisji o 20% jest już dziś sprzeczny z raportem ESG, który stwierdza brak celów klimatycznych.",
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
        "Impel S.A. z siedzibą we Wrocławiu komunikuje się jako Grupa Impel i świadczy outsourcing dla firm i instytucji: utrzymanie czystości, bezpieczeństwo, serwis techniczny, catering, BHP oraz obsługę procesów. "
        "Na stronie głównej zrównoważenie jest jedną z czterech cech wyróżniających ofertę. Osobna witryna czystości oraz zakładka ESG rozwijają certyfikaty, ślad węglowy i cele."
    )
    body(
        "Przegląd menu, stopki, mapy strony, podstron ESG, polityk, certyfikatów i raportu ESG 2025 wykazał pięć ustaleń. "
        "Trzy z nich rozstrzygają o wysokim ryzyku już na gruncie prawa obowiązującego: zakres zezwolenia EU Ecolabel, liczby emisji wraz z celem dekarbonizacji oraz zapowiedź środków bezpiecznych dla środowiska przy całej usłudze sprzątania. "
        "Od 27 września 2027 r. ogólne hasła środowiskowe i zapowiedź przyszłej efektywności wejdą dodatkowo w standard dyrektywy (UE) 2024/825."
    )

    heading("2", "Ustalenia")
    headers = ["ID", "Analizowane twierdzenie", "Podstawa prawna", "Ryzyko", "Istota"]
    col_w = [1.0, 4.35, 3.85, 2.85, 4.95]
    sum_table = doc.add_table(rows=1 + len(CASES), cols=5)
    _lock(sum_table, col_w)
    _nil_table_borders(sum_table)
    for c_idx, head in enumerate(headers):
        cell = sum_table.rows[0].cells[c_idx]
        _shd(cell, "08181F")
        _mar(cell, 70, 70, 70, 70)
        _borders(cell, "08181F", "4", "4", "08181F")
        p = _cell_p(cell)
        if c_idx in (0, 3):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p.add_run(head), 8, True, False, WHITE)
    risk_color = {"BARDZO WYSOKIE": DANGER, "WYSOKIE": WARNING}
    for r_idx, c_item in enumerate(CASES):
        bg = "FFFFFF" if r_idx % 2 == 0 else "F7F9FC"
        row_vals = (c_item["no"], c_item["short_claim"], c_item["short_basis"], c_item["risk"], c_item["issue"])
        for c_idx, val in enumerate(row_vals):
            cell = sum_table.rows[r_idx + 1].cells[c_idx]
            _shd(cell, bg)
            _mar(cell, 70, 70, 70, 70)
            _borders(cell, "E4E8EC", "4")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = _cell_p(cell)
            p.paragraph_format.line_spacing = 1.12
            if c_idx in (0, 3):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if c_idx == 0:
                _run(p.add_run(val), 8.5, True, False, NAVY)
            elif c_idx == 3:
                _run(p.add_run(val), 8, True, False, risk_color.get(val, DARK))
            else:
                _run(p.add_run(val), 8, False, False, DARK)
        _cant_split(sum_table.rows[r_idx + 1])
    _cant_split(sum_table.rows[0])
    sum_table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))

    para(
        "Zestawienie prezentuje 3 kluczowe ryzyka spośród 5 ustaleń audytu witryny impel.pl i powiązanych stron usługi (stan na 3 grudnia 2026 r.).",
        size=10,
        italic=True,
        color=MUTED,
        before=10,
        after=2,
    )

    heading("3", "Szczegóły przypadków", new_page=True)
    case0 = CASES[0]
    para(
        "Przypadek " + case0["no"] + ".  " + case0["title"],
        size=13,
        bold=True,
        color=NAVY,
        before=10,
        after=4,
        keep_next=True,
        keep_lines=True,
        space=1.08,
    )
    rich(
        [
            ("Ryzyko: ", False, False, MUTED, "pl-PL"),
            (case0["risk"].lower() + ".", True, False, DANGER, "pl-PL"),
        ],
        size=10.5,
        before=0,
        after=6,
        keep_next=True,
        keep_lines=True,
    )
    body("Podstawa prawna: " + case0["case_basis"] + ".", size=9.5, before=0, after=6, first=0, keep_lines=True)

    label("Cytat źródłowy")
    for quote in case0["quotes"]:
        band("F4F7FB", "2F8DBC", [(quote, 10, False, True, DARK, "pl-PL")], gap_after=5)

    label("Ocena prawna")
    for block in case0["assessment"]:
        body(block, before=1, after=7, keep_lines=True, first=0.75)

    naprawa = para(
        "Kierunek naprawy",
        size=14,
        bold=True,
        color=NAVY,
        before=0,
        after=8,
        keep_next=True,
        keep_lines=True,
        page_break=True,
        space=1.05,
    )
    _p_border_bottom(naprawa, "D5DDE3", "12", "8")
    body(case0["remediation"], before=4, after=8, keep_lines=True, first=0.75)

    label("Dozwolone sformułowanie")
    band("E8F0FA", "3A61B3", [(case0["allowed"], 10, False, True, DARK, "pl-PL")], gap_after=4)

    pozostale = para(
        "Pozostałe przypadki",
        size=14,
        bold=True,
        color=NAVY,
        before=0,
        after=10,
        keep_next=True,
        keep_lines=True,
        page_break=True,
        space=1.05,
    )
    _p_border_bottom(pozostale, "D5DDE3", "12", "8")
    for other in CASES[1:]:
        other_risk = DANGER if "BARDZO" in other["risk"] else WARNING
        band(
            "F7F9FC",
            "08181F",
            [
                (other["no"] + "     " + other["title"], 11, True, False, NAVY, "pl-PL"),
                ("Ryzyko: " + other["risk"].lower() + ".", 10, True, False, other_risk, "pl-PL"),
                (other["card"], 10, False, False, DARK, "pl-PL"),
            ],
            gap_after=8,
        )

    band(
        "F4F7FB",
        "3A61B3",
        [
            ("Reszta po zakupie pełnej wersji.", 11, True, False, NAVY, "pl-PL"),
            (
                "Pełny raport rozwija wszystkie 5 ustaleń. Dwa dalsze dotyczą certyfikatów ISO 14001 Climbex Sp. z o.o. (ważność do 14 lipca 2026 r.) oraz Impel Rental Sp. z o.o. i Praxima Krakpol Sp. z o.o. (ważność do 31 lipca 2026 r.), nadal udostępnianych 3 grudnia 2026 r. jako aktualny system zarządzania środowiskowego, oraz zdania raportu ESG o maszynach o ponad 7-krotnie niższym zużyciu wody niż tradycyjne maszyny, bez nazwy urządzenia, jednostki i roku. "
                "W pełnym raporcie są też ryzyka prawne i czterostopniowy harmonogram działań przed 27 września 2027 r.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
        ],
        gap_after=0,
    )

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT))
    return OUT


if __name__ == "__main__":
    print(build())
