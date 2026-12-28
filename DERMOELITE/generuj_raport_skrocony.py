#!/usr/bin/env python3
"""Raport skrócony audytu greenwashingu DermoElite (https://dermoelite.pl/).

Skład: build_short_report() z MOWI/generuj_raporty_mowi_com.py oraz
generuj_raport_skrocony.py. Treść: INSTRUKCJA_GENEROWANIA_RAPORTOW.md.
Stan witryny: 28 grudnia 2026 r.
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

DERMO = Path(__file__).resolve().parent
SHOT = DERMO / "zrzut_dermoelite_pl.png"
LOGO_FALLBACK = ROOT / "IMPEL" / "esg_logo_white.png"
OUT = DERMO / "Raport_Skrocony_Audytu_Greenwashingu_DermoElite.docx"
AUDIT_DATE = "28 grudnia 2026 r."

CASES = [
    {
        "no": "01",
        "title": "Produkty DermaQuest przedstawione jako bezpieczne dla planety",
        "short_claim": "Filozofia marki: produkty jak najbardziej naturalne i bezpieczne, także dla naszej planety",
        "short_basis": "UPNPR art. 5 ust. 1 i ust. 2 pkt 2; UZNK art. 16 ust. 1 pkt 2 i ust. 2; rozp. 1223/2009 art. 20; rozp. 655/2013",
        "case_basis": (
            "Art. 5 ust. 1, ust. 2 pkt 2 i ust. 3 pkt 2 ustawy z 23 sierpnia 2007 r. o przeciwdziałaniu "
            "nieuczciwym praktykom rynkowym (Dz.U. z 2023 r. poz. 845); art. 16 ust. 1 pkt 2 i ust. 2 ustawy "
            "z 16 kwietnia 1993 r. o zwalczaniu nieuczciwej konkurencji (Dz.U. z 2026 r. poz. 85); art. 20 ust. 1 "
            "rozporządzenia (WE) nr 1223/2009 oraz załącznik do rozporządzenia Komisji (UE) nr 655/2013, "
            "kryteria dowodów i zgodności ze stanem faktycznym. Od 27 września 2027 r. ten sam przekaz wchodzi "
            "dodatkowo w przyszły standard EmpCo dla ogólnego hasła środowiskowego. W dniu audytu nie jest to "
            "naruszenie krajowej czarnej listy"
        ),
        "risk": "WYSOKIE",
        "issue": "Hasło przypisuje produktom bezpieczeństwo dla planety. Strona nie podaje zakresu, wskaźnika ani certyfikatu. Strona marki wiąże dbałość o środowisko z brakiem parabenów i z brakiem testów na zwierzętach.",
        "quotes": [
            "„Jej filozofia opiera się na tworzeniu produktów jak najbardziej naturalnych i bezpiecznych (także dla naszej planety), a jednocześnie w 100% skutecznych.”",
            "„Dbając o bezpieczeństwo i środowisko, formuły kosmetyków nie zawierają parabenów, jak również nigdy nie były testowane na zwierzętach.”",
        ],
        "assessment": [
            "Czytelnik strony https://dermoelite.pl/dermaquest/ odnosi wrażenie, że dermokosmetyki DermaQuest są bezpieczne dla planety, a więc że ich wytwarzanie albo stosowanie nie szkodzi środowisku.",
            "Hasło nie wskazuje, czego ta korzyść dotyczy: składu, opakowania, zakładu, transportu ani odpadu. Nie podaje roku, wskaźnika ani certyfikatu. W tym samym akapicie stoją peptydy, witaminy, kwasy i ekstrakty roślinne, bez związku z wpływem na środowisko.",
            "Oświadczenie o kosmetyku nie może przypisywać produktowi cechy, której nie wykazano. Twierdzenie środowiskowe, które może skłonić odbiorcę do wyboru marki, wymaga zakresu i dowodu w tym samym przekazie. Samo słowo „naturalne” tego zakresu nie daje.",
            "Przycisk „Odwiedź stronę internetową marki” prowadzi do https://dermaquest.pl/. Tam dbałość o środowisko uzasadniono brakiem parabenów i brakiem testów na zwierzętach. Żadne z tych zdań nie opisuje wpływu produktu na planetę. Brak numeru certyfikatu w akapicie sam nie przesądza o naruszeniu. Przesądza brak jakiegokolwiek zakresu korzyści środowiskowej przy haśle o planecie. Wyrok Trybunału z 19 grudnia 2013 r., C-281/12, Trento Sviluppo, obejmuje decyzję o wejściu na stronę oferty. Wyrok nie dotyczy DermoElite. Wyrok Sądu Najwyższego z 4 marca 2014 r., III SK 34/13, dotyczy reklamy telekomunikacyjnej i pokazuje, że dominujące hasło ocenia się według odbioru, a nie według późniejszego dopisku. Od 27 września 2027 r. ogólne hasło o bezpieczeństwie dla planety trzeba będzie zestawić z przyszłym standardem ogólnego twierdzenia środowiskowego.",
        ],
        "remediation": (
            "Ze strony https://dermoelite.pl/dermaquest/ zdjąć zwrot „bezpiecznych (także dla naszej planety)” oraz „w 100% skutecznych”, dopóki nie ma dowodu skuteczności dla nazwanego produktu. "
            "Jeżeli komunikacja środowiskowa zostaje, podać w tym samym miejscu, czego dotyczy: nazwanego opakowania, udziału recyklatu, zakładu albo certyfikatu, z rokiem i zakresem. "
            "Na https://dermaquest.pl/ nie uzasadniać dbałości o środowisko samym brakiem parabenów ani brakiem testów na zwierzętach. "
            "Oznaczenia, że produktu nie testowano na zwierzętach, używać tylko przy spełnieniu art. 20 ust. 3 rozporządzenia (WE) nr 1223/2009 i nie łączyć go z hasłem o planecie."
        ),
        "allowed": (
            "„Dermokosmetyki DermaQuest zawierają substancje wskazane w składzie danego preparatu, w tym peptydy, witaminy, kwasy i ekstrakty roślinne. "
            "Strona nie przypisuje tym produktom korzyści dla środowiska.”"
        ),
        "card": (
            "Strona https://dermoelite.pl/dermaquest/ opisuje filozofię marki jako tworzenie produktów jak najbardziej naturalnych i bezpiecznych, także dla naszej planety. "
            "Hasło nie podaje zakresu, wskaźnika ani certyfikatu. Strona https://dermaquest.pl/ wiąże dbałość o środowisko z brakiem parabenów i z brakiem testów na zwierzętach."
        ),
    },
    {
        "no": "02",
        "title": "Suplement PlantYourDay opisany jako w 100% organiczny",
        "short_claim": "PlantYourDay: produkt w 100% naturalny oraz organiczny; organiczne białko grochu i nasiona dyni",
        "short_basis": "Rozp. (UE) 2018/848 art. 30 i art. 32; UPNPR art. 5 i 6",
        "risk": "WYSOKIE",
        "issue": "Żywność opisano jako w 100% organiczną. Strona nie podaje certyfikatu, kodu jednostki ani udziału składników ekologicznych. Część składników nie jest nazwana organicznymi.",
        "card": (
            "Na https://hushandhush.pl/sklep/plantyourday/ przy łusce babki jajowatej stoi zdanie, że produkt jest w 100% naturalny oraz organiczny. "
            "FAQ nazywa organicznymi białko grochu i nasiona dyni. Strona nie pokazuje logo produkcji ekologicznej ani kodu jednostki certyfikującej. "
            "Dla żywności termin odnoszący się do produkcji ekologicznej wolno stosować tylko przy zgodności z rozporządzeniem (UE) 2018/848."
        ),
    },
    {
        "no": "03",
        "title": "Szklana butelka nazwana opakowaniem ekologicznym",
        "short_claim": "Ekologiczne opakowanie odzwierciedla dbałość marki o środowisko",
        "short_basis": "UPNPR art. 5 ust. 1 i art. 6 ust. 1; rozp. 1223/2009 art. 20; rozp. 655/2013",
        "risk": "WYSOKIE",
        "issue": "Szklaną butelkę z pipetą nazwano opakowaniem ekologicznym i dowodem dbałości marki o środowisko. Nie podano recyklatu, zbiórki ani zakresu tej korzyści.",
        "card": (
            "Na https://dermocity.com/produkt/phloretin-c-serum-30-ml/ oraz przy Copper Multipeptide Serum szklaną butelkę z pipetą opisano jako opakowanie ekologiczne, które odzwierciedla dbałość marki o środowisko. "
            "Opis podaje dozowanie i ochronę składników przed utlenianiem. Nie podaje udziału szkła z recyklingu, zasad zbiórki ani certyfikatu. "
            "Dystrybutorem wskazanym na karcie jest DermoElite Sp. z o.o."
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
    props.subject = "Raport skrócony audytu ryzyk greenwashingu — DermoElite (dermoelite.pl)"
    props.title = "Raport skrócony audytu ryzyk greenwashingu — DermoElite"
    props.comments = "ESG Institute · esginstitute.eu · raport skrócony · 28 grudnia 2026 r."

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
    if logo_path is None or not logo_path.exists():
        logo_path = LOGO_FALLBACK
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
    _run(rp2.add_run("DERMOELITE"), 8, True, False, WHITE)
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
    _run(fp.add_run("ESG Institute Sp. z o.o.   ·   esginstitute.eu   ·   raport skrócony   ·   DermoElite"), 8, False, False, MUTED)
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
        "Audyt Ryzyk Greenwashingu: DERMOELITE",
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
        "Raport skrócony. Weryfikacja publicznej witryny https://dermoelite.pl/ oraz stron marek otwieranych z jej menu, stan na 28 grudnia 2026 r. "
        "Werdykt opiera się na ustawie o przeciwdziałaniu nieuczciwym praktykom rynkowym, ustawie o zwalczaniu nieuczciwej konkurencji, rozporządzeniu (WE) nr 1223/2009, rozporządzeniu (UE) nr 655/2013 i rozporządzeniu (UE) 2018/848. "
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
            "Strona główna https://dermoelite.pl/ z 28 grudnia 2026 r. Witryna przedstawia DermoElite jako dystrybutora marek dla profesjonalistów branży beauty i otwiera przekaz hasłem o filozofii piękna skóry."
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
            "DermoElite Sp. z o.o., ul. Grójecka 194/U12, 02-390 Warszawa, NIP 7010995181, KRS 0000856786. "
            "Założyciele podani na stronie: Paulina Mełgałw i Ernest Mełgałw. Druga siedziba szkoleniowa: ul. Walońska 19/U1, 50-413 Wrocław.",
        ),
        (
            "Przedmiot audytu",
            "Witryna https://dermoelite.pl/: strona główna, mapa wp-sitemap.xml, /o-nas/, /nasze-marki/, /dermaquest/, /dermomedica/, /hushhush/, /osmosis-beauty/, /lira-clinical/, /szkolenia/, /dofinansowania/, /kontakt/, /pr/. "
            "Menu prowadzi też do https://new.dermoelite.pl/, https://dermaquest.pl/, https://pl.dermomedica.us/, https://hushandhush.pl/, https://osmosisbeauty.pl/, https://liraclinical.pl/ oraz https://szkoleniakosmetyczne.pro/. "
            "Otwarto karty https://dermocity.com/produkt/phloretin-c-serum-30-ml/ i Copper Multipeptide Serum, katalog Osmosis z sierpnia 2024 r. oraz formularz reklamacyjny PDF. "
            "Rozdziały rozstrzygające: filozofia DermaQuest, karta PlantYourDay, opis opakowania serum. Przyciski „Regulamin” i „Polityka prywatności” w stopce prowadzą do pustego odsyłacza. Adres /kariera/ zwrócił brak strony.",
        ),
        (
            "Sektor działalności",
            "Dystrybucja i sprzedaż kosmeceutyków, nutraceutyków oraz urządzeń dla gabinetów. Showroom i sklep Dermocity sprzedają produkty także klientowi detalicznemu.",
        ),
        (
            "Reżim prawny",
            "Prawo obowiązujące: ustawa o przeciwdziałaniu nieuczciwym praktykom rynkowym (Dz.U. z 2023 r. poz. 845), art. 5 i 6; ustawa o zwalczaniu nieuczciwej konkurencji (Dz.U. z 2026 r. poz. 85), art. 16; ustawa o ochronie konkurencji i konsumentów (Dz.U. z 2025 r. poz. 1714), art. 24 i art. 106 ust. 1 pkt 4; rozporządzenie (WE) nr 1223/2009 art. 18 i 20; rozporządzenie (UE) nr 655/2013; rozporządzenie (UE) 2018/848 art. 2, 30 i 32. "
            "Ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) wchodzi w życie 27 września 2027 r. W dniu audytu czarna lista EmpCo nie jest prawem polskim.",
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
                "Witryna i strony marek otwierane z jej menu przypisują produktom korzyść środowiskową bez zakresu i bez dowodu. "
                "Hasło o bezpieczeństwie dla planety, zdanie o produkcie w 100% organicznym oraz nazwanie szklanej butelki opakowaniem ekologicznym mogą wpłynąć na wybór marki albo zakup w sklepie detalicznym. "
                "Rozstrzygają art. 5 ustawy o przeciwdziałaniu nieuczciwym praktykom rynkowym, art. 16 ustawy o zwalczaniu nieuczciwej konkurencji, art. 20 rozporządzenia kosmetycznego oraz, przy suplemencie, art. 30 rozporządzenia o produkcji ekologicznej.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
            (
                "Należy rozdzielić dwie daty regulacyjne. Art. 4 ust. 1 dyrektywy (UE) 2024/825 wyznaczył 27 września 2026 r. dla stosowania transpozycji w państwach Unii, natomiast polska ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) wchodzi w życie 27 września 2027 r. "
                "W dniu audytu czarna lista EmpCo opisuje przyszły standard i nie stanowi jeszcze naruszenia krajowej czarnej listy. Ogólne hasło o planecie i nazwa linii BIO zbliżają się do tego standardu. Same nie dają werdyktu.",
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
        "DermoElite Sp. z o.o. przedstawia się jako wyłączny dystrybutor marek DermaQuest, Nanofrax, Osmosis Beauty, Hush & Hush i Lira Clinical oraz jako twórca marki Dermomedica Cosmeceuticals. "
        "Strona główna kieruje przekaz do profesjonalistów branży beauty. Strona „O nas” podaje, że w showroomie można kupić produkty detaliczne, a sklep Dermocity sprzedaje te same marki klientowi końcowemu. "
        "Dlatego oceniono zarówno relację z gabinetem, jak i relację z konsumentem."
    )
    body(
        "Przegląd menu, stopki, mapy strony, podstron marek, sklepu, katalogu Osmosis i formularza reklamacyjnego wykazał trzy ustalenia, które rozstrzygają werdykt już na gruncie prawa obowiązującego: hasło o bezpieczeństwie dla planety, opis suplementu jako w 100% organicznego oraz nazwanie szklanej butelki opakowaniem ekologicznym. "
        "Linia BIO marki Lira Clinical, zdanie o dziesięciu organicznych olejach przy zabiegu Lipid Control oraz korzyść „Organiczne + wegańskie” przy PRO Lite Serum zostają w raporcie pełnym. "
        "Od 27 września 2027 r. ogólne hasła środowiskowe wejdą dodatkowo w standard dyrektywy (UE) 2024/825."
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
        "Zestawienie prezentuje 3 kluczowe ryzyka spośród ustaleń audytu witryny dermoelite.pl i stron otwieranych z jej menu (stan na 28 grudnia 2026 r.).",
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
            (case0["risk"].lower() + ".", True, False, WARNING, "pl-PL"),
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
                "Pełny raport rozwija dalsze ustalenia: linię BIO marki Lira Clinical, w której nazwa produktu zaczyna się od „BIO”, a wykaz składników BIO Hydra C Serum obejmuje dimethicone i phenoxyethanol przy jednym składniku opisanym jako certyfikowany organiczny aloes; zdanie zabiegu Lipid Control o dziesięciu organicznych olejach bez wskazania certyfikacji; korzyść „Organiczne + wegańskie” przy PRO Lite Serum, którego wykaz składników zawiera PEG-8 dimethicone i phenoxyethanol. "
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
