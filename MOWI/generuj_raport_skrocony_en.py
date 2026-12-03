#!/usr/bin/env python3
"""English short report for MOWI ASA. Same composition as build_short_report()."""

from pathlib import Path
import sys

MOWI_DIR = Path(__file__).resolve().parent
ROOT = MOWI_DIR.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
if str(MOWI_DIR) not in sys.path:
    sys.path.insert(0, str(MOWI_DIR))

import docx
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

from sklad_raportu import DARK, MUTED, NAVY, WHITE, default_logo

import generuj_raporty_mowi_com as base

OUT_SHORT_EN = MOWI_DIR / "Raport_Skrocony_Audytu_Greenwashingu_MOWI_EN.docx"
LANG = "en-GB"
VERDICT = "High risk – suspension of publication and correction of the content are recommended"

CASE_01 = {
    "no": "01",
    "title": "Unlawful claims of disease prevention and of reduction of disease risk, and the non-specific term “superfood”",
    "short_claim": "Claims that omega-3 and salmon prevent cardiovascular disease, heart attack, stroke, psychiatric disease and cancer, and the slogan “superfood”",
    "short_basis": "Reg. (EU) 1169/2011 Art. 7(3)–(4); Reg. (EC) 1924/2006 Arts. 5, 6, 10 and 14; Reg. (EU) 432/2012; UPNPR Art. 5; UZNK Art. 16",
    "case_basis": (
        "Regulation (EU) No 1169/2011, Article 7(3) and (4); Regulation (EC) No 1924/2006, Articles 5, 6, 10(1) to (3) and Article 14(1)(a), "
        "read together with Commission Regulation (EU) No 432/2012; and, on a supplementary basis, Article 5(1) and Article 5(2), point 1, of the Act "
        "of 23 August 2007 on Counteracting Unfair Market Practices (Journal of Laws of 2023, item 845), Article 24 of the Act on Competition and "
        "Consumer Protection (Journal of Laws of 2025, item 1714), and Article 16(1), points 1 and 2, of the Act on Combating Unfair Competition "
        "(Journal of Laws of 2026, item 85)"
    ),
    "risk": "VERY HIGH",
    "issue": "Attributing to a food the properties of preventing disease and of reducing disease risk (cardiovascular disease, heart attack, stroke, cancer), with a reference to the FDA, and without the conditions required by Regulation (EU) No 432/2012.",
    "quotes": [
        "“Marine Omega-3 prevent development of cardio-vascular disease.”",
        "“Omega-3 fatty acids help to maintain healthy heart by lowering blood pressure, as well as reduce the risk of sudden death, heart attack, stroke 1,2,3 , and coronary heart disease 3,4”",
        "“They also possibly prevent psychiatric diseases, particularly cognitive decline in the elderly 5 .” and “Omega-3 fatty acids possibly prevent inflammation and reduce the risk of arthritis 5,6 .”",
        "“Salmon is a consumer favourite, a superfood, highly nutritious and promoted by nutritionists worldwide” and “A true superfood”",
    ],
    "assessment": [
        (
            "The assessment of health claims made for food is governed first by the sector-specific rules, as a special regime in relation to the general "
            "rules on unfair commercial practices. As the Court of Justice of the European Union held in its judgment of 10 September 2020, C-363/19, "
            "Konsumentombudsmannen v Mezina AB (a statement of the holding; the facts concerned health claims on food supplements, and the judgment does "
            "not concern Mowi ASA), the specific rules of Regulation (EC) No 1924/2006 take precedence over Directive 2005/29/EC, and health claims must "
            "be based on generally accepted scientific evidence and must meet the conditions of that Regulation. In addition, Article 7(3) and (4) of "
            "Regulation (EU) No 1169/2011 lays down an absolute prohibition on attributing to a food, in its labelling, presentation or advertising, the "
            "property of preventing or treating human disease, or on referring to such properties. The wording “prevent development of cardio-vascular "
            "disease”, “possibly prevent psychiatric diseases” and “possibly prevent inflammation”, and the suggestion that the incidence of hypertension "
            "and of certain types of cancer is reduced, breach that prohibition directly."
        ),
        (
            "A second layer of the breach consists of unauthorised reduction-of-disease-risk claims within the meaning of Article 14(1)(a) of Regulation "
            "(EC) No 1924/2006 (“reduce the risk of sudden death, heart attack, stroke, and coronary heart disease”, “reduce the risk of arthritis”). In "
            "the European Union, every reduction-of-disease-risk claim requires an individual authorisation from the European Commission after a scientific "
            "assessment by EFSA, and the reference in footnote 4 to the United States FDA “qualified health claims” does not make such a message lawful "
            "on the Union market. The claim of “lowering blood pressure” also goes beyond the wording of the claim authorised in Commission Regulation "
            "(EU) No 432/2012 (“EPA and DHA contribute to the maintenance of normal blood pressure”). For the blood-pressure claim, the Union list requires "
            "a daily intake of as much as 3 g of EPA and DHA, the mandatory statements to the consumer, and the exclusion of food intended for children. "
            "A 100 g portion of Mowi salmon contains, according to the table on the same page, 1.3 g of EPA and DHA, and the page does not carry the "
            "mandatory information under Article 10(2) of Regulation No 1924/2006 on the importance of a varied and balanced diet and on the quantity "
            "required to obtain the claimed effect."
        ),
        (
            "The term “superfood”, used both on the products page and on the health page, is a general, non-specific reference to health benefits within "
            "the meaning of Article 10(3) of Regulation (EC) No 1924/2006. As follows from the judgment of the Court of Justice of 30 January 2020, "
            "C-524/18, Dr. Willmar Schwabe v Queisser Pharma (a statement of the holding; the case concerned the relationship between a general slogan "
            "on the front of the pack and a specific claim on the back, and the judgment does not concern Mowi ASA), a general word is not absolutely "
            "prohibited, but it is permissible only where it is accompanied by a clearly associated specific health claim from the Union list. On the "
            "Mowi page, the words “A true superfood” introduce precisely a list of unauthorised disease claims and of conditions that are not met, which "
            "makes that use unlawful. By analogy, in Polish case law the Regional Court in Łódź, 10th Commercial Division, in its judgment of 5 September "
            "2014, X GC 1024/13 (a statement of the holding by analogy with a message about a food supplement; the date of 19 September 2014 in the SAOS "
            "database is the date of publication of the reasoning, and the judgment does not concern Mowi ASA), distinguished firm assurances of combating "
            "disease from permissible information about a supporting effect."
        ),
    ],
    "remediation": (
        "All wording on /products/taste-health/, /products/ and /sustainability/ that refers to preventing cardiovascular disease or to reducing the risk "
        "of heart attack, stroke, sudden death, psychiatric disease, arthritis, obesity or cancer, together with the references to United States FDA "
        "practice, should be removed without delay. The “superfood” slogan should either be dropped or linked directly, and only, to claims authorised "
        "under Regulation (EU) No 432/2012, in particular those on the normal function of the heart at the threshold of 250 mg of EPA and DHA a day, "
        "supplemented by the mandatory statements under Article 10(2) of Regulation No 1924/2006."
    ),
    "claim": (
        "“Mowi Atlantic salmon is a source of long-chain omega-3 fatty acids (1.3 g of EPA and DHA per 100 g). "
        "EPA and DHA contribute to the normal function of the heart. The beneficial effect is obtained with a daily intake of 250 mg of EPA and DHA. "
        "Remember the importance of a varied and balanced diet and a healthy lifestyle.”"
    ),
}

CASE_02 = {
    "no": "02",
    "title": "Conflicting claim “all of our soy is from organic-certified sources”, set against the ProTerra standard and the conventional profile of Mowi Feed",
    "short_claim": "Statement that all soy comes from “organic-certified” sources, against the ProTerra standard and conventional feed",
    "short_basis": "Reg. (EU) 2018/848 Art. 30; UPNPR Art. 5; UZNK Art. 16; u.o.k.k. Art. 24. Future EmpCo standard from 27.09.2027: point 4b",
    "risk": "VERY HIGH",
    "issue": "Use of the legally reserved term “organic-certified” for all soy in the publication of 23 November 2026, although the feed policy refers to ProTerra certification and to conventional production.",
    "summary": (
        "The article of 23 November 2026 states that all soy comes from “organic-certified” sources, whereas the feed page refers to ProTerra "
        "certification and to conventional production (a breach of Article 30 of Regulation 2018/848, Article 5 of the UPNPR and Article 16 of the UZNK)."
    ),
}

CASE_03 = {
    "no": "03",
    "title": "Presentation of the target “100% of harvest volumes sustainably certified by a GSSI-recognised standard” as a state already achieved, on the basis of ASC data from 2021",
    "short_claim": "Tile “100% of harvest volumes sustainably certified” shown without a target label, against 50% ASC certification at the end of 2021",
    "short_basis": "UPNPR Arts. 5 and 6; UZNK Art. 16; Reg. (EU) 1169/2011 Art. 7; u.o.k.k. Art. 24. Future EmpCo standard from 27.09.2027: points 4a and 4b",
    "risk": "HIGH",
    "issue": "The difference between a target and an achieved fact is blurred in the main certification tile; the ASC figures date from 2021; and the abbreviations GFSI and GSSI are confused on the partnerships page.",
    "summary": (
        "The tile on /sustainability/ presents the target of 100% GSSI certification as a state already achieved, on the basis of ASC data from 2021 "
        "(50% of farms), without a breakdown of the ASC, BAP and GLOBALG.A.P. shares, and with a GFSI/GSSI error."
    ),
}


def build_short_report_en():
    """Builds the English short report in the MOWI short-report composition."""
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
        theme_lang.set(qn("w:val"), LANG)
    compat = settings.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        settings.append(compat)
    compat.append(OxmlElement("w:doNotUseHTMLParagraphAutoSpacing"))

    props = doc.core_properties
    props.author = "ESG Institute"
    props.category = "Greenwashing audit"
    props.subject = "Short report on greenwashing risks — MOWI ASA (mowi.com)"
    props.title = "Short report on greenwashing risks — MOWI ASA"
    props.comments = "ESG Institute · esginstitute.eu · short report · 24 November 2026"
    props.language = "en-GB"

    page_w = base.PAGE_W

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
        lang=LANG,
        tracking=None,
        space=1.15,
    ):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.line_spacing = space
        if align == "justify":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif align == "center":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == "right":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        base._widow(paragraph, keep_next, keep_lines, page_break)
        base._srun(paragraph.add_run(text), size, bold, italic, color, lang=lang, tracking=tracking)
        return paragraph

    def rich(parts, size=10.5, before=0, after=8, keep_next=False, keep_lines=False, space=1.15):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.line_spacing = space
        base._widow(paragraph, keep_next, keep_lines, False)
        for text, bold, italic, color, lang in parts:
            base._srun(paragraph.add_run(text), size, bold, italic, color, lang=lang)
        return paragraph

    def body(text, size=10.5, color=DARK, before=2, after=8, keep_next=False, keep_lines=True, first=0.75, lang=LANG):
        paragraph = para(
            text,
            size=size,
            color=color,
            before=before,
            after=after,
            align="justify",
            keep_next=keep_next,
            keep_lines=keep_lines,
            lang=lang,
        )
        if first:
            paragraph.paragraph_format.first_line_indent = Cm(first)
        return paragraph

    def start_page():
        paragraph = doc.add_paragraph()
        base._clear_paragraph(paragraph)
        base._widow(paragraph, page_break=True)
        spacing = paragraph._p.get_or_add_pPr().find(qn("w:spacing"))
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")
        spacing.set(qn("w:line"), "40")
        spacing.set(qn("w:lineRule"), "exact")
        return paragraph

    def heading(number, title, new_page=False):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0 if new_page else 8)
        fmt.space_after = Pt(8)
        fmt.line_spacing = 1.05
        base._widow(paragraph, keep_next=True, keep_lines=True, page_break=new_page)
        base._srun(paragraph.add_run(number + ".  " + title), 14, True, False, NAVY, lang=LANG)
        base._p_border_bottom(paragraph, "D5DDE3", "12", "8")
        return paragraph

    def label(text):
        return para(text, size=9, bold=True, color=base.BLUE, before=12, after=5, keep_next=True, keep_lines=True, tracking=12)

    def band(fill, left_color, paragraphs, gap_after=8):
        table = doc.add_table(rows=1, cols=2)
        base._lock(table, [0.18, page_w - 0.18])
        base._nil_table_borders(table)
        rail, body_cell = table.rows[0].cells
        base._shd(rail, left_color)
        base._shd(body_cell, fill)
        base._mar(rail, 0, 0, 0, 0)
        base._mar(body_cell, 100, 100, 160, 150)
        base._borders(rail, left_color, "2", "2", left_color)
        base._borders(body_cell, fill, "2", "2", fill)
        base._clear_paragraph(rail.paragraphs[0])
        first = True
        for text, size, bold, italic, color, lang in paragraphs:
            if first:
                p = body_cell.paragraphs[0]
                base._clear_paragraph(p)
                first = False
            else:
                p = body_cell.add_paragraph()
                base._no_snap(p)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (bold or italic) else WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.widow_control = True
            base._srun(p.add_run(text), size, bold, italic, color, lang=lang)
        if body_cell.paragraphs:
            body_cell.paragraphs[-1].paragraph_format.space_after = Pt(0)
        base._cant_split(table.rows[0])
        gap = doc.add_paragraph()
        base._clear_paragraph(gap)
        gap.paragraph_format.space_after = Pt(gap_after)

    logo_path = default_logo()
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    base._clear_paragraph(hp)
    htable = header.add_table(2, 2, Cm(page_w))
    base._lock(htable, [8.4, page_w - 8.4])
    base._nil_table_borders(htable)
    left, right = htable.rows[0].cells
    for cell in (left, right):
        base._shd(cell, "08181F")
        base._mar(cell, 80, 70, 140, 140)
        base._nil_cell_borders(cell)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    lp = base._cell_p(left)
    if logo_path and logo_path.exists():
        lp.add_run().add_picture(str(logo_path), width=Cm(4.15))
    else:
        base._srun(lp.add_run("ESG INSTITUTE"), 11, True, False, WHITE, lang=LANG)
    rp = base._cell_p(right)
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    base._srun(rp.add_run("Short report"), 8, True, False, base.CYAN_SOFT, lang=LANG)
    rp2 = right.add_paragraph()
    base._clear_paragraph(rp2)
    rp2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    base._srun(rp2.add_run("MOWI ASA"), 8, True, False, WHITE, lang=LANG)
    base._srun(rp2.add_run("   ·   esginstitute.eu"), 8, False, False, base.CYAN_SOFT, lang=LANG)

    stripe_a, stripe_b = htable.rows[1].cells
    stripe_a.merge(stripe_b)
    stripe = htable.rows[1].cells[0]
    base._shd(stripe, "2F8DBC")
    base._mar(stripe, 0, 0, 0, 0)
    base._nil_cell_borders(stripe)
    base._clear_paragraph(stripe.paragraphs[0])
    base._row_height(htable.rows[1], 70, "exact")

    hp_el = hp._p
    if hp_el.getparent() is not None and not hp_el.xpath(".//w:drawing"):
        hp_el.getparent().remove(hp_el)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    base._clear_paragraph(fp)
    fp.paragraph_format.space_before = Pt(4)
    p_pr = fp._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:pos"), str(int(round(page_w / 2.54 * 1440))))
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
    base._srun(
        fp.add_run("ESG Institute Sp. z o.o.   ·   esginstitute.eu   ·   short report   ·   MOWI ASA"),
        8,
        False,
        False,
        MUTED,
        lang=LANG,
    )
    base._srun(fp.add_run("\t"), 8, False, False, MUTED, lang=LANG)
    base._field(fp, "PAGE")
    base._srun(fp.add_run("  /  "), 8, False, False, MUTED, lang=LANG)
    base._field(fp, "NUMPAGES")

    para(
        "ESG INSTITUTE   ·   REGULATORY AND ENVIRONMENTAL AUDIT REPORT",
        size=8.5,
        bold=True,
        color=base.BLUE,
        before=4,
        after=4,
        keep_next=True,
        keep_lines=True,
        tracking=18,
    )
    para(
        "Greenwashing Risk Audit: MOWI ASA",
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
        "Short report. Review of the public website https://mowi.com/ (home page, Products, Mowi Feed, Sustainability), as at 24 November 2026. "
        "The verdict rests on EU food law in force (Regulations 1924/2006, 432/2012, 1169/2011 and 2018/848), the UPNPR and the UZNK. "
        "The blacklist of Directive (EU) 2024/825 (EmpCo) enters into force in Poland on 27 September 2027.",
        size=10.5,
        italic=True,
        color=MUTED,
        before=2,
        after=10,
        space=1.2,
    )

    frame = doc.add_table(rows=1, cols=1)
    base._lock(frame, [page_w])
    base._nil_table_borders(frame)
    fcell = frame.cell(0, 0)
    base._shd(fcell, "FFFFFF")
    base._mar(fcell, 60, 40, 70, 70)
    base._borders(fcell, "E4E8EC", "6")
    fpict = base._cell_p(fcell)
    fpict.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fpict.add_run().add_picture(base.clean_screenshot_stream(crop_bottom=780), width=Cm(page_w - 0.7))
    cap = fcell.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap.paragraph_format.space_before = Pt(4)
    cap.paragraph_format.space_after = Pt(0)
    cap.paragraph_format.line_spacing = 1.05
    base._srun(
        cap.add_run(
            "Excerpt from the home page of https://mowi.com/ as at 24 November 2026. The website states that 9.7 million meals are supplied each day "
            "and directs product, health and environmental claims to consumers and to B2B partners."
        ),
        8,
        False,
        True,
        MUTED,
        lang=LANG,
    )
    after_frame = doc.add_paragraph()
    base._clear_paragraph(after_frame)
    after_frame.paragraph_format.space_after = Pt(10)

    meta = [
        (
            "Entity under review",
            "Mowi ASA, Sandviksboder 77AB, 5035 Bergen, Norway (PO Box 4102 Sandviken, 5835 Bergen). Listed on the Oslo Stock Exchange and present in 26 countries, including in Poland through Mowi Poland S.A.",
        ),
        (
            "Subject of the audit",
            "The global website https://mowi.com/ (as at 24 November 2026): the home page, /about-us/, /products/ (including /taste-health/ and /salmon-farming/), /about-us/our-structure/mowi-feed/, and /sustainability/ (/commitments/, /certifications/, /how-mowi-uses-freshwater-responsibly/).",
        ),
        (
            "Sector",
            "Aquaculture, feed production, processing and sale of Atlantic salmon and seafood (food / FMCG; retail, HoReCa and B2B channels).",
        ),
        (
            "Legal framework",
            "Law in force: Regulations (EC) No 1924/2006, (EU) No 432/2012, (EU) No 1169/2011 and (EU) 2018/848; the Act on Counteracting Unfair Market Practices (UPNPR, Journal of Laws of 2023, item 845); the Act on Combating Unfair Competition (UZNK, Journal of Laws of 2026, item 85); the Act on Competition and Consumer Protection (u.o.k.k., Journal of Laws of 2025, item 1714). The Act of 4 September 2026 (Journal of Laws of 2026, item 1353) enters into force on 27 September 2027. On the audit date the EmpCo blacklist is not yet Polish law.",
        ),
        ("Audit date", "24 November 2026"),
        ("Operational verdict", VERDICT),
    ]
    meta_table = doc.add_table(rows=len(meta), cols=2)
    meta_w = [3.9, page_w - 3.9]
    base._lock(meta_table, meta_w)
    base._nil_table_borders(meta_table)
    for i, (m_field, m_val) in enumerate(meta):
        ck, cv = meta_table.rows[i].cells
        last = i == len(meta) - 1
        base._shd(ck, "F4F7F8")
        base._shd(cv, "FFFFFF")
        base._mar(ck, 60, 60, 120, 80)
        base._mar(cv, 60, 60, 120, 120)
        base._borders(ck, "E4E8EC", "4")
        base._borders(cv, "E4E8EC", "4")
        ck.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        pk, pv = base._cell_p(ck), base._cell_p(cv)
        pk.paragraph_format.space_after = Pt(0)
        pv.paragraph_format.space_after = Pt(0)
        pv.paragraph_format.line_spacing = 1.12
        pv.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        base._srun(pk.add_run(m_field), 8, True, False, NAVY, lang=LANG)
        base._srun(pv.add_run(m_val), 8.5, last, False, base.DANGER if last else DARK, lang=LANG)
        base._cant_split(meta_table.rows[i])

    start_page()
    band(
        "FDF2F4",
        "BE123C",
        [
            ("Verdict. " + VERDICT + ".", 12, True, False, NAVY, LANG),
            (
                "The website https://mowi.com/ already breaches provisions of EU food law that are strictly binding (Article 7(3) and (4) of Regulation No 1169/2011, Articles 10 and 14 of Regulation No 1924/2006 and Article 30 of Regulation 2018/848), as well as Articles 5 and 6 of the UPNPR and Article 16 of the UZNK. "
                "On the product pages, omega-3 fatty acids and salmon are attributed properties of preventing cardiovascular disease, heart attack, stroke and cancer, and an article of 23 November 2026 states that all soy comes from “organic-certified” sources, contrary to ProTerra certification and to the conventional production of Mowi Feed.",
                10.5,
                False,
                False,
                DARK,
                LANG,
            ),
            (
                "Two regulatory dates should be kept apart. Article 4(1) of Directive (EU) 2024/825 (EmpCo) set 27 September 2026 as the date for application of the national transposition measures in the Member States, whereas the Polish Act of 4 September 2026 (Journal of Laws of 2026, item 1353) enters into force on 27 September 2027. On the audit date the EmpCo blacklist describes a future regulatory standard in Poland and is not yet a breach of a national blacklist.",
                10.5,
                False,
                False,
                DARK,
                LANG,
            ),
        ],
        gap_after=2,
    )

    heading("1", "Preliminary analysis")
    body(
        "On its global website https://mowi.com/, Mowi ASA presents itself as the world’s largest producer of Atlantic salmon (559,000 tonnes harvested and EUR 5.7 billion of revenue in 2025, and 9.7 million meals a day) and as “the most sustainable protein producer”. "
        "The group’s integrated model covers its own genetics, feed production (Mowi Feed), farming (Mowi Farming) and sales in more than 70 countries, to consumers and to customers in the retail and HoReCa channels.",
        after=4,
    )
    body(
        "A review of the website as at 24 November 2026 identified seven areas of legal risk. Three of them determine the red operational verdict already under the EU food regulations in force, the UPNPR and the UZNK. "
        "General slogans (“climate-friendly”, “sustainably certified”) and the targets for 2030 require, in addition, alignment with the future standard of Directive (EU) 2024/825 before 27 September 2027.",
        after=4,
    )

    heading("2", "Findings")
    headers = ["ID", "Claim under review", "Legal basis", "Risk", "Core issue"]
    col_w = [1.0, 4.35, 3.85, 2.55, 5.25]
    short_cases = [CASE_01, CASE_02, CASE_03]
    sum_table = doc.add_table(rows=1 + len(short_cases), cols=5)
    base._lock(sum_table, col_w)
    base._nil_table_borders(sum_table)
    for c_idx, head in enumerate(headers):
        cell = sum_table.rows[0].cells[c_idx]
        base._shd(cell, "08181F")
        base._mar(cell, 46, 46, 60, 60)
        base._borders(cell, "08181F", "4", "4", "08181F")
        p = base._cell_p(cell)
        if c_idx in (0, 3):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        base._srun(p.add_run(head), 8, True, False, WHITE, lang=LANG)
    risk_color = {"VERY HIGH": base.DANGER, "HIGH": base.WARNING}
    for r_idx, c_item in enumerate(short_cases):
        bg = "FFFFFF" if r_idx % 2 == 0 else "F7F9FC"
        row_vals = (c_item["no"], c_item["short_claim"], c_item["short_basis"], c_item["risk"], c_item["issue"])
        for c_idx, val in enumerate(row_vals):
            cell = sum_table.rows[r_idx + 1].cells[c_idx]
            base._shd(cell, bg)
            base._mar(cell, 46, 46, 60, 60)
            base._borders(cell, "E4E8EC", "4")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = base._cell_p(cell)
            p.paragraph_format.line_spacing = 1.12
            if c_idx in (0, 3):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if c_idx == 0:
                base._srun(p.add_run(val), 8.5, True, False, NAVY, lang=LANG)
            elif c_idx == 3:
                base._srun(p.add_run(val), 8, True, False, risk_color.get(val, DARK), lang=LANG)
            else:
                base._srun(p.add_run(val), 8, False, False, DARK, lang=LANG)
        base._cant_split(sum_table.rows[r_idx + 1])
    base._cant_split(sum_table.rows[0])
    sum_table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))

    para(
        "The table presents 3 key risks out of the 7 identified in the full audit of mowi.com (as at 24 November 2026).",
        size=10,
        italic=True,
        color=MUTED,
        before=6,
        after=0,
    )

    heading("3", "Case details", new_page=True)
    para(
        "Case " + CASE_01["no"] + ".  " + CASE_01["title"],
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
            ("Risk: ", False, False, MUTED, LANG),
            (CASE_01["risk"].lower() + ".", True, False, base.DANGER, LANG),
        ],
        size=10.5,
        before=0,
        after=6,
        keep_next=True,
        keep_lines=True,
    )
    body("Legal basis: " + CASE_01["case_basis"] + ".", size=9.5, before=0, after=6, first=0, keep_lines=True)

    label("Source quotation")
    for quote in CASE_01["quotes"]:
        band("F4F7FB", "2F8DBC", [(quote, 10, False, True, DARK, LANG)], gap_after=5)

    label("Legal assessment")
    for block in CASE_01["assessment"]:
        body(block, before=1, after=7, keep_lines=True, first=0.75)

    repair = para(
        "Direction of remediation",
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
    base._p_border_bottom(repair, "D5DDE3", "12", "8")
    body(CASE_01["remediation"], before=4, after=8, keep_lines=True, first=0.75)

    label("Permitted wording")
    band("E8F0FA", "3A61B3", [(CASE_01["claim"], 10, False, True, DARK, LANG)], gap_after=4)

    other_heading = para(
        "Other cases",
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
    base._p_border_bottom(other_heading, "D5DDE3", "12", "8")
    for other in (CASE_02, CASE_03):
        other_risk = base.DANGER if other["risk"] == "VERY HIGH" else base.WARNING
        band(
            "F7F9FC",
            "08181F",
            [
                (other["no"] + "     " + other["title"], 11, True, False, NAVY, LANG),
                ("Risk: " + other["risk"].lower() + ".", 10, True, False, other_risk, LANG),
                (other["summary"], 10, False, False, DARK, LANG),
            ],
            gap_after=8,
        )

    band(
        "F4F7FB",
        "3A61B3",
        [
            ("The rest is available with the full version.", 11, True, False, NAVY, LANG),
            (
                "A full analysis of all 7 findings (including the emissions and water comparisons, the Coller FAIRR ranking, the 2030 targets, the PPWR and the SDGs), "
                "comparative verification, an analysis of legal and financial risk, and a four-stage remediation timetable before 27 September 2027 are set out in the full ESG Institute audit report.",
                10.5,
                False,
                False,
                DARK,
                LANG,
            ),
        ],
        gap_after=0,
    )

    OUT_SHORT_EN.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_SHORT_EN))
    return OUT_SHORT_EN


if __name__ == "__main__":
    path = build_short_report_en()
    print(path)
