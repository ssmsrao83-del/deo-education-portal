import io
import os
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# ---------------------------------------------------------
# COLOR PALETTE (Light, Print-Friendly Collector Review Theme)
# ---------------------------------------------------------
HEX_PRIMARY_BG = "EBF3FA"      # Soft Sky Blue
HEX_SECONDARY_BG = "EEF6F0"    # Light Sage Green
HEX_HEADER_BG = "D6E4F0"       # Muted Steel Blue Header
HEX_SUBHDR_BG = "F4F6F8"       # Soft Slate Grey
HEX_BORDER = "B8C7D4"          # Clean Subtle Border
HEX_TEXT_DARK = RGBColor(26, 37, 48)    # Deep Slate (Print Friendly)
HEX_TEXT_MUTED = RGBColor(74, 85, 104)  # Muted Grey
HEX_ACCENT = RGBColor(30, 86, 138)      # Classic Navy Accent

# ---------------------------------------------------------
# XML HELPERS FOR CLEAN A4 WORD TABLES (NO SPLITS)
# ---------------------------------------------------------
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:cantSplit'))

def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:tblHeader'))

def set_table_borders(table, border_color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def add_styled_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(11.5)
    run.font.color.rgb = HEX_ACCENT
    return p

def add_clean_table(doc, headers, rows, col_widths=None, header_bg=HEX_HEADER_BG, stripe_bg=HEX_SUBHDR_BG):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    # Header row
    hdr_row = table.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for idx, text in enumerate(headers):
        cell = hdr_row.cells[idx]
        if col_widths:
            cell.width = Inches(col_widths[idx])
        set_cell_shading(cell, header_bg)
        set_cell_margins(cell, top=70, bottom=70, left=80, right=80)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx > 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(str(text))
        run.bold = True
        run.font.size = Pt(9.5)
        run.font.color.rgb = HEX_TEXT_DARK

    # Data rows
    for r_idx, r_data in enumerate(rows):
        row = table.add_row()
        prevent_row_split(row)
        is_total = str(r_data[0]).strip().upper() in ("TOTAL", "GRAND TOTAL", "TOTAL:")
        bg = HEX_PRIMARY_BG if is_total else (stripe_bg if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(r_data):
            cell = row.cells[c_idx]
            if col_widths:
                cell.width = Inches(col_widths[c_idx])
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=50, bottom=50, left=80, right=80)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx > 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(str(val))
            run.bold = is_total
            run.font.size = Pt(9)
            run.font.color.rgb = HEX_TEXT_DARK

    return table

# ---------------------------------------------------------
# GENERATE WORD (.DOCX) BRIEFING NOTES
# ---------------------------------------------------------
def build_district_profile_docx():
    doc = Document()

    # A4 Portrait Margins (Narrow, clean)
    for section in doc.sections:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

    # Set default font
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(9.5)
    style.font.color.rgb = HEX_TEXT_DARK

    # Title Banner Table
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = banner.cell(0, 0)
    bcell.width = Inches(7.17)
    set_cell_shading(bcell, HEX_PRIMARY_BG)
    set_cell_margins(bcell, top=120, bottom=120, left=140, right=140)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = bp.add_run("SCHOOL EDUCATION DEPARTMENT – WEST GODAVARI DISTRICT\n")
    r1.bold = True
    r1.font.size = Pt(13)
    r1.font.color.rgb = HEX_ACCENT
    r2 = bp.add_run("District Profile & Development Activities – General Briefing Notes (2026–27)")
    r2.bold = True
    r2.font.size = Pt(10.5)
    r2.font.color.rgb = HEX_TEXT_DARK

    # 1. SCHOOLS, ENROLMENT & TEACHERS
    add_styled_heading(doc, "1. Schools, Enrolment & Teacher Position (2026–27)")
    add_clean_table(
        doc,
        ["Management", "Primary", "Upper Primary", "High Schools", "HS Plus", "Grand Total"],
        [
            ["State Govt", "1,090", "35", "218", "24", "1,367"],
            ["Aided", "10", "3", "14", "0", "27"],
            ["APSWRSOCIETY", "0", "0", "8", "1", "9"],
            ["Govt Total", "1,100", "38", "232", "24", "1,403"],
            ["Pvt Unaided", "99", "197", "228", "0", "524"],
            ["Grand Total", "1,199", "235", "460", "24", "1,927"],
        ],
        col_widths=[1.87, 1.0, 1.1, 1.1, 0.9, 1.2],
    )

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(4)
    p_gap.paragraph_format.space_after = Pt(2)
    add_clean_table(
        doc,
        ["Roll Particulars", "Primary", "Upper Primary", "High Schools", "HS Plus", "Grand Total"],
        [
            ["Government", "28,461", "1,989", "47,987", "9,487", "87,924"],
            ["Private", "23,839", "27,246", "94,192", "0", "156,604"],
            ["Grand Total", "52,300", "29,235", "142,179", "9,487", "244,528"],
        ],
        col_widths=[1.87, 1.0, 1.1, 1.1, 0.9, 1.2],
        header_bg=HEX_SECONDARY_BG,
    )

    p_gap2 = doc.add_paragraph()
    p_gap2.paragraph_format.space_before = Pt(4)
    p_gap2.paragraph_format.space_after = Pt(2)
    add_clean_table(
        doc,
        ["Teachers Status", "High School", "Primary", "Upper Primary", "Grand Total"],
        [
            ["Sanctioned", "3,293", "2,329", "168", "6,970"],
            ["Working", "3,078", "2,267", "164", "6,483"],
            ["Vacant", "215", "62", "4", "487"],
        ],
        col_widths=[2.17, 1.25, 1.25, 1.25, 1.25],
    )

    # 2. SSC RESULTS
    add_styled_heading(doc, "2. SSC Public Examinations – Performance Trend & 2026 Summary")
    add_clean_table(
        doc,
        ["Year", "Appeared", "Passed", "Pass %", "State Rank"],
        [
            ["SSC 2023", "20,268", "13,362", "65.93%", "21"],
            ["SSC 2024", "20,785", "17,007", "81.02%", "23"],
            ["SSC 2025", "21,539", "17,695", "82.15%", "16"],
            ["SSC 2026 (All Mgmt)", "22,363", "19,141", "85.59%", "17"],
            ["SSC 2026 (Govt Mgmt)", "12,387", "9,567", "77.23%", "—"],
        ],
        col_widths=[2.17, 1.25, 1.25, 1.25, 1.25],
    )

    # 3. KEY SCHEMES & WELFARE
    add_styled_heading(doc, "3. Major Schemes, Academic Quality & Student Welfare")
    bullets = [
        ("Shining Stars 2026:", "127 SSC toppers (≥83.88%) received Merit Certificates and ₹20,000 cash prize each (Total: ₹25,40,000) – OC: 47, BC: 41, ST: 14, SC: 22, CWSN: 3."),
        ("GFLN (Foundational Literacy & Numeracy):", "1,180 Primary Schools covered; 30,886 students assessed at Endline; 30,721 (99.47%) completed GFLN. Sky-level students rose from 17,589 (Baseline) to 25,706 (Endline). Compliance Schools: 664 (56%)."),
        ("Thalliki Vandanam:", "2026–27 covers 2,26,566 eligible students / 1,59,890 mothers with ₹294.54 Crores (up from 2,19,176 students & ₹284.93 Crores in 2025–26)."),
        ("SRKVM Student Kits (2026–27):", "86,258 Uniforms, Bags & Shoes; 56,315 Belts; 5,80,044 Notebooks; 9,285 Oxford & 14,287 Pictorial Dictionaries distributed."),
        ("12(1)(c) RTE Admissions (2026–27):", "1,576 seats allotted; 1,017 admitted (559 not admitted)."),
    ]
    for title, desc in bullets:
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r_t = p.add_run(title + " ")
        r_t.bold = True
        r_t.font.color.rgb = HEX_TEXT_DARK
        p.add_run(desc)

    # 4. ACHIEVEMENTS & NATIONAL SELECTIONS
    add_styled_heading(doc, "4. State & National Level Achievements")
    ach_bullets = [
        ("32nd NCSC (National):", "TAMASHIELD – Nature’s Natural Three Shields (MJPAPBCWR Girls School, Narsapuram) selected for National level."),
        ("National Science Fair (NCERT, New Delhi):", "2 projects selected – ZPHS Rayakuduru (Water Harvesting from Fog in Desert Area) & ZPHS Penumantra (Wonders with Parabola)."),
        ("SISF 2026 (Hyderabad):", "1 project selected from ZPHS Rayakuduru. Total 11 projects represented WG at State Level Science Fair, Vijayawada."),
        ("Science Exposure Tour (New Delhi):", "Karri Naga Lakshmi (ZPHS Juttiga, Penumantra) & Sasupalli Dhana Bhargavi (ZPHS Boys, Tanuku) selected."),
        ("Sports Schools of Excellence (2025):", "5 schools awarded – ZPHS Srungavruksham, SCH BRM HS Bhimavaram, ZPHS Mandapaka, ZPHS Goraganamudi, ZPHS Tholeru."),
    ]
    for title, desc in ach_bullets:
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r_t = p.add_run(title + " ")
        r_t.bold = True
        r_t.font.color.rgb = HEX_TEXT_DARK
        p.add_run(desc)

    # 5. DOKKA SEETHAMMA MDM
    add_styled_heading(doc, "5. Dokka Seethamma Madhyahna Badi Bhojanam (MDM) Snapshot")
    add_clean_table(
        doc,
        ["Parameter", "Count / Status", "Percentage / Quantity"],
        [
            ["Total Schools Implemented", "1,379", "HS: 245 | UP: 1,094 | PS: 40"],
            ["Total Students / Attended", "84,360 / 66,347", "78.65%"],
            ["Meals Opted / Eggs Availed", "65,087 / 65,082", "98.10% / 98.09%"],
            ["Millet Chikkis / Ragi Java Availed", "65,683 / 62,493", "99.00% / 94.19%"],
            ["Monthly Avg. Rice Requirement", "2,53,275 Kgs", "253.275 MTs"],
        ],
        col_widths=[2.67, 2.0, 2.5],
        header_bg=HEX_SECONDARY_BG,
    )

    # 6. PAYMENT STATUS OVERVIEW
    add_styled_heading(doc, "6. TMF & MDM Payment Status Summary (As of Aug 2026)")
    add_clean_table(
        doc,
        ["Component", "Paid Through", "Latest Pending / Action Status"],
        [
            ["TMF Ayah Honorarium (~1,430–1,448)", "July 2026 Credited", "Aug 2026 (₹85.74L) Under Process"],
            ["TMF Night Watchmen (~192–194)", "July 2026 Credited", "Aug 2026 (₹11.58L) Under Process"],
            ["MDM CCH Honorarium (Schools)", "July 2026 (₹2000 part)", "July (₹1000) & Aug bills Under Process / Draft"],
            ["MDM Cooking Cost (Schools)", "June 2026 HS Credited", "PS/UP bills Under Process; Aug confirmation at MEO level"],
            ["MDM Egg & Chikki (Schools & Colleges)", "Pending", "Chikki verified Excel sent to State; Egg verification to start at DEO level"],
        ],
        col_widths=[2.47, 1.8, 2.9],
    )

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ---------------------------------------------------------
# STREAMLIT PAGE RENDERER
# ---------------------------------------------------------
def render_district_profile_page(pdf_path="SCHOOL EDUCATION - WEST GODAVARI - NOTES.pdf"):
    st.markdown(
        """
        <div style="background-color:#EBF3FA; padding:16px 20px; border-radius:8px; border-left:5px solid #1E568A; margin-bottom:16px;">
            <h3 style="margin:0; color:#1E568A;">West Godavari District – Profile & General Notes (2026–27)</h3>
            <p style="margin:4px 0 0 0; color:#4A5568; font-size:14px;">
                Collector Review Briefing | Light-Color Print-Friendly Summary
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # KPI Cards
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Schools", "1,927", "Govt: 1,403 | Pvt: 524")
    c2.metric("Total Enrolment", "2,44,528", "Govt: 87,924")
    c3.metric("SSC 2026 Pass %", "85.59%", "Govt: 77.23%")
    c4.metric("Thalliki Vandanam", "₹294.54 Cr", "2,26,566 Students")

    st.divider()

    # Download Word Button
    docx_bytes = build_district_profile_docx()
    col_dl1, col_dl2 = st.columns([1.2, 2])
    with col_dl1:
        st.download_button(
            label="📥 Download General Notes (Word .docx)",
            data=docx_bytes,
            file_name="West_Godavari_District_Profile_2026_27.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with col_dl2:
        if os.path.exists(pdf_path):
            with open(pdf_path, "rb") as f:
                st.download_button(
                    label="📄 View Source PDF (Uploaded Notes)",
                    data=f.read(),
                    file_name=os.path.basename(pdf_path),
                    mime="application/pdf",
                    use_container_width=True,
                )

    st.divider()

    # Clean Preview Tabs
    p_tab1, p_tab2, p_tab3 = st.tabs([
        "🏫 Schools & SSC",
        "🌟 Schemes & Achievements",
        "🍱 MDM & Payments",
    ])

    with p_tab1:
        st.subheader("Schools & Teachers Snapshot (2026–27)")
        st.markdown("""
        | Management | Primary | UP | High Schools | HS Plus | Total |
        | :--- | :---: | :---: | :---: | :---: | :---: |
        | **Govt Total** | 1,100 | 38 | 232 | 24 | **1,403** |
        | **Pvt Unaided** | 99 | 197 | 228 | 0 | **524** |
        | **Grand Total** | 1,199 | 235 | 460 | 24 | **1,927** |
        """)
        st.info("**Teachers:** Sanctioned: **6,970** | Working: **6,483** | Vacant: **487**")

        st.subheader("SSC Public Examination Trend")
        st.markdown("""
        | Year | Appeared | Passed | Pass % | Rank |
        | :--- | :---: | :---: | :---: | :---: |
        | SSC 2023 | 20,268 | 13,362 | 65.93% | 21 |
        | SSC 2024 | 20,785 | 17,007 | 81.02% | 23 |
        | SSC 2025 | 21,539 | 17,695 | 82.15% | 16 |
        | **SSC 2026** | **22,363** | **19,141** | **85.59%** | **17** |
        """)

    with p_tab2:
        st.markdown("""
        * **Shining Stars 2026:** 127 students awarded ₹20,000 each (Total **₹25.40 Lakhs**).
        * **GFLN:** 1,180 schools covered; **99.47%** completion (30,721 / 30,886); Sky level rose from 17,589 to 25,706.
        * **Thalliki Vandanam (2026–27):** **₹294.54 Cr** (2,26,566 students / 1,59,890 mothers).
        * **SRKVM Student Kits (2026–27):** 86,258 Uniforms/Bags/Shoes, 5,80,044 Notebooks.
        * **Science & Sports:** 2 National Science Fair selections (ZPHS Rayakuduru & ZPHS Penumantra), 1 SISF 2026, 2 New Delhi Exposure Tour selections, 5 Sports Schools of Excellence.
        """)

    with p_tab3:
        st.markdown("""
        * **MDM Coverage:** 1,379 schools | 84,360 students | 66,347 attended (**78.65%**) | Meals: **98.10%** | Eggs: **98.09%** | Millet Chikkis: **99.00%** | Ragi Java: **94.19%**.
        * **Monthly Rice Avg.:** 2,53,275 Kgs (253.275 MTs).
        * **TMF Honorarium:** Ayahs & Night Watchmen paid up to **July 2026**; Aug 2026 under process.
        * **MDM Pending Action:** Egg verification to start at DEO level; Aug PS/UP cooking cost bills at MEO confirmation level.
        """)
