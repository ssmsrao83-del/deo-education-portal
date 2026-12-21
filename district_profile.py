import io
import os
import pandas as pd
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# ---------------------------------------------------------
# LIGHT COLOR PALETTE (Collector Review – Print Friendly)
# ---------------------------------------------------------
HEX_PRIMARY_BG = "EBF3FA"      # Soft Sky Blue
HEX_SECONDARY_BG = "EEF6F0"    # Light Sage Green
HEX_HEADER_BG = "D6E4F0"       # Muted Steel Blue Header
HEX_SUBHDR_BG = "F4F6F8"       # Soft Slate Grey
HEX_BORDER = "B8C7D4"          # Clean Subtle Border
HEX_TEXT_DARK = RGBColor(26, 37, 48)
HEX_ACCENT = RGBColor(30, 86, 138)

# ---------------------------------------------------------
# SAFE EXCEL LOADER (Auto-reads Repo Files)
# ---------------------------------------------------------
@st.cache_data(ttl=300)
def load_mission_march_summary(review_excel_path="REVIEW REPORT.xlsx"):
    if not os.path.exists(review_excel_path):
        return None
    try:
        xl = pd.ExcelFile(review_excel_path)
        sheet_names = xl.sheet_names
        # Prefer consolidated/comp sheet if present, else first sheet
        target_sheet = sheet_names[0]
        for s in sheet_names:
            if "COMP" in s.upper() or "PENDING" in s.upper() or "SUMMARY" in s.upper():
                target_sheet = s
                break
        df = pd.read_excel(review_excel_path, sheet_name=target_sheet)
        return {"sheet": target_sheet, "sheets": sheet_names, "df": df}
    except Exception:
        return None

@st.cache_data(ttl=300)
def load_udise_roll_summary(candidates=("UDISE.xlsx", "UDISE_ROLL.xlsx", "SCHOOL_360.xlsx")):
    for path in candidates:
        if os.path.exists(path):
            try:
                df = pd.read_excel(path)
                return {"file": path, "rows": len(df), "df": df}
            except Exception:
                continue
    return None

# ---------------------------------------------------------
# WORD XML HELPERS (A4 Portrait, No Table Splits)
# ---------------------------------------------------------
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))

def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def prevent_row_split(row):
    row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))

def set_repeat_header(row):
    row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))

def set_table_borders(table, border_color=HEX_BORDER):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'</w:tblBorders>'
    ))

def add_styled_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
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

    hdr_row = table.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for idx, text in enumerate(headers):
        cell = hdr_row.cells[idx]
        if col_widths:
            cell.width = Inches(col_widths[idx])
        set_cell_shading(cell, header_bg)
        set_cell_margins(cell, top=65, bottom=65, left=75, right=75)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx > 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(str(text))
        run.bold = True
        run.font.size = Pt(9.2)
        run.font.color.rgb = HEX_TEXT_DARK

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
            set_cell_margins(cell, top=48, bottom=48, left=75, right=75)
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
# BUILD WORD (.DOCX) GENERAL NOTES FOR COLLECTOR REVIEW
# ---------------------------------------------------------
def build_district_profile_docx(mission_info=None, udise_info=None):
    doc = Document()
    for section in doc.sections:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(9.5)
    style.font.color.rgb = HEX_TEXT_DARK

    # Banner
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = banner.cell(0, 0)
    bcell.width = Inches(7.17)
    set_cell_shading(bcell, HEX_PRIMARY_BG)
    set_cell_margins(bcell, top=110, bottom=110, left=130, right=130)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = bp.add_run("SCHOOL EDUCATION DEPARTMENT – WEST GODAVARI DISTRICT\n")
    r1.bold = True
    r1.font.size = Pt(13)
    r1.font.color.rgb = HEX_ACCENT
    r2 = bp.add_run("District Profile, UDISE Roll & SSC 2027 Mission March – General Notes (2026–27)")
    r2.bold = True
    r2.font.size = Pt(10.2)
    r2.font.color.rgb = HEX_TEXT_DARK

    # 1. SCHOOLS, ENROLMENT & TEACHERS
    add_styled_heading(doc, "1. Schools, UDISE Enrolment & Teacher Position (2026–27)")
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

    doc.add_paragraph().paragraph_format.space_before = Pt(3)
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

    doc.add_paragraph().paragraph_format.space_before = Pt(3)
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

    # 2. SSC 2026 & SSC 2027 MISSION MARCH
    add_styled_heading(doc, "2. SSC 2026 Results & SSC 2027 Mission March Status")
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

    p_mm = doc.add_paragraph(style='List Bullet')
    p_mm.paragraph_format.space_before = Pt(4)
    p_mm.paragraph_format.space_after = Pt(2)
    r_mm = p_mm.add_run("SSC 2027 Mission March (Slip Test Review): ")
    r_mm.bold = True
    if mission_info:
        p_mm.add_run(
            f"Loaded live from REVIEW REPORT.xlsx (255 High Schools across 20 Mandals, active sheet: {mission_info['sheet']}). "
            "Student performance tracked in Blooming (0–9), Rising (10–16), and Shining (17–20) tiers along with Pending %."
        )
    else:
        p_mm.add_run("255 High Schools across 20 Mandals tracked under Slip Test Analysis – Mission March.")

    if udise_info:
        p_ud = doc.add_paragraph(style='List Bullet')
        p_ud.paragraph_format.space_before = Pt(2)
        p_ud.paragraph_format.space_after = Pt(2)
        r_ud = p_ud.add_run("UDISE Roll Source: ")
        r_ud.bold = True
        p_ud.add_run(f"Synced from {udise_info['file']} ({udise_info['rows']} records).")

    # 3. KEY SCHEMES & ACHIEVEMENTS
    add_styled_heading(doc, "3. Major Schemes, Academic Quality & Achievements")
    for title, desc in [
        ("Shining Stars 2026:", "127 SSC toppers (≥83.88%) awarded ₹20,000 each (Total: ₹25,40,000)."),
        ("GFLN:", "1,180 Primary Schools covered; 30,721 / 30,886 (99.47%) completed GFLN. Compliance: 664 schools (56%)."),
        ("Thalliki Vandanam (2026–27):", "2,26,566 eligible students / 1,59,890 mothers – ₹294.54 Crores."),
        ("SRKVM Student Kits (2026–27):", "86,258 Uniforms, Bags & Shoes; 56,315 Belts; 5,80,044 Notebooks; 9,285 Oxford & 14,287 Pictorial Dictionaries."),
        ("12(1)(c) RTE Admissions (2026–27):", "1,576 allotted seats; 1,017 admitted (559 not admitted)."),
        ("National & State Science / Sports:", "TAMASHIELD (MJPAPBCWR Girls School, Narsapuram) at 32nd NCSC; 2 NCERT National Science Fair projects (ZPHS Rayakuduru & ZPHS Penumantra); 1 SISF 2026; 2 New Delhi Exposure Tour students; 5 Sports Schools of Excellence."),
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        rt = p.add_run(title + " ")
        rt.bold = True
        p.add_run(desc)

    # 4. MDM & PAYMENTS
    add_styled_heading(doc, "4. Dokka Seethamma MDM & Payment Status Summary")
    add_clean_table(
        doc,
        ["Parameter", "Count / Status", "Remarks / %"],
        [
            ["MDM Schools Implemented", "1,379", "HS: 245 | UP: 1,094 | PS: 40"],
            ["Students / Attended", "84,360 / 66,347", "78.65%"],
            ["Meals / Eggs Availed", "65,087 / 65,082", "98.10% / 98.09%"],
            ["Millet Chikkis / Ragi Java", "65,683 / 62,493", "99.00% / 94.19%"],
            ["TMF Ayah & Watchmen", "Paid thru July 2026", "Aug 2026 Under Process"],
            ["MDM Egg & Chikki Bills", "Pending", "Chikki Excel sent to State; Egg verification pending at DEO"],
        ],
        col_widths=[2.47, 2.0, 2.7],
        header_bg=HEX_SECONDARY_BG,
    )

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

# ---------------------------------------------------------
# STREAMLIT PAGE RENDERER
# ---------------------------------------------------------
def render_district_profile_page(
    pdf_path="SCHOOL EDUCATION - WEST GODAVARI - NOTES.pdf",
    review_excel_path="REVIEW REPORT.xlsx",
):
    mission_info = load_mission_march_summary(review_excel_path)
    udise_info = load_udise_roll_summary()

    st.markdown(
        """
        <div style="background-color:#EBF3FA; padding:16px 20px; border-radius:8px; border-left:5px solid #1E568A; margin-bottom:16px;">
            <h3 style="margin:0; color:#1E568A;">West Godavari District – Profile & General Notes (2026–27)</h3>
            <p style="margin:4px 0 0 0; color:#4A5568; font-size:14px;">
                Integrated: UDISE Roll • SSC 2026 Analysis • SSC 2027 Mission March • Development Activities PDF
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # KPI Row
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Schools", "1,927", "Govt: 1,403 | Pvt: 524")
    c2.metric("UDISE Enrolment", "2,44,528", "Govt: 87,924")
    c3.metric("SSC 2026 Pass %", "85.59%", "Govt: 77.23%")
    c4.metric("Mission March Schools", "255", "Across 20 Mandals")

    st.divider()

    # Download Controls
    docx_bytes = build_district_profile_docx(mission_info, udise_info)
    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            label="📥 Download General Notes (Word .docx)",
            data=docx_bytes,
            file_name="West_Godavari_District_Profile_2026_27.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with d2:
        if os.path.exists(pdf_path):
            with open(pdf_path, "rb") as f:
                st.download_button(
                    label="📄 View Source PDF (Notes)",
                    data=f.read(),
                    file_name=os.path.basename(pdf_path),
                    mime="application/pdf",
                    use_container_width=True,
                )

    st.divider()

    # Sub-tabs aligned with your portal
    p1, p2, p3 = st.tabs([
        "🏫 Schools & UDISE Roll",
        "🎯 SSC 2026 & Mission March 2027",
        "🌟 Schemes, MDM & Achievements",
    ])

    with p1:
        st.markdown("""
        | Management | Primary | UP | High Schools | HS Plus | Total |
        | :--- | :---: | :---: | :---: | :---: | :---: |
        | **Govt Total** | 1,100 | 38 | 232 | 24 | **1,403** |
        | **Pvt Unaided** | 99 | 197 | 228 | 0 | **524** |
        | **Grand Total** | 1,199 | 235 | 460 | 24 | **1,927** |
        """)
        st.info("**Teachers:** Sanctioned: **6,970** | Working: **6,483** | Vacant: **487**")
        if udise_info:
            st.success(f"UDISE Roll File Detected: `{udise_info['file']}` ({udise_info['rows']} records)")

    with p2:
        st.markdown("""
        | Year | Appeared | Passed | Pass % | State Rank |
        | :--- | :---: | :---: | :---: | :---: |
        | SSC 2023 | 20,268 | 13,362 | 65.93% | 21 |
        | SSC 2024 | 20,785 | 17,007 | 81.02% | 23 |
        | SSC 2025 | 21,539 | 17,695 | 82.15% | 16 |
        | **SSC 2026** | **22,363** | **19,141** | **85.59%** | **17** |
        """)
        if mission_info:
            st.success(f"Connected to **SSC 2027 Mission March**: `{review_excel_path}` (Sheet: `{mission_info['sheet']}`)")
            with st.expander("Preview Mission March Summary Table"):
                st.dataframe(mission_info["df"].head(25), use_container_width=True)
        else:
            st.warning("`REVIEW REPORT.xlsx` not found in repo root.")

    with p3:
        st.markdown("""
        * **Shining Stars 2026:** 127 students awarded ₹20,000 each (**₹25.40 Lakhs**).
        * **GFLN:** 1,180 schools | **99.47%** completion | Sky level: 17,589 → 25,706.
        * **Thalliki Vandanam (2026–27):** **₹294.54 Cr** (2,26,566 students).
        * **MDM:** 1,379 schools | 84,360 students | **78.65%** attendance | Meals **98.10%** | Eggs **98.09%** | Ragi Java **94.19%**.
        * **Achievements:** TAMASHIELD (32nd NCSC), 2 NCERT National Science Fair projects, 1 SISF 2026, 2 New Delhi Tour students, 5 Sports Schools of Excellence.
        """)
