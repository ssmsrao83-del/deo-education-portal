import io
import os
import re
import pandas as pd
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls


def _find_file(filename):
    for f in os.listdir("."):
        if f.lower() == filename.lower():
            return f
    return None


def _norm_text(val):
    if pd.isna(val):
        return ""
    return re.sub(r"[^A-Z0-9]", "", str(val).upper())


def _clean_code(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().split(".")[0]
    return re.sub(r"\D", "", s)


def _read_best_sheet(actual_path, preferred_sheet=None, keywords=("APPEARED", "PASSED", "UDISE", "SCHOOL", "LEAP", "DOWNLOAD")):
    """Reads all sheets if needed and picks the sheet & header row containing the most keywords."""
    try:
        xls = pd.ExcelFile(actual_path)
        sheets_to_try = [preferred_sheet] if (preferred_sheet and preferred_sheet in xls.sheet_names) else xls.sheet_names
        best_df = None
        best_score = -1
        best_sheet = None

        for sh in sheets_to_try:
            raw = pd.read_excel(actual_path, sheet_name=sh, header=None, nrows=10)
            hdr_idx = 0
            max_kw = -1
            for i in range(len(raw)):
                row_str = " ".join([str(x).upper() for x in raw.iloc[i].values])
                kw_hits = sum(1 for k in keywords if k in row_str)
                if kw_hits > max_kw:
                    max_kw = kw_hits
                    hdr_idx = i
            if max_kw > best_score:
                best_score = max_kw
                best_sheet = sh
                df_tmp = pd.read_excel(actual_path, sheet_name=sh, skiprows=hdr_idx)
                df_tmp.columns = [" ".join(str(c).replace("\n", " ").split()).strip() for c in df_tmp.columns]
                best_df = df_tmp
        return best_df, best_sheet
    except Exception:
        return None, None


def _extract_ssc_row(df_s, school_name, udise_code=None, ssc_code=None):
    if df_s is None or df_s.empty:
        return None
    cols_u = {c: str(c).upper() for c in df_s.columns}
    udise_col = next((c for c, cu in cols_u.items() if "UDISE" in cu), None)
    name_col = next((c for c, cu in cols_u.items() if "NAME OF THE SCHOOL" in cu or "SCHOOL NAME" in cu or "SCHOOL" in cu), None)
    code_col = next((c for c, cu in cols_u.items() if "CODE" in cu and "UDISE" not in cu), None)

    app_col = next((c for c, cu in cols_u.items() if any(k in cu for k in ["APPEARED", "APP", "ATTENDED", "REG"]) and "%" not in cu), None)
    pass_col = next((c for c, cu in cols_u.items() if any(k in cu for k in ["PASSED", "PASS"]) and "%" not in cu and "PERCENT" not in cu), None)
    pct_col = next((c for c, cu in cols_u.items() if "PASS %" in cu or "PERCENT" in cu or "%" in cu), None)

    match = pd.DataFrame()
    if udise_code and udise_col:
        target_u = _clean_code(udise_code)
        if target_u:
            match = df_s[df_s[udise_col].apply(_clean_code) == target_u]
    if match.empty and ssc_code and code_col:
        target_c = _clean_code(ssc_code)
        if target_c:
            match = df_s[df_s[code_col].apply(_clean_code) == target_c]
    if match.empty and name_col and school_name:
        target_n = _norm_text(school_name)
        match = df_s[df_s[name_col].apply(_norm_text) == target_n]
    if match.empty and name_col and school_name:
        tokens = [
            t for t in str(school_name).upper().split()
            if len(t) > 3 and t not in {"HIGH", "SCHOOL", "ZPHS", "GOVT", "MANDAL", "ZPP", "GHS"}
        ]
        if tokens:
            def score(s):
                su = str(s).upper()
                return sum(1 for t in tokens if t in su)
            scores = df_s[name_col].apply(score)
            best_idx = scores.idxmax()
            if scores.loc[best_idx] >= max(1, len(tokens) - 1):
                match = df_s.loc[[best_idx]]

    if match.empty:
        return None
    r = match.iloc[0]
    appeared = int(pd.to_numeric(r[app_col], errors="coerce") or 0) if app_col else 0
    passed = int(pd.to_numeric(r[pass_col], errors="coerce") or 0) if pass_col else 0
    if pct_col:
        raw_pct = pd.to_numeric(r[pct_col], errors="coerce")
        pct = float(raw_pct) if pd.notnull(raw_pct) else 0.0
        if 0 < pct <= 1.0:
            pct = pct * 100
    else:
        pct = round((passed / appeared) * 100, 2) if appeared > 0 else 0.0
    return {"appeared": appeared, "passed": passed, "pct": f"{pct:.2f}%"}


def _lookup_leap_downloads(udise_code, school_name):
    """Read LEAP app download count from LEAP DOWNLOADS ABSTRACT.xlsx across all sheets."""
    fname = _find_file("LEAP DOWNLOADS ABSTRACT.xlsx")
    if not fname:
        return None, None, []

    target_u = _clean_code(udise_code)
    target_n = _norm_text(school_name)

    df_l, sh_name = _read_best_sheet(
        fname,
        keywords=("UDISE", "SCHOOL", "LEAP", "DOWNLOAD", "INSTALLED", "COUNT", "REGISTERED")
    )
    if df_l is None or df_l.empty:
        return None, fname, []

    cols = list(df_l.columns)
    leap_col = next(
        (c for c in cols if any(k in c.upper() for k in ["LEAP", "DOWNLOAD", "INSTALLED", "REGISTERED", "ACTIVE", "USER"]) and "%" not in c.upper()),
        None,
    )
    if not leap_col:
        return None, fname, cols

    u_col = next((c for c in cols if "UDISE" in c.upper()), None)
    s_col = next((c for c in cols if "SCHOOL" in c.upper()), None)

    m = pd.DataFrame()
    if u_col and target_u:
        m = df_l[df_l[u_col].apply(_clean_code) == target_u]
    if m.empty and s_col and target_n:
        m = df_l[df_l[s_col].apply(_norm_text) == target_n]
    if not m.empty:
        val = pd.to_numeric(m.iloc[0][leap_col], errors="coerce")
        if pd.notnull(val):
            return int(val), f"{fname} ({sh_name})", cols
    return None, fname, cols


def _set_cell_bg(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color="1F4E78", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="9AB0C9"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="9AB0C9"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _add_sec_title(doc, title_text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(title_text)
    r.bold = True
    r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(20, 45, 85)
    return p


def _build_school_profile_docx(data):
    doc = Document()
    for section in doc.sections:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(9.5)

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_after = Pt(1)
    r_t = p_t.add_run("SCHOOL PROFILE")
    r_t.bold = True
    r_t.font.size = Pt(14)
    r_t.font.color.rgb = RGBColor(20, 45, 85)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(8)
    r_sub = p_sub.add_run(f"{data['school_name']}, {data['mandal']} MANDAL")
    r_sub.bold = True
    r_sub.font.size = Pt(11.5)
    r_sub.font.color.rgb = RGBColor(31, 78, 120)

    _add_sec_title(doc, "SCHOOL PARTICULARS:")
    t_part = doc.add_table(rows=4, cols=2)
    t_part.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_part)
    part_rows = [
        ("Name of the School", f": {data['school_name']}"),
        ("Year of Establishment", f": {data['est_year']}"),
        ("Name of the Headmaster", f": {data['hm_name']}"),
        ("Name of the SMC Chairman", f": {data['smc_chairman']}"),
    ]
    for i, (k, v) in enumerate(part_rows):
        c0, c1 = t_part.rows[i].cells
        c0.width, c1.width = Inches(2.5), Inches(4.67)
        _set_cell_bg(c0, "EEF3F9")
        _set_cell_margins(c0)
        _set_cell_margins(c1)
        c0.paragraphs[0].add_run(k).bold = True
        c1.paragraphs[0].add_run(v)

    _add_sec_title(doc, "ENROLMENT PARTICULARS:")
    t_enr = doc.add_table(rows=1, cols=5)
    t_enr.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_enr)
    for i, h in enumerate(["Classes", "No of Sections", "Total Enrolment", "Boys", "Girls"]):
        c = t_enr.rows[0].cells[i]
        _set_cell_bg(c, "142D55")
        _set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
    for row_vals in data["enrolment_rows"]:
        row = t_enr.add_row()
        is_tot = row_vals[0] == "Total"
        for i, val in enumerate(row_vals):
            c = row.cells[i]
            if is_tot:
                _set_cell_bg(c, "D9E2F3")
            _set_cell_margins(c)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(val))
            if is_tot or i == 0:
                r.bold = True

    _add_sec_title(doc, "STAFF DETAILS:")
    t_st = doc.add_table(rows=2, cols=4)
    t_st.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_st)
    for i, h in enumerate(["No. of Posts", "Sanctioned", "Working", "Vacant"]):
        c = t_st.rows[0].cells[i]
        _set_cell_bg(c, "142D55")
        _set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
    for i, val in enumerate(["Teaching Posts", data["sanc"], data["work"], data["vac"]]):
        c = t_st.rows[1].cells[i]
        _set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run(str(val)).bold = (i == 0)

    _add_sec_title(doc, "TALLIKI VANDANAM:")
    t_tv = doc.add_table(rows=1, cols=4)
    t_tv.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_tv)
    for i, h in enumerate(["Year", "No Students", "No of Eligible Mother", "Total Amount"]):
        c = t_tv.rows[0].cells[i]
        _set_cell_bg(c, "142D55")
        _set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
    for r_vals in data["tv_rows"]:
        row = t_tv.add_row()
        for i, val in enumerate(r_vals):
            c = row.cells[i]
            _set_cell_margins(c)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(str(val))

    _add_sec_title(doc, "SSC RESULTS:")
    t_ssc = doc.add_table(rows=1, cols=4)
    t_ssc.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_ssc)
    for i, h in enumerate(["Year", "No. Appeared", "No. Passed", "Pass Percentage"]):
        c = t_ssc.rows[0].cells[i]
        _set_cell_bg(c, "142D55")
        _set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
    for r_vals in data["ssc_rows"]:
        row = t_ssc.add_row()
        for i, val in enumerate(r_vals):
            c = row.cells[i]
            _set_cell_margins(c)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(val))
            if i == 0:
                r.bold = True

    doc.add_page_break()
    _add_sec_title(doc, "School Infrastructure:")
    t_inf = doc.add_table(rows=len(data["infra_rows"]), cols=2)
    t_inf.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t
