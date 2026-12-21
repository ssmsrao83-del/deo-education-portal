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


def _read_best_sheet(actual_path, preferred_sheet=None, keywords=("APPEARED", "PASSED", "UDISE", "SCHOOL")):
    try:
        xls = pd.ExcelFile(actual_path)
        sheets_to_try = [preferred_sheet] if (preferred_sheet and preferred_sheet in xls.sheet_names) else xls.sheet_names
        best_df, best_score, best_sheet = None, -1, None
        for sh in sheets_to_try:
            raw = pd.read_excel(actual_path, sheet_name=sh, header=None, nrows=12)
            hdr_idx, max_kw = 0, -1
            for i in range(len(raw)):
                row_str = " ".join([str(x).upper() for x in raw.iloc[i].values if pd.notna(x)])
                kw_hits = sum(1 for k in keywords if k in row_str)
                if kw_hits > max_kw:
                    max_kw, hdr_idx = kw_hits, i
            if max_kw > best_score:
                best_score, best_sheet = max_kw, sh
                df_tmp = pd.read_excel(actual_path, sheet_name=sh, skiprows=hdr_idx)
                df_tmp.columns = [" ".join(str(c).replace("\n", " ").split()).strip() for c in df_tmp.columns]
                best_df = df_tmp
        return best_df, best_sheet
    except Exception:
        return None, None


def _load_ssc_2026(actual_path):
    """Handles 2-row merged header in SSC REVIEW MASTER sheet."""
    if not actual_path:
        return None, None
    try:
        xls = pd.ExcelFile(actual_path)
        sh = "SSC REVIEW MASTER" if "SSC REVIEW MASTER" in xls.sheet_names else xls.sheet_names[0]
        raw = pd.read_excel(actual_path, sheet_name=sh, header=None, nrows=10)
        top_idx = 0
        for i in range(len(raw)):
            row_str = " ".join([str(x).upper() for x in raw.iloc[i].values if pd.notna(x)])
            if "UDISE" in row_str and "SCHOOL" in row_str:
                top_idx = i
                break

        df_26 = pd.read_excel(actual_path, sheet_name=sh, header=[top_idx, top_idx + 1])
        merged_cols, last_l0 = [], ""
        for l0, l1 in df_26.columns:
            s0 = " ".join(str(l0).replace("\n", " ").split()).strip()
            s1 = " ".join(str(l1).replace("\n", " ").split()).strip()
            if s0 and "UNNAMED" not in s0.upper() and s0.upper() != "NAN":
                last_l0 = s0
            col_name = f"{last_l0} | {s1}" if (s1 and "UNNAMED" not in s1.upper() and s1.upper() != "NAN" and last_l0) else (s1 if (s1 and "UNNAMED" not in s1.upper() and s1.upper() != "NAN") else (last_l0 or s0))
            merged_cols.append(col_name)
        df_26.columns = merged_cols
        return df_26, sh
    except Exception:
        return _read_best_sheet(actual_path)


def _extract_ssc_2026_row(df_26, school_name, udise_code=None):
    if df_26 is None or df_26.empty:
        return None
    cols_u = {c: str(c).upper() for c in df_26.columns}
    udise_col = next((c for c, cu in cols_u.items() if "UDISE" in cu), None)
    name_col = next((c for c, cu in cols_u.items() if "SCHOOL NAME" in cu or "SCHOOL" in cu), None)

    ssc_group = [(c, cu) for c, cu in cols_u.items() if "SSC" in cu and "2026" in cu]
    search_pool = ssc_group if ssc_group else list(cols_u.items())

    app_col = next((c for c, cu in search_pool if any(k in cu for k in ["APPEARED", "APP"]) and "%" not in cu), None)
    pass_col = next((c for c, cu in search_pool if any(k in cu for k in ["PASSED", "PASS"]) and "%" not in cu and "PERCENT" not in cu), None)
    pct_col = next((c for c, cu in search_pool if "%" in cu or "PERCENT" in cu), None)

    match = pd.DataFrame()
    if udise_code and udise_col:
        target_u = _clean_code(udise_code)
        if target_u:
            match = df_26[df_26[udise_col].apply(_clean_code) == target_u]
    if match.empty and name_col and school_name:
        target_n = _norm_text(school_name)
        match = df_26[df_26[name_col].apply(_norm_text) == target_n]
    if match.empty and name_col and school_name:
        tokens = [t for t in str(school_name).upper().split() if len(t) > 3 and t not in {"HIGH", "SCHOOL", "ZPHS", "GOVT", "MANDAL", "ZPP", "GHS"}]
        if tokens:
            scores = df_26[name_col].apply(lambda s: sum(1 for t in tokens if t in str(s).upper()))
            best_idx = scores.idxmax()
            if scores.loc[best_idx] >= max(1, len(tokens) - 1):
                match = df_26.loc[[best_idx]]

    if match.empty:
        return None
    r = match.iloc[0]
    appeared = int(pd.to_numeric(r[app_col], errors="coerce") or 0) if app_col else 0
    passed = int(pd.to_numeric(r[pass_col], errors="coerce") or 0) if pass_col else 0
    if pct_col:
        raw_pct = pd.to_numeric(r[pct_col], errors="coerce")
        pct = float(raw_pct) if pd.notnull(raw_pct) else 0.0
        if 0 < pct <= 1.0:
            pct *= 100
    else:
        pct = round((passed / appeared) * 100, 2) if appeared > 0 else 0.0
    return {"appeared": appeared, "passed": passed, "pct": f"{pct:.2f}%"}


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
        tokens = [t for t in str(school_name).upper().split() if len(t) > 3 and t not in {"HIGH", "SCHOOL", "ZPHS", "GOVT", "MANDAL", "ZPP", "GHS"}]
        if tokens:
            scores = df_s[name_col].apply(lambda s: sum(1 for t in tokens if t in str(s).upper()))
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
            pct *= 100
    else:
        pct = round((passed / appeared) * 100, 2) if appeared > 0 else 0.0
    return {"appeared": appeared, "passed": passed, "pct": f"{pct:.2f}%"}


def _lookup_leap_downloads(udise_code, school_name):
    """Skips title row in LEAP DOWNLOADS ABSTRACT.xlsx and returns (value, source_info, columns, preview_df)."""
    fname = _find_file("LEAP DOWNLOADS ABSTRACT.xlsx")
    if not fname:
        return None, None, [], None

    target_u = _clean_code(udise_code)
    target_n = _norm_text(school_name)

    try:
        xls = pd.ExcelFile(fname)
        best_df, best_sh, best_hits = None, None, -1
        for sh in xls.sheet_names:
            raw = pd.read_excel(fname, sheet_name=sh, header=None, nrows=12)
            for i in range(len(raw)):
                vals = [str(x).upper() for x in raw.iloc[i].values if pd.notna(x)]
                if len(vals) < 3:
                    continue
                row_str = " ".join(vals)
                hits = sum(1 for k in ("UDISE", "SCHOOL", "MANDAL", "BLOCK", "LEAP", "DOWNLOAD", "INSTALLED", "COUNT", "ROLL", "STUDENT") if k in row_str)
                if hits > best_hits:
                    best_hits, best_sh = hits, sh
                    df_tmp = pd.read_excel(fname, sheet_name=sh, skiprows=i)
                    df_tmp.columns = [" ".join(str(c).replace("\n", " ").split()).strip() for c in df_tmp.columns]
                    best_df = df_tmp

        if best_df is None or best_df.empty:
            raw_preview = pd.read_excel(fname, header=None, nrows=5)
            return None, fname, [], raw_preview

        cols = list(best_df.columns)
        leap_col = next(
            (c for c in cols if any(k in c.upper() for k in ["LEAP", "DOWNLOAD", "INSTALLED", "REGISTERED", "ACTIVE", "USER", "UPDATED", "COMPLETED"]) and "%" not in c.upper()),
            None,
        )
        if not leap_col:
            return None, f"{fname} ({best_sh})", cols, best_df.head(3)

        u_col = next((c for c in cols if "UDISE" in c.upper()), None)
        s_col = next((c for c in cols if "SCHOOL" in c.upper()), None)

        m = pd.DataFrame()
        if u_col and target_u:
            m = best_df[best_df[u_col].apply(_clean_code) == target_u]
        if m.empty and s_col and target_n:
            m = best_df[best_df[s_col].apply(_norm_text) == target_n]
        if not m.empty:
            val = pd.to_numeric(m.iloc[0][leap_col], errors="coerce")
            if pd.notnull(val):
                return int(val), f"{fname} ({best_sh} -> {leap_col})", cols, best_df.head(3)
        return None, f"{fname} ({best_sh})", cols, best_df.head(3)
    except Exception:
        return None, fname, [], None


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
    t_part.alignment = WD_TABLE_ALIGNMENT
