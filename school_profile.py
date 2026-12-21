import io
import os
import re
import zipfile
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


def _find_sa1_file():
    rr = _find_file("REVIEW REPORT.xlsx")
    if rr:
        return rr
    for f in os.listdir("."):
        fl = f.lower()
        if fl.endswith((".xlsx", ".xls")) and any(k in fl for k in ["review report", "sa-1", "sa1", "sa 1", "mission march", "mission_march"]):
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
            col_name = (
                f"{last_l0} | {s1}"
                if (s1 and "UNNAMED" not in s1.upper() and s1.upper() != "NAN" and last_l0)
                else (s1 if (s1 and "UNNAMED" not in s1.upper() and s1.upper() != "NAN") else (last_l0 or s0))
            )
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
        tokens = [
            t for t in str(school_name).upper().split()
            if len(t) > 3 and t not in {"HIGH", "SCHOOL", "ZPHS", "GOVT", "MANDAL", "ZPP", "GHS"}
        ]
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
    udise_col = next((c for c, cu in cols_u.items() if "UDISE" in cu or "SCHOOL CODE" in cu), None)
    name_col = next((c for c, cu in cols_u.items() if "NAME OF THE SCHOOL" in cu or "SCHOOL NAME" in cu or "SCHOOL" in cu), None)
    code_col = next((c for c, cu in cols_u.items() if "CODE" in cu and "UDISE" not in cu), None)

    app_col = next((c for c, cu in cols_u.items() if any(k in cu for k in ["APPEARED", "APP", "ATTENDED", "REG", "ROLL"]) and "%" not in cu), None)
    pass_col = next((c for c, cu in cols_u.items() if any(k in cu for k in ["PASSED", "PASS", "ACHIEVED", "QUALIFIED"]) and "%" not in cu and "PERCENT" not in cu), None)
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


def _load_sa1_sheets(actual_path):
    """Loads BOTH STARS (school summary) and SA 1-MARKS (student-wise marks) from REVIEW REPORT.xlsx."""
    if not actual_path:
        return None, None, None, []
    try:
        xls = pd.ExcelFile(actual_path)
        all_sheets = list(xls.sheet_names)
        df_stars, df_marks, sa1_sh = None, None, None

        if "STARS" in all_sheets:
            df_stars = pd.read_excel(actual_path, sheet_name="STARS")
            df_stars.columns = [" ".join(str(c).replace("\n", " ").split()).strip() for c in df_stars.columns]
            sa1_sh = "STARS"

        marks_sh = next((s for s in all_sheets if "SA 1-MARKS" in s.upper() or "SA1-MARKS" in s.upper() or "MARKS" in s.upper()), None)
        if marks_sh:
            df_marks = pd.read_excel(actual_path, sheet_name=marks_sh)
            df_marks.columns = [" ".join(str(c).replace("\n", " ").split()).strip() for c in df_marks.columns]

        return df_stars, df_marks, sa1_sh, all_sheets
    except Exception:
        return None, None, None, []


def _compute_subject_wise_from_marks(df_marks, school_name, udise_code=None):
    """Computes D-1, D-2..D-4, and D-5 subject-wise counts directly from SA 1-MARKS sheet."""
    subj_pairs = [
        ("1st Language (Telugu)", "FIRST LANGUAGE", "PASS/FAIL"),
        ("2nd Language (Hindi)", "SECOND LANGUAGE", "PASS/FAIL.1"),
        ("English", "ENGLISH", "PASS/FAIL.2"),
        ("Mathematics", "MATHEMATICS", "PASS/FAIL.3"),
        ("General Science", "SCIENCE", "PASS/FAIL.4"),
        ("Social Studies", "SOCIAL STUDIES", "PASS/FAIL.5"),
        ("Sanskrit / Composite", "SANSKRIT", "PASS/FAIL.6"),
    ]
    d1_subj = {lbl: 0 for lbl, _, _ in subj_pairs}
    d24_subj = {lbl: 0 for lbl, _, _ in subj_pairs}
    d5_subj = {lbl: 0 for lbl, _, _ in subj_pairs}

    if df_marks is None or df_marks.empty:
        return d1_subj, d24_subj, d5_subj

    cols_u = {c: str(c).upper() for c in df_marks.columns}
    code_col = next((c for c, cu in cols_u.items() if "SCHOOL_CODE" in cu or "UDISE" in cu or "SCHOOL CODE" in cu), None)
    name_col = next((c for c, cu in cols_u.items() if "SCHOOL_NAME" in cu or "SCHOOL NAME" in cu), None)

    sub = pd.DataFrame()
    if udise_code and code_col:
        target_u = _clean_code(udise_code)
        if target_u:
            sub = df_marks[df_marks[code_col].apply(_clean_code) == target_u]
    if sub.empty and name_col and school_name:
        target_n = _norm_text(school_name)
        sub = df_marks[df_marks[name_col].apply(_norm_text) == target_n]

    if sub.empty:
        return d1_subj, d24_subj, d5_subj

    for _, row in sub.iterrows():
        fails = []
        low_pass = []
        for lbl, mcol, pfcol in subj_pairs:
            if mcol not in sub.columns or pfcol not in sub.columns:
                continue
            m = pd.to_numeric(row[mcol], errors="coerce")
            pf = str(row[pfcol]).strip().upper() if pd.notna(row[pfcol]) else ""
            if pf == "FAIL":
                fails.append(lbl)
            elif pf == "PASS" and pd.notna(m) and 35 <= m <= 44:
                low_pass.append(lbl)
        nf = len(fails)
        if nf == 1:
            d1_subj[fails[0]] += 1
        elif nf >= 2:
            for f in fails:
                d24_subj[f] += 1
        elif nf == 0 and len(low_pass) > 0:
            for lp in low_pass:
                d5_subj[lp] += 1

    return d1_subj, d24_subj, d5_subj


def _extract_sa1_categorisation(df_stars, df_marks, school_name, udise_code=None):
    d1_subj, d24_subj, d5_subj = _compute_subject_wise_from_marks(df_marks, school_name, udise_code=udise_code)
    empty_cat = {
        "total": 0, "a": 0, "b": 0, "c": 0,
        "d1": 0, "d2": 0, "d3": 0, "d4": 0, "d5": 0,
        "shining": 0, "rising": 0, "blooming": 0, "blooming_pct": "0.00%",
        "d1_subj": d1_subj, "d24_subj": d24_subj, "d5_subj": d5_subj,
    }
    if df_stars is None or df_stars.empty:
        return empty_cat

    cols_u = {c: str(c).upper() for c in df_stars.columns}
    udise_col = next((c for c, cu in cols_u.items() if "UDISE" in cu or "SCHOOL CODE" in cu), None)
    name_col = next((c for c, cu in cols_u.items() if "SCHOOL NAME" in cu or "SCHOOL" in cu), None)

    match = pd.DataFrame()
    if udise_code and udise_col:
        target_u = _clean_code(udise_code)
        if target_u:
            match = df_stars[df_stars[udise_col].apply(_clean_code) == target_u]
    if match.empty and name_col and school_name:
        target_n = _norm_text(school_name)
        match = df_stars[df_stars[name_col].apply(_norm_text) == target_n]
    if match.empty and name_col and school_name:
        tokens = [
            t for t in str(school_name).upper().split()
            if len(t) > 3 and t not in {"HIGH", "SCHOOL", "ZPHS", "GOVT", "MANDAL", "ZPP", "GHS"}
        ]
        if tokens:
            scores = df_stars[name_col].apply(lambda s: sum(1 for t in tokens if t in str(s).upper()))
            best_idx = scores.idxmax()
            if scores.loc[best_idx] >= max(1, len(tokens) - 1):
                match = df_stars.loc[[best_idx]]

    if match.empty:
        return empty_cat

    r = match.iloc[0]

    def _exact_num(col_name):
        for c in df_stars.columns:
            if str(c).strip().upper() == col_name.upper():
                v = pd.to_numeric(r[c], errors="coerce")
                if pd.notnull(v):
                    return int(v)
        return 0

    def _find_num(*include_any, exclude_any=()):
        for c, cu in cols_u.items():
            if any(k in cu for k in include_any) and not any(ex in cu for ex in exclude_any):
                v = pd.to_numeric(r[c], errors="coerce")
                if pd.notnull(v):
                    return int(v)
        return 0

    a_val = _exact_num("A")
    b_val = _exact_num("B")
    c_val = _exact_num("C")
    d1_val = _exact_num("D-1")
    d2_val = _exact_num("D-2")
    d3_val = _exact_num("D-3")
    d4_val = _exact_num("D-4")
    d5_val = _exact_num("D-5")

    total_val = _exact_num("Total Students") or (a_val + b_val + c_val + d1_val + d2_val + d3_val + d4_val + d5_val)
    shining_val = _find_num("SHINING STARS", "SHINING", exclude_any=("%",))
    if shining_val == 0:
        shining_val = a_val
    rising_val = _find_num("RISING STARS", "RISING", exclude_any=("%",))
    if rising_val == 0:
        rising_val = b_val + c_val
    blooming_val = _find_num("BLOOMING STARS", "BLOOMING TOTAL", "BLOOMING", exclude_any=("%",))
    if blooming_val == 0:
        blooming_val = d1_val + d2_val + d3_val + d4_val + d5_val

    bloom_pct = f"{(blooming_val / total_val) * 100:.2f}%" if total_val > 0 else "0.00%"

    return {
        "total": total_val,
        "a": a_val, "b": b_val, "c": c_val,
        "d1": d1_val, "d2": d2_val, "d3": d3_val, "d4": d4_val, "d5": d5_val,
        "shining": shining_val, "rising": rising_val, "blooming": blooming_val,
        "blooming_pct": bloom_pct,
        "d1_subj": d1_subj,
        "d24_subj": d24_subj,
        "d5_subj": d5_subj,
    }


def _load_leap_df():
    """Loads LEAP DOWNLOADS ABSTRACT.xlsx once and returns (df, source_label, leap_col, u_col, s_col)."""
    fname = _find_file("LEAP DOWNLOADS ABSTRACT.xlsx")
    if not fname:
        return None, None, None, None, None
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
                hits = sum(
                    1 for k in ("SCHOOL CODE", "UDISE", "SCHOOL NAME", "ACHIEVED", "TARGET", "PENDING", "MANDAL")
                    if k in row_str
                )
                if hits > best_hits:
                    best_hits, best_sh = hits, sh
                    df_tmp = pd.read_excel(fname, sheet_name=sh, skiprows=i)
                    df_tmp.columns = [" ".join(str(c).replace("\n", " ").split()).strip() for c in df_tmp.columns]
                    best_df = df_tmp

        if best_df is None or best_df.empty:
            return None, fname, None, None, None

        cols = list(best_df.columns)
        leap_col = next(
            (c for c in cols if "ACHIEVED" in c.upper() and "STUDENT" in c.upper()),
            next(
                (
                    c for c in cols
                    if any(k in c.upper() for k in ["ACHIEVED", "LEAP", "DOWNLOAD", "INSTALLED", "REGISTERED", "ACTIVE"])
                    and "%" not in c.upper()
                    and "PARENT" not in c.upper()
                ),
                None,
            ),
        )
        u_col = next((c for c in cols if "SCHOOL CODE" in c.upper() or "UDISE" in c.upper()), None)
        s_col = next((c for c in cols if "SCHOOL NAME" in c.upper() or ("SCHOOL" in c.upper() and "CODE" not in c.upper())), None)
        return best_df, f"{fname} ({best_sh} -> {leap_col})", leap_col, u_col, s_col
    except Exception:
        return None, fname, None, None, None


def _get_leap_value(df_leap, leap_col, u_col, s_col, udise_code, school_name):
    if df_leap is None or not leap_col:
        return None
    target_u = _clean_code(udise_code)
    target_n = _norm_text(school_name)
    m = pd.DataFrame()
    if u_col and target_u:
        m = df_leap[df_leap[u_col].apply(_clean_code) == target_u]
    if m.empty and s_col and target_n:
        m = df_leap[df_leap[s_col].apply(_norm_text) == target_n]
    if not m.empty:
        val = pd.to_numeric(m.iloc[0][leap_col], errors="coerce")
        if pd.notnull(val):
            return int(val)
    return None


def _set_cell_bg(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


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


def _set_table_fixed_widths(table, col_widths_inches):
    """Forces exact column widths and total table width in Word (A4 printable width = 7.17 in)."""
    table.autofit = False
    total_dxa = int(sum(col_widths_inches) * 1440)
    tblPr = table._tbl.tblPr
    tblW = parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>')
    tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    tblPr.append(tblW)
    tblPr.append(tblLayout)

    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w in col_widths_inches:
            gridCol = parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{int(w * 1440)}"/>')
            tblGrid.append(gridCol)

    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for idx, w in enumerate(col_widths_inches):
            cell = row.cells[idx]
            tcPr = cell._tc.get_or_add_tcPr()
            for old in tcPr.findall(qn("w:tcW")):
                tcPr.remove(old)
            tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(w * 1440)}" w:type="dxa"/>'))
            cell.width = Inches(w)


def _set_cell_margins(cell, top=55, bottom=55, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _add_sec_title(doc, title_text, space_before=10):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title_text)
    r.bold = True
    r.font.size = Pt(11.5)
    r.font.color.rgb = RGBColor(20, 45, 85)
    return p


def _build_school_profile_docx(data):
    doc = Document()
    for section in doc.sections:
        section.page_width = Inches(8.27)    # A4 Width
        section.page_height = Inches(11.69)  # A4 Height
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)

    # ---------------- PAGE 1 ----------------
    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_after = Pt(2)
    r_t = p_t.add_run("SCHOOL PROFILE")
    r_t.bold = True
    r_t.font.size = Pt(17)
    r_t.font.color.rgb = RGBColor(20, 45, 85)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(8)
    r_sub = p_sub.add_run(f"{data['school_name']}, {data['mandal']} MANDAL")
    r_sub.bold = True
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = RGBColor(31, 78, 120)

    # 1. SCHOOL PARTICULARS
    _add_sec_title(doc, "SCHOOL PARTICULARS:", space_before=4)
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
        _set_cell_bg(c0, "EEF3F9")
        _set_cell_margins(c0)
        _set_cell_margins(c1)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p0.add_run(k).bold = True
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        p1.add_run(v)
    _set_table_fixed_widths(t_part, [2.67, 4.50])

    # 2. ENROLMENT PARTICULARS
    _add_sec_title(doc, "ENROLMENT PARTICULARS:")
    t_enr = doc.add_table(rows=1, cols=4)
    t_enr.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_enr)
    for i, h in enumerate(["Classes", "Total Enrolment", "Boys", "Girls"]):
        c = t_enr.rows[0].cells[i]
        _set_cell_bg(c, "142D55")
        _set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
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
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            if is_tot or i == 0:
                r.bold = True
    _set_table_fixed_widths(t_enr, [1.77, 1.90, 1.75, 1.75])

    # 3. STAFF DETAILS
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
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
    for i, val in enumerate(["Teaching Posts", data["sanc"], data["work"], data["vac"]]):
        c = t_st.rows[1].cells[i]
        _set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.add_run(str(val)).bold = (i == 0)
    _set_table_fixed_widths(t_st, [2.37, 1.60, 1.60, 1.60])

    # 4. TALLIKI VANDANAM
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
        p.paragraph_format.space_after = Pt(0)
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
            p.paragraph_format.space_after = Pt(0)
            p.add_run(str(val))
    _set_table_fixed_widths(t_tv, [1.50, 1.67, 2.00, 2.00])

    # 5. SSC RESULTS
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
        p.paragraph_format.space_after = Pt(0)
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
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            if i == 0:
                r.bold = True
    _set_table_fixed_widths(t_ssc, [1.77, 1.80, 1.80, 1.80])

    # ---------------- PAGE 2 ----------------
    doc.add_page_break()

    # 6. SA-1 RESULT (MISSION MARCH 2027) - CATEGORISATION + 3 TABLES (Total width = 7.17 in)
    _add_sec_title(doc, "SA-1 RESULT (MISSION MARCH 2027) - CATEGORISATION:", space_before=4)
    sa1_c = data["sa1_cat"]
    p_sum = doc.add_paragraph()
    p_sum.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sum.paragraph_format.space_after = Pt(3)
    rs = p_sum.add_run(
        f"Shining: {sa1_c['shining']}   |   Rising: {sa1_c['rising']}   |   "
        f"Blooming: {sa1_c['blooming']} ({sa1_c['blooming_pct']})"
    )
    rs.bold = True
    rs.font.size = Pt(9.5)
    rs.font.color.rgb = RGBColor(180, 0, 0)

    t_cat = doc.add_table(rows=2, cols=11)
    t_cat.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_cat)
    cat_headers = [
        "Total", "Grade A", "Grade B", "Grade C",
        "D-1 (1 Fail)", "D-2 (2 Fail)", "D-3 (3 Fail)", "D-4 (4+ Fail)",
        "D-5 (35-44%)", "Blooming Total", "Blooming %"
    ]
    cat_vals = [
        sa1_c["total"], sa1_c["a"], sa1_c["b"], sa1_c["c"],
        sa1_c["d1"], sa1_c["d2"], sa1_c["d3"], sa1_c["d4"],
        sa1_c["d5"], sa1_c["blooming"], sa1_c["blooming_pct"]
    ]
    for i, h in enumerate(cat_headers):
        ch = t_cat.rows[0].cells[i]
        _set_cell_bg(ch, "142D55")
        _set_cell_margins(ch, top=40, bottom=40, left=25, right=25)
        ph = ch.paragraphs[0]
        ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ph.paragraph_format.space_after = Pt(0)
        rh = ph.add_run(h)
        rh.bold = True
        rh.font.size = Pt(8)
        rh.font.color.rgb = RGBColor(255, 255, 255)

        cv = t_cat.rows[1].cells[i]
        if i >= 4:
            _set_cell_bg(cv, "FFF0F0")
        _set_cell_margins(cv, top=45, bottom=45, left=25, right=25)
        pv = cv.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(str(cat_vals[i]))
        rv.bold = True
        rv.font.size = Pt(9)
        if i >= 4:
            rv.font.color.rgb = RGBColor(160, 0, 0)
    _set_table_fixed_widths(t_cat, [0.55, 0.58, 0.58, 0.58, 0.68, 0.68, 0.68, 0.72, 0.72, 0.72, 0.68])

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_after = Pt(4)

    outer = doc.add_table(rows=1, cols=3)
    outer.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_widths(outer, [2.39, 2.39, 2.39])
    outer._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    ))

    subjects = [
        "1st Language (Telugu)", "2nd Language (Hindi)", "English",
        "Mathematics", "General Science", "Social Studies", "Sanskrit / Composite"
    ]
    box_defs = [
        ("1. D-1 (1 SUBJECT FAILED)", "Failed", "1F4E78", sa1_c["d1_subj"], "TOTAL D-1 STUDENTS", sa1_c["d1"]),
        ("2. D-2 TO D-4 (2+ SUBJECTS FAILED)", "Failed", "A61C1C", sa1_c["d24_subj"], "TOTAL D-2 TO D-4 STUDENTS", sa1_c["d2"] + sa1_c["d3"] + sa1_c["d4"]),
        ("3. D-5 (35-44% LOW PASS)", "Students", "B45F06", sa1_c["d5_subj"], "TOTAL D-5 STUDENTS", sa1_c["d5"]),
    ]
    for idx, (btitle, val_hdr, hdr_hex, s_map, tot_lbl, tot_val) in enumerate(box_defs):
        ocell = outer.rows[0].cells[idx]
        _set_cell_margins(ocell, top=0, bottom=0, left=30, right=30)
        ocell.paragraphs[0].paragraph_format.space_after = Pt(0)
        sub_t = ocell.add_table(rows=2 + len(subjects) + 1, cols=2)
        _set_table_borders(sub_t, color="B7C3D0", sz="4")
        c_top = sub_t.rows[0].cells[0].merge(sub_t.rows[0].cells[1])
        _set_cell_bg(c_top, hdr_hex)
        _set_cell_margins(c_top, top=32, bottom=32, left=35, right=35)
        pt = c_top.paragraphs[0]
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.paragraph_format.space_after = Pt(0)
        rt = pt.add_run(btitle)
        rt.bold = True
        rt.font.size = Pt(7.5)
        rt.font.color.rgb = RGBColor(255, 255, 255)

        for ci, ch_txt in enumerate(["Subject", val_hdr]):
            cc = sub_t.rows[1].cells[ci]
            _set_cell_bg(cc, "1F2937")
            _set_cell_margins(cc, top=25, bottom=25, left=35, right=35)
            pc = cc.paragraphs[0]
            pc.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
            pc.paragraph_format.space_after = Pt(0)
            rc = pc.add_run(ch_txt)
            rc.bold = True
            rc.font.size = Pt(7.5)
            rc.font.color.rgb = RGBColor(255, 255, 255)

        for si, sname in enumerate(subjects):
            sval = s_map.get(sname, 0)
            r_cells = sub_t.rows[2 + si].cells
            bg_row = "FFF4E5" if (idx == 2 and sval > 0) else ("FFFFFF" if si % 2 == 0 else "F8FAFC")
            for ci, txt in enumerate([sname, str(sval)]):
                cc = r_cells[ci]
                _set_cell_bg(cc, bg_row)
                _set_cell_margins(cc, top=22, bottom=22, left=35, right=35)
                pc = cc.paragraphs[0]
                pc.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
                pc.paragraph_format.space_after = Pt(0)
                rc = pc.add_run(txt)
                rc.font.size = Pt(7.5)
                if sval > 0:
                    rc.bold = True

        t_cells = sub_t.rows[2 + len(subjects)].cells
        for ci, txt in enumerate([tot_lbl, str(tot_val)]):
            cc = t_cells[ci]
            _set_cell_bg(cc, "EEF3F9")
            _set_cell_margins(cc, top=25, bottom=25, left=35, right=35)
            pc = cc.paragraphs[0]
            pc.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
            pc.paragraph_format.space_after = Pt(0)
            rc = pc.add_run(txt)
            rc.bold = True
            rc.font.size = Pt(7.5)
            if ci == 1:
                rc.font.color.rgb = RGBColor(20, 45, 85) if idx == 0 else (RGBColor(160, 0, 0) if idx == 1 else RGBColor(180, 95, 6))
        _set_table_fixed_widths(sub_t, [1.72, 0.56])

    # 7. School Infrastructure
    _add_sec_title(doc, "School Infrastructure:", space_before=10)
    t_inf = doc.add_table(rows=len(data["infra_rows"]), cols=2)
    t_inf.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_inf)
    for i, (k, v) in enumerate(data["infra_rows"]):
        c0, c1 = t_inf.rows[i].cells
        _set_cell_bg(c0, "EEF3F9")
        _set_cell_margins(c0, top=40, bottom=40, left=85, right=85)
        _set_cell_margins(c1, top=40, bottom=40, left=85, right=85)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p0.add_run(k).bold = True
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        p1.add_run(str(v))
    _set_table_fixed_widths(t_inf, [4.17, 3.00])

    # 8. SRKVM Kits
    _add_sec_title(doc, "Sarvepalli Radha Krishna Vidyardhi Mitra Kits (SRKVM):", space_before=8)
    p_items = doc.add_paragraph()
    p_items.paragraph_format.space_after = Pt(3)
    ri = p_items.add_run("Items given - Textbooks, Notebooks, Uniforms, Belt, Shoes, Socks (02 pairs), Dictionary.")
    ri.italic = True
    ri.font.size = Pt(9.5)

    t_srk = doc.add_table(rows=2, cols=2)
    t_srk.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_srk)
    for i, (k, v) in enumerate([("Total Beneficiary", str(data["total_roll"])), ("Total Received", str(data["total_roll"]))]):
        c0, c1 = t_srk.rows[i].cells
        _set_cell_bg(c0, "EEF3F9")
        _set_cell_margins(c0, top=40, bottom=40, left=85, right=85)
        _set_cell_margins(c1, top=40, bottom=40, left=85, right=85)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p0.add_run(k).bold = True
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        p1.add_run(v).bold = True
    _set_table_fixed_widths(t_srk, [4.17, 3.00])

    # 9. LEAP App Downloads
    _add_sec_title(doc, "Total No. of LEAP app downloads by Students:", space_before=8)
    t_leap = doc.add_table(rows=2, cols=3)
    t_leap.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_leap)
    for i, h in enumerate(["No. Of Students", "LEAP app downloaded students", "Percentage"]):
        c = t_leap.rows[0].cells[i]
        _set_cell_bg(c, "142D55")
        _set_cell_margins(c, top=40, bottom=40, left=85, right=85)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
    for i, val in enumerate([str(data["total_roll"]), str(data["leap_dl"]), str(data["leap_pct"])]):
        c = t_leap.rows[1].cells[i]
        _set_cell_margins(c, top=40, bottom=40, left=85, right=85)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.add_run(val)
    _set_table_fixed_widths(t_leap, [2.17, 3.00, 2.00])

    # 10. Achievements
    _add_sec_title(doc, "Achievements:", space_before=8)
    for idx, ach in enumerate(data["achievements"], 1):
        if ach.strip():
            pa = doc.add_paragraph()
            pa.paragraph_format.left_indent = Inches(0.25)
            pa.paragraph_format.space_after = Pt(2.5)
            pa.add_run(f"{idx}. {ach.strip()}")

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _extract_school_payload(
    u_row, df_udise, udise_col, school_col, tot_col, sel_mandal,
    df_cadre, df_24, df_25, df_26, df_stars, df_marks, df_leap, leap_col, leap_u_col, leap_s_col,
    est_year="", hm_name="", smc_ch="", tv25_m="", tv25_a="", tv26_m="", tv26_a="",
    classrooms="", sci_lab="YES", comp_lab="YES", pal_lab="", leap_override=None,
    sa1_cat_override=None, achievements=None
):
    sel_udise = str(u_row[udise_col]).split(".")[0].strip()
    school_name = str(u_row[school_col]).strip()
    total_roll = int(pd.to_numeric(u_row[tot_col], errors="coerce") or 0) if tot_col else 0

    def _cls_val(cl_num, gender):
        for col in df_udise.columns:
            cu = col.upper()
            if any(p in cu for p in ["PP", "PRE", "LKG", "UKG"]):
                continue
            if any(p in cu for p in [f"C{cl_num}(", f"CLASS {cl_num}(", f"CLASS{cl_num}(", f" {cl_num}("]) and gender in cu:
                return int(pd.to_numeric(u_row[col], errors="coerce") or 0)
        return 0

    enr_rows = []
    sum_b = sum_g = 0
    for cl, roman in [(6, "VI"), (7, "VII"), (8, "VIII"), (9, "IX"), (10, "X")]:
        b = _cls_val(cl, "BOY")
        g = _cls_val(cl, "GIRL")
        sum_b += b
        sum_g += g
        enr_rows.append([roman, b + g, b, g])
    final_total_roll = (sum_b + sum_g) if (sum_b + sum_g) > 0 else total_roll
    enr_rows.append(["Total", final_total_roll, sum_b, sum_g])

    sanc = work = vac = 0
    if df_cadre is not None:
        c_u = next((c for c in df_cadre.columns if "UDISE" in str(c).upper()), None)
        if c_u:
            cm = df_cadre[df_cadre[c_u].astype(str).str.contains(sel_udise, na=False)]
            if not cm.empty:
                cr = cm.iloc[0]
                sc_tot = next((c for c in df_cadre.columns if "SANCTIONED" in str(c).upper() and "TOTAL" in str(c).upper()), None)
                wc_tot = next((c for c in df_cadre.columns if "WORKING" in str(c).upper() and "TOTAL" in str(c).upper()), None)
                vc_tot = next((c for c in df_cadre.columns if "VACANT" in str(c).upper() and "TOTAL" in str(c).upper()), None)
                sanc = int(pd.to_numeric(cr[sc_tot], errors="coerce") or 0) if sc_tot else 0
                work = int(pd.to_numeric(cr[wc_tot], errors="coerce") or 0) if wc_tot else 0
                vac = int(pd.to_numeric(cr[vc_tot], errors="coerce") or 0) if vc_tot else 0

    r24 = _extract_ssc_row(df_24, school_name, udise_code=sel_udise) or {"appeared": 0, "passed": 0, "pct": "0.00%"}
    r25 = _extract_ssc_row(df_25, school_name, udise_code=sel_udise) or {"appeared": 0, "passed": 0, "pct": "0.00%"}
    r26 = _extract_ssc_2026_row(df_26, school_name, udise_code=sel_udise) or {"appeared": 0, "passed": 0, "pct": "0.00%"}

    auto_sa1_cat = _extract_sa1_categorisation(df_stars, df_marks, school_name, udise_code=sel_udise)
    sa1_cat = sa1_cat_override if sa1_cat_override is not None else auto_sa1_cat

    auto_leap = _get_leap_value(df_leap, leap_col, leap_u_col, leap_s_col, sel_udise, school_name)
    leap_dl = int(leap_override) if leap_override is not None else (auto_leap if auto_leap is not None else 0)
    leap_pct = f"{round((leap_dl / final_total_roll) * 100)}%" if final_total_roll > 0 else "0%"

    return {
        "udise": sel_udise,
        "school_name": school_name,
        "mandal": sel_mandal,
        "est_year": est_year,
        "hm_name": hm_name,
        "smc_chairman": smc_ch,
        "enrolment_rows": enr_rows,
        "sanc": sanc,
        "work": work,
        "vac": vac,
        "tv_rows": [
            ["2025-26", "", tv25_m, tv25_a],
            ["2026-27", final_total_roll, tv26_m, tv26_a],
        ],
        "ssc_rows": [
            ["2023-2024", r24["appeared"], r24["passed"], r24["pct"]],
            ["2024-2025", r25["appeared"], r25["passed"], r25["pct"]],
            ["2025-26", r26["appeared"], r26["passed"], r26["pct"]],
        ],
        "auto_sa1_cat": auto_sa1_cat,
        "sa1_cat": sa1_cat,
        "infra_rows": [
            ("Total Classrooms Available", classrooms),
            ("Science Lab", sci_lab),
            ("Computer Lab", comp_lab),
            ("Library", "YES"),
            ("Sports Room", "YES"),
            ("PAL Lab", pal_lab),
            ("Vocational Trade Lab", "YES"),
        ],
        "total_roll": final_total_roll,
        "auto_leap": auto_leap,
        "leap_dl": leap_dl,
        "leap_pct": leap_pct,
        "achievements": achievements or [],
    }


def _build_mandal_zip(
    m_schools, df_udise, udise_col, school_col, tot_col, sel_mandal,
    df_cadre, df_24, df_25, df_26, df_stars, df_marks, df_leap, leap_col, leap_u_col, leap_s_col
):
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for _, u_row in m_schools.iterrows():
            payload = _extract_school_payload(
                u_row, df_udise, udise_col, school_col, tot_col, sel_mandal,
                df_cadre, df_24, df_25, df_26, df_stars, df_marks, df_leap, leap_col, leap_u_col, leap_s_col
            )
            docx_bytes = _build_school_profile_docx(payload)
            safe_name = re.sub(r"[^A-Za-z0-9_]+", "_", payload["school_name"]).strip("_")
            zf.writestr(f"School_Profile_{safe_name}_{payload['udise']}.docx", docx_bytes)
    zip_buf.seek(0)
    return zip_buf.getvalue()


def render_school_profile_tab(df_udise, df_cadre):
    st.subheader("🏫 High School Profile Generator (Word .docx)")
    st.caption(
        "Auto-fills UDISE Roll, Cadre Strength (S/W/V), 3-Year SSC Results "
        "(2023-24, 2024-25, 2025-26), SA-1 Categorisation (Shining / Rising / Blooming & Subject-wise D-1 to D-5), SRKVM Kits, and LEAP App Downloads."
    )

    if df_udise is None:
        st.warning("UDISE Excel file (`UPTO DATE UDISE ROLL.xlsx`) not loaded.")
        return

    udise_col = next((c for c in df_udise.columns if "UDISE" in c.upper()), None)
    school_col = next((c for c in df_udise.columns if c.upper() == "SCHOOL NAME"), None)
    block_col = next((c for c in df_udise.columns if "BLOCK NAME" in c.upper() or "MANDAL" in c.upper()), None)
    tot_col = next((c for c in df_udise.columns if c.upper() in ["GRAND TOTAL", "TOTAL ENROLMENT", "TOTAL ROLL", "TOTAL"]), None)

    hs_df = df_udise[df_udise["Category_Code"].isin([3, 5, 6, 7])].copy()
    if hs_df.empty:
        hs_df = df_udise.copy()

    mandals = sorted([str(m).strip() for m in hs_df[block_col].dropna().unique() if len(str(m).strip()) > 2])
    c1, c2 = st.columns([1, 2])
    with c1:
        sel_mandal = st.selectbox("Select Mandal:", mandals, key="sp_mandal")
    m_schools = hs_df[hs_df[block_col].astype(str).str.strip() == sel_mandal]
    sch_options = [f"{r[school_col]} ({r[udise_col]})" for _, r in m_schools.iterrows()]
    with c2:
        sel_sch_label = st.selectbox("Select High School:", sch_options, key="sp_school")

    p24 = _find_file("SSC 2024 RESULT.xls")
    p25 = _find_file("SSC 2025 RESULT.xls")
    p26 = _find_file("SSC_2026_RESULT.xlsx")
    psa1 = _find_sa1_file()

    df_24, _ = _read_best_sheet(p24, "GOVT SCHOOL WISE ABST") if p24 else (None, None)
    df_25, _ = _read_best_sheet(p25, "% Wise Govt. Mgt. Schools") if p25 else (None, None)
    df_26, _ = _load_ssc_2026(p26)
    df_stars, df_marks, sa1_sh, sa1_all_sheets = _load_sa1_sheets(psa1) if psa1 else (None, None, None, [])
    df_leap, leap_src, leap_col, leap_u_col, leap_s_col = _load_leap_df()

    sel_udise = sel_sch_label.split("(")[-1].replace(")", "").strip()
    u_row = m_schools[m_schools[udise_col].astype(str).str.contains(sel_udise, na=False)].iloc[0]

    base_payload = _extract_school_payload(
        u_row, df_udise, udise_col, school_col, tot_col, sel_mandal,
        df_cadre, df_24, df_25, df_26, df_stars, df_marks, df_leap, leap_col, leap_u_col, leap_s_col
    )
    school_name = base_payload["school_name"]
    final_total_roll = base_payload["total_roll"]
    default_leap = base_payload["auto_leap"] if base_payload["auto_leap"] is not None else 0
    ac = base_payload["auto_sa1_cat"]

    st.info(
        f"**{school_name}** | UDISE: `{sel_udise}` | Total Roll (SRKVM): **{final_total_roll}**"
        + (f" | LEAP: **{default_leap}**" if base_payload["auto_leap"] is not None else "")
        + (f" | SA-1 (`{sa1_sh}` + `SA 1-MARKS`): Shining **{ac['shining']}**, Rising **{ac['rising']}**, Blooming **{ac['blooming']}**" if psa1 else "")
    )

    with st.expander("🛠️ SA-1 Data Check (REVIEW REPORT.xlsx)", expanded=False):
        st.write("**All Sheets:**", sa1_all_sheets)
        st.write("**STARS loaded:**", df_stars is not None, "| **SA 1-MARKS loaded:**", df_marks is not None)
        st.write("**Extracted:**", ac)

    with st.expander("✏️ Fill / Edit Manual Details (HM, SMC, Talliki Vandanam, SA-1, Infrastructure, LEAP, Achievements)", expanded=True):
        m1, m2, m3 = st.columns(3)
        est_year = m1.text_input("Year of Establishment", "", key="sp_est")
        hm_name = m2.text_input("Name of the Headmaster", "", key="sp_hm")
        smc_ch = m3.text_input("Name of the SMC Chairman", "", key="sp_smc")

        st.markdown("**Talliki Vandanam**")
        tv1, tv2, tv3 = st.columns(3)
        tv25_m = tv1.text_input("2025-26 Eligible Mothers", "", key="sp_tv25m")
        tv25_a = tv2.text_input("2025-26 Total Amount", "", key="sp_tv25a")
        tv26_m = tv3.text_input("2026-27 Eligible Mothers", "", key="sp_tv26m")
        tv26_a = st.text_input("2026-27 Total Amount", "", key="sp_tv26a")

        st.markdown("**SA-1 Categorisation (Mission March 2027)**")
        c_row1 = st.columns(5)
        sa1_tot = c_row1[0].number_input("Total", min_value=0, value=int(ac["total"]), key=f"sa1_tot_{sel_udise}_{ac['total']}")
        sa1_a = c_row1[1].number_input("Grade A", min_value=0, value=int(ac["a"]), key=f"sa1_a_{sel_udise}_{ac['a']}")
        sa1_b = c_row1[2].number_input("Grade B", min_value=0, value=int(ac["b"]), key=f"sa1_b_{sel_udise}_{ac['b']}")
        sa1_c = c_row1[3].number_input("Grade C", min_value=0, value=int(ac["c"]), key=f"sa1_c_{sel_udise}_{ac['c']}")
        sa1_d5 = c_row1[4].number_input("D-5 (35-44%)", min_value=0, value=int(ac["d5"]), key=f"sa1_d5_{sel_udise}_{ac['d5']}")

        c_row2 = st.columns(4)
        sa1_d1 = c_row2[0].number_input("D-1 (1 Fail)", min_value=0, value=int(ac["d1"]), key=f"sa1_d1_{sel_udise}_{ac['d1']}")
        sa1_d2 = c_row2[1].number_input("D-2 (2 Fail)", min_value=0, value=int(ac["d2"]), key=f"sa1_d2_{sel_udise}_{ac['d2']}")
        sa1_d3 = c_row2[2].number_input("D-3 (3 Fail)", min_value=0, value=int(ac["d3"]), key=f"sa1_d3_{sel_udise}_{ac['d3']}")
        sa1_d4 = c_row2[3].number_input("D-4 (4+ Fail)", min_value=0, value=int(ac["d4"]), key=f"sa1_d4_{sel_udise}_{ac['d4']}")

        shining_ov = sa1_a
        rising_ov = sa1_b + sa1_c
        blooming_ov = sa1_d1 + sa1_d2 + sa1_d3 + sa1_d4 + sa1_d5
        bloom_pct_ov = f"{(blooming_ov / sa1_tot) * 100:.2f}%" if sa1_tot > 0 else "0.00%"
        st.caption(f"Auto Summary: **Shining (A): {shining_ov}** | **Rising (B+C): {rising_ov}** | **Blooming (D-1..D-5): {blooming_ov} ({bloom_pct_ov})**")

        sa1_cat_override = {
            "total": int(sa1_tot), "a": int(sa1_a), "b": int(sa1_b), "c": int(sa1_c),
            "d1": int(sa1_d1), "d2": int(sa1_d2), "d3": int(sa1_d3), "d4": int(sa1_d4), "d5": int(sa1_d5),
            "shining": shining_ov, "rising": rising_ov, "blooming": blooming_ov, "blooming_pct": bloom_pct_ov,
            "d1_subj": ac["d1_subj"], "d24_subj": ac["d24_subj"], "d5_subj": ac["d5_subj"],
        }

        st.markdown("**School Infrastructure & LEAP App**")
        i1, i2, i3, i4 = st.columns(4)
        classrooms = i1.text_input("Classrooms", "", key="sp_cr")
        sci_lab = i2.text_input("Science Lab", "YES", key="sp_sci")
        comp_lab = i3.text_input("Computer Lab", "YES", key="sp_comp")
        pal_lab = i4.text_input("PAL Lab", "", key="sp_pal")

        l1, l2 = st.columns(2)
        leap_dl = l1.number_input(
            "LEAP App Downloaded Students",
            min_value=0,
            max_value=max(final_total_roll, 10000),
            value=int(default_leap),
            key=f"sp_leap_{sel_udise}_{default_leap}",
        )
        leap_pct = f"{round((leap_dl / final_total_roll) * 100)}%" if final_total_roll > 0 else "0%"
        l2.metric("LEAP Download %", leap_pct)

        ach_text = st.text_area("Achievements (one per line):", "", key="sp_ach")

    final_payload = _extract_school_payload(
        u_row, df_udise, udise_col, school_col, tot_col, sel_mandal,
        df_cadre, df_24, df_25, df_26, df_stars, df_marks, df_leap, leap_col, leap_u_col, leap_s_col,
        est_year=est_year, hm_name=hm_name, smc_ch=smc_ch,
        tv25_m=tv25_m, tv25_a=tv25_a, tv26_m=tv26_m, tv26_a=tv26_a,
        classrooms=classrooms, sci_lab=sci_lab, comp_lab=comp_lab, pal_lab=pal_lab,
        leap_override=leap_dl, sa1_cat_override=sa1_cat_override,
        achievements=ach_text.splitlines()
    )

    col_d1, col_d2 = st.columns(2)
    with col_d1:
        docx_bytes = _build_school_profile_docx(final_payload)
        safe_name = re.sub(r"[^A-Za-z0-9_]+", "_", school_name).strip("_")
        st.download_button(
            label=f"📥 Download {school_name} Profile (Word .docx)",
            data=docx_bytes,
            file_name=f"School_Profile_{safe_name}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            key="dl_school_profile_docx",
        )

    with col_d2:
        safe_mandal = re.sub(r"[^A-Za-z0-9_]+", "_", sel_mandal).strip("_")
        if st.button(f"📦 Prepare Bulk ZIP for {sel_mandal} ({len(m_schools)} Schools)", use_container_width=True, key="btn_prep_mandal_zip"):
            with st.spinner(f"Generating {len(m_schools)} Word profiles for {sel_mandal}..."):
                st.session_state[f"zip_{safe_mandal}"] = _build_mandal_zip(
                    m_schools, df_udise, udise_col, school_col, tot_col, sel_mandal,
                    df_cadre, df_24, df_25, df_26, df_stars, df_marks, df_leap, leap_col, leap_u_col, leap_s_col
                )
        if f"zip_{safe_mandal}" in st.session_state:
            st.download_button(
                label=f"⬇️ Download {sel_mandal} All Schools (.zip)",
                data=st.session_state[f"zip_{safe_mandal}"],
                file_name=f"{safe_mandal}_School_Profiles.zip",
                mime="application/zip",
                use_container_width=True,
                key=f"dl_zip_{safe_mandal}",
            )
