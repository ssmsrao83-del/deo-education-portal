import io
import os
import zipfile
import pandas as pd
import streamlit as st
from fpdf import FPDF
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn


MANDAL_ALIASES = {
    "AKIVIDU": "AKIVEEDU",
    "TADEPALLI GUDEM": "TADEPALLIGUDEM",
    "NARASAPUR": "NARSAPURAM",
    "NARASAPURAM": "NARSAPURAM",
    "MOGALTHURU": "MOGALTUR",
    "PALAKOLLU": "PALACOLE",
    "ELAMANCHILI": "ELAMANCHILI",
    "YELAMANCHILI": "ELAMANCHILI",
}


def _normalize_mandal(val):
    if pd.isna(val):
        return "-"
    s = " ".join(str(val).strip().upper().split())
    if s in ["", "-", "NAN", "NONE"]:
        return "-"
    return MANDAL_ALIASES.get(s, s)


def _clean_udise(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    digits = "".join(ch for ch in s if ch.isdigit())
    return digits.zfill(11) if digits else s


def _num(val, is_float=False):
    if pd.isna(val) or str(val).strip() in ["", "-", "NA", "nan", "None"]:
        return 0.0 if is_float else 0
    try:
        s = str(val).replace("%", "").replace(",", "").strip()
        v = float(s)
        return round(v, 2) if is_float else int(round(v))
    except Exception:
        return 0.0 if is_float else 0


def _parse_mark(val):
    if pd.isna(val):
        return None
    s = str(val).strip().upper()
    if s in ["", "-", "NA", "NAN", "NONE", "AB", "ABSENT", "A"]:
        return None
    try:
        return float(s)
    except Exception:
        return None


def _is_fail_flag(status_val, mark_val):
    if pd.notna(status_val):
        st_str = str(status_val).strip().upper()
        if st_str in ["FAIL", "F", "FAILED"]:
            return True
        if st_str in ["PASS", "P", "PASSED"]:
            return False
    if mark_val is not None and mark_val < 35:
        return True
    return False


def _read_stars_sheet(file_or_df):
    df = file_or_df.copy()
    df.columns = [str(c).strip().upper() for c in df.columns]

    col_map = {}
    for c in df.columns:
        if "DISTRICT" in c:
            col_map[c] = "DISTRICT"
        elif "MANDAL" in c:
            col_map[c] = "MANDAL"
        elif "SCHOOL CODE" in c or "UDISE" in c:
            col_map[c] = "UDISE"
        elif "SCHOOL NAME" in c:
            col_map[c] = "SCHOOL_NAME"
        elif "TOTAL" in c and "STUDENT" in c:
            col_map[c] = "STARS_TOTAL"
        elif c == "A":
            col_map[c] = "GRADE_A"
        elif c == "B":
            col_map[c] = "GRADE_B"
        elif c == "C":
            col_map[c] = "GRADE_C"
        elif c in ["D-1", "D1"]:
            col_map[c] = "D1"
        elif c in ["D-2", "D2"]:
            col_map[c] = "D2"
        elif c in ["D-3", "D3"]:
            col_map[c] = "D3"
        elif c in ["D-4", "D4"]:
            col_map[c] = "D4"
        elif c in ["D-5", "D5"]:
            col_map[c] = "D5"
        elif "SHINING" in c and "%" not in c:
            col_map[c] = "SHINING_CNT"
        elif "RISING" in c and "%" not in c:
            col_map[c] = "RISING_CNT"
        elif "BLOOMING" in c and "%" not in c:
            col_map[c] = "BLOOMING_CNT"
        elif "SHINING" in c and "%" in c:
            col_map[c] = "SHINING_PCT"
        elif "RISING" in c and "%" in c:
            col_map[c] = "RISING_PCT"
        elif "BLOOMING" in c and "%" in c:
            col_map[c] = "BLOOMING_PCT"

    df = df.rename(columns=col_map)
    if "UDISE" not in df.columns:
        raise ValueError("STARS sheet lo 'SCHOOL CODE' / 'UDISE' column kanipinchaledu.")

    df["UDISE"] = df["UDISE"].apply(_clean_udise)
    df = df[df["UDISE"].str.len() >= 6].copy()

    num_cols = ["STARS_TOTAL", "GRADE_A", "GRADE_B", "GRADE_C", "D1", "D2", "D3", "D4", "D5"]
    for nc in num_cols:
        if nc not in df.columns:
            df[nc] = 0
        df[nc] = df[nc].apply(lambda x: _num(x, False))

    if "SHINING_CNT" not in df.columns:
        df["SHINING_CNT"] = df["GRADE_A"]
    else:
        df["SHINING_CNT"] = df["SHINING_CNT"].apply(lambda x: _num(x, False))

    if "RISING_CNT" not in df.columns:
        df["RISING_CNT"] = df["GRADE_B"] + df["GRADE_C"]
    else:
        df["RISING_CNT"] = df["RISING_CNT"].apply(lambda x: _num(x, False))

    if "BLOOMING_CNT" not in df.columns:
        df["BLOOMING_CNT"] = df["D1"] + df["D2"] + df["D3"] + df["D4"] + df["D5"]
    else:
        df["BLOOMING_CNT"] = df["BLOOMING_CNT"].apply(lambda x: _num(x, False))

    for idx, r in df.iterrows():
        tot = int(r["STARS_TOTAL"]) if int(r["STARS_TOTAL"]) > 0 else int(r["SHINING_CNT"] + r["RISING_CNT"] + r["BLOOMING_CNT"])
        df.at[idx, "STARS_TOTAL"] = tot
        df.at[idx, "SHINING_PCT"] = round((r["SHINING_CNT"] / tot * 100), 2) if tot > 0 else 0.0
        df.at[idx, "RISING_PCT"] = round((r["RISING_CNT"] / tot * 100), 2) if tot > 0 else 0.0
        df.at[idx, "BLOOMING_PCT"] = round((r["BLOOMING_CNT"] / tot * 100), 2) if tot > 0 else 0.0

    return df


def _read_multiheader_sheet(raw_df, mode="SA1"):
    hdr_idx = 0
    for i in range(min(10, len(raw_df))):
        row_vals = [str(x).upper() for x in raw_df.iloc[i].tolist()]
        if any("UDISE" in v for v in row_vals):
            hdr_idx = i
            break

    top_row = raw_df.iloc[hdr_idx].ffill().fillna("").astype(str).str.strip().str.upper().tolist()
    data = raw_df.iloc[hdr_idx + 2:].copy().reset_index(drop=True)

    udise_col = next((i for i, v in enumerate(top_row) if "UDISE" in v), 2)
    ssc_col = next((i for i, v in enumerate(top_row) if "SSC CODE" in v), 1)
    div_col = next((i for i, v in enumerate(top_row) if "DIVISION" in v), 3)
    mandal_col = next((i for i, v in enumerate(top_row) if "MANDAL" in v), 4)
    sch_col = next((i for i, v in enumerate(top_row) if "SCHOOL NAME" in v), 5)
    mgt_col = next((i for i, v in enumerate(top_row) if "MGT" in v), 6)

    sub_keys = ["S1", "S2", "S3", "S4", "S5", "S6", "S7"]
    records = []

    for _, row in data.iterrows():
        udise = _clean_udise(row.iloc[udise_col] if udise_col < len(row) else "")
        if len(udise) < 6:
            continue

        rec = {
            "UDISE": udise,
            "SSC_CODE": str(row.iloc[ssc_col]).replace(".0", "").strip() if ssc_col < len(row) else "",
            "DIVISION": str(row.iloc[div_col]).strip() if div_col < len(row) else "",
            "MANDAL": str(row.iloc[mandal_col]).strip() if mandal_col < len(row) else "",
            "SCHOOL_NAME": str(row.iloc[sch_col]).strip() if sch_col < len(row) else "",
            "MGT": str(row.iloc[mgt_col]).strip() if mgt_col < len(row) else "",
            "ROLL_6_9": _num(row.iloc[7]) if len(row) > 7 else 0,
            "ROLL_10": _num(row.iloc[8]) if len(row) > 8 else 0,
            "ROLL_TOT": _num(row.iloc[9]) if len(row) > 9 else 0,
        }

        ov_app = _num(row.iloc[10]) if len(row) > 10 else 0
        ov_pass = _num(row.iloc[11]) if len(row) > 11 else 0
        ov_fail = _num(row.iloc[12]) if len(row) > 12 else 0
        ov_pct = _num(row.iloc[13], True) if len(row) > 13 else 0.0
        if ov_pct == 0 and ov_app > 0:
            ov_pct = round((ov_fail / ov_app * 100) if mode == "SA1" else (ov_pass / ov_app * 100), 2)

        rec[f"{mode}_OV_APP"] = ov_app
        rec[f"{mode}_OV_PASS"] = ov_pass
        rec[f"{mode}_OV_FAIL"] = ov_fail
        rec[f"{mode}_OV_PCT"] = ov_pct

        for idx_s, sk in enumerate(sub_keys):
            base = 14 + idx_s * 4
            s_app = _num(row.iloc[base]) if len(row) > base else 0
            s_pass = _num(row.iloc[base + 1]) if len(row) > base + 1 else 0
            s_fail = _num(row.iloc[base + 2]) if len(row) > base + 2 else 0
            s_pct = _num(row.iloc[base + 3], True) if len(row) > base + 3 else 0.0
            if s_pct == 0 and s_app > 0:
                s_pct = round((s_fail / s_app * 100) if mode == "SA1" else (s_pass / s_app * 100), 2)

            rec[f"{mode}_{sk}_APP"] = s_app
            rec[f"{mode}_{sk}_PASS"] = s_pass
            rec[f"{mode}_{sk}_FAIL"] = s_fail
            rec[f"{mode}_{sk}_PCT"] = s_pct

        records.append(rec)

    return pd.DataFrame(records)


def _read_sa1_marks_sheet(raw_df):
    sub_codes = ["S1", "S2", "S3", "S4", "S5", "S6", "S7"]
    empty_cols = [
        "UDISE", "HM_TOTAL", "HM_A", "HM_B", "HM_C", "HM_D1", "HM_D2", "HM_D3", "HM_D4", "HM_D5",
        "HM_SHINING", "HM_RISING", "HM_BLOOMING", "HM_BLOOMING_PCT",
    ]
    for grp_tag in ["D1", "D24", "D5"]:
        for sc in sub_codes:
            empty_cols.append(f"HM_{grp_tag}_{sc}")

    if raw_df is None or raw_df.empty:
        return pd.DataFrame(columns=empty_cols)

    norm_cols = [str(c).strip().upper().replace("\n", " ") for c in raw_df.columns]

    def _find_col(keywords, default_idx=None):
        for kw in keywords:
            for idx, c in enumerate(norm_cols):
                if kw in c:
                    return idx
        return default_idx

    idx_udise = _find_col(["SCHOOL_CODE", "SCHOOL CODE", "UDISE"], 2)
    idx_st_name = _find_col(["STUDENT_NAME", "STUDENT NAME"], 5)

    subject_defs = [
        ("S1", ["FIRST LANGUAGE", "1ST LANGUAGE", "TELUGU"]),
        ("S2", ["SECOND LANGUAGE", "2ND LANGUAGE", "HINDI"]),
        ("S3", ["ENGLISH"]),
        ("S4", ["MATHEMATICS", "MATHEM"]),
        ("S5", ["SCIENCE"]),
        ("S6", ["SOCIAL"]),
        ("S7", ["SANSKRIT"]),
    ]

    sub_pairs = []
    for sk, kws in subject_defs:
        m_idx = _find_col(kws, None)
        if m_idx is not None:
            pf_idx = m_idx + 1 if (m_idx + 1 < len(norm_cols) and "PASS" in norm_cols[m_idx + 1]) else None
            sub_pairs.append((sk, m_idx, pf_idx))

    agg = {}
    for _, r in raw_df.iterrows():
        udise = _clean_udise(r.iloc[idx_udise]) if idx_udise is not None else ""
        st_name = str(r.iloc[idx_st_name]).strip() if idx_st_name is not None and pd.notna(r.iloc[idx_st_name]) else ""
        if len(udise) < 6 or not st_name or st_name.upper() in ["NAN", "NONE", "STUDENT_NAME"]:
            continue

        valid_marks = []
        failed_sks = []
        d5_sks = []

        for sk, m_idx, pf_idx in sub_pairs:
            m_val = _parse_mark(r.iloc[m_idx])
            pf_val = r.iloc[pf_idx] if pf_idx is not None else None
            pf_str = str(pf_val).strip().upper() if pd.notna(pf_val) else ""

            if m_val is None and pf_str not in ["FAIL", "F", "PASS", "P"]:
                continue

            mark_num = m_val if m_val is not None else 0.0
            valid_marks.append(mark_num)

            if _is_fail_flag(pf_val, m_val):
                failed_sks.append(sk)
            elif 35 <= mark_num < 45:
                d5_sks.append(sk)

        if not valid_marks:
            continue

        if udise not in agg:
            rec = {
                "UDISE": udise,
                "HM_TOTAL": 0, "HM_A": 0, "HM_B": 0, "HM_C": 0,
                "HM_D1": 0, "HM_D2": 0, "HM_D3": 0, "HM_D4": 0, "HM_D5": 0,
            }
            for grp_tag in ["D1", "D24", "D5"]:
                for sc in sub_codes:
                    rec[f"HM_{grp_tag}_{sc}"] = 0
            agg[udise] = rec

        rec = agg[udise]
        rec["HM_TOTAL"] += 1
        fail_cnt = len(failed_sks)
        min_mark = min(valid_marks)

        if fail_cnt == 1:
            rec["HM_D1"] += 1
            for sk in failed_sks:
                rec[f"HM_D1_{sk}"] += 1
        elif fail_cnt == 2:
            rec["HM_D2"] += 1
            for sk in failed_sks:
                rec[f"HM_D24_{sk}"] += 1
        elif fail_cnt == 3:
            rec["HM_D3"] += 1
            for sk in failed_sks:
                rec[f"HM_D24_{sk}"] += 1
        elif fail_cnt >= 4:
            rec["HM_D4"] += 1
            for sk in failed_sks:
                rec[f"HM_D24_{sk}"] += 1
        elif min_mark < 45:
            rec["HM_D5"] += 1
            for sk in d5_sks:
                rec[f"HM_D5_{sk}"] += 1
        elif min_mark < 60:
            rec["HM_C"] += 1
        elif min_mark < 80:
            rec["HM_B"] += 1
        else:
            rec["HM_A"] += 1

    out_rows = []
    for udise, rec in agg.items():
        tot = rec["HM_TOTAL"]
        rec["HM_SHINING"] = rec["HM_A"]
        rec["HM_RISING"] = rec["HM_B"] + rec["HM_C"]
        rec["HM_BLOOMING"] = rec["HM_D1"] + rec["HM_D2"] + rec["HM_D3"] + rec["HM_D4"] + rec["HM_D5"]
        rec["HM_BLOOMING_PCT"] = round((rec["HM_BLOOMING"] / tot * 100), 2) if tot > 0 else 0.0
        out_rows.append(rec)

    return pd.DataFrame(out_rows) if out_rows else pd.DataFrame(columns=empty_cols)


# ==================== SCHOOL-WISE 2-PAGE A4 LANDSCAPE PDF ====================
class SchoolLandscapePDF(FPDF):
    def __init__(self):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.set_auto_page_break(auto=False)

    def draw_header_bar(self, row, page_num):
        self.set_fill_color(20, 45, 85)
        self.rect(8, 6, 281, 16, "F")

        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(11, 8)
        self.cell(200, 5.5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)

        self.set_font("Helvetica", "B", 10)
        self.set_xy(205, 8)
        self.cell(81, 5.5, f"MISSION MARCH SSC 2027 - PHASE II | PAGE {page_num}/2", align="R")

        self.set_font("Helvetica", "", 9)
        self.set_text_color(225, 235, 250)
        self.set_xy(11, 14.5)
        self.cell(275, 5, "SCHOOL-SPECIFIC ACADEMIC DIAGNOSTICS & HEADMASTER REVIEW REPORT CARD", ln=1)

        self.set_fill_color(242, 246, 252)
        self.set_draw_color(180, 195, 220)
        self.rect(8, 23.5, 281, 17.5, "FD")

        self.set_text_color(15, 30, 60)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(11, 25)
        sch_title = f"{row['SCHOOL_NAME']}  (UDISE: {row['UDISE']}  |  SSC Code: {row.get('SSC_CODE', '-')})"
        self.cell(275, 6, sch_title[:105], ln=1)

        self.set_font("Helvetica", "B", 9)
        self.set_text_color(45, 55, 75)
        self.set_xy(11, 32.5)
        r69 = int(row.get("ROLL_6_9", 0))
        r10 = int(row.get("ROLL_10", 0))
        rtot = int(row.get("ROLL_TOT", 0))
        meta_line = f"Division: {row.get('DIVISION', '-')}   |   Mandal: {row['MANDAL']}   |   Management: {row.get('MGT', '-')}   |   Present Roll -> 6th-9th: {r69}  |  10th Roll: {r10}  |  Total Roll: {rtot}"
        self.cell(275, 5.5, meta_line, ln=1)

    def draw_footer(self, row):
        self.set_draw_color(190, 200, 215)
        self.line(8, 199, 289, 199)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(90, 100, 115)
        self.set_xy(8, 200.5)
        self.cell(180, 5, f"O/o District Educational Officer, West Godavari, Bhimavaram | School: {row['SCHOOL_NAME'][:55]}", align="L")
        self.cell(101, 5, "HM Review Meeting - Mission March SSC 2027", align="R")

    def _draw_stars_table(self, y_top, vals_list, h_hdr=8.0, h_val=10.5):
        b_widths = [25, 23, 23, 23, 25, 25, 25, 25, 25, 31, 31]
        b_headers = ["Total", "Grade A", "Grade B", "Grade C", "D-1 (1 Fail)", "D-2 (2 Fail)", "D-3 (3 Fail)", "D-4 (4+ Fail)", "D-5 (35-44%)", "Blooming Total", "Blooming %"]
        self.set_xy(8, y_top)
        self.set_fill_color(30, 55, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.2)
        for w, h in zip(b_widths, b_headers):
            self.cell(w, h_hdr, h, border=1, align="C", fill=True)

        self.set_xy(8, y_top + h_hdr)
        self.set_font("Helvetica", "B", 11)
        for idx_b, (w, v) in enumerate(zip(b_widths, vals_list)):
            if idx_b >= 4:
                self.set_fill_color(255, 242, 242)
                self.set_text_color(170, 20, 20)
            else:
                self.set_fill_color(248, 251, 255)
                self.set_text_color(20, 30, 50)
            self.cell(w, h_val, v, border=1, align="C", fill=True)

    def add_school_report(self, row):
        self.add_page()
        self.draw_header_bar(row, 1)

        ssc_app = int(row.get("SSC_OV_APP", 0))
        ssc_pass = int(row.get("SSC_OV_PASS", 0))
        ssc_fail = int(row.get("SSC_OV_FAIL", 0))
        ssc_fail_pct = round((ssc_fail / ssc_app * 100), 2) if ssc_app > 0 else 0.0

        sa1_app = int(row.get("SA1_OV_APP", 0))
        sa1_pass = int(row.get("SA1_OV_PASS", 0))
        sa1_fail = int(row.get("SA1_OV_FAIL", 0))
        sa1_fail_pct = float(row.get("SA1_OV_PCT", 0.0))
        sa1_pass_pct = round(100.0 - sa1_fail_pct, 2) if sa1_app > 0 else 0.0

        self.set_fill_color(235, 245, 255)
        self.set_draw_color(40, 100, 180)
        self.rect(8, 44, 138, 24, "FD")
        self.set_font("Helvetica", "B", 10)
        self.set_text_color(20, 60, 130)
        self.set_xy(11, 46.5)
        self.cell(132, 6, "BENCHMARK: SSC - 2026 PUBLIC EXAMINATION OVERALL RESULT", ln=1)
        self.set_font("Helvetica", "B", 11)
        self.set_text_color(20, 20, 20)
        self.set_xy(11, 55)
        self.cell(132, 8, f"Appeared: {ssc_app}   |   Passed: {ssc_pass}   |   Failed: {ssc_fail}   |   Fail %: {ssc_fail_pct:.2f}%")

        self.set_fill_color(255, 244, 235)
        self.set_draw_color(200, 95, 30)
        self.rect(151, 44, 138, 24, "FD")
        self.set_font("Helvetica", "B", 10)
        self.set_text_color(170, 65, 10)
        self.set_xy(154, 46.5)
        self.cell(132, 6, "CURRENT STATUS: PRESENT CLASS X SA-1 OVERALL RESULT", ln=1)
        self.set_font("Helvetica", "B", 11)
        self.set_text_color(20, 20, 20)
        self.set_xy(154, 55)
        self.cell(132, 8, f"Appeared: {sa1_app}  |  Pass: {sa1_pass} ({sa1_pass_pct:.1f}%)  |  Fail: {sa1_fail} (Fail %: {sa1_fail_pct:.2f}%)")

        self.set_font("Helvetica", "B", 11)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 72)
        self.cell(281, 7, "SUBJECT-WISE COMPARATIVE ANALYSIS: SSC-2026 vs PRESENT SA-1 (ALL 7 SUBJECTS)", ln=1)

        widths = [55, 18, 18, 18, 22, 18, 18, 18, 22, 74]
        w_ssc_group = sum(widths[1:5])
        w_sa1_group = sum(widths[5:9])

        self.set_xy(8, 80)
        self.set_fill_color(18, 42, 80)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 9.5)
        self.cell(widths[0], 9, "", border="LTR", align="C", fill=True)

        self.set_fill_color(28, 75, 140)
        self.cell(w_ssc_group, 9, "SSC RESULT 2026", border=1, align="C", fill=True)

        self.set_fill_color(165, 65, 18)
        self.cell(w_sa1_group, 9, "SA-1 RESULT 2027", border=1, align="C", fill=True)

        self.set_fill_color(18, 42, 80)
        self.cell(widths[9], 9, "", border="LTR", align="C", fill=True)

        sub_headers = ["SUBJECT", "App", "Pass", "Fail", "Fail%", "App", "Pass", "Fail", "Fail%", "DIAGNOSTIC STATUS & PRIORITY"]
        self.set_xy(8, 89)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 9)
        for idx_h, (w, h) in enumerate(zip(widths, sub_headers)):
            if idx_h == 0 or idx_h == 9:
                self.set_fill_color(18, 42, 80)
                brd = "LBR"
            elif 1 <= idx_h <= 4:
                self.set_fill_color(35, 90, 160)
                brd = 1
            else:
                self.set_fill_color(185, 80, 28)
                brd = 1
            self.cell(w, 9, h, border=brd, align="C", fill=True)

        subjects = [
            ("S1", "1st Language (Telugu)"),
            ("S2", "2nd Language (Hindi)"),
            ("S3", "English"),
            ("S4", "Mathematics"),
            ("S5", "General Science"),
            ("S6", "Social Studies"),
            ("S7", "Sanskrit / Composite"),
        ]

        y_curr = 98
        row_h = 13.5
        for sk, sname in subjects:
            s_app = int(row.get(f"SSC_{sk}_APP", 0))
            s_pass = int(row.get(f"SSC_{sk}_PASS", 0))
            s_fail = int(row.get(f"SSC_{sk}_FAIL", 0))
            s_fpct = round((s_fail / s_app * 100), 1) if s_app > 0 else 0.0

            a_app = int(row.get(f"SA1_{sk}_APP", 0))
            a_pass = int(row.get(f"SA1_{sk}_PASS", 0))
            a_fail = int(row.get(f"SA1_{sk}_FAIL", 0))
            a_fpct = float(row.get(f"SA1_{sk}_PCT", 0.0))

            if a_app == 0 and s_app == 0:
                status_txt = "Not Applicable / Zero Roll"
                row_bg = (248, 249, 250)
                st_color = (110, 110, 110)
            elif a_fail > 0 and a_fpct >= 25.0:
                status_txt = f"CRITICAL FOCUS ({a_fail} Failed)"
                row_bg = (255, 235, 235)
                st_color = (180, 20, 20)
            elif a_fail > 0:
                status_txt = f"Remedial Needed ({a_fail} Failed)"
                row_bg = (255, 248, 230)
                st_color = (160, 95, 0)
            else:
                status_txt = "100% Pass in SA-1"
                row_bg = (235, 250, 240)
                st_color = (15, 115, 50)

            self.set_xy(8, y_curr)
            self.set_fill_color(*row_bg)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "B", 10)
            self.cell(widths[0], row_h, f"  {sname}", border=1, align="L", fill=True)

            self.set_font("Helvetica", "B", 10)
            vals = [f"{s_app}", f"{s_pass}", f"{s_fail}", f"{s_fpct:.1f}%", f"{a_app}", f"{a_pass}", f"{a_fail}", f"{a_fpct:.1f}%"]
            for w, v in zip(widths[1:9], vals):
                self.cell(w, row_h, v, border=1, align="C", fill=True)

            self.set_font("Helvetica", "B", 9.5)
            self.set_text_color(*st_color)
            self.cell(widths[9], row_h, status_txt, border=1, align="C", fill=True)
            y_curr += row_h

        self.draw_footer(row)

        self.add_page()
        self.draw_header_bar(row, 2)

        tot_s = int(row.get("STARS_TOTAL", 0))
        sh_cnt = int(row.get("SHINING_CNT", 0))
        ri_cnt = int(row.get("RISING_CNT", 0))
        bl_cnt = int(row.get("BLOOMING_CNT", 0))
        bl_pct = float(row.get("BLOOMING_PCT", 0.0))
        gr_a = int(row.get("GRADE_A", 0))
        gr_b = int(row.get("GRADE_B", 0))
        gr_c = int(row.get("GRADE_C", 0))
        d1 = int(row.get("D1", 0))
        d2 = int(row.get("D2", 0))
        d3 = int(row.get("D3", 0))
        d4 = int(row.get("D4", 0))
        d5 = int(row.get("D5", 0))

        self.set_xy(8, 43)
        self.set_font("Helvetica", "B", 9.8)
        self.set_text_color(20, 45, 85)
        self.cell(155, 6, "1. MISSION MARCH SSC 2027 - STUDENT CATEGORISATION (AS PER STATE DATA)", ln=0)

        self.set_font("Helvetica", "B", 8.8)
        self.set_text_color(15, 105, 45)
        self.cell(126, 6, f"Shining: {sh_cnt}   |   Rising: {ri_cnt}   |   Blooming: {bl_cnt} ({bl_pct:.1f}%)", align="R", ln=1)

        state_vals = [f"{tot_s}", f"{gr_a}", f"{gr_b}", f"{gr_c}", f"{d1}", f"{d2}", f"{d3}", f"{d4}", f"{d5}", f"{bl_cnt}", f"{bl_pct:.2f}%"]
        self._draw_stars_table(49.5, state_vals, h_hdr=7.5, h_val=9.5)

        hm_tot = int(row.get("HM_TOTAL", 0))
        hm_sh = int(row.get("HM_SHINING", 0))
        hm_ri = int(row.get("HM_RISING", 0))
        hm_bl = int(row.get("HM_BLOOMING", 0))
        hm_bl_pct = float(row.get("HM_BLOOMING_PCT", 0.0))
        hm_a = int(row.get("HM_A", 0))
        hm_b = int(row.get("HM_B", 0))
        hm_c = int(row.get("HM_C", 0))
        hm_d1 = int(row.get("HM_D1", 0))
        hm_d2 = int(row.get("HM_D2", 0))
        hm_d3 = int(row.get("HM_D3", 0))
        hm_d4 = int(row.get("HM_D4", 0))
        hm_d5 = int(row.get("HM_D5", 0))
        hm_d24_students = hm_d2 + hm_d3 + hm_d4

        self.set_xy(8, 69.5)
        self.set_font("Helvetica", "B", 9.8)
        self.set_text_color(155, 55, 10)
        self.cell(165, 6, "2. AS PER SA-1 MARKS (HMs SUBMITTED MARKS - CATEGORISATION)", ln=0)

        self.set_font("Helvetica", "B", 8.8)
        self.set_text_color(170, 25, 25)
        if hm_tot > 0:
            self.cell(116, 6, f"Shining: {hm_sh}   |   Rising: {hm_ri}   |   Blooming: {hm_bl} ({hm_bl_pct:.1f}%)", align="R", ln=1)
        else:
            self.cell(116, 6, "(SA 1-MARKS Sheet Data Not Available for this School)", align="R", ln=1)

        hm_vals = [f"{hm_tot}", f"{hm_a}", f"{hm_b}", f"{hm_c}", f"{hm_d1}", f"{hm_d2}", f"{hm_d3}", f"{hm_d4}", f"{hm_d5}", f"{hm_bl}", f"{hm_bl_pct:.2f}%"]
        self._draw_stars_table(76, hm_vals, h_hdr=7.5, h_val=9.5)

        sub_list = [
            ("S1", "1st Language (Telugu)"),
            ("S2", "2nd Language (Hindi)"),
            ("S3", "English"),
            ("S4", "Mathematics"),
            ("S5", "General Science"),
            ("S6", "Social Studies"),
            ("S7", "Sanskrit / Composite"),
        ]

        tables_spec = [
            (8, "1. D-1 (1 SUBJECT FAILED)", "HM_D1", "Failed", (28, 75, 140), (242, 247, 255), "TOTAL D-1 STUDENTS", hm_d1),
            (103, "2. D-2 TO D-4 (2+ SUBJECTS FAILED)", "HM_D24", "Failed", (175, 35, 35), (255, 243, 243), "TOTAL D-2 TO D-4 STUDENTS", hm_d24_students),
            (198, "3. D-5 (35-44% LOW PASS)", "HM_D5", "Students", (165, 95, 10), (255, 249, 235), "TOTAL D-5 STUDENTS", hm_d5),
        ]

        for x_box, t_title, prefix, cnt_label, hdr_rgb, row_tint, footer_lbl, matched_student_total in tables_spec:
            self.set_xy(x_box, 98)
            self.set_fill_color(*hdr_rgb)
            self.set_text_color(255, 255, 255)
            self.set_font("Helvetica", "B", 8.8)
            self.cell(91, 8, t_title, border=1, align="C", fill=True)

            self.set_xy(x_box, 106)
            self.set_fill_color(45, 55, 75)
            self.set_text_color(255, 255, 255)
            self.set_font("Helvetica", "B", 8.5)
            self.cell(63, 7.5, "  Subject", border=1, align="L", fill=True)
            self.cell(28, 7.5, cnt_label, border=1, align="C", fill=True)

            y_r = 113.5
            for idx_sub, (sk, sname) in enumerate(sub_list):
                cnt_val = int(row.get(f"{prefix}_{sk}", 0))
                self.set_xy(x_box, y_r)
                if cnt_val > 0:
                    self.set_fill_color(*row_tint)
                    self.set_text_color(20, 25, 35)
                else:
                    self.set_fill_color(252, 252, 253)
                    self.set_text_color(120, 125, 135)

                self.set_font("Helvetica", "B", 8.8)
                self.cell(63, 10.5, f"  {sname}", border=1, align="L", fill=True)

                self.set_font("Helvetica", "B", 10)
                if cnt_val > 0:
                    self.set_text_color(*hdr_rgb)
                self.cell(28, 10.5, f"{cnt_val}", border=1, align="C", fill=True)
                y_r += 10.5

            self.set_xy(x_box, y_r)
            self.set_fill_color(235, 240, 248)
            self.set_text_color(15, 25, 45)
            self.set_font("Helvetica", "B", 8.8)
            self.cell(63, 9.0, f"  {footer_lbl}", border=1, align="L", fill=True)
            self.set_font("Helvetica", "B", 10.5)
            self.set_text_color(*hdr_rgb)
            self.cell(28, 9.0, f"{matched_student_total}", border=1, align="C", fill=True)

        self.draw_footer(row)


# ==================== WORD (.DOCX) A4 PORTRAIT FULL-PAGE DISTRICT MANDAL REVIEW CARD ====================
def _set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=25, bottom=25, left=25, right=25):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_exact_width(cell, width_inches):
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(int(width_inches * 1440)))
    tcW.set(qn('w:type'), 'dxa')
    tcPr.append(tcW)


def _force_full_table_layout(table, total_width_in, col_widths_in, border_color="78909C"):
    tblPr = table._tbl.tblPr
    tblW = parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(total_width_in * 1440)}" w:type="dxa"/>')
    tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>
        </w:tblBorders>
    ''')
    tblPr.append(tblW)
    tblPr.append(tblLayout)
    tblPr.append(borders)

    tblGrid = table._tbl.tblGrid
    for gridCol in list(tblGrid):
        tblGrid.remove(gridCol)
    for w_in in col_widths_in:
        gc = OxmlElement('w:gridCol')
        gc.set(qn('w:w'), str(int(w_in * 1440)))
        tblGrid.append(gc)


def _format_cell(cell, text, font_size=8.0, bold=True, color_rgb=(20, 25, 35), align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex=None, pad_v=20, pad_h=20):
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(cell, top=pad_v, bottom=pad_v, left=pad_h, right=pad_h)
    if bg_hex:
        _set_cell_bg(cell, bg_hex)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    run = p.add_run(str(text))
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.bold = bold
    run.font.color.rgb = RGBColor(*color_rgb)


def _prepare_mandal_summary(merged_df):
    valid_df = merged_df.copy()
    valid_df["MANDAL_CLEAN"] = valid_df["MANDAL"].apply(_normalize_mandal)
    valid_df = valid_df[~valid_df["MANDAL_CLEAN"].isin(["", "-", "NAN", "NONE"])].copy()

    sum_cols = [c for c in valid_df.columns if c not in [
        "UDISE", "SCHOOL_NAME", "MANDAL", "MANDAL_CLEAN", "DIVISION", "MGT", "SSC_CODE", "DISTRICT"
    ] and not c.endswith("_PCT")]

    mandal_grp = valid_df.groupby("MANDAL_CLEAN", as_index=False)[sum_cols].sum()
    sch_cnt_df = valid_df.groupby("MANDAL_CLEAN", as_index=False)["UDISE"].nunique().rename(columns={"UDISE": "SCH_CNT"})
    mandal_df = pd.merge(sch_cnt_df, mandal_grp, on="MANDAL_CLEAN").sort_values("MANDAL_CLEAN").reset_index(drop=True)
    return mandal_df


def generate_district_mandal_word_portrait(merged_df):
    mandal_df = _prepare_mandal_summary(merged_df)
    tot_schools = int(mandal_df["SCH_CNT"].sum())
    tot_roll_10 = int(mandal_df["ROLL_10"].sum())

    doc = Document()

    USABLE_W = 7.77
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.25)
    sec.bottom_margin = Inches(0.25)
    sec.left_margin = Inches(0.25)
    sec.right_margin = Inches(0.25)

    def _add_banner(page_no, subtitle):
        w_ban = [5.37, 2.40]
        tbl_h = doc.add_table(rows=1, cols=2)
        tbl_h.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_h.autofit = False
        _force_full_table_layout(tbl_h, USABLE_W, w_ban, border_color="142D55")
        tbl_h.rows[0].height = Inches(0.55)
        tbl_h.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

        c0, c1 = tbl_h.rows[0].cells[0], tbl_h.rows[0].cells[1]
        _set_cell_exact_width(c0, w_ban[0])
        _set_cell_exact_width(c1, w_ban[1])
        _set_cell_bg(c0, "142D55")
        _set_cell_bg(c1, "142D55")
        _set_cell_margins(c0, top=50, bottom=50, left=90, right=40)
        _set_cell_margins(c1, top=50, bottom=50, left=40, right=90)
        c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(1)
        r0 = p0.add_run("SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT\n")
        r0.font.name = "Calibri"
        r0.font.size = Pt(11)
        r0.bold = True
        r0.font.color.rgb = RGBColor(255, 255, 255)

        r0_sub = p0.add_run(subtitle)
        r0_sub.font.name = "Calibri"
        r0_sub.font.size = Pt(8.5)
        r0_sub.bold = True
        r0_sub.font.color.rgb = RGBColor(220, 235, 255)

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(1)
        r1 = p1.add_run(f"STATE REVIEW BRIEF | PAGE {page_no}/2\n")
        r1.font.name = "Calibri"
        r1.font.size = Pt(9.5)
        r1.bold = True
        r1.font.color.rgb = RGBColor(255, 230, 150)

        r1_sub = p1.add_run(f"High Schools: {tot_schools} | Class X Roll: {tot_roll_10:,}")
        r1_sub.font.name = "Calibri"
        r1_sub.font.size = Pt(8.5)
        r1_sub.bold = True
        r1_sub.font.color.rgb = RGBColor(235, 242, 255)

    def _add_footer_note():
        p_f = doc.add_paragraph()
        p_f.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_f.paragraph_format.space_before = Pt(4)
        p_f.paragraph_format.space_after = Pt(0)
        rf = p_f.add_run("O/o District Educational Officer, West Godavari, Bhimavaram  |  District Collector's State Review - Mission March SSC 2027")
        rf.font.name = "Calibri"
        rf.font.size = Pt(8.0)
        rf.italic = True
        rf.font.color.rgb = RGBColor(80, 90, 105)

    # ==================== PAGE 1: FULL-PAGE MANDAL-WISE CONSOLIDATED ABSTRACT ====================
    _add_banner(1, "MANDAL-WISE PERFORMANCE ABSTRACT (SSC-2026 vs SA-1 2027 & MISSION MARCH STARS)")

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(2)
    p_gap.paragraph_format.space_after = Pt(2)

    col_widths_p1 = [
        0.24, 1.21, 0.30,
        0.39, 0.39, 0.35, 0.45,
        0.39, 0.39, 0.35, 0.45,
        0.43, 0.41, 0.41, 0.41, 0.56, 0.64
    ]

    n_mandals = len(mandal_df)
    tbl1 = doc.add_table(rows=n_mandals + 3, cols=17)
    tbl1.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl1.autofit = False
    _force_full_table_layout(tbl1, USABLE_W, col_widths_p1, border_color="78909C")

    hdr0_h = 0.34
    hdr1_h = 0.34
    tot_h = 0.38
    avail_data_h = 10.12 - (hdr0_h + hdr1_h + tot_h)
    data_row_h = max(0.32, min(0.46, avail_data_h / max(n_mandals, 1)))

    tbl1.rows[0].height = Inches(hdr0_h)
    tbl1.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    tbl1.rows[1].height = Inches(hdr1_h)
    tbl1.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

    r0_cells = tbl1.rows[0].cells
    c_prof = r0_cells[0].merge(r0_cells[2])
    c_ssc = r0_cells[3].merge(r0_cells[6])
    c_sa1 = r0_cells[7].merge(r0_cells[10])
    c_stars = r0_cells[11].merge(r0_cells[16])

    _format_cell(c_prof, "MANDAL PROFILE", 8.2, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "142D55", 20, 15)
    _format_cell(c_ssc, "SSC PUBLIC EXAM - 2026", 8.2, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "1C5091", 20, 15)
    _format_cell(c_sa1, "PRESENT CLASS X SA-1 (2026-27)", 8.2, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "AA4414", 20, 15)
    _format_cell(c_stars, "MISSION MARCH SSC 2027 - STARS", 8.2, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "16693A", 20, 15)

    sub_hdrs_p1 = [
        "Sl", "Mandal Name", "Sch",
        "App", "Pass", "Fail", "Pass%",
        "App", "Pass", "Fail", "Pass%",
        "Total", "Shin", "Ris", "Blm", "State Bl%", "HM SA1 Bl%"
    ]
    hdr_bgs = [
        "203C69", "203C69", "203C69",
        "2862AA", "2862AA", "2862AA", "2862AA",
        "BE521E", "BE521E", "BE521E", "BE521E",
        "1E7D46", "1E7D46", "1E7D46", "1E7D46", "1E7D46", "1E7D46"
    ]
    for c_i, (h_txt, bg_c) in enumerate(zip(sub_hdrs_p1, hdr_bgs)):
        cell = tbl1.rows[1].cells[c_i]
        _set_cell_exact_width(cell, col_widths_p1[c_i])
        _format_cell(cell, h_txt, 7.5, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, bg_c, 20, 12)

    for idx_m, r in mandal_df.iterrows():
        t_row = tbl1.rows[idx_m + 2]
        t_row.height = Inches(data_row_h)
        t_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        row_cells = t_row.cells
        bg_row = "FFFFFF" if idx_m % 2 == 0 else "F4F7FC"

        ssc_a = int(r["SSC_OV_APP"])
        ssc_p = int(r["SSC_OV_PASS"])
        ssc_f = int(r["SSC_OV_FAIL"])
        ssc_ppct = round((ssc_p / ssc_a * 100), 1) if ssc_a > 0 else 0.0

        sa1_a = int(r["SA1_OV_APP"])
        sa1_p = int(r["SA1_OV_PASS"])
        sa1_f = int(r["SA1_OV_FAIL"])
        sa1_ppct = round((sa1_p / sa1_a * 100), 1) if sa1_a > 0 else 0.0

        st_t = int(r["STARS_TOTAL"])
        st_sh = int(r["SHINING_CNT"])
        st_ri = int(r["RISING_CNT"])
        st_bl = int(r["BLOOMING_CNT"])
        st_bl_pct = round((st_bl / st_t * 100), 1) if st_t > 0 else 0.0

        hm_t = int(r.get("HM_TOTAL", 0))
        hm_bl = int(r.get("HM_BLOOMING", 0))
        hm_bl_pct = round((hm_bl / hm_t * 100), 1) if hm_t > 0 else 0.0

        vals = [
            f"{idx_m + 1}",
            f"{r['MANDAL_CLEAN'][:20]}",
            f"{int(r['SCH_CNT'])}",
            f"{ssc_a}", f"{ssc_p}", f"{ssc_f}", f"{ssc_ppct:.1f}%",
            f"{sa1_a}", f"{sa1_p}", f"{sa1_f}", f"{sa1_ppct:.1f}%",
            f"{st_t}", f"{st_sh}", f"{st_ri}", f"{st_bl}", f"{st_bl_pct:.1f}%",
            f"{hm_bl_pct:.1f}%" if hm_t > 0 else "-"
        ]

        for c_i, val_txt in enumerate(vals):
            _set_cell_exact_width(row_cells[c_i], col_widths_p1[c_i])
            c_bg = bg_row
            c_fg = (20, 25, 35)
            al = WD_ALIGN_PARAGRAPH.LEFT if c_i == 1 else WD_ALIGN_PARAGRAPH.CENTER

            if c_i in [6, 10]:
                pv = ssc_ppct if c_i == 6 else sa1_ppct
                if pv < 75.0:
                    c_bg = "FFE8E8"
                    c_fg = (175, 20, 20)
                elif pv >= 90.0:
                    c_bg = "E8FAEE"
                    c_fg = (15, 115, 50)
            elif c_i in [15, 16] and val_txt != "-":
                bv = st_bl_pct if c_i == 15 else hm_bl_pct
                if bv >= 25.0:
                    c_bg = "FFEBEB"
                    c_fg = (175, 20, 20)

            _format_cell(row_cells[c_i], val_txt, 7.8, True, c_fg, al, c_bg, 20, 15)

    d_ssc_a = int(mandal_df["SSC_OV_APP"].sum())
    d_ssc_p = int(mandal_df["SSC_OV_PASS"].sum())
    d_ssc_f = int(mandal_df["SSC_OV_FAIL"].sum())
    d_ssc_ppct = round((d_ssc_p / d_ssc_a * 100), 1) if d_ssc_a > 0 else 0.0

    d_sa1_a = int(mandal_df["SA1_OV_APP"].sum())
    d_sa1_p = int(mandal_df["SA1_OV_PASS"].sum())
    d_sa1_f = int(mandal_df["SA1_OV_FAIL"].sum())
    d_sa1_ppct = round((d_sa1_p / d_sa1_a * 100), 1) if d_sa1_a > 0 else 0.0

    d_st_t = int(mandal_df["STARS_TOTAL"].sum())
    d_st_sh = int(mandal_df["SHINING_CNT"].sum())
    d_st_ri = int(mandal_df["RISING_CNT"].sum())
    d_st_bl = int(mandal_df["BLOOMING_CNT"].sum())
    d_st_bl_pct = round((d_st_bl / d_st_t * 100), 1) if d_st_t > 0 else 0.0

    d_hm_t = int(mandal_df["HM_TOTAL"].sum()) if "HM_TOTAL" in mandal_df.columns else 0
    d_hm_bl = int(mandal_df["HM_BLOOMING"].sum()) if "HM_BLOOMING" in mandal_df.columns else 0
    d_hm_bl_pct = round((d_hm_bl / d_hm_t * 100), 1) if d_hm_t > 0 else 0.0

    tot_row = tbl1.rows[n_mandals + 2]
    tot_row.height = Inches(tot_h)
    tot_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    tot_cells = tot_row.cells
    tot_vals = [
        "", "DISTRICT TOTAL", f"{tot_schools}",
        f"{d_ssc_a}", f"{d_ssc_p}", f"{d_ssc_f}", f"{d_ssc_ppct:.1f}%",
        f"{d_sa1_a}", f"{d_sa1_p}", f"{d_sa1_f}", f"{d_sa1_ppct:.1f}%",
        f"{d_st_t}", f"{d_st_sh}", f"{d_st_ri}", f"{d_st_bl}", f"{d_st_bl_pct:.1f}%",
        f"{d_hm_bl_pct:.1f}%" if d_hm_t > 0 else "-"
    ]
    for c_i, val_txt in enumerate(tot_vals):
        _set_cell_exact_width(tot_cells[c_i], col_widths_p1[c_i])
        al = WD_ALIGN_PARAGRAPH.LEFT if c_i == 1 else WD_ALIGN_PARAGRAPH.CENTER
        _format_cell(tot_cells[c_i], val_txt, 8.0, True, (255, 255, 255), al, "142D55", 20, 15)

    _add_footer_note()

    # ==================== PAGE 2: FULL-PAGE DISTRICT CATEGORISATION & SUBJECT DIAGNOSTICS ====================
    doc.add_page_break()
    _add_banner(2, "DISTRICT CONSOLIDATED CATEGORISATION & SUBJECT-WISE DIAGNOSTICS")

    def _add_sec_title(txt, color_rgb=(20, 45, 85)):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(txt)
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.bold = True
        r.font.color.rgb = RGBColor(*color_rgb)

    def _add_stars_strip_word(vals_list):
        w_strip = [0.70, 0.64, 0.64, 0.64, 0.69, 0.69, 0.69, 0.69, 0.69, 0.85, 0.85]
        h_strip = ["Total", "Grade A", "Grade B", "Grade C", "D-1 (1F)", "D-2 (2F)", "D-3 (3F)", "D-4 (4+F)", "D-5 (35-44)", "Blooming", "Bloom %"]
        t = doc.add_table(rows=2, cols=11)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        _force_full_table_layout(t, USABLE_W, w_strip, border_color="78909C")
        t.rows[0].height = Inches(0.36)
        t.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        t.rows[1].height = Inches(0.46)
        t.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

        for i, (h_t, v_t, w_in) in enumerate(zip(h_strip, vals_list, w_strip)):
            c_top = t.rows[0].cells[i]
            c_bot = t.rows[1].cells[i]
            _set_cell_exact_width(c_top, w_in)
            _set_cell_exact_width(c_bot, w_in)
            _format_cell(c_top, h_t, 8.2, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "1E375F", 20, 15)
            if i >= 4:
                _format_cell(c_bot, v_t, 10.2, True, (170, 20, 20), WD_ALIGN_PARAGRAPH.CENTER, "FFF2F2", 20, 15)
            else:
                _format_cell(c_bot, v_t, 10.2, True, (20, 30, 50), WD_ALIGN_PARAGRAPH.CENTER, "F8FBFF", 20, 15)

    gr_a = int(mandal_df["GRADE_A"].sum())
    gr_b = int(mandal_df["GRADE_B"].sum())
    gr_c = int(mandal_df["GRADE_C"].sum())
    d1 = int(mandal_df["D1"].sum())
    d2 = int(mandal_df["D2"].sum())
    d3 = int(mandal_df["D3"].sum())
    d4 = int(mandal_df["D4"].sum())
    d5 = int(mandal_df["D5"].sum())

    _add_sec_title(f"1. DISTRICT STUDENT CATEGORISATION (AS PER STATE DATA)  —  Shining: {d_st_sh:,} | Rising: {d_st_ri:,} | Blooming: {d_st_bl:,} ({d_st_bl_pct:.2f}%)", (20, 45, 85))
    state_vals = [f"{d_st_t:,}", f"{gr_a:,}", f"{gr_b:,}", f"{gr_c:,}", f"{d1:,}", f"{d2:,}", f"{d3:,}", f"{d4:,}", f"{d5:,}", f"{d_st_bl:,}", f"{d_st_bl_pct:.2f}%"]
    _add_stars_strip_word(state_vals)

    hm_sh = int(mandal_df["HM_SHINING"].sum()) if "HM_SHINING" in mandal_df.columns else 0
    hm_ri = int(mandal_df["HM_RISING"].sum()) if "HM_RISING" in mandal_df.columns else 0
    hm_a = int(mandal_df["HM_A"].sum()) if "HM_A" in mandal_df.columns else 0
    hm_b = int(mandal_df["HM_B"].sum()) if "HM_B" in mandal_df.columns else 0
    hm_c = int(mandal_df["HM_C"].sum()) if "HM_C" in mandal_df.columns else 0
    hm_d1 = int(mandal_df["HM_D1"].sum()) if "HM_D1" in mandal_df.columns else 0
    hm_d2 = int(mandal_df["HM_D2"].sum()) if "HM_D2" in mandal_df.columns else 0
    hm_d3 = int(mandal_df["HM_D3"].sum()) if "HM_D3" in mandal_df.columns else 0
    hm_d4 = int(mandal_df["HM_D4"].sum()) if "HM_D4" in mandal_df.columns else 0
    hm_d5 = int(mandal_df["HM_D5"].sum()) if "HM_D5" in mandal_df.columns else 0
    hm_d24_tot = hm_d2 + hm_d3 + hm_d4

    _add_sec_title(f"2. DISTRICT STUDENT CATEGORISATION (HMs SUBMITTED SA-1 MARKS)  —  Shining: {hm_sh:,} | Rising: {hm_ri:,} | Blooming: {d_hm_bl:,} ({d_hm_bl_pct:.2f}%)", (155, 55, 10))
    hm_vals = [f"{d_hm_t:,}", f"{hm_a:,}", f"{hm_b:,}", f"{hm_c:,}", f"{hm_d1:,}", f"{hm_d2:,}", f"{hm_d3:,}", f"{hm_d4:,}", f"{hm_d5:,}", f"{d_hm_bl:,}", f"{d_hm_bl_pct:.2f}%"]
    _add_stars_strip_word(hm_vals)

    _add_sec_title("3. DISTRICT SUBJECT-WISE PERFORMANCE (SSC-2026 vs SA-1 2027) & BLOOMING SUBJECT BREAKDOWN", (20, 45, 85))

    w_sub = [1.49, 0.49, 0.49, 0.45, 0.51, 0.49, 0.49, 0.45, 0.51, 0.59, 0.61, 0.60, 0.60]
    tbl_s = doc.add_table(rows=10, cols=13)
    tbl_s.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_s.autofit = False
    _force_full_table_layout(tbl_s, USABLE_W, w_sub, border_color="78909C")

    tbl_s.rows[0].height = Inches(0.36)
    tbl_s.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    tbl_s.rows[1].height = Inches(0.36)
    tbl_s.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

    sr0 = tbl_s.rows[0].cells
    c_s_lbl = sr0[0].merge(tbl_s.rows[1].cells[0])
    c_s_ssc = sr0[1].merge(sr0[4])
    c_s_sa1 = sr0[5].merge(sr0[8])
    c_s_blm = sr0[9].merge(sr0[12])

    _set_cell_exact_width(c_s_lbl, w_sub[0])
    _format_cell(c_s_lbl, "SUBJECT", 8.8, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "142D55", 20, 20)
    _format_cell(c_s_ssc, "SSC PUBLIC EXAM - 2026", 8.5, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "1C5091", 20, 20)
    _format_cell(c_s_sa1, "SA-1 EXAM (2026-27)", 8.5, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "AA4414", 20, 20)
    _format_cell(c_s_blm, "SA-1 BLOOMING SUBJECT BREAKDOWN", 8.5, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, "9B1E1E", 20, 20)

    s_hdr_row1 = ["App", "Pass", "Fail", "Pass%", "App", "Pass", "Fail", "Pass%", "D-1 (1F)", "D-2 to D-4", "D-5 (35-44)", "SA-1 Fail%"]
    s_bg_row1 = ["2862AA"]*4 + ["BE521E"]*4 + ["B42D2D"]*4
    for idx_h, (ht, bgc) in enumerate(zip(s_hdr_row1, s_bg_row1), start=1):
        c_h = tbl_s.rows[1].cells[idx_h]
        _set_cell_exact_width(c_h, w_sub[idx_h])
        _format_cell(c_h, ht, 7.8, True, (255, 255, 255), WD_ALIGN_PARAGRAPH.CENTER, bgc, 20, 15)

    subjects = [
        ("S1", "1st Language (Telugu)"),
        ("S2", "2nd Language (Hindi)"),
        ("S3", "English"),
        ("S4", "Mathematics"),
        ("S5", "General Science"),
        ("S6", "Social Studies"),
        ("S7", "Sanskrit / Composite"),
    ]

    for idx_s, (sk, sname) in enumerate(subjects):
        s_row = tbl_s.rows[idx_s + 2]
        s_row.height = Inches(0.54)
        s_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        r_cells = s_row.cells
        bg_r = "FFFFFF" if idx_s % 2 == 0 else "F6F9FE"

        sa = int(mandal_df[f"SSC_{sk}_APP"].sum())
        sp = int(mandal_df[f"SSC_{sk}_PASS"].sum())
        sf = int(mandal_df[f"SSC_{sk}_FAIL"].sum())
        sp_pct = round((sp / sa * 100), 1) if sa > 0 else 0.0

        aa = int(mandal_df[f"SA1_{sk}_APP"].sum())
        ap = int(mandal_df[f"SA1_{sk}_PASS"].sum())
        af = int(mandal_df[f"SA1_{sk}_FAIL"].sum())
        ap_pct = round((ap / aa * 100), 1) if aa > 0 else 0.0
        af_pct = round((af / aa * 100), 1) if aa > 0 else 0.0

        d1_s = int(mandal_df[f"HM_D1_{sk}"].sum()) if f"HM_D1_{sk}" in mandal_df.columns else 0
        d24_s = int(mandal_df[f"HM_D24_{sk}"].sum()) if f"HM_D24_{sk}" in mandal_df.columns else 0
        d5_s = int(mandal_df[f"HM_D5_{sk}"].sum()) if f"HM_D5_{sk}" in mandal_df.columns else 0

        _set_cell_exact_width(r_cells[0], w_sub[0])
        _format_cell(r_cells[0], sname, 8.6, True, (20, 25, 35), WD_ALIGN_PARAGRAPH.LEFT, bg_r, 20, 35)
        r_vals = [
            f"{sa:,}", f"{sp:,}", f"{sf:,}", f"{sp_pct:.1f}%",
            f"{aa:,}", f"{ap:,}", f"{af:,}", f"{ap_pct:.1f}%",
            f"{d1_s:,}", f"{d24_s:,}", f"{d5_s:,}", f"{af_pct:.1f}%"
        ]
        for ci, vt in enumerate(r_vals, start=1):
            _set_cell_exact_width(r_cells[ci], w_sub[ci])
            cbg = bg_r
            cfg = (20, 25, 35)
            if ci in [9, 10, 11]:
                cbg = "FFF5F5"
                cfg = (165, 25, 25)
            elif ci == 12 and af_pct >= 20.0:
                cbg = "FFE6E6"
                cfg = (180, 15, 15)
            _format_cell(r_cells[ci], vt, 8.4, True, cfg, WD_ALIGN_PARAGRAPH.CENTER, cbg, 20, 15)

    f_row = tbl_s.rows[9]
    f_row.height = Inches(0.46)
    f_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    f_cells = f_row.cells
    c_f_lbl = f_cells[0].merge(f_cells[8])
    _format_cell(c_f_lbl, "TOTAL DISTRICT BLOOMING STUDENTS (UNIQUE STUDENT HEADCOUNT)  -->", 8.5, True, (15, 30, 65), WD_ALIGN_PARAGRAPH.RIGHT, "E8EEF8", 20, 35)

    for idx_f, (val_f, w_f) in enumerate([(f"{hm_d1:,}", w_sub[9]), (f"{hm_d24_tot:,}", w_sub[10]), (f"{hm_d5:,}", w_sub[11]), (f"{d_hm_bl:,} Tot", w_sub[12])], start=9):
        _set_cell_exact_width(f_cells[idx_f], w_f)
        _format_cell(f_cells[idx_f], val_f, 9.2, True, (170, 20, 20), WD_ALIGN_PARAGRAPH.CENTER, "E8EEF8", 20, 15)

    _add_sec_title("4. KEY ACTION POINTS / COLLECTOR'S STATE REVIEW NOTES:", (20, 45, 85))

    tbl_notes = doc.add_table(rows=1, cols=1)
    tbl_notes.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_notes.autofit = False
    _force_full_table_layout(tbl_notes, USABLE_W, [USABLE_W], border_color="78909C")
    tbl_notes.rows[0].height = Inches(1.55)
    tbl_notes.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    nc = tbl_notes.rows[0].cells[0]
    _set_cell_exact_width(nc, USABLE_W)
    _format_cell(
        nc,
        "• Focus Mandals (>25% Blooming): Special monitoring by DyEOs & MEOs with daily afternoon remedial coaching.\n\n"
        "• D-1 & D-2 Category Conversion: Subject-wise micro-level practice tests for single/two-subject failed students.\n\n"
        "• Weekly Slip Tests & Parent-Teacher Meetings scheduled across all Government & ZP High Schools.",
        9.2, False, (25, 30, 40), WD_ALIGN_PARAGRAPH.LEFT, "F9FBFD", 80, 90
    )

    _add_footer_note()

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()


# ==================== DISTRICT MANDAL-WISE 2-PAGE A4 LANDSCAPE PDF ====================
class DistrictMandalReviewPDF(FPDF):
    def __init__(self):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.set_auto_page_break(auto=False)

    def draw_header(self, page_num, subtitle_text, tot_schools, tot_roll_10):
        self.set_fill_color(18, 42, 82)
        self.rect(8, 6, 281, 15, "F")

        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(11, 7.8)
        self.cell(210, 5.5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)

        self.set_font("Helvetica", "B", 9.8)
        self.set_xy(210, 7.8)
        self.cell(76, 5.5, f"STATE REVIEW BRIEF | PAGE {page_num}/2", align="R")

        self.set_font("Helvetica", "B", 9)
        self.set_text_color(220, 235, 255)
        self.set_xy(11, 14)
        self.cell(185, 5, subtitle_text, ln=0)
        self.cell(91, 5, f"Total High Schools: {tot_schools}   |   Present Class X Roll: {tot_roll_10:,}", align="R")

    def draw_footer(self):
        self.set_draw_color(190, 200, 215)
        self.line(8, 199.5, 289, 199.5)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(90, 100, 115)
        self.set_xy(8, 201)
        self.cell(180, 4.5, "O/o District Educational Officer, West Godavari District, Bhimavaram", align="L")
        self.cell(101, 4.5, "District Collector's State Review Meeting - Mission March SSC 2027", align="R")

    def _draw_stars_strip(self, y_top, vals_list, h_hdr=6.8, h_val=8.2):
        b_widths = [25, 23, 23, 23, 25, 25, 25, 25, 25, 31, 31]
        b_headers = ["Total", "Grade A", "Grade B", "Grade C", "D-1 (1 Fail)", "D-2 (2 Fail)", "D-3 (3 Fail)", "D-4 (4+ Fail)", "D-5 (35-44%)", "Blooming Total", "Blooming %"]
        self.set_xy(8, y_top)
        self.set_fill_color(30, 55, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8)
        for w, h in zip(b_widths, b_headers):
            self.cell(w, h_hdr, h, border=1, align="C", fill=True)

        self.set_xy(8, y_top + h_hdr)
        self.set_font("Helvetica", "B", 10.2)
        for idx_b, (w, v) in enumerate(zip(b_widths, vals_list)):
            if idx_b >= 4:
                self.set_fill_color(255, 242, 242)
                self.set_text_color(170, 20, 20)
            else:
                self.set_fill_color(248, 251, 255)
                self.set_text_color(20, 30, 50)
            self.cell(w, h_val, v, border=1, align="C", fill=True)

    def build_district_report(self, merged_df):
        mandal_df = _prepare_mandal_summary(merged_df)
        tot_schools = int(mandal_df["SCH_CNT"].sum())
        tot_roll_10 = int(mandal_df["ROLL_10"].sum())

        self.add_page()
        self.draw_header(1, "MANDAL-WISE ACADEMIC PERFORMANCE ABSTRACT (SSC-2026 vs SA-1 2027 & MISSION MARCH STARS)", tot_schools, tot_roll_10)

        widths = [9, 40, 12, 14, 14, 13, 16, 14, 14, 13, 16, 15, 14, 14, 14, 17, 22]

        self.set_xy(8, 23)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.5)

        self.set_fill_color(20, 45, 85)
        self.cell(sum(widths[0:3]), 7, "MANDAL PROFILE", border=1, align="C", fill=True)

        self.set_fill_color(28, 80, 145)
        self.cell(sum(widths[3:7]), 7, "SSC PUBLIC EXAM - 2026", border=1, align="C", fill=True)

        self.set_fill_color(170, 68, 20)
        self.cell(sum(widths[7:11]), 7, "PRESENT CLASS X SA-1 (2026-27)", border=1, align="C", fill=True)

        self.set_fill_color(22, 105, 58)
        self.cell(sum(widths[11:17]), 7, "MISSION MARCH SSC 2027 - STARS CATEGORISATION", border=1, align="C", fill=True)

        headers = [
            "Sl", "Mandal Name", "Sch",
            "App", "Pass", "Fail", "Pass %",
            "App", "Pass", "Fail", "Pass %",
            "Total", "Shining", "Rising", "Bloom", "State Bl%", "HM SA1 Bl%"
        ]
        self.set_xy(8, 30)
        self.set_font("Helvetica", "B", 7.8)
        for idx_h, (w, h) in enumerate(zip(widths, headers)):
            if idx_h < 3:
                self.set_fill_color(32, 60, 105)
            elif idx_h < 7:
                self.set_fill_color(40, 98, 170)
            elif idx_h < 11:
                self.set_fill_color(190, 82, 30)
            else:
                self.set_fill_color(30, 125, 70)
            self.cell(w, 7.5, h, border=1, align="C", fill=True)

        n_rows = len(mandal_df)
        avail_h = 151.0
        row_h = min(7.4, avail_h / max(n_rows, 1))
        y_curr = 37.5

        for idx_m, r in mandal_df.iterrows():
            ssc_a = int(r["SSC_OV_APP"])
            ssc_p = int(r["SSC_OV_PASS"])
            ssc_f = int(r["SSC_OV_FAIL"])
            ssc_ppct = round((ssc_p / ssc_a * 100), 1) if ssc_a > 0 else 0.0

            sa1_a = int(r["SA1_OV_APP"])
            sa1_p = int(r["SA1_OV_PASS"])
            sa1_f = int(r["SA1_OV_FAIL"])
            sa1_ppct = round((sa1_p / sa1_a * 100), 1) if sa1_a > 0 else 0.0

            st_t = int(r["STARS_TOTAL"])
            st_sh = int(r["SHINING_CNT"])
            st_ri = int(r["RISING_CNT"])
            st_bl = int(r["BLOOMING_CNT"])
            st_bl_pct = round((st_bl / st_t * 100), 1) if st_t > 0 else 0.0

            hm_t = int(r.get("HM_TOTAL", 0))
            hm_bl = int(r.get("HM_BLOOMING", 0))
            hm_bl_pct = round((hm_bl / hm_t * 100), 1) if hm_t > 0 else 0.0

            bg = (255, 255, 255) if idx_m % 2 == 0 else (245, 248, 253)
            self.set_xy(8, y_curr)
            self.set_font("Helvetica", "B", 7.8)

            vals = [
                f"{idx_m + 1}",
                f" {r['MANDAL_CLEAN'][:22]}",
                f"{int(r['SCH_CNT'])}",
                f"{ssc_a}", f"{ssc_p}", f"{ssc_f}", f"{ssc_ppct:.1f}%",
                f"{sa1_a}", f"{sa1_p}", f"{sa1_f}", f"{sa1_ppct:.1f}%",
                f"{st_t}", f"{st_sh}", f"{st_ri}", f"{st_bl}", f"{st_bl_pct:.1f}%",
                f"{hm_bl_pct:.1f}%" if hm_t > 0 else "-"
            ]

            for c_i, (w, v) in enumerate(zip(widths, vals)):
                self.set_fill_color(*bg)
                self.set_text_color(20, 25, 35)
                if c_i in [6, 10]:
                    pct_val = ssc_ppct if c_i == 6 else sa1_ppct
                    if pct_val < 75.0:
                        self.set_fill_color(255, 232, 232)
                        self.set_text_color(175, 20, 20)
                    elif pct_val >= 90.0:
                        self.set_fill_color(232, 250, 238)
                        self.set_text_color(15, 115, 50)
                elif c_i in [15, 16] and v != "-":
                    b_val = st_bl_pct if c_i == 15 else hm_bl_pct
                    if b_val >= 25.0:
                        self.set_fill_color(255, 235, 235)
                        self.set_text_color(175, 20, 20)

                align_c = "L" if c_i == 1 else "C"
                self.cell(w, row_h, v, border=1, align=align_c, fill=True)

            y_curr += row_h

        d_ssc_a = int(mandal_df["SSC_OV_APP"].sum())
        d_ssc_p = int(mandal_df["SSC_OV_PASS"].sum())
        d_ssc_f = int(mandal_df["SSC_OV_FAIL"].sum())
        d_ssc_ppct = round((d_ssc_p / d_ssc_a * 100), 2) if d_ssc_a > 0 else 0.0

        d_sa1_a = int(mandal_df["SA1_OV_APP"].sum())
        d_sa1_p = int(mandal_df["SA1_OV_PASS"].sum())
        d_sa1_f = int(mandal_df["SA1_OV_FAIL"].sum())
        d_sa1_ppct = round((d_sa1_p / d_sa1_a * 100), 2) if d_sa1_a > 0 else 0.0

        d_st_t = int(mandal_df["STARS_TOTAL"].sum())
        d_st_sh = int(mandal_df["SHINING_CNT"].sum())
        d_st_ri = int(mandal_df["RISING_CNT"].sum())
        d_st_bl = int(mandal_df["BLOOMING_CNT"].sum())
        d_st_bl_pct = round((d_st_bl / d_st_t * 100), 2) if d_st_t > 0 else 0.0

        d_hm_t = int(mandal_df["HM_TOTAL"].sum()) if "HM_TOTAL" in mandal_df.columns else 0
        d_hm_bl = int(mandal_df["HM_BLOOMING"].sum()) if "HM_BLOOMING" in mandal_df.columns else 0
        d_hm_bl_pct = round((d_hm_bl / d_hm_t * 100), 2) if d_hm_t > 0 else 0.0

        self.set_xy(8, y_curr)
        self.set_fill_color(20, 45, 85)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.2)
        tot_vals = [
            "", " DISTRICT TOTAL", f"{tot_schools}",
            f"{d_ssc_a}", f"{d_ssc_p}", f"{d_ssc_f}", f"{d_ssc_ppct:.1f}%",
            f"{d_sa1_a}", f"{d_sa1_p}", f"{d_sa1_f}", f"{d_sa1_ppct:.1f}%",
            f"{d_st_t}", f"{d_st_sh}", f"{d_st_ri}", f"{d_st_bl}", f"{d_st_bl_pct:.1f}%",
            f"{d_hm_bl_pct:.1f}%" if d_hm_t > 0 else "-"
        ]
        for c_i, (w, v) in enumerate(zip(widths, tot_vals)):
            self.cell(w, 8.2, v, border=1, align="L" if c_i == 1 else "C", fill=True)

        self.draw_footer()

        self.add_page()
        self.draw_header(2, "DISTRICT CONSOLIDATED CATEGORISATION & SUBJECT-WISE DIAGNOSTICS", tot_schools, tot_roll_10)

        gr_a = int(mandal_df["GRADE_A"].sum())
        gr_b = int(mandal_df["GRADE_B"].sum())
        gr_c = int(mandal_df["GRADE_C"].sum())
        d1 = int(mandal_df["D1"].sum())
        d2 = int(mandal_df["D2"].sum())
        d3 = int(mandal_df["D3"].sum())
        d4 = int(mandal_df["D4"].sum())
        d5 = int(mandal_df["D5"].sum())

        self.set_xy(8, 22.5)
        self.set_font("Helvetica", "B", 9.2)
        self.set_text_color(20, 45, 85)
        self.cell(160, 5.5, "1. DISTRICT STUDENT CATEGORISATION (AS PER STATE DATA)", ln=0)
        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(15, 105, 45)
        self.cell(121, 5.5, f"Shining: {d_st_sh:,}   |   Rising: {d_st_ri:,}   |   Blooming: {d_st_bl:,} ({d_st_bl_pct:.2f}%)", align="R", ln=1)

        state_vals = [f"{d_st_t:,}", f"{gr_a:,}", f"{gr_b:,}", f"{gr_c:,}", f"{d1:,}", f"{d2:,}", f"{d3:,}", f"{d4:,}", f"{d5:,}", f"{d_st_bl:,}", f"{d_st_bl_pct:.2f}%"]
        self._draw_stars_strip(28.5, state_vals, h_hdr=6.5, h_val=8.0)

        hm_sh = int(mandal_df["HM_SHINING"].sum()) if "HM_SHINING" in mandal_df.columns else 0
        hm_ri = int(mandal_df["HM_RISING"].sum()) if "HM_RISING" in mandal_df.columns else 0
        hm_a = int(mandal_df["HM_A"].sum()) if "HM_A" in mandal_df.columns else 0
        hm_b = int(mandal_df["HM_B"].sum()) if "HM_B" in mandal_df.columns else 0
        hm_c = int(mandal_df["HM_C"].sum()) if "HM_C" in mandal_df.columns else 0
        hm_d1 = int(mandal_df["HM_D1"].sum()) if "HM_D1" in mandal_df.columns else 0
        hm_d2 = int(mandal_df["HM_D2"].sum()) if "HM_D2" in mandal_df.columns else 0
        hm_d3 = int(mandal_df["HM_D3"].sum()) if "HM_D3" in mandal_df.columns else 0
        hm_d4 = int(mandal_df["HM_D4"].sum()) if "HM_D4" in mandal_df.columns else 0
        hm_d5 = int(mandal_df["HM_D5"].sum()) if "HM_D5" in mandal_df.columns else 0
        hm_d24_tot = hm_d2 + hm_d3 + hm_d4

        self.set_xy(8, 45)
        self.set_font("Helvetica", "B", 9.2)
        self.set_text_color(155, 55, 10)
        self.cell(165, 5.5, "2. DISTRICT STUDENT CATEGORISATION (AS PER HMs SUBMITTED SA-1 MARKS)", ln=0)
        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(170, 25, 25)
        self.cell(116, 5.5, f"Shining: {hm_sh:,}   |   Rising: {hm_ri:,}   |   Blooming: {d_hm_bl:,} ({d_hm_bl_pct:.2f}%)", align="R", ln=1)

        hm_vals = [f"{d_hm_t:,}", f"{hm_a:,}", f"{hm_b:,}", f"{hm_c:,}", f"{hm_d1:,}", f"{hm_d2:,}", f"{hm_d3:,}", f"{hm_d4:,}", f"{hm_d5:,}", f"{d_hm_bl:,}", f"{d_hm_bl_pct:.2f}%"]
        self._draw_stars_strip(51, hm_vals, h_hdr=6.5, h_val=8.0)

        self.set_xy(8, 68.5)
        self.set_font("Helvetica", "B", 10)
        self.set_text_color(20, 45, 85)
        self.cell(281, 6.5, "3. DISTRICT SUBJECT-WISE PERFORMANCE (SSC-2026 vs SA-1 2027) & BLOOMING CATEGORY SUBJECT BREAKDOWN", ln=1)

        s_widths = [53, 17, 17, 16, 18, 17, 17, 16, 18, 23, 23, 23, 23]

        self.set_xy(8, 76)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.8)

        self.set_fill_color(20, 45, 85)
        self.cell(s_widths[0], 7.5, "SUBJECT", border="LTR", align="C", fill=True)

        self.set_fill_color(28, 80, 145)
        self.cell(sum(s_widths[1:5]), 7.5, "SSC PUBLIC EXAM - 2026", border=1, align="C", fill=True)

        self.set_fill_color(170, 68, 20)
        self.cell(sum(s_widths[5:9]), 7.5, "SA-1 EXAM (2026-27)", border=1, align="C", fill=True)

        self.set_fill_color(155, 30, 30)
        self.cell(sum(s_widths[9:13]), 7.5, "SA-1 BLOOMING SUBJECT BREAKDOWN", border=1, align="C", fill=True)

        s_headers = [
            "", "App", "Pass", "Fail", "Pass %",
            "App", "Pass", "Fail", "Pass %",
            "D-1 (1 Fail)", "D-2 to D-4", "D-5 (35-44%)", "SA-1 Fail %"
        ]
        self.set_xy(8, 83.5)
        self.set_font("Helvetica", "B", 8.2)
        for idx_h, (w, h) in enumerate(zip(s_widths, s_headers)):
            if idx_h == 0:
                self.set_fill_color(20, 45, 85)
                brd = "LBR"
            elif idx_h < 5:
                self.set_fill_color(40, 98, 170)
                brd = 1
            elif idx_h < 9:
                self.set_fill_color(190, 82, 30)
                brd = 1
            else:
                self.set_fill_color(180, 45, 45)
                brd = 1
            self.cell(w, 7.5, h, border=brd, align="C", fill=True)

        subjects = [
            ("S1", "1st Language (Telugu)"),
            ("S2", "2nd Language (Hindi)"),
            ("S3", "English"),
            ("S4", "Mathematics"),
            ("S5", "General Science"),
            ("S6", "Social Studies"),
            ("S7", "Sanskrit / Composite"),
        ]

        y_sub = 91.0
        sub_row_h = 12.2
        for idx_s, (sk, sname) in enumerate(subjects):
            sa = int(mandal_df[f"SSC_{sk}_APP"].sum())
            sp = int(mandal_df[f"SSC_{sk}_PASS"].sum())
            sf = int(mandal_df[f"SSC_{sk}_FAIL"].sum())
            sp_pct = round((sp / sa * 100), 1) if sa > 0 else 0.0

            aa = int(mandal_df[f"SA1_{sk}_APP"].sum())
            ap = int(mandal_df[f"SA1_{sk}_PASS"].sum())
            af = int(mandal_df[f"SA1_{sk}_FAIL"].sum())
            ap_pct = round((ap / aa * 100), 1) if aa > 0 else 0.0
            af_pct = round((af / aa * 100), 1) if aa > 0 else 0.0

            d1_s = int(mandal_df[f"HM_D1_{sk}"].sum()) if f"HM_D1_{sk}" in mandal_df.columns else 0
            d24_s = int(mandal_df[f"HM_D24_{sk}"].sum()) if f"HM_D24_{sk}" in mandal_df.columns else 0
            d5_s = int(mandal_df[f"HM_D5_{sk}"].sum()) if f"HM_D5_{sk}" in mandal_df.columns else 0

            bg = (255, 255, 255) if idx_s % 2 == 0 else (246, 249, 254)
            self.set_xy(8, y_sub)
            self.set_font("Helvetica", "B", 9.2)
            self.set_fill_color(*bg)
            self.set_text_color(20, 25, 35)
            self.cell(s_widths[0], sub_row_h, f"  {sname}", border=1, align="L", fill=True)

            row_vals = [
                f"{sa:,}", f"{sp:,}", f"{sf:,}", f"{sp_pct:.1f}%",
                f"{aa:,}", f"{ap:,}", f"{af:,}", f"{ap_pct:.1f}%",
                f"{d1_s:,}", f"{d24_s:,}", f"{d5_s:,}", f"{af_pct:.1f}%"
            ]
            for c_i, (w, v) in enumerate(zip(s_widths[1:], row_vals)):
                self.set_fill_color(*bg)
                self.set_text_color(20, 25, 35)
                if c_i in [8, 9, 10]:
                    self.set_fill_color(255, 245, 245)
                    self.set_text_color(165, 25, 25)
                elif c_i == 11 and af_pct >= 20.0:
                    self.set_fill_color(255, 230, 230)
                    self.set_text_color(180, 15, 15)
                self.cell(w, sub_row_h, v, border=1, align="C", fill=True)

            y_sub += sub_row_h

        self.set_xy(8, y_sub)
        self.set_fill_color(232, 238, 248)
        self.set_text_color(15, 30, 65)
        self.set_font("Helvetica", "B", 8.8)
        self.cell(sum(s_widths[0:9]), 9.5, "  TOTAL DISTRICT BLOOMING STUDENTS (UNIQUE STUDENT HEADCOUNT)  -->", border=1, align="R", fill=True)
        self.set_text_color(170, 20, 20)
        self.set_font("Helvetica", "B", 9.8)
        self.cell(s_widths[9], 9.5, f"{hm_d1:,}", border=1, align="C", fill=True)
        self.cell(s_widths[10], 9.5, f"{hm_d24_tot:,}", border=1, align="C", fill=True)
        self.cell(s_widths[11], 9.5, f"{hm_d5:,}", border=1, align="C", fill=True)
        self.cell(s_widths[12], 9.5, f"{d_hm_bl:,} Tot", border=1, align="C", fill=True)

        self.draw_footer()


def build_merged_school_data(stars_df, sa1_df, ssc_df, hm_marks_df=None):
    merged = pd.merge(stars_df, sa1_df, on="UDISE", how="outer", suffixes=("", "_SA1"))
    merged = pd.merge(merged, ssc_df, on="UDISE", how="outer", suffixes=("", "_SSC"))
    if hm_marks_df is not None and not hm_marks_df.empty:
        merged = pd.merge(merged, hm_marks_df, on="UDISE", how="left")

    for col in ["SCHOOL_NAME", "MANDAL", "DIVISION", "MGT", "SSC_CODE"]:
        c_sa1 = f"{col}_SA1"
        c_ssc = f"{col}_SSC"
        if col not in merged.columns:
            merged[col] = ""
        if c_sa1 in merged.columns:
            merged[col] = merged[col].replace("", pd.NA).fillna(merged[c_sa1])
        if c_ssc in merged.columns:
            merged[col] = merged[col].replace("", pd.NA).fillna(merged[c_ssc])
        merged[col] = merged[col].fillna("-").astype(str).str.strip()

    merged["MANDAL"] = merged["MANDAL"].apply(_normalize_mandal)

    for col in ["ROLL_6_9", "ROLL_10", "ROLL_TOT"]:
        c_ssc = f"{col}_SSC"
        if col not in merged.columns:
            merged[col] = 0
        if c_ssc in merged.columns:
            merged[col] = merged[col].fillna(0)
            merged.loc[merged[col] == 0, col] = merged.loc[merged[col] == 0, c_ssc]
        merged[col] = pd.to_numeric(merged[col], errors="coerce").fillna(0).round(0).astype(int)

    for c in merged.columns:
        if c not in ["UDISE", "SCHOOL_NAME", "MANDAL", "DIVISION", "MGT", "SSC_CODE", "DISTRICT"]:
            merged[c] = pd.to_numeric(merged[c], errors="coerce").fillna(0)
            if not c.endswith("_PCT"):
                merged[c] = merged[c].round(0).astype(int)

    merged = merged[merged["SCHOOL_NAME"] != "-"].sort_values(["DIVISION", "MANDAL", "SCHOOL_NAME"]).reset_index(drop=True)
    return merged


def render_school_review_cards_tab(default_excel_path="REVIEW REPORT.xlsx"):
    st.subheader("District & School-Wise Review Report Cards")

    uploaded_wb = st.file_uploader(
        "Optional: Upload updated REVIEW REPORT (.xlsx) to override repo file",
        type=["xlsx", "xls"],
        key="up_review_report_wb",
    )

    excel_source = None
    if uploaded_wb is not None:
        excel_source = uploaded_wb
        st.info("Using newly uploaded Excel workbook.")
    elif os.path.exists(default_excel_path):
        excel_source = default_excel_path
        st.caption(f"Loaded directly from repository: **{default_excel_path}**")
    else:
        st.warning(f"Repository lo '{default_excel_path}' kanipinchaledu. Kindha file upload cheyandi.")
        return

    try:
        xl = pd.ExcelFile(excel_source)
        sheets = xl.sheet_names

        def _find_sheet(targets, fallback_idx):
            for t in targets:
                for s in sheets:
                    if s.strip().upper() == t:
                        return s
            for t in targets:
                for s in sheets:
                    if t in s.strip().upper():
                        return s
            return sheets[min(fallback_idx, len(sheets) - 1)]

        s1_default = _find_sheet(["STARS"], 0)
        s2_default = _find_sheet(["SA1 ANALYSIS", "SA-1 ANALYSIS", "SA1"], 1)
        s3_default = _find_sheet(["SSC 26 REVIEW VALUE", "SSC 26 REVIEW", "SSC 2026"], 2)
        s4_default = _find_sheet(["SA 1-MARKS", "SA1-MARKS", "SA 1 MARKS", "MARKS"], 3)

        with st.expander("Verify / Change Sheet Mapping", expanded=False):
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                s1_name = st.selectbox("1. STARS Sheet", sheets, index=sheets.index(s1_default))
            with c2:
                s2_name = st.selectbox("2. SA1 ANALYSIS Sheet", sheets, index=sheets.index(s2_default))
            with c3:
                s3_name = st.selectbox("3. SSC 26 REVIEW Sheet", sheets, index=sheets.index(s3_default))
            with c4:
                s4_name = st.selectbox("4. SA 1-MARKS Sheet", sheets, index=sheets.index(s4_default))

        stars_raw = pd.read_excel(xl, sheet_name=s1_name)
        sa1_raw = pd.read_excel(xl, sheet_name=s2_name, header=None)
        ssc_raw = pd.read_excel(xl, sheet_name=s3_name, header=None)

        hm_marks_df = None
        if s4_name and s4_name not in [s1_name, s2_name, s3_name]:
            sa1_marks_raw = pd.read_excel(xl, sheet_name=s4_name)
            hm_marks_df = _read_sa1_marks_sheet(sa1_marks_raw)

        stars_df = _read_stars_sheet(stars_raw)
        sa1_df = _read_multiheader_sheet(sa1_raw, mode="SA1")
        ssc_df = _read_multiheader_sheet(ssc_raw, mode="SSC")
        merged_df = build_merged_school_data(stars_df, sa1_df, ssc_df, hm_marks_df)

        valid_mandal_cnt = merged_df[merged_df["MANDAL"] != "-"]["MANDAL"].nunique()
        st.success(f"Loaded {len(merged_df)} Schools across {valid_mandal_cnt} Mandals.")

        # ==================== COLLECTOR STATE REVIEW: DISTRICT MANDAL-WISE 2-PAGE CARD ====================
        st.markdown("#### 0. Collector State Review: District Mandal-wise Consolidated Review Card (2 Pages)")
        dc1, dc2 = st.columns(2)

        with dc1:
            word_bytes = generate_district_mandal_word_portrait(merged_df)
            st.download_button(
                label="Download Word Document (.docx - A4 Portrait, 2 Pages)",
                data=word_bytes,
                file_name="West_Godavari_District_Mandal_Wise_Review_Card_A4_Portrait.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
            )

        with dc2:
            dist_pdf = DistrictMandalReviewPDF()
            dist_pdf.build_district_report(merged_df)
            st.download_button(
                label="Download PDF (A4 Landscape, 2 Pages)",
                data=bytes(dist_pdf.output()),
                file_name="West_Godavari_District_Mandal_Wise_Review_Card_2Pages.pdf",
                mime="application/pdf",
            )

        st.divider()

        f1, f2 = st.columns(2)
        with f1:
            divisions = ["ALL DIVISIONS"] + sorted([d for d in merged_df["DIVISION"].unique().tolist() if d and d != "-"])
            sel_div = st.selectbox("Filter by Division:", divisions)
        div_df = merged_df if sel_div == "ALL DIVISIONS" else merged_df[merged_df["DIVISION"] == sel_div].copy()

        with f2:
            mandals = ["ALL MANDALS"] + sorted([m for m in div_df["MANDAL"].unique().tolist() if m and m != "-"])
            sel_mandal = st.selectbox("Filter by Mandal:", mandals)
        view_df = div_df if sel_mandal == "ALL MANDALS" else div_df[div_df["MANDAL"] == sel_mandal].copy()

        display_cols = ["UDISE", "DIVISION", "MANDAL", "SCHOOL_NAME", "ROLL_10", "STARS_TOTAL", "BLOOMING_CNT", "BLOOMING_PCT"]
        if "HM_TOTAL" in view_df.columns:
            display_cols += ["HM_TOTAL", "HM_BLOOMING", "HM_BLOOMING_PCT"]

        st.dataframe(view_df[display_cols], use_container_width=True, hide_index=True)

        col_a, col_b = st.columns(2)

        with col_a:
            st.markdown("#### 1. Single School Report Card (2-Page A4 Landscape)")
            school_labels = [f"{r['UDISE']} - {r['SCHOOL_NAME']} ({r['MANDAL']})" for _, r in view_df.iterrows()]
            sel_sch = st.selectbox("Select School:", school_labels)
            if sel_sch:
                sel_udise = sel_sch.split(" - ")[0].strip()
                sch_row = view_df[view_df["UDISE"] == sel_udise].iloc[0]
                pdf = SchoolLandscapePDF()
                pdf.add_school_report(sch_row)
                pdf_bytes = bytes(pdf.output())
                safe_name = "".join(ch if ch.isalnum() or ch in (" ", "_") else "_" for ch in sch_row["SCHOOL_NAME"]).strip().replace(" ", "_")
                st.download_button(
                    label=f"Download {sch_row['SCHOOL_NAME'][:28]} PDF (2 Pages)",
                    data=pdf_bytes,
                    file_name=f"{sch_row['UDISE']}_{safe_name}_Review_Card.pdf",
                    mime="application/pdf",
                )

        with col_b:
            st.markdown("#### 2. Bulk Generate for All Filtered Schools")
            if st.button(f"Generate Bulk PDFs ({len(view_df)} Schools)"):
                master_pdf = SchoolLandscapePDF()
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for _, r in view_df.iterrows():
                        master_pdf.add_school_report(r)
                        single_pdf = SchoolLandscapePDF()
                        single_pdf.add_school_report(r)
                        s_name = "".join(ch if ch.isalnum() or ch in (" ", "_") else "_" for ch in r["SCHOOL_NAME"]).strip().replace(" ", "_")
                        m_name = "".join(ch if ch.isalnum() or ch in (" ", "_") else "_" for ch in r["MANDAL"]).strip().replace(" ", "_")
                        zf.writestr(f"{m_name}/{r['UDISE']}_{s_name}.pdf", bytes(single_pdf.output()))

                tag = sel_mandal if sel_mandal != "ALL MANDALS" else sel_div
                st.download_button(
                    label=f"Download Master Duplex PDF ({len(view_df)*2} Pages)",
                    data=bytes(master_pdf.output()),
                    file_name=f"Master_School_Review_Cards_{tag.replace(' ', '_')}.pdf",
                    mime="application/pdf",
                )
                st.download_button(
                    label="Download Mandal-wise Individual PDFs (ZIP)",
                    data=zip_buf.getvalue(),
                    file_name=f"Individual_School_Cards_{tag.replace(' ', '_')}.zip",
                    mime="application/zip",
                )

    except Exception as e:
        st.error(f"Error reading '{default_excel_path}': {e}")
