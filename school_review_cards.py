import io
import os
import zipfile
import pandas as pd
import streamlit as st
from fpdf import FPDF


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


class SchoolLandscapePDF(FPDF):
    def __init__(self):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.set_auto_page_break(auto=False)

    def draw_header_bar(self, row, page_num):
        self.set_fill_color(20, 45, 85)
        self.rect(8, 6, 281, 15, "F")

        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11)
        self.set_xy(11, 8)
        self.cell(200, 5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)

        self.set_font("Helvetica", "B", 9.5)
        self.set_xy(210, 8)
        self.cell(76, 5, f"MISSION MARCH SSC 2027 - PHASE II | PAGE {page_num}/2", align="R")

        self.set_font("Helvetica", "", 8.5)
        self.set_text_color(225, 235, 250)
        self.set_xy(11, 14)
        self.cell(275, 5, "SCHOOL-SPECIFIC ACADEMIC DIAGNOSTICS & HEADMASTER REVIEW REPORT CARD", ln=1)

        self.set_fill_color(242, 246, 252)
        self.set_draw_color(180, 195, 220)
        self.rect(8, 22, 281, 16, "FD")

        self.set_text_color(15, 30, 60)
        self.set_font("Helvetica", "B", 10.5)
        self.set_xy(11, 23.5)
        sch_title = f"{row['SCHOOL_NAME']}  (UDISE: {row['UDISE']}  |  SSC Code: {row.get('SSC_CODE', '-')})"
        self.cell(275, 5.5, sch_title[:110], ln=1)

        self.set_font("Helvetica", "", 8.5)
        self.set_text_color(45, 55, 75)
        self.set_xy(11, 30)
        r69 = int(row.get("ROLL_6_9", 0))
        r10 = int(row.get("ROLL_10", 0))
        rtot = int(row.get("ROLL_TOT", 0))
        meta_line = (
            f"Division: {row.get('DIVISION', '-')}   |   Mandal: {row['MANDAL']}   |   "
            f"Management: {row.get('MGT', '-')}   |   "
            f"Present Roll -> 6th-9th: {r69}  |  "
            f"10th Roll: {r10}  |  Total Roll: {rtot}"
        )
        self.cell(275, 5, meta_line, ln=1)

    def draw_footer(self, row):
        self.set_draw_color(190, 200, 215)
        self.line(8, 199, 289, 199)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(90, 100, 115)
        self.set_xy(8, 200)
        self.cell(180, 5, f"O/o District Educational Officer, West Godavari, Bhimavaram | School: {row['SCHOOL_NAME'][:55]}", align="L")
        self.cell(101, 5, "HM Review Meeting - Mission March SSC 2027", align="R")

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
        self.rect(8, 41, 138, 19, "FD")
        self.set_font("Helvetica", "B", 9)
        self.set_text_color(20, 60, 130)
        self.set_xy(11, 42.5)
        self.cell(132, 5, "BENCHMARK: SSC - 2026 PUBLIC EXAMINATION OVERALL RESULT", ln=1)
        self.set_font("Helvetica", "B", 10)
        self.set_text_color(20, 20, 20)
        self.set_xy(11, 49)
        self.cell(
            132,
            7,
            f"Appeared: {ssc_app}    |    Passed: {ssc_pass}    |    Failed: {ssc_fail}    |    Fail %: {ssc_fail_pct:.2f}%",
        )

        self.set_fill_color(255, 244, 235)
        self.set_draw_color(200, 95, 30)
        self.rect(151, 41, 138, 19, "FD")
        self.set_font("Helvetica", "B", 9)
        self.set_text_color(170, 65, 10)
        self.set_xy(154, 42.5)
        self.cell(132, 5, "CURRENT STATUS: PRESENT CLASS X SA-1 OVERALL RESULT", ln=1)
        self.set_font("Helvetica", "B", 10)
        self.set_text_color(20, 20, 20)
        self.set_xy(154, 49)
        self.cell(
            132,
            7,
            f"Appeared: {sa1_app}   |   Pass: {sa1_pass} ({sa1_pass_pct:.1f}%)   |   Fail: {sa1_fail} (Fail %: {sa1_fail_pct:.2f}%)",
        )

        self.set_font("Helvetica", "B", 9.5)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 62.5)
        self.cell(281, 5.5, "SUBJECT-WISE COMPARATIVE ANALYSIS: SSC-2026 vs PRESENT SA-1 (ALL 7 SUBJECTS)", ln=1)

        widths = [53, 18, 18, 18, 22, 18, 18, 18, 22, 76]
        w_ssc_group = sum(widths[1:5])
        w_sa1_group = sum(widths[5:9])

        self.set_xy(8, 69)
        self.set_fill_color(18, 42, 80)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.5)
        self.cell(widths[0], 6.5, "", border="LTR", align="C", fill=True)

        self.set_fill_color(28, 75, 140)
        self.cell(w_ssc_group, 6.5, "SSC RESULT 2026", border=1, align="C", fill=True)

        self.set_fill_color(165, 65, 18)
        self.cell(w_sa1_group, 6.5, "SA-1 RESULT 2027", border=1, align="C", fill=True)

        self.set_fill_color(18, 42, 80)
        self.cell(widths[9], 6.5, "", border="LTR", align="C", fill=True)

        sub_headers = [
            "SUBJECT",
            "App",
            "Pass",
            "Fail",
            "Pass%",
            "App",
            "Pass",
            "Fail",
            "Fail%",
            "DIAGNOSTIC STATUS & PRIORITY",
        ]
        self.set_xy(8, 75.5)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8)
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
            self.cell(w, 6.5, h, border=brd, align="C", fill=True)

        subjects = [
            ("S1", "1st Language (Telugu)"),
            ("S2", "2nd Language (Hindi)"),
            ("S3", "English"),
            ("S4", "Mathematics"),
            ("S5", "General Science"),
            ("S6", "Social Studies"),
            ("S7", "Sanskrit / Composite"),
        ]

        focus_subs = []
        y_curr = 82
        for sk, sname in subjects:
            s_app = int(row.get(f"SSC_{sk}_APP", 0))
            s_pass = int(row.get(f"SSC_{sk}_PASS", 0))
            s_fail = int(row.get(f"SSC_{sk}_FAIL", 0))
            s_ppct = float(row.get(f"SSC_{sk}_PCT", 0.0))

            a_app = int(row.get(f"SA1_{sk}_APP", 0))
            a_pass = int(row.get(f"SA1_{sk}_PASS", 0))
            a_fail = int(row.get(f"SA1_{sk}_FAIL", 0))
            a_fpct = float(row.get(f"SA1_{sk}_PCT", 0.0))

            if a_app == 0 and s_app == 0:
                status_txt = "Not Applicable / Zero Roll"
                row_bg = (248, 249, 250)
                st_color = (110, 110, 110)
            elif a_fail > 0 and a_fpct >= 25.0:
                status_txt = f"CRITICAL FOCUS ({a_fail} Failed in SA-1)"
                row_bg = (255, 235, 235)
                st_color = (180, 20, 20)
                focus_subs.append((a_fail, sname))
            elif a_fail > 0:
                status_txt = f"Remedial Needed ({a_fail} Failed in SA-1)"
                row_bg = (255, 248, 230)
                st_color = (160, 95, 0)
                focus_subs.append((a_fail, sname))
            else:
                status_txt = "100% Pass in SA-1 - Maintain Excellence"
                row_bg = (235, 250, 240)
                st_color = (15, 115, 50)

            self.set_xy(8, y_curr)
            self.set_fill_color(*row_bg)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "B", 8.5)
            self.cell(widths[0], 9.2, f"  {sname}", border=1, align="L", fill=True)

            self.set_font("Helvetica", "", 8.5)
            vals = [
                f"{s_app}",
                f"{s_pass}",
                f"{s_fail}",
                f"{s_ppct:.1f}%",
                f"{a_app}",
                f"{a_pass}",
                f"{a_fail}",
                f"{a_fpct:.1f}%",
            ]
            for w, v in zip(widths[1:9], vals):
                self.cell(w, 9.2, v, border=1, align="C", fill=True)

            self.set_font("Helvetica", "B", 8)
            self.set_text_color(*st_color)
            self.cell(widths[9], 9.2, status_txt, border=1, align="C", fill=True)
            y_curr += 9.2

        focus_subs.sort(reverse=True)
        top3_str = ", ".join([f"{name} ({cnt} fails)" for cnt, name in focus_subs[:3]]) if focus_subs else "Nil (All Subjects 100% Pass in SA-1)"

        self.set_fill_color(245, 248, 255)
        self.set_draw_color(160, 180, 210)
        self.rect(8, 149, 281, 45, "FD")

        self.set_xy(12, 152)
        self.set_font("Helvetica", "B", 9.5)
        self.set_text_color(175, 25, 25)
        self.cell(273, 6, f"TOP PRIORITY SUBJECTS FOR REMEDIAL INTERVENTION:  {top3_str}", ln=1)

        self.set_xy(12, 160)
        self.set_font("Helvetica", "", 8.5)
        self.set_text_color(30, 40, 55)
        notes = (
            "1. Daily Remedial Session (8:00 AM - 9:00 AM): Subject teachers of high-failure subjects must conduct error analysis of previous day's slip test.\n"
            "2. Guided Practice (2:40 PM - 4:00 PM) & Assessment (4:00 PM - 5:00 PM): Strictly follow BSEAP Level-1 Question Bank for all D-grade students.\n"
            "3. LEAP App Compliance: Evaluate daily 20-mark slip tests and upload marks into the Mission March 2027 module within 24 hours."
        )
        self.multi_cell(273, 5.5, notes)
        self.draw_footer(row)

        self.add_page()
        self.draw_header_bar(row, 2)

        tot_s = int(row.get("STARS_TOTAL", 0))
        sh_cnt = int(row.get("SHINING_CNT", 0))
        ri_cnt = int(row.get("RISING_CNT", 0))
        bl_cnt = int(row.get("BLOOMING_CNT", 0))
        sh_pct = float(row.get("SHINING_PCT", 0.0))
        ri_pct = float(row.get("RISING_PCT", 0.0))
        bl_pct = float(row.get("BLOOMING_PCT", 0.0))

        gr_a = int(row.get("GRADE_A", 0))
        gr_b = int(row.get("GRADE_B", 0))
        gr_c = int(row.get("GRADE_C", 0))
        d1 = int(row.get("D1", 0))
        d2 = int(row.get("D2", 0))
        d3 = int(row.get("D3", 0))
        d4 = int(row.get("D4", 0))
        d5 = int(row.get("D5", 0))

        self.set_font("Helvetica", "B", 10)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 41)
        self.cell(281, 6, "MISSION MARCH SSC 2027 - STUDENT CATEGORISATION (AS PER ACTION PLAN / STARS DATA)", ln=1)

        cards = [
            ("TOTAL CLASS X STUDENTS", f"{tot_s}", "100% Enrolled", (235, 242, 252), (25, 60, 120)),
            ("SHINING STARS (GRADE A)", f"{sh_cnt}", f"{sh_pct:.1f}%  |  >=80% All Sub", (230, 248, 238), (15, 115, 55)),
            ("RISING STARS (GRADE B & C)", f"{ri_cnt}", f"{ri_pct:.1f}%  |  45% to 79%", (255, 248, 225), (165, 105, 0)),
            ("BLOOMING STARS (D1 to D5)", f"{bl_cnt}", f"{bl_pct:.1f}%  |  HIGHEST PRIORITY", (255, 232, 232), (185, 20, 20)),
        ]
        x_card = 8
        for title_c, big_num, sub_c, bg_c, fg_c in cards:
            self.set_fill_color(*bg_c)
            self.set_draw_color(*fg_c)
            self.rect(x_card, 48, 67, 23, "FD")
            self.set_xy(x_card + 2, 49.5)
            self.set_font("Helvetica", "B", 7.5)
            self.set_text_color(*fg_c)
            self.cell(63, 4, title_c, align="C")

            self.set_xy(x_card + 2, 54.5)
            self.set_font("Helvetica", "B", 14)
            self.cell(63, 8, big_num, align="C")

            self.set_xy(x_card + 2, 63.5)
            self.set_font("Helvetica", "B", 7.5)
            self.set_text_color(50, 55, 65)
            self.cell(63, 5, sub_c, align="C")
            x_card += 71.3

      b_widths = [25, 23, 23, 23, 25, 25, 25, 25, 25, 31, 31]
        b_headers = [
            "Total",
            "Grade A",
            "Grade B",
            "Grade C",
            "D-1 (1 Fail)",
            "D-2 (2 Fail)",
            "D-3 (3 Fail)",
            "D-4 (4+ Fail)",
            "D-5 (35-44%)",
            "Blooming Total",
            "Blooming %",
        ]
