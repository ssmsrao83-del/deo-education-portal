import io
import pandas as pd
import streamlit as st
from fpdf import FPDF
from datetime import datetime


SUBJECTS = [
    ("Telugu", "TELUGU"),
    ("Hindi", "HINDI"),
    ("English", "ENGLISH"),
    ("Mathematics", "MATHS"),
    ("Physical Science", "PS"),
    ("Biological Science", "BS"),
    ("Social Studies", "SOCIAL"),
]


def _num(val):
    if pd.isna(val) or str(val).strip() in ["", "-", "NA", "nan", "None"]:
        return 0
    try:
        return int(round(float(str(val).replace(",", "").strip())))
    except Exception:
        return 0


def _read_slip_test_excel(up_file):
    """Smart-reads the 2-tier Slip Test Marks Entry Excel/CSV."""
    if up_file.name.lower().endswith(".csv"):
        raw = pd.read_csv(up_file, header=None, dtype=str)
    else:
        try:
            raw = pd.read_excel(up_file, header=None, dtype=str)
        except Exception:
            up_file.seek(0)
            try:
                raw = pd.read_excel(up_file, header=None, dtype=str, engine="xlrd")
            except Exception:
                up_file.seek(0)
                raw = pd.read_html(up_file)[0].astype(str)

    hdr_idx = None
    for i in range(min(15, len(raw))):
        row_vals = [str(x).strip().upper() for x in raw.iloc[i].tolist()]
        if any("SCHOOL CODE" in v or "SCHOOL_CODE" in v or "SCHOOL NAME" in v for v in row_vals):
            hdr_idx = i
            break

    if hdr_idx is None:
        raise ValueError("Excel lo 'School Name' leda 'School Code' heading kanipinchaledu.")

    data_start = hdr_idx + 2
    sub_row = [str(x).strip().upper() for x in raw.iloc[hdr_idx + 1].tolist()] if hdr_idx + 1 < len(raw) else []
    if not any("0-9" in s or "10-16" in s or "17-20" in s for s in sub_row):
        data_start = hdr_idx + 1

    data = raw.iloc[data_start:].copy().reset_index(drop=True)
    rows = []

    for _, r in data.iterrows():
        school_name = str(r.iloc[6]).strip() if len(r) > 6 and pd.notna(r.iloc[6]) else ""
        mandal_name = str(r.iloc[4]).strip() if len(r) > 4 and pd.notna(r.iloc[4]) else ""
        if not school_name or school_name.upper() in ["NAN", "NONE", "TOTAL", "GRAND TOTAL"]:
            continue

        tot_roll = _num(r.iloc[7]) if len(r) > 7 else 0
        row_dict = {
            "Date": str(r.iloc[0]).strip() if len(r) > 0 and pd.notna(r.iloc[0]) else "",
            "District": str(r.iloc[2]).strip() if len(r) > 2 and pd.notna(r.iloc[2]) else "",
            "Division": str(r.iloc[3]).strip() if len(r) > 3 and pd.notna(r.iloc[3]) else "",
            "Mandal": mandal_name,
            "School Code": str(r.iloc[5]).replace(".0", "").strip() if len(r) > 5 and pd.notna(r.iloc[5]) else "",
            "School Name": school_name,
            "Total Students": tot_roll,
        }

        tot_0_9 = 0
        tot_10_16 = 0
        tot_17_20 = 0
        tot_entered = 0
        max_sub_entered = 0
        pending_subjects_cnt = 0

        col_ptr = 8
        for subj_full, subj_short in SUBJECTS:
            b1 = _num(r.iloc[col_ptr]) if len(r) > col_ptr else 0
            b2 = _num(r.iloc[col_ptr + 1]) if len(r) > col_ptr + 1 else 0
            b3 = _num(r.iloc[col_ptr + 2]) if len(r) > col_ptr + 2 else 0
            col_ptr += 3

            s_tot = b1 + b2 + b3
            s_pend = max(0, tot_roll - s_tot)
            if s_pend > 0:
                pending_subjects_cnt += 1
            if s_tot > max_sub_entered:
                max_sub_entered = s_tot

            row_dict[f"{subj_short}_0_9"] = b1
            row_dict[f"{subj_short}_10_16"] = b2
            row_dict[f"{subj_short}_17_20"] = b3
            row_dict[f"{subj_short}_ENT"] = s_tot
            row_dict[f"{subj_short}_PEND"] = s_pend
            row_dict[f"{subj_short}_0_9_pct"] = round((b1 / s_tot * 100), 1) if s_tot > 0 else 0.0

            tot_0_9 += b1
            tot_10_16 += b2
            tot_17_20 += b3
            tot_entered += s_tot

        row_dict["Total_0_9"] = tot_0_9
        row_dict["Total_10_16"] = tot_10_16
        row_dict["Total_17_20"] = tot_17_20
        row_dict["Total_Subject_Entries"] = tot_entered
        row_dict["Blooming_Pct"] = round((tot_0_9 / tot_entered * 100), 2) if tot_entered > 0 else 0.0
        row_dict["Rising_Pct"] = round((tot_10_16 / tot_entered * 100), 2) if tot_entered > 0 else 0.0
        row_dict["Shining_Pct"] = round((tot_17_20 / tot_entered * 100), 2) if tot_entered > 0 else 0.0
        row_dict["Pending_Subjects_Count"] = pending_subjects_cnt
        row_dict["Compliance_Status"] = "COMPLETE" if pending_subjects_cnt == 0 and tot_entered > 0 else ("NOT STARTED" if tot_entered == 0 else f"PENDING ({pending_subjects_cnt} Sub)")

        rows.append(row_dict)

    return pd.DataFrame(rows)


# ==================== 1. SCHOOL-WISE SLIP TEST ANALYSIS CARD (A4 LANDSCAPE) ====================
class SchoolSlipTestCardPDF(FPDF):
    def __init__(self, report_date_str):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.set_auto_page_break(auto=False)

    def add_school_card(self, row):
        self.add_page()

        # Header Banner
        self.set_fill_color(20, 45, 85)
        self.rect(8, 6, 281, 16, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(11, 8)
        self.cell(200, 5.5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 9.8)
        self.cell(75, 5.5, f"MISSION MARCH SSC 2027 | DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "", 8.8)
        self.set_text_color(225, 235, 250)
        self.set_xy(11, 14.5)
        self.cell(275, 5, "SCHOOL-WISE SLIP TEST ANALYSIS & LEAP COMPLIANCE REPORT CARD (20 MARKS SCALE)", ln=1)

        # School Metadata Box
        self.set_fill_color(242, 246, 252)
        self.set_draw_color(180, 195, 220)
        self.rect(8, 24, 281, 16.5, "FD")
        self.set_text_color(15, 30, 60)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(11, 25.5)
        self.cell(210, 6, f"{row['School Name']}  (UDISE: {row['School Code']})"[:95], ln=0)

        # Priority Adoption Badge
        bl_pct = float(row["Blooming_Pct"])
        if bl_pct >= 30.0:
            self.set_fill_color(195, 30, 30)
            badge_txt = "PRIORITY ADOPTION SCHOOL"
        elif bl_pct >= 15.0:
            self.set_fill_color(205, 110, 10)
            badge_txt = "REMEDIAL FOCUS NEEDED"
        else:
            self.set_fill_color(20, 125, 55)
            badge_txt = "SATISFACTORY PERFORMANCE"
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.2)
        self.set_xy(222, 25.5)
        self.cell(64, 6.2, badge_txt, border=0, align="C", fill=True)

        self.set_font("Helvetica", "B", 9)
        self.set_text_color(45, 55, 75)
        self.set_xy(11, 33)
        self.cell(
            275, 5.5,
            f"Division: {row['Division']}   |   Mandal: {row['Mandal']}   |   Total Class X Roll: {int(row['Total Students'])}   |   LEAP Entry Status: {row['Compliance_Status']}",
            ln=1
        )

        # KPI Cards Row (4 Boxes)
        kpis = [
            (8, 67, (235, 244, 255), (25, 75, 145), "TOTAL ENTRIES (ALL 7 SUB)", f"{int(row['Total_Subject_Entries'])}"),
            (79, 67, (255, 236, 236), (185, 25, 25), "BLOOMING (0-9 MARKS)", f"{int(row['Total_0_9'])}  ({bl_pct:.1f}%)"),
            (150, 67, (255, 247, 230), (175, 95, 5), "RISING (10-16 MARKS)", f"{int(row['Total_10_16'])}  ({row['Rising_Pct']:.1f}%)"),
            (221, 68, (235, 250, 240), (15, 115, 50), "SHINING (17-20 MARKS)", f"{int(row['Total_17_20'])}  ({row['Shining_Pct']:.1f}%)"),
        ]
        for x_k, w_k, bg_rgb, fg_rgb, lbl, val in kpis:
            self.set_fill_color(*bg_rgb)
            self.set_draw_color(*fg_rgb)
            self.rect(x_k, 43.5, w_k, 19, "FD")
            self.set_xy(x_k, 45.5)
            self.set_font("Helvetica", "B", 7.8)
            self.set_text_color(*fg_rgb)
            self.cell(w_k, 5, lbl, align="C", ln=1)
            self.set_xy(x_k, 52)
            self.set_font("Helvetica", "B", 13)
            self.cell(w_k, 8, val, align="C", ln=1)

        # Subject-wise Risk & Compliance Table
        self.set_font("Helvetica", "B", 10.2)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 67)
        self.cell(281, 6.5, "SUBJECT-WISE SLIP TEST PERFORMANCE, 24-HOUR LEAP ENTRY COMPLIANCE & RISK ANALYSIS", ln=1)

        widths = [54, 24, 24, 24, 22, 22, 24, 30, 57]
        headers = [
            "SUBJECT NAME", "0-9 Marks\n(Blooming)", "10-16 Marks\n(Rising)", "17-20 Marks\n(Shining)",
            "Total\nEntered", "Pending\nEntries", "Blooming\n%", "LEAP Entry\nStatus", "DIAGNOSTIC PRIORITY"
        ]
        y_hdr = 74.5
        h_hdr = 11.0
        x_curr = 8
        self.set_fill_color(10, 95, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.0)
        for w, h in zip(widths, headers):
            self.set_xy(x_curr, y_hdr)
            self.cell(w, h_hdr, "", border=1, fill=True)
            lines = h.split("\n")
            start_y = y_hdr + (h_hdr - len(lines) * 4.0) / 2
            for li, ltxt in enumerate(lines):
                self.set_xy(x_curr, start_y + li * 4.0)
                self.cell(w, 4.0, ltxt, border=0, align="C")
            x_curr += w

        y_r = y_hdr + h_hdr
        row_h = 11.8
        for subj_full, subj_short in SUBJECTS:
            b1 = int(row[f"{subj_short}_0_9"])
            b2 = int(row[f"{subj_short}_10_16"])
            b3 = int(row[f"{subj_short}_17_20"])
            ent = int(row[f"{subj_short}_ENT"])
            pend = int(row[f"{subj_short}_PEND"])
            bpct = float(row[f"{subj_short}_0_9_pct"])

            leap_st = "COMPLETE" if (pend == 0 and ent > 0) else ("NOT ENTERED" if ent == 0 else f"PEND ({pend})")
            if ent == 0:
                diag_txt = "Marks Not Entered in LEAP"
                bg_row = (248, 249, 250)
                fg_diag = (110, 110, 110)
            elif bpct >= 30.0:
                diag_txt = f"CRITICAL FOCUS ({b1} Blooming)"
                bg_row = (255, 236, 236)
                fg_diag = (180, 20, 20)
            elif bpct > 0:
                diag_txt = f"Remedial Needed ({b1} Blooming)"
                bg_row = (255, 249, 232)
                fg_diag = (165, 95, 0)
            else:
                diag_txt = "Zero Blooming (Good)"
                bg_row = (236, 250, 241)
                fg_diag = (15, 115, 50)

            self.set_xy(8, y_r)
            self.set_fill_color(*bg_row)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "B", 9.5)
            self.cell(widths[0], row_h, f"  {subj_full}", border=1, align="L", fill=True)

            self.set_font("Helvetica", "B", 9.5)
            self.set_text_color(185, 25, 25)
            self.cell(widths[1], row_h, str(b1), border=1, align="C", fill=True)
            self.set_text_color(175, 95, 5)
            self.cell(widths[2], row_h, str(b2), border=1, align="C", fill=True)
            self.set_text_color(15, 115, 50)
            self.cell(widths[3], row_h, str(b3), border=1, align="C", fill=True)

            self.set_text_color(20, 25, 35)
            self.cell(widths[4], row_h, str(ent), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25 if pend > 0 else 100)
            self.cell(widths[5], row_h, str(pend), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25 if bpct >= 30 else 35)
            self.cell(widths[6], row_h, f"{bpct:.1f}%", border=1, align="C", fill=True)

            self.set_font("Helvetica", "B", 8.2)
            self.set_text_color(15, 115, 50) if leap_st == "COMPLETE" else self.set_text_color(185, 25, 25)
            self.cell(widths[7], row_h, leap_st, border=1, align="C", fill=True)

            self.set_text_color(*fg_diag)
            self.set_font("Helvetica", "B", 8.6)
            self.cell(widths[8], row_h, diag_txt, border=1, align="C", fill=True)
            y_r += row_h

        # Action Plan Box (Footer Notes matching State Proceedings)
        self.set_fill_color(245, 248, 252)
        self.set_draw_color(140, 160, 190)
        self.rect(8, 171, 281, 24, "FD")
        self.set_xy(11, 172.5)
        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(20, 45, 85)
        self.cell(275, 5, "KEY ACTION POINTS AS PER MISSION MARCH SSC 2027 PHASE II GUIDELINES (Rc.No. GE-EXAMOSSC(REFM)/7/2026-DGE):", ln=1)
        self.set_font("Helvetica", "", 8.0)
        self.set_text_color(35, 45, 60)
        self.set_xy(11, 178)
        self.multi_cell(
            275, 4.8,
            "1. 8:00 AM - 9:00 AM Remedial Session: First priority to Blooming Stars (0-9 Marks) using Level-1 Question Bank & Mentor follow-up.\n"
            "2. 24-Hour LEAP Entry: Headmaster to ensure pending entries are completed within 24 hours of conducting the daily Slip Test.\n"
            "3. Weekly Progression Review: Track migration of students from 0-9 -> 10-16 -> 17-20 bands during MEO / DyEO school visits."
        )

        # Page Footer
        self.set_draw_color(190, 200, 215)
        self.line(8, 199, 289, 199)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(90, 100, 115)
        self.set_xy(8, 200.5)
        self.cell(185, 5, f"O/o District Educational Officer, West Godavari, Bhimavaram | School: {row['School Name'][:55]}", align="L")
        self.cell(96, 5, "HM Review Meeting - Slip Test Analysis", align="R")


# ==================== 2. MANDAL-WISE COMPARATIVE ABSTRACT PDF ====================
class SlipTestMandalPDF(FPDF):
    def __init__(self, report_date_str, title_suffix="ALL MANDALS"):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.title_suffix = title_suffix
        self.set_auto_page_break(auto=True, margin=10)

    def header(self):
        self.set_fill_color(20, 45, 85)
        self.rect(6, 5, 285, 15, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(9, 7)
        self.cell(205, 5.5, "MISSION MARCH SSC 2027 - PHASE II :: SLIP TEST ANALYSIS", ln=0)
        self.set_font("Helvetica", "B", 9.5)
        self.cell(74, 5.5, f"DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(225, 235, 250)
        self.set_xy(9, 13)
        self.cell(279, 5, f"MANDAL-WISE BLOOMING (0-9), RISING (10-16) & SHINING (17-20) ABSTRACT ({self.title_suffix})", align="L", ln=1)

        self.col_widths = [9, 32, 13, 18, 17, 17, 17, 17, 17, 17, 17, 17, 19, 19, 19, 20]
        diff = 285 - sum(self.col_widths)
        self.col_widths[1] += diff

        headers = [
            "S.No", "Mandal\nName", "Sch.\nCnt", "Total\nRoll",
            "TEL\n0-9%", "HIN\n0-9%", "ENG\n0-9%", "MAT\n0-9%",
            "PS\n0-9%", "BS\n0-9%", "SOC\n0-9%",
            "0-9\n(Bloom)", "10-16\n(Rising)", "17-20\n(Shine)",
            "Bloom\n%", "Shine\n%"
        ]
        y_hdr = 22
        h_hdr = 11.0
        x_curr = 6
        self.set_fill_color(10, 95, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.0)
        for w, h in zip(self.col_widths, headers):
            self.set_xy(x_curr, y_hdr)
            self.cell(w, h_hdr, "", border=1, fill=True)
            lines = h.split("\n")
            start_y = y_hdr + (h_hdr - len(lines) * 3.8) / 2
            for li, ltxt in enumerate(lines):
                self.set_xy(x_curr, start_y + li * 3.8)
                self.cell(w, 3.8, ltxt, border=0, align="C")
            x_curr += w
        self.set_y(y_hdr + h_hdr)

    def footer(self):
        self.set_y(-9)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(90, 100, 115)
        self.cell(160, 5, "O/o District Educational Officer, West Godavari, Bhimavaram", align="L")
        self.cell(125, 5, f"Page {self.page_no()}", align="R")

    def add_rows(self, mdf):
        self.add_page()
        row_h = 7.2 if len(mdf) <= 22 else 6.4
        for idx, (_, r) in enumerate(mdf.iterrows(), start=1):
            if self.get_y() + row_h > 195:
                self.add_page()
            bg = (244, 248, 252) if idx % 2 == 0 else (255, 255, 255)
            self.set_x(6)
            vals = [
                (str(idx), "C", (20, 25, 35), "B"),
                (str(r["Mandal"])[:18], "L", (15, 25, 40), "B"),
                (str(int(r["Schools"])), "C", (20, 25, 35), ""),
                (str(int(r["Total Students"])), "R", (20, 25, 35), ""),
                (f"{r['TELUGU_0_9_pct']:.1f}%", "C", (185, 25, 25) if r["TELUGU_0_9_pct"] >= 30 else (30, 40, 55), ""),
                (f"{r['HINDI_0_9_pct']:.1f}%", "C", (185, 25, 25) if r["HINDI_0_9_pct"] >= 30 else (30, 40, 55), ""),
                (f"{r['ENGLISH_0_9_pct']:.1f}%", "C", (185, 25, 25) if r["ENGLISH_0_9_pct"] >= 30 else (30, 40, 55), ""),
                (f"{r['MATHS_0_9_pct']:.1f}%", "C", (185, 25, 25) if r["MATHS_0_9_pct"] >= 30 else (30, 40, 55), ""),
                (f"{r['PS_0_9_pct']:.1f}%", "C", (185, 25, 25) if r["PS_0_9_pct"] >= 30 else (30, 40, 55), ""),
                (f"{r['BS_0_9_pct']:.1f}%", "C", (185, 25, 25) if r["BS_0_9_pct"] >= 30 else (30, 40, 55), ""),
                (f"{r['SOCIAL_0_9_pct']:.1f}%", "C", (185, 25, 25) if r["SOCIAL_0_9_pct"] >= 30 else (30, 40, 55), ""),
                (str(int(r["Total_0_9"])), "R", (185, 25, 25), "B"),
                (str(int(r["Total_10_16"])), "R", (180, 100, 0), ""),
                (str(int(r["Total_17_20"])), "R", (15, 110, 50), ""),
                (f"{r['Blooming_Pct']:.1f}%", "R", (185, 25, 25), "B"),
                (f"{r['Shining_Pct']:.1f}%", "R", (15, 110, 50), "B"),
            ]
            for w, (txt, aln, clr, sty) in zip(self.col_widths, vals):
                self.set_fill_color(*bg)
                self.set_text_color(*clr)
                self.set_font("Helvetica", sty, 7.6)
                self.cell(w, row_h, txt, border=1, align=aln, fill=True)
            self.ln()


# ==================== STREAMLIT UI ====================
def render_slip_test_analysis_tab():
    st.subheader("SLIP TEST ANALYSIS - MISSION MARCH SSC 2027 (PHASE II)")

    up_file = st.file_uploader(
        "Upload Slip Test Marks Entry Excel / CSV file",
        type=["xlsx", "xls", "csv"],
        key="up_slip_test_mm",
    )

    if up_file is None:
        st.info("Slip Test Marks Entry Excel (.xlsx/.xls) leda CSV file upload cheyandi. Automatic gaa School-wise Review Cards, Mandal Abstract, LEAP Compliance & Priority Adoption Lists vastayi.")
        return

    try:
        df = _read_slip_test_excel(up_file)
        if df.empty:
            st.warning("Upload chesina file lo school data kanipinchaledu.")
            return

        c1, c2, c3 = st.columns(3)
        with c1:
            divs = ["ALL DIVISIONS"] + sorted([d for d in df["Division"].unique().tolist() if d])
            sel_div = st.selectbox("Division:", divs, key="st_div")
        with c2:
            sub_df = df if sel_div == "ALL DIVISIONS" else df[df["Division"] == sel_div]
            mandals = ["ALL MANDALS"] + sorted([m for m in sub_df["Mandal"].unique().tolist() if m])
            sel_mandal = st.selectbox("Mandal:", mandals, key="st_mandal")
        with c3:
            rep_date = st.date_input("Report Date:", value=datetime.today(), key="st_date")

        view_df = sub_df if sel_mandal == "ALL MANDALS" else sub_df[sub_df["Mandal"] == sel_mandal]
        view_df = view_df.sort_values(["Division", "Mandal", "School Name"]).reset_index(drop=True)
        date_str = rep_date.strftime("%d-%m-%Y")

        # KPI Cards
        tot_sch = len(view_df)
        tot_roll = int(view_df["Total Students"].sum())
        tot_ent = int(view_df["Total_Subject_Entries"].sum())
        tot_b = int(view_df["Total_0_9"].sum())
        tot_s = int(view_df["Total_17_20"].sum())
        pend_sch = int((view_df["Pending_Subjects_Count"] > 0).sum())

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("Schools Covered", f"{tot_sch}")
        k2.metric("Total Students", f"{tot_roll}")
        k3.metric("Blooming (0-9 Marks)", f"{(tot_b/tot_ent*100 if tot_ent else 0):.1f}%")
        k4.metric("Shining (17-20 Marks)", f"{(tot_s/tot_ent*100 if tot_ent else 0):.1f}%")
        k5.metric("LEAP Pending Schools", f"{pend_sch}")

        st.divider()

        # School-wise Slip Test Analysis Cards (Single & Bulk PDFs)
        st.markdown("#### 1. School-wise Slip Test Analysis Report Cards (PDF)")
        col_a, col_b = st.columns(2)
        with col_a:
            sch_labels = [f"{r['School Code']} - {r['School Name']} ({r['Mandal']})" for _, r in view_df.iterrows()]
            sel_sch = st.selectbox("Select Single School:", sch_labels, key="st_sel_sch")
            if sel_sch:
                sel_code = sel_sch.split(" - ")[0].strip()
                sch_row = view_df[view_df["School Code"] == sel_code].iloc[0]
                sc_pdf = SchoolSlipTestCardPDF(report_date_str=date_str)
                sc_pdf.add_school_card(sch_row)
                safe_n = "".join(ch if ch.isalnum() or ch in (" ", "_") else "_" for ch in sch_row["School Name"]).strip().replace(" ", "_")
                st.download_button(
                    label=f"Download {sch_row['School Name'][:28]} Slip Test Card PDF",
                    data=bytes(sc_pdf.output()),
                    file_name=f"{sch_row['School Code']}_{safe_n}_Slip_Test_Card_{date_str}.pdf",
                    mime="application/pdf",
                    type="primary",
                )

        with col_b:
            st.write(" ")
            st.write(" ")
            if st.button(f"Generate Master Bulk Slip Test PDF ({len(view_df)} Schools)", key="btn_st_bulk"):
                bulk_pdf = SchoolSlipTestCardPDF(report_date_str=date_str)
                for _, r in view_df.iterrows():
                    bulk_pdf.add_school_card(r)
                tag = sel_mandal if sel_mandal != "ALL MANDALS" else sel_div
                st.download_button(
                    label=f"Download Master Slip Test Cards PDF ({len(view_df)} Pages)",
                    data=bytes(bulk_pdf.output()),
                    file_name=f"Master_Slip_Test_Cards_{tag.replace(' ', '_')}_{date_str}.pdf",
                    mime="application/pdf",
                )

        st.divider()

        # Mandal-wise Abstract
        agg_rows = []
        for mandal, grp in view_df.groupby("Mandal"):
            ent = int(grp["Total_Subject_Entries"].sum())
            b = int(grp["Total_0_9"].sum())
            r_cnt = int(grp["Total_10_16"].sum())
            s = int(grp["Total_17_20"].sum())
            row = {
                "Mandal": mandal,
                "Schools": len(grp),
                "Total Students": int(grp["Total Students"].sum()),
                "Total_0_9": b,
                "Total_10_16": r_cnt,
                "Total_17_20": s,
                "Blooming_Pct": round(b / ent * 100, 1) if ent > 0 else 0.0,
                "Shining_Pct": round(s / ent * 100, 1) if ent > 0 else 0.0,
            }
            for _, sshort in SUBJECTS:
                sb = int(grp[f"{sshort}_0_9"].sum())
                st_tot = sb + int(grp[f"{sshort}_10_16"].sum()) + int(grp[f"{sshort}_17_20"].sum())
                row[f"{sshort}_0_9_pct"] = round(sb / st_tot * 100, 1) if st_tot > 0 else 0.0
            agg_rows.append(row)

        mandal_df = pd.DataFrame(agg_rows).sort_values("Blooming_Pct", ascending=False).reset_index(drop=True)
        st.markdown("#### 2. Mandal-wise Slip Test Abstract (Sorted by 0-9 Marks %)")
        st.dataframe(mandal_df, use_container_width=True, hide_index=True)

        m_pdf = SlipTestMandalPDF(report_date_str=date_str, title_suffix=f"{sel_div} | {sel_mandal}")
        m_pdf.add_rows(mandal_df)
        st.download_button(
            label="Download Mandal-wise Slip Test Analysis PDF",
            data=bytes(m_pdf.output()),
            file_name=f"WG_Slip_Test_Mandal_Abstract_{sel_div.replace(' ', '_')}_{date_str}.pdf",
            mime="application/pdf",
        )

        # Priority Adoption List
        st.markdown("#### 3. Officer Adoption Priority Schools (Highest 0-9 Marks %)")
        prio_df = view_df.sort_values("Blooming_Pct", ascending=False)[
            ["Division", "Mandal", "School Code", "School Name", "Total Students", "Blooming_Pct", "Rising_Pct", "Shining_Pct", "Compliance_Status"]
        ].head(15).reset_index(drop=True)
        prio_df.insert(0, "Rank", range(1, len(prio_df) + 1))
        st.dataframe(prio_df, use_container_width=True, hide_index=True)

    except Exception as e:
        st.error(f"Error processing Slip Test file: {e}")
