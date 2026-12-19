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


def _clean_date(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if not s or s.upper() in ["NAN", "NONE", "NAT"]:
        return ""
    try:
        # Handle YYYY-MM-DD or DD-MM-YYYY safely
        if "-" in s and len(s.split("-")[0]) == 4:
            dt = pd.to_datetime(s, format="%Y-%m-%d", errors="coerce")
        else:
            dt = pd.to_datetime(s, dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.strftime("%d-%m-%Y")
    except Exception:
        pass
    return s.split(" ")[0]


def _read_slip_test_excel(up_file):
    """Smart-reads the 2-tier multi-date Slip Test Marks Entry Excel/CSV."""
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
        school_code = str(r.iloc[5]).replace(".0", "").strip() if len(r) > 5 and pd.notna(r.iloc[5]) else ""
        mandal_name = str(r.iloc[4]).strip() if len(r) > 4 and pd.notna(r.iloc[4]) else ""
        if not school_name or school_name.upper() in ["NAN", "NONE", "TOTAL", "GRAND TOTAL"]:
            continue

        date_str = _clean_date(r.iloc[0] if len(r) > 0 else "")
        tot_roll = _num(r.iloc[7]) if len(r) > 7 else 0

        row_dict = {
            "Date": date_str,
            "District": str(r.iloc[2]).strip() if len(r) > 2 and pd.notna(r.iloc[2]) else "",
            "Division": str(r.iloc[3]).strip() if len(r) > 3 and pd.notna(r.iloc[3]) else "",
            "Mandal": mandal_name,
            "School Code": school_code,
            "School Name": school_name,
            "Total Students": tot_roll,
        }

        tot_0_9 = 0
        tot_10_16 = 0
        tot_17_20 = 0
        tot_entered = 0

        col_ptr = 8
        for subj_full, subj_short in SUBJECTS:
            b1 = _num(r.iloc[col_ptr]) if len(r) > col_ptr else 0
            b2 = _num(r.iloc[col_ptr + 1]) if len(r) > col_ptr + 1 else 0
            b3 = _num(r.iloc[col_ptr + 2]) if len(r) > col_ptr + 2 else 0
            col_ptr += 3

            s_tot = b1 + b2 + b3
            row_dict[f"{subj_short}_0_9"] = b1
            row_dict[f"{subj_short}_10_16"] = b2
            row_dict[f"{subj_short}_17_20"] = b3
            row_dict[f"{subj_short}_ENT"] = s_tot

            tot_0_9 += b1
            tot_10_16 += b2
            tot_17_20 += b3
            tot_entered += s_tot

        row_dict["Row_0_9"] = tot_0_9
        row_dict["Row_10_16"] = tot_10_16
        row_dict["Row_17_20"] = tot_17_20
        row_dict["Row_Entries"] = tot_entered
        row_dict["Row_Blooming_Pct"] = round((tot_0_9 / tot_entered * 100), 1) if tot_entered > 0 else 0.0
        row_dict["Row_Shining_Pct"] = round((tot_17_20 / tot_entered * 100), 1) if tot_entered > 0 else 0.0

        rows.append(row_dict)

    return pd.DataFrame(rows)


def _aggregate_unique_schools(raw_df):
    """Groups multi-date rows into EXACT UNIQUE SCHOOLS (e.g., 255 schools)."""
    sch_rows = []
    for code, grp in raw_df.groupby("School Code", sort=False):
        grp_sorted = grp.copy()
        first_r = grp_sorted.iloc[0]
        tot_roll = int(grp_sorted["Total Students"].max())
        tests_count = grp_sorted["Date"].nunique()

        rec = {
            "School Code": code,
            "School Name": first_r["School Name"],
            "Division": first_r["Division"],
            "Mandal": first_r["Mandal"],
            "Total Students": tot_roll,
            "Tests_Conducted": tests_count,
            "Latest_Date": sorted([d for d in grp_sorted["Date"].unique().tolist() if d])[-1] if tests_count > 0 else "-",
        }

        tot_0_9 = 0
        tot_10_16 = 0
        tot_17_20 = 0
        tot_ent = 0

        for _, sshort in SUBJECTS:
            b1 = int(grp_sorted[f"{sshort}_0_9"].sum())
            b2 = int(grp_sorted[f"{sshort}_10_16"].sum())
            b3 = int(grp_sorted[f"{sshort}_17_20"].sum())
            ent = b1 + b2 + b3
            rec[f"{sshort}_0_9"] = b1
            rec[f"{sshort}_10_16"] = b2
            rec[f"{sshort}_17_20"] = b3
            rec[f"{sshort}_ENT"] = ent
            rec[f"{sshort}_0_9_pct"] = round((b1 / ent * 100), 1) if ent > 0 else 0.0

            tot_0_9 += b1
            tot_10_16 += b2
            tot_17_20 += b3
            tot_ent += ent

        rec["Total_0_9"] = tot_0_9
        rec["Total_10_16"] = tot_10_16
        rec["Total_17_20"] = tot_17_20
        rec["Total_Subject_Entries"] = tot_ent
        rec["Blooming_Pct"] = round((tot_0_9 / tot_ent * 100), 2) if tot_ent > 0 else 0.0
        rec["Rising_Pct"] = round((tot_10_16 / tot_ent * 100), 2) if tot_ent > 0 else 0.0
        rec["Shining_Pct"] = round((tot_17_20 / tot_ent * 100), 2) if tot_ent > 0 else 0.0

        sch_rows.append(rec)

    return pd.DataFrame(sch_rows).sort_values(["Division", "Mandal", "School Name"]).reset_index(drop=True)


# ==================== 2-PAGE A4 LANDSCAPE SLIP TEST REVIEW CARD ====================
class SchoolSlipTestCardPDF(FPDF):
    def __init__(self, report_date_str):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.set_auto_page_break(auto=False)

    def _draw_header_banner(self, row, page_num):
        self.set_fill_color(20, 45, 85)
        self.rect(8, 5.5, 281, 14.5, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.2)
        self.set_xy(11, 7.2)
        self.cell(195, 5.2, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 9.2)
        self.cell(80, 5.2, f"MISSION MARCH SSC 2027 | PAGE {page_num}/2 | DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "", 8.4)
        self.set_text_color(225, 235, 250)
        self.set_xy(11, 13.0)
        self.cell(275, 4.8, "SCHOOL-WISE SLIP TEST ANALYSIS, DATE-WISE SUBJECT BREAKDOWN & MANDAL PRIORITY CARD", ln=1)

        # School Metadata Bar
        self.set_fill_color(242, 246, 252)
        self.set_draw_color(180, 195, 220)
        self.rect(8, 21.5, 281, 14.5, "FD")
        self.set_text_color(15, 30, 60)
        self.set_font("Helvetica", "B", 10.8)
        self.set_xy(11, 22.8)
        self.cell(208, 5.5, f"{row['School Name']}  (UDISE: {row['School Code']})"[:95], ln=0)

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
        self.set_font("Helvetica", "B", 7.8)
        self.set_xy(222, 22.8)
        self.cell(64, 5.6, badge_txt, border=0, align="C", fill=True)

        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(45, 55, 75)
        self.set_xy(11, 29.2)
        self.cell(
            275, 4.8,
            f"Division: {row['Division']}   |   Mandal: {row['Mandal']}   |   Class X Roll: {int(row['Total Students'])}   |   Exams Held: {int(row['Tests_Conducted'])} Dates   |   Latest: {row['Latest_Date']}",
            ln=1
        )

    def _draw_footer(self, row):
        self.set_draw_color(190, 200, 215)
        self.line(8, 199.5, 289, 199.5)
        self.set_font("Helvetica", "I", 7.8)
        self.set_text_color(90, 100, 115)
        self.set_xy(8, 201)
        self.cell(185, 4.5, f"O/o District Educational Officer, West Godavari, Bhimavaram | School: {row['School Name'][:55]}", align="L")
        self.cell(96, 4.5, "HM Review Meeting - Slip Test Analysis", align="R")

    def add_school_card(self, row, school_history_df, mandal_schools_df):
        # ==================== PAGE 1/2: OVERVIEW, FOCUS SUBJECTS & MANDAL PRIORITY ====================
        self.add_page()
        self._draw_header_banner(row, 1)

        bl_pct = float(row["Blooming_Pct"])
        kpis = [
            (8, 67, (235, 244, 255), (25, 75, 145), "CUMULATIVE ENTRIES", f"{int(row['Total_Subject_Entries'])}"),
            (79, 67, (255, 236, 236), (185, 25, 25), "BLOOMING (0-9 MARKS)", f"{int(row['Total_0_9'])}  ({bl_pct:.1f}%)"),
            (150, 67, (255, 247, 230), (175, 95, 5), "RISING (10-16 MARKS)", f"{int(row['Total_10_16'])}  ({row['Rising_Pct']:.1f}%)"),
            (221, 68, (235, 250, 240), (15, 115, 50), "SHINING (17-20 MARKS)", f"{int(row['Total_17_20'])}  ({row['Shining_Pct']:.1f}%)"),
        ]
        for x_k, w_k, bg_rgb, fg_rgb, lbl, val in kpis:
            self.set_fill_color(*bg_rgb)
            self.set_draw_color(*fg_rgb)
            self.rect(x_k, 39.5, w_k, 17, "FD")
            self.set_xy(x_k, 41.2)
            self.set_font("Helvetica", "B", 7.6)
            self.set_text_color(*fg_rgb)
            self.cell(w_k, 4.5, lbl, align="C")
            self.set_xy(x_k, 47)
            self.set_font("Helvetica", "B", 12.2)
            self.cell(w_k, 7, val, align="C")

        # LEFT: Subject-wise Cumulative Table
        self.set_font("Helvetica", "B", 9.0)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 60.5)
        self.cell(165, 5.5, "1. SUBJECT-WISE CUMULATIVE ANALYSIS (ALL DATES)", ln=1)

        sw = [46, 19, 19, 19, 18, 19, 25]
        sh = ["SUBJECT", "0-9\n(Bloom)", "10-16\n(Rising)", "17-20\n(Shine)", "Total\nEnt.", "Bloom\n%", "STATUS"]
        x_l = 8
        y_hdr = 66.5
        self.set_fill_color(10, 95, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.2)
        for w, h in zip(sw, sh):
            self.set_xy(x_l, y_hdr)
            self.cell(w, 9.5, "", border=1, fill=True)
            lines = h.split("\n")
            sy = y_hdr + (9.5 - len(lines) * 3.6) / 2
            for li, lt in enumerate(lines):
                self.set_xy(x_l, sy + li * 3.6)
                self.cell(w, 3.6, lt, border=0, align="C")
            x_l += w

        y_r = y_hdr + 9.5
        rh = 11.2
        subj_risk_list = []
        for subj_full, subj_short in SUBJECTS:
            b1 = int(row[f"{subj_short}_0_9"])
            b2 = int(row[f"{subj_short}_10_16"])
            b3 = int(row[f"{subj_short}_17_20"])
            ent = int(row[f"{subj_short}_ENT"])
            bpct = float(row[f"{subj_short}_0_9_pct"])

            if ent > 0:
                subj_risk_list.append((subj_full, bpct, b1))

            if ent == 0:
                bg_row, st_t, fg_st = (248, 249, 250), "Not Held", (110, 110, 110)
            elif bpct >= 25.0:
                bg_row, st_t, fg_st = (255, 236, 236), "CRITICAL", (185, 25, 25)
            elif bpct >= 10.0:
                bg_row, st_t, fg_st = (255, 249, 232), "REMEDIAL", (165, 95, 0)
            else:
                bg_row, st_t, fg_st = (236, 250, 241), "GOOD", (15, 115, 50)

            self.set_xy(8, y_r)
            self.set_fill_color(*bg_row)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "B", 8.2)
            self.cell(sw[0], rh, f" {subj_full}", border=1, align="L", fill=True)
            self.set_text_color(185, 25, 25)
            self.cell(sw[1], rh, str(b1), border=1, align="C", fill=True)
            self.set_text_color(175, 95, 5)
            self.cell(sw[2], rh, str(b2), border=1, align="C", fill=True)
            self.set_text_color(15, 115, 50)
            self.cell(sw[3], rh, str(b3), border=1, align="C", fill=True)
            self.set_text_color(20, 25, 35)
            self.cell(sw[4], rh, str(ent), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25 if bpct >= 25 else 35)
            self.cell(sw[5], rh, f"{bpct:.1f}%", border=1, align="C", fill=True)
            self.set_text_color(*fg_st)
            self.set_font("Helvetica", "B", 7.2)
            self.cell(sw[6], rh, st_t, border=1, align="C", fill=True)
            y_r += rh

        # RIGHT TOP: WHICH SUBJECTS NEED FOCUS
        subj_risk_list.sort(key=lambda x: x[1], reverse=True)
        self.set_font("Helvetica", "B", 9.0)
        self.set_text_color(185, 25, 25)
        self.set_xy(178, 60.5)
        self.cell(111, 5.5, "2. WHICH SUBJECTS NEED FOCUS (TOP 3)", ln=1)

        self.set_fill_color(255, 240, 240)
        self.set_draw_color(195, 45, 45)
        self.rect(178, 66.5, 111, 27, "FD")
        y_f = 69
        if subj_risk_list:
            for rank_s, (sname, bp, bc) in enumerate(subj_risk_list[:3], start=1):
                self.set_xy(181, y_f)
                self.set_font("Helvetica", "B", 8.5)
                self.set_text_color(150, 20, 20)
                self.cell(105, 6.8, f"{rank_s}. {sname}:  {bp:.1f}% Blooming  ({bc} Entries)", ln=1)
                y_f += 7.5
        else:
            self.set_xy(181, 75)
            self.set_font("Helvetica", "", 8.2)
            self.cell(105, 6, "No exam entries available.")

        # RIGHT BOTTOM: WHICH SCHOOLS NEED FOCUS IN THIS MANDAL (TOP 5)
        self.set_font("Helvetica", "B", 9.0)
        self.set_text_color(20, 45, 85)
        self.set_xy(178, 98)
        self.cell(111, 5.5, f"3. FOCUS SCHOOLS IN {row['Mandal']} (TOP 5)", ln=1)

        mw = [8, 63, 20, 20]
        mh = ["Rk", "SCHOOL NAME", "Bloom %", "Shine %"]
        x_m = 178
        self.set_fill_color(35, 75, 135)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.2)
        for w, h in zip(mw, mh):
            self.set_xy(x_m, 104)
            self.cell(w, 7.5, h, border=1, align="C", fill=True)
            x_m += w

        top_mandal = mandal_schools_df.sort_values("Blooming_Pct", ascending=False).head(5).reset_index(drop=True)
        y_m = 111.5
        for idx_m, mr in top_mandal.iterrows():
            is_this = (str(mr["School Code"]) == str(row["School Code"]))
            self.set_fill_color(255, 245, 210) if is_this else self.set_fill_color(255, 255, 255)
            self.set_text_color(15, 25, 45)
            self.set_font("Helvetica", "B" if is_this else "", 7.2)
            self.set_xy(178, y_m)
            self.cell(mw[0], 8.2, str(idx_m + 1), border=1, align="C", fill=True)
            self.cell(mw[1], 8.2, f" {str(mr['School Name'])[:30]}", border=1, align="L", fill=True)
            self.set_text_color(185, 25, 25)
            self.cell(mw[2], 8.2, f"{mr['Blooming_Pct']:.1f}%", border=1, align="C", fill=True)
            self.set_text_color(15, 115, 50)
            self.cell(mw[3], 8.2, f"{mr['Shining_Pct']:.1f}%", border=1, align="C", fill=True)
            y_m += 8.2

        # Action Box
        self.set_fill_color(245, 248, 252)
        self.set_draw_color(140, 160, 190)
        self.rect(8, 166, 281, 29, "FD")
        self.set_xy(11, 168.5)
        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(20, 45, 85)
        self.cell(275, 5, "KEY ACTION POINTS AS PER MISSION MARCH SSC 2027 - PHASE II (Rc.No. GE-EXAMOSSC(REFM)/7/2026-DGE):", ln=1)
        self.set_font("Helvetica", "", 8.2)
        self.set_text_color(35, 45, 60)
        self.set_xy(11, 174.5)
        self.multi_cell(
            275, 5.2,
            "1. Focus Subjects (above) require immediate Remedial Coaching from 8:00 AM - 9:00 AM using the Level-1 Question Bank.\n"
            "2. Check Page 2 for Date-wise Subject Analysis & Marks Entry Pendency Students Count (Class X Roll minus Entered).\n"
            "3. Ensure all pending slip test marks are uploaded in LEAP App within 24 hours. Track student migration: 0-9 -> 10-16 -> 17-20."
        )

        self._draw_footer(row)

        # ==================== PAGE 2/2: SUBJECT-WISE & DATE-WISE ANALYSIS + PENDENCY ====================
        self.add_page()
        self._draw_header_banner(row, 2)

        self.set_font("Helvetica", "B", 9.0)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 38)
        self.cell(281, 5, "4. SUBJECT-WISE & DATE-WISE SLIP TEST ANALYSIS (BLOOMING / RISING / SHINING & ENTRY PENDENCY)", ln=1)

        # 2-column grid for 7 subjects: Col 1 (x=8, w=138), Col 2 (x=151, w=138)
        col_xs = [8, 151]
        row_ys = [44, 83, 122, 161]
        sub_cw = [24, 17, 17, 17, 19, 21, 23]  # Total = 138mm
        sub_ch = ["EXAM DATE", "0-9", "10-16", "17-20", "Entered", "Pending", "Bloom %"]
        tot_roll = int(row["Total Students"])

        for idx_s, (subj_full, subj_short) in enumerate(SUBJECTS):
            gx = col_xs[idx_s % 2]
            gy = row_ys[idx_s // 2]

            # Filter dates where this subject actually had marks entered
            s_hist = school_history_df[school_history_df[f"{subj_short}_ENT"] > 0].copy()

            # Subject Mini-Title Bar
            self.set_xy(gx, gy)
            self.set_fill_color(10, 95, 95)
            self.set_text_color(255, 255, 255)
            self.set_font("Helvetica", "B", 7.8)
            self.cell(138, 5.5, f"  {subj_full.upper()}   (Total Tests: {len(s_hist)} | Roll: {tot_roll})", border=1, align="L", fill=True)

            # Mini Header
            x_t = gx
            self.set_fill_color(45, 65, 95)
            self.set_font("Helvetica", "B", 6.5)
            for w, h in zip(sub_cw, sub_ch):
                self.set_xy(x_t, gy + 5.5)
                self.cell(w, 5.0, h, border=1, align="C", fill=True)
                x_t += w

            # Rows (up to 5 latest exam dates per subject so all 7 fit cleanly on Page 2)
            y_t = gy + 10.5
            if s_hist.empty:
                self.set_xy(gx, y_t)
                self.set_fill_color(250, 250, 252)
                self.set_text_color(120, 120, 120)
                self.set_font("Helvetica", "I", 7.0)
                self.cell(138, 12, "No marks entered for this subject yet.", border=1, align="C", fill=True)
            else:
                s_hist_show = s_hist.tail(5)
                rh_m = 4.9
                for _, sr in s_hist_show.iterrows():
                    b1 = int(sr[f"{subj_short}_0_9"])
                    b2 = int(sr[f"{subj_short}_10_16"])
                    b3 = int(sr[f"{subj_short}_17_20"])
                    ent = int(sr[f"{subj_short}_ENT"])
                    pend = max(0, tot_roll - ent)
                    bpct = round((b1 / ent * 100), 1) if ent > 0 else 0.0

                    self.set_xy(gx, y_t)
                    self.set_fill_color(255, 255, 255)
                    self.set_text_color(20, 25, 35)
                    self.set_font("Helvetica", "B", 6.8)
                    self.cell(sub_cw[0], rh_m, str(sr["Date"]), border=1, align="C", fill=True)
                    self.set_text_color(185, 25, 25)
                    self.cell(sub_cw[1], rh_m, str(b1), border=1, align="C", fill=True)
                    self.set_text_color(175, 95, 5)
                    self.cell(sub_cw[2], rh_m, str(b2), border=1, align="C", fill=True)
                    self.set_text_color(15, 115, 50)
                    self.cell(sub_cw[3], rh_m, str(b3), border=1, align="C", fill=True)
                    self.set_text_color(20, 25, 35)
                    self.cell(sub_cw[4], rh_m, str(ent), border=1, align="C", fill=True)
                    self.set_text_color(185, 25, 25 if pend > 0 else 90)
                    self.cell(sub_cw[5], rh_m, str(pend), border=1, align="C", fill=True)
                    self.set_text_color(185, 25, 25 if bpct >= 25 else 35)
                    self.cell(sub_cw[6], rh_m, f"{bpct:.1f}%", border=1, align="C", fill=True)
                    y_t += rh_m

        self._draw_footer(row)


# ==================== STREAMLIT UI ====================
def render_slip_test_analysis_tab():
    st.subheader("SLIP TEST ANALYSIS - MISSION MARCH SSC 2027 (2-PAGE SCHOOL REVIEW CARDS)")

    up_file = st.file_uploader(
        "Upload Slip Test Marks Entry Excel / CSV file (One or Multiple Dates)",
        type=["xlsx", "xls", "csv"],
        key="up_slip_test_mm",
    )

    if up_file is None:
        st.info("Excel (.xlsx/.xls) leda CSV file upload cheyandi. Prathi school ki 2-page PDF Review Card (Page 1: Overview & Focus Subjects/Schools | Page 2: Subject-wise & Date-wise Analysis + Pending Count) generate avutundi.")
        return

    try:
        raw_df = _read_slip_test_excel(up_file)
        if raw_df.empty:
            st.warning("Upload chesina file lo school data kanipinchaledu.")
            return

        sch_df = _aggregate_unique_schools(raw_df)
        unique_dates = sorted([d for d in raw_df["Date"].unique().tolist() if d])

        c1, c2, c3 = st.columns(3)
        with c1:
            divs = ["ALL DIVISIONS"] + sorted([d for d in sch_df["Division"].unique().tolist() if d])
            sel_div = st.selectbox("Division:", divs, key="st_div")
        with c2:
            sub_df = sch_df if sel_div == "ALL DIVISIONS" else sch_df[sch_df["Division"] == sel_div]
            mandals = ["ALL MANDALS"] + sorted([m for m in sub_df["Mandal"].unique().tolist() if m])
            sel_mandal = st.selectbox("Mandal:", mandals, key="st_mandal")
        with c3:
            rep_date = st.date_input("Report Print Date:", value=datetime.today(), key="st_date")

        view_sch_df = sub_df if sel_mandal == "ALL MANDALS" else sub_df[sub_df["Mandal"] == sel_mandal]
        view_sch_df = view_sch_df.sort_values(["Division", "Mandal", "School Name"]).reset_index(drop=True)
        date_str = rep_date.strftime("%d-%m-%Y")

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Unique Schools", f"{len(view_sch_df)} Schools")
        k2.metric("Total Exam Dates", f"{len(unique_dates)} Dates")
        tot_ent = int(view_sch_df["Total_Subject_Entries"].sum())
        tot_b = int(view_sch_df["Total_0_9"].sum())
        tot_s = int(view_sch_df["Total_17_20"].sum())
        k3.metric("Blooming (0-9 Marks)", f"{(tot_b/tot_ent*100 if tot_ent else 0):.1f}%")
        k4.metric("Shining (17-20 Marks)", f"{(tot_s/tot_ent*100 if tot_ent else 0):.1f}%")

        st.divider()

        st.markdown(f"#### 1. School-wise 2-Page Slip Test Review Cards ({len(view_sch_df)} Unique Schools)")
        col_a, col_b = st.columns(2)
        with col_a:
            sch_labels = [f"{r['School Code']} - {r['School Name']} ({r['Mandal']})" for _, r in view_sch_df.iterrows()]
            sel_sch = st.selectbox("Select Single School:", sch_labels, key="st_sel_sch")
            if sel_sch:
                sel_code = sel_sch.split(" - ")[0].strip()
                sch_row = view_sch_df[view_sch_df["School Code"] == sel_code].iloc[0]
                sch_hist = raw_df[raw_df["School Code"] == sel_code]
                mandal_grp = sch_df[sch_df["Mandal"] == sch_row["Mandal"]]

                sc_pdf = SchoolSlipTestCardPDF(report_date_str=date_str)
                sc_pdf.add_school_card(sch_row, sch_hist, mandal_grp)
                safe_n = "".join(ch if ch.isalnum() or ch in (" ", "_") else "_" for ch in sch_row["School Name"]).strip().replace(" ", "_")
                st.download_button(
                    label=f"Download {sch_row['School Name'][:26]} Card PDF (2 Pages)",
                    data=bytes(sc_pdf.output()),
                    file_name=f"{sch_row['School Code']}_{safe_n}_Slip_Test_2Page_Card.pdf",
                    mime="application/pdf",
                    type="primary",
                )

        with col_b:
            st.write(" ")
            st.write(" ")
            if st.button(f"Generate Master Bulk PDF ({len(view_sch_df)} Schools × 2 Pages)", key="btn_st_bulk"):
                bulk_pdf = SchoolSlipTestCardPDF(report_date_str=date_str)
                for _, r in view_sch_df.iterrows():
                    sch_hist = raw_df[raw_df["School Code"] == r["School Code"]]
                    mandal_grp = sch_df[sch_df["Mandal"] == r["Mandal"]]
                    bulk_pdf.add_school_card(r, sch_hist, mandal_grp)
                tag = sel_mandal if sel_mandal != "ALL MANDALS" else sel_div
                st.download_button(
                    label=f"Download Master Slip Test Cards PDF ({len(view_sch_df)*2} Pages)",
                    data=bytes(bulk_pdf.output()),
                    file_name=f"Master_Slip_Test_2Page_Cards_{tag.replace(' ', '_')}_{date_str}.pdf",
                    mime="application/pdf",
                )

        st.divider()
        st.markdown("#### 2. Which Schools Need Focus (Sorted by Blooming % High to Low)")
        st.dataframe(
            view_sch_df.sort_values("Blooming_Pct", ascending=False)[
                ["Division", "Mandal", "School Code", "School Name", "Total Students", "Tests_Conducted", "Blooming_Pct", "Rising_Pct", "Shining_Pct"]
            ],
            use_container_width=True,
            hide_index=True,
        )

    except Exception as e:
        st.error(f"Error processing Slip Test file: {e}")
