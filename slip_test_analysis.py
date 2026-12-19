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


def _parse_dt(val):
    if pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.upper() in ["NAN", "NONE", "NAT"]:
        return None
    s_date = s.split(" ")[0]
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%y"):
        try:
            return datetime.strptime(s_date, fmt)
        except Exception:
            continue
    try:
        dt = pd.to_datetime(s_date, dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.to_pydatetime()
    except Exception:
        pass
    return None


def _clean_date(val):
    dt = _parse_dt(val)
    return dt.strftime("%Y-%m-%d") if dt else ""


def _display_date(iso_str):
    dt = _parse_dt(iso_str)
    return dt.strftime("%d-%m-%Y") if dt else str(iso_str)


def _normalize_subject_short(subj_str):
    s = str(subj_str).strip().upper()
    if "TEL" in s:
        return "TELUGU"
    if "HIN" in s:
        return "HINDI"
    if "ENG" in s:
        return "ENGLISH"
    if "MATH" in s:
        return "MATHS"
    if "PHYS" in s or s == "PS":
        return "PS"
    if "BIOL" in s or s == "BS":
        return "BS"
    if "SOC" in s:
        return "SOCIAL"
    return s


def _read_slip_test_excel(up_file):
    """Reads Sheet 1 (marks bands) and optional Sheet 2 (COMP-PENDING-ABSENT)."""
    if up_file.name.lower().endswith(".csv"):
        raw = pd.read_csv(up_file, header=None, dtype=str)
        comp_df = pd.DataFrame()
    else:
        xl = pd.ExcelFile(up_file)
        sheets = xl.sheet_names
        raw = pd.read_excel(xl, sheet_name=sheets[0], header=None, dtype=str)

        comp_sheet = next((s for s in sheets if "COMP" in s.upper() and "ABSENT" in s.upper()), None)
        if comp_sheet is None and len(sheets) > 1:
            comp_sheet = next((s for s in sheets[1:] if "PENDING" in s.upper() or "ABSENT" in s.upper()), None)
        comp_df = _read_comp_sheet(xl, comp_sheet) if comp_sheet else pd.DataFrame()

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

        col_ptr = 8
        for _, subj_short in SUBJECTS:
            b1 = _num(r.iloc[col_ptr]) if len(r) > col_ptr else 0
            b2 = _num(r.iloc[col_ptr + 1]) if len(r) > col_ptr + 1 else 0
            b3 = _num(r.iloc[col_ptr + 2]) if len(r) > col_ptr + 2 else 0
            col_ptr += 3

            s_tot = b1 + b2 + b3
            row_dict[f"{subj_short}_0_9"] = b1
            row_dict[f"{subj_short}_10_16"] = b2
            row_dict[f"{subj_short}_17_20"] = b3
            row_dict[f"{subj_short}_ENT"] = s_tot

        rows.append(row_dict)

    return pd.DataFrame(rows), comp_df


def _read_comp_sheet(xl, sheet_name):
    """Reads Sheet 2: COMP-PENDING-ABSENT."""
    try:
        raw = pd.read_excel(xl, sheet_name=sheet_name, dtype=str)
        raw.columns = [str(c).strip().upper().replace("\n", " ") for c in raw.columns]

        def _find_col(keywords):
            for kw in keywords:
                for c in raw.columns:
                    if kw in c:
                        return c
            return None

        c_code = _find_col(["SCHOOL CODE", "UDISE"])
        c_date = _find_col(["DATE OF SLIP", "DATE"])
        c_subj = _find_col(["SUBJECT"])
        c_tot = _find_col(["TOTAL STUDENT", "TOTAL"])
        c_comp = _find_col(["COMPLETED", "COMPLET"])
        c_pend = _find_col(["PENDING"])
        c_abs = _find_col(["ABSENT"])

        if not (c_code and c_date and c_subj):
            return pd.DataFrame()

        out = []
        for _, r in raw.iterrows():
            code = str(r[c_code]).replace(".0", "").strip() if pd.notna(r[c_code]) else ""
            if not code or code.upper() in ["NAN", "NONE"]:
                continue
            out.append({
                "School Code": code,
                "Date": _clean_date(r[c_date]),
                "Subj_Short": _normalize_subject_short(r[c_subj]),
                "Total": _num(r[c_tot]) if c_tot else 0,
                "Completed": _num(r[c_comp]) if c_comp else 0,
                "Pending": _num(r[c_pend]) if c_pend else 0,
                "Absent": _num(r[c_abs]) if c_abs else 0,
            })
        return pd.DataFrame(out)
    except Exception:
        return pd.DataFrame()


def _build_master_schedule(raw_df):
    schedule = []
    for d_str in sorted([d for d in raw_df["Date"].unique().tolist() if d]):
        d_grp = raw_df[raw_df["Date"] == d_str]
        for subj_full, subj_short in SUBJECTS:
            if d_grp[f"{subj_short}_ENT"].sum() > 0:
                schedule.append((d_str, subj_full, subj_short))
    return schedule


def _aggregate_unique_schools_avg(raw_df, comp_df=None):
    """
    Guarantees internal consistency on Page 1:
    - Avg Entered = Avg 0-9 + Avg 10-16 + Avg 17-20 (exact match!)
    - Bloom % = (Avg 0-9 / Avg Entered) * 100
    - Avg Pending & Avg Absent are averaged across all conducted test dates for that subject
    - Total Students uses mode() to prevent outlier/doubled roll counts
    """
    sch_rows = []
    has_comp = comp_df is not None and not comp_df.empty

    for code, grp in raw_df.groupby("School Code", sort=False):
        first_r = grp.iloc[0]
        roll_vals = grp["Total Students"][grp["Total Students"] > 0]
        tot_roll = int(roll_vals.mode().iloc[0]) if not roll_vals.empty else 0

        tests_count = grp["Date"].nunique()
        dates_list = sorted([d for d in grp["Date"].unique().tolist() if d])

        s_comp = comp_df[comp_df["School Code"] == code] if has_comp else pd.DataFrame()

        rec = {
            "School Code": code,
            "School Name": first_r["School Name"],
            "Division": first_r["Division"],
            "Mandal": first_r["Mandal"],
            "Total Students": tot_roll,
            "Tests_Conducted": tests_count,
            "Latest_Date": _display_date(dates_list[-1]) if dates_list else "-",
        }

        avg_b_list, avg_r_list, avg_s_list, avg_ent_list, avg_abs_list = [], [], [], [], []

        for _, sshort in SUBJECTS:
            s_grp = grp[grp[f"{sshort}_ENT"] > 0]
            n_t = len(s_grp)
            if n_t > 0:
                ab = int(round(s_grp[f"{sshort}_0_9"].mean()))
                ar = int(round(s_grp[f"{sshort}_10_16"].mean()))
                as_ = int(round(s_grp[f"{sshort}_17_20"].mean()))
                # Exact match: Avg Entered = Avg 0-9 + Avg 10-16 + Avg 17-20
                ae = ab + ar + as_
                bpct = round((ab / ae * 100), 1) if ae > 0 else 0.0
                avg_b_list.append(ab)
                avg_r_list.append(ar)
                avg_s_list.append(as_)
                avg_ent_list.append(ae)
            else:
                ab = ar = as_ = ae = 0
                bpct = 0.0

            # Average Pending & Absent across the conducted test dates in COMP-PENDING-ABSENT
            if not s_comp.empty:
                sc_sub = s_comp[s_comp["Subj_Short"] == sshort]
                if not sc_sub.empty:
                    a_pend = int(round(sc_sub["Pending"].mean()))
                    a_abs = int(round(sc_sub["Absent"].mean()))
                else:
                    a_pend = max(0, tot_roll - ae) if n_t > 0 else tot_roll
                    a_abs = 0
            else:
                a_pend = max(0, tot_roll - ae) if n_t > 0 else tot_roll
                a_abs = 0

            avg_abs_list.append(a_abs)
            rec[f"{sshort}_TESTS"] = n_t
            rec[f"{sshort}_AVG_0_9"] = ab
            rec[f"{sshort}_AVG_10_16"] = ar
            rec[f"{sshort}_AVG_17_20"] = as_
            rec[f"{sshort}_AVG_ENT"] = ae
            rec[f"{sshort}_AVG_PEND"] = a_pend
            rec[f"{sshort}_AVG_ABS"] = a_abs
            rec[f"{sshort}_0_9_pct"] = bpct

        if avg_ent_list:
            ov_b = int(round(sum(avg_b_list) / len(avg_b_list)))
            ov_r = int(round(sum(avg_r_list) / len(avg_r_list)))
            ov_s = int(round(sum(avg_s_list) / len(avg_s_list)))
            ov_e = ov_b + ov_r + ov_s
            rec["Avg_0_9"] = ov_b
            rec["Avg_10_16"] = ov_r
            rec["Avg_17_20"] = ov_s
            rec["Avg_Ent"] = ov_e
            rec["Avg_Abs"] = int(round(sum(avg_abs_list) / len(avg_abs_list))) if avg_abs_list else 0
            rec["Blooming_Pct"] = round((ov_b / ov_e * 100), 1) if ov_e > 0 else 0.0
            rec["Rising_Pct"] = round((ov_r / ov_e * 100), 1) if ov_e > 0 else 0.0
            rec["Shining_Pct"] = round((ov_s / ov_e * 100), 1) if ov_e > 0 else 0.0
        else:
            rec["Avg_0_9"] = rec["Avg_10_16"] = rec["Avg_17_20"] = rec["Avg_Ent"] = rec["Avg_Abs"] = 0
            rec["Blooming_Pct"] = rec["Rising_Pct"] = rec["Shining_Pct"] = 0.0

        sch_rows.append(rec)

    return pd.DataFrame(sch_rows).sort_values(["Division", "Mandal", "School Name"]).reset_index(drop=True)


# ==================== 1. SCHOOL-WISE 2-PAGE REVIEW CARD ====================
class SchoolSlipTestCardPDF(FPDF):
    def __init__(self, report_date_str, master_schedule):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.master_schedule = master_schedule
        self.set_auto_page_break(auto=False)

    def _draw_header_banner(self, row, page_num_label):
        self.set_fill_color(20, 45, 85)
        self.rect(8, 5.5, 281, 14.5, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.2)
        self.set_xy(11, 7.2)
        self.cell(195, 5.2, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 9.2)
        self.cell(80, 5.2, f"MISSION MARCH SSC 2027 | {page_num_label} | DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "", 8.4)
        self.set_text_color(225, 235, 250)
        self.set_xy(11, 13.0)
        self.cell(275, 4.8, "SCHOOL-WISE SLIP TEST ANALYSIS REPORT CARD (AVERAGE PER EXAM BASIS)", ln=1)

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

    def _draw_p2_table_header(self, y_hdr):
        cw = [24, 42, 23, 23, 23, 22, 22, 22, 26, 27, 27]
        ch = [
            "EXAM\nDATE",
            "SUBJECT\nNAME",
            "0-9\n(Bloom)",
            "10-16\n(Rising)",
            "17-20\n(Shining)",
            "Entered",
            "Pending",
            "Absent",
            "Bloom %",
            "Rising %",
            "Shining %",
        ]
        x_t = 8
        h_hdr = 10.0
        self.set_fill_color(10, 95, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.5)
        for w, h in zip(cw, ch):
            self.set_xy(x_t, y_hdr)
            self.cell(w, h_hdr, "", border=1, fill=True)
            lines = h.split("\n")
            sy = y_hdr + (h_hdr - len(lines) * 3.6) / 2
            for li, lt in enumerate(lines):
                self.set_xy(x_t, sy + li * 3.6)
                self.cell(w, 3.6, lt, border=0, align="C")
            x_t += w
        return cw, y_hdr + h_hdr

    def add_school_card(self, row, school_history_df, school_comp_df):
        # ==================== PAGE 1/2 ====================
        self.add_page()
        self._draw_header_banner(row, "PAGE 1/2")

        bl_pct = float(row["Blooming_Pct"])
        kpis = [
            (8, 67, (235, 244, 255), (25, 75, 145), "AVG. APPEARED / EXAM", f"{int(row['Avg_Ent'])}  /  {int(row['Total Students'])}"),
            (79, 67, (255, 236, 236), (185, 25, 25), "AVG. BLOOMING (0-9)", f"{int(row['Avg_0_9'])}  ({bl_pct:.1f}%)"),
            (150, 67, (255, 247, 230), (175, 95, 5), "AVG. RISING (10-16)", f"{int(row['Avg_10_16'])}  ({row['Rising_Pct']:.1f}%)"),
            (221, 68, (235, 250, 240), (15, 115, 50), "AVG. SHINING (17-20)", f"{int(row['Avg_17_20'])}  ({row['Shining_Pct']:.1f}%)"),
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
            self.set_font("Helvetica", "B", 12.0)
            self.cell(w_k, 7, val, align="C")

        self.set_font("Helvetica", "B", 9.5)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 61)
        self.cell(281, 5.5, "1. SUBJECT-WISE AVERAGE PERFORMANCE PER EXAM (WHOLE NUMBERS)", ln=1)

        sw = [54, 18, 24, 24, 24, 24, 24, 22, 24, 43]
        sh = ["SUBJECT NAME", "Tests\nHeld", "Avg 0-9\n(Bloom)", "Avg 10-16\n(Rising)", "Avg 17-20\n(Shine)", "Avg\nEntered", "Avg\nPending", "Avg\nAbsent", "Bloom\n%", "DIAGNOSTIC STATUS"]
        x_l = 8
        y_hdr = 67.5
        self.set_fill_color(10, 95, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.6)
        for w, h in zip(sw, sh):
            self.set_xy(x_l, y_hdr)
            self.cell(w, 10.5, "", border=1, fill=True)
            lines = h.split("\n")
            sy = y_hdr + (10.5 - len(lines) * 3.8) / 2
            for li, lt in enumerate(lines):
                self.set_xy(x_l, sy + li * 3.8)
                self.cell(w, 3.8, lt, border=0, align="C")
            x_l += w

        y_r = y_hdr + 10.5
        rh = 11.4
        tot_roll = int(row["Total Students"])
        subj_risk_list = []

        for subj_full, subj_short in SUBJECTS:
            nt = int(row[f"{subj_short}_TESTS"])
            b1 = int(row[f"{subj_short}_AVG_0_9"])
            b2 = int(row[f"{subj_short}_AVG_10_16"])
            b3 = int(row[f"{subj_short}_AVG_17_20"])
            ent = int(row[f"{subj_short}_AVG_ENT"])
            pend = int(row[f"{subj_short}_AVG_PEND"])
            abs_cnt = int(row[f"{subj_short}_AVG_ABS"])
            bpct = float(row[f"{subj_short}_0_9_pct"])

            if nt > 0:
                subj_risk_list.append((subj_full, bpct, b1))

            if nt == 0:
                bg_row, st_t, fg_st = (248, 249, 250), "Not Conducted", (110, 110, 110)
            elif bpct >= 25.0:
                bg_row, st_t, fg_st = (255, 236, 236), "CRITICAL FOCUS", (185, 25, 25)
            elif bpct >= 10.0:
                bg_row, st_t, fg_st = (255, 249, 232), "REMEDIAL NEEDED", (165, 95, 0)
            else:
                bg_row, st_t, fg_st = (236, 250, 241), "GOOD PERFORMANCE", (15, 115, 50)

            self.set_xy(8, y_r)
            self.set_fill_color(*bg_row)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "B", 8.6)
            self.cell(sw[0], rh, f"  {subj_full}", border=1, align="L", fill=True)
            self.cell(sw[1], rh, str(nt), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25)
            self.cell(sw[2], rh, str(b1), border=1, align="C", fill=True)
            self.set_text_color(175, 95, 5)
            self.cell(sw[3], rh, str(b2), border=1, align="C", fill=True)
            self.set_text_color(15, 115, 50)
            self.cell(sw[4], rh, str(b3), border=1, align="C", fill=True)
            self.set_text_color(20, 25, 35)
            self.cell(sw[5], rh, str(ent), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25 if pend > 0 else 90)
            self.cell(sw[6], rh, str(pend), border=1, align="C", fill=True)
            self.set_text_color(100, 60, 140 if abs_cnt > 0 else 90)
            self.cell(sw[7], rh, str(abs_cnt), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25 if bpct >= 25 else 35)
            self.cell(sw[8], rh, f"{bpct:.1f}%", border=1, align="C", fill=True)
            self.set_text_color(*fg_st)
            self.set_font("Helvetica", "B", 7.6)
            self.cell(sw[9], rh, st_t, border=1, align="C", fill=True)
            y_r += rh

        subj_risk_list.sort(key=lambda x: x[1], reverse=True)
        self.set_fill_color(255, 240, 240)
        self.set_draw_color(195, 45, 45)
        self.rect(8, 163, 138, 30, "FD")
        self.set_xy(11, 165)
        self.set_font("Helvetica", "B", 8.8)
        self.set_text_color(170, 20, 20)
        self.cell(132, 5, "2. WHICH SUBJECTS NEED FOCUS (TOP 3):", ln=1)
        y_f = 171.5
        if subj_risk_list:
            for rk, (sn, bp, ab) in enumerate(subj_risk_list[:3], start=1):
                self.set_xy(12, y_f)
                self.set_font("Helvetica", "B", 8.5)
                self.set_text_color(140, 15, 15)
                self.cell(130, 6, f"{rk}. {sn}:  {bp:.1f}% Blooming  (Avg {ab} students)", ln=1)
                y_f += 6.5

        self.set_fill_color(245, 248, 252)
        self.set_draw_color(140, 160, 190)
        self.rect(151, 163, 138, 30, "FD")
        self.set_xy(154, 165)
        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(20, 45, 85)
        self.cell(132, 5, "3. KEY ACTION POINTS (PHASE II GUIDELINES):", ln=1)
        self.set_font("Helvetica", "", 7.8)
        self.set_text_color(35, 45, 60)
        self.set_xy(154, 171)
        self.multi_cell(
            132, 4.6,
            "- Remedial Session (8:00-9:00 AM): First priority to Blooming Stars (0-9).\n"
            "- Check Page 2 for Date-wise Entered, Pending & Absent Count.\n"
            "- Complete pending LEAP App marks entry within 24 hours."
        )

        self._draw_footer(row)

        # ==================== PAGE 2: DATE-WISE TABLE (INCLUDES PENDING & ABSENT) ====================
        self.add_page()
        self._draw_header_banner(row, "PAGE 2/2")

        self.set_font("Helvetica", "B", 9.2)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 38.5)
        self.cell(281, 5.5, "4. DATE-WISE & SUBJECT-WISE SLIP TEST ANALYSIS (CHRONOLOGICAL ORDER - INCLUDES PENDING & ABSENT)", ln=1)

        cw, y_curr = self._draw_p2_table_header(45.0)

        entry_map = {}
        for _, hr in school_history_df.iterrows():
            d_iso = str(hr["Date"])
            for _, subj_short in SUBJECTS:
                ent = int(hr[f"{subj_short}_ENT"])
                if ent > 0:
                    entry_map[(d_iso, subj_short)] = (
                        int(hr[f"{subj_short}_0_9"]),
                        int(hr[f"{subj_short}_10_16"]),
                        int(hr[f"{subj_short}_17_20"]),
                        ent,
                    )

        comp_map = {}
        if school_comp_df is not None and not school_comp_df.empty:
            for _, cr in school_comp_df.iterrows():
                comp_map[(str(cr["Date"]), str(cr["Subj_Short"]))] = (
                    int(cr["Completed"]),
                    int(cr["Pending"]),
                    int(cr["Absent"]),
                )

        all_keys = set((d_iso, sshort) for d_iso, _, sshort in self.master_schedule) | set(entry_map.keys()) | set(comp_map.keys())
        short_to_full = {s: f for f, s in SUBJECTS}
        sorted_keys = sorted(all_keys, key=lambda x: (x[0], short_to_full.get(x[1], x[1])))

        row_h_p2 = 7.0
        if not sorted_keys:
            self.set_xy(8, y_curr)
            self.set_fill_color(250, 250, 252)
            self.set_text_color(120, 120, 120)
            self.set_font("Helvetica", "I", 8.5)
            self.cell(281, 12, "No slip test schedule or marks found.", border=1, align="C", fill=True)
        else:
            for idx_d, (d_iso, sshort) in enumerate(sorted_keys):
                if y_curr + row_h_p2 > 195:
                    self._draw_footer(row)
                    self.add_page()
                    self._draw_header_banner(row, "PAGE 2 (CONT.)")
                    cw, y_curr = self._draw_p2_table_header(39.0)

                d_disp = _display_date(d_iso)
                sname = short_to_full.get(sshort, sshort)
                vals = entry_map.get((d_iso, sshort))
                c_vals = comp_map.get((d_iso, sshort))

                self.set_xy(8, y_curr)
                if vals is None:
                    c_comp, c_pend, c_abs = c_vals if c_vals else (0, tot_roll, 0)
                    self.set_fill_color(255, 236, 236)
                    self.set_text_color(160, 20, 20)
                    self.set_font("Helvetica", "B", 7.8)
                    self.cell(cw[0], row_h_p2, d_disp, border=1, align="C", fill=True)
                    self.cell(cw[1], row_h_p2, f"  {sname}", border=1, align="L", fill=True)
                    self.cell(cw[2], row_h_p2, "0", border=1, align="C", fill=True)
                    self.cell(cw[3], row_h_p2, "0", border=1, align="C", fill=True)
                    self.cell(cw[4], row_h_p2, "0", border=1, align="C", fill=True)
                    self.cell(cw[5], row_h_p2, str(c_comp), border=1, align="C", fill=True)
                    self.cell(cw[6], row_h_p2, str(c_pend), border=1, align="C", fill=True)
                    self.cell(cw[7], row_h_p2, str(c_abs), border=1, align="C", fill=True)
                    self.cell(cw[8] + cw[9] + cw[10], row_h_p2, "NOT ENTERED (PENDING)", border=1, align="C", fill=True)
                else:
                    b1, b2, b3, ent = vals
                    if c_vals:
                        c_comp, c_pend, c_abs = c_vals
                        ent_disp = c_comp if c_comp > 0 else ent
                    else:
                        ent_disp = ent
                        c_pend = max(0, tot_roll - ent)
                        c_abs = 0

                    bp = round((b1 / ent * 100), 1)
                    rp = round((b2 / ent * 100), 1)
                    sp = round((b3 / ent * 100), 1)

                    bg = (244, 248, 252) if idx_d % 2 == 0 else (255, 255, 255)
                    self.set_fill_color(*bg)
                    self.set_text_color(20, 25, 35)
                    self.set_font("Helvetica", "B", 7.8)
                    self.cell(cw[0], row_h_p2, d_disp, border=1, align="C", fill=True)
                    self.cell(cw[1], row_h_p2, f"  {sname}", border=1, align="L", fill=True)

                    self.set_text_color(185, 25, 25)
                    self.cell(cw[2], row_h_p2, str(b1), border=1, align="C", fill=True)
                    self.set_text_color(175, 95, 5)
                    self.cell(cw[3], row_h_p2, str(b2), border=1, align="C", fill=True)
                    self.set_text_color(15, 115, 50)
                    self.cell(cw[4], row_h_p2, str(b3), border=1, align="C", fill=True)

                    self.set_text_color(20, 25, 35)
                    self.cell(cw[5], row_h_p2, str(ent_disp), border=1, align="C", fill=True)
                    self.set_text_color(185, 25, 25 if c_pend > 0 else 90)
                    self.cell(cw[6], row_h_p2, str(c_pend), border=1, align="C", fill=True)
                    self.set_text_color(100, 60, 140 if c_abs > 0 else 90)
                    self.cell(cw[7], row_h_p2, str(c_abs), border=1, align="C", fill=True)

                    self.set_text_color(185, 25, 25 if bp >= 25 else 35)
                    self.cell(cw[8], row_h_p2, f"{bp:.1f}%", border=1, align="C", fill=True)
                    self.set_text_color(175, 95, 5)
                    self.cell(cw[9], row_h_p2, f"{rp:.1f}%", border=1, align="C", fill=True)
                    self.set_text_color(15, 115, 50)
                    self.cell(cw[10], row_h_p2, f"{sp:.1f}%", border=1, align="C", fill=True)

                y_curr += row_h_p2

        self._draw_footer(row)


# ==================== 2. MANDAL-WISE SLIP TEST ANALYSIS REPORT CARD PDF ====================
class MandalSlipTestCardPDF(FPDF):
    def __init__(self, report_date_str):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.set_auto_page_break(auto=False)

    def add_mandal_card(self, mandal_name, div_name, m_schools_df):
        self.add_page()

        self.set_fill_color(20, 45, 85)
        self.rect(8, 6, 281, 15, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(11, 8)
        self.cell(200, 5.5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 9.5)
        self.cell(75, 5.5, f"MANDAL REVIEW CARD | DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "B", 9)
        self.set_text_color(225, 235, 250)
        self.set_xy(11, 14)
        self.cell(275, 5, f"MANDAL: {mandal_name}   |   DIVISION: {div_name}   |   UNIQUE SCHOOLS: {len(m_schools_df)}   |   TOTAL CLASS X ROLL: {int(m_schools_df['Total Students'].sum())}", ln=1)

        self.set_font("Helvetica", "B", 9.2)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 25)
        self.cell(155, 5.5, "1. MANDAL SUBJECT-WISE AVERAGE (WHOLE NUMBERS)", ln=1)

        sw = [48, 22, 22, 22, 22, 22]
        sh = ["SUBJECT", "Avg\n0-9", "Avg\n10-16", "Avg\n17-20", "Avg\nEnt.", "Bloom\n%"]
        x_s = 8
        self.set_fill_color(10, 95, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.4)
        for w, h in zip(sw, sh):
            self.set_xy(x_s, 31.5)
            self.cell(w, 9.5, "", border=1, fill=True)
            lines = h.split("\n")
            sy = 31.5 + (9.5 - len(lines) * 3.6) / 2
            for li, lt in enumerate(lines):
                self.set_xy(x_s, sy + li * 3.6)
                self.cell(w, 3.6, lt, border=0, align="C")
            x_s += w

        y_s = 41.0
        for subj_full, subj_short in SUBJECTS:
            ab = int(round(m_schools_df[f"{subj_short}_AVG_0_9"].sum()))
            ar = int(round(m_schools_df[f"{subj_short}_AVG_10_16"].sum()))
            as_ = int(round(m_schools_df[f"{subj_short}_AVG_17_20"].sum()))
            ae = ab + ar + as_
            bp = round((ab / ae * 100), 1) if ae > 0 else 0.0

            self.set_xy(8, y_s)
            self.set_fill_color(255, 255, 255)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "B", 8.2)
            self.cell(sw[0], 9.0, f" {subj_full}", border=1, align="L", fill=True)
            self.set_text_color(185, 25, 25)
            self.cell(sw[1], 9.0, str(ab), border=1, align="C", fill=True)
            self.set_text_color(175, 95, 5)
            self.cell(sw[2], 9.0, str(ar), border=1, align="C", fill=True)
            self.set_text_color(15, 115, 50)
            self.cell(sw[3], 9.0, str(as_), border=1, align="C", fill=True)
            self.set_text_color(20, 25, 35)
            self.cell(sw[4], 9.0, str(ae), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25 if bp >= 25 else 35)
            self.cell(sw[5], 9.0, f"{bp:.1f}%", border=1, align="C", fill=True)
            y_s += 9.0

        self.set_font("Helvetica", "B", 9.2)
        self.set_text_color(185, 25, 25)
        self.set_xy(172, 25)
        self.cell(117, 5.5, f"2. FOCUS SCHOOLS IN {mandal_name} (TOP 5)", ln=1)

        mw = [9, 68, 20, 20]
        mh = ["Rk", "SCHOOL NAME", "Bloom %", "Shine %"]
        x_m = 172
        self.set_fill_color(35, 75, 135)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.4)
        for w, h in zip(mw, mh):
            self.set_xy(x_m, 31.5)
            self.cell(w, 9.5, h, border=1, align="C", fill=True)
            x_m += w

        top5 = m_schools_df.sort_values("Blooming_Pct", ascending=False).head(5).reset_index(drop=True)
        y_m = 41.0
        for idx_t, mr in top5.iterrows():
            self.set_xy(172, y_m)
            self.set_fill_color(255, 245, 245 if idx_t < 3 else 255)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "B", 7.8)
            self.cell(mw[0], 11.2, str(idx_t + 1), border=1, align="C", fill=True)
            self.cell(mw[1], 11.2, f" {str(mr['School Name'])[:32]}", border=1, align="L", fill=True)
            self.set_text_color(185, 25, 25)
            self.cell(mw[2], 11.2, f"{mr['Blooming_Pct']:.1f}%", border=1, align="C", fill=True)
            self.set_text_color(15, 115, 50)
            self.cell(mw[3], 11.2, f"{mr['Shining_Pct']:.1f}%", border=1, align="C", fill=True)
            y_m += 11.2

        self.set_font("Helvetica", "B", 9.0)
        self.set_text_color(20, 45, 85)
        self.set_xy(8, 108)
        self.cell(281, 5.5, f"3. ALL SCHOOLS IN {mandal_name} (RANKED BY BLOOMING % HIGH TO LOW)", ln=1)

        lw = [10, 28, 105, 24, 24, 24, 22, 22, 22]
        lh = ["S.No", "UDISE", "SCHOOL NAME", "Roll", "Avg 0-9", "Avg Ent", "Bloom %", "Rise %", "Shine %"]
        x_l = 8
        self.set_fill_color(20, 45, 85)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.2)
        for w, h in zip(lw, lh):
            self.set_xy(x_l, 114)
            self.cell(w, 6.8, h, border=1, align="C", fill=True)
            x_l += w

        y_l = 120.8
        all_m = m_schools_df.sort_values("Blooming_Pct", ascending=False).reset_index(drop=True)
        rh_l = min(6.2, 74.0 / max(len(all_m), 1))
        for idx_a, ar in all_m.iterrows():
            if y_l + rh_l > 196:
                break
            bg = (244, 248, 252) if idx_a % 2 == 0 else (255, 255, 255)
            self.set_xy(8, y_l)
            self.set_fill_color(*bg)
            self.set_text_color(20, 25, 35)
            self.set_font("Helvetica", "", 7.2)
            self.cell(lw[0], rh_l, str(idx_a + 1), border=1, align="C", fill=True)
            self.cell(lw[1], rh_l, str(ar["School Code"]), border=1, align="C", fill=True)
            self.set_font("Helvetica", "B", 7.2)
            self.cell(lw[2], rh_l, f" {str(ar['School Name'])[:48]}", border=1, align="L", fill=True)
            self.set_font("Helvetica", "", 7.2)
            self.cell(lw[3], rh_l, str(int(ar["Total Students"])), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25)
            self.cell(lw[4], rh_l, str(int(ar["Avg_0_9"])), border=1, align="C", fill=True)
            self.set_text_color(20, 25, 35)
            self.cell(lw[5], rh_l, str(int(ar["Avg_Ent"])), border=1, align="C", fill=True)
            self.set_text_color(185, 25, 25)
            self.cell(lw[6], rh_l, f"{ar['Blooming_Pct']:.1f}%", border=1, align="C", fill=True)
            self.set_text_color(175, 95, 5)
            self.cell(lw[7], rh_l, f"{ar['Rising_Pct']:.1f}%", border=1, align="C", fill=True)
            self.set_text_color(15, 115, 50)
            self.cell(lw[8], rh_l, f"{ar['Shining_Pct']:.1f}%", border=1, align="C", fill=True)
            y_l += rh_l

        self.set_draw_color(190, 200, 215)
        self.line(8, 199.5, 289, 199.5)
        self.set_font("Helvetica", "I", 7.8)
        self.set_text_color(90, 100, 115)
        self.set_xy(8, 201)
        self.cell(185, 4.5, f"O/o District Educational Officer, West Godavari, Bhimavaram | Mandal: {mandal_name}", align="L")
        self.cell(96, 4.5, "HM/MEO Review Meeting - Slip Test Analysis", align="R")


# ==================== STREAMLIT UI ====================
def render_slip_test_analysis_tab():
    st.subheader("SLIP TEST ANALYSIS - MISSION MARCH SSC 2027 (AVERAGE PER EXAM BASIS)")

    up_file = st.file_uploader(
        "Upload Slip Test Marks Entry Excel (Sheet 1: Marks + Sheet 2: COMP-PENDING-ABSENT)",
        type=["xlsx", "xls", "csv"],
        key="up_slip_test_mm",
    )

    if up_file is None:
        st.info("Excel file upload cheyandi. Rendava sheet (COMP-PENDING-ABSENT) unte Entered, Pending & Absent counts automatic gaa add avutayi.")
        return

    try:
        raw_df, comp_df = _read_slip_test_excel(up_file)
        if raw_df.empty:
            st.warning("Upload chesina file lo school data kanipinchaledu.")
            return

        if not comp_df.empty:
            st.success(f"Loaded Sheet 1 ({len(raw_df)} rows) + Sheet 2 COMP-PENDING-ABSENT ({len(comp_df)} rows).")

        master_schedule = _build_master_schedule(raw_df)
        sch_df = _aggregate_unique_schools_avg(raw_df, comp_df)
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
        k3.metric("Avg. Blooming %", f"{view_sch_df['Blooming_Pct'].mean():.1f}%")
        k4.metric("Avg. Shining %", f"{view_sch_df['Shining_Pct'].mean():.1f}%")

        st.divider()

        st.markdown("#### 1. Mandal Slip Test Analysis Report Card PDF (Includes Top 5 Focus Schools)")
        mc1, mc2 = st.columns(2)
        with mc1:
            if sel_mandal != "ALL MANDALS":
                m_pdf = MandalSlipTestCardPDF(report_date_str=date_str)
                m_pdf.add_mandal_card(sel_mandal, view_sch_df["Division"].iloc[0], view_sch_df)
                st.download_button(
                    label=f"Download {sel_mandal} Mandal Review Card PDF",
                    data=bytes(m_pdf.output()),
                    file_name=f"Mandal_Slip_Test_Card_{sel_mandal.replace(' ', '_')}_{date_str}.pdf",
                    mime="application/pdf",
                    type="primary",
                )
            else:
                st.info("Single Mandal PDF kosam paina dropdown lo oka Mandal select cheyandi.")

        with mc2:
            if st.button(f"Generate ALL Mandals Review Cards PDF ({view_sch_df['Mandal'].nunique()} Mandals)", key="btn_m_all"):
                m_all_pdf = MandalSlipTestCardPDF(report_date_str=date_str)
                for m_name, m_grp in view_sch_df.groupby("Mandal"):
                    m_all_pdf.add_mandal_card(m_name, m_grp["Division"].iloc[0], m_grp)
                st.download_button(
                    label=f"Download All Mandals Review Cards PDF ({view_sch_df['Mandal'].nunique()} Pages)",
                    data=bytes(m_all_pdf.output()),
                    file_name=f"All_Mandals_Slip_Test_Cards_{date_str}.pdf",
                    mime="application/pdf",
                )

        st.divider()

        st.markdown(f"#### 2. School-wise 2-Page Review Cards ({len(view_sch_df)} Unique Schools)")
        col_a, col_b = st.columns(2)
        with col_a:
            sch_labels = [f"{r['School Code']} - {r['School Name']} ({r['Mandal']})" for _, r in view_sch_df.iterrows()]
            sel_sch = st.selectbox("Select Single School:", sch_labels, key="st_sel_sch")
            if sel_sch:
                sel_code = sel_sch.split(" - ")[0].strip()
                sch_row = view_sch_df[view_sch_df["School Code"] == sel_code].iloc[0]
                sch_hist = raw_df[raw_df["School Code"] == sel_code]
                sch_comp = comp_df[comp_df["School Code"] == sel_code] if not comp_df.empty else pd.DataFrame()

                sc_pdf = SchoolSlipTestCardPDF(report_date_str=date_str, master_schedule=master_schedule)
                sc_pdf.add_school_card(sch_row, sch_hist, sch_comp)
                safe_n = "".join(ch if ch.isalnum() or ch in (" ", "_") else "_" for ch in sch_row["School Name"]).strip().replace(" ", "_")
                st.download_button(
                    label=f"Download {sch_row['School Name'][:26]} Card PDF (2 Pages)",
                    data=bytes(sc_pdf.output()),
                    file_name=f"{sch_row['School Code']}_{safe_n}_Slip_Test_Avg_Card.pdf",
                    mime="application/pdf",
                )

        with col_b:
            st.write(" ")
            st.write(" ")
            if st.button(f"Generate Master Bulk PDF ({len(view_sch_df)} Schools x 2 Pages)", key="btn_st_bulk"):
                bulk_pdf = SchoolSlipTestCardPDF(report_date_str=date_str, master_schedule=master_schedule)
                for _, r in view_sch_df.iterrows():
                    sch_hist = raw_df[raw_df["School Code"] == r["School Code"]]
                    sch_comp = comp_df[comp_df["School Code"] == r["School Code"]] if not comp_df.empty else pd.DataFrame()
                    bulk_pdf.add_school_card(r, sch_hist, sch_comp)
                tag = sel_mandal if sel_mandal != "ALL MANDALS" else sel_div
                st.download_button(
                    label=f"Download Master Slip Test Cards PDF ({len(view_sch_df)*2} Pages)",
                    data=bytes(bulk_pdf.output()),
                    file_name=f"Master_Slip_Test_Avg_Cards_{tag.replace(' ', '_')}_{date_str}.pdf",
                    mime="application/pdf",
                )

    except Exception as e:
        st.error(f"Error processing Slip Test file: {e}")
