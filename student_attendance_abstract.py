import pandas as pd
import streamlit as st
from fpdf import FPDF
from datetime import datetime


def _num(val, is_float=False):
    if pd.isna(val) or str(val).strip() in ["", "-", "NA", "nan", "None"]:
        return 0.0 if is_float else 0
    try:
        s = str(val).replace("%", "").replace(",", "").strip()
        v = float(s)
        return round(v, 2) if is_float else int(round(v))
    except Exception:
        return 0.0 if is_float else 0


def _read_attendance_abstract(up_file):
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
                tables = pd.read_html(up_file)
                raw = tables[0].astype(str)

    hdr_idx = None
    for i in range(min(20, len(raw))):
        row_vals = [str(x).strip().upper() for x in raw.iloc[i].tolist()]
        if any("MANDAL NAME" in v or v == "MANDAL" for v in row_vals):
            hdr_idx = i
            break

    if hdr_idx is None:
        raise ValueError("Excel lo 'Mandal Name' heading kanipinchaledu.")

    data = raw.iloc[hdr_idx + 1:].copy().reset_index(drop=True)
    skip_words = {"TOTAL", "GRAND TOTAL", "NAN", "NONE", "DATE", "MANDAL NAME", "MANAGEMENT", "DISTRICT", "STATE", "CATEGORY", "SCHOOL"}

    rows = []
    for _, r in data.iterrows():
        mandal = str(r.iloc[1]).strip() if len(r) > 1 and pd.notna(r.iloc[1]) else ""
        if not mandal or mandal.upper() in skip_words:
            continue

        tot_sch = _num(r.iloc[2]) if len(r) > 2 else 0
        loc_hol = _num(r.iloc[3]) if len(r) > 3 else 0
        tot_stu = _num(r.iloc[4]) if len(r) > 4 else 0

        if tot_sch == 0 and tot_stu == 0:
            continue

        sch_mrk = _num(r.iloc[5]) if len(r) > 5 else 0
        sch_mrk_pct = _num(r.iloc[6], True) if len(r) > 6 else 0.0
        stu_cap = _num(r.iloc[7]) if len(r) > 7 else 0
        stu_cap_pct = _num(r.iloc[8], True) if len(r) > 8 else 0.0
        stu_pre = _num(r.iloc[9]) if len(r) > 9 else 0
        stu_pre_pct = _num(r.iloc[10], True) if len(r) > 10 else 0.0
        stu_abs = _num(r.iloc[11]) if len(r) > 11 else 0

        sch_pend = max(0, tot_sch - loc_hol - sch_mrk)
        sch_pend_pct = round((sch_pend / (tot_sch - loc_hol) * 100), 2) if (tot_sch - loc_hol) > 0 else 0.0
        stu_pend = max(0, tot_stu - stu_cap)
        stu_pend_pct = round((stu_pend / tot_stu * 100), 2) if tot_stu > 0 else 0.0

        rows.append({
            "Mandal Name": mandal,
            "Total Schools": tot_sch,
            "Local Holiday": loc_hol,
            "Schools Marked": sch_mrk,
            "% Schools Marked": sch_mrk_pct,
            "Pending Schools": sch_pend,
            "% Pending Schools": sch_pend_pct,
            "Total Students": tot_stu,
            "Students Captured": stu_cap,
            "% Captured": stu_cap_pct,
            "Pending Students": stu_pend,
            "% Pending Students": stu_pend_pct,
            "Present": stu_pre,
            "% Present": stu_pre_pct,
            "Absent": stu_abs,
        })

    return pd.DataFrame(rows)


class AttendanceAbstractPDF(FPDF):
    def __init__(self, report_date_str, title_suffix="ALL MANDALS"):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.title_suffix = title_suffix
        self.set_auto_page_break(auto=True, margin=10)

    def header(self):
        self.set_fill_color(10, 95, 95)
        self.rect(6, 6, 285, 16, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 12.5)
        self.set_xy(9, 8)
        self.cell(205, 6, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 10.5)
        self.cell(74, 6, f"DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "B", 9.5)
        self.set_text_color(230, 250, 250)
        self.set_xy(9, 14.5)
        self.cell(279, 5.5, f"STUDENT ATTENDANCE - MANDAL WISE PENDING ABSTRACT ({self.title_suffix})", align="L", ln=1)

        self.col_widths = [11, 41, 17, 13, 18, 16, 19, 16, 21, 21, 16, 21, 17, 20, 18]
        self.headers = [
            ("S.No", ""),
            ("Mandal Name", ""),
            ("Total", "Sch"),
            ("Loc.", "Hol"),
            ("Sch", "Marked"),
            ("Marked", "%"),
            ("Pending", "Schools"),
            ("Pend", "%"),
            ("Total", "Students"),
            ("Students", "Captured"),
            ("Cap.", "%"),
            ("Pending", "Students"),
            ("Pend", "%"),
            ("Present", ""),
            ("Absent", ""),
        ]

        y_hdr = 24
        h_hdr = 11.0
        x_curr = 6
        self.set_fill_color(15, 75, 80)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.0)

        for w, (line1, line2) in zip(self.col_widths, self.headers):
            self.set_xy(x_curr, y_hdr)
            self.cell(w, h_hdr, "", border=1, fill=True)
            if line2:
                self.set_xy(x_curr, y_hdr + 1.2)
                self.cell(w, 4.3, line1, border=0, align="C")
                self.set_xy(x_curr, y_hdr + 5.5)
                self.cell(w, 4.3, line2, border=0, align="C")
            else:
                self.set_xy(x_curr, y_hdr + 3.2)
                self.cell(w, 4.6, line1, border=0, align="C")
            x_curr += w

        self.set_y(y_hdr + h_hdr)

    def footer(self):
        self.set_y(-9)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(90, 100, 115)
        self.cell(160, 5, "O/o District Educational Officer, West Godavari, Bhimavaram", align="L")
        self.cell(125, 5, f"Page {self.page_no()}", align="R")

    def add_abstract_table(self, df):
        self.add_page()
        row_h = 7.4 if len(df) <= 22 else 6.6

        for idx, (_, r) in enumerate(df.iterrows(), start=1):
            if self.get_y() + row_h > 195:
                self.add_page()

            bg = (242, 249, 249) if idx % 2 == 0 else (255, 255, 255)
            self.set_x(6)
            vals = [
                (str(idx), "C", (20, 25, 35), "B"),
                (str(r["Mandal Name"])[:22], "L", (15, 25, 40), "B"),
                (f"{r['Total Schools']}", "R", (20, 25, 35), ""),
                (f"{r['Local Holiday']}", "C", (80, 80, 80), ""),
                (f"{r['Schools Marked']}", "R", (15, 110, 50), "B"),
                (f"{r['% Schools Marked']:.1f}%", "R", (15, 110, 50), ""),
                (f"{r['Pending Schools']}", "R", (185, 25, 25), "B"),
                (f"{r['% Pending Schools']:.1f}%", "R", (185, 25, 25), "B"),
                (f"{r['Total Students']}", "R", (20, 25, 35), ""),
                (f"{r['Students Captured']}", "R", (15, 110, 50), ""),
                (f"{r['% Captured']:.1f}%", "R", (15, 110, 50), ""),
                (f"{r['Pending Students']}", "R", (185, 25, 25), "B"),
                (f"{r['% Pending Students']:.1f}%", "R", (185, 25, 25), "B"),
                (f"{r['Present']}", "R", (20, 25, 35), ""),
                (f"{r['Absent']}", "R", (90, 90, 90), ""),
            ]
            for w, (txt, aln, clr, sty) in zip(self.col_widths, vals):
                self.set_fill_color(*bg)
                self.set_text_color(*clr)
                self.set_font("Helvetica", sty, 8.5)
                self.cell(w, row_h, txt, border=1, align=aln, fill=True)
            self.ln()

        tot_sch = int(df["Total Schools"].sum())
        tot_hol = int(df["Local Holiday"].sum())
        tot_mrk = int(df["Schools Marked"].sum())
        tot_pend_sch = int(df["Pending Schools"].sum())
        denom_sch = max(1, tot_sch - tot_hol)
        tot_mrk_pct = round(tot_mrk / denom_sch * 100, 1)
        tot_pend_sch_pct = round(tot_pend_sch / denom_sch * 100, 1)

        tot_stu = int(df["Total Students"].sum())
        tot_cap = int(df["Students Captured"].sum())
        tot_pend_stu = int(df["Pending Students"].sum())
        denom_stu = max(1, tot_stu)
        tot_cap_pct = round(tot_cap / denom_stu * 100, 1)
        tot_pend_stu_pct = round(tot_pend_stu / denom_stu * 100, 1)

        tot_pre = int(df["Present"].sum())
        tot_abs = int(df["Absent"].sum())

        self.set_x(6)
        self.set_fill_color(10, 95, 95)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.8)
        tot_vals = [
            ("", "C"),
            ("DISTRICT TOTAL", "L"),
            (f"{tot_sch}", "R"),
            (f"{tot_hol}", "C"),
            (f"{tot_mrk}", "R"),
            (f"{tot_mrk_pct:.1f}%", "R"),
            (f"{tot_pend_sch}", "R"),
            (f"{tot_pend_sch_pct:.1f}%", "R"),
            (f"{tot_stu}", "R"),
            (f"{tot_cap}", "R"),
            (f"{tot_cap_pct:.1f}%", "R"),
            (f"{tot_pend_stu}", "R"),
            (f"{tot_pend_stu_pct:.1f}%", "R"),
            (f"{tot_pre}", "R"),
            (f"{tot_abs}", "R"),
        ]
        for w, (txt, aln) in zip(self.col_widths, tot_vals):
            self.cell(w, 8.8, txt, border=1, align=aln, fill=True)
        self.ln()


def render_student_attendance_abstract_tab():
    st.subheader("STUDENT ATTENDANCE - ABSTRACT (Mandal-wise Pending Report)")

    up_file = st.file_uploader(
        "Upload Student Attendance Report Excel / CSV file",
        type=["xlsx", "xls", "csv"],
        key="up_att_abstract",
    )

    if up_file is None:
        st.info("Mandal-wise Student Attendance Abstract Excel (.xlsx/.xls) leda CSV file upload cheyandi.")
        return

    try:
        df = _read_attendance_abstract(up_file)
        if df.empty:
            st.warning("Upload chesina file lo mandal data kanipinchaledu.")
            return

        c1, c2 = st.columns(2)
        with c1:
            sort_opt = st.selectbox(
                "Sort Mandals By:",
                ["Pending Schools (High to Low)", "Pending Students (High to Low)", "Mandal Name (A to Z)"],
                key="att_abs_sort",
            )
        with c2:
            rep_date = st.date_input("Report Date:", value=datetime.today(), key="att_abs_date")

        if sort_opt == "Pending Schools (High to Low)":
            view_df = df.sort_values("Pending Schools", ascending=False).reset_index(drop=True)
        elif sort_opt == "Pending Students (High to Low)":
            view_df = df.sort_values("Pending Students", ascending=False).reset_index(drop=True)
        else:
            view_df = df.sort_values("Mandal Name", ascending=True).reset_index(drop=True)

        view_df.insert(0, "S.No.", range(1, len(view_df) + 1))

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total Schools", f"{int(view_df['Total Schools'].sum())}")
        k2.metric("Pending Schools", f"{int(view_df['Pending Schools'].sum())}")
        k3.metric("Total Students", f"{int(view_df['Total Students'].sum())}")
        k4.metric("Pending Students", f"{int(view_df['Pending Students'].sum())}")

        st.dataframe(view_df, use_container_width=True, hide_index=True)

        date_str = rep_date.strftime("%d-%m-%Y")
        pdf = AttendanceAbstractPDF(report_date_str=date_str, title_suffix=sort_opt.upper())
        pdf.add_abstract_table(view_df)
        pdf_bytes = bytes(pdf.output())

        st.download_button(
            label="Download Mandal-wise Pending Abstract PDF",
            data=pdf_bytes,
            file_name=f"WG_Student_Attendance_Pending_Abstract_{date_str}.pdf",
            mime="application/pdf",
        )

    except Exception as e:
        st.error(f"Error reading file: {e}")
