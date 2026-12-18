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


def _read_teacher_attendance_abstract(up_file):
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
    skip_words = {"TOTAL", "GRAND TOTAL", "NAN", "NONE", "DATE", "MANDAL NAME", "MANAGEMENT", "DISTRICT", "STATE"}

    rows = []
    for _, r in data.iterrows():
        c0 = str(r.iloc[0]).strip() if len(r) > 0 and pd.notna(r.iloc[0]) else ""
        mandal = str(r.iloc[1]).strip() if len(r) > 1 and pd.notna(r.iloc[1]) else ""

        # Skip column numbering row (1, 2, 3...) and blank/total rows
        if not mandal or mandal.upper() in skip_words or (c0 == "1" and mandal == "2"):
            continue
        if mandal.isdigit():
            continue

        vals = [_num(r.iloc[j], is_float=(j in [9, 20])) if len(r) > j else (0.0 if j in [9, 20] else 0) for j in range(2, 21)]
        tot_staff = vals[2]
        if tot_staff == 0 and vals[0] == 0 and vals[1] == 0:
            continue

        rows.append({
            "Mandal Name": mandal,
            "Total Teaching Staff": vals[0],
            "Total Non Teaching Staff": vals[1],
            "Total Staff": vals[2],
            "Local Holiday Staff": vals[3],
            "Teaching Attended": vals[4],
            "Non Teaching Attended": vals[5],
            "Total Attended": vals[6],
            "% Attended": vals[7],
            "Leaves Applied": vals[8],
            "Half Day Applied": vals[9],
            "Half Day Not Marked": vals[10],
            "Deputation Applied": vals[11],
            "Deputation Not Marked": vals[12],
            "Special Duty Applied": vals[13],
            "Special Duty Not Marked": vals[14],
            "Absent (Excl. HD/Dep/SD)": vals[15],
            "Afternoon Session": vals[16],
            "Total Absent": vals[17],
            "% Absent": vals[18],
        })

    return pd.DataFrame(rows)


class TeacherAttendanceAbstractPDF(FPDF):
    def __init__(self, report_date_str, title_suffix="ALL MANDALS"):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.title_suffix = title_suffix
        self.set_auto_page_break(auto=True, margin=10)

    def header(self):
        self.set_fill_color(20, 45, 85)
        self.rect(5, 5, 287, 15, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(8, 7)
        self.cell(205, 5.5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 9.5)
        self.cell(76, 5.5, f"DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "B", 8.5)
        self.set_text_color(225, 235, 250)
        self.set_xy(8, 13)
        self.cell(281, 5, f"TEACHER ATTENDANCE ABSTRACT - MANDAL WISE REPORT ({self.title_suffix})", align="L", ln=1)

        # Total width = 287mm (21 columns fitting A4 Landscape from x=5 to x=292)
        self.col_widths = [8, 28, 12, 12, 12, 11, 12, 12, 12, 12, 12, 12, 14, 12, 14, 12, 14, 15, 13, 13, 12]
        diff = 287 - sum(self.col_widths)
        self.col_widths[1] += diff

        self.headers = [
            "S.No",
            "Mandal\nName",
            "Total\nTeach.\nStaff",
            "Total\nNon-\nTeach.",
            "Total\nStaff",
            "Local\nHol.\nStaff",
            "Teach.\nStaff\nAtt.",
            "Non-\nTeach.\nAtt.",
            "No. of\nStaff\nAtt.",
            "% of\nStaff\nAtt.",
            "Leaves\nAppl.",
            "Half\nDay\nAppl.",
            "Half Day\nNot\nMarked",
            "Dep.\nAppl.",
            "Dep.\nNot\nMarked",
            "Spl.\nDuty\nAppl.",
            "Spl.Duty\nNot\nMarked",
            "Absent\n(Excl.\nHD/Dep/SD)",
            "After-\nnoon\nSess.",
            "Total\nNo. of\nAbsent",
            "% of\nStaff\nAbs.",
        ]

        y_hdr = 22
        h_hdr = 16.0
        x_curr = 5
        self.set_fill_color(35, 75, 135)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 6.2)

        for w, h in zip(self.col_widths, self.headers):
            self.set_xy(x_curr, y_hdr)
            self.cell(w, h_hdr, "", border=1, fill=True)
            lines = h.split("\n")
            line_h = 3.5
            start_y = y_hdr + (h_hdr - len(lines) * line_h) / 2
            for li, ltxt in enumerate(lines):
                self.set_xy(x_curr, start_y + li * line_h)
                self.cell(w, line_h, ltxt, border=0, align="C")
            x_curr += w

        self.set_y(y_hdr + h_hdr)

    def footer(self):
        self.set_y(-9)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(90, 100, 115)
        self.cell(160, 5, "O/o District Educational Officer, West Godavari, Bhimavaram", align="L")
        self.cell(127, 5, f"Page {self.page_no()}", align="R")

    def add_abstract_table(self, df):
        self.add_page()
        row_h = 7.0 if len(df) <= 22 else 6.2

        for idx, (_, r) in enumerate(df.iterrows(), start=1):
            if self.get_y() + row_h > 195:
                self.add_page()

            bg = (244, 248, 252) if idx % 2 == 0 else (255, 255, 255)
            self.set_x(5)

            vals = [
                (str(idx), "C", (20, 25, 35), "B"),
                (str(r["Mandal Name"])[:16], "L", (15, 25, 40), "B"),
                (f"{r['Total Teaching Staff']}", "R", (20, 25, 35), ""),
                (f"{r['Total Non Teaching Staff']}", "R", (20, 25, 35), ""),
                (f"{r['Total Staff']}", "R", (20, 25, 35), "B"),
                (f"{r['Local Holiday Staff']}", "C", (80, 80, 80), ""),
                (f"{r['Teaching Attended']}", "R", (15, 110, 50), ""),
                (f"{r['Non Teaching Attended']}", "R", (15, 110, 50), ""),
                (f"{r['Total Attended']}", "R", (15, 110, 50), "B"),
                (f"{r['% Attended']:.2f}", "R", (15, 110, 50), "B"),
                (f"{r['Leaves Applied']}", "C", (40, 50, 65), ""),
                (f"{r['Half Day Applied']}", "C", (40, 50, 65), ""),
                (f"{r['Half Day Not Marked']}", "C", (180, 90, 0), "B"),
                (f"{r['Deputation Applied']}", "C", (40, 50, 65), ""),
                (f"{r['Deputation Not Marked']}", "C", (180, 90, 0), ""),
                (f"{r['Special Duty Applied']}", "C", (40, 50, 65), ""),
                (f"{r['Special Duty Not Marked']}", "C", (180, 90, 0), ""),
                (f"{r['Absent (Excl. HD/Dep/SD)']}", "C", (185, 25, 25), "B"),
                (f"{r['Afternoon Session']}", "C", (40, 50, 65), ""),
                (f"{r['Total Absent']}", "R", (185, 25, 25), "B"),
                (f"{r['% Absent']:.2f}", "R", (185, 25, 25), "B"),
            ]
            for w, (txt, aln, clr, sty) in zip(self.col_widths, vals):
                self.set_fill_color(*bg)
                self.set_text_color(*clr)
                self.set_font("Helvetica", sty, 7.2)
                self.cell(w, row_h, txt, border=1, align=aln, fill=True)
            self.ln()

        # Grand Total Row
        tot_staff = int(df["Total Staff"].sum())
        tot_att = int(df["Total Attended"].sum())
        tot_abs = int(df["Total Absent"].sum())
        pct_att = round((tot_att / tot_staff * 100), 2) if tot_staff > 0 else 0.0
        pct_abs = round((tot_abs / tot_staff * 100), 2) if tot_staff > 0 else 0.0

        self.set_x(5)
        self.set_fill_color(20, 45, 85)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.3)
        tot_vals = [
            ("", "C"),
            ("TOTAL", "L"),
            (f"{int(df['Total Teaching Staff'].sum())}", "R"),
            (f"{int(df['Total Non Teaching Staff'].sum())}", "R"),
            (f"{tot_staff}", "R"),
            (f"{int(df['Local Holiday Staff'].sum())}", "C"),
            (f"{int(df['Teaching Attended'].sum())}", "R"),
            (f"{int(df['Non Teaching Attended'].sum())}", "R"),
            (f"{tot_att}", "R"),
            (f"{pct_att:.2f}", "R"),
            (f"{int(df['Leaves Applied'].sum())}", "C"),
            (f"{int(df['Half Day Applied'].sum())}", "C"),
            (f"{int(df['Half Day Not Marked'].sum())}", "C"),
            (f"{int(df['Deputation Applied'].sum())}", "C"),
            (f"{int(df['Deputation Not Marked'].sum())}", "C"),
            (f"{int(df['Special Duty Applied'].sum())}", "C"),
            (f"{int(df['Special Duty Not Marked'].sum())}", "C"),
            (f"{int(df['Absent (Excl. HD/Dep/SD)'].sum())}", "C"),
            (f"{int(df['Afternoon Session'].sum())}", "C"),
            (f"{tot_abs}", "R"),
            (f"{pct_abs:.2f}", "R"),
        ]
        for w, (txt, aln) in zip(self.col_widths, tot_vals):
            self.cell(w, 8.2, txt, border=1, align=aln, fill=True)
        self.ln()


def render_teacher_attendance_abstract_tab():
    st.subheader("TEACHER ATTENDANCE ABSTRACT (Mandal-wise Report)")

    up_file = st.file_uploader(
        "Upload Teacher Attendance Abstract Excel / CSV file",
        type=["xlsx", "xls", "csv"],
        key="up_teacher_att_abs",
    )

    if up_file is None:
        st.info("Mandal-wise Teacher Attendance Abstract Excel (.xlsx/.xls) leda CSV file upload cheyandi.")
        return

    try:
        df = _read_teacher_attendance_abstract(up_file)
        if df.empty:
            st.warning("Upload chesina file lo mandal data kanipinchaledu.")
            return

        c1, c2 = st.columns(2)
        with c1:
            sort_opt = st.selectbox(
                "Sort Mandals By:",
                ["% of Staff Absent (High to Low)", "Total Absent (High to Low)", "% of Staff Attended (High to Low)", "Mandal Name (A to Z)"],
                key="taa_sort",
            )
        with c2:
            rep_date = st.date_input("Report Date:", value=datetime.today(), key="taa_date")

        if sort_opt == "% of Staff Absent (High to Low)":
            view_df = df.sort_values("% Absent", ascending=False).reset_index(drop=True)
        elif sort_opt == "Total Absent (High to Low)":
            view_df = df.sort_values("Total Absent", ascending=False).reset_index(drop=True)
        elif sort_opt == "% of Staff Attended (High to Low)":
            view_df = df.sort_values("% Attended", ascending=False).reset_index(drop=True)
        else:
            view_df = df.sort_values("Mandal Name", ascending=True).reset_index(drop=True)

        view_df.insert(0, "S.No.", range(1, len(view_df) + 1))

        k1, k2, k3, k4 = st.columns(4)
        tot_staff = int(view_df["Total Staff"].sum())
        tot_att = int(view_df["Total Attended"].sum())
        tot_abs = int(view_df["Total Absent"].sum())
        k1.metric("Total Staff", f"{tot_staff}")
        k2.metric("Staff Attended", f"{tot_att} ({(tot_att/tot_staff*100 if tot_staff else 0):.2f}%)")
        k3.metric("Total Absent", f"{tot_abs} ({(tot_abs/tot_staff*100 if tot_staff else 0):.2f}%)")
        k4.metric("Half Day Not Marked", f"{int(view_df['Half Day Not Marked'].sum())}")

        st.dataframe(view_df, use_container_width=True, hide_index=True)

        date_str = rep_date.strftime("%d-%m-%Y")
        pdf = TeacherAttendanceAbstractPDF(report_date_str=date_str, title_suffix=sort_opt.upper())
        pdf.add_abstract_table(view_df)

        st.download_button(
            label="Download Teacher Attendance Abstract PDF (All 21 Columns)",
            data=bytes(pdf.output()),
            file_name=f"WG_Teacher_Attendance_Abstract_{date_str}.pdf",
            mime="application/pdf",
        )

    except Exception as e:
        st.error(f"Error reading file: {e}")
