import pandas as pd
import streamlit as st
from fpdf import FPDF
from datetime import datetime


def _clean_str(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def _normalize_status(val):
    s = _clean_str(val)
    if not s or s in ["-", "--", "–", "—", "NAN", "NONE", "nan", "None"]:
        return "NOT MARKED"
    return s


def _smart_read_teachers_file(up_file):
    if up_file.name.lower().endswith(".csv"):
        raw = pd.read_csv(up_file, header=None, dtype=str)
        sheets = [("CSV", raw)]
    else:
        try:
            xl = pd.ExcelFile(up_file)
            sheets = [(sn, pd.read_excel(xl, sheet_name=sn, header=None, dtype=str)) for sn in xl.sheet_names]
        except Exception:
            up_file.seek(0)
            try:
                raw = pd.read_excel(up_file, header=None, dtype=str, engine="xlrd")
                sheets = [("Sheet1", raw)]
            except Exception:
                up_file.seek(0)
                tables = pd.read_html(up_file)
                sheets = [("HTML", tables[0].astype(str))]

    best_df = None
    for sn, raw in sheets:
        if raw.empty:
            continue
        hdr_idx = None
        for i in range(min(20, len(raw))):
            row_vals = [str(x).strip().upper() for x in raw.iloc[i].tolist()]
            if any("MANDAL" in v for v in row_vals) and any("SCHOOL" in v or "EMPLOYEE" in v or "EPLOYEE" in v for v in row_vals):
                hdr_idx = i
                break

        if hdr_idx is not None:
            cols = [str(x).strip().upper().replace("\n", " ") for x in raw.iloc[hdr_idx].tolist()]
            df = raw.iloc[hdr_idx + 1:].copy().reset_index(drop=True)
            df.columns = cols
            best_df = df
            break

    if best_df is None and sheets:
        raw = sheets[0][1]
        cols = [str(x).strip().upper().replace("\n", " ") for x in raw.iloc[0].tolist()]
        best_df = raw.iloc[1:].copy().reset_index(drop=True)
        best_df.columns = cols

    return best_df


class TeachersAbstractPDF(FPDF):
    def __init__(self, report_date_str, status_cols):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.status_cols = status_cols
        self.set_auto_page_break(auto=True, margin=12)

    def header(self):
        self.set_fill_color(20, 45, 85)
        self.rect(6, 6, 285, 16, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 12)
        self.set_xy(9, 8)
        self.cell(205, 5.5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 10)
        self.cell(74, 5.5, f"DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "B", 9.5)
        self.set_text_color(225, 235, 250)
        self.set_xy(9, 14.5)
        self.cell(279, 5, "TEACHERS ATTENDANCE - MANDAL WISE NOT ATTENDED ABSTRACT", align="L", ln=1)

        w_sno = 11
        w_mandal = 48
        w_tot = 24
        n_st = len(self.status_cols)
        w_st = int((285 - w_sno - w_mandal - w_tot) / n_st) if n_st > 0 else 0

        self.col_widths = [w_sno, w_mandal] + [w_st] * n_st + [w_tot]
        diff = 285 - sum(self.col_widths)
        self.col_widths[1] += diff

        headers = ["S.No.", "MANDAL NAME"] + [str(c) for c in self.status_cols] + ["TOTAL\nPENDING"]

        y_hdr = 24
        h_hdr = 12.0
        x_curr = 6
        self.set_fill_color(35, 75, 135)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.4)

        for w, h in zip(self.col_widths, headers):
            # Draw uniform outer box
            self.set_xy(x_curr, y_hdr)
            self.cell(w, h_hdr, "", border=1, fill=True)
            # Word-wrap text nicely inside the box
            self.set_xy(x_curr + 0.5, y_hdr + 1.5)
            self.multi_cell(w - 1, 4.2, h, border=0, align="C")
            x_curr += w

        self.set_y(y_hdr + h_hdr)

    def footer(self):
        self.set_y(-9)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(90, 100, 115)
        self.cell(160, 5, "O/o District Educational Officer, West Godavari, Bhimavaram", align="L")
        self.cell(125, 5, f"Page {self.page_no()}", align="R")

    def add_rows(self, abs_df):
        self.add_page()
        row_h = 7.2 if len(abs_df) <= 22 else 6.4

        for idx, (_, r) in enumerate(abs_df.iterrows(), start=1):
            if self.get_y() + row_h > 195:
                self.add_page()

            bg = (244, 247, 252) if idx % 2 == 0 else (255, 255, 255)
            self.set_x(6)
            vals = [(str(idx), "C", (20, 25, 35), "B"), (str(r["Mandal Name"])[:24], "L", (15, 25, 40), "B")]
            for sc in self.status_cols:
                vals.append((str(int(r.get(sc, 0))), "C", (40, 50, 65), ""))
            vals.append((str(int(r["TOTAL PENDING"])), "C", (185, 25, 25), "B"))

            for w, (txt, aln, clr, sty) in zip(self.col_widths, vals):
                self.set_fill_color(*bg)
                self.set_text_color(*clr)
                self.set_font("Helvetica", sty, 8.5)
                self.cell(w, row_h, txt, border=1, align=aln, fill=True)
            self.ln()

        # Grand Total Row
        self.set_x(6)
        self.set_fill_color(20, 45, 85)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 8.8)
        tot_vals = [("", "C"), ("DISTRICT TOTAL", "L")]
        for sc in self.status_cols:
            tot_vals.append((str(int(abs_df[sc].sum())), "C"))
        tot_vals.append((str(int(abs_df["TOTAL PENDING"].sum())), "C"))

        for w, (txt, aln) in zip(self.col_widths, tot_vals):
            self.cell(w, 8.8, txt, border=1, align=aln, fill=True)
        self.ln()


class TeachersListPDF(FPDF):
    def __init__(self, report_date_str, filter_label):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.filter_label = filter_label
        self.set_auto_page_break(auto=True, margin=12)

    def header(self):
        self.set_fill_color(150, 40, 30)
        self.rect(6, 6, 285, 15, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11.5)
        self.set_xy(9, 8)
        self.cell(205, 5.5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 9.5)
        self.cell(74, 5.5, f"DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "B", 9)
        self.set_text_color(255, 235, 235)
        self.set_xy(9, 14)
        self.cell(279, 5, f"LIST OF TEACHERS NOT ATTENDED ({self.filter_label})", align="L", ln=1)

        self.col_widths = [11, 34, 74, 56, 42, 28, 40]
        headers = ["S.No.", "MANDAL NAME", "SCHOOL NAME", "EMPLOYEE NAME", "DESIGNATION", "MOBILE NO.", "ATTENDANCE STATUS"]
        self.set_xy(6, 23)
        self.set_fill_color(45, 55, 75)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.8)
        for w, h in zip(self.col_widths, headers):
            self.cell(w, 8, h, border=1, align="C", fill=True)
        self.ln()

    def footer(self):
        self.set_y(-9)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(90, 100, 115)
        self.cell(160, 5, "O/o District Educational Officer, West Godavari, Bhimavaram", align="L")
        self.cell(125, 5, f"Page {self.page_no()}", align="R")

    def add_rows(self, df):
        self.add_page()
        row_h = 6.5
        self.set_font("Helvetica", "", 7.5)
        self.set_text_color(20, 25, 35)

        for idx, (_, r) in enumerate(df.iterrows(), start=1):
            if self.get_y() + row_h > 195:
                self.add_page()

            bg = (252, 246, 246) if idx % 2 == 0 else (255, 255, 255)
            self.set_x(6)
            vals = [
                (str(idx), "C"),
                (_clean_str(r["Mandal Name"])[:20], "L"),
                (_clean_str(r["School Name"])[:44], "L"),
                (_clean_str(r["Employee Name"])[:34], "L"),
                (_clean_str(r["Employee Designation"])[:26], "L"),
                (_clean_str(r["Mobile Number"])[:15], "C"),
                (_clean_str(r["Attendance Status"])[:24], "C"),
            ]
            for w, (txt, aln) in zip(self.col_widths, vals):
                self.set_fill_color(*bg)
                self.cell(w, row_h, txt, border=1, align=aln, fill=True)
            self.ln()


def render_teachers_not_attended_tab():
    st.subheader("TEACHERS NOT ATTENDED - ABSTRACT & DETAILED LIST")

    up_file = st.file_uploader(
        "Upload List of Teachers Not Attended Excel / CSV file",
        type=["xlsx", "xls", "csv"],
        key="up_teachers_not_att",
    )

    if up_file is None:
        st.info("Excel (.xlsx/.xls) leda CSV file upload cheyandi. Automatic gaa Mandal-wise Abstract & Detailed List PDFs generate avutayi.")
        return

    try:
        df = _smart_read_teachers_file(up_file)

        col_map = {}
        for c in df.columns:
            cu = str(c).strip().upper()
            if "MANDAL" in cu and "Mandal Name" not in col_map.values():
                col_map[c] = "Mandal Name"
            elif "SCHOOL" in cu and "School Name" not in col_map.values():
                col_map[c] = "School Name"
            elif ("EPLOYEE NAME" in cu or "EMPLOYEE NAME" in cu or "TEACHER NAME" in cu) and "Employee Name" not in col_map.values():
                col_map[c] = "Employee Name"
            elif ("DESIGNATION" in cu or "DESIG" in cu) and "Employee Designation" not in col_map.values():
                col_map[c] = "Employee Designation"
            elif ("MOBILE" in cu or "PHONE" in cu) and "Mobile Number" not in col_map.values():
                col_map[c] = "Mobile Number"
            elif ("STATUS" in cu or "ATTENDANCE" in cu) and "Attendance Status" not in col_map.values():
                col_map[c] = "Attendance Status"

        df = df.rename(columns=col_map)
        expected = ["Mandal Name", "School Name", "Employee Name", "Employee Designation", "Mobile Number", "Attendance Status"]
        for col in expected:
            if col not in df.columns:
                df[col] = ""

        df["Mandal Name"] = df["Mandal Name"].apply(_clean_str)
        df["Employee Name"] = df["Employee Name"].apply(_clean_str)
        # Convert "-" or blank to "NOT MARKED"
        df["Attendance Status"] = df["Attendance Status"].apply(_normalize_status)

        # Skip empty rows, totals, and numeric index rows like "2"
        df = df[
            (df["Mandal Name"] != "")
            & (~df["Mandal Name"].str.upper().isin(["TOTAL", "GRAND TOTAL", "MANDAL NAME", "NAN", "NONE"]))
            & (~df["Mandal Name"].str.fullmatch(r"\d+"))
            & (~df["Attendance Status"].str.fullmatch(r"\d+"))
        ].copy()

        if df.empty:
            st.warning(f"Data rows kanipinchaledu. Detected columns: {list(df.columns)}")
            return

        c1, c2, c3 = st.columns(3)
        with c1:
            mandals = ["ALL MANDALS"] + sorted(df["Mandal Name"].unique().tolist())
            sel_mandal = st.selectbox("Filter by Mandal:", mandals, key="tna_mandal")
        with c2:
            statuses = ["ALL STATUS"] + sorted(df["Attendance Status"].unique().tolist())
            sel_status = st.selectbox("Filter by Attendance Status:", statuses, key="tna_status")
        with c3:
            rep_date = st.date_input("Report Date:", value=datetime.today(), key="tna_date")

        view_df = df.copy()
        if sel_mandal != "ALL MANDALS":
            view_df = view_df[view_df["Mandal Name"] == sel_mandal]
        if sel_status != "ALL STATUS":
            view_df = view_df[view_df["Attendance Status"] == sel_status]

        view_df = view_df.sort_values(["Mandal Name", "School Name", "Employee Name"]).reset_index(drop=True)
        view_df.insert(0, "S.No.", range(1, len(view_df) + 1))

        # Build Mandal-wise Pending Abstract (Pivot)
        pivot_df = pd.crosstab(df["Mandal Name"], df["Attendance Status"]).reset_index()
        status_cols = [c for c in pivot_df.columns if c != "Mandal Name"]
        # Put "NOT MARKED" as the first status column for easy review
        if "NOT MARKED" in status_cols:
            status_cols.remove("NOT MARKED")
            status_cols = ["NOT MARKED"] + status_cols

        pivot_df["TOTAL PENDING"] = pivot_df[status_cols].sum(axis=1)
        pivot_df = pivot_df.sort_values("TOTAL PENDING", ascending=False).reset_index(drop=True)
        pivot_df.insert(0, "S.No.", range(1, len(pivot_df) + 1))

        k1, k2, k3 = st.columns(3)
        k1.metric("Total Not Attended Teachers", f"{len(df)}")
        k2.metric("Not Marked Attendance", f"{int((df['Attendance Status'] == 'NOT MARKED').sum())}")
        k3.metric("Mandals Affected", f"{df['Mandal Name'].nunique()}")

        date_str = rep_date.strftime("%d-%m-%Y")

        st.markdown("#### 1. Mandal-wise Pending Abstract")
        st.dataframe(pivot_df[["S.No.", "Mandal Name"] + status_cols + ["TOTAL PENDING"]], use_container_width=True, hide_index=True)

        abs_pdf = TeachersAbstractPDF(report_date_str=date_str, status_cols=status_cols)
        abs_pdf.add_rows(pivot_df)
        st.download_button(
            label="Download Pending Abstract PDF (Mandal-wise)",
            data=bytes(abs_pdf.output()),
            file_name=f"WG_Teachers_Not_Attended_Abstract_{date_str}.pdf",
            mime="application/pdf",
        )

        st.markdown("#### 2. Detailed List of Not Attended Teachers")
        st.dataframe(
            view_df[["S.No.", "Mandal Name", "School Name", "Employee Name", "Employee Designation", "Mobile Number", "Attendance Status"]],
            use_container_width=True,
            hide_index=True,
        )

        filter_lbl = f"{sel_mandal} | {sel_status}"
        list_pdf = TeachersListPDF(report_date_str=date_str, filter_label=filter_lbl)
        list_pdf.add_rows(view_df)
        st.download_button(
            label=f"Download Teachers Not Attended List PDF ({len(view_df)} Teachers)",
            data=bytes(list_pdf.output()),
            file_name=f"WG_Teachers_Not_Attended_List_{sel_mandal.replace(' ', '_')}_{date_str}.pdf",
            mime="application/pdf",
        )

    except Exception as e:
        st.error(f"Error processing file: {e}")
