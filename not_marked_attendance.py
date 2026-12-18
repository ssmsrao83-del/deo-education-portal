import io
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


class NotMarkedAttendancePDF(FPDF):
    def __init__(self, report_date_str, filter_label):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.report_date_str = report_date_str
        self.filter_label = filter_label
        self.set_auto_page_break(auto=True, margin=12)

    def header(self):
        self.set_fill_color(20, 45, 85)
        self.rect(8, 6, 281, 14, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11)
        self.set_xy(10, 7.5)
        self.cell(200, 5, "SCHOOL EDUCATION DEPARTMENT :: WEST GODAVARI DISTRICT", ln=0)
        self.set_font("Helvetica", "B", 9.5)
        self.cell(77, 5, f"DATE: {self.report_date_str}", align="R", ln=1)

        self.set_font("Helvetica", "", 8.5)
        self.set_text_color(225, 235, 250)
        self.set_xy(10, 13.5)
        self.cell(277, 5, f"NOT MARKED ATTENDANCE - SCHOOLS LIST ({self.filter_label})", align="L", ln=1)

        # Table Column Headers
        self.col_widths = [10, 32, 23, 62, 32, 22, 35, 35, 30]
        self.headers = [
            "S.No.",
            "MANDAL_NAME",
            "SCHOOL_CODE",
            "SCHOOL_NAME",
            "SCH_CAT_NAME",
            "OFF_CAT",
            "SCH_MGT_NAME",
            "GOVT_MGMT",
            "LOCAL HOLIDAY",
        ]
        self.set_xy(8, 22)
        self.set_fill_color(35, 75, 135)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 7.2)
        for w, h in zip(self.col_widths, self.headers):
            self.cell(w, 7, h, border=1, align="C", fill=True)
        self.ln()

    def footer(self):
        self.set_y(-10)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(90, 100, 115)
        self.cell(140, 5, "O/o District Educational Officer, West Godavari, Bhimavaram", align="L")
        self.cell(141, 5, f"Page {self.page_no()}", align="R")

    def add_rows(self, df):
        self.add_page()
        self.set_font("Helvetica", "", 7)
        self.set_text_color(20, 25, 35)
        row_h = 6.2

        for idx, (_, r) in enumerate(df.iterrows(), start=1):
            if self.get_y() + row_h > 196:
                self.add_page()

            if idx % 2 == 0:
                self.set_fill_color(245, 248, 252)
            else:
                self.set_fill_color(255, 255, 255)

            self.set_x(8)
            vals = [
                (str(idx), "C"),
                (_clean_str(r.get("MANDAL_NAME", ""))[:20], "L"),
                (_clean_str(r.get("SCHOOL_CODE", ""))[:13], "C"),
                (_clean_str(r.get("SCHOOL_NAME", ""))[:40], "L"),
                (_clean_str(r.get("SCH_CAT_NAME", ""))[:22], "L"),
                (_clean_str(r.get("OFF_CATEGORY", ""))[:14], "C"),
                (_clean_str(r.get("SCH_MGT_NAME", ""))[:22], "L"),
                (_clean_str(r.get("GOVT_MANAGEMENTS", ""))[:22], "L"),
                (_clean_str(r.get("LOCAL HOLIDAY", ""))[:18], "C"),
            ]
            for (w), (txt, aln) in zip(self.col_widths, vals):
                self.cell(w, row_h, txt, border=1, align=aln, fill=True)
            self.ln()


def render_not_marked_attendance_tab():
    st.subheader("NOT MARKED ATTENDANCE - SCHOOLS LIST (West Godavari)")

    up_file = st.file_uploader(
        "Upload Student Attendance Not Captured Excel / CSV file",
        type=["xlsx", "xls", "csv"],
        key="up_not_marked_att",
    )

    if up_file is None:
        st.info("Excel (.xlsx/.xls) leda CSV file upload cheyandi. Automatic gaa WEST GODAVARI schools matrame filter avutayi.")
        return

    try:
        if up_file.name.lower().endswith(".csv"):
            df = pd.read_csv(up_file, dtype=str)
        else:
            df = pd.read_excel(up_file, dtype=str)

        # Clean column names
        df.columns = [str(c).strip().upper() for c in df.columns]

        expected_cols = [
            "DISTRICT_NAME",
            "MANDAL_NAME",
            "SCHOOL_CODE",
            "SCHOOL_NAME",
            "SCH_CAT_NAME",
            "OFF_CATEGORY",
            "SCH_MGT_NAME",
            "GOVT_MANAGEMENTS",
            "LOCAL HOLIDAY",
        ]
        for col in expected_cols:
            if col not in df.columns:
                df[col] = ""

        # Filter ONLY West Godavari
        wg_df = df[df["DISTRICT_NAME"].astype(str).str.upper().str.contains("WEST GODAVARI", na=False)].copy()

        if wg_df.empty:
            st.warning("Upload chesina file lo 'WEST GODAVARI' district schools emi kanipinchaledu.")
            return

        wg_df = wg_df.sort_values(["MANDAL_NAME", "SCHOOL_NAME"]).reset_index(drop=True)

        # Optional sub-filters
        c1, c2, c3 = st.columns(3)
        with c1:
            mandals = ["ALL MANDALS"] + sorted([m for m in wg_df["MANDAL_NAME"].dropna().unique().tolist() if str(m).strip()])
            sel_mandal = st.selectbox("Filter by Mandal:", mandals, key="nma_mandal")
        with c2:
            holidays = ["ALL"] + sorted([h for h in wg_df["LOCAL HOLIDAY"].dropna().unique().tolist() if str(h).strip()])
            sel_hol = st.selectbox("Local Holiday Filter:", holidays, key="nma_hol")
        with c3:
            rep_date = st.date_input("Report Date:", value=datetime.today(), key="nma_date")

        view_df = wg_df.copy()
        if sel_mandal != "ALL MANDALS":
            view_df = view_df[view_df["MANDAL_NAME"] == sel_mandal]
        if sel_hol != "ALL":
            view_df = view_df[view_df["LOCAL HOLIDAY"] == sel_hol]

        view_df = view_df.reset_index(drop=True)
        view_df.insert(0, "S.No.", range(1, len(view_df) + 1))

        # KPI Metrics
        k1, k2 = st.columns(2)
        k1.metric("West Godavari Total Not Marked", f"{len(wg_df)}")
        k2.metric("Filtered Schools Count", f"{len(view_df)}")

        st.dataframe(
            view_df[[
                "S.No.", "DISTRICT_NAME", "MANDAL_NAME", "SCHOOL_CODE",
                "SCHOOL_NAME", "SCH_CAT_NAME", "OFF_CATEGORY",
                "SCH_MGT_NAME", "GOVT_MANAGEMENTS", "LOCAL HOLIDAY"
            ]],
            use_container_width=True,
            hide_index=True,
        )

        # Generate PDF
        filter_lbl = f"WEST GODAVARI | {sel_mandal}" if sel_mandal != "ALL MANDALS" else "WEST GODAVARI - ALL MANDALS"
        date_str = rep_date.strftime("%d-%m-%Y")
        pdf = NotMarkedAttendancePDF(report_date_str=date_str, filter_label=filter_lbl)
        pdf.add_rows(view_df)
        pdf_bytes = bytes(pdf.output())

        st.download_button(
            label=f"Download PDF - NOT MARKED ATTENDANCE ({len(view_df)} Schools)",
            data=pdf_bytes,
            file_name=f"WG_Not_Marked_Attendance_{sel_mandal.replace(' ', '_')}_{date_str}.pdf",
            mime="application/pdf",
        )

    except Exception as e:
        st.error(f"Error processing file: {e}")
