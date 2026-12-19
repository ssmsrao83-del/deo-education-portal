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

    # Data starts 2 rows below main header (skipping the 0-9 / 10-16 / 17-20 sub-header row)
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

        row_dict = {
            "Date": str(r.iloc[0]).strip() if len(r) > 0 and pd.notna(r.iloc[0]) else "",
            "District": str(r.iloc[2]).strip() if len(r) > 2 and pd.notna(r.iloc[2]) else "",
            "Division": str(r.iloc[3]).strip() if len(r) > 3 and pd.notna(r.iloc[3]) else "",
            "Mandal": mandal_name,
            "School Code": str(r.iloc[5]).strip() if len(r) > 5 and pd.notna(r.iloc[5]) else "",
            "School Name": school_name,
            "Total Students": _num(r.iloc[7]) if len(r) > 7 else 0,
        }

        tot_0_9 = 0
        tot_10_16 = 0
        tot_17_20 = 0
        tot_entered = 0

        # Subject columns start at index 8 (each subject has 3 cols: 0-9, 10-16, 17-20)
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

        rows.append(row_dict)

    return pd.DataFrame(rows)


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


def render_slip_test_analysis_tab():
    st.subheader("SLIP TEST ANALYSIS - MISSION MARCH SSC 2027 (PHASE II)")

    up_file = st.file_uploader(
        "Upload Slip Test Marks Entry Excel / CSV file",
        type=["xlsx", "xls", "csv"],
        key="up_slip_test_mm",
    )

    if up_file is None:
        st.info("Slip Test Marks Entry Excel (.xlsx/.xls) leda CSV file upload cheyandi. Automatic gaa Blooming (0-9), Rising (10-16), Shining (17-20) analysis & Officer Adoption Priority list vastayi.")
        return

    try:
        df = _read_slip_test_excel(up_file)
        if df.empty:
            st.warning("Upload chesina file lo school data kanipinchaledu.")
            return

        # Filters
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
        date_str = rep_date.strftime("%d-%m-%Y")

        # KPI Cards
        tot_sch = len(view_df)
        tot_roll = int(view_df["Total Students"].sum())
        tot_ent = int(view_df["Total_Subject_Entries"].sum())
        tot_b = int(view_df["Total_0_9"].sum())
        tot_s = int(view_df["Total_17_20"].sum())

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Schools Covered", f"{tot_sch}")
        k2.metric("Total Students", f"{tot_roll}")
        k3.metric("Blooming (0-9 Marks)", f"{(tot_b/tot_ent*100 if tot_ent else 0):.1f}%")
        k4.metric("Shining (17-20 Marks)", f"{(tot_s/tot_ent*100 if tot_ent else 0):.1f}%")

        # Mandal-wise Aggregation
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

        st.markdown("#### 1. Mandal-wise Slip Test Abstract (Sorted by 0-9 Marks %)")
        st.dataframe(mandal_df, use_container_width=True, hide_index=True)

        pdf = SlipTestMandalPDF(report_date_str=date_str, title_suffix=f"{sel_div} | {sel_mandal}")
        pdf.add_rows(mandal_df)
        st.download_button(
            label="Download Mandal-wise Slip Test Analysis PDF",
            data=bytes(pdf.output()),
            file_name=f"WG_Slip_Test_Analysis_{sel_div.replace(' ', '_')}_{date_str}.pdf",
            mime="application/pdf",
        )

        st.markdown("#### 2. Priority Schools for DEO / DyEO Adoption (Highest 0-9 Marks %)")
        prio_df = view_df.sort_values("Blooming_Pct", ascending=False)[
            ["Division", "Mandal", "School Code", "School Name", "Total Students", "Blooming_Pct", "Rising_Pct", "Shining_Pct"]
        ].head(15).reset_index(drop=True)
        prio_df.insert(0, "Rank", range(1, len(prio_df) + 1))
        st.dataframe(prio_df, use_container_width=True, hide_index=True)

    except Exception as e:
        st.error(f"Error processing Slip Test file: {e}")
