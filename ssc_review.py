import io
import pandas as pd
import streamlit as st
from fpdf import FPDF
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Exact 70-column internal mapping matching SSC_2026_RESULT.xlsx
COLS_70 = [
    "SL_NO", "SSC_CODE", "UDISE_CODE", "DIVISION", "MANDAL", "SCHOOL_NAME", "MGT",
    "ROLL_6_9", "ROLL_10",
    "OVR_APP", "OVR_PASS", "OVR_FAIL", "OVR_PCT",
    "TEL_APP", "TEL_PASS", "TEL_FAIL", "TEL_PCT",
    "HIN_APP", "HIN_PASS", "HIN_FAIL", "HIN_PCT",
    "ENG_APP", "ENG_PASS", "ENG_FAIL", "ENG_PCT",
    "MAT_APP", "MAT_PASS", "MAT_FAIL", "MAT_PCT",
    "SCI_APP", "SCI_PASS", "SCI_FAIL", "SCI_PCT",
    "SOC_APP", "SOC_PASS", "SOC_FAIL", "SOC_PCT",
    # Block 1: Sanctioned 30.09.2026 (11 cols)
    "SANC_HM", "SANC_TEL", "SANC_HIN", "SANC_ENG", "SANC_MAT", "SANC_PS", "SANC_BS", "SANC_SOC", "SANC_URD", "SANC_SAN", "SANC_TOT",
    # Block 2: Working Regular 30.09.2026 (11 cols)
    "REG_HM", "REG_TEL", "REG_HIN", "REG_ENG", "REG_MAT", "REG_PS", "REG_BS", "REG_SOC", "REG_URD", "REG_SAN", "REG_TOT",
    # Block 3: Working after Work Adjustment & AI 30.09.2026 (11 cols)
    "EFF_HM", "EFF_TEL", "EFF_HIN", "EFF_ENG", "EFF_MAT", "EFF_PS", "EFF_BS", "EFF_SOC", "EFF_URD", "EFF_SAN", "EFF_TOT",
]


def load_and_process_ssc_data(file_source) -> pd.DataFrame:
    raw = pd.read_excel(file_source, sheet_name="SSC REVIEW MASTER", header=None, skiprows=3)
    raw = raw.iloc[:, :70].copy()
    raw.columns = COLS_70[: raw.shape[1]]

    # Remove empty rows or summary/total rows
    raw = raw[raw["SCHOOL_NAME"].notna()].copy()
    raw = raw[~raw["SCHOOL_NAME"].astype(str).str.upper().str.contains("TOTAL|DISTRICT")].copy()

    # Clean text & UDISE code columns
    raw["UDISE_CODE"] = raw["UDISE_CODE"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    raw["SSC_CODE"] = raw["SSC_CODE"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    for col in ["DIVISION", "MANDAL", "SCHOOL_NAME", "MGT"]:
        raw[col] = raw[col].astype(str).str.strip()

    # Convert numeric columns safely
    num_cols = [c for c in COLS_70 if c not in ["SSC_CODE", "UDISE_CODE", "DIVISION", "MANDAL", "SCHOOL_NAME", "MGT"]]
    for col in num_cols:
        raw[col] = pd.to_numeric(raw[col], errors="coerce").fillna(0)

    # Combined Science Posts (PS + BS) for clean subject-wise staffing comparison
    raw["SANC_SCI"] = raw["SANC_PS"] + raw["SANC_BS"]
    raw["REG_SCI"] = raw["REG_PS"] + raw["REG_BS"]
    raw["EFF_SCI"] = raw["EFF_PS"] + raw["EFF_BS"]

    # Recalculate clean Pass % (0 to 100 scale)
    raw["OVR_PCT_CALC"] = raw.apply(
        lambda r: round((r["OVR_PASS"] / r["OVR_APP"] * 100), 2) if r["OVR_APP"] > 0 else 0.0, axis=1
    )

    subj_prefixes = [
        ("Telugu", "TEL"),
        ("Hindi", "HIN"),
        ("English", "ENG"),
        ("Maths", "MAT"),
        ("Science", "SCI"),
        ("Social", "SOC"),
    ]
    for _, pref in subj_prefixes:
        raw[f"{pref}_PCT_CALC"] = raw.apply(
            lambda r: round((r[f"{pref}_PASS"] / r[f"{pref}_APP"] * 100), 2) if r[f"{pref}_APP"] > 0 else 0.0, axis=1
        )

    # Identify Lowest Subject & Gap vs Overall
    def get_bottleneck(row):
        scores = {name: row[f"{pref}_PCT_CALC"] for name, pref in subj_prefixes if row[f"{pref}_APP"] > 0}
        if not scores:
            return "-", 0.0, 0.0
        min_subj = min(scores, key=scores.get)
        min_val = scores[min_subj]
        gap = round(min_val - row["OVR_PCT_CALC"], 2)
        return min_subj, min_val, gap

    bottlenecks = raw.apply(get_bottleneck, axis=1)
    raw["LOWEST_SUBJ"] = [b[0] for b in bottlenecks]
    raw["LOWEST_SUBJ_PCT"] = [b[1] for b in bottlenecks]
    raw["SUBJ_GAP"] = [b[2] for b in bottlenecks]

    # Risk Tier Classification
    def classify_tier(pct):
        if pct < 65:
            return "CRITICAL (<65%)"
        elif pct < 80:
            return "FOCUS (65-79%)"
        elif pct < 95:
            return "GOOD (80-94%)"
        return "EXCELLENT (95%+)"

    raw["RISK_TIER"] = raw["OVR_PCT_CALC"].apply(classify_tier)

    # SSC-2027 Dynamic Target Pass %
    def calc_target(pct):
        if pct < 65:
            return 78.0
        elif pct < 80:
            return round(min(90.0, pct + 12.0), 1)
        elif pct < 95:
            return round(min(98.0, pct + 6.0), 1)
        return 100.0

    raw["TARGET_2027_PCT"] = raw["OVR_PCT_CALC"].apply(calc_target)

    # 3-Level Staffing Gap Check (Effective Working Posts after WA & AI)
    def staff_alert(r):
        alerts = []
        if r["SANC_HM"] > 0 and r["EFF_HM"] == 0:
            alerts.append("No HM")
        checks = [
            ("Tel", "SANC_TEL", "EFF_TEL"),
            ("Hin", "SANC_HIN", "EFF_HIN"),
            ("Eng", "SANC_ENG", "EFF_ENG"),
            ("Mat", "SANC_MAT", "EFF_MAT"),
            ("PS", "SANC_PS", "EFF_PS"),
            ("BS", "SANC_BS", "EFF_BS"),
            ("Soc", "SANC_SOC", "EFF_SOC"),
        ]
        for lbl, sc, ec in checks:
            if r[sc] > 0 and r[ec] == 0:
                alerts.append(f"0 {lbl}")
        return ", ".join(alerts) if alerts else "All Core Covered"

    raw["STAFF_ALERT"] = raw.apply(staff_alert, axis=1)
    return raw


def generate_excel_report(df: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Master_HM_Review"

    navy = PatternFill("solid", fgColor="1B365D")
    sub_hdr = PatternFill("solid", fgColor="334155")
    w_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.merge_cells("A1:X1")
    ws["A1"] = "DISTRICT EDUCATIONAL OFFICE, WEST GODAVARI — SSC-2026 REVIEW & SSC-2027 HM ACTION REPORT"
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = navy
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    headers = [
        "SL NO", "SSC CODE", "DIVISION", "MANDAL", "UDISE CODE", "SCHOOL NAME", "MGT",
        "6th-9th ROLL", "10th ROLL (SSC-27)", "APPEARED", "PASS", "FAIL", "SSC-26 PASS %",
        "TEL %", "HIN %", "ENG %", "MAT %", "SCI %", "SOC %",
        "LOWEST SUBJECT", "RISK TIER", "SSC-27 TARGET %", "POSTS (SANC / REG / EFF)", "STAFFING ALERT"
    ]

    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=c_idx, value=h)
        cell.font = w_font
        cell.fill = sub_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[2].height = 28

    tier_fills = {
        "CRITICAL (<65%)": PatternFill("solid", fgColor="FEE2E2"),
        "FOCUS (65-79%)": PatternFill("solid", fgColor="FEF3C7"),
        "GOOD (80-94%)": PatternFill("solid", fgColor="DBEAFE"),
        "EXCELLENT (95%+)": PatternFill("solid", fgColor="DCFCE7"),
    }

    for idx, (_, r) in enumerate(df.iterrows(), start=3):
        posts_str = f"{int(r['SANC_TOT'])} / {int(r['REG_TOT'])} / {int(r['EFF_TOT'])}"
        row_data = [
            idx - 2, r["SSC_CODE"], r["DIVISION"], r["MANDAL"], r["UDISE_CODE"], r["SCHOOL_NAME"], r["MGT"],
            int(r["ROLL_6_9"]), int(r["ROLL_10"]), int(r["OVR_APP"]), int(r["OVR_PASS"]), int(r["OVR_FAIL"]),
            r["OVR_PCT_CALC"] / 100.0,
            r["TEL_PCT_CALC"] / 100.0, r["HIN_PCT_CALC"] / 100.0, r["ENG_PCT_CALC"] / 100.0,
            r["MAT_PCT_CALC"] / 100.0, r["SCI_PCT_CALC"] / 100.0, r["SOC_PCT_CALC"] / 100.0,
            f"{r['LOWEST_SUBJ']} ({r['LOWEST_SUBJ_PCT']}%)", r["RISK_TIER"], r["TARGET_2027_PCT"] / 100.0,
            posts_str, r["STAFF_ALERT"]
        ]
        for c_idx, val in enumerate(row_data, start=1):
            c = ws.cell(row=idx, column=c_idx, value=val)
            c.border = border
            c.font = Font(name="Calibri", size=10, bold=(c_idx in [13, 21]))
            c.alignment = Alignment(horizontal="left" if c_idx in [6, 24] else "center", vertical="center")
            if c_idx in [13, 14, 15, 16, 17, 18, 19, 22]:
                c.number_format = "0.0%"
            if c_idx == 21:
                c.fill = tier_fills.get(r["RISK_TIER"], PatternFill())

    # Sheet 2: Mandal Summary
    ws2 = wb.create_sheet("Mandal_Ranking")
    mandal_grp = (
        df.groupby(["DIVISION", "MANDAL"], as_index=False)
        .agg(
            Schools=("SCHOOL_NAME", "count"),
            Roll_10=("ROLL_10", "sum"),
            Appeared=("OVR_APP", "sum"),
            Passed=("OVR_PASS", "sum"),
            Failed=("OVR_FAIL", "sum"),
        )
    )
    mandal_grp["Pass_Pct"] = mandal_grp.apply(lambda x: x["Passed"] / x["Appeared"] if x["Appeared"] > 0 else 0, axis=1)
    mandal_grp = mandal_grp.sort_values("Pass_Pct", ascending=True)

    m_headers = ["RANK", "DIVISION", "MANDAL", "SCHOOLS", "PRESENT 10th ROLL", "APPEARED", "PASSED", "FAILED", "PASS %"]
    for c_idx, h in enumerate(m_headers, start=1):
        c = ws2.cell(row=1, column=c_idx, value=h)
        c.font = w_font
        c.fill = navy
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, (_, r) in enumerate(mandal_grp.iterrows(), start=2):
        vals = [idx - 1, r["DIVISION"], r["MANDAL"], int(r["Schools"]), int(r["Roll_10"]), int(r["Appeared"]), int(r["Passed"]), int(r["Failed"]), r["Pass_Pct"]]
        for c_idx, val in enumerate(vals, start=1):
            c = ws2.cell(row=idx, column=c_idx, value=val)
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
            if c_idx == 9:
                c.number_format = "0.0%"

    # Sheet 3: HM Action Plan Tracker (Editable Proforma)
    ws3 = wb.create_sheet("HM_Action_Tracker")
    t_headers = [
        "SL NO", "DIVISION", "MANDAL", "UDISE CODE", "SCHOOL NAME", "SSC-26 PASS %", "SSC-27 TARGET %",
        "PRESENT 10th ROLL", "A-GRADE TARGET", "B-GRADE TARGET", "C-GRADE (BORDERLINE)", "D-GRADE (SLOW LEARNERS)",
        "SPECIAL CLASSES (AM/PM)", "HM SIGNATURE & REMARKS"
    ]
    for c_idx, h in enumerate(t_headers, start=1):
        c = ws3.cell(row=1, column=c_idx, value=h)
        c.font = w_font
        c.fill = sub_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, (_, r) in enumerate(df.iterrows(), start=2):
        vals = [
            idx - 1, r["DIVISION"], r["MANDAL"], r["UDISE_CODE"], r["SCHOOL_NAME"],
            r["OVR_PCT_CALC"] / 100.0, r["TARGET_2027_PCT"] / 100.0,
            int(r["ROLL_10"]), "", "", "", "", "Yes / No", ""
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws3.cell(row=idx, column=c_idx, value=val)
            c.border = border
            c.alignment = Alignment(horizontal="left" if c_idx in [5, 14] else "center", vertical="center")
            if c_idx in [6, 7]:
                c.number_format = "0.0%"

    for sheet in [ws, ws2, ws3]:
        for col in sheet.columns:
            col_let = get_column_letter(col[0].column)
            if (sheet == ws and col[0].column == 6) or (sheet == ws3 and col[0].column == 5):
                sheet.column_dimensions[col_let].width = 36
            else:
                sheet.column_dimensions[col_let].width = 16

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generate_school_review_pdf(df: pd.DataFrame) -> bytes:
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=False)

    for _, r in df.iterrows():
        pdf.add_page()
        pdf.set_fill_color(27, 54, 93)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 13)
        pdf.cell(190, 10, "OFFICE OF THE DISTRICT EDUCATIONAL OFFICER :: WEST GODAVARI", border=0, ln=1, align="C", fill=True)
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(190, 7, "SSC-2026 PERFORMANCE REVIEW & SSC-2027 HM ACTION PROFORMA", border=0, ln=1, align="C", fill=True)
        pdf.ln(3)

        pdf.set_text_color(15, 23, 42)
        pdf.set_fill_color(241, 245, 249)
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(190, 7, f"  SCHOOL: {str(r['SCHOOL_NAME'])[:55]}", border=1, ln=1, fill=True)
        pdf.set_font("Helvetica", "", 9)
        pdf.cell(63, 6, f"  Division: {r['DIVISION']}", border=1)
        pdf.cell(63, 6, f"  Mandal: {r['MANDAL']}", border=1)
        pdf.cell(64, 6, f"  Mgt: {r['MGT']} | SSC Code: {r['SSC_CODE']}", border=1, ln=1)
        pdf.cell(63, 6, f"  UDISE: {r['UDISE_CODE']}", border=1)
        pdf.cell(63, 6, f"  6th-9th Roll: {int(r['ROLL_6_9'])}", border=1)
        pdf.cell(64, 6, f"  Present 10th Roll (SSC-27): {int(r['ROLL_10'])}", border=1, ln=1)
        pdf.ln(3)

        pdf.set_font("Helvetica", "B", 10)
        pdf.set_fill_color(44, 82, 130)
        pdf.set_text_color(255, 255, 255)
        pdf.cell(190, 7, "  1. SSC-2026 OVERALL RESULT & SSC-2027 TARGET FIXATION", border=1, ln=1, fill=True)

        pdf.set_text_color(15, 23, 42)
        pdf.set_font("Helvetica", "B", 9)
        headers_1 = ["Appeared", "Passed", "Failed", "SSC-26 Pass %", "Risk Category", "SSC-27 Target %"]
        widths_1 = [28, 28, 28, 32, 42, 32]
        for h, w in zip(headers_1, widths_1):
            pdf.cell(w, 6, h, border=1, align="C")
        pdf.ln()

        pdf.set_font("Helvetica", "B", 10)
        vals_1 = [
            str(int(r["OVR_APP"])), str(int(r["OVR_PASS"])), str(int(r["OVR_FAIL"])),
            f"{r['OVR_PCT_CALC']}%", r["RISK_TIER"], f"{r['TARGET_2027_PCT']}%"
        ]
        for v, w in zip(vals_1, widths_1):
            pdf.cell(w, 7, v, border=1, align="C")
        pdf.ln(10)

        pdf.set_font("Helvetica", "B", 10)
        pdf.set_fill_color(44, 82, 130)
        pdf.set_text_color(255, 255, 255)
        pdf.cell(190, 7, "  2. SUBJECT-WISE SSC-2026 PERFORMANCE & TEACHER AVAILABILITY (AS ON 30.09.2026)", border=1, ln=1, fill=True)

        pdf.set_text_color(15, 23, 42)
        pdf.set_font("Helvetica", "B", 8.5)
        s_hdrs = ["Subject", "Appear", "Pass", "Fail", "Pass %", "Sanctioned", "Reg. Working", "Eff. (WA+AI)", "Diagnostic Status"]
        s_w = [30, 18, 18, 18, 20, 20, 22, 22, 22]
        for h, w in zip(s_hdrs, s_w):
            pdf.cell(w, 6, h, border=1, align="C")
        pdf.ln()

        subj_rows = [
            ("Telugu", "TEL", int(r["SANC_TEL"]), int(r["REG_TEL"]), int(r["EFF_TEL"])),
            ("Hindi", "HIN", int(r["SANC_HIN"]), int(r["REG_HIN"]), int(r["EFF_HIN"])),
            ("English", "ENG", int(r["SANC_ENG"]), int(r["REG_ENG"]), int(r["EFF_ENG"])),
            ("Mathematics", "MAT", int(r["SANC_MAT"]), int(r["REG_MAT"]), int(r["EFF_MAT"])),
            ("Science (PS+BS)", "SCI", int(r["SANC_SCI"]), int(r["REG_SCI"]), int(r["EFF_SCI"])),
            ("Social Studies", "SOC", int(r["SANC_SOC"]), int(r["REG_SOC"]), int(r["EFF_SOC"])),
        ]

        pdf.set_font("Helvetica", "", 9)
        for s_name, pref, sanc_c, reg_c, eff_c in subj_rows:
            pct_val = r[f"{pref}_PCT_CALC"]
            status_tag = "BOTTLENECK" if s_name.startswith(r["LOWEST_SUBJ"]) else ("0 STAFF" if eff_c == 0 else "OK")
            row_vals = [
                s_name, str(int(r[f"{pref}_APP"])), str(int(r[f"{pref}_PASS"])), str(int(r[f"{pref}_FAIL"])),
                f"{pct_val}%", str(sanc_c), str(reg_c), str(eff_c), status_tag
            ]
            for idx_c, (v, w) in enumerate(zip(row_vals, s_w)):
                pdf.cell(w, 6.5, v, border=1, align="L" if idx_c == 0 else "C")
            pdf.ln()

        pdf.set_font("Helvetica", "B", 8.5)
        pdf.cell(
            190, 6.5,
            f"  Total School Posts (incl. Gr-II HM, Urdu, Sanskrit): Sanctioned = {int(r['SANC_TOT'])} | Regular = {int(r['REG_TOT'])} | Effective (WA+AI) = {int(r['EFF_TOT'])}",
            border=1, ln=1
        )
        pdf.ln(3)

        pdf.set_font("Helvetica", "B", 10)
        pdf.set_fill_color(44, 82, 130)
        pdf.set_text_color(255, 255, 255)
        pdf.cell(190, 7, "  3. PRESENT 10th CLASS (SSC-2027) STUDENT GRADE MAPPING & ACTION PLAN", border=1, ln=1, fill=True)

        pdf.set_text_color(15, 23, 42)
        pdf.set_font("Helvetica", "B", 8.5)
        g_hdrs = ["Present 10th Roll", "A-Grade (Merit)", "B-Grade (Above Avg)", "C-Grade (Borderline)", "D-Grade (Slow Learners)", "Special Classes (AM/PM)"]
        g_w = [32, 30, 32, 32, 32, 32]
        for h, w in zip(g_hdrs, g_w):
            pdf.cell(w, 6, h, border=1, align="C")
        pdf.ln()
        pdf.set_font("Helvetica", "", 9)
        g_vals = [str(int(r["ROLL_10"])), "", "", "", "", "Yes / No"]
        for v, w in zip(g_vals, g_w):
            pdf.cell(w, 8, v, border=1, align="C")
        pdf.ln(11)

        pdf.set_font("Helvetica", "B", 10)
        pdf.set_fill_color(44, 82, 130)
        pdf.set_text_color(255, 255, 255)
        pdf.cell(190, 7, "  4. REVIEW OFFICER OBSERVATIONS & SPECIFIC INSTRUCTIONS TO HEADMASTER", border=1, ln=1, fill=True)

        pdf.set_text_color(15, 23, 42)
        pdf.set_font("Helvetica", "", 9)
        auto_note = f"  Priority Focus: {r['LOWEST_SUBJ']} ({r['LOWEST_SUBJ_PCT']}% in SSC-26). Staff Note: {r['STAFF_ALERT']}."
        pdf.cell(190, 7, auto_note, border="LR", ln=1)
        pdf.cell(190, 22, "", border="LRB", ln=1)
        pdf.ln(12)

        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(95, 6, "Signature of the Headmaster with Stamp", border=0, align="L")
        pdf.cell(95, 6, "Signature of the DEO / DyEO / Reviewing Officer", border=0, align="R", ln=1)

    return bytes(pdf.output())


def render_ssc_review_page(default_excel_path: str = "SSC_2026_RESULT.xlsx"):
    st.subheader("📊 SSC-2026 Result Analysis & SSC-2027 HM Review Portal")

    uploaded = st.file_uploader("Upload Updated SSC-2026 Excel (or leave empty to load repo default file)", type=["xlsx"])
    source = uploaded if uploaded is not None else default_excel_path

    try:
        df = load_and_process_ssc_data(source)
    except Exception as e:
        st.error(f"Excel file load avvaledu: {e}")
        return

    # Filters
    c1, c2, c3, c4 = st.columns(4)
    divs = ["All"] + sorted(df["DIVISION"].unique().tolist())
    sel_div = c1.selectbox("Division", divs, key="ssc_div")

    sub_df = df if sel_div == "All" else df[df["DIVISION"] == sel_div]
    mandals = ["All"] + sorted(sub_df["MANDAL"].unique().tolist())
    sel_mandal = c2.selectbox("Mandal", mandals, key="ssc_mandal")

    mgts = ["All"] + sorted(sub_df["MGT"].unique().tolist())
    sel_mgt = c3.selectbox("Management", mgts, key="ssc_mgt")

    tiers = ["All", "CRITICAL (<65%)", "FOCUS (65-79%)", "GOOD (80-94%)", "EXCELLENT (95%+)"]
    sel_tier = c4.selectbox("Risk Tier", tiers, key="ssc_tier")

    filt = sub_df.copy()
    if sel_mandal != "All":
        filt = filt[filt["MANDAL"] == sel_mandal]
    if sel_mgt != "All":
        filt = filt[filt["MGT"] == sel_mgt]
    if sel_tier != "All":
        filt = filt[filt["RISK_TIER"] == sel_tier]

    # Top KPI Metrics
    tot_app = int(filt["OVR_APP"].sum())
    tot_pass = int(filt["OVR_PASS"].sum())
    tot_fail = int(filt["OVR_FAIL"].sum())
    pass_pct = round((tot_pass / tot_app * 100), 2) if tot_app > 0 else 0.0
    crit_cnt = int((filt["RISK_TIER"] == "CRITICAL (<65%)").sum())
    roll_10 = int(filt["ROLL_10"].sum())

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Schools", len(filt))
    k2.metric("SSC-26 Pass %", f"{pass_pct}%", f"{tot_pass}/{tot_app}")
    k3.metric("Total Failed", tot_fail)
    k4.metric("Critical (<65%)", crit_cnt)
    k5.metric("Present 10th Roll", roll_10)

    st.markdown("---")

    # One-click Excel & PDF Download Buttons
    d1, d2 = st.columns(2)
    excel_bytes = generate_excel_report(filt)
    d1.download_button(
        label="📥 Download Review Excel (Master + Mandal Ranking + Action Tracker)",
        data=excel_bytes,
        file_name=f"WG_DEO_SSC26_Review_{sel_mandal}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    school_opts = ["All Filtered Schools (Batch PDF)"] + sorted(filt["SCHOOL_NAME"].unique().tolist())
    sel_school_pdf = st.selectbox("Select School for A4 HM Review Card PDF:", school_opts, key="ssc_pdf_school")
    pdf_df = filt if sel_school_pdf == "All Filtered Schools (Batch PDF)" else filt[filt["SCHOOL_NAME"] == sel_school_pdf]

    pdf_bytes = generate_school_review_pdf(pdf_df)
    d2.download_button(
        label="🖨️ Download A4 HM Review Proforma (PDF)",
        data=pdf_bytes,
        file_name=f"HM_Review_Card_{sel_mandal}.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

    # 4 Sub-Tabs including Subject-wise Analysis (School-wise)
    st_tab1, st_tab2, st_tab3, st_tab4 = st.tabs([
        "🏫 School-wise Review & Diagnostics",
        "📚 Subject-wise Analysis (School-wise)",
        "📊 Mandal & Subject-wise Abstract",
        "👩‍🏫 Staffing Gap vs Result Audit"
    ])

    with st_tab1:
        t1_cols = [
            "DIVISION", "MANDAL", "UDISE_CODE", "SCHOOL_NAME", "MGT", "ROLL_10",
            "OVR_APP", "OVR_PASS", "OVR_FAIL", "OVR_PCT_CALC",
            "LOWEST_SUBJ", "LOWEST_SUBJ_PCT", "RISK_TIER", "TARGET_2027_PCT",
            "SANC_TOT", "REG_TOT", "EFF_TOT", "STAFF_ALERT"
        ]
        t1_display = filt[t1_cols].sort_values("OVR_PCT_CALC", ascending=True).rename(columns={
            "DIVISION": "Division",
            "MANDAL": "Mandal",
            "UDISE_CODE": "UDISE Code",
            "SCHOOL_NAME": "School Name",
            "MGT": "Mgt",
            "ROLL_10": "10th Roll (26-27)",
            "OVR_APP": "Appeared",
            "OVR_PASS": "Passed",
            "OVR_FAIL": "Failed",
            "OVR_PCT_CALC": "Pass %",
            "LOWEST_SUBJ": "Lowest Subject",
            "LOWEST_SUBJ_PCT": "Lowest Subj %",
            "RISK_TIER": "Risk Tier",
            "TARGET_2027_PCT": "SSC-27 Target %",
            "SANC_TOT": "Sanctioned",
            "REG_TOT": "Regular",
            "EFF_TOT": "Working (WA+AI)",
            "STAFF_ALERT": "Vacant Posts"
        })
        st.dataframe(t1_display, use_container_width=True, hide_index=True)

    with st_tab2:
        st.markdown("**School-wise Subject Performance & Teacher Availability Audit**")
        subj_choice = st.selectbox(
            "Select Subject for Detailed School-wise Audit:",
            ["All Subjects (Comparison)", "Telugu", "Hindi", "English", "Maths", "Science", "Social"],
            key="ssc_subj_detail_choice"
        )

        if subj_choice == "All Subjects (Comparison)":
            all_subj_cols = [
                "DIVISION", "MANDAL", "UDISE_CODE", "SCHOOL_NAME", "MGT", "OVR_APP", "OVR_PCT_CALC",
                "TEL_PCT_CALC", "EFF_TEL",
                "HIN_PCT_CALC", "EFF_HIN",
                "ENG_PCT_CALC", "EFF_ENG",
                "MAT_PCT_CALC", "EFF_MAT",
                "SCI_PCT_CALC", "EFF_SCI",
                "SOC_PCT_CALC", "EFF_SOC",
                "LOWEST_SUBJ"
            ]
            subj_all_disp = filt[all_subj_cols].sort_values("OVR_PCT_CALC", ascending=True).rename(columns={
                "DIVISION": "Division",
                "MANDAL": "Mandal",
                "UDISE_CODE": "UDISE Code",
                "SCHOOL_NAME": "School Name",
                "MGT": "Mgt",
                "OVR_APP": "Appeared",
                "OVR_PCT_CALC": "Overall %",
                "TEL_PCT_CALC": "Telugu %",
                "EFF_TEL": "Tel SA",
                "HIN_PCT_CALC": "Hindi %",
                "EFF_HIN": "Hin SA",
                "ENG_PCT_CALC": "English %",
                "EFF_ENG": "Eng SA",
                "MAT_PCT_CALC": "Maths %",
                "EFF_MAT": "Mat SA",
                "SCI_PCT_CALC": "Science %",
                "EFF_SCI": "Sci SA (PS+BS)",
                "SOC_PCT_CALC": "Social %",
                "EFF_SOC": "Soc SA",
                "LOWEST_SUBJ": "Weakest Subject"
            })
            st.dataframe(subj_all_disp, use_container_width=True, hide_index=True)
        else:
            pref_map = {
                "Telugu": "TEL",
                "Hindi": "HIN",
                "English": "ENG",
                "Maths": "MAT",
                "Science": "SCI",
                "Social": "SOC"
            }
            p = pref_map[subj_choice]
            s_df = filt.copy()
            s_df["SUBJ_DIFF"] = (s_df[f"{p}_PCT_CALC"] - s_df["OVR_PCT_CALC"]).round(2)
            s_cols = [
                "DIVISION", "MANDAL", "UDISE_CODE", "SCHOOL_NAME", "MGT",
                f"{p}_APP", f"{p}_PASS", f"{p}_FAIL", f"{p}_PCT_CALC",
                "OVR_PCT_CALC", "SUBJ_DIFF",
                f"SANC_{p}", f"REG_{p}", f"EFF_{p}"
            ]
            s_disp = s_df[s_cols].sort_values(f"{p}_PCT_CALC", ascending=True).rename(columns={
                "DIVISION": "Division",
                "MANDAL": "Mandal",
                "UDISE_CODE": "UDISE Code",
                "SCHOOL_NAME": "School Name",
                "MGT": "Mgt",
                f"{p}_APP": f"{subj_choice} Appeared",
                f"{p}_PASS": f"{subj_choice} Passed",
                f"{p}_FAIL": f"{subj_choice} Failed",
                f"{p}_PCT_CALC": f"{subj_choice} Pass %",
                "OVR_PCT_CALC": "Overall Pass %",
                "SUBJ_DIFF": "Gap vs Overall %",
                f"SANC_{p}": f"Sanctioned {subj_choice} SA",
                f"REG_{p}": f"Regular {subj_choice} SA",
                f"EFF_{p}": f"Working {subj_choice} SA (WA+AI)"
            })
            st.dataframe(s_disp, use_container_width=True, hide_index=True)

            # One-click Excel download for selected subject audit
            subj_buf = io.BytesIO()
            with pd.ExcelWriter(subj_buf, engine="openpyxl") as writer:
                s_disp.to_excel(writer, index=False, sheet_name=f"{subj_choice}_School_Review")
            st.download_button(
                label=f"📥 Download {subj_choice} School-wise Review Excel",
                data=subj_buf.getvalue(),
                file_name=f"WG_DEO_{subj_choice}_School_Analysis_{sel_mandal}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    with st_tab3:
        col_left, col_right = st.columns(2)
        with col_left:
            st.markdown("**Subject-wise Performance (Filtered Selection)**")
            subj_summary = []
            for s_name, pref in [("Telugu", "TEL"), ("Hindi", "HIN"), ("English", "ENG"), ("Maths", "MAT"), ("Science", "SCI"), ("Social", "SOC")]:
                app_s = int(filt[f"{pref}_APP"].sum())
                pas_s = int(filt[f"{pref}_PASS"].sum())
                fai_s = int(filt[f"{pref}_FAIL"].sum())
                pct_s = round((pas_s / app_s * 100), 2) if app_s > 0 else 0.0
                subj_summary.append({"Subject": s_name, "Appeared": app_s, "Passed": pas_s, "Failed": fai_s, "Pass %": pct_s})
            st.dataframe(pd.DataFrame(subj_summary), use_container_width=True, hide_index=True)

        with col_right:
            st.markdown("**Mandal-wise Ranking (Lowest to Highest Pass %)**")
            m_grp = filt.groupby(["DIVISION", "MANDAL"], as_index=False).agg(
                Schools=("SCHOOL_NAME", "count"),
                Appeared=("OVR_APP", "sum"),
                Passed=("OVR_PASS", "sum"),
                Failed=("OVR_FAIL", "sum"),
                Roll_10=("ROLL_10", "sum"),
            )
            m_grp["Pass %"] = m_grp.apply(lambda x: round((x["Passed"] / x["Appeared"] * 100), 2) if x["Appeared"] > 0 else 0.0, axis=1)
            m_grp = m_grp.rename(columns={"DIVISION": "Division", "MANDAL": "Mandal", "Roll_10": "10th Roll (26-27)"})
            st.dataframe(m_grp.sort_values("Pass %", ascending=True), use_container_width=True, hide_index=True)

        st.markdown("---")
        st.markdown("**Mandal-wise Subject-wise Abstract (Pass % across all 6 Subjects)**")

        m_subj = filt.groupby(["DIVISION", "MANDAL"], as_index=False).agg(
            Schools=("SCHOOL_NAME", "count"),
            Appeared=("OVR_APP", "sum"),
            Passed=("OVR_PASS", "sum"),
            TEL_APP=("TEL_APP", "sum"), TEL_PASS=("TEL_PASS", "sum"),
            HIN_APP=("HIN_APP", "sum"), HIN_PASS=("HIN_PASS", "sum"),
            ENG_APP=("ENG_APP", "sum"), ENG_PASS=("ENG_PASS", "sum"),
            MAT_APP=("MAT_APP", "sum"), MAT_PASS=("MAT_PASS", "sum"),
            SCI_APP=("SCI_APP", "sum"), SCI_PASS=("SCI_PASS", "sum"),
            SOC_APP=("SOC_APP", "sum"), SOC_PASS=("SOC_PASS", "sum"),
        )

        m_subj["Overall %"] = m_subj.apply(lambda x: round((x["Passed"] / x["Appeared"] * 100), 2) if x["Appeared"] > 0 else 0.0, axis=1)
        for s_lbl, pref in [("Telugu %", "TEL"), ("Hindi %", "HIN"), ("English %", "ENG"), ("Maths %", "MAT"), ("Science %", "SCI"), ("Social %", "SOC")]:
            m_subj[s_lbl] = m_subj.apply(
                lambda x: round((x[f"{pref}_PASS"] / x[f"{pref}_APP"] * 100), 2) if x[f"{pref}_APP"] > 0 else 0.0, axis=1
            )

        def mandal_weakest(row):
            s_scores = {
                "Telugu": row["Telugu %"],
                "Hindi": row["Hindi %"],
                "English": row["English %"],
                "Maths": row["Maths %"],
                "Science": row["Science %"],
                "Social": row["Social %"],
            }
            w_sub = min(s_scores, key=s_scores.get)
            return f"{w_sub} ({s_scores[w_sub]}%)"

        m_subj["Weakest Subject"] = m_subj.apply(mandal_weakest, axis=1)

        m_subj_disp = m_subj[[
            "DIVISION", "MANDAL", "Schools", "Appeared", "Overall %",
            "Telugu %", "Hindi %", "English %", "Maths %", "Science %", "Social %", "Weakest Subject"
        ]].sort_values("Overall %", ascending=True).rename(columns={
            "DIVISION": "Division",
            "MANDAL": "Mandal"
        })

        st.dataframe(m_subj_disp, use_container_width=True, hide_index=True)

        m_subj_buf = io.BytesIO()
        with pd.ExcelWriter(m_subj_buf, engine="openpyxl") as writer:
            m_subj_disp.to_excel(writer, index=False, sheet_name="Mandal_Subject_Abstract")
        st.download_button(
            label="📥 Download Mandal-wise Subject Abstract (Excel)",
            data=m_subj_buf.getvalue(),
            file_name=f"WG_DEO_Mandal_Subject_Abstract_{sel_div}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    with st_tab4:
        st.markdown("**Schools with Zero Effective Core Staff or Vacant Gr-II HM (after WA & AI)**")
        gap_df = filt[filt["STAFF_ALERT"] != "All Core Covered"][
            ["DIVISION", "MANDAL", "UDISE_CODE", "SCHOOL_NAME", "MGT", "OVR_PCT_CALC", "LOWEST_SUBJ", "SANC_TOT", "REG_TOT", "EFF_TOT", "STAFF_ALERT"]
        ].sort_values("OVR_PCT_CALC", ascending=True).rename(columns={
            "DIVISION": "Division",
            "MANDAL": "Mandal",
            "UDISE_CODE": "UDISE Code",
            "SCHOOL_NAME": "School Name",
            "MGT": "Mgt",
            "OVR_PCT_CALC": "Pass %",
            "LOWEST_SUBJ": "Lowest Subject",
            "SANC_TOT": "Sanctioned",
            "REG_TOT": "Regular",
            "EFF_TOT": "Working (WA+AI)",
            "STAFF_ALERT": "Vacant Posts"
        })
        st.dataframe(gap_df, use_container_width=True, hide_index=True)
