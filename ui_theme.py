import streamlit as st


def apply_wg_deo_theme():
    st.markdown(
        """
    <style>
        /* Main app background */
        .stApp {
            background-color: #F4F6F9;
            color: #0F172A;
        }
        .block-container {
            padding-top: 1.2rem;
            padding-bottom: 2rem;
            max-width: 96%;
        }

        /* Dark Navy Left Sidebar ONLY */
        [data-testid="stSidebar"] {
            background-color: #0F2544 !important;
            border-right: 1px solid #1E3A5F;
        }
        [data-testid="stSidebar"] * {
            color: #E2E8F0 !important;
        }
        [data-testid="stSidebar"] .stRadio > div {
            gap: 6px;
        }
        [data-testid="stSidebar"] .stRadio label {
            padding: 10px 14px;
            border-radius: 8px;
            transition: background 0.2s;
            font-weight: 500;
            font-size: 14.5px;
        }
        [data-testid="stSidebar"] .stRadio label:hover {
            background-color: #1B365D;
        }

        /* Top White Card / Filter Bar styling */
        div[data-testid="stVerticalBlockBorderWrapper"] {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 14px 18px;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
        }

        /* KPI Cards */
        .wg-kpi-card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 16px 20px;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        }
        .wg-kpi-label {
            font-size: 13px;
            font-weight: 600;
            color: #64748B;
            margin-bottom: 6px;
        }
        .wg-kpi-value {
            font-size: 28px;
            font-weight: 800;
            color: #0F172A;
            line-height: 1.1;
        }

        /* Modern Pill Tabs */
        .stTabs [data-baseweb="tab-list"] {
            gap: 6px;
            background-color: #E2E8F0;
            padding: 4px;
            border-radius: 10px;
            width: fit-content;
        }
        .stTabs [data-baseweb="tab"] {
            height: 36px;
            padding: 0 16px;
            border-radius: 8px;
            font-weight: 600;
            font-size: 13.5px;
            color: #475569;
            background-color: transparent;
            border: none;
        }
        .stTabs [aria-selected="true"] {
            background-color: #FFFFFF !important;
            color: #0F172A !important;
            box-shadow: 0 1px 2px rgba(0, 0, 0, 0.08);
        }

        /* Clean Buttons */
        .stButton > button, .stDownloadButton > button {
            border-radius: 8px;
            border: 1px solid #CBD5E1;
            font-weight: 600;
            background-color: #FFFFFF;
            color: #0F172A;
            transition: all 0.15s ease;
        }
        .stButton > button:hover, .stDownloadButton > button:hover {
            border-color: #1E40AF;
            color: #1E40AF;
            background-color: #EFF6FF;
        }

        /* Header Bar */
        .wg-topbar {
            background: #FFFFFF;
            border-bottom: 1px solid #E2E8F0;
            padding: 12px 20px;
            margin: -1.2rem -1rem 1rem -1rem;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .wg-breadcrumb {
            font-size: 15px;
            color: #64748B;
            font-weight: 500;
        }
        .wg-breadcrumb strong {
            color: #0F172A;
            font-weight: 700;
        }

        /* Force Search Box, Text Input, Selectbox & Number Input to White BG + Dark Text */
        div[data-baseweb="input"],
        div[data-baseweb="input"] > div,
        div[data-baseweb="base-input"],
        div[data-baseweb="select"] > div,
        textarea,
        input {
            background-color: #FFFFFF !important;
            color: #0F172A !important;
            -webkit-text-fill-color: #0F172A !important;
            border-color: #CBD5E1 !important;
            border-radius: 8px !important;
        }
        input::placeholder,
        textarea::placeholder {
            color: #64748B !important;
            -webkit-text-fill-color: #64748B !important;
        }

        /* Fix label & caption darkness */
        .stTextInput label,
        .stSelectbox label,
        .stMultiSelect label,
        .stNumberInput label,
        .stTextArea label {
            color: #0F172A !important;
            font-weight: 600 !important;
        }

        /* Dropdown popup menu items */
        ul[data-baseweb="menu"],
        ul[data-baseweb="menu"] li {
            background-color: #FFFFFF !important;
            color: #0F172A !important;
        }
        ul[data-baseweb="menu"] li:hover {
            background-color: #EFF6FF !important;
            color: #1E40AF !important;
        }
    </style>
    """,
        unsafe_allow_html=True,
    )


def render_kpi_row(items):
    """items = list of tuples: [('Matching Schools', 1), ('Total Students', 224), ...]"""
    cols = st.columns(len(items))
    for col, (label, val) in zip(cols, items):
        col.markdown(
            f"""
            <div class="wg-kpi-card">
                <div class="wg-kpi-label">{label}</div>
                <div class="wg-kpi-value">{val}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
