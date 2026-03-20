# app.py
# ISO 965-1 / BS 3643 Thread Limits – Streamlit App (bundled Excel; no uploads)
# Requires: streamlit, pandas, openpyxl
# Optional for PDF: reportlab

from __future__ import annotations
import os, io, math, datetime
import pandas as pd
import streamlit as st

# ----- PDF (optional; guarded so app won't crash if reportlab is missing) -----
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.units import mm
    REPORTLAB_AVAILABLE = True
except Exception:
    REPORTLAB_AVAILABLE = False

# ---------- App setup ----------
st.set_page_config(page_title="ISO Metric Thread Limits, Dimensions and Thread Stripping Calculator", layout="wide")
st.markdown(
    "<h2 style='margin-bottom:0.2rem'>ISO Metric Thread Limits, Dimensions and Thread Stripping Calculator</h2>"
    "<div style='color:#555;margin-bottom:1.2rem'>This thread calculator will help you find the different nut and bolt thread dimensions under ISO metric standards. Also calculates the length of engagement of the threads to prevent the threads stripping."
    "<div style='color:#555;margin-bottom:1.2rem'>Reference:ISO general purpose metric screw threads-Tolerances BS ISO 965-1, Specification of ISO metric screw threads BS3643-1."
    "<div style='color:#555;margin-bottom:1.2rem'>          Kevin H. Brown, Charles Morrow, Samuel Durbin, and Allen Baca, Guideline for Bolted Joint Design and Analysis: Version 1.0 .</div>",
    unsafe_allow_html=True
)

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_XLSX = os.path.join(SCRIPT_DIR, "ISO_965_1_tables_with_Calculator_final.xlsx")

# ---------- Helpers ----------
def _float_eq(a: float, b: float, eps: float = 1e-9) -> bool:
    return abs(a - b) <= eps

def _ensure_pitch_present(val: float, series: pd.Series, eps: float = 5e-7) -> float:
    for x in series.dropna().unique():
        try:
            xf = float(x)
        except Exception:
            continue
        if _float_eq(xf, val, eps):
            return xf
    raise ValueError(
        f"Pitch {val} not found in table; available: "
        f"{sorted(set(float(x) for x in series.dropna().unique()))}"
    )

def _find_rmin_col(df: pd.DataFrame) -> str | None:
    def norm(s: str) -> str: return s.lower().replace("_"," ").strip()
    for c in df.columns:
        s = norm(str(c))
        if "r" in s and "(mm)" in s:
            return c
    return None

# Safe formatters
def _fmt_mixed2(x):
    try:
        return f"{float(x):.2f}"
    except Exception:
        return x

@st.cache_data(show_spinner=False)
def load_tables_from_file(xlsx_path: str):
    if not os.path.isfile(xlsx_path):
        raise FileNotFoundError(
            f"Bundled workbook not found at:\n{xlsx_path}\n"
            "Place 'ISO_965_1_tables_with_Calculator_final.xlsx' next to app.py."
        )
    xls = pd.ExcelFile(xlsx_path, engine="openpyxl")
    fdev       = pd.read_excel(xls, sheet_name="Table1_FundamentalDev")
    td1_int    = pd.read_excel(xls, sheet_name="Table3_TD1_InternalMinor")
    td_ext_maj = pd.read_excel(xls, sheet_name="Table4_Td_ExternalMajor")
    td2_int    = pd.read_excel(xls, sheet_name="Table5_TD2_InternalPitch")
    td2_ext    = pd.read_excel(xls, sheet_name="Table6_Td2_ExternalPitch")
    rmin_tbl   = pd.read_excel(xls, sheet_name="Table7_RootRadii")
    for df, name in [
        (fdev,"Table1_FundamentalDev"),
        (td1_int,"Table3_TD1_InternalMinor"),
        (td_ext_maj,"Table4_Td_ExternalMajor"),
        (td2_int,"Table5_TD2_InternalPitch"),
        (td2_ext,"Table6_Td2_ExternalPitch"),
        (rmin_tbl,"Table7_RootRadii")
    ]:
        if df is None or df.empty:
            raise ValueError(f"Sheet '{name}' missing or empty.")
    return fdev, td1_int, td_ext_maj, td2_int, td2_ext, rmin_tbl

def resolve_internal_EI(fdev_df: pd.DataFrame, P: float, internal_pos: str) -> float:
    p = _ensure_pitch_present(P, fdev_df["P (mm)"])
    row = fdev_df.loc[(fdev_df["P (mm)"] - p).abs() < 1e-9].iloc[0]
    if internal_pos.upper() == "G":
        val_um = float(row["Internal D2 (G) EI (µm)"])
    elif internal_pos.upper() == "H":
        val_um = float(row["Internal D1 (H) EI (µm)"])
    else:
        raise ValueError("Internal position must be G or H.")
    return val_um / 1000.0

def resolve_external_es(fdev_df: pd.DataFrame, P: float, external_pos: str) -> float:
    p = _ensure_pitch_present(P, fdev_df["P (mm)"])
    row = fdev_df.loc[(fdev_df["P (mm)"] - p).abs() < 1e-9].iloc[0]
    col_map = {
        "e": "External d/d2 es (e) (µm)",
        "f": "External d/d2 es (f) (µm)",
        "g": "External d/d2 es (g) (µm)",
        "h": "External d/d2 es (h) (µm)",
    }
    col = col_map.get(external_pos.lower())
    if col is None:
        raise ValueError("External position must be one of e, f, g, h.")
    return float(row[col]) / 1000.0

def resolve_from_grade_table(df: pd.DataFrame, P: float, grade_col: str) -> float:
    p = _ensure_pitch_present(P, df["P (mm)"])
    row = df.loc[(df["P (mm)"] - p).abs() < 1e-9].iloc[0]
    if grade_col not in row.index:
        raise ValueError(f"Grade column '{grade_col}' not found in table.")
    return float(row[grade_col]) / 1000.0

def resolve_from_range_grade_table(df: pd.DataFrame, d_nom: float, P: float, grade: int, value_col: str) -> float:
    over = df["Basic major diameter over (mm)"].astype(float)
    upto = df["up to and including (mm)"].astype(float)
    base = (over < d_nom) & (d_nom <= upto) & (df["Grade"].astype(int) == int(grade))
    mask = base & ((df["P (mm)"].astype(float) - float(P)).abs() < 1e-9)
    sub = df.loc[mask]
    if sub.empty:
        cand = df.loc[base].copy()
        if cand.empty:
            raise ValueError(f"No match for d={d_nom}, P={P}, grade={grade}.")
        cand["__pitch_diff__"] = (cand["P (mm)"].astype(float) - float(P)).abs()
        sub = cand.sort_values("__pitch_diff__").head(1)
    return float(sub.iloc[0][value_col]) / 1000.0

def calc_limits(
    d_nom: float, P: float, int_pos: str, int_TD2: int, int_TD1: int,
    ext_pos: str, ext_Td2: int, ext_Td: int,
    fdev, td1_int, td_ext_maj, td2_int, td2_ext, rmin_tbl,
):
    # Deviations & tolerances (mm)
    EI  = resolve_internal_EI(fdev, P, int_pos)
    es  = resolve_external_es(fdev, P, ext_pos)
    TD1 = resolve_from_grade_table(td1_int, P, f"Grade {int_TD1}")
    Td  = resolve_from_grade_table(td_ext_maj, P, f"Grade {ext_Td}")   # fixed
    TD2 = resolve_from_range_grade_table(td2_int, d_nom, P, int_TD2, "TD2 (µm)")
    Td2 = resolve_from_range_grade_table(td2_ext, d_nom, P, ext_Td2, "Td2 (µm)")

    # Geometry
    rmin_col = _find_rmin_col(rmin_tbl)
    rrow = rmin_tbl.loc[(rmin_tbl["P (mm)"].astype(float) - P).abs() < 1e-9]
    Rmin = float(rrow.iloc[0][rmin_col]) if (rmin_col and not rrow.empty) else P / 8.0
    H = (math.sqrt(3.0) / 2.0) * P

    # Basics
    d = D = d_nom
    d2 = d - (H * 0.75)
    D2 = D - (H * 0.75)
    d1 = d - (H * 1.25)
    D1 = D - (H * 1.25)

    # y, z (external minor)
    arg = 1.0 - (Td2 / (4.0 * Rmin)) if Rmin > 0 else 1.0
    arg = min(1.0, max(-1.0, arg))
    y = Rmin * (1.0 - math.cos(math.pi/3.0 - math.acos(arg)))
    z = H/4.0 + Td2/2.0 - Rmin

    # Externals
    d_max = d + es;           d_min = d_max - Td
    d2_max = d2 + es;         d2_min = d2_max - Td2
    d1_max = d1 + es - 2*y;   d1_min = d1 + es - 2*z

    # Internals
    D_min = D + EI
    D2_min = D2 + EI;  D2_max = D2_min + TD2
    D1_min = D1 + EI;  D1_max = D1_min + TD1

    return {
        "dev_tol": {"EI": EI, "es": es, "TD1": TD1, "TD2": TD2, "Td": Td, "Td2": Td2},
        "geo": {"H": H, "Rmin": Rmin, "y": y, "z": z},
        "basic": {"external": {"d": d, "d2": d2, "d1": d1},
                  "internal": {"D": D, "D2": D2, "D1": D1}},
        "limits": {
            "external": {"d_max": d_max, "d_min": d_min,
                         "d2_max": d2_max, "d2_min": d2_min,
                         "d1_max": d1_max, "d1_min": d1_min},
            "internal": {"D_min": D_min,
                         "D2_max": D2_max, "D2_min": D2_min,
                         "D1_max": D1_max, "D1_min": D1_min}
        }
    }

# ---------- Engagement & Stripping (YOUR formulas; n := 1/P) ----------
def compute_engagement_and_stripping(calc: dict, L_eng: float, material: dict, design: dict) -> dict:
    P     = float(design.get("P"))
    d_nom = float(design.get("d_nom"))
    lim   = calc["limits"]

    D1_max = float(lim["internal"]["D1_max"])
    d2_min = float(lim["external"]["d2_min"])
    D2_max = float(lim["internal"]["D2_max"])
    d_min  = float(lim["external"]["d_min"])

    S_ub = float(material.get("S_ub"))
    S_un = float(material.get("S_un"))
    S_yb = float(material.get("S_yb"))
    S_yn = float(material.get("S_yn"))
    F_ax = float(design.get("F_axial", 0.0))

    if S_ub <= 690.0:
        At = (math.pi/4.0) * (d_nom - 0.9382*P)**2
        At_formula = "At1 = (π/4)·(d − 0.9382·P)²  [S_ub ≤ 690 MPa]"
    else:
        At = math.pi * ((d2_min/2.0) - 0.16238*P)**2
        At_formula = "At = π·((d2_min/2) − 0.16238·P)²  [S_ub > 690 MPa]"

    A_sn_per = math.pi * (1.0/P) * d_min  * ( P/2.0 + 0.57735 * (d_min  - D2_max) )
    A_sb_per = math.pi * (1.0/P) * D1_max * ( P/2.0 + 0.57735 * (d2_min - D1_max) )
    A_sn_per = max(A_sn_per, 0.0)
    A_sb_per = max(A_sb_per, 0.0)

    denom_Le1 = math.pi * D1_max * ( 0.5 + 0.57735 * (1.0/P) * (d2_min - D1_max) )
    Le1 = (2.0 * At / denom_Le1) if denom_Le1 > 0 else float("inf")

    J   = (A_sb_per * S_ub) / (A_sn_per * S_un) if (A_sn_per > 0 and S_un > 0) else float("inf")
    Le2 = max(1.0, J) * Le1

    Asn = A_sn_per * L_eng
    Asb = A_sb_per * L_eng

    Fn  = Asn * 0.577 * S_yn
    Fb  = Asb * 0.577 * S_yb
    Fy  = At  * S_yb

    capacities = {
        "Internal thread stripping (nut/tapping)": Fn,
        "External thread stripping (bolt)": Fb,
        "Bolt yielding": Fy
    }
    governing_mode = min(capacities, key=capacities.get)
    F_capacity = capacities[governing_mode]
    utilization = (F_ax / F_capacity) * 100 if F_capacity > 0 else float("inf")

    rows = [
        ("Tensile stress area selection",                           "—", At_formula),
        ("Tensile stress area of bolt",                             "A_t [mm²]", At),
        ("Shear area of the internal "
        "thread (Tapping/nut) per unit length",                     "A_sn' [mm²]", A_sn_per),
        ("Shear area of the external "
        "thread (bolt) per unit length",                            "A_sb' [mm²]", A_sb_per),
        ("Equal strength engagement length",                        "L_e1 [mm]", Le1),
        ("Factor J",                                                "J", J),
        ("Min engagement length to avoid internal thread stripping","L_e [mm]", Le2),
        ("Actual engagement length provided",                       "L_ea [mm]", L_eng),
        ("Shear area at actual engagement (internal)",              "A_sn [mm²]", Asn),
        ("Shear area at actual engagement (external)",              "A_sb [mm²]", Asb),
        ("Nut/tapping thread stripping force",                      "F_n [N]", Fn),
        ("Bolt thread stripping force",                             "F_b [N]", Fb),
        ("Bolt yielding force",                                     "F_y [N]", Fy),
        ("Governing mode of failure ",                              "—", governing_mode),
        ("Capacity at Actual engagement length",                    "F_capacity [N]", F_capacity),
        ("Utilization",                                             "F/F_capacity [%]", utilization),
    ]
    df_detail = pd.DataFrame(rows, columns=["Parameter", "Symbol (unit)", "Value"])

    return {
        "status": "ok",
        "L_min_bolt": None,
        "L_min_nut": Le2,
        "governing_mode": governing_mode,
        "capacity_at_L": F_capacity,
        "utilization": utilization,
        "table": df_detail
    }

# ---------- Load bundled workbook ----------
try:
    fdev, td1_int, td_ext_maj, td2_int, td2_ext, rmin_tbl = load_tables_from_file(DEFAULT_XLSX)
except Exception as e:
    st.error(f"Failed to load bundled Excel: {e}")
    st.stop()

# =====================================================================
#                               TABS
# =====================================================================

# PITCH dropdown options (exact list you provided)
PITCH_OPTIONS = [
    0.2, 0.25, 0.3, 0.35, 0.4, 0.45, 0.5,
    0.6, 0.7, 0.75, 0.8, 1.0, 1.25, 1.5,
    1.75, 2.0, 2.5, 3.0, 3.5, 4.0, 4.5,
    5.0, 5.5, 6.0, 8.0
]

tab_limits, tab_eng = st.tabs(["① Thread Limits", "② Engagement & Stripping"])

# --------------------------- TAB ①: THREAD LIMITS --------------------
with tab_limits:
    left, right = st.columns([1.0, 2.0], gap="large")
    with left:
        st.markdown("#### Inputs")
        with st.form("limits_form", clear_on_submit=False):
            d_nom = st.number_input("Nominal diameter **d** (mm)", min_value=0.1, step=0.1, value=20.0, format="%.4f", key="d_nom")
            # PITCH as DROPDOWN (selectbox) instead of free number input
            P = st.selectbox("Pitch **P** (mm)", options=PITCH_OPTIONS, index=PITCH_OPTIONS.index(2.5) if 2.5 in PITCH_OPTIONS else 0, key="P")
            int_pos = st.selectbox("Internal position (G/H)", options=["G","H"], index=1, key="int_pos")
            int_TD2 = st.selectbox("Internal pitch grade **TD2**", options=[4,5,6,7,8], index=2, key="int_TD2")
            int_TD1 = st.selectbox("Internal minor grade **TD1**", options=[4,5,6,7,8], index=2, key="int_TD1")
            ext_pos = st.selectbox("External position (e/f/g/h)", options=["e","f","g","h"], index=2, key="ext_pos")
            ext_Td2 = st.selectbox("External pitch grade **Td2**", options=[3,4,5,6,7,8,9], index=3, key="ext_Td2")
            ext_Td  = st.selectbox("External major grade **Td**",  options=[4,6,8], index=1, key="ext_Td")
            submitted_limits = st.form_submit_button("Calculate thread limits")

        if submitted_limits:
            try:
                calc = calc_limits(
                    d_nom, float(P), int_pos, int_TD2, int_TD1, ext_pos, ext_Td2, ext_Td,
                    fdev, td1_int, td_ext_maj, td2_int, td2_ext, rmin_tbl
                )
                st.session_state["limits_calc"] = calc
                st.success("Thread limits calculated successfully.")
            except Exception as e:
                st.error(f"{type(e).__name__}: {e}")

    with right:
        st.markdown("#### Results")
        if "limits_calc" in st.session_state:
            calc = st.session_state["limits_calc"]
            dev = calc["dev_tol"]; basic = calc["basic"]; lim = calc["limits"]

            # Deviations & Tolerances
            df_dev = pd.DataFrame([
                ("Fundamental deviation (internal)",  "EI",   dev["EI"], "mm"),
                ("Fundamental deviation (external)",  "es",   dev["es"], "mm"),
                ("Minor dia tolerance (nut)",         "TD1",  dev["TD1"], "mm"),
                ("Pitch dia tolerance (nut)",         "TD2",  dev["TD2"], "mm"),
                ("Major dia tolerance (bolt)",        "Td",   dev["Td"], "mm"),
                ("Pitch dia tolerance (bolt)",        "Td2",  dev["Td2"], "mm"),
            ], columns=["Name", "Symbol", "Value", "Unit"])

            # Basic diameters
            df_basic_ext = pd.DataFrame([
                ("Basic major (external)", "d",  basic["external"]["d"],  "mm"),
                ("Basic pitch (external)", "d2", basic["external"]["d2"], "mm"),
                ("Basic minor (external)", "d1", basic["external"]["d1"], "mm"),
            ], columns=["Name", "Symbol", "Value", "Unit"])
            df_basic_int = pd.DataFrame([
                ("Basic major (internal)", "D",  basic["internal"]["D"],  "mm"),
                ("Basic pitch (internal)", "D2", basic["internal"]["D2"], "mm"),
                ("Basic minor (internal)", "D1", basic["internal"]["D1"], "mm"),
            ], columns=["Name", "Symbol", "Value", "Unit"])

            # Limits
            df_lim_ext = pd.DataFrame([
                ("Major diameter (max)", "d_max",  lim["external"]["d_max"],  "mm"),
                ("Major diameter (min)", "d_min",  lim["external"]["d_min"],  "mm"),
                ("Pitch diameter (max)", "d2_max", lim["external"]["d2_max"], "mm"),
                ("Pitch diameter (min)", "d2_min", lim["external"]["d2_min"], "mm"),
                ("Minor diameter (max)", "d1_max", lim["external"]["d1_max"], "mm"),
                ("Minor diameter (min)", "d1_min", lim["external"]["d1_min"], "mm"),
            ], columns=["Name", "Symbol", "Value", "Unit"])
            df_lim_int = pd.DataFrame([
                ("Major diameter (min) – only", "D_min",  lim["internal"]["D_min"],  "mm"),
                ("Pitch diameter (max)",        "D2_max", lim["internal"]["D2_max"], "mm"),
                ("Pitch diameter (min)",        "D2_min", lim["internal"]["D2_min"], "mm"),
                ("Minor diameter (max)",        "D1_max", lim["internal"]["D1_max"], "mm"),
                ("Minor diameter (min)",        "D1_min", lim["internal"]["D1_min"], "mm"),
            ], columns=["Name", "Symbol", "Value", "Unit"])

            st.markdown("**Deviations & Tolerances**")
            st.dataframe(df_dev, use_container_width=True)

            # NOTE: Geometry table intentionally removed per your request.

            c1, c2 = st.columns(2, gap="large")
            with c1:
                st.markdown("**Basic diameters – External (mm)**")
                st.dataframe(df_basic_ext, use_container_width=True)
            with c2:
                st.markdown("**Basic diameters – Internal (mm)**")
                st.dataframe(df_basic_int, use_container_width=True)

            c3, c4 = st.columns(2, gap="large")
            with c3:
                st.markdown("**External thread limits (mm)**")
                st.dataframe(df_lim_ext, use_container_width=True)
            with c4:
                st.markdown("**Internal thread limits (mm)**")
                st.dataframe(df_lim_int, use_container_width=True)
        else:
            st.info("Enter inputs on the left, then click **Calculate thread limits**.")

# --------------------- TAB ②: ENGAGEMENT & STRIPPING ------------------
with tab_eng:
    left2, right2 = st.columns([1.0, 2.0], gap="large")
    with left2:
        st.markdown("#### Inputs")
        with st.form("eng_form", clear_on_submit=False):
            L_eng = st.number_input("Provided engagement length **Lₑₐ** (mm)", min_value=0.0, value=10.0, step=0.1, format="%.4f", key="L_eng")
            F_axial  = st.number_input("Applied axial load (optional) **F** (N)", min_value=0.0, value=0.0, step=100.0, format="%.3f", key="F_axial")
            st.markdown("**Material strengths** (MPa)")
            S_ub = st.number_input("S₍ub₎ – tensile (external/bolt) [MPa]", min_value=0.0, value=862.0, step=10.0, format="%.3f", key="S_ub")
            S_un = st.number_input("S₍un₎ – tensile (internal/nut) [MPa]",  min_value=0.0, value=483.0, step=10.0, format="%.3f", key="S_un")
            S_yb = st.number_input("S₍yb₎ – yield (external/bolt) [MPa]",   min_value=0.0, value=724.0, step=10.0, format="%.3f", key="S_yb")
            S_yn = st.number_input("S₍yn₎ – yield (internal/nut) [MPa]",    min_value=0.0, value=205.0, step=10.0, format="%.3f", key="S_yn")
            submitted_eng = st.form_submit_button("Calculate engagement & stripping")

        if submitted_eng:
            if "limits_calc" not in st.session_state:
                st.warning("Please calculate **Thread Limits** in Tab ① first.")
            else:
                material = {"S_ub": S_ub, "S_un": S_un, "S_yb": S_yb, "S_yn": S_yn}
                design_extra = {"F_axial": F_axial,
                                "d_nom": st.session_state.get("d_nom", 20.0),
                                "P":     float(st.session_state.get("P", 2.5))}
                res = compute_engagement_and_stripping(st.session_state["limits_calc"], L_eng, material, design_extra)
                st.session_state["eng_result"] = res
                st.success("Stripping and engagement results computed.")

    with right2:
        st.markdown("#### Results")
        if "eng_result" in st.session_state and "limits_calc" in st.session_state:
            res = st.session_state["eng_result"]
            summary = []
            if res.get("L_min_nut") is not None:
                summary.append(("Minimum engagement length to avoid internal thread stripping", "L_e [mm]", res["L_min_nut"]))
            summary.append(("Governing failure mode", "  ", res["governing_mode"]))
            summary.append(("Capacity at provided engagement length in kN", "F_capacity [kN]", res["capacity_at_L"]/1000.0))
            summary.append(("Capacity at provided engagement length in tonne", "F_capacity [tonne‑f]", (res["capacity_at_L"]/1000.0)/9.80665))
            summary.append(("Utilization of capacity ", "utilization [%]", res["utilization"]))
            df_sum = pd.DataFrame(summary, columns=["Parameter","Symbol (unit)","Value"])
            st.dataframe(df_sum.style.format({"Value": _fmt_mixed2}), use_container_width=True)

            st.markdown("**Detailed calculations**")
            df_det = res["table"].copy()
            st.dataframe(df_det.style.format({"Value": _fmt_mixed2}), use_container_width=True)

            # ----- PDF Report -----
            if REPORTLAB_AVAILABLE:
                def _build_pdf(limits, eng, inputs_limits, inputs_eng) -> bytes:
                    buffer = io.BytesIO()
                    doc = SimpleDocTemplate(buffer, pagesize=A4,
                                            leftMargin=18*mm, rightMargin=18*mm,
                                            topMargin=16*mm, bottomMargin=16*mm)

                    base = getSampleStyleSheet()
                    SS_H1    = ParagraphStyle(name="SS_H1",    parent=base["Heading1"], fontSize=16, leading=19, spaceAfter=10)
                    SS_H2    = ParagraphStyle(name="SS_H2",    parent=base["Heading2"], fontSize=13, leading=16, spaceAfter=6, spaceBefore=8)
                    SS_SMALL = ParagraphStyle(name="SS_SMALL", parent=base["Normal"],   fontSize=9,  leading=11)

                    elements = []
                    title = "ISO Metric Thread Limits & Thread Stripping Report"
                    subtitle = f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}  |Kirloskar Brothers Limited"
                    elements.append(Paragraph(title, SS_H1))
                    elements.append(Paragraph(subtitle, SS_SMALL))
                    elements.append(Spacer(1, 6))

                    # Inputs (Limits)
                    elements.append(Paragraph("1) Inputs (Limits Calculator)", SS_H2))
                    tbl1 = [
                        ["Parameter", "Symbol", "Value", "Unit"],
                        ["Nominal diameter", "d", f"{inputs_limits['d_nom']:.4f}", "mm"],
                        ["Pitch", "P", f"{inputs_limits['P']:.4f}", "mm"],
                        ["Internal position", "—", inputs_limits['int_pos'], "—"],
                        ["Internal grades", "TD2, TD1", f"{inputs_limits['int_TD2']}, {inputs_limits['int_TD1']}", "—"],
                        ["External position", "—", inputs_limits['ext_pos'], "—"],
                        ["External grades", "Td2, Td", f"{inputs_limits['ext_Td2']}, {inputs_limits['ext_Td']}", "—"],
                    ]
                    t1 = Table(tbl1, hAlign="LEFT", colWidths=[55*mm, 22*mm, 50*mm, 20*mm])
                    t1.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.3,colors.grey),
                                            ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
                                            ("FONT",(0,0),(-1,0),"Helvetica-Bold")]))
                    elements.append(t1)

                    # Key Results (Limits) — keep geometry in PDF
                    elements.append(Spacer(1, 6))
                    elements.append(Paragraph("2) Key Results (Limits)", SS_H2))
                    dev = limits["dev_tol"]; geo = limits["geo"]; lims = limits["limits"]
                    tbl2 = [
                        ["Section", "Name", "Symbol", "Value", "Unit"],
                        ["Deviations", "Fundamental dev. (internal)", "EI", f"{dev['EI']:.6f}", "mm"],
                        ["Deviations", "Fundamental dev. (external)", "es", f"{dev['es']:.6f}", "mm"],
                        ["Tolerances", "TD1 (nut minor)", "TD1", f"{dev['TD1']:.6f}", "mm"],
                        ["Tolerances", "TD2 (nut pitch)", "TD2", f"{dev['TD2']:.6f}", "mm"],
                        ["Tolerances", "Td (bolt major)", "Td", f"{dev['Td']:.6f}", "mm"],
                        ["Tolerances", "Td2 (bolt pitch)", "Td2", f"{dev['Td2']:.6f}", "mm"],
                        ["Geometry", "H", "H", f"{geo['H']:.9f}", "mm"],
                        ["Geometry", "Rmin", "Rmin", f"{geo['Rmin']:.9f}", "mm"],
                        ["Geometry", "y", "y", f"{geo['y']:.9f}", "mm"],
                        ["Geometry", "z", "z", f"{geo['z']:.9f}", "mm"],
                    ]
                    t2 = Table(tbl2, hAlign="LEFT", colWidths=[26*mm, 58*mm, 20*mm, 35*mm, 18*mm])
                    t2.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.3,colors.grey),
                                            ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
                                            ("FONT",(0,0),(-1,0),"Helvetica-Bold")]))
                    elements.append(t2)

                    # Engagement Inputs
                    elements.append(Spacer(1, 8))
                    elements.append(Paragraph("3) Inputs (Engagement & Stripping)", SS_H2))
                    tbl3 = [
                        ["Parameter", "Symbol", "Value", "Unit"],
                        ["Engagement length", "L_e", f"{inputs_eng['L_e']:.4f}", "mm"],
                        ["Applied load (optional)", "F", f"{inputs_eng['F_ax']:.2f}", "N"],
                        ["S_ub", "—", f"{inputs_eng['S_ub']:.2f}", "MPa"],
                        ["S_un", "—", f"{inputs_eng['S_un']:.2f}", "MPa"],
                        ["S_yb", "—", f"{inputs_eng['S_yb']:.2f}", "MPa"],
                        ["S_yn", "—", f"{inputs_eng['S_yn']:.2f}", "MPa"],
                    ]
                    t3 = Table(tbl3, hAlign="LEFT", colWidths=[55*mm, 22*mm, 45*mm, 20*mm])
                    t3.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.3,colors.grey),
                                            ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
                                            ("FONT",(0,0),(-1,0),"Helvetica-Bold")]))
                    elements.append(t3)

                    # Formulas
                    elements.append(Spacer(1, 6))
                    elements.append(Paragraph("4) Formulas Used", SS_H2))
                    formulas = [
                        "Tensile stress area of bolt (by S_ub):",
                        "• If S_ub ≤ 690 MPa:  A_t = (π/4)·(d − 0.9382·P)^2",
                        "• If S_ub >  690 MPa: A_t = π·((d2_min/2) − 0.16238·P)^2",
                        "Per‑unit shear areas (n := 1/P):",
                        "• A_sn' = π·(1/P)·d_min·( P/2 + 0.57735·(d_min − D2_max) )",
                        "• A_sb' = π·(1/P)·D1_max·( P/2 + 0.57735·(d2_min − D1_max) )",
                        "Equal‑strength engagement:",
                        "• L_e1 = 2·A_t / [ π·D1_max·( 0.5 + 0.57735·(1/P)·(d2_min − D1_max) ) ]",
                        "Factor J and internal strip criterion:",
                        "• J = (A_sb'·S_ub) / (A_sn'·S_un),   L_e2 = max(1, J)·L_e1",
                        "Actual engagement:",
                        "• A_sn = A_sn'·L_e,   A_sb = A_sb'·L_e",
                        "Stripping / yielding forces:",
                        "• F_n = A_sn·0.577·S_yn,   F_b = A_sb·0.577·S_yb,   F_y = A_t·S_yb",
                    ]
                    for line in formulas:
                        elements.append(Paragraph(line, SS_SMALL))

                    # Engagement results
                    elements.append(Spacer(1, 8))
                    elements.append(Paragraph("5) Engagement & Stripping Results", SS_H2))
                    eng_tbl = [["Parameter", "Symbol (unit)", "Value"]]
                    for _, row in eng["table"].iterrows():
                        name = str(row["Parameter"]); sym  = str(row["Symbol (unit)"]); val  = row["Value"]
                        try:
                            val_fmt = f"{float(val):.2f}"
                        except Exception:
                            val_fmt = str(val)
                        eng_tbl.append([name, sym, val_fmt])
                    t4 = Table(eng_tbl, hAlign="LEFT", colWidths=[70*mm, 40*mm, 50*mm])
                    t4.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.3,colors.grey),
                                            ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
                                            ("FONT",(0,0),(-1,0),"Helvetica-Bold")]))
                    elements.append(t4)

                    elements.append(Spacer(1, 10))
                    elements.append(Paragraph("Created by Shubham Shinde|Kirloskar Brothers Limited", SS_SMALL))

                    doc.build(elements)
                    pdf = buffer.getvalue()
                    buffer.close()
                    return pdf

                limits_calc = st.session_state["limits_calc"]
                inputs_limits = {
                    "d_nom": st.session_state.get("d_nom", 20.0),
                    "P": float(st.session_state.get("P", 2.5)),
                    "int_pos": st.session_state.get("int_pos","H"),
                    "int_TD2": st.session_state.get("int_TD2",6),
                    "int_TD1": st.session_state.get("int_TD1",6),
                    "ext_pos": st.session_state.get("ext_pos","g"),
                    "ext_Td2": st.session_state.get("ext_Td2",6),
                    "ext_Td":  st.session_state.get("ext_Td",6),
                }
                inputs_eng = {
                    "L_e": st.session_state.get("L_eng", 10.0),
                    "F_ax": st.session_state.get("F_axial", 0.0),
                    "S_ub": st.session_state.get("S_ub", 862.0),
                    "S_un": st.session_state.get("S_un", 483.0),
                    "S_yb": st.session_state.get("S_yb", 724.0),
                    "S_yn": st.session_state.get("S_yn", 205.0),
                }
                pdf_bytes = _build_pdf(limits_calc, res, inputs_limits, inputs_eng)
                st.download_button("📄 Download PDF report", data=pdf_bytes,
                                   file_name="Thread_Report.pdf", mime="application/pdf")
            else:
                st.info("PDF export requires the 'reportlab' package. Install it with:  pip install reportlab")
        else:
            st.info("Enter inputs on the left, then click **Calculate engagement & stripping**.")

# ---------- Footer ----------
st.markdown(
    "<hr style='margin-top:2rem;margin-bottom:0.5rem;'>"
    "<div style='text-align:center;font-size:0.95rem;'>"
    "Created by <b>Shubham Shinde</b>|Kirloskar Brothers Limited"
    "</div>",
    unsafe_allow_html=True
)