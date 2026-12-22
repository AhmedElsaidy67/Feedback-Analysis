import io
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.patches as patches
from matplotlib.patches import Patch
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from shared_utils import save_master_roster

# ==============================================================================
# CONSTANTS & NORMALIZATION MAPS
# ==============================================================================
COUNTRY_NORM_MAP = {
    "土耳其": "Turkey", "turkey": "Turkey",
    "菲律宾": "Philippines", "philippines": "Philippines",
    "马来西亚": "Malaysia", "malaysia": "Malaysia", "malayan west...": "Malaysia",
    "埃及": "Egypt", "egypt": "Egypt",
    "南非": "South Africa", "south africa": "South Africa",
    "中国香港": "Hong Kong, China", "hong kong, china": "Hong Kong, China",
    "沙特阿拉伯": "Saudi Arabia", "saudi arabia": "Saudi Arabia",
    "意大利": "Italy", "italy": "Italy",
    "印度尼西亚": "Indonesia", "indonesia": "Indonesia",
    "阿拉伯联合酋长国": "UAE", "united arab emirates": "UAE", "uae": "UAE",
    "俄罗斯": "Russia", "russia": "Russia",
    "泰国": "Thailand", "thailand": "Thailand",
    "新加坡": "Singapore", "singapore": "Singapore",
    "德国": "Germany", "germany": "Germany",
    "科威特": "Kuwait", "kuwait": "Kuwait",
    "日本": "Japan", "japan": "Japan",
    "墨西哥": "Mexico", "mexico": "Mexico",
    "保加利亚": "Bulgaria", "bulgaria": "Bulgaria",
    "瑞典": "Sweden", "sweden": "Sweden",
    "法国": "France", "france": "France",
    "希腊": "Greece", "greece": "Greece",
    "波兰": "Poland", "poland": "Poland",
    "哥伦比亚": "Colombia", "colombia": "Colombia",
    "奥地利": "Austria", "austria": "Austria",
    "芬兰": "Finland", "finland": "Finland",
    "卡塔尔": "Qatar", "qatar": "Qatar",
    "西班牙": "Spain", "spain": "Spain",
    "爱沙尼亚": "Estonia", "estonia": "Estonia",
    "捷克": "Czech Republic", "czech republic": "Czech Republic",
    "克罗地亚": "Croatia", "croatia": "Croatia",
    "毛里求斯": "Mauritius", "mauritius": "Mauritius",
    "挪威": "Norway", "norway": "Norway",
    "斯洛伐克": "Slovakia", "slovakia": "Slovakia",
}

DEFAULT_MEA_COUNTRIES = ["Egypt", "South Africa", "Saudi Arabia", "UAE", "Kuwait", "Qatar"]
DEFAULT_CAIRO_SITES = ["Etisal Cairo", "HUAWEI-EG"]

# Teams matching these keywords do not directly handle customers and are excluded by default
NON_CUSTOMER_LOB_KEYWORDS = [
    "quality", "qa", "training", "trainer", "supervisor", "wfm", "workforce", "admin", "management"
]


def is_non_customer_facing_lob(lob_name):
    s = str(lob_name).strip().lower()
    return any(k in s for k in NON_CUSTOMER_LOB_KEYWORDS)


def normalize_country(val):
    if pd.isna(val):
        return "Unknown"
    s = str(val).strip()
    return COUNTRY_NORM_MAP.get(s, COUNTRY_NORM_MAP.get(s.lower(), s))


def _fmt_pct(val, na="N/A"):
    if val is None or pd.isna(val):
        return na
    return f"{float(val):.1f}%"


def parse_rating_score(val):
    """
    Maps raw satisfaction values from Voice/CCDesk, Chat/Hoss, or Detail sheet into integer 1..5 or None:
      5 -> Very satisfied. / 5 / 5.0
      4 -> Satisfactory / Satisfied / 4 / 4.0
      3 -> Normal / Neutral / 3 / 3.0
      2 -> Unsatisfactory / Dissatisfied / 2 / 2.0
      1 -> Very unsatisfied. / Very dissatisfied / 1 / 1.0
      None -> 0, SOURCE IS NULL, blank, NaN, SNULL
    """
    if pd.isna(val):
        return None
    s = str(val).strip().lower()
    if s in ["", "0", "0.0", "source is null", "snull", "nan", "null", "none", "-", "源为空"]:
        return None
    if s in ["5", "5.0", "very satisfied.", "very satisfied", "非常满意"]:
        return 5
    if s in ["4", "4.0", "satisfactory", "satisfied", "satisfied.", "满意"]:
        return 4
    if s in ["3", "3.0", "normal", "normal.", "neutral", "一般"]:
        return 3
    if s in ["2", "2.0", "unsatisfactory", "dissatisfied", "unsatisfied", "不满意"]:
        return 2
    if s in ["1", "1.0", "very unsatisfied.", "very unsatisfied", "very dissatisfied", "very dissatisfied.", "非常不满意"]:
        return 1
    try:
        f = float(s)
        if f in [1.0, 2.0, 3.0, 4.0, 5.0]:
            return int(f)
    except Exception:
        pass
    return None


def score_to_label(score):
    if pd.isna(score):
        return "No Response"
    try:
        sc = int(score)
    except Exception:
        return "No Response"
    return {
        5: "5 - Very Satisfied",
        4: "4 - Satisfied",
        3: "3 - Normal",
        2: "2 - Unsatisfactory",
        1: "1 - Very Unsatisfied",
    }.get(sc, "No Response")


def classify_solved(val):
    if pd.isna(val):
        return "No Response"
    s = str(val).strip().lower()
    if s in ["", "0", "0.0", "source is null", "snull", "nan", "null", "none", "-", "源为空"]:
        return "No Response"
    if s in ["y", "yes", "solved", "resolved", "true", "1", "是"]:
        return "Solved"
    if s in ["n", "no", "not solved", "unresolved", "false", "否"]:
        return "Not Solved"
    return "No Response"


def calc_channel_satisfaction_metrics(df_sub, is_hotline=False):
    """
    Computes exact satisfaction & resolution KPIs:
    - Hotline (Voice): NSS = (Count(5) - Count(3,2,1)) / Total Rated * 100
    - Online (Non-Voice): CSAT = (Count(5) + Count(4)) / Total Rated * 100 (also computes NSS for reference)
    - Solved Rate = Solved / (Solved + Not Solved) * 100
    """
    total_tickets = len(df_sub)
    matched = int(df_sub["Survey_Matched"].sum()) if "Survey_Matched" in df_sub.columns else total_tickets
    rated_sat = df_sub[df_sub["Sat_Score"].notna()]
    rated_sol = df_sub[df_sub["Solved_Cat"] != "No Response"]

    n_sat = len(rated_sat)
    c5 = int((rated_sat["Sat_Score"] == 5).sum())
    c4 = int((rated_sat["Sat_Score"] == 4).sum())
    c3 = int((rated_sat["Sat_Score"] == 3).sum())
    c2 = int((rated_sat["Sat_Score"] == 2).sum())
    c1 = int((rated_sat["Sat_Score"] == 1).sum())
    c321 = c3 + c2 + c1

    nss_pct = round((c5 - c321) / n_sat * 100, 1) if n_sat > 0 else None
    csat_pct = round((c5 + c4) / n_sat * 100, 1) if n_sat > 0 else None

    n_sol = len(rated_sol)
    sol_yes = int((rated_sol["Solved_Cat"] == "Solved").sum())
    sol_no = int((rated_sol["Solved_Cat"] == "Not Solved").sum())
    sol_pct = round(sol_yes / n_sol * 100, 1) if n_sol > 0 else None

    denom_resp = matched if matched > 0 else total_tickets
    resp_rate = round(n_sat / denom_resp * 100, 1) if denom_resp > 0 else 0.0

    return {
        "Total_Tickets": total_tickets,
        "Matched": matched,
        "Rated_Sat": n_sat,
        "Score_5": c5,
        "Score_4": c4,
        "Score_3": c3,
        "Score_2": c2,
        "Score_1": c1,
        "Score_321": c321,
        "NSS_%": nss_pct,
        "CSAT_%": csat_pct,
        "Primary_Score_%": nss_pct if is_hotline else csat_pct,
        "Primary_Metric_Name": "NSS %" if is_hotline else "CSAT %",
        "Rated_Solved": n_sol,
        "Solved_Yes": sol_yes,
        "Solved_No": sol_no,
        "Solved_%": sol_pct,
        "Survey_Rate_%": resp_rate,
    }


def _find_col(columns, candidates):
    cols_map = {str(c).strip().lower(): c for c in columns}
    # 1. Exact case-insensitive match first
    for cand in candidates:
        cl = cand.strip().lower()
        if cl in cols_map:
            return cols_map[cl]
    # 2. Substring match (only for candidates with length >= 3 to prevent false matches)
    for cand in candidates:
        cl = cand.strip().lower()
        if len(cl) < 3:
            continue
        for col in columns:
            if cl in str(col).strip().lower():
                return col
    return None


def _read_uploaded_table(uploaded_file, mode="generic"):
    """
    Intelligently loads the right sheet from uploaded Voice/CCDesk or Chat/Hoss Excel/CSV files.
    Returns (DataFrame, sheet_name) or (None, None).
    """
    if uploaded_file is None:
        return None, None
    fname = getattr(uploaded_file, "name", str(uploaded_file))
    if fname.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file), "CSV"

    xls = pd.ExcelFile(uploaded_file)
    sheet_names = xls.sheet_names
    if len(sheet_names) == 1:
        return pd.read_excel(xls, sheet_name=sheet_names[0]), sheet_names[0]

    best_sheet = None
    best_score = -1

    for s in sheet_names:
        sl = s.strip().lower()
        try:
            hdr_cols = list(pd.read_excel(xls, sheet_name=s, nrows=2).columns)
        except Exception:
            continue
        score = 0
        if mode == "online":
            if any(bad in sl for bad in ["top tag", "pivot", "summary", "chart"]):
                score -= 50
            if _find_col(hdr_cols, ["Conversation ID", "Session ID", "Work Order Number", "工单号"]):
                score += 20
            if _find_col(hdr_cols, ["C-Sat", "C-SAT", "CSAT", "Satisfaction", "Rating", "Score", "满意度"]):
                score += 20
            if _find_col(hdr_cols, ["FCR", "Resolved or Not", "Solved or not"]):
                score += 10
            if "fcr" in sl and ("c-sat" in sl or "csat" in sl):
                score += 15
            elif "hoss" in sl:
                score += 12
            elif "platform" in [str(c).strip().lower() for c in hdr_cols]:
                score += 5
        elif mode == "hotline":
            if _find_col(hdr_cols, ["ON Number", "Work Order Number", "工单号", "Order No."]):
                score += 20
            if _find_col(hdr_cols, ["Sat.of Finally Hotline", "Sat.questionnaire.hotline", "Satisfaction", "Hotline Satisfaction", "满意度"]):
                score += 20
            if any(k in sl for k in ["ccdesk", "hotline", "voice", "ticket", "sheet1"]):
                score += 10
        else:
            score = len(hdr_cols)

        if score > best_score:
            best_score = score
            best_sheet = s

    chosen = best_sheet if best_sheet is not None else sheet_names[0]
    return pd.read_excel(xls, sheet_name=chosen), chosen


def _obj_series(values, index):
    """Creates an explicit object-dtype Series compatible with Pandas 2.x and Pandas 3.0+."""
    return pd.Series(list(values), index=index, dtype="object")


def _merge_obj_col(df, mask, col_name, key_series, lookup_map):
    """Safely updates an object-dtype column for masked rows without triggering Pandas 3.0 LossySetitemError."""
    if not mask.any():
        return
    mapped = key_series.loc[mask].map(lookup_map).astype("object")
    existing = df.loc[mask, col_name].astype("object")
    merged_vals = [m if pd.notna(m) else e for m, e in zip(mapped.tolist(), existing.tolist())]
    df.loc[mask, col_name] = merged_vals


def merge_satisfaction_sources(df_det, df_cc=None, df_hoss=None, effective_only=True):
    """
    Merges Voice/Hotline (Online Service Ticket Details / CCDesk) and Online/Chat
    (Chat Tagging + FCR & C-SAT / Hoss) raw satisfaction tables onto the Video Detail sheet
    using case-insensitive normalized Work Order Number / Conversation ID.
    Fully Pandas 2.x & Pandas 3.0+ dtype-safe.
    """
    df = df_det.copy()
    n_rows = len(df)
    wo_col = _find_col(df.columns, ["Work Order Number", "工单号", "ON Number", "Order No."])
    df["WO_Key"] = df[wo_col].astype(str).str.strip() if wo_col else ""
    df["WO_Key_U"] = df["WO_Key"].str.upper()

    # Existing fallback columns inside detail sheet (always initialized as explicit object dtype!)
    orig_sat_col = _find_col(df.columns, ["Satisfaction", "Sat.of Finally Hotline", "C-Sat", "CSAT", "满意度"])
    orig_sol_col = _find_col(df.columns, ["Solved or not", "Resolved or Not", "Problem solve or not", "FCR", "是否解决"])

    df["Sat_Raw_Final"] = _obj_series(df[orig_sat_col].tolist(), df.index) if orig_sat_col else _obj_series([None] * n_rows, df.index)
    df["Solved_Raw_Final"] = _obj_series(df[orig_sol_col].tolist(), df.index) if orig_sol_col else _obj_series([None] * n_rows, df.index)
    df["Skill_Group_Hoss"] = _obj_series([None] * n_rows, df.index)
    df["Chat_Platform"] = _obj_series([None] * n_rows, df.index)
    df["Voice_Source_Channel"] = _obj_series([None] * n_rows, df.index)
    df["Survey_Effective"] = _obj_series([""] * n_rows, df.index)
    df["Dissat_Reason"] = _obj_series([None] * n_rows, df.index)

    orig_has_val = (
        df["Sat_Raw_Final"].apply(parse_rating_score).notna()
        | (df["Solved_Raw_Final"].apply(classify_solved) != "No Response")
    )
    df["Survey_Matched"] = orig_has_val.astype(bool)
    df["Match_Source"] = _obj_series(["Detail Sheet" if v else "Unmatched" for v in orig_has_val.tolist()], df.index)

    # --------------------------------------------------------------------------
    # 1. Merge Voice / Hotline Sheet (Online Service Ticket Details / CCDesk)
    # --------------------------------------------------------------------------
    if df_cc is not None and len(df_cc) > 0:
        cc = df_cc.copy()
        cc_id_col = _find_col(cc.columns, ["ON Number", "Work Order Number", "工单号", "Order No."])
        cc_sat_col = _find_col(cc.columns, [
            "Sat.of Finally Hotline", "Sat.questionnaire.hotline",
            "Hotline Satisfaction", "Satisfaction", "满意度"
        ])
        cc_sol_col = _find_col(cc.columns, [
            "Hotline survey-Problem solve or not", "Hotline Finally solve or not",
            "Problem solve or not", "Solved or not", "Resolved or Not"
        ])
        cc_eff_col = _find_col(cc.columns, ["Whether the Survey Is Effective", "Survey Is Effective"])
        cc_src_col = _find_col(cc.columns, ["Source of Service Request"])
        cc_rsn_col = _find_col(cc.columns, ["Reason for dissatisfaction"])

        if cc_id_col and (cc_sat_col or cc_sol_col):
            cc["_key_u"] = cc[cc_id_col].astype(str).str.strip().str.upper()
            cc["_eff_str"] = cc[cc_eff_col].astype(str).str.strip().str.upper() if cc_eff_col else ""

            sat_scores = [parse_rating_score(v) for v in cc[cc_sat_col].tolist()] if cc_sat_col else [None] * len(cc)
            sol_cats = [classify_solved(v) for v in cc[cc_sol_col].tolist()] if cc_sol_col else ["No Response"] * len(cc)

            if effective_only and cc_eff_col:
                eff_list = cc["_eff_str"].tolist()
                for i, ev in enumerate(eff_list):
                    if ev in ("N", "NO", "FALSE", "0"):
                        sat_scores[i] = None
                        sol_cats[i] = "No Response"

            cc["_sat_score"] = _obj_series(sat_scores, cc.index)
            cc["_sol_cat"] = _obj_series(sol_cats, cc.index)

            raw_sat_list = cc[cc_sat_col].tolist() if cc_sat_col else [None] * len(cc)
            raw_sol_list = cc[cc_sol_col].tolist() if cc_sol_col else [None] * len(cc)
            cc["_sat_valid_raw"] = _obj_series([r if s is not None else None for r, s in zip(raw_sat_list, sat_scores)], cc.index)
            cc["_sol_valid_raw"] = _obj_series([r if c != "No Response" else None for r, c in zip(raw_sol_list, sol_cats)], cc.index)

            cc["_rank"] = [
                (4 if s is not None else 0) + (2 if c != "No Response" else 0) + (1 if e == "Y" else 0)
                for s, c, e in zip(sat_scores, sol_cats, cc["_eff_str"].tolist())
            ]
            cc_dedup = cc.sort_values("_rank", ascending=False).drop_duplicates(subset=["_key_u"])

            matched_cc_keys = set(cc_dedup["_key_u"].dropna().tolist())
            hot_mask = df["Channel"].isin(["Hotline", "Other"]) & df["WO_Key_U"].isin(matched_cc_keys)

            if hot_mask.any():
                df.loc[hot_mask, "Survey_Matched"] = True
                df.loc[hot_mask, "Match_Source"] = "Hotline Sheet (ON)"

                if cc_sat_col:
                    sat_map = dict(zip(cc_dedup["_key_u"], cc_dedup["_sat_valid_raw"]))
                    _merge_obj_col(df, hot_mask, "Sat_Raw_Final", df["WO_Key_U"], sat_map)
                if cc_sol_col:
                    sol_map = dict(zip(cc_dedup["_key_u"], cc_dedup["_sol_valid_raw"]))
                    _merge_obj_col(df, hot_mask, "Solved_Raw_Final", df["WO_Key_U"], sol_map)
                if cc_eff_col:
                    eff_map = dict(zip(cc_dedup["_key_u"], cc_dedup["_eff_str"]))
                    df.loc[hot_mask, "Survey_Effective"] = [eff_map.get(k, "") or "" for k in df.loc[hot_mask, "WO_Key_U"].tolist()]
                if cc_src_col:
                    src_map = dict(zip(cc_dedup["_key_u"], cc_dedup[cc_src_col]))
                    _merge_obj_col(df, hot_mask, "Voice_Source_Channel", df["WO_Key_U"], src_map)
                if cc_rsn_col:
                    def _clean_rsn(v):
                        if pd.isna(v) or str(v).strip().lower() in ["", "source is null", "snull", "none", "nan"]:
                            return None
                        return str(v).strip()
                    rsn_map = dict(zip(cc_dedup["_key_u"], [_clean_rsn(v) for v in cc_dedup[cc_rsn_col].tolist()]))
                    _merge_obj_col(df, hot_mask, "Dissat_Reason", df["WO_Key_U"], rsn_map)

    # --------------------------------------------------------------------------
    # 2. Merge Online / Chat Sheet (Chat Tagging + FCR & C-SAT / Hoss)
    # --------------------------------------------------------------------------
    if df_hoss is not None and len(df_hoss) > 0:
        hs = df_hoss.copy()
        hs_id_col = _find_col(hs.columns, ["Conversation ID", "Work Order Number", "工单号", "Session ID"])
        hs_sat_col = _find_col(hs.columns, ["C-Sat", "C-SAT", "CSAT", "Satisfaction", "Rating", "Score", "满意度"])
        hs_sol_col = _find_col(hs.columns, ["FCR", "Resolved or Not", "Solved or not", "Problem solve or not"])
        hs_sg_col = _find_col(hs.columns, ["Group", "Skill Group", "Channel account Group", "Team", "Queue"])
        hs_plat_col = _find_col(hs.columns, ["Platform", "Channel"])

        if hs_id_col and (hs_sat_col or hs_sol_col):
            hs["_key_u"] = hs[hs_id_col].astype(str).str.strip().str.upper()

            sat_scores = [parse_rating_score(v) for v in hs[hs_sat_col].tolist()] if hs_sat_col else [None] * len(hs)
            sol_cats = [classify_solved(v) for v in hs[hs_sol_col].tolist()] if hs_sol_col else ["No Response"] * len(hs)

            raw_sat_list = hs[hs_sat_col].tolist() if hs_sat_col else [None] * len(hs)
            raw_sol_list = hs[hs_sol_col].tolist() if hs_sol_col else [None] * len(hs)
            hs["_sat_valid_raw"] = _obj_series([r if s is not None else None for r, s in zip(raw_sat_list, sat_scores)], hs.index)
            hs["_sol_valid_raw"] = _obj_series([r if c != "No Response" else None for r, c in zip(raw_sol_list, sol_cats)], hs.index)

            hs["_rank"] = [
                (4 if s is not None else 0) + (2 if c != "No Response" else 0) + (float(s) * 0.1 if s is not None else 0.0)
                for s, c in zip(sat_scores, sol_cats)
            ]
            hs_dedup = hs.sort_values("_rank", ascending=False).drop_duplicates(subset=["_key_u"])

            matched_hs_keys = set(hs_dedup["_key_u"].dropna().tolist())
            onl_mask = df["Channel"].isin(["Online", "Other"]) & df["WO_Key_U"].isin(matched_hs_keys)

            if onl_mask.any():
                df.loc[onl_mask, "Survey_Matched"] = True
                df.loc[onl_mask, "Match_Source"] = "Chat Sheet (Conv ID)"

                if hs_sat_col:
                    sat_map = dict(zip(hs_dedup["_key_u"], hs_dedup["_sat_valid_raw"]))
                    _merge_obj_col(df, onl_mask, "Sat_Raw_Final", df["WO_Key_U"], sat_map)
                if hs_sol_col:
                    sol_map = dict(zip(hs_dedup["_key_u"], hs_dedup["_sol_valid_raw"]))
                    _merge_obj_col(df, onl_mask, "Solved_Raw_Final", df["WO_Key_U"], sol_map)
                if hs_sg_col:
                    sg_map = dict(zip(hs_dedup["_key_u"], hs_dedup[hs_sg_col]))
                    _merge_obj_col(df, onl_mask, "Skill_Group_Hoss", df["WO_Key_U"], sg_map)
                if hs_plat_col:
                    pl_map = dict(zip(hs_dedup["_key_u"], hs_dedup[hs_plat_col]))
                    _merge_obj_col(df, onl_mask, "Chat_Platform", df["WO_Key_U"], pl_map)

    df["Sat_Score"] = pd.to_numeric([parse_rating_score(v) for v in df["Sat_Raw_Final"].tolist()], errors="coerce")
    df["Sat_Label"] = [score_to_label(v) for v in df["Sat_Score"].tolist()]
    df["Solved_Cat"] = [classify_solved(v) for v in df["Solved_Raw_Final"].tolist()]
    return df


# ==============================================================================
# EXCEL EXPORT (10 STYLED SHEETS)
# ==============================================================================
def export_styled_excel(sheets_dict):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    regular_font = Font(name="Calibri", size=11, color="1E293B")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"),
    )

    for sheet_name, df in sheets_dict.items():
        ws = wb.create_sheet(title=sheet_name[:31])
        cols = list(df.columns)
        for c_idx, col_name in enumerate(cols, start=1):
            cell = ws.cell(1, c_idx, col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border

        for r_idx, row in enumerate(df.itertuples(index=False), start=2):
            is_gt = len(row) > 0 and str(row[0]).strip() in ["Grand Total", "Total", "MEA Total", "MEA-6 Total"]
            for c_idx, val in enumerate(row, start=1):
                clean_v = "" if pd.isna(val) else val
                cell = ws.cell(r_idx, c_idx, clean_v)
                cell.font = bold_font if (c_idx == 1 or is_gt) else regular_font
                if is_gt:
                    cell.fill = total_fill
                elif r_idx % 2 == 1:
                    cell.fill = zebra_fill
                cell.border = thin_border
                cell.alignment = Alignment(horizontal="center" if c_idx > 1 else "left", vertical="center")

        ws.freeze_panes = "A2"
        if len(df) > 0:
            ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(df) + 1}"
        for c_idx, col_name in enumerate(cols, start=1):
            wide_cols = [
                "Agent Name", "LOB", "Country", "Site", "Countries",
                "Skill_Group_Hoss", "WO_Key", "Chat_Platform", "Match_Source", "Voice_Source_Channel"
            ]
            ws.column_dimensions[get_column_letter(c_idx)].width = 30 if col_name in wide_cols else 18

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# SHARED CHART BUILDERS (USED BY BOTH PPTX & PDF)
# ==============================================================================
def _fig_to_buf(fig, dpi=220, transparent=True):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, transparent=transparent, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf


def _make_icon_buf(kind):
    fig, ax = plt.subplots(figsize=(1.1, 1.1), dpi=180)
    fig.patch.set_alpha(0.0)
    ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis("off")
    if kind == "trophy":
        ax.add_patch(patches.FancyBboxPatch((4, 4), 92, 92, boxstyle="round,pad=0,rounding_size=20", facecolor="#DBEAFE", edgecolor="none"))
        c = "#2563EB"
        ax.add_patch(patches.Polygon([[32, 72], [68, 72], [62, 46], [38, 46]], closed=True, facecolor=c))
        ax.add_patch(patches.Arc((32, 62), 18, 18, angle=0, theta1=90, theta2=270, color=c, lw=4))
        ax.add_patch(patches.Arc((68, 62), 18, 18, angle=0, theta1=270, theta2=90, color=c, lw=4))
        ax.add_patch(patches.Rectangle((46, 33), 8, 14, facecolor=c))
        ax.add_patch(patches.FancyBboxPatch((34, 25), 32, 8, boxstyle="round,pad=0,rounding_size=3", facecolor=c, edgecolor="none"))
    elif kind == "globe":
        ax.add_patch(patches.FancyBboxPatch((4, 4), 92, 92, boxstyle="round,pad=0,rounding_size=20", facecolor="#DCFCE7", edgecolor="none"))
        c = "#16A34A"
        ax.add_patch(patches.Circle((50, 50), 24, facecolor="none", edgecolor=c, lw=4.5))
        ax.add_patch(patches.Ellipse((50, 50), 22, 48, facecolor="none", edgecolor=c, lw=3.2))
        ax.plot([26, 74], [50, 50], color=c, lw=3.2)
    elif kind == "target":
        ax.add_patch(patches.FancyBboxPatch((4, 4), 92, 92, boxstyle="round,pad=0,rounding_size=20", facecolor="#FEF3C7", edgecolor="none"))
        c = "#D97706"
        ax.add_patch(patches.Circle((50, 50), 24, facecolor="none", edgecolor=c, lw=4))
        ax.add_patch(patches.Circle((50, 50), 14, facecolor="none", edgecolor=c, lw=3.5))
        ax.add_patch(patches.Circle((50, 50), 5.5, facecolor=c, edgecolor="none"))
    else:
        ax.add_patch(patches.Circle((50, 50), 44, facecolor="#22C55E", edgecolor="none"))
        ax.plot([30, 44, 70], [50, 36, 65], color="#0F172A", lw=9, solid_capstyle="round", solid_joinstyle="round")
    plt.subplots_adjust(0, 0, 1, 1)
    return _fig_to_buf(fig, dpi=180, transparent=True)


def build_all_report_charts(
    df_country, df_site, df_det_all, df_mea, team_summary_df, agent_leader_df,
    hot_m, onl_m, hot_country_df, onl_country_df, mea_countries, cairo_sites
):
    total_ov = int(df_country["发送量"].sum()) if len(df_country) else len(df_det_all)
    mea_total = int(df_country[df_country["Country"].isin(mea_countries)]["发送量"].sum()) if len(df_country) else len(df_mea)
    cairo_total = int(df_site[df_site["站点名称"].isin(cairo_sites)]["发送量"].sum()) if len(df_site) else 0
    charts = {}

    # 1A: Site Volume (sorted descending, highlighting Cairo Sites in red)
    other_sites = df_site[~df_site["站点名称"].isin(cairo_sites)].sort_values("发送量", ascending=False).head(6)
    site_items = [("/".join(cairo_sites), cairo_total, True)] + [
        (str(r["站点名称"]).replace("深圳 顺荣", "Shenzhen Shunrong"), int(r["发送量"]), False)
        for _, r in other_sites.iterrows()
    ]
    site_items = sorted(site_items, key=lambda x: x[1], reverse=True)
    s_names = [x[0] for x in site_items]
    s_vals = [x[1] for x in site_items]
    other_pal = ["#7A0000", "#F46A08", "#EBC30C", "#67B837", "#41A3B3", "#8A0F2E", "#475569"]
    s_cols = []
    oi = 0
    for _, _, is_cairo in site_items:
        if is_cairo:
            s_cols.append("#E3063E")
        else:
            s_cols.append(other_pal[oi % len(other_pal)])
            oi += 1

    fig, ax = plt.subplots(figsize=(6.2, 3.8))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    max_sv = max(s_vals) if s_vals and max(s_vals) > 0 else 10
    bars = ax.bar(np.arange(len(s_names)), s_vals, width=0.70, color=s_cols, zorder=3)
    ax.set_title("sent volume per site", fontsize=12, color="#64748B", pad=12)
    ax.set_ylim(0, max_sv * 1.20)
    ax.set_xticks([]); ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for bar, (_, val, is_cairo) in zip(bars, site_items):
        ax.text(bar.get_x() + bar.get_width()/2, val + max_sv * 0.025, f"{val}", ha="center", va="bottom",
                fontsize=9, fontweight="bold" if is_cairo else "normal", color="#C8102E" if is_cairo else "#334155")
    ax.legend(handles=[Patch(facecolor=c, label=n) for n, c in zip(s_names, s_cols)],
              loc="upper center", bbox_to_anchor=(0.5, -0.04), ncol=3, frameon=False, fontsize=8)
    charts["site"] = _fig_to_buf(fig)

    # 1B: Country Volume
    c_top = df_country[df_country["发送量"] >= 1].sort_values("发送量", ascending=False).head(20)
    pal = ["#E3063E", "#7A0000", "#F46A08", "#EBC30C", "#67B837", "#41A3B3", "#8A0F2E", "#6B0F1A", "#A64B00", "#2E7D32", "#266D7A", "#C2185B"]
    c_cols = [pal[i % len(pal)] for i in range(len(c_top))]
    fig, ax = plt.subplots(figsize=(6.4, 3.8))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    max_cv = float(c_top["发送量"].max()) if len(c_top) and c_top["发送量"].max() > 0 else 10.0
    bars_c = ax.bar(np.arange(len(c_top)), c_top["发送量"], width=0.72, color=c_cols, zorder=3)
    ax.set_title("sent volume per country", fontsize=12, color="#64748B", pad=12)
    ax.set_ylim(0, max_cv * 1.20)
    ax.set_xticks([]); ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for bar, (_, r) in zip(bars_c, c_top.iterrows()):
        is_m = r["Country"] in mea_countries
        ax.text(bar.get_x() + bar.get_width()/2, r["发送量"] + max_cv * 0.025, f"{int(r['发送量'])}",
                ha="center", va="bottom", fontsize=7.2, color="#C8102E" if is_m else "#475569", fontweight="bold" if is_m else "normal")
    c_lbls = [f"{r['Country']} ★" if r["Country"] in mea_countries else r["Country"] for _, r in c_top.iterrows()]
    ax.legend(handles=[Patch(facecolor=c_cols[i], label=c_lbls[i]) for i in range(len(c_top))],
              loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=4, frameon=False, fontsize=6.5)
    charts["country"] = _fig_to_buf(fig)

    # 2A: MEA vs Top Individual Markets
    non_mea = df_country[~df_country["Country"].isin(mea_countries)].sort_values("发送量", ascending=False).head(7)
    mkt_items = [(f"MEA\n({len(mea_countries)} Countries)", mea_total, True)] + [
        (str(r["Country"]).replace("Hong Kong, China", "Hong Kong"), int(r["发送量"]), False)
        for _, r in non_mea.iterrows()
    ]
    mkt_items = sorted(mkt_items, key=lambda x: x[1], reverse=True)
    m_names = [x[0] for x in mkt_items]
    m_vals = [x[1] for x in mkt_items]
    m_cols = ["#E3063E" if x[2] else "#94A3B8" for x in mkt_items]
    fig, ax = plt.subplots(figsize=(6.2, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    xm = np.arange(len(m_names))
    max_mv = max(m_vals) if m_vals and max(m_vals) > 0 else 10
    bars_m = ax.bar(xm, m_vals, width=0.62, color=m_cols, zorder=3)
    ax.set_title(f"MEA region ({mea_total}) vs. top individual overseas markets", fontsize=11, color="#64748B", pad=12)
    ax.set_ylim(0, max_mv * 1.28)
    ax.set_xticks(xm); ax.set_xticklabels(m_names, fontsize=8, color="#334155")
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for bar, (_, val, is_mea_bar) in zip(bars_m, mkt_items):
        ax.text(bar.get_x() + bar.get_width()/2, val + max_mv * 0.025, f"{val}\n({val/max(1,total_ov)*100:.1f}%)",
                ha="center", va="bottom", fontsize=7.8, fontweight="bold" if is_mea_bar else "normal",
                color="#E3063E" if is_mea_bar else "#475569")
    charts["mea_vs_markets"] = _fig_to_buf(fig)

    # 2B: Channel Split across MEA
    fig, ax = plt.subplots(figsize=(6.2, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    if len(df_mea) > 0:
        ch_piv = pd.pivot_table(df_mea, index="Country_Norm", columns="Channel", values="Agent_ID_Upper", aggfunc="count", fill_value=0)
        for col in ["Hotline", "Online"]:
            if col not in ch_piv.columns:
                ch_piv[col] = 0
        ch_piv["Total"] = ch_piv["Hotline"] + ch_piv["Online"]
        ch_piv = ch_piv.sort_values("Total", ascending=True)
        hp = ch_piv["Hotline"] / ch_piv["Total"].replace(0, 1) * 100
        op = ch_piv["Online"] / ch_piv["Total"].replace(0, 1) * 100
        ym = np.arange(len(ch_piv))
        ax.barh(ym, hp, height=0.58, color="#E3063E", label="Hotline (Voice)", zorder=3)
        ax.barh(ym, op, left=hp, height=0.58, color="#2563EB", label="Online (Non-Voice)", zorder=3)
        ax.set_yticks(ym); ax.set_yticklabels(ch_piv.index, fontsize=9, fontweight="bold", color="#334155")
        ax.set_xlim(0, 100); ax.xaxis.set_major_formatter(mtick.PercentFormatter())
        for i, (hv, ov) in enumerate(zip(hp, op)):
            if hv >= 15: ax.text(hv/2, i, f"{hv:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
            if ov >= 15: ax.text(hv + ov/2, i, f"{ov:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=9)
    else:
        ax.text(0.5, 0.5, "No MEA tickets in this period", ha="center", va="center", color="#94A3B8", fontsize=11, transform=ax.transAxes)
    ax.set_title("hotline (voice) vs. online (non-voice) mix in MEA", fontsize=11, color="#64748B", pad=12)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["channel_mix"] = _fig_to_buf(fig)

    # 3A: Monthly Trend (or automatic Daily Trend if data spans only 1 month)
    def grp_fn(c):
        if c in mea_countries: return "MEA (Supported)"
        if c in ["Philippines", "Malaysia", "Turkey"]: return c
        return "Other"
    df_t = df_det_all.copy()
    df_t["Grp"] = df_t["Country_Norm"].apply(grp_fn)
    unique_months = df_t["Month"].dropna().nunique()
    time_col = "Month" if unique_months > 1 else "Date_Str"
    if time_col == "Date_Str" and "Date_Str" not in df_t.columns:
        df_t["Date_Str"] = pd.to_datetime(df_t["操作时间"], errors="coerce").dt.strftime("%Y-%m-%d")
    mp = pd.pivot_table(df_t, index=time_col, columns="Grp", values="Agent_ID_Upper", aggfunc="count", fill_value=0)
    fig, ax = plt.subplots(figsize=(6.1, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    if len(mp) > 0:
        xm = np.arange(len(mp))
        styles = [("MEA (Supported)", "#E3063E", "o", "-", 2.8), ("Philippines", "#2563EB", "s", "-", 2.0), ("Malaysia", "#F46A08", "D", "-.", 1.8), ("Turkey", "#64748B", "^", "--", 1.8)]
        for col, col_hex, mk, ls, lw in styles:
            if col in mp.columns:
                ax.plot(xm, mp[col], marker=mk, linestyle=ls, linewidth=lw, markersize=5.5, color=col_hex, label=col)
                if col == "MEA (Supported)":
                    for i, v in enumerate(mp[col]):
                        if v > 0 or len(mp) <= 10:
                            ax.annotate(f"{int(v)}", (xm[i], v), textcoords="offset points", xytext=(0, 7),
                                        ha="center", fontsize=8.0, fontweight="bold", color="#E3063E")
        step = max(1, len(mp) // 10)
        ax.set_xticks(xm[::step])
        ax.set_xticklabels([str(x)[-5:] if unique_months <= 1 else str(x) for x in mp.index[::step]],
                           fontsize=7.8, color="#334155", rotation=30 if len(mp) > 8 else 0)
        ax.set_ylim(0, max(float(mp.max().max()), 5.0) * 1.28)
        ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=7.6)
    trend_lbl = "monthly" if unique_months > 1 else "daily"
    ax.set_title(f"{trend_lbl} ticket trend: MEA vs. top individual countries", fontsize=10.8, color="#64748B", pad=12)
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["monthly_trend"] = _fig_to_buf(fig)

    # 3B: Top Issue Categories in MEA
    issue_col = _find_col(df_mea.columns, ["工单一级业务类型名称", "Issue Category", "Level 1"])
    fig, ax = plt.subplots(figsize=(6.1, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    if issue_col and df_mea[issue_col].notna().any():
        iss = df_mea[issue_col].dropna().value_counts().head(8).iloc[::-1]
        lbls = [str(x).replace("Battery & Power Supply & Power Consumption", "Battery & Power")[:28] for x in iss.index]
        yi = np.arange(len(lbls))
        cols_i = ["#1E293B"] * (len(yi) - 1) + ["#E3063E"]
        max_iv = float(iss.values.max()) if len(iss) else 1.0
        bars_i = ax.barh(yi, iss.values, height=0.6, color=cols_i, zorder=3)
        ax.set_yticks(yi); ax.set_yticklabels(lbls, fontsize=8.8, color="#334155")
        ax.set_xlim(0, max_iv * 1.25)
        for b, v in zip(bars_i, iss.values):
            ax.text(v + max_iv * 0.03, b.get_y() + b.get_height()/2, f"{int(v)}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#1E293B")
    else:
        ax.text(0.5, 0.5, "No issue categories logged", ha="center", va="center", color="#94A3B8", fontsize=10.5, transform=ax.transAxes)
    ax.set_title("top video-sharing issue categories in MEA", fontsize=10.8, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["issues"] = _fig_to_buf(fig)

    # 4A: Hotline (Voice) NSS & Solved Rate by Country
    fig, ax = plt.subplots(figsize=(6.1, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    hc_plot = hot_country_df[hot_country_df["Country"] != "MEA Total"].copy()
    hc_plot = hc_plot[(hc_plot["Rated_Sat"] > 0) | (hc_plot["Rated_Solved"] > 0)]
    if len(hc_plot) > 0:
        yh = np.arange(len(hc_plot))
        h_nss = pd.to_numeric(hc_plot["NSS_%"], errors="coerce").fillna(0.0)
        h_sol = pd.to_numeric(hc_plot["Solved_%"], errors="coerce").fillna(0.0)
        bh1 = ax.barh(yh + 0.18, h_nss, height=0.34, color="#E3063E", label="Hotline NSS %  [(5 − 3,2,1)/Total]", zorder=3)
        bh2 = ax.barh(yh - 0.18, h_sol, height=0.34, color="#1E293B", label="Solved Rate %", zorder=3)
        ax.set_yticks(yh)
        ax.set_yticklabels([f"{r['Country']} (n={int(r['Rated_Sat'])})" for _, r in hc_plot.iterrows()], fontsize=8.5, fontweight="bold", color="#334155")
        ax.set_xlim(min(0, float(h_nss.min()) - 10), 120)
        ax.xaxis.set_major_formatter(mtick.PercentFormatter())
        for b, v in zip(bh1, h_nss):
            ax.text(max(v, 0) + 1.8, b.get_y() + b.get_height()/2, f"{v:.1f}%", va="center", ha="left", fontsize=7.8, fontweight="bold", color="#C8102E")
        for b, v in zip(bh2, h_sol):
            ax.text(max(v, 0) + 1.8, b.get_y() + b.get_height()/2, f"{v:.1f}%", va="center", ha="left", fontsize=7.8, fontweight="bold", color="#1E293B")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=8.0)
    else:
        ax.text(0.5, 0.5, "No rated Hotline surveys matched yet", ha="center", va="center", color="#94A3B8", fontsize=10.5, transform=ax.transAxes)
    ax.set_title(f"Hotline (Voice) NSS: {_fmt_pct(hot_m['NSS_%'])} | Solved: {_fmt_pct(hot_m['Solved_%'])}", fontsize=10.5, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["hotline_nss"] = _fig_to_buf(fig)

    # 4B: Online (Non-Voice) CSAT & Solved Rate by Country
    fig, ax = plt.subplots(figsize=(6.1, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    oc_plot = onl_country_df[onl_country_df["Country"] != "MEA Total"].copy()
    oc_plot = oc_plot[(oc_plot["Rated_Sat"] > 0) | (oc_plot["Rated_Solved"] > 0)]
    if len(oc_plot) > 0:
        yo = np.arange(len(oc_plot))
        o_csat = pd.to_numeric(oc_plot["CSAT_%"], errors="coerce").fillna(0.0)
        o_sol = pd.to_numeric(oc_plot["Solved_%"], errors="coerce").fillna(0.0)
        bo1 = ax.barh(yo + 0.18, o_csat, height=0.34, color="#2563EB", label="Online CSAT %  [(5 + 4)/Total]", zorder=3)
        bo2 = ax.barh(yo - 0.18, o_sol, height=0.34, color="#16A34A", label="Solved Rate %", zorder=3)
        ax.set_yticks(yo)
        ax.set_yticklabels([f"{r['Country']} (n={int(r['Rated_Sat'])})" for _, r in oc_plot.iterrows()], fontsize=8.5, fontweight="bold", color="#334155")
        ax.set_xlim(0, 120)
        ax.xaxis.set_major_formatter(mtick.PercentFormatter())
        for b, v in zip(bo1, o_csat):
            ax.text(v + 1.8, b.get_y() + b.get_height()/2, f"{v:.1f}%", va="center", ha="left", fontsize=7.8, fontweight="bold", color="#1D4ED8")
        for b, v in zip(bo2, o_sol):
            ax.text(v + 1.8, b.get_y() + b.get_height()/2, f"{v:.1f}%", va="center", ha="left", fontsize=7.8, fontweight="bold", color="#15803D")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=8.0)
    else:
        ax.text(0.5, 0.5, "No rated Online surveys matched yet", ha="center", va="center", color="#94A3B8", fontsize=10.5, transform=ax.transAxes)
    ax.set_title(f"Online (Non-Voice) CSAT: {_fmt_pct(onl_m['CSAT_%'])} | Solved: {_fmt_pct(onl_m['Solved_%'])}", fontsize=10.5, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["online_csat"] = _fig_to_buf(fig)

    # 5A: Team Volume (Stacked Hotline vs Online)
    act_t = team_summary_df[team_summary_df["Total Sends"] > 0].sort_values("Total Sends", ascending=True)
    fig, ax = plt.subplots(figsize=(6.1, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    if len(act_t) > 0:
        yt = np.arange(len(act_t))
        max_tv = float(act_t["Total Sends"].max())
        ax.barh(yt, act_t["Hotline (Voice)"], height=0.6, color="#E3063E", label="Hotline (Voice)", zorder=3)
        ax.barh(yt, act_t["Online (Non-Voice)"], left=act_t["Hotline (Voice)"], height=0.6, color="#2563EB", label="Online (Non-Voice)", zorder=3)
        ax.set_yticks(yt); ax.set_yticklabels(act_t["LOB"], fontsize=8.5, fontweight="bold", color="#334155")
        ax.set_xlim(0, max(max_tv, 1.0) * 1.32)
        for i, (_, r) in enumerate(act_t.iterrows()):
            ax.text(r["Total Sends"] + max(max_tv, 1.0) * 0.03, i, f"{int(r['Total Sends'])} ({int(r['Active Agents'])}/{int(r['Team HC'])})",
                    va="center", ha="left", fontsize=8, fontweight="bold", color="#1E293B")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=8.5)
    else:
        ax.text(0.5, 0.5, "No active teams in selection", ha="center", va="center", color="#94A3B8", fontsize=10.5, transform=ax.transAxes)
    ax.set_title("video sends by team (hotline vs. online)", fontsize=10.8, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["team_vol"] = _fig_to_buf(fig)

    # 5B: Team Participation Rate %
    part_t = team_summary_df[team_summary_df["LOB"] != "Unassigned LOB"].sort_values("Participation Rate (%)", ascending=True).tail(10)
    fig, ax = plt.subplots(figsize=(6.1, 3.6))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    if len(part_t) > 0:
        yp = np.arange(len(part_t))
        cols_p = ["#16A34A" if v >= 50 else ("#F59E0B" if v > 0 else "#CBD5E1") for v in part_t["Participation Rate (%)"]]
        bars_p = ax.barh(yp, part_t["Participation Rate (%)"], height=0.6, color=cols_p, zorder=3)
        ax.set_yticks(yp); ax.set_yticklabels(part_t["LOB"], fontsize=8.5, fontweight="bold", color="#334155")
        ax.set_xlim(0, 125); ax.xaxis.set_major_formatter(mtick.PercentFormatter())
        for b, (_, r) in zip(bars_p, part_t.iterrows()):
            ax.text(r["Participation Rate (%)"] + 2.0, b.get_y() + b.get_height()/2,
                    f"{r['Participation Rate (%)']:.1f}% ({int(r['Active Agents'])}/{int(r['Team HC'])})",
                    va="center", ha="left", fontsize=7.8, fontweight="bold", color="#1E293B")
    else:
        ax.text(0.5, 0.5, "No teams selected", ha="center", va="center", color="#94A3B8", fontsize=10.5, transform=ax.transAxes)
    ax.set_title("team participation rate (% of team HC using videos)", fontsize=10.5, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["team_part"] = _fig_to_buf(fig)

    # 6A: Top 12 Agents Leaderboard
    top_ag = agent_leader_df.head(12).iloc[::-1]
    fig, ax = plt.subplots(figsize=(6.2, 3.7))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    if len(top_ag) > 0:
        ya = np.arange(len(top_ag))
        max_av = float(top_ag["Total Sends"].max())
        ax.barh(ya, top_ag["Hotline (Voice)"], height=0.62, color="#E3063E", label="Hotline (Voice)", zorder=3)
        ax.barh(ya, top_ag["Online (Non-Voice)"], left=top_ag["Hotline (Voice)"], height=0.62, color="#2563EB", label="Online (Non-Voice)", zorder=3)
        ax.set_yticks(ya)
        ax.set_yticklabels([f"{str(r['Agent Name'])[:18]} ({str(r['LOB'])[:10]})" for _, r in top_ag.iterrows()], fontsize=7.6, color="#334155")
        ax.set_xlim(0, max(max_av, 1.0) * 1.25)
        for i, (_, r) in enumerate(top_ag.iterrows()):
            ax.text(r["Total Sends"] + max(max_av, 1.0) * 0.03, i, f"{int(r['Total Sends'])}", va="center", ha="left", fontsize=8.2, fontweight="bold", color="#1E293B")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=8.2)
    else:
        ax.text(0.5, 0.5, "No active agents in selection", ha="center", va="center", color="#94A3B8", fontsize=10.5, transform=ax.transAxes)
    ax.set_title("top 12 agents leaderboard (video sends by channel)", fontsize=10.5, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    charts["top_agents"] = _fig_to_buf(fig)

    # 6B: Rating Distribution (Hotline vs Online Scores 5..1)
    fig, ax = plt.subplots(figsize=(6.1, 3.7))
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    scores = ["5 (Very Sat)", "4 (Sat)", "3 (Normal)", "2 (Unsat)", "1 (Very Unsat)"]
    h_cnts = [hot_m["Score_5"], hot_m["Score_4"], hot_m["Score_3"], hot_m["Score_2"], hot_m["Score_1"]]
    o_cnts = [onl_m["Score_5"], onl_m["Score_4"], onl_m["Score_3"], onl_m["Score_2"], onl_m["Score_1"]]
    xs = np.arange(len(scores))
    max_rc = max(max(h_cnts), max(o_cnts), 1)
    b1 = ax.bar(xs - 0.18, h_cnts, width=0.35, color="#E3063E", label="Hotline (Voice) — NSS", zorder=3)
    b2 = ax.bar(xs + 0.18, o_cnts, width=0.35, color="#2563EB", label="Online (Non-Voice) — CSAT", zorder=3)
    ax.set_xticks(xs); ax.set_xticklabels(scores, fontsize=8.2, color="#334155")
    ax.set_ylim(0, max_rc * 1.28)
    for b, v in zip(b1, h_cnts):
        if v > 0: ax.text(b.get_x() + b.get_width()/2, v + max_rc * 0.03, f"{v}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#C8102E")
    for b, v in zip(b2, o_cnts):
        if v > 0: ax.text(b.get_x() + b.get_width()/2, v + max_rc * 0.03, f"{v}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#1D4ED8")
    ax.set_title("rating distribution (5 to 1): hotline vs. online", fontsize=10.5, color="#64748B", pad=12)
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.8)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.2)
    charts["rating_dist"] = _fig_to_buf(fig)

    return charts


# ==============================================================================
# PPTX GENERATOR (6-SLIDE FULL EXECUTIVE DASHBOARD)
# ==============================================================================
def generate_executive_pptx_bytes(
    df_country, df_site, df_mea, team_summary_df, agent_leader_df, zero_usage_df,
    hot_m, onl_m, charts, mea_countries, cairo_sites
):
    total_ov = int(df_country["发送量"].sum()) if len(df_country) else len(df_mea)
    mea_total = int(df_country[df_country["Country"].isin(mea_countries)]["发送量"].sum()) if len(df_country) else len(df_mea)
    cairo_total = int(df_site[df_site["站点名称"].isin(cairo_sites)]["发送量"].sum()) if len(df_site) else 0
    mea_share = (mea_total / total_ov * 100) if total_ov else 0.0
    cairo_pct_mea = (cairo_total / mea_total * 100) if mea_total else 0.0

    other_site_vals = df_site[~df_site["站点名称"].isin(cairo_sites)]["发送量"].tolist() if len(df_site) else []
    cairo_rank = 1 + sum(1 for v in other_site_vals if v > cairo_total)

    other_mkt_vals = df_country[~df_country["Country"].isin(mea_countries)]["发送量"].tolist() if len(df_country) else []
    mea_rank = 1 + sum(1 for v in other_mkt_vals if v > mea_total)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    C_BG = RGBColor(248, 250, 252); C_WHITE = RGBColor(255, 255, 255); C_BORDER = RGBColor(226, 232, 240)
    C_BANNER = RGBColor(30, 41, 59); C_DARK = RGBColor(17, 24, 39); C_MUTED = RGBColor(100, 116, 139)
    C_BLUE = RGBColor(29, 78, 216); C_BLUE_BG = RGBColor(239, 246, 255); C_BLUE_TXT = RGBColor(30, 64, 175)
    C_GREEN = RGBColor(21, 128, 61); C_GREEN_BG = RGBColor(236, 253, 245); C_GREEN_TXT = RGBColor(22, 101, 52)
    C_CYAN = RGBColor(96, 165, 250)
    FONT = "Calibri"

    def add_card(sl, l, t, w, h, fc=C_WHITE, bc=C_BORDER, r=0.06):
        sh = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
        sh.adjustments[0] = r; sh.fill.solid(); sh.fill.fore_color.rgb = fc
        if bc is not None:
            sh.line.color.rgb = bc; sh.line.width = Pt(1.0)
        else:
            sh.line.fill.background()
        sh.shadow.inherit = False
        return sh

    def build_slide(eyebrow, title, b1l, b1v, b2l, b2v, kpis, c1t, c1p, c1b, c2t, c2p, c2b, f_pre, f_txt, f_badge):
        sl = prs.slides.add_slide(blank)
        fill = sl.background.fill; fill.solid(); fill.fore_color.rgb = C_BG

        tb = sl.shapes.add_textbox(Inches(0.45), Inches(0.32), Inches(7.2), Inches(0.28))
        tf = tb.text_frame; tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        r = tf.paragraphs[0].add_run(); r.text = eyebrow; r.font.name = FONT; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = C_BLUE

        tb2 = sl.shapes.add_textbox(Inches(0.45), Inches(0.58), Inches(7.3), Inches(0.52))
        tf2 = tb2.text_frame; tf2.margin_left = tf2.margin_top = tf2.margin_right = tf2.margin_bottom = 0
        r2 = tf2.paragraphs[0].add_run(); r2.text = title; r2.font.name = FONT; r2.font.size = Pt(21.0); r2.font.bold = True; r2.font.color.rgb = C_DARK

        for (bl, bw, bg, ac, tc, lbl, val) in [
            (Inches(7.85), Inches(2.55), C_BLUE_BG, C_BLUE, C_BLUE_TXT, b1l, b1v),
            (Inches(10.55), Inches(2.33), C_GREEN_BG, C_GREEN, C_GREEN_TXT, b2l, b2v)
        ]:
            add_card(sl, bl, Inches(0.36), bw, Inches(0.68), fc=bg, bc=None, r=0.14)
            bar = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, bl, Inches(0.36), Inches(0.065), Inches(0.68))
            bar.fill.solid(); bar.fill.fore_color.rgb = ac; bar.line.fill.background()
            tbb = sl.shapes.add_textbox(bl + Inches(0.16), Inches(0.44), bw - Inches(0.22), Inches(0.56))
            tfb = tbb.text_frame; tfb.margin_left = tfb.margin_top = tfb.margin_right = tfb.margin_bottom = 0
            rl = tfb.paragraphs[0].add_run(); rl.text = lbl; rl.font.name = FONT; rl.font.size = Pt(9.5); rl.font.color.rgb = C_MUTED
            rv = tfb.add_paragraph().add_run(); rv.text = val; rv.font.name = FONT; rv.font.size = Pt(12.2); rv.font.bold = True; rv.font.color.rgb = tc

        for idx, (ik, kt, ks) in enumerate(kpis):
            kl = Inches(0.45) + idx * Inches(4.225)
            add_card(sl, kl, Inches(1.28), Inches(3.98), Inches(1.06), r=0.12)
            sl.shapes.add_picture(_make_icon_buf(ik), kl + Inches(0.22), Inches(1.51), width=Inches(0.58), height=Inches(0.58))
            tbk = sl.shapes.add_textbox(kl + Inches(0.95), Inches(1.46), Inches(2.92), Inches(0.72))
            tfk = tbk.text_frame; tfk.word_wrap = True; tfk.margin_left = tfk.margin_top = tfk.margin_right = tfk.margin_bottom = 0
            rk1 = tfk.paragraphs[0].add_run(); rk1.text = kt; rk1.font.name = FONT; rk1.font.size = Pt(16.0); rk1.font.bold = True; rk1.font.color.rgb = C_DARK
            pk2 = tfk.add_paragraph(); pk2.space_before = Pt(2)
            rk2 = pk2.add_run(); rk2.text = ks; rk2.font.name = FONT; rk2.font.size = Pt(9.8); rk2.font.color.rgb = C_MUTED

        for (cl, ct, cp, pbg, pfg, cbuf) in [
            (Inches(0.45), c1t, c1p, C_BLUE_BG, C_BLUE_TXT, c1b),
            (Inches(6.79), c2t, c2p, C_GREEN_BG, C_GREEN_TXT, c2b)
        ]:
            add_card(sl, cl, Inches(2.54), Inches(6.09), Inches(3.86), r=0.05)
            tbc = sl.shapes.add_textbox(cl + Inches(0.22), Inches(2.70), Inches(4.5), Inches(0.32))
            tfc = tbc.text_frame; tfc.margin_left = tfc.margin_top = tfc.margin_right = tfc.margin_bottom = 0
            rc = tfc.paragraphs[0].add_run(); rc.text = ct; rc.font.name = FONT; rc.font.size = Pt(12.2); rc.font.bold = True; rc.font.color.rgb = C_DARK

            pill = add_card(sl, cl + Inches(4.74), Inches(2.69), Inches(1.15), Inches(0.27), fc=pbg, bc=None, r=0.45)
            ptf = pill.text_frame; ptf.margin_left = ptf.margin_top = ptf.margin_right = ptf.margin_bottom = 0; ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
            pp = ptf.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
            pr = pp.add_run(); pr.text = cp; pr.font.name = FONT; pr.font.size = Pt(9.3); pr.font.bold = True; pr.font.color.rgb = pfg

            cbuf.seek(0)
            with Image.open(cbuf) as im:
                iw, ih = im.size
            sc = min(Inches(5.75) / iw, Inches(3.16) / ih)
            fw, fh = iw * sc, ih * sc
            cbuf.seek(0)
            sl.shapes.add_picture(cbuf, cl + (Inches(6.09) - fw) / 2, Inches(3.10) + (Inches(3.16) - fh) / 2, width=fw, height=fh)

        add_card(sl, Inches(0.45), Inches(6.58), Inches(12.43), Inches(0.66), fc=C_BANNER, bc=None, r=0.22)
        tbf = sl.shapes.add_textbox(Inches(0.69), Inches(6.69), Inches(9.55), Inches(0.46))
        tff = tbf.text_frame; tff.word_wrap = True; tff.vertical_anchor = MSO_ANCHOR.MIDDLE; tff.margin_left = tff.margin_top = tff.margin_right = tff.margin_bottom = 0
        pf = tff.paragraphs[0]
        rf1 = pf.add_run(); rf1.text = f_pre + " "; rf1.font.name = FONT; rf1.font.size = Pt(10.3); rf1.font.bold = True; rf1.font.color.rgb = C_CYAN
        rf2 = pf.add_run(); rf2.text = f_txt; rf2.font.name = FONT; rf2.font.size = Pt(10.3); rf2.font.color.rgb = C_WHITE

        sl.shapes.add_picture(_make_icon_buf("check"), Inches(10.46), Inches(6.78), width=Inches(0.25), height=Inches(0.25))
        tbr = sl.shapes.add_textbox(Inches(10.78), Inches(6.76), Inches(1.95), Inches(0.30))
        tfr = tbr.text_frame; tfr.margin_left = tfr.margin_top = tfr.margin_right = tfr.margin_bottom = 0
        rr = tfr.paragraphs[0].add_run(); rr.text = f_badge; rr.font.name = FONT; rr.font.size = Pt(10.3); rr.font.bold = True; rr.font.color.rgb = C_WHITE

    reg_teams_df = team_summary_df[team_summary_df["LOB"] != "Unassigned LOB"]
    active_teams_cnt = int((reg_teams_df["Total Sends"] > 0).sum())
    total_teams_cnt = len(reg_teams_df)
    total_hc = int(reg_teams_df["Team HC"].sum())
    active_reg_agents = int(reg_teams_df["Active Agents"].sum())
    total_active_agents = int(agent_leader_df["Agent ID"].nunique()) if len(agent_leader_df) else 0
    top_team_row = reg_teams_df.iloc[0] if len(reg_teams_df) else None
    top_agent_row = agent_leader_df.iloc[0] if len(agent_leader_df) else None
    tot_dsat = hot_m["Score_2"] + hot_m["Score_1"] + onl_m["Score_2"] + onl_m["Score_1"]

    hot_pct = (df_mea["Channel"] == "Hotline").mean() * 100 if len(df_mea) else 0.0
    onl_pct = (df_mea["Channel"] == "Online").mean() * 100 if len(df_mea) else 0.0

    # Slide 1
    build_slide(
        "OPERATIONAL MILESTONE & REGIONAL BENCHMARKING",
        f"MEA Video Sharing Benchmark: {mea_total} Sends Globally",
        "Cairo Site Rank", f"#{cairo_rank} Global Hub (Etisal Cairo)",
        "Overseas Share", f"{mea_share:.1f}% of Global Volume",
        [
            ("trophy", f"{mea_total} Sent", f"MEA Total (Cairo: {cairo_total} | Other MEA: {max(0, mea_total - cairo_total)})"),
            ("globe", f"{len(mea_countries)} Supported Countries", ", ".join(mea_countries)),
            ("target", f"{cairo_total} from Cairo Sites", f"{' + '.join(cairo_sites)} — {cairo_pct_mea:.1f}% of MEA")
        ],
        "Volume By Site (Cairo Sites Highlighted)", f"Rank #{cairo_rank}", charts["site"],
        "Volume By Country (Supported Markets ★)", f"Sum = {mea_total}", charts["country"],
        "Key Insight:",
        f"Our {len(mea_countries)} supported MEA markets achieved {mea_total} video sends ({mea_share:.1f}% of {total_ov} overseas sends), with Cairo Sites ({cairo_total}) ranking #{cairo_rank} globally.",
        f"MEA Rank #{mea_rank}"
    )

    # Slide 2
    build_slide(
        "MEA COMPARISON & CHANNEL STRATEGY",
        f"MEA ({mea_total}) vs. Top Overseas Markets & Channel Mix",
        "MEA Combined", f"Rank #{mea_rank} ({mea_total} Sends)",
        "MEA Detail Log", f"{len(df_mea)} MEA Tickets",
        [
            ("trophy", f"{mea_total} MEA Total", f"{mea_share:.1f}% of all {total_ov} overseas video sends"),
            ("globe", f"{hot_pct:.1f}% Hotline", f"{int((df_mea['Channel']=='Hotline').sum())} Voice tickets in MEA"),
            ("target", f"{onl_pct:.1f}% Online", f"{int((df_mea['Channel']=='Online').sum())} Non-Voice chat tickets in MEA")
        ],
        f"MEA (Sum = {mea_total}) vs. Top Individual Markets", f"MEA = #{mea_rank}", charts["mea_vs_markets"],
        "MEA Channel Split: Hotline (Voice) vs. Online", f"{len(mea_countries)} Markets", charts["channel_mix"],
        "Key Insight:",
        f"MEA recorded {len(df_mea)} detailed video tickets ({hot_pct:.0f}% Hotline vs. {onl_pct:.0f}% Online). Scaling Online (Non-Voice) video sharing across voice-heavy markets is a key growth lever.",
        "Channel Growth Lever"
    )

    # Slide 3
    build_slide(
        "GROWTH TRAJECTORY & USE CASES",
        "Volume Trend & Top MEA Video-Sharing Use Cases",
        "Active Agents", f"{total_active_agents} MEA Agents",
        "Active Teams", f"{active_teams_cnt}/{total_teams_cnt} LOBs",
        [
            ("trophy", f"{len(df_mea)} MEA Tickets", f"Across {df_mea['Country_Norm'].nunique()} active MEA markets"),
            ("globe", f"{len(df_mea)/max(1, total_active_agents):.1f} Sends / Agent", "Average video tickets per active agent"),
            ("target", f"{len(zero_usage_df)} Untapped Agents", "Selected customer-facing agents with 0 sends")
        ],
        "Ticket Trend: MEA vs. Top Markets", "Volume Trend", charts["monthly_trend"],
        "Top Video-Sharing Issue Categories (MEA)", "Top Drivers", charts["issues"],
        "Key Insight:",
        "Focusing localized Arabic/English atomic videos on top issue categories and embedding chat quick-send macros can rapidly lift MEA video sharing volume.",
        "Growth Roadmap"
    )

    # Slide 4
    build_slide(
        "CUSTOMER EXPERIENCE & RESOLUTION IMPACT",
        "Satisfaction: Hotline Voice (NSS) vs. Online Non-Voice (CSAT)",
        "Hotline Voice NSS", f"{_fmt_pct(hot_m['NSS_%'])} ({_fmt_pct(hot_m['Solved_%'])} Solved)",
        "Online Chat CSAT", f"{_fmt_pct(onl_m['CSAT_%'])} ({_fmt_pct(onl_m['Solved_%'])} Solved)",
        [
            ("trophy", f"Hotline NSS: {_fmt_pct(hot_m['NSS_%'])}", f"(5:[{hot_m['Score_5']}] − 3,2,1:[{hot_m['Score_321']}]) / {hot_m['Rated_Sat']} | Solved: {_fmt_pct(hot_m['Solved_%'])}"),
            ("globe", f"Online CSAT: {_fmt_pct(onl_m['CSAT_%'])}", f"(5:[{onl_m['Score_5']}] + 4:[{onl_m['Score_4']}]) / {onl_m['Rated_Sat']} | Solved: {_fmt_pct(onl_m['Solved_%'])}"),
            ("target", "Survey Match & Rate", f"Hotline {hot_m['Rated_Sat']}/{hot_m['Matched']} ({hot_m['Survey_Rate_%']:.1f}%) | Online {onl_m['Rated_Sat']}/{onl_m['Matched']} ({onl_m['Survey_Rate_%']:.1f}%)")
        ],
        "Hotline (Voice) — NSS % & Solved % by Country", "Voice = NSS", charts["hotline_nss"],
        "Online (Non-Voice) — CSAT % & Solved % by Country", "Online = CSAT", charts["online_csat"],
        "Key Insight:",
        f"Matched video tickets achieved {_fmt_pct(hot_m['NSS_%'])} Hotline NSS (n={hot_m['Rated_Sat']}) and {_fmt_pct(onl_m['CSAT_%'])} Online CSAT (n={onl_m['Rated_Sat']}), with {tot_dsat} dissatisfied (1–2) ratings across both channels.",
        "High Satisfaction" if tot_dsat == 0 else f"{tot_dsat} DSAT Logged"
    )

    # Slide 5
    top_part_teams = reg_teams_df[reg_teams_df["Total Sends"] > 0].sort_values("Participation Rate (%)", ascending=False).head(2)["LOB"].tolist()
    top_part_str = " & ".join(top_part_teams) if top_part_teams else "Active LOBs"
    build_slide(
        "TEAM ADOPTION & ROSTER COVERAGE",
        f"Team Participation: {active_teams_cnt}/{total_teams_cnt} Teams ({active_reg_agents}/{total_hc} Agents)",
        "Active Teams", f"{active_teams_cnt} / {total_teams_cnt} LOBs",
        "Roster Usage Rate", f"{active_reg_agents/max(1,total_hc)*100:.1f}% of HC",
        [
            ("trophy", f"{active_teams_cnt} / {total_teams_cnt} Teams", "Selected customer-facing LOBs sharing videos"),
            ("globe", f"{active_reg_agents} / {total_hc} Agents", f"Customer-facing participation rate: {active_reg_agents/max(1,total_hc)*100:.1f}%"),
            ("target", f"Top Team: {top_team_row['LOB'] if top_team_row is not None else '-'}", f"{int(top_team_row['Total Sends']) if top_team_row is not None else 0} sends ({top_team_row['Participation Rate (%)'] if top_team_row is not None else 0:.1f}% part.)")
        ],
        "Video Sends by Team (Hotline vs. Online)", "Volume by LOB", charts["team_vol"],
        "Team Participation Rate (% of Headcount)", "HC Coverage", charts["team_part"],
        "Key Insight:",
        f"{top_part_str} lead headcount participation, while {top_team_row['LOB'] if top_team_row is not None else 'top teams'} leads volume. Activating low-participation customer-facing teams can multiply MEA sharing.",
        "Team Tracking Live"
    )

    # Slide 6
    dsat_desc = "Zero score-1 or score-2 ratings across both channels" if tot_dsat == 0 else f"Hotline: {hot_m['Score_2']+hot_m['Score_1']} | Online: {onl_m['Score_2']+onl_m['Score_1']} DSAT cases"
    build_slide(
        "AGENT LEADERBOARD & RATING DISTRIBUTION",
        "Top MEA Video-Sharing Agents & Score Distribution (5 to 1)",
        "Top Agent", f"{str(top_agent_row['Agent Name'])[:18] if top_agent_row is not None else '-'}",
        "Top Volume", f"{int(top_agent_row['Total Sends']) if top_agent_row is not None else 0} Video Sends",
        [
            ("trophy", f"Top Agent: {int(top_agent_row['Total Sends']) if top_agent_row is not None else 0}", f"{top_agent_row['Agent Name'] if top_agent_row is not None else '-'} ({top_agent_row['LOB'] if top_agent_row is not None else '-'})"),
            ("globe", f"{hot_m['Score_5'] + onl_m['Score_5']} Score-5 Ratings", f"Hotline: {hot_m['Score_5']}/{hot_m['Rated_Sat']} | Online: {onl_m['Score_5']}/{onl_m['Rated_Sat']}"),
            ("target", f"{tot_dsat} Dissatisfied", dsat_desc)
        ],
        "Top 12 Agents Leaderboard (MEA)", "Top Agents", charts["top_agents"],
        "Customer Rating Distribution (Scores 5 to 1)", "Hotline vs Online", charts["rating_dist"],
        "Action Plan:",
        "1) Recognize top video-sharing champions  •  2) Coach 0-usage customer-facing agents per LOB  •  3) Track Hotline NSS & Online CSAT weekly.",
        "Full Report Ready"
    )

    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


# ==============================================================================
# COMPLETE EXECUTIVE PDF REPORT GENERATOR (ALL CHARTS + ALL FULL TABLES)
# ==============================================================================
def generate_video_pdf_bytes(
    df_country, df_site, df_mea, team_summary_df, agent_leader_df,
    hot_m, onl_m, hot_country_df, onl_country_df, charts, mea_countries, cairo_sites
):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=20, leftMargin=20, topMargin=20, bottomMargin=20)
    styles = getSampleStyleSheet()
    story = []

    title_st = ParagraphStyle("VT", parent=styles["Heading1"], fontSize=17, textColor=colors.HexColor("#0F172A"), spaceAfter=4)
    sec_st = ParagraphStyle("VS", parent=styles["Heading2"], fontSize=12.5, textColor=colors.HexColor("#1E3A8A"), spaceBefore=4, spaceAfter=6)
    sub_st = ParagraphStyle("VSub", parent=styles["Normal"], fontSize=9.2, textColor=colors.HexColor("#334155"), spaceAfter=8)
    wrap_st = ParagraphStyle("VW", parent=styles["Normal"], fontSize=7.2, leading=8.5, textColor=colors.HexColor("#1E293B"))

    total_ov = int(df_country["发送量"].sum()) if len(df_country) else len(df_mea)
    mea_total = int(df_country[df_country["Country"].isin(mea_countries)]["发送量"].sum()) if len(df_country) else len(df_mea)
    cairo_total = int(df_site[df_site["站点名称"].isin(cairo_sites)]["发送量"].sum()) if len(df_site) else 0
    reg_teams = team_summary_df[team_summary_df["LOB"] != "Unassigned LOB"]
    act_teams = int((reg_teams["Total Sends"] > 0).sum())

    def _rl_img(key, w=380, h=215):
        b = charts[key]
        b.seek(0)
        return RLImage(io.BytesIO(b.getvalue()), width=w, height=h)

    def _style_tbl(tbl, header_bg="#1E293B", fs=7.5):
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(header_bg)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("ALIGN", (1, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("FONTSIZE", (0, 0), (-1, -1), fs),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))

    # --- PAGE 1 ---
    story.append(Paragraph("MEA Video Knowledge Sharing & Team Adoption Executive Report", title_st))
    story.append(Paragraph(
        f"<b>MEA Total Sends:</b> {mea_total} ({mea_total/max(1,total_ov)*100:.1f}% of {total_ov} Overseas) &nbsp;|&nbsp; "
        f"<b>Cairo Sites ({' + '.join(cairo_sites)}):</b> {cairo_total} ({cairo_total/max(1,mea_total)*100:.1f}% of MEA) &nbsp;|&nbsp; "
        f"<b>Active Teams:</b> {act_teams}/{len(reg_teams)} &nbsp;|&nbsp; "
        f"<b>Hotline Voice NSS:</b> {_fmt_pct(hot_m['NSS_%'])} (Solved: {_fmt_pct(hot_m['Solved_%'])}) &nbsp;|&nbsp; "
        f"<b>Online Non-Voice CSAT:</b> {_fmt_pct(onl_m['CSAT_%'])} (Solved: {_fmt_pct(onl_m['Solved_%'])})",
        sub_st
    ))
    story.append(Paragraph("1. Global Site Leadership & MEA vs. Overseas Markets", sec_st))
    img_row1 = Table([[_rl_img("site", 385, 220), _rl_img("mea_vs_markets", 385, 220)]], colWidths=[390, 390])
    img_row1.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    story.append(img_row1)
    story.append(Spacer(1, 8))

    s_data = [["Rank", "Support Site", "Total Sends", "% of Overseas"]]
    for idx, (_, r) in enumerate(df_site.sort_values("发送量", ascending=False).head(8).iterrows(), start=1):
        s_data.append([str(idx), str(r["站点名称"]).replace("深圳 顺荣", "Shenzhen Shunrong"), str(int(r["发送量"])), f"{r['发送量']/max(1,total_ov)*100:.1f}%"])
    if len(s_data) == 1:
        s_data.append(["-", "No site summary data", "0", "0.0%"])
    t_s = Table(s_data, colWidths=[60, 320, 150, 150], repeatRows=1)
    _style_tbl(t_s, fs=8)
    story.append(t_s)
    story.append(PageBreak())

    # --- PAGE 2 ---
    story.append(Paragraph("2. Customer Satisfaction & Resolution — Hotline Voice (NSS) vs. Online Non-Voice (CSAT)", sec_st))
    story.append(Paragraph(
        "<b>Hotline Voice Formula:</b> NSS = (Count[5 / Very Satisfied] − Count[3, 2, 1]) / Total Rated × 100% &nbsp;&nbsp;|&nbsp;&nbsp; "
        "<b>Online Non-Voice Formula:</b> CSAT = (Count[5] + Count[4]) / Total Rated × 100%",
        sub_st
    ))
    img_row2 = Table([[_rl_img("hotline_nss", 385, 210), _rl_img("online_csat", 385, 210)]], colWidths=[390, 390])
    img_row2.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(img_row2)
    story.append(Spacer(1, 6))

    h_tbl_data = [["Hotline (Voice) Country", "Tickets", "Matched", "Rated", "5 (VS)", "4 (S)", "3,2,1", "NSS %", "Solved %"]]
    for _, r in hot_country_df.iterrows():
        h_tbl_data.append([
            str(r["Country"]), str(int(r["Total_Tickets"])), str(int(r["Matched"])), str(int(r["Rated_Sat"])),
            str(int(r["Score_5"])), str(int(r["Score_4"])), str(int(r["Score_321"])),
            _fmt_pct(r["NSS_%"], "-"), _fmt_pct(r["Solved_%"], "-")
        ])
    t_hot = Table(h_tbl_data, colWidths=[92, 38, 42, 34, 36, 32, 34, 42, 44], repeatRows=1)
    _style_tbl(t_hot, header_bg="#991B1B", fs=7.0)

    o_tbl_data = [["Online (Non-Voice) Country", "Tickets", "Matched", "Rated", "5", "4", "3,2,1", "CSAT %", "Solved %"]]
    for _, r in onl_country_df.iterrows():
        o_tbl_data.append([
            str(r["Country"]), str(int(r["Total_Tickets"])), str(int(r["Matched"])), str(int(r["Rated_Sat"])),
            str(int(r["Score_5"])), str(int(r["Score_4"])), str(int(r["Score_321"])),
            _fmt_pct(r["CSAT_%"], "-"), _fmt_pct(r["Solved_%"], "-")
        ])
    t_onl = Table(o_tbl_data, colWidths=[92, 38, 42, 34, 32, 32, 34, 44, 46], repeatRows=1)
    _style_tbl(t_onl, header_bg="#1E40AF", fs=7.0)

    pair_sat = Table([[t_hot, t_onl]], colWidths=[398, 398])
    pair_sat.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
    story.append(pair_sat)
    story.append(PageBreak())

    # --- PAGE 3 ---
    story.append(Paragraph("3. Selected Teams (LOB) Participation, Volume & Satisfaction Breakdown", sec_st))
    img_row3 = Table([[_rl_img("team_vol", 385, 200), _rl_img("team_part", 385, 200)]], colWidths=[390, 390])
    img_row3.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(img_row3)
    story.append(Spacer(1, 6))

    tm_data = [["Team (LOB)", "Team HC", "Active Agents", "Part. %", "Total Sends", "Hotline", "Online", "Avg/Agent", "Hotline NSS %", "Online CSAT %", "Solved %"]]
    for _, r in team_summary_df.iterrows():
        tm_data.append([
            str(r["LOB"]), str(int(r["Team HC"])), str(int(r["Active Agents"])),
            f"{r['Participation Rate (%)']:.1f}%", str(int(r["Total Sends"])),
            str(int(r["Hotline (Voice)"])), str(int(r["Online (Non-Voice)"])),
            f"{r['Avg Sends / Active Agent']:.1f}",
            _fmt_pct(r["Hotline NSS (%)"], "-"),
            _fmt_pct(r["Online CSAT (%)"], "-"),
            _fmt_pct(r["Solved Rate (%)"], "-"),
        ])
    if len(tm_data) == 1:
        tm_data.append(["No teams selected", "0", "0", "0.0%", "0", "0", "0", "0.0", "-", "-", "-"])
    t_tm = Table(tm_data, colWidths=[125, 52, 65, 52, 62, 52, 52, 58, 72, 72, 60], repeatRows=1)
    _style_tbl(t_tm, fs=7.2)
    story.append(t_tm)
    story.append(PageBreak())

    # --- PAGE 4+ ---
    story.append(Paragraph("4. Complete Agent Usage Leaderboard (All Active MEA Agents)", sec_st))
    img_row4 = Table([[_rl_img("top_agents", 385, 195), _rl_img("rating_dist", 385, 195)]], colWidths=[390, 390])
    img_row4.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(img_row4)
    story.append(Spacer(1, 6))

    ag_data = [["Agent ID", "Agent Name", "Team (LOB)", "Total", "Hotline", "Online", "Countries", "Hotline NSS", "Online CSAT", "Solved %"]]
    for _, r in agent_leader_df.iterrows():
        ag_data.append([
            str(r["Agent ID"]),
            Paragraph(str(r["Agent Name"]), wrap_st),
            Paragraph(str(r["LOB"]), wrap_st),
            str(int(r["Total Sends"])),
            str(int(r["Hotline (Voice)"])),
            str(int(r["Online (Non-Voice)"])),
            Paragraph(str(r["Countries"]), wrap_st),
            _fmt_pct(r["Hotline NSS (%)"], "-"),
            _fmt_pct(r["Online CSAT (%)"], "-"),
            _fmt_pct(r["Solved Rate (%)"], "-"),
        ])
    if len(ag_data) == 1:
        ag_data.append(["-", "No active MEA agents", "-", "0", "0", "0", "-", "-", "-", "-"])
    t_ag = Table(ag_data, colWidths=[82, 130, 100, 42, 46, 46, 130, 62, 62, 55], repeatRows=1)
    _style_tbl(t_ag, fs=7.0)
    story.append(t_ag)

    doc.build(story)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# MAIN STREAMLIT RENDER FUNCTION
# ==============================================================================
def render_report(agents_df, hc_df):
    st.title("🎬 MEA Video Knowledge Sharing, Satisfaction (NSS / CSAT) & Team Adoption Hub")
    st.markdown(
        "**Complete Automated Video Operations Report:**  \n"
        "• **Global & MEA Benchmarking:** Dynamically compares supported **MEA countries** & **Cairo Sites** against individual overseas markets/sites.  \n"
        "• **Auto-Matched Satisfaction Engine:** Matches Video tickets (`工单号`) directly against the **Voice/Hotline Ticket Sheet** (`ON Number` → **NSS**) and **Chat/Online Sheet** (`Conversation ID` → **CSAT & FCR**).  \n"
        "• **Customer-Facing Team Filter:** Select which teams (LOBs) to include in Team HC, Participation %, and Zero-Usage Coaching lists (non-customer teams like QA & Training are excluded by default)."
    )

    col_u1, col_u2, col_u3 = st.columns(3)
    with col_u1:
        vid_file = st.file_uploader(
            "📂 1. Upload Video Dashboard Excel (`原子视频知识运营看板.xlsx`):",
            type=["xlsx", "xls"],
            key="video_dashboard_uploader"
        )
    with col_u2:
        ccdesk_file = st.file_uploader(
            "📞 2. (Optional) Upload Voice/Hotline Sheet (`Online Service Ticket Details` / `CCDesk`):",
            type=["xlsx", "xls", "csv"],
            key="video_ccdesk_uploader"
        )
    with col_u3:
        hoss_file = st.file_uploader(
            "💬 3. (Optional) Upload Chat/Online Sheet (`Chat Tagging + FCR & C-SAT` / `Hoss`):",
            type=["xlsx", "xls", "csv"],
            key="video_hoss_uploader"
        )

    # Clean Roster & HC team names
    agents_clean = agents_df.copy()
    agents_clean["Consignee_U"] = agents_clean["Consignee"].astype(str).str.strip().str.upper()
    agents_clean["Submitter LOB"] = agents_clean["Submitter LOB"].astype(str).str.strip()
    hc_clean = hc_df.copy()
    hc_clean["LOB"] = hc_clean["LOB"].astype(str).str.strip()

    all_roster_lobs = sorted(list(set(
        [x for x in hc_clean["LOB"].tolist() if x and x.lower() != "nan"]
        + [x for x in agents_clean["Submitter LOB"].tolist() if x and x.lower() != "nan"]
    )))
    default_customer_lobs = [lob for lob in all_roster_lobs if not is_non_customer_facing_lob(lob)]
    if not default_customer_lobs:
        default_customer_lobs = all_roster_lobs

    # ==========================================================================
    # TEAM SELECTION & REPORT SCOPE SETTINGS
    # ==========================================================================
    with st.expander("👥 Team (LOB) Selection & Report Scope Settings (QA / Training Excluded by Default)", expanded=True):
        selected_lobs = st.multiselect(
            "Select Customer-Facing Teams (LOBs) to Include in Team Participation, HC & Zero-Usage Reports:",
            options=all_roster_lobs,
            default=default_customer_lobs,
            key="video_selected_lobs",
            help="Uncheck teams that do not handle customers (e.g. Quality Department, Training Department, Supervisors) so they are excluded from Team HC, Participation %, and Zero-Usage lists."
        )
        excluded_lobs = [l for l in all_roster_lobs if l not in selected_lobs]
        hc_map_all = dict(zip(hc_clean["LOB"], hc_clean["Team HC"]))
        sel_hc_total = sum(int(hc_map_all.get(l, 0)) for l in selected_lobs)
        all_hc_total = sum(int(hc_map_all.get(l, 0)) for l in all_roster_lobs)
        excl_txt = ", ".join(excluded_lobs) if excluded_lobs else "None"
        st.caption(
            f"✅ **Included:** {len(selected_lobs)}/{len(all_roster_lobs)} Teams ({sel_hc_total}/{all_hc_total} HC)  |  "
            f"🚫 **Excluded:** {excl_txt}"
        )

        c_set1, c_set2, c_set3 = st.columns([1.2, 1.2, 1])
        with c_set1:
            mea_countries = st.multiselect(
                "Supported MEA Countries:",
                options=sorted(list(set(COUNTRY_NORM_MAP.values()))),
                default=DEFAULT_MEA_COUNTRIES,
                key="video_mea_countries"
            )
        with c_set2:
            cairo_sites_str = st.text_input("Your Site Names (comma-separated):", value=", ".join(DEFAULT_CAIRO_SITES), key="video_cairo_sites")
            cairo_sites = [s.strip() for s in cairo_sites_str.split(",") if s.strip()]
        with c_set3:
            effective_only = st.checkbox(
                "Effective Hotline Surveys Only (`Effective = Y`)",
                value=True,
                key="video_effective_only",
                help="When checked, Hotline surveys explicitly marked Effective = N are excluded from NSS/Solved calculations."
            )

    if vid_file is None:
        return

    xls = pd.ExcelFile(vid_file)
    country_sheet = "海外-BY国家-BY区域站点11" if "海外-BY国家-BY区域站点11" in xls.sheet_names else None
    site_sheet = "海外-BY站点-BY区域站点111" if "海外-BY站点-BY区域站点111" in xls.sheet_names else None
    detail_sheet = "海外人员明细-海外明细表" if "海外人员明细-海外明细表" in xls.sheet_names else None

    if not detail_sheet:
        st.error(f"❌ Could not find '海外人员明细-海外明细表' in uploaded file. Sheets found: {xls.sheet_names}")
        return

    df_det_raw = pd.read_excel(xls, sheet_name=detail_sheet)
    df_country = pd.read_excel(xls, sheet_name=country_sheet) if country_sheet else pd.DataFrame(columns=["国家名", "发送量"])
    df_site = pd.read_excel(xls, sheet_name=site_sheet) if site_sheet else pd.DataFrame(columns=["站点名称", "发送量"])

    df_cc, cc_sheet_used = _read_uploaded_table(ccdesk_file, mode="hotline")
    if df_cc is None and "CCDesk Raw Data" in xls.sheet_names:
        df_cc = pd.read_excel(xls, sheet_name="CCDesk Raw Data")
        cc_sheet_used = "CCDesk Raw Data (Embedded)"

    df_hoss, hoss_sheet_used = _read_uploaded_table(hoss_file, mode="online")
    if df_hoss is None and "Hoss Raw Data" in xls.sheet_names:
        df_hoss = pd.read_excel(xls, sheet_name="Hoss Raw Data")
        hoss_sheet_used = "Hoss Raw Data (Embedded)"

    if len(df_country) > 0:
        df_country["Country"] = df_country["国家名"].apply(normalize_country)
        df_country = df_country.groupby("Country", as_index=False)["发送量"].sum().sort_values("发送量", ascending=False)

    df_det = df_det_raw[df_det_raw["操作时间"].notna()].copy()
    df_det.columns = [str(c).strip() for c in df_det.columns]
    df_det["Country_Norm"] = df_det["国家名"].apply(normalize_country)
    df_det["Channel"] = df_det["对象名称（新）"].map({"热线发送量": "Hotline", "在线发送量": "Online"}).fillna("Other")
    dt_parsed = pd.to_datetime(df_det["操作时间"], errors="coerce")
    df_det["Month"] = dt_parsed.dt.to_period("M").astype(str)
    df_det["Date_Str"] = dt_parsed.dt.strftime("%Y-%m-%d")
    df_det["Agent_ID_Upper"] = df_det["操作人账号"].astype(str).str.strip().str.upper()

    df_det = merge_satisfaction_sources(df_det, df_cc=df_cc, df_hoss=df_hoss, effective_only=effective_only)

    df_mea = df_det[df_det["Country_Norm"].isin(mea_countries)].copy()

    src_msgs = []
    if df_cc is not None:
        m_hot = int((df_mea["Channel"] == "Hotline").sum())
        m_hot_matched = int(((df_mea["Channel"] == "Hotline") & df_mea["Survey_Matched"]).sum())
        m_hot_rated = int(((df_mea["Channel"] == "Hotline") & df_mea["Sat_Score"].notna()).sum())
        src_msgs.append(f"📞 Voice/Hotline (`{cc_sheet_used}`, {len(df_cc):,} rows) → Matched **{m_hot_matched}/{m_hot}** MEA Video Tickets (**{m_hot_rated}** Rated)")
    if df_hoss is not None:
        m_onl = int((df_mea["Channel"] == "Online").sum())
        m_onl_matched = int(((df_mea["Channel"] == "Online") & df_mea["Survey_Matched"]).sum())
        m_onl_rated = int(((df_mea["Channel"] == "Online") & df_mea["Sat_Score"].notna()).sum())
        src_msgs.append(f"💬 Chat/Online (`{hoss_sheet_used}`, {len(df_hoss):,} rows) → Matched **{m_onl_matched}/{m_onl}** MEA Video Tickets (**{m_onl_rated}** Rated)")
    if src_msgs:
        st.success("✅ Auto-matched satisfaction data:  \n" + "  \n".join(src_msgs))

    roster_name_map = dict(zip(agents_clean["Consignee_U"], agents_clean["Submitter Name"]))
    roster_lob_map = dict(zip(agents_clean["Consignee_U"], agents_clean["Submitter LOB"]))

    df_mea["Agent Name"] = df_mea["Agent_ID_Upper"].map(roster_name_map).fillna("Unknown Agent")
    df_mea["LOB"] = df_mea["Agent_ID_Upper"].map(roster_lob_map).fillna("Unassigned LOB")

    unmapped_mask = df_mea["Agent Name"] == "Unknown Agent"
    if unmapped_mask.any():
        unmapped_ids = sorted(df_mea.loc[unmapped_mask, "Agent_ID_Upper"].unique().tolist())
        with st.expander(f"⚠️ {len(unmapped_ids)} Unmapped Agent IDs in MEA Video Log — Click to Assign to Master Roster:", expanded=False):
            new_rows = pd.DataFrame({
                "Consignee": unmapped_ids,
                "Submitter Name": ["" for _ in unmapped_ids],
                "Submitter LOB": [selected_lobs[0] if selected_lobs else (all_roster_lobs[0] if all_roster_lobs else "Egypt Hotline") for _ in unmapped_ids]
            })
            edited_new = st.data_editor(
                new_rows,
                column_config={"Submitter LOB": st.column_config.SelectboxColumn("Submitter LOB", options=all_roster_lobs)},
                use_container_width=True,
                key="video_unmapped_editor"
            )
            if st.button("✅ Save New Agents to Master Roster & Re-Map", key="save_video_agents_btn"):
                valid_new = edited_new[edited_new["Submitter Name"].astype(str).str.strip() != ""]
                if len(valid_new) > 0:
                    comb = pd.concat([agents_df, valid_new], ignore_index=True).drop_duplicates(subset=["Consignee"], keep="last")
                    save_master_roster(comb, hc_df)
                    st.rerun()

    # ==========================================================================
    # BUILD ALL ANALYTICS TABLES (RESPECTING SELECTED TEAMS)
    # ==========================================================================
    df_mea_hot = df_mea[df_mea["Channel"] == "Hotline"]
    df_mea_onl = df_mea[df_mea["Channel"] == "Online"]
    hot_m = calc_channel_satisfaction_metrics(df_mea_hot, is_hotline=True)
    onl_m = calc_channel_satisfaction_metrics(df_mea_onl, is_hotline=False)

    hot_c_rows, onl_c_rows = [], []
    for c in mea_countries:
        mh = calc_channel_satisfaction_metrics(df_mea_hot[df_mea_hot["Country_Norm"] == c], is_hotline=True)
        mo = calc_channel_satisfaction_metrics(df_mea_onl[df_mea_onl["Country_Norm"] == c], is_hotline=False)
        hot_c_rows.append({"Country": c, **mh})
        onl_c_rows.append({"Country": c, **mo})
    hot_c_rows.append({"Country": "MEA Total", **hot_m})
    onl_c_rows.append({"Country": "MEA Total", **onl_m})
    hot_country_df = pd.DataFrame(hot_c_rows)
    onl_country_df = pd.DataFrame(onl_c_rows)

    rated_cols = [c for c in [
        "Date_Str", "WO_Key", "Channel", "Country_Norm", "Agent_ID_Upper", "Agent Name", "LOB",
        "Match_Source", "Sat_Score", "Sat_Label", "Solved_Cat", "Survey_Effective",
        "Voice_Source_Channel", "Skill_Group_Hoss", "Chat_Platform", "Dissat_Reason", "工单一级业务类型名称"
    ] if c in df_mea.columns]
    rated_tickets_df = df_mea[df_mea["Sat_Score"].notna() | (df_mea["Solved_Cat"] != "No Response")][rated_cols].copy()

    # Team (LOB) Summary: ONLY selected teams (+ Unassigned LOB if unmapped active agents exist)
    included_lobs_list = sorted(list(selected_lobs))
    if (df_mea["LOB"] == "Unassigned LOB").any():
        included_lobs_list.append("Unassigned LOB")

    team_rows = []
    for lob in included_lobs_list:
        sub = df_mea[df_mea["LOB"] == lob]
        hc = int(hc_map_all.get(lob, max(1, sub["Agent_ID_Upper"].nunique()))) if lob != "Unassigned LOB" else int(sub["Agent_ID_Upper"].nunique())
        act_ag = int(sub["Agent_ID_Upper"].nunique())
        tot_sends = len(sub)
        sub_h = sub[sub["Channel"] == "Hotline"]
        sub_o = sub[sub["Channel"] == "Online"]
        tm_h = calc_channel_satisfaction_metrics(sub_h, is_hotline=True)
        tm_o = calc_channel_satisfaction_metrics(sub_o, is_hotline=False)
        tm_all = calc_channel_satisfaction_metrics(sub, is_hotline=False)
        team_rows.append({
            "LOB": lob,
            "Team HC": hc,
            "Active Agents": act_ag,
            "Zero-Usage Agents": max(0, hc - act_ag) if lob != "Unassigned LOB" else 0,
            "Participation Rate (%)": round(act_ag / hc * 100, 1) if hc > 0 else 0.0,
            "Total Sends": tot_sends,
            "Hotline (Voice)": len(sub_h),
            "Online (Non-Voice)": len(sub_o),
            "Avg Sends / Active Agent": round(tot_sends / act_ag, 1) if act_ag > 0 else 0.0,
            "Hotline Rated": tm_h["Rated_Sat"],
            "Hotline NSS (%)": tm_h["NSS_%"],
            "Online Rated": tm_o["Rated_Sat"],
            "Online CSAT (%)": tm_o["CSAT_%"],
            "Solved Rate (%)": tm_all["Solved_%"],
        })
    team_summary_df = pd.DataFrame(team_rows).sort_values(["Total Sends", "Participation Rate (%)"], ascending=[False, False]) if team_rows else pd.DataFrame(
        columns=["LOB", "Team HC", "Active Agents", "Zero-Usage Agents", "Participation Rate (%)", "Total Sends", "Hotline (Voice)", "Online (Non-Voice)", "Avg Sends / Active Agent", "Hotline Rated", "Hotline NSS (%)", "Online Rated", "Online CSAT (%)", "Solved Rate (%)"]
    )

    # Agent Leaderboard: filtered to selected teams (+ Unassigned LOB if present)
    df_mea_teams = df_mea[df_mea["LOB"].isin(included_lobs_list)].copy()
    ag_rows = []
    for (aid, aname, alob), grp in df_mea_teams.groupby(["Agent_ID_Upper", "Agent Name", "LOB"]):
        gh = grp[grp["Channel"] == "Hotline"]
        go = grp[grp["Channel"] == "Online"]
        am_h = calc_channel_satisfaction_metrics(gh, is_hotline=True)
        am_o = calc_channel_satisfaction_metrics(go, is_hotline=False)
        am_a = calc_channel_satisfaction_metrics(grp, is_hotline=False)
        ag_rows.append({
            "Agent ID": aid,
            "Agent Name": aname,
            "LOB": alob,
            "Total Sends": len(grp),
            "Hotline (Voice)": len(gh),
            "Online (Non-Voice)": len(go),
            "Countries": ", ".join(sorted(grp["Country_Norm"].unique())),
            "Hotline Rated": am_h["Rated_Sat"],
            "Hotline NSS (%)": am_h["NSS_%"],
            "Online Rated": am_o["Rated_Sat"],
            "Online CSAT (%)": am_o["CSAT_%"],
            "Solved Rate (%)": am_a["Solved_%"],
        })
    agent_leader_df = pd.DataFrame(ag_rows).sort_values("Total Sends", ascending=False) if ag_rows else pd.DataFrame(
        columns=["Agent ID", "Agent Name", "LOB", "Total Sends", "Hotline (Voice)", "Online (Non-Voice)", "Countries", "Hotline Rated", "Hotline NSS (%)", "Online Rated", "Online CSAT (%)", "Solved Rate (%)"]
    )

    # Zero-Usage Roster Agents: ONLY from selected customer-facing teams!
    active_ids_set = set(df_mea["Agent_ID_Upper"].unique())
    agents_selected_roster = agents_clean[agents_clean["Submitter LOB"].isin(selected_lobs)]
    zero_usage_df = agents_selected_roster[~agents_selected_roster["Consignee_U"].isin(active_ids_set)][["Consignee", "Submitter Name", "Submitter LOB"]].rename(
        columns={"Consignee": "Agent ID", "Submitter Name": "Agent Name", "Submitter LOB": "LOB"}
    ).sort_values(["LOB", "Agent Name"])

    # ==========================================================================
    # TOP KPI BANNER
    # ==========================================================================
    total_ov = int(df_country["发送量"].sum()) if len(df_country) else len(df_det)
    mea_total = int(df_country[df_country["Country"].isin(mea_countries)]["发送量"].sum()) if len(df_country) else len(df_mea)
    cairo_total = int(df_site[df_site["站点名称"].isin(cairo_sites)]["发送量"].sum()) if len(df_site) else 0
    reg_teams = team_summary_df[team_summary_df["LOB"] != "Unassigned LOB"]
    active_teams_cnt = int((reg_teams["Total Sends"] > 0).sum())

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("MEA Total Sends", f"{mea_total}", f"{mea_total/max(1,total_ov)*100:.1f}% of Overseas")
    k2.metric("Cairo Sites Sends", f"{cairo_total}", f"{cairo_total/max(1,mea_total)*100:.1f}% of MEA")
    k3.metric("Active Teams (LOB)", f"{active_teams_cnt} / {len(reg_teams)}", f"{int(reg_teams['Active Agents'].sum())}/{int(reg_teams['Team HC'].sum())} HC")
    k4.metric("Active MEA Agents", f"{agent_leader_df['Agent ID'].nunique() if len(agent_leader_df) else 0}", f"{len(zero_usage_df)} Selected @ 0 sends")
    k5.metric("Hotline Voice NSS", _fmt_pct(hot_m["NSS_%"]), f"n={hot_m['Rated_Sat']}/{hot_m['Matched']} | Solved {_fmt_pct(hot_m['Solved_%'])}")
    k6.metric("Online Non-Voice CSAT", _fmt_pct(onl_m["CSAT_%"]), f"n={onl_m['Rated_Sat']}/{onl_m['Matched']} | Solved {_fmt_pct(onl_m['Solved_%'])}")

    st.divider()

    # ==========================================================================
    # INTERACTIVE TABS
    # ==========================================================================
    t1, t2, t3, t4, t5 = st.tabs([
        "👥 1. Teams & Agents Adoption",
        "⭐ 2. Satisfaction: Hotline (NSS) vs. Online (CSAT)",
        "🌍 3. MEA vs. Global Markets & Sites",
        "📈 4. Trends & Top Issues",
        "🗂️ 5. Complete Enriched MEA Data"
    ])

    with t1:
        st.subheader("1. Team (LOB) Participation & Agent Usage Breakdown")
        c_t1, c_t2 = st.columns(2)
        with c_t1:
            fig_t = px.bar(
                team_summary_df[team_summary_df["Total Sends"] > 0],
                x="LOB", y=["Hotline (Voice)", "Online (Non-Voice)"],
                barmode="stack", title="Video Sends by Selected Team (Hotline vs. Online)",
                color_discrete_sequence=["#E3063E", "#2563EB"]
            )
            st.plotly_chart(fig_t, use_container_width=True)
        with c_t2:
            fig_p = px.bar(
                reg_teams,
                x="LOB", y="Participation Rate (%)",
                title="Team Participation Rate (% of Headcount Using Videos)",
                text_auto=".1f", color_discrete_sequence=["#16A34A"]
            )
            st.plotly_chart(fig_p, use_container_width=True)

        st.markdown("##### Selected Customer-Facing Teams Summary Table (Includes NSS, CSAT & Solved %)")
        st.dataframe(team_summary_df, use_container_width=True, hide_index=True)

        st.markdown("##### Agent Leaderboard & Team Drill-Down")
        sel_team = st.selectbox("Filter by Team (LOB):", options=["All Selected Teams"] + included_lobs_list, key="vid_team_filter")
        col_ag1, col_ag2 = st.columns([2.2, 1])
        with col_ag1:
            st.markdown("**Active Agents Who Shared Videos:**")
            f_ag = agent_leader_df if sel_team == "All Selected Teams" else agent_leader_df[agent_leader_df["LOB"] == sel_team]
            st.dataframe(f_ag, use_container_width=True, hide_index=True)
        with col_ag2:
            st.markdown("**Selected Roster Agents With 0 Video Sends:**")
            f_zero = zero_usage_df if sel_team == "All Selected Teams" else zero_usage_df[zero_usage_df["LOB"] == sel_team]
            st.dataframe(f_zero, use_container_width=True, hide_index=True)

    with t2:
        st.subheader("2. Separated Customer Satisfaction: Hotline Voice (NSS) vs. Online Non-Voice (CSAT)")
        st.info(
            "📌 **Calculation Rules Applied:**  \n"
            "• **Hotline (Voice) — NSS:** `(Count[5 / Very Satisfied] − Count[3 / Normal, 2 / Unsatisfactory, 1 / Very Unsatisfied]) / Total Rated × 100%`  \n"
            "• **Online (Non-Voice) — CSAT:** `(Count[5] + Count[4]) / Total Rated × 100%`  \n"
            "• **Matching Logic:** Video `工单号` is matched case-insensitively against Voice `ON Number` and Chat `Conversation ID`."
        )
        col_h, col_o = st.columns(2)
        with col_h:
            st.markdown("#### 📞 Hotline (Voice) — NSS")
            hm1, hm2, hm3 = st.columns(3)
            hm1.metric("Hotline NSS", _fmt_pct(hot_m["NSS_%"]), f"({hot_m['Score_5']}−{hot_m['Score_321']})/{hot_m['Rated_Sat']}")
            hm2.metric("Solved Rate", _fmt_pct(hot_m["Solved_%"]), f"{hot_m['Solved_Yes']}/{hot_m['Rated_Solved']}")
            hm3.metric("Survey Rate", f"{hot_m['Survey_Rate_%']:.1f}%", f"{hot_m['Rated_Sat']}/{hot_m['Matched']} matched")
            st.dataframe(
                hot_country_df[["Country", "Total_Tickets", "Matched", "Rated_Sat", "Score_5", "Score_4", "Score_3", "Score_2", "Score_1", "NSS_%", "Solved_%"]],
                use_container_width=True, hide_index=True
            )
        with col_o:
            st.markdown("#### 💬 Online (Non-Voice) — CSAT")
            om1, om2, om3 = st.columns(3)
            om1.metric("Online CSAT", _fmt_pct(onl_m["CSAT_%"]), f"({onl_m['Score_5']}+{onl_m['Score_4']})/{onl_m['Rated_Sat']}")
            om2.metric("Solved Rate", _fmt_pct(onl_m["Solved_%"]), f"{onl_m['Solved_Yes']}/{onl_m['Rated_Solved']}")
            om3.metric("Survey Rate", f"{onl_m['Survey_Rate_%']:.1f}%", f"{onl_m['Rated_Sat']}/{onl_m['Matched']} matched")
            st.dataframe(
                onl_country_df[["Country", "Total_Tickets", "Matched", "Rated_Sat", "Score_5", "Score_4", "Score_3", "Score_2", "Score_1", "CSAT_%", "Solved_%"]],
                use_container_width=True, hide_index=True
            )

        st.markdown(f"##### 📋 All Rated MEA Video Tickets ({len(rated_tickets_df)} Tickets)")
        if len(rated_tickets_df) > 0:
            st.dataframe(rated_tickets_df, use_container_width=True, hide_index=True)
        else:
            st.caption("No rated MEA video tickets matched the uploaded Voice/Chat satisfaction files.")

    with t3:
        st.subheader("3. MEA vs. Top Individual Overseas Markets & Site Benchmarking")
        non_mea = df_country[~df_country["Country"].isin(mea_countries)].head(10)
        comp_df = pd.concat([pd.DataFrame([{"Country": f"MEA ({len(mea_countries)} Countries)", "发送量": mea_total}]), non_mea], ignore_index=True).sort_values("发送量", ascending=False)
        fig_c = px.bar(
            comp_df, x="Country", y="发送量", text_auto=True,
            title=f"MEA ({mea_total}) vs. Top Individual Overseas Markets",
            color=comp_df["Country"].apply(lambda x: "MEA" if x.startswith("MEA") else "Other"),
            color_discrete_map={"MEA": "#E3063E", "Other": "#94A3B8"}
        )
        st.plotly_chart(fig_c, use_container_width=True)
        c_g1, c_g2 = st.columns(2)
        with c_g1:
            st.markdown("##### Site Summary")
            st.dataframe(df_site.rename(columns={"站点名称": "Site", "发送量": "Total Sends"}), use_container_width=True, hide_index=True)
        with c_g2:
            st.markdown("##### Country Summary (All Overseas)")
            st.dataframe(df_country.rename(columns={"发送量": "Total Sends"}), use_container_width=True, hide_index=True)

    with t4:
        st.subheader("4. Volume Trajectory & Top Issue Categories")
        t_col = "Month" if df_mea["Month"].nunique() > 1 else "Date_Str"
        m_mea = df_mea.groupby([t_col, "Channel"], as_index=False)["Agent_ID_Upper"].count().rename(columns={"Agent_ID_Upper": "Tickets"})
        fig_m = px.bar(m_mea, x=t_col, y="Tickets", color="Channel", barmode="group", text_auto=True,
                       title=f"MEA {'Monthly' if t_col == 'Month' else 'Daily'} Video Sharing Trend (Hotline vs. Online)",
                       color_discrete_map={"Hotline": "#E3063E", "Online": "#2563EB"})
        st.plotly_chart(fig_m, use_container_width=True)
        issue_col = _find_col(df_mea.columns, ["工单一级业务类型名称", "Issue Category", "Level 1"])
        if issue_col:
            iss_df = df_mea[issue_col].dropna().value_counts().reset_index()
            iss_df.columns = ["Issue Category", "Tickets"]
            st.dataframe(iss_df, use_container_width=True, hide_index=True)

    with t5:
        st.subheader("5. Complete Enriched MEA Ticket Log")
        show_cols = [c for c in [
            "Date_Str", "WO_Key", "Country_Norm", "Channel", "Agent_ID_Upper", "Agent Name", "LOB",
            "Match_Source", "Survey_Matched", "Sat_Score", "Sat_Label", "Solved_Cat", "Survey_Effective",
            "Voice_Source_Channel", "Skill_Group_Hoss", "Chat_Platform", "Dissat_Reason", "工单一级业务类型名称"
        ] if c in df_mea.columns]
        st.dataframe(df_mea[show_cols], use_container_width=True, hide_index=True)

    st.divider()

    # ==========================================================================
    # ONE-CLICK EXPORTS (PPTX + EXECUTIVE PDF + COMPLETE 10-SHEET EXCEL)
    # ==========================================================================
    charts = build_all_report_charts(
        df_country, df_site, df_det, df_mea, team_summary_df, agent_leader_df,
        hot_m, onl_m, hot_country_df, onl_country_df, mea_countries, cairo_sites
    )

    exec_kpi_df = pd.DataFrame([
        {"Metric": "Total Overseas Sends", "Value": total_ov},
        {"Metric": f"MEA Supported ({len(mea_countries)} Countries) Sends", "Value": mea_total},
        {"Metric": f"Cairo Sites ({' + '.join(cairo_sites)}) Sends", "Value": cairo_total},
        {"Metric": "MEA Detail Log Tickets", "Value": len(df_mea)},
        {"Metric": "Selected Customer-Facing Teams", "Value": f"{len(reg_teams)} Teams ({int(reg_teams['Team HC'].sum())} HC)"},
        {"Metric": "Excluded Non-Customer Teams", "Value": excl_txt},
        {"Metric": "Active Teams (LOB)", "Value": f"{active_teams_cnt} / {len(reg_teams)}"},
        {"Metric": "Active Agents (Selected Teams)", "Value": int(agent_leader_df["Agent ID"].nunique()) if len(agent_leader_df) else 0},
        {"Metric": "Hotline (Voice) Matched / Total", "Value": f"{hot_m['Matched']} / {hot_m['Total_Tickets']}"},
        {"Metric": "Hotline (Voice) NSS %", "Value": f"{_fmt_pct(hot_m['NSS_%'])} (5:{hot_m['Score_5']}, 4:{hot_m['Score_4']}, 3-1:{hot_m['Score_321']}, n={hot_m['Rated_Sat']})"},
        {"Metric": "Hotline (Voice) Solved %", "Value": f"{_fmt_pct(hot_m['Solved_%'])} ({hot_m['Solved_Yes']}/{hot_m['Rated_Solved']})"},
        {"Metric": "Online (Non-Voice) Matched / Total", "Value": f"{onl_m['Matched']} / {onl_m['Total_Tickets']}"},
        {"Metric": "Online (Non-Voice) CSAT %", "Value": f"{_fmt_pct(onl_m['CSAT_%'])} (5:{onl_m['Score_5']}, 4:{onl_m['Score_4']}, 3-1:{onl_m['Score_321']}, n={onl_m['Rated_Sat']})"},
        {"Metric": "Online (Non-Voice) Solved %", "Value": f"{_fmt_pct(onl_m['Solved_%'])} ({onl_m['Solved_Yes']}/{onl_m['Rated_Solved']})"},
    ])

    dl1, dl2, dl3 = st.columns(3)
    with dl1:
        pptx_bytes = generate_executive_pptx_bytes(
            df_country, df_site, df_mea, team_summary_df, agent_leader_df, zero_usage_df,
            hot_m, onl_m, charts, mea_countries, cairo_sites
        )
        st.download_button(
            label="📊 Download 6-Slide Executive PowerPoint (.pptx)",
            data=pptx_bytes,
            file_name="MEA_Video_Sharing_Executive_Report.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
            use_container_width=True
        )
    with dl2:
        pdf_bytes = generate_video_pdf_bytes(
            df_country, df_site, df_mea, team_summary_df, agent_leader_df,
            hot_m, onl_m, hot_country_df, onl_country_df, charts, mea_countries, cairo_sites
        )
        st.download_button(
            label="📄 Download Full Executive PDF Report (All Tables + Charts)",
            data=pdf_bytes,
            file_name="MEA_Video_Sharing_Full_Executive_Report.pdf",
            mime="application/pdf",
            use_container_width=True
        )
    with dl3:
        excel_bytes = export_styled_excel({
            "Executive_KPIs": exec_kpi_df,
            "Rated_Video_Tickets": rated_tickets_df,
            "Team_Participation": team_summary_df,
            "Agent_Leaderboard": agent_leader_df,
            "Zero_Usage_Agents": zero_usage_df,
            "Hotline_NSS_By_Country": hot_country_df,
            "Online_CSAT_By_Country": onl_country_df,
            "Country_Summary": df_country.rename(columns={"发送量": "Total Sends"}),
            "Site_Summary": df_site.rename(columns={"站点名称": "Site", "发送量": "Total Sends"}),
            "Enriched_MEA_Raw": df_mea
        })
        st.download_button(
            label="📥 Download Complete 10-Sheet Excel Workbook (.xlsx)",
            data=excel_bytes,
            file_name="MEA_Video_Sharing_Full_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
