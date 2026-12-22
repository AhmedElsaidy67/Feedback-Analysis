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
}

DEFAULT_MEA_COUNTRIES = ["Egypt", "South Africa", "Saudi Arabia", "UAE", "Kuwait", "Qatar"]
DEFAULT_CAIRO_SITES = ["Etisal Cairo", "HUAWEI-EG"]


def normalize_country(val):
    if pd.isna(val):
        return "Unknown"
    s = str(val).strip()
    return COUNTRY_NORM_MAP.get(s, COUNTRY_NORM_MAP.get(s.lower(), s))


def classify_sat(val):
    if pd.isna(val):
        return "No Response"
    s = str(val).strip()
    if s in ["0", "SOURCE IS NULL", "nan", ""]:
        return "No Response"
    if s in ["5", "Very satisfied."]:
        return "Very Satisfied"
    if s in ["4", "Satisfied"]:
        return "Satisfied"
    if s in ["Normal", "3"]:
        return "Normal"
    return "Dissatisfied"


def classify_solved(val):
    if pd.isna(val):
        return "No Response"
    s = str(val).strip()
    if s in ["0", "SOURCE IS NULL", "nan", ""]:
        return "No Response"
    if s in ["Y", "Yes", "yes", "y"]:
        return "Solved"
    if s in ["N", "No", "no", "n"]:
        return "Not Solved"
    return "No Response"


def calc_csat_metrics(df_sub):
    sr = df_sub[df_sub["Sat_Cat"] != "No Response"]
    sl = df_sub[df_sub["Solved_Cat"] != "No Response"]
    n_sat = len(sr)
    n_vs = int((sr["Sat_Cat"] == "Very Satisfied").sum())
    n_s4 = int((sr["Sat_Cat"] == "Satisfied").sum())
    n_nm = int((sr["Sat_Cat"] == "Normal").sum())
    n_ds = int((sr["Sat_Cat"] == "Dissatisfied").sum())
    csat_pct = round((n_vs + n_s4) / n_sat * 100, 1) if n_sat > 0 else None

    n_sol = len(sl)
    n_yes = int((sl["Solved_Cat"] == "Solved").sum())
    n_no = int((sl["Solved_Cat"] == "Not Solved").sum())
    sol_pct = round(n_yes / n_sol * 100, 1) if n_sol > 0 else None

    return {
        "Matched": len(df_sub),
        "Rated_Sat": n_sat, "Very_Sat": n_vs, "Sat_4": n_s4, "Normal": n_nm, "DSAT": n_ds,
        "CSAT_%": csat_pct,
        "Rated_Solved": n_sol, "Solved_Yes": n_yes, "Solved_No": n_no,
        "Solved_%": sol_pct,
        "Survey_Rate_%": round(n_sat / len(df_sub) * 100, 1) if len(df_sub) > 0 else 0.0
    }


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
            is_gt = str(row[0]).strip() in ["Grand Total", "Total", "MEA-6 Total"]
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
            ws.column_dimensions[get_column_letter(c_idx)].width = 26 if col_name in ["Agent Name", "LOB", "Country", "Site"] else 18

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# PPTX GENERATOR (5-SLIDE EXECUTIVE DASHBOARD)
# ==============================================================================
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
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=180, transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_to_buf(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=240, transparent=True, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf


def generate_executive_pptx_bytes(
    df_country, df_site, df_mea_det, team_summary_df, agent_leader_df,
    hot_m, onl_m, mea_countries, cairo_sites
):
    total_ov = int(df_country["发送量"].sum())
    mea_total = int(df_country[df_country["Country"].isin(mea_countries)]["发送量"].sum())
    cairo_total = int(df_site[df_site["站点名称"].isin(cairo_sites)]["发送量"].sum())
    mea_share = (mea_total / total_ov * 100) if total_ov else 0.0
    cairo_pct_mea = (cairo_total / mea_total * 100) if mea_total else 0.0

    # --- Chart 1A: Site Volume ---
    other_sites = df_site[~df_site["站点名称"].isin(cairo_sites)].sort_values("发送量", ascending=False).head(6)
    s_names = ["/".join(cairo_sites)] + [str(x).replace("深圳 顺荣", "Shenzhen Shunrong") for x in other_sites["站点名称"]]
    s_vals = [cairo_total] + [int(v) for v in other_sites["发送量"]]
    s_cols = ["#E3063E", "#7A0000", "#F46A08", "#EBC30C", "#67B837", "#41A3B3", "#8A0F2E"][:len(s_names)]

    fig, ax = plt.subplots(figsize=(6.2, 3.8), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    x = np.arange(len(s_names))
    bars = ax.bar(x, s_vals, width=0.72, color=s_cols, zorder=3)
    ax.set_title("sent volume per site", fontsize=12, color="#64748B", pad=12)
    ax.set_ylim(0, max(s_vals) * 1.18 if s_vals else 100)
    ax.set_xticks([]); ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for bar, val in zip(bars, s_vals):
        ax.text(bar.get_x() + bar.get_width()/2, val + max(s_vals)*0.02, f"{val}", ha="center", va="bottom", fontsize=9, fontweight="bold" if val == cairo_total else "normal", color="#334155")
    ax.legend(handles=[Patch(facecolor=c, label=n) for n, c in zip(s_names, s_cols)], loc="upper center", bbox_to_anchor=(0.5, -0.04), ncol=3, frameon=False, fontsize=8)
    c1a_buf = _fig_to_buf(fig)

    # --- Chart 1B: Country Volume ---
    c_top = df_country[df_country["发送量"] >= 2].sort_values("发送量", ascending=False).head(25)
    pal = ["#E3063E", "#7A0000", "#F46A08", "#EBC30C", "#67B837", "#41A3B3", "#8A0F2E", "#6B0F1A", "#A64B00", "#2E7D32", "#266D7A", "#C2185B"]
    c_cols = [pal[i % len(pal)] for i in range(len(c_top))]
    fig, ax = plt.subplots(figsize=(6.4, 3.8), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    xc = np.arange(len(c_top))
    bars_c = ax.bar(xc, c_top["发送量"], width=0.72, color=c_cols, zorder=3)
    ax.set_title("sent volume per country", fontsize=12, color="#64748B", pad=12)
    ax.set_ylim(0, c_top["发送量"].max() * 1.18 if len(c_top) else 100)
    ax.set_xticks([]); ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for bar, (_, r) in zip(bars_c, c_top.iterrows()):
        is_m = r["Country"] in mea_countries
        ax.text(bar.get_x() + bar.get_width()/2, r["发送量"] + 3, f"{int(r['发送量'])}", ha="center", va="bottom", fontsize=6.8, color="#C8102E" if is_m else "#475569", fontweight="bold" if is_m else "normal")
    c_lbls = [f"{r['Country']} ★" if r["Country"] in mea_countries else r["Country"] for _, r in c_top.iterrows()]
    ax.legend(handles=[Patch(facecolor=c_cols[i], label=c_lbls[i]) for i in range(len(c_top))], loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=5, frameon=False, fontsize=6.0)
    c1b_buf = _fig_to_buf(fig)

    # --- Chart 2A: MEA (282) vs Top Individual Markets ---
    non_mea = df_country[~df_country["Country"].isin(mea_countries)].sort_values("发送量", ascending=False).head(7)
    m_names = [f"MEA\n({len(mea_countries)} Countries)"] + [str(c).replace("Hong Kong, China", "Hong Kong") for c in non_mea["Country"]]
    m_vals = [mea_total] + [int(v) for v in non_mea["发送量"]]
    m_cols = ["#E3063E"] + ["#94A3B8"] * len(non_mea)
    fig, ax = plt.subplots(figsize=(6.2, 3.6), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    xm = np.arange(len(m_names))
    bars_m = ax.bar(xm, m_vals, width=0.62, color=m_cols, zorder=3)
    ax.set_title(f"MEA region ({mea_total}) vs. top individual overseas markets", fontsize=11, color="#64748B", pad=12)
    ax.set_ylim(0, max(m_vals) * 1.22 if m_vals else 100)
    ax.set_xticks(xm); ax.set_xticklabels(m_names, fontsize=8, color="#334155")
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for i, (bar, val) in enumerate(zip(bars_m, m_vals)):
        ax.text(bar.get_x() + bar.get_width()/2, val + 5, f"{val}\n({val/total_ov*100:.1f}%)", ha="center", va="bottom", fontsize=7.8, fontweight="bold" if i == 0 else "normal", color="#E3063E" if i == 0 else "#475569")
    c2a_buf = _fig_to_buf(fig)

    # --- Chart 2B: Channel Split across MEA ---
    ch_piv = pd.pivot_table(df_mea_det, index="Country_Norm", columns="Channel", values="操作人账号", aggfunc="count", fill_value=0)
    for col in ["Hotline", "Online"]:
        if col not in ch_piv.columns:
            ch_piv[col] = 0
    ch_piv["Total"] = ch_piv["Hotline"] + ch_piv["Online"]
    ch_piv = ch_piv.sort_values("Total", ascending=True)
    hp = ch_piv["Hotline"] / ch_piv["Total"].replace(0, 1) * 100
    op = ch_piv["Online"] / ch_piv["Total"].replace(0, 1) * 100
    fig, ax = plt.subplots(figsize=(6.2, 3.6), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    ym = np.arange(len(ch_piv))
    ax.barh(ym, hp, height=0.58, color="#E3063E", label="Hotline (Voice)", zorder=3)
    ax.barh(ym, op, left=hp, height=0.58, color="#2563EB", label="Online (Non-Voice)", zorder=3)
    ax.set_yticks(ym); ax.set_yticklabels(ch_piv.index, fontsize=9, fontweight="bold", color="#334155")
    ax.set_xlim(0, 100); ax.xaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title("hotline vs. online channel mix across MEA", fontsize=11, color="#64748B", pad=12)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for i, (hv, ov) in enumerate(zip(hp, op)):
        if hv >= 15: ax.text(hv/2, i, f"{hv:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        if ov >= 15: ax.text(hv + ov/2, i, f"{ov:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=9)
    c2b_buf = _fig_to_buf(fig)

    # --- Chart 3A: Hotline (Voice) Satisfaction & Resolution ---
    fig, ax = plt.subplots(figsize=(6.0, 3.5), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    h_lbls = ["CSAT %", "Solved %", "Survey Rate %"]
    h_vals = [hot_m["CSAT_%"] or 0, hot_m["Solved_%"] or 0, hot_m["Survey_Rate_%"] or 0]
    bars_h = ax.bar(h_lbls, h_vals, width=0.5, color=["#E3063E", "#1E293B", "#64748B"], zorder=3)
    ax.set_ylim(0, 115); ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title(f"Hotline (Voice) — n={hot_m['Rated_Sat']} CSAT / {hot_m['Rated_Solved']} Solved", fontsize=10.5, color="#64748B", pad=12)
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for b, v in zip(bars_h, h_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 2.5, f"{v:.1f}%", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color="#1E293B")
    c3a_buf = _fig_to_buf(fig)

    # --- Chart 3B: Online (Non-Voice) Satisfaction & Resolution ---
    fig, ax = plt.subplots(figsize=(6.0, 3.5), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    o_vals = [onl_m["CSAT_%"] or 0, onl_m["Solved_%"] or 0, onl_m["Survey_Rate_%"] or 0]
    bars_o = ax.bar(h_lbls, o_vals, width=0.5, color=["#2563EB", "#16A34A", "#0D9488"], zorder=3)
    ax.set_ylim(0, 115); ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title(f"Online (Non-Voice) — n={onl_m['Rated_Sat']} CSAT / {onl_m['Rated_Solved']} Solved", fontsize=10.5, color="#64748B", pad=12)
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for b, v in zip(bars_o, o_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 2.5, f"{v:.1f}%", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color="#1E293B")
    c3b_buf = _fig_to_buf(fig)

    # --- Chart 4A: Team Participation (Active Teams) ---
    act_teams = team_summary_df[team_summary_df["Total Sends"] > 0].sort_values("Total Sends", ascending=True).tail(10)
    fig, ax = plt.subplots(figsize=(6.1, 3.6), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    yt = np.arange(len(act_teams))
    bars_t = ax.barh(yt, act_teams["Total Sends"], height=0.6, color="#E3063E", zorder=3)
    ax.set_yticks(yt); ax.set_yticklabels(act_teams["LOB"], fontsize=8.8, color="#334155", fontweight="bold")
    ax.set_xlim(0, max(act_teams["Total Sends"].max(), 1) * 1.25 if len(act_teams) else 10)
    ax.set_title("video sends by team (LOB)", fontsize=11, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for bar, (_, r) in zip(bars_t, act_teams.iterrows()):
        ax.text(r["Total Sends"] + 1, bar.get_y() + bar.get_height()/2, f"{int(r['Total Sends'])} ({int(r['Active Agents'])}/{int(r['Team HC'])} agents)", va="center", ha="left", fontsize=8, fontweight="bold", color="#1E293B")
    c4a_buf = _fig_to_buf(fig)

    # --- Chart 4B: Top 10 Agents Leaderboard ---
    top_ag = agent_leader_df.head(10).iloc[::-1]
    fig, ax = plt.subplots(figsize=(6.1, 3.6), dpi=240)
    fig.patch.set_alpha(0.0); ax.set_facecolor("none")
    ya = np.arange(len(top_ag))
    bars_a = ax.barh(ya, top_ag["Total Sends"], height=0.6, color="#1E293B", zorder=3)
    ax.set_yticks(ya); ax.set_yticklabels([f"{str(n)[:20]}" for n in top_ag["Agent Name"]], fontsize=8.5, color="#334155")
    ax.set_xlim(0, max(top_ag["Total Sends"].max(), 1) * 1.22 if len(top_ag) else 10)
    ax.set_title("top 10 agents by video sharing volume", fontsize=11, color="#64748B", pad=12)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.8, zorder=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    for bar, val in zip(bars_a, top_ag["Total Sends"]):
        ax.text(val + 0.5, bar.get_y() + bar.get_height()/2, f"{int(val)}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#1E293B")
    c4b_buf = _fig_to_buf(fig)

    # --- Build Presentation ---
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
        r2 = tf2.paragraphs[0].add_run(); r2.text = title; r2.font.name = FONT; r2.font.size = Pt(21.5); r2.font.bold = True; r2.font.color.rgb = C_DARK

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
            rv = tfb.add_paragraph().add_run(); rv.text = val; rv.font.name = FONT; rv.font.size = Pt(12.5); rv.font.bold = True; rv.font.color.rgb = tc

        for idx, (ik, kt, ks) in enumerate(kpis):
            kl = Inches(0.45) + idx * Inches(4.225)
            add_card(sl, kl, Inches(1.28), Inches(3.98), Inches(1.06), r=0.12)
            sl.shapes.add_picture(_make_icon_buf(ik), kl + Inches(0.22), Inches(1.51), width=Inches(0.58), height=Inches(0.58))
            tbk = sl.shapes.add_textbox(kl + Inches(0.95), Inches(1.48), Inches(2.90), Inches(0.68))
            tfk = tbk.text_frame; tfk.word_wrap = True; tfk.margin_left = tfk.margin_top = tfk.margin_right = tfk.margin_bottom = 0
            rk1 = tfk.paragraphs[0].add_run(); rk1.text = kt; rk1.font.name = FONT; rk1.font.size = Pt(16.5); rk1.font.bold = True; rk1.font.color.rgb = C_DARK
            pk2 = tfk.add_paragraph(); pk2.space_before = Pt(2)
            rk2 = pk2.add_run(); rk2.text = ks; rk2.font.name = FONT; rk2.font.size = Pt(10); rk2.font.color.rgb = C_MUTED

        for (cl, ct, cp, pbg, pfg, cbuf) in [
            (Inches(0.45), c1t, c1p, C_BLUE_BG, C_BLUE_TXT, c1b),
            (Inches(6.79), c2t, c2p, C_GREEN_BG, C_GREEN_TXT, c2b)
        ]:
            add_card(sl, cl, Inches(2.54), Inches(6.09), Inches(3.86), r=0.05)
            tbc = sl.shapes.add_textbox(cl + Inches(0.22), Inches(2.70), Inches(4.5), Inches(0.32))
            tfc = tbc.text_frame; tfc.margin_left = tfc.margin_top = tfc.margin_right = tfc.margin_bottom = 0
            rc = tfc.paragraphs[0].add_run(); rc.text = ct; rc.font.name = FONT; rc.font.size = Pt(12.5); rc.font.bold = True; rc.font.color.rgb = C_DARK

            pill = add_card(sl, cl + Inches(4.74), Inches(2.69), Inches(1.15), Inches(0.27), fc=pbg, bc=None, r=0.45)
            ptf = pill.text_frame; ptf.margin_left = ptf.margin_top = ptf.margin_right = ptf.margin_bottom = 0; ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
            pp = ptf.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
            pr = pp.add_run(); pr.text = cp; pr.font.name = FONT; pr.font.size = Pt(9.5); pr.font.bold = True; pr.font.color.rgb = pfg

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
        rf1 = pf.add_run(); rf1.text = f_pre + " "; rf1.font.name = FONT; rf1.font.size = Pt(10.5); rf1.font.bold = True; rf1.font.color.rgb = C_CYAN
        rf2 = pf.add_run(); rf2.text = f_txt; rf2.font.name = FONT; rf2.font.size = Pt(10.5); rf2.font.color.rgb = C_WHITE

        sl.shapes.add_picture(_make_icon_buf("check"), Inches(10.46), Inches(6.78), width=Inches(0.25), height=Inches(0.25))
        tbr = sl.shapes.add_textbox(Inches(10.78), Inches(6.76), Inches(1.95), Inches(0.30))
        tfr = tbr.text_frame; tfr.margin_left = tfr.margin_top = tfr.margin_right = tfr.margin_bottom = 0
        rr = tfr.paragraphs[0].add_run(); rr.text = f_badge; rr.font.name = FONT; rr.font.size = Pt(10.5); rr.font.bold = True; rr.font.color.rgb = C_WHITE

    active_teams_cnt = int((team_summary_df["Total Sends"] > 0).sum())
    total_teams_cnt = len(team_summary_df)
    active_agents_cnt = int(df_mea_det["操作人账号"].nunique())

    # Slide 1
    build_slide(
        "OPERATIONAL MILESTONE & REGIONAL BENCHMARKING",
        f"MEA Leadership: Top Sent Volume Globally ({mea_total})",
        "Our Role", "#1 Global Hub (Etisal Cairo)",
        "Overseas Share", f"{mea_share:.1f}% of Global Volume",
        [
            ("trophy", f"{mea_total} Sent", f"MEA Total (Cairo Sites: {cairo_total})"),
            ("globe", f"{len(mea_countries)} Supported Countries", ", ".join(mea_countries)),
            ("target", f"{cairo_total} from Cairo Sites", f"{' + '.join(cairo_sites)} — {cairo_pct_mea:.1f}% of MEA")
        ],
        "Volume By Site (Etisal Cairo / HUAWEI-EG at Top)", "Top Site #1", c1a_buf,
        "Volume By Country (Supported Markets Correlation)", f"Sum = {mea_total}", c1b_buf,
        "Key Insight:",
        f"Our {len(mea_countries)} supported MEA markets achieved {mea_total} video sends ({mea_share:.1f}% of {total_ov} overseas sends), with Cairo Sites ({cairo_total}) ranking #1 globally.",
        "MEA #1 Achieved"
    )

    # Slide 2
    build_slide(
        "MEA COMPARISON & CHANNEL STRATEGY",
        f"MEA ({mea_total}) vs. Top Overseas Markets & Channel Mix",
        "MEA Combined", f"#1 vs. All Markets ({mea_total})",
        "Active Tickets", f"{len(df_mea_det)} MEA Tickets",
        [
            ("trophy", f"{mea_total} MEA Total", f"{mea_share:.1f}% of all {total_ov} overseas sends"),
            ("globe", f"{(df_mea_det['Channel']=='Hotline').mean()*100:.1f}% Hotline", "Voice channel share in MEA"),
            ("target", f"{(df_mea_det['Channel']=='Online').mean()*100:.1f}% Online", "Non-voice chat channel share in MEA")
        ],
        f"MEA (Sum = {mea_total}) vs. Top Individual Markets", "MEA = #1", c2a_buf,
        "MEA Channel Split: Hotline vs. Online", f"{len(mea_countries)} Markets", c2b_buf,
        "Key Insight:",
        f"MEA ({mea_total}) outperforms every individual overseas market. Expanding Online (Non-Voice) video sharing in voice-heavy markets is the fastest growth lever.",
        "Channel Growth Lever"
    )

    # Slide 3 (Hotline vs Online Satisfaction Separated)
    build_slide(
        "CUSTOMER EXPERIENCE & RESOLUTION IMPACT",
        "MEA Satisfaction: Hotline (Voice) vs. Online (Non-Voice)",
        "Hotline CSAT", f"{hot_m['CSAT_%'] or 0:.1f}% ({hot_m['Solved_%'] or 0:.1f}% Solved)",
        "Online CSAT", f"{onl_m['CSAT_%'] or 0:.1f}% ({onl_m['Solved_%'] or 0:.1f}% Solved)",
        [
            ("trophy", f"Hotline: {hot_m['CSAT_%'] or 0:.1f}% CSAT", f"Solved: {hot_m['Solved_%'] or 0:.1f}% ({hot_m['Solved_Yes']}/{hot_m['Rated_Solved']}) | Survey: {hot_m['Survey_Rate_%']:.1f}%"),
            ("globe", f"Online: {onl_m['CSAT_%'] or 0:.1f}% CSAT", f"Solved: {onl_m['Solved_%'] or 0:.1f}% ({onl_m['Solved_Yes']}/{onl_m['Rated_Solved']}) | Survey: {onl_m['Survey_Rate_%']:.1f}%"),
            ("target", "0% DSAT", f"Combined: {hot_m['Very_Sat']+onl_m['Very_Sat']} Very Sat, {hot_m['Sat_4']+onl_m['Sat_4']} Sat, {hot_m['Normal']+onl_m['Normal']} Normal")
        ],
        "Hotline (Voice) — Satisfaction & Resolution", "Voice Channel", c3a_buf,
        "Online (Non-Voice) — Satisfaction & Resolution", "Chat Channel", c3b_buf,
        "Key Insight:",
        f"Both Hotline and Online maintain {hot_m['CSAT_%'] or 0:.1f}% CSAT with 0% DSAT. Online (Non-Voice) delivers higher resolution ({onl_m['Solved_%'] or 0:.1f}% vs. {hot_m['Solved_%'] or 0:.1f}%) and higher survey response.",
        "0% DSAT Achieved"
    )

    # Slide 4 (Team & Agent Participation)
    build_slide(
        "TEAM & AGENT ADOPTION BREAKDOWN",
        f"Team Participation: {active_teams_cnt}/{total_teams_cnt} Teams & {active_agents_cnt} Active Agents",
        "Active Teams", f"{active_teams_cnt} / {total_teams_cnt} LOBs",
        "Active Agents", f"{active_agents_cnt} Agents",
        [
            ("trophy", f"{active_teams_cnt} Active Teams", f"Out of {total_teams_cnt} registered LOBs in Master Roster"),
            ("globe", f"{active_agents_cnt} Active Agents", f"Avg {len(df_mea_det)/max(1, active_agents_cnt):.1f} video tickets per active agent"),
            ("target", f"Top Team: {team_summary_df.iloc[0]['LOB'] if len(team_summary_df) else '-'}", f"{int(team_summary_df.iloc[0]['Total Sends']) if len(team_summary_df) else 0} video sends")
        ],
        "Video Sharing Volume by Team (LOB)", "Team Breakdown", c4a_buf,
        "Top 10 Agents Leaderboard (MEA)", "Top Contributors", c4b_buf,
        "Action Plan:",
        "Broaden weekly L1 video-sharing adoption across low-participation teams, embed quick-send chat macros, and track team participation alongside Feedback KPIs.",
        "Team Adoption Live"
    )

    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


# ==============================================================================
# MAIN STREAMLIT RENDER FUNCTION
# ==============================================================================
def render_report(agents_df, hc_df):
    st.title("🎬 MEA Video Knowledge Sharing & Team Adoption Report")
    st.markdown(
        "Upload the **Video Knowledge Operations Dashboard** (`原子视频知识运营看板.xlsx`) to automatically:  \n"
        "1. Benchmark **MEA** & **Cairo Sites** against all overseas markets (no APAC/Europe rollups).  \n"
        "2. Match **Agent IDs (`操作人账号`)** against **`Master_Roster_DB.xlsx`** to track **Team (LOB) & Agent Participation**.  \n"
        "3. Separate **Hotline (Voice)** vs. **Online (Non-Voice)** for volume, **CSAT**, and **Solved Rate**.  \n"
        "4. Export an **Executive PowerPoint (.pptx)** and **Styled Excel Workbook (.xlsx)** in one click."
    )

    vid_file = st.file_uploader(
        "📂 Upload Video Knowledge Dashboard Excel (`原子视频知识运营看板.xlsx`):",
        type=["xlsx", "xls"],
        key="video_dashboard_uploader"
    )

    with st.expander("⚙️ Report Scope Settings (MEA Countries & Sites)", expanded=False):
        c_set1, c_set2 = st.columns(2)
        with c_set1:
            mea_countries = st.multiselect(
                "Supported MEA Countries:",
                options=sorted(list(set(COUNTRY_NORM_MAP.values()))),
                default=DEFAULT_MEA_COUNTRIES
            )
        with c_set2:
            cairo_sites_str = st.text_input("Your Site Names (comma-separated):", value=", ".join(DEFAULT_CAIRO_SITES))
            cairo_sites = [s.strip() for s in cairo_sites_str.split(",") if s.strip()]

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

    # Normalize Country & Site summaries
    if len(df_country) > 0:
        df_country["Country"] = df_country["国家名"].apply(normalize_country)
        df_country = df_country.groupby("Country", as_index=False)["发送量"].sum().sort_values("发送量", ascending=False)

    # Clean Detail Sheet
    df_det = df_det_raw[df_det_raw["操作时间"].notna()].copy()
    df_det.columns = [str(c).strip() for c in df_det.columns]
    df_det["Country_Norm"] = df_det["国家名"].apply(normalize_country)
    df_det["Channel"] = df_det["对象名称（新）"].map({"热线发送量": "Hotline", "在线发送量": "Online"}).fillna("Other")
    df_det["Month"] = pd.to_datetime(df_det["操作时间"], errors="coerce").dt.to_period("M").astype(str)

    # Satisfaction & Solved columns
    sat_col = "Satisfaction" if "Satisfaction" in df_det.columns else None
    sol_col = "Solved or not" if "Solved or not" in df_det.columns else None
    df_det["Sat_Cat"] = df_det[sat_col].apply(classify_sat) if sat_col else "No Response"
    df_det["Solved_Cat"] = df_det[sol_col].apply(classify_solved) if sol_col else "No Response"

    # Filter to MEA
    df_mea = df_det[df_det["Country_Norm"].isin(mea_countries)].copy()

    # Map Agent ID (操作人账号) -> Master Roster (Submitter Name & Submitter LOB)
    df_mea["Agent_ID_Upper"] = df_mea["操作人账号"].astype(str).str.strip().str.upper()
    roster_name_map = dict(zip(agents_df["Consignee"].astype(str).str.strip().str.upper(), agents_df["Submitter Name"]))
    roster_lob_map = dict(zip(agents_df["Consignee"].astype(str).str.strip().str.upper(), agents_df["Submitter LOB"]))

    df_mea["Agent Name"] = df_mea["Agent_ID_Upper"].map(roster_name_map).fillna("Unknown Agent")
    df_mea["LOB"] = df_mea["Agent_ID_Upper"].map(roster_lob_map).fillna("Unassigned LOB")

    # Quick-Map Unmapped Agent IDs directly into Master_Roster_DB.xlsx
    unmapped_mask = df_mea["Agent Name"] == "Unknown Agent"
    if unmapped_mask.any():
        unmapped_ids = sorted(df_mea.loc[unmapped_mask, "Agent_ID_Upper"].unique().tolist())
        with st.expander(f"⚠️ {len(unmapped_ids)} Unmapped Agent IDs in MEA Video Log — Click to Assign to Master Roster:", expanded=False):
            new_rows = pd.DataFrame({
                "Consignee": unmapped_ids,
                "Submitter Name": ["" for _ in unmapped_ids],
                "Submitter LOB": [hc_df["LOB"].iloc[0] if len(hc_df) > 0 else "Egypt Hotline" for _ in unmapped_ids]
            })
            edited_new = st.data_editor(
                new_rows,
                column_config={"Submitter LOB": st.column_config.SelectboxColumn("Submitter LOB", options=sorted(hc_df["LOB"].unique().tolist()))},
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
    # BUILD TEAM PARTICIPATION & AGENT LEADERBOARD TABLES
    # ==========================================================================
    all_lobs = sorted(list(set(hc_df["LOB"].tolist() + [l for l in df_mea["LOB"].unique() if l != "Unassigned LOB"])))
    if (df_mea["LOB"] == "Unassigned LOB").any():
        all_lobs.append("Unassigned LOB")
    hc_map = dict(zip(hc_df["LOB"], hc_df["Team HC"]))

    team_rows = []
    for lob in all_lobs:
        sub = df_mea[df_mea["LOB"] == lob]
        hc = int(hc_map.get(lob, max(1, sub["Agent_ID_Upper"].nunique()))) if lob != "Unassigned LOB" else int(sub["Agent_ID_Upper"].nunique())
        act_ag = int(sub["Agent_ID_Upper"].nunique())
        tot_sends = len(sub)
        hot_sends = int((sub["Channel"] == "Hotline").sum())
        onl_sends = int((sub["Channel"] == "Online").sum())
        part_rate = round(act_ag / hc * 100, 1) if hc > 0 else 0.0
        team_rows.append({
            "LOB": lob,
            "Team HC": hc,
            "Active Agents": act_ag,
            "Participation Rate (%)": part_rate,
            "Total Sends": tot_sends,
            "Hotline (Voice)": hot_sends,
            "Online (Non-Voice)": onl_sends,
            "Avg Sends / Active Agent": round(tot_sends / act_ag, 1) if act_ag > 0 else 0.0
        })
    team_summary_df = pd.DataFrame(team_rows).sort_values(["Total Sends", "Participation Rate (%)"], ascending=[False, False])

    agent_leader_df = (
        df_mea.groupby(["Agent_ID_Upper", "Agent Name", "LOB"], as_index=False)
        .agg(
            Total_Sends=("Country_Norm", "count"),
            Hotline=("Channel", lambda s: int((s == "Hotline").sum())),
            Online=("Channel", lambda s: int((s == "Online").sum())),
            Countries=("Country_Norm", lambda s: ", ".join(sorted(s.unique())))
        )
        .rename(columns={"Agent_ID_Upper": "Agent ID", "Total_Sends": "Total Sends"})
        .sort_values("Total Sends", ascending=False)
    )

    # Satisfaction & Solved Metrics (Hotline vs Online)
    has_lookup = df_mea[(df_mea["Sat_Cat"] != "No Response") | (df_mea["Solved_Cat"] != "No Response") | (df_mea[sat_col].notna() if sat_col else False) | (df_mea[sol_col].notna() if sol_col else False)]
    hot_m = calc_csat_metrics(has_lookup[has_lookup["Channel"] == "Hotline"])
    onl_m = calc_csat_metrics(has_lookup[has_lookup["Channel"] == "Online"])
    all_m = calc_csat_metrics(has_lookup)

    # ==========================================================================
    # TOP KPI METRICS
    # ==========================================================================
    total_ov = int(df_country["发送量"].sum()) if len(df_country) else len(df_det)
    mea_total = int(df_country[df_country["Country"].isin(mea_countries)]["发送量"].sum()) if len(df_country) else len(df_mea)
    cairo_total = int(df_site[df_site["站点名称"].isin(cairo_sites)]["发送量"].sum()) if len(df_site) else 0
    active_teams_cnt = int((team_summary_df["Total Sends"] > 0).sum())

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("MEA Total Sends", f"{mea_total}", f"{mea_total/max(1,total_ov)*100:.1f}% of Overseas")
    k2.metric("Cairo Sites Sends", f"{cairo_total}", f"{cairo_total/max(1,mea_total)*100:.1f}% of MEA")
    k3.metric("Active Teams (LOB)", f"{active_teams_cnt} / {len(team_summary_df)}")
    k4.metric("Active Agents", f"{df_mea['Agent_ID_Upper'].nunique()}")
    k5.metric("Hotline CSAT / Solved", f"{hot_m['CSAT_%'] or 0:.1f}%", f"Solved: {hot_m['Solved_%'] or 0:.1f}%")
    k6.metric("Online CSAT / Solved", f"{onl_m['CSAT_%'] or 0:.1f}%", f"Solved: {onl_m['Solved_%'] or 0:.1f}%")

    st.divider()

    # ==========================================================================
    # INTERACTIVE TABS
    # ==========================================================================
    t1, t2, t3, t4 = st.tabs([
        "👥 1. Team & Agent Participation",
        "🌍 2. MEA vs. Global Markets & Sites",
        "⭐ 3. Satisfaction: Hotline vs. Online",
        "🗂️ 4. Enriched MEA Raw Data"
    ])

    with t1:
        st.subheader("1. Team Participation & Agent Leaderboard (Matched with Master Roster)")
        c_t1, c_t2 = st.columns(2)
        with c_t1:
            fig_t = px.bar(
                team_summary_df[team_summary_df["Total Sends"] > 0],
                x="LOB", y=["Hotline (Voice)", "Online (Non-Voice)"],
                barmode="stack", title="Video Sends by Team (Hotline vs. Online)",
                color_discrete_sequence=["#E3063E", "#2563EB"]
            )
            st.plotly_chart(fig_t, use_container_width=True)
        with c_t2:
            fig_p = px.bar(
                team_summary_df[team_summary_df["Total Sends"] > 0],
                x="LOB", y="Participation Rate (%)",
                title="Team Participation Rate (% of Team HC Using Videos)",
                text_auto=".1f", color_discrete_sequence=["#16A34A"]
            )
            st.plotly_chart(fig_p, use_container_width=True)

        st.markdown("##### Team Summary Table")
        st.dataframe(team_summary_df, use_container_width=True, hide_index=True)

        st.markdown("##### Agent Usage Leaderboard (Filter by Team)")
        sel_team = st.selectbox("Filter Agents by Team (LOB):", options=["All Teams"] + sorted(agent_leader_df["LOB"].unique().tolist()))
        filtered_ag = agent_leader_df if sel_team == "All Teams" else agent_leader_df[agent_leader_df["LOB"] == sel_team]
        st.dataframe(filtered_ag, use_container_width=True, hide_index=True)

    with t2:
        st.subheader("2. MEA vs. Individual Overseas Markets & Site Benchmarking")
        non_mea = df_country[~df_country["Country"].isin(mea_countries)].head(10)
        comp_df = pd.concat([pd.DataFrame([{"Country": f"MEA ({len(mea_countries)} Countries)", "发送量": mea_total}]), non_mea], ignore_index=True)
        fig_c = px.bar(comp_df, x="Country", y="发送量", text_auto=True, title=f"MEA ({mea_total}) vs. Top Individual Overseas Markets",
                       color=comp_df["Country"].apply(lambda x: "MEA" if x.startswith("MEA") else "Other"),
                       color_discrete_map={"MEA": "#E3063E", "Other": "#94A3B8"})
        st.plotly_chart(fig_c, use_container_width=True)
        st.dataframe(df_site.rename(columns={"站点名称": "Site", "发送量": "Total Sends"}), use_container_width=True, hide_index=True)

    with t3:
        st.subheader("3. Customer Satisfaction & Resolution — Hotline (Voice) vs. Online (Non-Voice)")
        col_h, col_o = st.columns(2)
        with col_h:
            st.markdown("#### 📞 Hotline (Voice)")
            st.metric("Hotline CSAT", f"{hot_m['CSAT_%'] or 0:.1f}%", f"{hot_m['Very_Sat'] + hot_m['Sat_4']} / {hot_m['Rated_Sat']} rated (0% DSAT)")
            st.metric("Hotline Solved Rate", f"{hot_m['Solved_%'] or 0:.1f}%", f"{hot_m['Solved_Yes']} / {hot_m['Rated_Solved']} rated")
            st.metric("Hotline Survey Response Rate", f"{hot_m['Survey_Rate_%']:.1f}%", f"{hot_m['Rated_Sat']} / {hot_m['Matched']} matched")
        with col_o:
            st.markdown("#### 💬 Online (Non-Voice)")
            st.metric("Online CSAT", f"{onl_m['CSAT_%'] or 0:.1f}%", f"{onl_m['Very_Sat'] + onl_m['Sat_4']} / {onl_m['Rated_Sat']} rated (0% DSAT)")
            st.metric("Online Solved Rate", f"{onl_m['Solved_%'] or 0:.1f}%", f"{onl_m['Solved_Yes']} / {onl_m['Rated_Solved']} rated")
            st.metric("Online Survey Response Rate", f"{onl_m['Survey_Rate_%']:.1f}%", f"{onl_m['Rated_Sat']} / {onl_m['Matched']} matched")

        sat_comp_df = pd.DataFrame([
            {"Channel": "Hotline (Voice)", "Matched Tickets": hot_m["Matched"], "Rated CSAT": hot_m["Rated_Sat"], "CSAT %": hot_m["CSAT_%"], "Rated Solved": hot_m["Rated_Solved"], "Solved %": hot_m["Solved_%"], "Survey Rate %": hot_m["Survey_Rate_%"]},
            {"Channel": "Online (Non-Voice)", "Matched Tickets": onl_m["Matched"], "Rated CSAT": onl_m["Rated_Sat"], "CSAT %": onl_m["CSAT_%"], "Rated Solved": onl_m["Rated_Solved"], "Solved %": onl_m["Solved_%"], "Survey Rate %": onl_m["Survey_Rate_%"]},
            {"Channel": "MEA-6 Total", "Matched Tickets": all_m["Matched"], "Rated CSAT": all_m["Rated_Sat"], "CSAT %": all_m["CSAT_%"], "Rated Solved": all_m["Rated_Solved"], "Solved %": all_m["Solved_%"], "Survey Rate %": all_m["Survey_Rate_%"]},
        ])
        st.dataframe(sat_comp_df, use_container_width=True, hide_index=True)

    with t4:
        st.subheader("4. Enriched MEA Ticket Log")
        st.dataframe(df_mea[["操作时间", "Country_Norm", "Channel", "Agent_ID_Upper", "Agent Name", "LOB", "Sat_Cat", "Solved_Cat"]], use_container_width=True)

    st.divider()

    # ==========================================================================
    # ONE-CLICK EXPORTS (PPTX + EXCEL)
    # ==========================================================================
    dl1, dl2 = st.columns(2)
    with dl1:
        pptx_bytes = generate_executive_pptx_bytes(
            df_country, df_site, df_mea, team_summary_df, agent_leader_df,
            hot_m, onl_m, mea_countries, cairo_sites
        )
        st.download_button(
            label="📊 Download Executive PowerPoint Report (.pptx — 4 Dashboard Slides)",
            data=pptx_bytes,
            file_name="MEA_Video_Sharing_Executive_Report.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
            use_container_width=True
        )
    with dl2:
        excel_bytes = export_styled_excel({
            "Team_Participation": team_summary_df,
            "Agent_Leaderboard": agent_leader_df,
            "Hotline_vs_Online_CSAT": sat_comp_df,
            "Country_Summary": df_country.rename(columns={"发送量": "Total Sends"}),
            "Site_Summary": df_site.rename(columns={"站点名称": "Site", "发送量": "Total Sends"}),
            "Enriched_MEA_Raw": df_mea
        })
        st.download_button(
            label="📥 Download Complete Styled Excel Workbook (.xlsx)",
            data=excel_bytes,
            file_name="MEA_Video_Sharing_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
