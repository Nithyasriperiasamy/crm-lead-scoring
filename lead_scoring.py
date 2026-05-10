"""
CRM & Lead Scoring System
Scores and prioritizes leads based on firmographic, behavioral,
and demographic signals. Reads from Excel, writes scored output back.
"""

import pandas as pd
import os
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

# ── Scoring Weights (must sum to 100) ────────────────────────────────────────
WEIGHTS = {
    "company_size":       20,   # Employee count
    "industry_fit":       20,   # How well industry matches ICP
    "job_title":          15,   # Seniority / decision-making power
    "engagement_score":   15,   # Email opens, site visits, downloads
    "budget_indicated":   15,   # Budget signals from form fills / calls
    "geographic_fit":     10,   # Target region match
    "technology_fit":      5,   # Tech stack match
}

# ── Scoring Rubrics ───────────────────────────────────────────────────────────
COMPANY_SIZE_SCORES = {
    "1-10":       5,
    "11-50":     15,
    "51-200":    25,
    "201-500":   35,
    "501-1000":  45,
    "1001-5000": 60,
    "5001+":     80,
}

INDUSTRY_FIT_SCORES = {
    "SaaS":          100,
    "Fintech":        90,
    "E-commerce":     85,
    "Healthcare":     75,
    "Manufacturing":  60,
    "Education":      55,
    "Retail":         50,
    "Other":          30,
}

JOB_TITLE_SCORES = {
    "CEO":             100,
    "Founder":         100,
    "CTO":              90,
    "CMO":              85,
    "VP Sales":         85,
    "VP Marketing":     80,
    "Director":         70,
    "Head of":          70,
    "Manager":          50,
    "Analyst":          30,
    "Other":            20,
}

BUDGET_SCORES = {
    "Confirmed":  100,
    "Likely":      75,
    "Possible":    50,
    "Unknown":     20,
    "No Budget":    0,
}

GEO_FIT_SCORES = {
    "North America": 100,
    "Europe":         80,
    "APAC":           70,
    "LATAM":          50,
    "MENA":           40,
    "Other":          20,
}

TECH_FIT_SCORES = {
    "Salesforce":   100,
    "HubSpot":       90,
    "Pipedrive":     80,
    "Zoho":          70,
    "Other CRM":     50,
    "No CRM":        20,
}


# ── Scoring Logic ─────────────────────────────────────────────────────────────

def score_company_size(value: str) -> float:
    return COMPANY_SIZE_SCORES.get(str(value).strip(), 10)


def score_industry(value: str) -> float:
    value = str(value).strip()
    for key in INDUSTRY_FIT_SCORES:
        if key.lower() in value.lower():
            return INDUSTRY_FIT_SCORES[key]
    return INDUSTRY_FIT_SCORES["Other"]


def score_job_title(value: str) -> float:
    value = str(value).strip()
    for key in JOB_TITLE_SCORES:
        if key.lower() in value.lower():
            return JOB_TITLE_SCORES[key]
    return JOB_TITLE_SCORES["Other"]


def score_engagement(value) -> float:
    try:
        v = float(value)
        if v >= 80: return 100
        if v >= 60: return 80
        if v >= 40: return 60
        if v >= 20: return 40
        return 20
    except (ValueError, TypeError):
        return 20


def score_budget(value: str) -> float:
    value = str(value).strip()
    for key in BUDGET_SCORES:
        if key.lower() in value.lower():
            return BUDGET_SCORES[key]
    return BUDGET_SCORES["Unknown"]


def score_geo(value: str) -> float:
    value = str(value).strip()
    for key in GEO_FIT_SCORES:
        if key.lower() in value.lower():
            return GEO_FIT_SCORES[key]
    return GEO_FIT_SCORES["Other"]


def score_tech(value: str) -> float:
    value = str(value).strip()
    for key in TECH_FIT_SCORES:
        if key.lower() in value.lower():
            return TECH_FIT_SCORES[key]
    return TECH_FIT_SCORES["No CRM"]


def compute_lead_score(row: pd.Series) -> dict:
    raw = {
        "company_size":     score_company_size(row.get("CompanySize", "")),
        "industry_fit":     score_industry(row.get("Industry", "")),
        "job_title":        score_job_title(row.get("JobTitle", "")),
        "engagement_score": score_engagement(row.get("EngagementScore", 0)),
        "budget_indicated": score_budget(row.get("BudgetIndicated", "")),
        "geographic_fit":   score_geo(row.get("Geography", "")),
        "technology_fit":   score_tech(row.get("TechStack", "")),
    }

    weighted_total = sum(
        (raw[k] / 100) * WEIGHTS[k] for k in WEIGHTS
    )

    return {
        "TotalScore":          round(weighted_total, 1),
        "SizeScore":           raw["company_size"],
        "IndustryScore":       raw["industry_fit"],
        "TitleScore":          raw["job_title"],
        "EngagementRawScore":  raw["engagement_score"],
        "BudgetScore":         raw["budget_indicated"],
        "GeoScore":            raw["geographic_fit"],
        "TechScore":           raw["technology_fit"],
    }


def assign_tier(score: float) -> str:
    if score >= 75: return "🔥 Hot"
    if score >= 50: return "⚡ Warm"
    if score >= 25: return "❄️ Cold"
    return "💤 Unqualified"


def assign_priority(score: float) -> int:
    if score >= 75: return 1
    if score >= 50: return 2
    if score >= 25: return 3
    return 4


# ── Excel Output ──────────────────────────────────────────────────────────────

HEADER_FILL  = PatternFill("solid", start_color="1F3864", end_color="1F3864")
HOT_FILL     = PatternFill("solid", start_color="FF6B6B", end_color="FF6B6B")
WARM_FILL    = PatternFill("solid", start_color="FFA94D", end_color="FFA94D")
COLD_FILL    = PatternFill("solid", start_color="74C0FC", end_color="74C0FC")
UNQUAL_FILL  = PatternFill("solid", start_color="CED4DA", end_color="CED4DA")
ALT_FILL     = PatternFill("solid", start_color="EEF2FF", end_color="EEF2FF")

THIN_BORDER  = Border(
    left=Side(style="thin", color="D0D0D0"),
    right=Side(style="thin", color="D0D0D0"),
    top=Side(style="thin", color="D0D0D0"),
    bottom=Side(style="thin", color="D0D0D0"),
)


def style_sheet(ws, df_cols):
    # Header row
    for col_idx, col_name in enumerate(df_cols, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        cell.fill      = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = THIN_BORDER

    # Data rows
    tier_col = df_cols.index("Tier") + 1 if "Tier" in df_cols else None

    for row_idx in range(2, ws.max_row + 1):
        tier_val = ws.cell(row=row_idx, column=tier_col).value if tier_col else ""
        row_fill = ALT_FILL if row_idx % 2 == 0 else None

        for col_idx in range(1, len(df_cols) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font      = Font(name="Arial", size=9)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = THIN_BORDER
            if row_fill:
                cell.fill = row_fill

        # Tier-based row highlight for Tier column cell
        if tier_col and tier_val:
            tc = ws.cell(row=row_idx, column=tier_col)
            if "Hot"         in str(tier_val): tc.fill = HOT_FILL;    tc.font = Font(bold=True, name="Arial", size=9, color="FFFFFF")
            elif "Warm"      in str(tier_val): tc.fill = WARM_FILL;   tc.font = Font(bold=True, name="Arial", size=9)
            elif "Cold"      in str(tier_val): tc.fill = COLD_FILL;   tc.font = Font(bold=True, name="Arial", size=9)
            elif "Unqualified" in str(tier_val): tc.fill = UNQUAL_FILL

    # Column widths
    width_map = {
        "Name": 20, "Email": 28, "Company": 20, "JobTitle": 22,
        "Industry": 16, "CompanySize": 14, "Geography": 16,
        "TechStack": 18, "BudgetIndicated": 16, "EngagementScore": 16,
        "TotalScore": 12, "Tier": 14, "Priority": 10,
        "SizeScore": 11, "IndustryScore": 13, "TitleScore": 11,
        "EngagementRawScore": 18, "BudgetScore": 12,
        "GeoScore": 10, "TechScore": 10,
    }
    for col_idx, col_name in enumerate(df_cols, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width_map.get(col_name, 14)

    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def add_dashboard_sheet(wb, scored_df):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells("A1:F1")
    title = ws["A1"]
    title.value     = "CRM Lead Scoring Dashboard"
    title.font      = Font(bold=True, size=18, name="Arial", color="1F3864")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 40

    ws.merge_cells("A2:F2")
    sub = ws["A2"]
    sub.value     = f"Generated: {datetime.now().strftime('%B %d, %Y  %H:%M')}"
    sub.font      = Font(size=9, name="Arial", color="888888")
    sub.alignment = Alignment(horizontal="center")

    # KPI boxes
    tiers = scored_df["Tier"].value_counts()
    total = len(scored_df)
    hot   = sum(1 for t in scored_df["Tier"] if "Hot"  in str(t))
    warm  = sum(1 for t in scored_df["Tier"] if "Warm" in str(t))
    avg_s = round(scored_df["TotalScore"].mean(), 1)

    kpis = [
        ("Total Leads", total,  "1F3864", "FFFFFF"),
        ("🔥 Hot",      hot,    "FF6B6B", "FFFFFF"),
        ("⚡ Warm",     warm,   "FFA94D", "000000"),
        ("Avg Score",  avg_s,   "40C057", "FFFFFF"),
    ]

    kpi_cols = [1, 2, 3, 4]
    kpi_row  = 4
    ws.row_dimensions[kpi_row].height = 55
    ws.row_dimensions[kpi_row + 1].height = 22

    for i, (label, value, bg, fg) in enumerate(kpis):
        col = kpi_cols[i]
        ws.merge_cells(start_row=kpi_row, start_column=col, end_row=kpi_row, end_column=col)
        cell       = ws.cell(row=kpi_row, column=col, value=value)
        cell.font  = Font(bold=True, size=22, name="Arial", color=fg)
        cell.fill  = PatternFill("solid", start_color=bg, end_color=bg)
        cell.alignment = Alignment(horizontal="center", vertical="center")

        lbl_cell   = ws.cell(row=kpi_row + 1, column=col, value=label)
        lbl_cell.font      = Font(size=9, name="Arial", color="555555")
        lbl_cell.alignment = Alignment(horizontal="center")

    # Top 10 leads table
    top10 = scored_df.nlargest(10, "TotalScore")[
        ["Name", "Company", "JobTitle", "TotalScore", "Tier"]
    ].reset_index(drop=True)

    tbl_start = kpi_row + 4
    ws.merge_cells(f"A{tbl_start}:E{tbl_start}")
    hdr = ws.cell(row=tbl_start, column=1, value="🏆 Top 10 Leads by Score")
    hdr.font      = Font(bold=True, size=12, name="Arial", color="1F3864")
    hdr.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[tbl_start].height = 24

    col_headers = ["Name", "Company", "Job Title", "Score", "Tier"]
    for ci, ch in enumerate(col_headers, 1):
        c       = ws.cell(row=tbl_start + 1, column=ci, value=ch)
        c.font  = Font(bold=True, name="Arial", size=9, color="FFFFFF")
        c.fill  = HEADER_FILL
        c.alignment = Alignment(horizontal="center")
        c.border    = THIN_BORDER

    for ri, row in top10.iterrows():
        for ci, val in enumerate([row["Name"], row["Company"], row["JobTitle"],
                                   row["TotalScore"], row["Tier"]], 1):
            c = ws.cell(row=tbl_start + 2 + ri, column=ci, value=val)
            c.font      = Font(name="Arial", size=9)
            c.alignment = Alignment(horizontal="center")
            c.border    = THIN_BORDER
            if ri % 2 == 0:
                c.fill = ALT_FILL

    # Column widths for dashboard
    for col, width in zip("ABCDEF", [22, 20, 22, 10, 16, 10]):
        ws.column_dimensions[get_column_letter(ord(col) - 64)].width = width


# ── Pipeline ──────────────────────────────────────────────────────────────────

def run_scoring(input_path: str, output_path: str):
    print(f"\n📊 CRM Lead Scoring System")
    print(f"   Input  : {input_path}")
    print(f"   Output : {output_path}\n")

    df = pd.read_excel(input_path)
    print(f"✓ Loaded {len(df)} leads from '{input_path}'")

    scores = df.apply(compute_lead_score, axis=1, result_type="expand")
    df = pd.concat([df, scores], axis=1)
    df["Tier"]     = df["TotalScore"].apply(assign_tier)
    df["Priority"] = df["TotalScore"].apply(assign_priority)
    df = df.sort_values("TotalScore", ascending=False).reset_index(drop=True)

    # Reorder columns
    lead_cols  = ["Name", "Email", "Company", "JobTitle", "Industry",
                  "CompanySize", "Geography", "TechStack",
                  "BudgetIndicated", "EngagementScore"]
    score_cols = ["TotalScore", "Tier", "Priority",
                  "SizeScore", "IndustryScore", "TitleScore",
                  "EngagementRawScore", "BudgetScore", "GeoScore", "TechScore"]
    final_cols = [c for c in lead_cols if c in df.columns] + \
                 [c for c in score_cols if c in df.columns]
    df = df[final_cols]

    # Write to Excel
    df.to_excel(output_path, index=False, sheet_name="Scored Leads")
    wb = load_workbook(output_path)
    ws = wb["Scored Leads"]
    style_sheet(ws, list(df.columns))

    # Color scale on TotalScore column
    score_col_letter = get_column_letter(df.columns.get_loc("TotalScore") + 1)
    ws.conditional_formatting.add(
        f"{score_col_letter}2:{score_col_letter}{len(df)+1}",
        ColorScaleRule(
            start_type="min", start_color="FF6B6B",
            mid_type="percentile", mid_value=50, mid_color="FFF176",
            end_type="max", end_color="69DB7C"
        )
    )

    add_dashboard_sheet(wb, df)
    wb.save(output_path)

    hot  = (df["Tier"].str.contains("Hot")).sum()
    warm = (df["Tier"].str.contains("Warm")).sum()
    print(f"✓ Scoring complete:")
    print(f"   🔥 Hot leads    : {hot}")
    print(f"   ⚡ Warm leads   : {warm}")
    print(f"   ❄️  Cold leads   : {(df['Tier'].str.contains('Cold')).sum()}")
    print(f"   Avg score      : {df['TotalScore'].mean():.1f}")
    print(f"\n✅ Saved to '{output_path}'\n")
    return df


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="CRM Lead Scoring System")
    parser.add_argument("--input",  default="data/leads.xlsx",        help="Input Excel file")
    parser.add_argument("--output", default="output/scored_leads.xlsx", help="Output Excel file")
    args = parser.parse_args()

    os.makedirs(os.path.dirname(args.output), exist_ok=True)
    run_scoring(args.input, args.output)
