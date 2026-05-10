# 📊 CRM & Lead Scoring System

> Scores and prioritizes sales leads using Python and Excel.  
> Each lead gets a **weighted composite score (0–100)** across 7 signals,  
> classified into tiers: 🔥 Hot / ⚡ Warm / ❄️ Cold / 💤 Unqualified.

---

## 🗂 Project Structure

```
crm-lead-scoring/
├── lead_scoring.py          ← Core scoring engine + Excel output
├── generate_sample_data.py  ← Creates 30 sample leads in data/leads.xlsx
├── requirements.txt         ← Python dependencies
├── README.md                ← This file
├── data/
│   └── leads.xlsx           ← Your input file (created by generate_sample_data.py)
└── output/
    └── scored_leads.xlsx    ← Auto-generated scored output
```

---

## ⚙️ Setup

### 1. Create Virtual Environment & Install Dependencies

```bash
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt
```

---

## 🚀 How to Run

### Step 1 — Generate Sample Data (first time only)

```bash
python generate_sample_data.py
```

This creates `data/leads.xlsx` with 30 realistic sample leads.

---

### Step 2 — Run Lead Scoring

```bash
python lead_scoring.py
```

Default: reads `data/leads.xlsx` → writes `output/scored_leads.xlsx`

**Custom paths:**
```bash
python lead_scoring.py --input path/to/your_leads.xlsx --output path/to/results.xlsx
```

---

## 📁 Input File Format (`leads.xlsx`)

Your Excel file must have these column headers (row 1):

| Column | Description | Example Values |
|--------|-------------|----------------|
| `Name` | Full name | Alice Johnson |
| `Email` | Email address | alice@techcorp.io |
| `Company` | Company name | TechCorp |
| `JobTitle` | Job title | CEO, VP Sales, Manager |
| `Industry` | Industry | SaaS, Fintech, Healthcare |
| `CompanySize` | Employee range | 1-10, 11-50, 51-200, 201-500, 501-1000, 1001-5000, 5001+ |
| `Geography` | Region | North America, Europe, APAC, LATAM, MENA |
| `TechStack` | Current CRM/tools | Salesforce, HubSpot, Pipedrive, Zoho, No CRM |
| `BudgetIndicated` | Budget signal | Confirmed, Likely, Possible, Unknown, No Budget |
| `EngagementScore` | Number 0–100 | 75 |

---

## 📤 Output File (`scored_leads.xlsx`)

The output workbook has **2 sheets**:

### Sheet 1: Dashboard
- Total leads, Hot count, Warm count, Avg Score KPI tiles
- Top 10 leads ranked by score

### Sheet 2: Scored Leads
All original columns + these new columns:

| Column | Description |
|--------|-------------|
| `TotalScore` | Weighted composite score (0–100) |
| `Tier` | 🔥 Hot / ⚡ Warm / ❄️ Cold / 💤 Unqualified |
| `Priority` | 1 (highest) to 4 (lowest) |
| `SizeScore` | Sub-score: company size |
| `IndustryScore` | Sub-score: industry fit |
| `TitleScore` | Sub-score: seniority |
| `EngagementRawScore` | Sub-score: engagement |
| `BudgetScore` | Sub-score: budget signal |
| `GeoScore` | Sub-score: geography |
| `TechScore` | Sub-score: tech stack |

---

## 🧮 Scoring Model

Seven signals, weighted to sum to 100:

| Signal | Weight | What it measures |
|--------|--------|-----------------|
| Company Size | 20 | Larger companies = higher budget potential |
| Industry Fit | 20 | Match to Ideal Customer Profile (ICP) |
| Job Title | 15 | Decision-making authority |
| Engagement | 15 | Email opens, site visits, downloads (0-100 input) |
| Budget Indicated | 15 | Explicit budget signals from calls/forms |
| Geographic Fit | 10 | Target market region |
| Technology Fit | 5 | Current CRM/tech stack compatibility |

**Tier thresholds:**

| Tier | Score Range |
|------|-------------|
| 🔥 Hot | 75 – 100 |
| ⚡ Warm | 50 – 74 |
| ❄️ Cold | 25 – 49 |
| 💤 Unqualified | 0 – 24 |

---

## 🔧 Customizing the Model

Open `lead_scoring.py` and edit these sections:

**Change weights** (must still sum to 100):
```python
WEIGHTS = {
    "company_size":       20,
    "industry_fit":       20,
    ...
}
```

**Change which industries score high** (your ICP):
```python
INDUSTRY_FIT_SCORES = {
    "SaaS":   100,
    "Fintech": 90,
    ...
}
```

**Change tier thresholds:**
```python
def assign_tier(score: float) -> str:
    if score >= 75: return "🔥 Hot"
    if score >= 50: return "⚡ Warm"
    ...
```

---

## 💡 Tips

- **More accurate scores**: Fill `EngagementScore` from your CRM or email tool (0-100). Higher = more engaged.
- **Batch updates**: Re-run anytime with a fresh `leads.xlsx` — the output is always regenerated.
- **Salesforce/HubSpot export**: Export contacts as CSV → open in Excel → save as `.xlsx` → run the tool.
