"""
generate_sample_data.py
Creates a realistic sample leads.xlsx for testing the scoring system.
Run this once before running lead_scoring.py.
"""

import os
import random
import pandas as pd

random.seed(42)

NAMES = [
    "Alice Johnson", "Bob Martinez", "Carol Lee", "David Kim",
    "Emma Thompson", "Frank Zhang", "Grace Patel", "Henry Wilson",
    "Isabella Rossi", "James Brown", "Katherine Nguyen", "Liam O'Brien",
    "Maya Singh", "Nathan Clark", "Olivia Davis", "Peter Müller",
    "Quinn Adams", "Rachel Evans", "Samuel Turner", "Tina Yamamoto",
    "Umar Hassan", "Victoria Chen", "William Park", "Xena Kovacs",
    "Yasmine Ali", "Zachary Hall", "Aisha Okonkwo", "Brian Johansson",
    "Clara Nkosi", "Diego Hernandez",
]

COMPANIES = [
    "TechCorp", "FinanceHub", "ShopStream", "MediSoft", "EduPlatform",
    "RetailX", "BuildSmart", "GrowthLab", "CloudBase", "DataSync",
    "MarketMind", "SalesForce Ltd", "InnovateCo", "ScaleUp", "PivotTech",
    "NexGen", "BlueSky AI", "AlphaMetrics", "BetaRetail", "GammaSaaS",
    "Omnivore", "Propel Inc", "RapidGrowth", "Stratify", "Trackr",
    "Uplift SaaS", "Vantage IO", "WaveAnalytics", "Xcelerate", "YieldOps",
]

TITLES = [
    "CEO", "Founder", "CTO", "CMO", "VP Sales", "VP Marketing",
    "Director of Marketing", "Head of Growth", "Head of Sales",
    "Manager", "Senior Analyst", "Account Executive",
    "Business Development Manager", "Growth Lead",
]

INDUSTRIES = ["SaaS", "Fintech", "E-commerce", "Healthcare",
               "Manufacturing", "Education", "Retail", "Other"]

SIZES = ["1-10", "11-50", "51-200", "201-500",
          "501-1000", "1001-5000", "5001+"]

GEOS = ["North America", "Europe", "APAC", "LATAM", "MENA", "Other"]

TECHS = ["Salesforce", "HubSpot", "Pipedrive", "Zoho", "Other CRM", "No CRM"]

BUDGETS = ["Confirmed", "Likely", "Possible", "Unknown", "No Budget"]


def fake_email(name: str, company: str) -> str:
    first = name.split()[0].lower()
    dom   = company.lower().replace(" ", "").replace(".", "")[:10]
    return f"{first}@{dom}.com"


def make_leads(n: int = 30) -> pd.DataFrame:
    rows = []
    for i in range(n):
        name    = NAMES[i % len(NAMES)]
        company = COMPANIES[i % len(COMPANIES)]
        rows.append({
            "Name":             name,
            "Email":            fake_email(name, company),
            "Company":          company,
            "JobTitle":         random.choice(TITLES),
            "Industry":         random.choice(INDUSTRIES),
            "CompanySize":      random.choice(SIZES),
            "Geography":        random.choice(GEOS),
            "TechStack":        random.choice(TECHS),
            "BudgetIndicated":  random.choice(BUDGETS),
            "EngagementScore":  random.randint(5, 100),
        })
    return pd.DataFrame(rows)


if __name__ == "__main__":
    os.makedirs("data", exist_ok=True)
    df = make_leads(30)
    df.to_excel("data/leads.xlsx", index=False)
    print(f"✅ Created data/leads.xlsx with {len(df)} sample leads.")
    print("   Run: python lead_scoring.py")
