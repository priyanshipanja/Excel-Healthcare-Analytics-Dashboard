"""Clean and transform Kaggle Healthcare Dataset for Microsoft Excel Dashboard & BI Viewer."""

import json
import os
import pandas as pd

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW_CSV = os.path.join(ROOT_DIR, "data", "raw", "healthcare_dataset.csv")
PROC_DIR = os.path.join(ROOT_DIR, "data", "processed")
CLEAN_CSV = os.path.join(PROC_DIR, "cleaned_healthcare_patients.csv")

DEPARTMENT_MAP = {
    "Hypertension": "Cardiology",
    "Cancer": "Oncology",
    "Asthma": "Pulmonology",
    "Diabetes": "Endocrinology",
    "Arthritis": "Orthopedics",
    "Obesity": "General Medicine",
}

OUTCOME_STATUS_MAP = {
    "Normal": "Discharged",
    "Inconclusive": "Under Treatment",
    "Abnormal": "Follow-Up Required",
}


def classify_stay(days: int) -> str:
    if days <= 10:
        return "Short Stay (1-10d)"
    if days <= 20:
        return "Medium Stay (11-20d)"
    return "Long Stay (21+d)"


def classify_age_group(age: int) -> str:
    if age < 30:
        return "18-29"
    if age < 45:
        return "30-44"
    if age < 60:
        return "45-59"
    return "60+"


def prepare_healthcare_data() -> dict:
    os.makedirs(PROC_DIR, exist_ok=True)
    df = pd.read_csv(RAW_CSV)
    raw_count = len(df)

    # Standardize capitalization on Name and remove exact duplicates
    df["Name"] = df["Name"].astype(str).str.strip().str.title()
    df = df.drop_duplicates().reset_index(drop=True)

    # Parse dates and calculate Length of Stay
    df["Date of Admission"] = pd.to_datetime(df["Date of Admission"])
    df["Discharge Date"] = pd.to_datetime(df["Discharge Date"])
    df["Stay_Days"] = (df["Discharge Date"] - df["Date of Admission"]).dt.days.clip(lower=1)

    # Clean occasional negative billing amounts in raw synthetic Kaggle data
    df["Billing Amount"] = df["Billing Amount"].abs().round(2)

    df["Department"] = df["Medical Condition"].map(DEPARTMENT_MAP).fillna(df["Medical Condition"])
    df["Patient_Status"] = df["Test Results"].map(OUTCOME_STATUS_MAP).fillna(df["Test Results"])
    df["Stay_Category"] = df["Stay_Days"].apply(classify_stay)
    df["Age_Group"] = df["Age"].apply(classify_age_group)
    df["Admission_Month"] = df["Date of Admission"].dt.to_period("M").astype(str)
    df["Admission_Year"] = df["Date of Admission"].dt.year

    df.insert(0, "Patient_ID", [f"PT-{10001 + i}" for i in range(len(df))])

    # Format dates as ISO strings for clean Excel Table ingestion
    df_out = df.copy()
    df_out["Date of Admission"] = df_out["Date of Admission"].dt.strftime("%Y-%m-%d")
    df_out["Discharge Date"] = df_out["Discharge Date"].dt.strftime("%Y-%m-%d")

    df_out.to_csv(CLEAN_CSV, index=False)

    summary = {
        "raw_rows": int(raw_count),
        "cleaned_rows": int(len(df_out)),
        "duplicates_removed": int(raw_count - len(df_out)),
        "avg_billing_usd": round(float(df_out["Billing Amount"].mean()), 2),
        "total_billing_millions": round(float(df_out["Billing Amount"].sum() / 1_000_000.0), 2),
        "avg_age": round(float(df_out["Age"].mean()), 2),
        "avg_stay_days": round(float(df_out["Stay_Days"].mean()), 2),
        "blood_groups": sorted(df_out["Blood Type"].unique().tolist()),
        "departments": sorted(df_out["Department"].unique().tolist()),
        "genders": sorted(df_out["Gender"].unique().tolist()),
    }
    with open(os.path.join(PROC_DIR, "eda_summary.json"), "w", encoding="utf-8") as fh:
        json.dump(summary, fh, indent=2)

    return summary


if __name__ == "__main__":
    print(json.dumps(prepare_healthcare_data(), indent=2))
