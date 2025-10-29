import sys
import subprocess
import importlib
import pandas as pd
import numpy as np
from datetime import datetime, timedelta

def ensure_module(pip_name: str, import_name: str = None):
    """
    Ensure module can be imported. If not present, attempt pip install.
    Returns the imported module or raises.
    """
    import_name = import_name or pip_name
    try:
        return importlib.import_module(import_name)
    except ModuleNotFoundError:
        print(f"Module '{import_name}' not found. Attempting to install '{pip_name}'...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", pip_name])
            return importlib.import_module(import_name)
        except Exception as ex:
            raise RuntimeError(
                f"Automatic installation of '{pip_name}' failed. "
                f"Please run 'pip install {pip_name}' manually and re-run the script.\n"
                f"Error details: {ex}"
            ) from ex

# Try to ensure an Excel writer engine is available
excel_engine = None
try:
    ensure_module("openpyxl", "openpyxl")
    excel_engine = "openpyxl"
except RuntimeError as e_openpyxl:
    # fallback to XlsxWriter
    try:
        ensure_module("XlsxWriter", "xlsxwriter")
        excel_engine = "xlsxwriter"
        print("Falling back to XlsxWriter engine.")
    except RuntimeError:
        print("No Excel writer (openpyxl/xlsxwriter) available. The script will save CSV files instead.")
        excel_engine = None


SEED = 42
np.random.seed(SEED)
rng = np.random.default_rng(SEED)

N_SITES = 15
N_PATIENTS = 5000
OUTPUT_FILE = "clinical_trial_india_5000_generated.xlsx"

START_DATE = datetime(2024, 3, 1)
END_DATE = datetime(2024, 7, 31)


def distribute_patients(total: int, groups: int):
    base = total // groups
    remainder = total % groups
    counts = [base + (1 if i < remainder else 0) for i in range(groups)]
    assert sum(counts) == total
    return counts

PATIENTS_PER_SITE = distribute_patients(N_PATIENTS, N_SITES)


def generate_patients():
    records = []
    months = ["March", "April", "May", "June", "July"]
    for site_idx in range(1, N_SITES + 1):
        site_id = f"Site_{site_idx:02d}"
        count = PATIENTS_PER_SITE[site_idx - 1]
        for local_idx in range(1, count + 1):
            pid = f"P{site_idx:02d}_{local_idx:04d}"
            age = int(rng.integers(18, 80))
            gender = rng.choice(["Male", "Female"])
            # enrollment date uniformly in period
            delta_days = (END_DATE - START_DATE).days + 1
            enroll_date = (START_DATE + timedelta(days=int(rng.integers(0, delta_days)))).date()
            enroll_month = enroll_date.strftime("%B")
            visits_expected = int(rng.integers(2, 8))   # 2..7
            # make visits_completed realistic via a per-patient adherence probability
            adherence_prob = rng.uniform(0.55, 0.98)
            visits_completed = int(rng.binomial(visits_expected, adherence_prob))
            adherence_pct = round((visits_completed / visits_expected) * 100, 2) if visits_expected else 0.0
            # status depends on visits_completed
            if visits_completed >= visits_expected:
                status = "Completed"
            elif visits_completed == 0:
                status = "Dropped"
            else:
                status = "Active"
            records.append({
                "Patient_ID": pid,
                "Site_ID": site_id,
                "Age": age,
                "Gender": gender,
                "Enrollment_Date": enroll_date,
                "Enrollment_Month": enroll_month,
                "Visits_Expected": visits_expected,
                "Visits_Completed": visits_completed,
                "Adherence(%)": adherence_pct,
                "Status": status
            })
    df = pd.DataFrame.from_records(records)
    return df


def generate_requirements():
    rows = [
        ("R001", "Blood Test", 1, "High"),
        ("R002", "X-ray", 3, "High"),
        ("R003", "MRI Scan", 3, "Medium"),
        ("R004", "ECG", 4, "Medium"),
        ("R005", "Blood Pressure Check", 1, "Low"),
        ("R006", "Urine Test", 1, "Low"),
    ]
    df = pd.DataFrame(rows, columns=["Requirement_ID", "Description", "Required_Visits", "Priority"])
    return df


def generate_visit_logs(df_patients):
    visit_rows = []
    visit_counter = 1
    visit_types = ["Check-up", "Follow-up", "Lab Test", "Phone Call"]
    # status probabilities (realistic)
    status_choices = ["Completed", "Missed", "Rescheduled"]
    status_probs = [0.85, 0.10, 0.05]

    for _, row in df_patients.iterrows():
        n_visits = int(row["Visits_Completed"])
        enroll = pd.to_datetime(row["Enrollment_Date"]).date()
        for _ in range(n_visits):
            # pick a date between enroll +3 days and END_DATE (but don't exceed END_DATE)
            earliest = enroll + timedelta(days=3)
            latest = END_DATE.date()
            if earliest > latest:
                visit_date = earliest
            else:
                span = (latest - earliest).days + 1
                visit_date = earliest + timedelta(days=int(rng.integers(0, max(span, 1))))
            visit_rows.append({
                "Visit_ID": f"V{visit_counter:07d}",
                "Patient_ID": row["Patient_ID"],
                "Site_ID": row["Site_ID"],
                "Visit_Date": visit_date,
                "Visit_Type": rng.choice(visit_types),
                "Visit_Status": rng.choice(status_choices, p=status_probs)
            })
            visit_counter += 1
    df_visits = pd.DataFrame.from_records(visit_rows)
    return df_visits


def main():
    print("Generating dataset (exactly {:,} patients)...".format(N_PATIENTS))
    df_patients = generate_patients()
    df_requirements = generate_requirements()
    df_visitlogs = generate_visit_logs(df_patients)

    # Save to Excel if engine available, else save CSVs
    if excel_engine:
        print(f"Saving to Excel using engine='{excel_engine}' -> {OUTPUT_FILE}")
        try:
            with pd.ExcelWriter(OUTPUT_FILE, engine=excel_engine) as writer:
                df_patients.to_excel(writer, sheet_name="Patients", index=False)
                df_requirements.to_excel(writer, sheet_name="Requirements", index=False)
                df_visitlogs.to_excel(writer, sheet_name="VisitLogs", index=False)
            print("Saved:", OUTPUT_FILE)
        except Exception as ex:
            print("Failed to write Excel file with engine", excel_engine, ":", ex)
            print("Falling back to CSV export of each sheet.")
            df_patients.to_csv("Patients.csv", index=False)
            df_requirements.to_csv("Requirements.csv", index=False)
            df_visitlogs.to_csv("VisitLogs.csv", index=False)
            print("Saved CSVs: Patients.csv, Requirements.csv, VisitLogs.csv")
    else:
        print("No Excel writer available. Saving CSVs instead.")
        df_patients.to_csv("Patients.csv", index=False)
        df_requirements.to_csv("Requirements.csv", index=False)
        df_visitlogs.to_csv("VisitLogs.csv", index=False)
        print("Saved CSVs: Patients.csv, Requirements.csv, VisitLogs.csv")

    # Print quick summary
    print("\nSummary:")
    print(f"  Patients: {len(df_patients):,}")
    print(f"  VisitLogs: {len(df_visitlogs):,}")
    print(f"  Requirements: {len(df_requirements):,}")
    print("\nPatients (first 5):")
    print(df_patients.head().to_string(index=False))
    print("\nVisitLogs (first 5):")
    print(df_visitlogs.head().to_string(index=False))
    print("\nDone.")

if __name__ == "__main__":
    main()
