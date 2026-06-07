"""
HydroGuard AI – Water Leak Dataset only.
Data cleaning, visualisation, ML (predict Crisis_Risk), Excel export for Teams presentation.
"""

from pathlib import Path

import joblib
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import accuracy_score, classification_report, confusion_matrix
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import LabelEncoder

BASE = Path(__file__).resolve().parent
RAW = BASE / "datasets" / "raw"
CLEAN = BASE / "datasets" / "cleaned"
VIS = BASE / "visualizations"
OUT = BASE / "outputs"
MODELS = BASE / "models"

for folder in (CLEAN, VIS, OUT, MODELS):
    folder.mkdir(parents=True, exist_ok=True)


def clean_water_leak_dataset():
    leak_raw = pd.read_csv(RAW / "water_leak_raw.csv")

    leak = leak_raw[["Pressure", "Flow Rate", "Leak Status"]].copy()
    leak = leak.rename(
        columns={
            "Pressure": "Pressure_Level",
            "Flow Rate": "Water_Flow",
            "Leak Status": "Crisis_Risk",
        }
    )
    leak = leak.dropna().drop_duplicates()
    leak["Crisis_Risk"] = leak["Crisis_Risk"].astype(str).str.strip().str.title()

    leak.to_csv(CLEAN / "water_leak_cleaned.csv", index=False)

    print(f"Raw records: {len(leak_raw)}")
    print(f"Cleaned records: {len(leak)}")
    print(leak["Crisis_Risk"].value_counts().to_string())
    return leak


def create_visualizations(leak):
    plt.figure(figsize=(8, 5))
    plt.hist(leak["Pressure_Level"], bins=18, edgecolor="black", color="#2E75B6")
    plt.title("Pressure Level Distribution", fontsize=15, fontweight="bold")
    plt.xlabel("Pressure Level")
    plt.ylabel("Number of Records")
    plt.tight_layout()
    plt.savefig(VIS / "chart1_pressure_distribution.png", dpi=150, bbox_inches="tight")
    plt.close()

    plt.figure(figsize=(8, 5))
    for risk, group in leak.groupby("Crisis_Risk"):
        plt.scatter(group["Pressure_Level"], group["Water_Flow"], label=risk, alpha=0.75)
    plt.title("Water Flow vs Pressure by Crisis Risk", fontsize=15, fontweight="bold")
    plt.xlabel("Pressure Level")
    plt.ylabel("Water Flow")
    plt.legend(title="Crisis Risk")
    plt.tight_layout()
    plt.savefig(VIS / "chart2_flow_vs_pressure.png", dpi=150, bbox_inches="tight")
    plt.close()

    risk_counts = leak["Crisis_Risk"].value_counts()
    plt.figure(figsize=(7, 5))
    plt.pie(risk_counts, labels=risk_counts.index, autopct="%1.1f%%", startangle=90)
    plt.title("Crisis Risk Distribution", fontsize=15, fontweight="bold")
    plt.tight_layout()
    plt.savefig(VIS / "chart3_crisis_risk_pie.png", dpi=150, bbox_inches="tight")
    plt.close()

    flow_by_risk = leak.groupby("Crisis_Risk")["Water_Flow"].mean().sort_values()
    plt.figure(figsize=(7, 5))
    flow_by_risk.plot(kind="bar", color="#1F497D")
    plt.title("Average Water Flow by Crisis Risk", fontsize=15, fontweight="bold")
    plt.xlabel("Crisis Risk")
    plt.ylabel("Average Water Flow")
    plt.xticks(rotation=0)
    plt.tight_layout()
    plt.savefig(VIS / "chart4_flow_by_risk.png", dpi=150, bbox_inches="tight")
    plt.close()

    print("Saved 4 visualisation charts.")


def train_model(leak):
    le_target = LabelEncoder()
    y = le_target.fit_transform(leak["Crisis_Risk"])
    X = leak[["Pressure_Level", "Water_Flow"]]

    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.25, random_state=42, stratify=y
    )

    model = RandomForestClassifier(n_estimators=120, random_state=42, max_depth=6)
    model.fit(X_train, y_train)
    predictions = model.predict(X_test)
    accuracy = accuracy_score(y_test, predictions)

    prediction_labels = le_target.inverse_transform(predictions)
    prediction_counts = pd.Series(prediction_labels).value_counts()
    plt.figure(figsize=(7, 5))
    prediction_counts.plot(kind="bar", color="#2E75B6")
    plt.title("Predicted Crisis Risk Levels (Test Set)", fontsize=15, fontweight="bold")
    plt.xlabel("Crisis Risk")
    plt.ylabel("Predicted Count")
    plt.xticks(rotation=0)
    plt.tight_layout()
    plt.savefig(VIS / "chart5_prediction_results.png", dpi=150, bbox_inches="tight")
    plt.close()

    joblib.dump(
        {
            "model": model,
            "le_target": le_target,
            "features": ["Pressure_Level", "Water_Flow"],
        },
        MODELS / "hydroguard_crisis_model.pkl",
    )

    report = classification_report(
        y_test, predictions, target_names=le_target.classes_, zero_division=0
    )
    print(f"Model accuracy: {accuracy:.3f}")
    print(report)

    cm = confusion_matrix(y_test, predictions)
    cm_df = pd.DataFrame(cm, index=le_target.classes_, columns=le_target.classes_)
    cm_df.index.name = "Actual"

    return {
        "accuracy": accuracy,
        "viz1": (
            leak.groupby("Crisis_Risk")[["Pressure_Level", "Water_Flow"]]
            .mean()
            .round(2)
            .reset_index()
        ),
        "viz2": flow_trend_table(leak),
        "viz3": leak["Crisis_Risk"].value_counts().reset_index(),
        "viz4": (
            leak.groupby("Crisis_Risk")["Water_Flow"]
            .agg(["mean", "min", "max"])
            .round(2)
            .reset_index()
        ),
        "viz5": prediction_counts.reset_index(),
        "confusion": cm_df.reset_index(),
    }


def flow_trend_table(leak):
    leak = leak.copy()
    leak["Record_Index"] = range(1, len(leak) + 1)
    leak["Batch"] = (leak["Record_Index"] - 1) // 30 + 1
    return (
        leak.groupby("Batch")[["Pressure_Level", "Water_Flow"]]
        .mean()
        .round(2)
        .reset_index()
        .rename(columns={"Batch": "Monitoring_Batch"})
    )


def write_table(wb, sheet_name, df, title_text):
    ws = wb.create_sheet(title=sheet_name)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
    title_cell = ws.cell(row=1, column=1, value=title_text)
    title_cell.font = Font(bold=True, size=13, color="FFFFFF")
    title_cell.fill = PatternFill("solid", fgColor="2E75B6")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="1F497D")
    header_align = Alignment(horizontal="center", vertical="center")

    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=2, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    for row_idx, row in enumerate(df.itertuples(index=False), 3):
        for col_idx, value in enumerate(row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    for col in ws.columns:
        max_len = max((len(str(cell.value)) if cell.value else 0) for cell in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 35)

    return ws


def export_excel(results):
    output_file = OUT / "HydroGuard_Visualisations.xlsx"
    wb = Workbook()
    wb.remove(wb.active)

    configs = [
        ("Viz1_Summary", results["viz1"], "Average Pressure and Flow by Crisis Risk", "chart1_pressure_distribution.png"),
        ("Viz2_Trend", results["viz2"], "Pressure and Flow by Monitoring Batch", "chart2_flow_vs_pressure.png"),
        ("Viz3_RiskCounts", results["viz3"], "Crisis Risk Record Counts", "chart3_crisis_risk_pie.png"),
        ("Viz4_FlowStats", results["viz4"], "Water Flow Statistics by Crisis Risk", "chart4_flow_by_risk.png"),
        ("Viz5_Predictions", results["viz5"], "Predicted Crisis Risk (Test Set)", "chart5_prediction_results.png"),
    ]

    for sheet_name, df, title, image_file in configs:
        ws = write_table(wb, sheet_name, df, title)
        image_path = VIS / image_file
        if image_path.exists():
            img = XLImage(str(image_path))
            img.width = 700
            img.height = 420
            ws.add_image(img, "D2")
        print(f"  Written: {sheet_name}")

    wb.save(output_file)
    print(f"Workbook saved: {output_file}")


def main():
    print("=== HydroGuard AI (Water Leak Dataset Only) ===\n")
    print("Step 1: Cleaning Water Leak dataset...")
    leak = clean_water_leak_dataset()

    print("\nStep 2: Creating visualisations...")
    create_visualizations(leak)

    print("\nStep 3: Training crisis risk prediction model...")
    results = train_model(leak)

    print("\nStep 4: Exporting Excel workbook for presentation...")
    export_excel(results)

    print("\n=== Ready for Teams presentation ===")
    print(f"Notebook: {BASE / 'notebooks' / 'HydroGuard_AI_Teams_Presentation.ipynb'}")
    print(f"Charts:   {VIS}")
    print(f"Excel:    {OUT / 'HydroGuard_Visualisations.xlsx'}")
    print(f"Model:    {MODELS / 'hydroguard_crisis_model.pkl'}")


if __name__ == "__main__":
    main()
