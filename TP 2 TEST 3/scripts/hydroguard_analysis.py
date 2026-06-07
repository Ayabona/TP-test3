from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd

BASE = Path(__file__).resolve().parent.parent
VIS = BASE / "visualizations"
VIS.mkdir(exist_ok=True)

leak = pd.read_csv(BASE / "datasets/cleaned/water_leak_cleaned.csv")

print("Water Leak Dataset (cleaned):")
print(leak.head())
print("\nCrisis Risk counts:")
print(leak["Crisis_Risk"].value_counts())

leak["Crisis_Risk"].value_counts().plot(kind="bar", title="Crisis Risk Count")
plt.xlabel("Crisis Risk")
plt.ylabel("Count")
plt.tight_layout()
plt.savefig(VIS / "script_crisis_risk_count.png", dpi=150)
plt.close()
