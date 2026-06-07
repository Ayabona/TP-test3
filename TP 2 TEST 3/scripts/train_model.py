from pathlib import Path

import joblib
import pandas as pd
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import accuracy_score, classification_report
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import LabelEncoder

BASE = Path(__file__).resolve().parent.parent
df = pd.read_csv(BASE / "datasets/cleaned/water_leak_cleaned.csv")

le_target = LabelEncoder()
y = le_target.fit_transform(df["Crisis_Risk"])
X = df[["Pressure_Level", "Water_Flow"]]

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.25, random_state=42, stratify=y
)
model = RandomForestClassifier(n_estimators=120, random_state=42, max_depth=6)
model.fit(X_train, y_train)
pred = model.predict(X_test)

print("Accuracy:", accuracy_score(y_test, pred))
print(classification_report(y_test, pred, target_names=le_target.classes_))

joblib.dump(
    {
        "model": model,
        "le_target": le_target,
        "features": ["Pressure_Level", "Water_Flow"],
    },
    BASE / "models/hydroguard_crisis_model.pkl",
)
