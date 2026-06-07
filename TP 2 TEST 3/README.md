# HydroGuard AI – Water Leak Dataset (Teams Presentation)

**HydroGuard AI** predicts water infrastructure crisis risk using the **Water Leak Dataset only**.

## Group Members

| Student Number | Full Name |
|---|---|
| 22339617 | SS Mathonsi |
| 22442801 | Tshabalala |
| 22409287 | Zwana A |
| 22327842 | T Ngongoma |

## Problem Statement

Communities face water crises from hidden leaks, abnormal flow, and aging pipes. Problems are often found too late. HydroGuard AI uses **pressure** and **water flow** to predict **crisis risk** before damage occurs.

## Dataset (One Only)

**Water Leak Dataset** — [Kaggle link](https://www.kaggle.com/datasets/ziya07/water-leak-dataset)

| Original Column | Renamed Column |
|---|---|
| Pressure | `Pressure_Level` |
| Flow Rate | `Water_Flow` |
| Leak Status | `Crisis_Risk` |

## Teams Presentation – Quick Run

```bash
pip install -r requirements.txt
python run_project.py
```

Then open and run (or screen-share):

- **`presentations/HydroGuard_AI_Presentation.pptx`** — PowerPoint slides
- **`notebooks/HydroGuard_AI_Teams_Presentation.ipynb`** — Jupyter Notebook (code + markdown)

## Suggested Presentation Flow (15–20 min)

| Who | Topic | Notebook section |
|---|---|---|
| SS Mathonsi | Problem statement | Part 1 |
| Zwana A | Why we chose the dataset | Part 2 |
| T Ngongoma | Data understanding | Part 4 (shape, missing values, statistics, charts) |
| Tshabalala | Data cleaning | Part 5 (what we did and why — with code) |
| All | Summary + charts | Part 6 & Part 7 |

## Outputs

- `datasets/cleaned/water_leak_cleaned.csv`
- `visualizations/` — 5 PNG charts
- `outputs/HydroGuard_Visualisations.xlsx` — tables + chart images for sharing on Teams
- `models/hydroguard_crisis_model.pkl` — trained Random Forest model

## Project Structure

```
├── run_project.py                              ← Run full pipeline
├── notebooks/HydroGuard_AI_Teams_Presentation.ipynb  ← Present this
├── datasets/raw/water_leak_raw.csv
├── datasets/cleaned/water_leak_cleaned.csv
├── visualizations/
├── outputs/
└── models/
```
