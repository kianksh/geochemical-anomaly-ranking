# Geochemical Anomaly Ranking Pipeline

[![Python](https://img.shields.io/badge/Python-3.8+-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

An automated data science pipeline designed for processing raw stream-sediment geochemical exploration data. This tool streamlines the transition from censored, raw laboratory assays into structured, multi-element anomaly rankings, making it ideal for geological mapping and mineral exploration workflows.

---

## 🚀 Key Features

- **Detection Limit Analysis:** Automated scanning of censored data containing `<` or `>` symbols with a generated summary sheet.
- **Smart Imputation:** Applies standard geochemical rules to impute values (e.g., replacing `<DL` with 0.75 _ DL and `>DL` with 1.33 _ DL).
- **Automated Distribution Selection:** Calculates skewness on both original and natural log scales, automatically adopting the scale closest to a symmetric distribution.
- **Multi-Tiered Anomaly Thresholds:** Computes statistical anomaly thresholds based on standard deviation tiers: Mean + 1SD, Mean + 2SD, and Mean + 3SD.
- **Sample Ranking System:** Ranks samples from 1 (highest anomaly) to 5 (background) for every single element.
- **Comprehensive Summary Sheet:** Generates an end-to-end report isolating top-tier anomalies (Rank 1 & Rank 2) for immediate field targets.

---

## 🛠️ Tech Stack & Requirements

- **Language:** Python 3.8+
- **Core Libraries:**
  - `pandas` (Data manipulation and transformation)
  - `numpy` (Numerical statistics and logarithmic scaling)
  - `openpyxl` (Multi-sheet Excel report generation)

---

## 📂 Project Structure

```text
geochemical-anomaly-ranking/
│
├── data/
│   ├── sample_input.xlsx       # Example geochemical dataset
│   └── .gitkeep
│
├── geochemical_anomaly_ranking.py   # Main pipeline script
├── requirements.txt            # Python dependencies
├── .gitignore                  # Git exclusion rules
└── README.md                   # Project documentation

```

---

## 💻 Installation & Setup

1. **Clone the Repository:**

```bash
git clone [https://github.com/YOUR_USERNAME/geochemical-anomaly-ranking.git](https://github.com/YOUR_USERNAME/geochemical-anomaly-ranking.git)
cd geochemical-anomaly-ranking

```

2. **Install Dependencies:**
   It is highly recommended to use a virtual environment:

```bash
python -m venv venv
source venv/bin/activate  # On Windows use: venv\Scripts\activate
pip install -r requirements.txt

```

---

## 📊 Usage Guide

### Input Data Format

Your input Excel file **must** have a MultiIndex header:

- **Row 0:** Element names (e.g., `Cu`, `Au`, `Mo`). The first 4 columns are reserved for metadata (e.g., Sample ID, Coordinates X/Y).
- **Row 1:** Measurement units (e.g., `ppm`, `ppb`).

### Execution

Run the entire pipeline using the following command:

```bash
python geochemical_anomaly_ranking.py --input data/sample_input.xlsx --output result.xlsx

```

### Pipeline Steps Generated in `result.xlsx`

1. `Detection_Limits`: Summary of censored values and detected thresholds.
2. `Imputed_Data`: Clean dataset with replaced limit symbols.
3. `Descriptive_Statistics`: Minimum, maximum, mean, skewness, and kurtosis.
4. `Normalized_and_Thresholds`: Appended Natural-Log transformations and statistical standard deviation thresholds.
5. `Optimal_Thresholds`: Final chosen values derived from the best-fit symmetry distribution.
6. `Geochemical_Ranking`: Classification of every sample (Score 1 to 5).
7. `Anomalies_Summary`: Final target map highlighting critical anomalies per sample.

---

## 🔒 License

Distributed under the MIT License. See `LICENSE` for more information.
