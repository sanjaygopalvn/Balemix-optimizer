# 🧶 BaleMix — Multi-Parameter Cotton HVI Bale Optimization Engine

**BaleMix** is an interactive decision-support web application for cotton spinning mills that automates multi-laydown bale selection and physical blowroom floor mapping using Mixed-Integer Linear Programming (MILP).

---

### 🚀 Key Capabilities

* **6-Parameter HVI Goal Programming (`PuLP` + `CBC`):** Simultaneously locks laydown averages for **Micronaire**, **UHML (Length)**, **Uniformity Index (UI%)**, **Strength (g/tex)**, **Reflectance (Rd)**, and **Yellowness (+b)** within user-defined tolerances.
* **Outlier Protection & Inventory Depletion Tracking:** Enforces proportional Micronaire tier quotas across consecutive laydowns so extreme bales are blended steadily without stranding buffer stock.
* **Ginning Station Blending Caps:** Limits the maximum percentage of bales sourced from any single station per laydown to prevent regional origin spikes.
* **Automated Blowroom Checkerboard Floor Map:** Arranges selected bales into a physical `2 × N` floor layout alternating low- and high-Micronaire bales diagonally for automatic bale pluckers, complete with color-coded heatmap shading.
* **Smart HVI Column Standardizer:** Automatically recognizes common mill HVI column headers (`Mic`, `UHML`, `UI%`, `Str`, `Rd`, `+b`) and offers interactive mapping for custom formats.
* **One-Click Multi-Sheet Excel Export:** Downloads a formatted Excel workbook containing laydown-to-laydown CV% comparisons, color-shaded operator floor maps, and updated warehouse inventory status.

---

### 🛠️ Tech Stack

* **Optimization Solver:** Python, `PuLP` (`COIN-OR CBC` MILP Solver)
* **Data Processing & Styling:** `pandas`, `openpyxl`
* **Interactive Web UI:** `Streamlit`

---

### ▶️ Run Locally

```bash
pip install -r requirements.txt
streamlit run app.py
```
