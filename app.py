import io
import pandas as pd
import pulp
import streamlit as st

st.set_page_config(page_title="BaleMix Optimizer", layout="wide")
st.title("🧶 BaleMix — Multi-Parameter Cotton Laydown Optimizer")
st.caption("Upload HVI bale inventory, tune tolerances & station caps, and generate checkerboard blowroom laydown maps.")

# --- SIDEBAR CONTROLS (SLIDERS & FILE UPLOAD) ---
st.sidebar.header("1. Upload HVI Data")
use_sample = st.sidebar.checkbox("Use Built-In Sample Data (Shankar-6, 400 Bales)", value=True)
uploaded_file = st.sidebar.file_uploader("Or Upload Custom HVI Excel (.xlsx)", type=["xlsx"])

# Optional: Let visitors download the sample Excel template
with open("shankar6_400_bales_hvi_data.xlsx", "rb") as f:
    st.sidebar.download_button(
        label="📄 Download Sample HVI Excel",
        data=f.read(),
        file_name="shankar6_400_bales_hvi_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

st.sidebar.header("2. Laydown & Blending Rules")
laydown_size = st.sidebar.slider("Bales per Laydown", min_value=20, max_value=100, value=50, step=2)
num_laydowns = st.sidebar.slider("Number of Consecutive Laydowns", min_value=1, max_value=12, value=6)
max_station_pct = st.sidebar.slider("Max % from Single Station", min_value=10, max_value=100, value=24, step=2)
max_bales_station = max(1, int((max_station_pct / 100) * laydown_size))
st.sidebar.info(f"Station Cap: Max **{max_bales_station} bales** per station in a {laydown_size}-bale mix.")

st.sidebar.header("3. HVI Tolerances (±)")
tol_mic = st.sidebar.slider("Micronaire Tolerance (±)", 0.01, 0.15, 0.03, step=0.01)
tol_uhml = st.sidebar.slider("UHML Length Tolerance (± mm)", 0.05, 1.00, 0.20, step=0.05)
tol_ui = st.sidebar.slider("Uniformity Index Tolerance (± %)", 0.10, 2.00, 0.40, step=0.10)
tol_str = st.sidebar.slider("Strength Tolerance (± g/tex)", 0.10, 2.00, 0.50, step=0.10)
tol_rd = st.sidebar.slider("Reflectance Rd Tolerance (±)", 0.10, 2.00, 0.50, step=0.10)
tol_b = st.sidebar.slider("Yellowness +b Tolerance (±)", 0.05, 1.00, 0.20, step=0.05)

# --- BLOWROOM CHECKERBOARD FLOOR MAP FUNCTION ---
def generate_blowroom_map(laydown_df, rows=2):
    cols = len(laydown_df) // rows
    sorted_bales = laydown_df.sort_values(by="Micronaire").reset_index(drop=True)

    paired_indices = []
    left, right = 0, len(sorted_bales) - 1
    while left <= right:
        paired_indices.append(left)
        if left != right:
            paired_indices.append(right)
        left += 1
        right -= 1

    ordered_bales = sorted_bales.loc[paired_indices].reset_index(drop=True)

    grid_rows = []
    for r in range(rows):
        row_cells = []
        for c in range(cols):
            bale_pos = (c * rows + r) if (c % 2 == 0) else (c * rows + (rows - 1 - r))
            bale = ordered_bales.loc[bale_pos]
            bale_id = bale["Bale_ID"] if "Bale_ID" in bale else f"Row_{bale.name}"
            row_cells.append(f"{bale_id} ({bale['Micronaire']:.2f})")
        grid_rows.append(row_cells)

    col_headers = [f"Pos_{c+1:02d}" for c in range(cols)]
    return pd.DataFrame(grid_rows, index=["Row_A (Left)", "Row_B (Right)"], columns=col_headers)

import re
from openpyxl.styles import PatternFill, Font, Alignment

# Helper 1: Extract Micronaire float from cell text like "S6-2026-0244 (3.79)"
def extract_mic(cell_val):
    match = re.search(r"\(([\d.]+)\)", str(cell_val))
    return float(match.group(1)) if match else None

# Helper 2: Pandas Styler for Streamlit On-Screen Table
def style_floor_map_streamlit(df):
    def color_cell(val):
        mic = extract_mic(val)
        if mic is None:
            return ""
        if mic < 4.00:
            return "background-color: #1e3a5f; color: #e0f2fe; font-weight: bold;"  # Cool Blue (Low Mic)
        elif mic > 4.20:
            return "background-color: #6b211a; color: #fee2e2; font-weight: bold;"  # Warm Coral (High Mic)
        else:
            return "background-color: #1e4631; color: #dcfce7;"                     # Soft Green (Mid Mic)

    return df.style.map(color_cell)
    
# --- MAIN APP EXECUTION ---
data_source = uploaded_file if uploaded_file is not None else ("shankar6_400_bales_hvi_data.xlsx" if use_sample else None)

if data_source is not None:
    excel_obj = pd.ExcelFile(data_source)
    sheet_names = excel_obj.sheet_names
    default_idx = sheet_names.index("HVI_Bale_Inventory") if "HVI_Bale_Inventory" in sheet_names else 0
    sheet_choice = st.selectbox("Select Inventory Sheet", sheet_names, index=default_idx)
    raw_df = pd.read_excel(data_source, sheet_name=sheet_choice)

        # --- SMART COLUMN STANDARDIZER & MAPPER ---
    # 1. Clean extra spaces/newlines in column headers
    raw_df.columns = [str(c).strip() for c in raw_df.columns]

    # 2. Auto-map common textile HVI header variations (case-insensitive)
    alias_map = {
        "bale_id": "Bale_ID", "bale id": "Bale_ID", "bale no": "Bale_ID", "baleno": "Bale_ID", "id": "Bale_ID",
        "mic": "Micronaire", "micronaire": "Micronaire",
        "uhml": "UHML_mm", "uhml_mm": "UHML_mm", "length": "UHML_mm", "len": "UHML_mm", "staple": "UHML_mm",
        "ui": "Uniformity_Index_pct", "ui%": "Uniformity_Index_pct", "uniformity": "Uniformity_Index_pct", "uniformity_index_pct": "Uniformity_Index_pct",
        "str": "Strength_g_tex", "strength": "Strength_g_tex", "strength_g_tex": "Strength_g_tex", "tenacity": "Strength_g_tex",
        "rd": "Reflectance_Rd", "reflectance": "Reflectance_Rd", "reflectance_rd": "Reflectance_Rd",
        "+b": "Yellowness_plus_b", "b": "Yellowness_plus_b", "plus_b": "Yellowness_plus_b", "yellowness": "Yellowness_plus_b", "yellowness_plus_b": "Yellowness_plus_b",
        "station": "Station", "gin": "Station", "ginning_station": "Station", "origin": "Station",
    }
    raw_df.rename(columns={col: alias_map[col.lower()] for col in raw_df.columns if col.lower() in alias_map}, inplace=True)

    # 3. Auto-generate Bale_ID if the uploaded sheet doesn't have one
    if "Bale_ID" not in raw_df.columns:
        raw_df.insert(0, "Bale_ID", [f"BALE-{i+1:04d}" for i in range(len(raw_df))])

    # 4. If any required HVI column is still unrecognized, let the user map it via dropdowns
    required_cols = [
        "Bale_ID", "Micronaire", "UHML_mm", "Uniformity_Index_pct",
        "Strength_g_tex", "Reflectance_Rd", "Yellowness_plus_b"
    ]
    missing_cols = [c for c in required_cols if c not in raw_df.columns]

    if missing_cols:
        st.warning(f"⚠️ Please match your Excel columns for: **{', '.join(missing_cols)}**")
        col_mapping = {}
        map_cols = st.columns(len(missing_cols))
        for idx, req_col in enumerate(missing_cols):
            with map_cols[idx]:
                col_mapping[req_col] = st.selectbox(f"Column for {req_col}", raw_df.columns, key=f"map_{req_col}")
        raw_df.rename(columns={v: k for k, v in col_mapping.items()}, inplace=True)

    if st.button("🚀 Run Multi-Laydown Optimization", type="primary"):
        inventory_df = raw_df.copy()
        if "Status" not in inventory_df.columns:
            inventory_df["Status"] = "Available"
        inventory_df["Laydown_Assigned"] = ""

        params = [
            "Micronaire",
            "UHML_mm",
            "Uniformity_Index_pct",
            "Strength_g_tex",
            "Reflectance_Rd",
            "Yellowness_plus_b",
        ]
        master_targets = {p: inventory_df[p].mean() for p in params}
        tolerances = {
            "Micronaire": tol_mic,
            "UHML_mm": tol_uhml,
            "Uniformity_Index_pct": tol_ui,
            "Strength_g_tex": tol_str,
            "Reflectance_Rd": tol_rd,
            "Yellowness_plus_b": tol_b,
        }
        weights = {
            "Micronaire": 10.0,
            "UHML_mm": 8.0,
            "Uniformity_Index_pct": 6.0,
            "Strength_g_tex": 6.0,
            "Reflectance_Rd": 4.0,
            "Yellowness_plus_b": 4.0,
        }

        laydown_history = []
        floor_maps = {}
        progress_bar = st.progress(0)

        for ld_num in range(1, num_laydowns + 1):
            available_df = inventory_df[inventory_df["Status"] == "Available"].copy()
            if len(available_df) < laydown_size:
                st.warning(f"Stopped at Laydown {ld_num}: Only {len(available_df)} bales left.")
                break

            model = pulp.LpProblem(f"BaleMix_LD_{ld_num}", pulp.LpMinimize)
            bale_vars = pulp.LpVariable.dicts("PickBale", available_df.index, cat=pulp.LpBinary)
            dev_pos = pulp.LpVariable.dicts("Dev_Pos", params, lowBound=0)
            dev_neg = pulp.LpVariable.dicts("Dev_Neg", params, lowBound=0)

            # Objective
            model += pulp.lpSum([
                weights[p] * ((dev_pos[p] + dev_neg[p]) / (tolerances[p] * laydown_size))
                for p in params
            ])

            # Exact laydown size
            model += pulp.lpSum([bale_vars[i] for i in available_df.index]) == laydown_size

            # HVI tolerances & deviation links
            for p in params:
                target_val = master_targets[p]
                tol = tolerances[p]
                param_sum = pulp.lpSum([available_df.loc[i, p] * bale_vars[i] for i in available_df.index])
                model += param_sum - (target_val * laydown_size) == dev_pos[p] - dev_neg[p]
                model += param_sum <= (target_val + tol) * laydown_size
                model += param_sum >= (target_val - tol) * laydown_size

            # Fair-share Micronaire tier quotas
            low_idx = available_df[available_df["Micronaire"] < 4.00].index
            mid_idx = available_df[available_df["Micronaire"].between(4.00, 4.20)].index
            high_idx = available_df[available_df["Micronaire"] > 4.20].index

            for idx_group in [low_idx, mid_idx, high_idx]:
                prop = int((len(idx_group) / len(available_df)) * laydown_size)
                if prop >= 2:
                    model += pulp.lpSum([bale_vars[i] for i in idx_group]) >= prop - 2

            # Station blending caps (if Station column exists)
            if "Station" in available_df.columns:
                for station, station_df in available_df.groupby("Station"):
                    model += pulp.lpSum([bale_vars[i] for i in station_df.index]) <= max_bales_station

            status = model.solve(pulp.PULP_CBC_CMD(msg=False, timeLimit=5))
            if pulp.LpStatus[status] == "Infeasible" or pulp.value(bale_vars[available_df.index[0]]) is None:
                st.error(f"Laydown {ld_num} could not solve with current tolerances. Try loosening sliders slightly.")
                break

            chosen_indices = [i for i in available_df.index if round(pulp.value(bale_vars[i])) == 1]
            ld_tag = f"LD_{ld_num:02d}"
            inventory_df.loc[chosen_indices, "Status"] = "Consumed"
            inventory_df.loc[chosen_indices, "Laydown_Assigned"] = ld_tag

            ld_subset = inventory_df.loc[chosen_indices]
            floor_maps[ld_tag] = generate_blowroom_map(ld_subset, rows=2)

            record = {
                "Laydown": ld_tag,
                "Remaining_Stock": int((inventory_df["Status"] == "Available").sum()),
            }
            for p in params:
                record[f"{p}_Avg"] = round(ld_subset[p].mean(), 3)
            laydown_history.append(record)
            progress_bar.progress(ld_num / num_laydowns)

        if laydown_history:
            history_df = pd.DataFrame(laydown_history)
            st.success(f"Generated {len(laydown_history)} optimized laydowns!")

            st.subheader("📊 Laydown-to-Laydown Quality Comparison")
            st.dataframe(history_df, use_container_width=True)

            st.subheader("🗺️ Blowroom Checkerboard Floor Map")
            selected_ld = st.selectbox("Select Laydown to Inspect Floor Chart", list(floor_maps.keys()))
            st.caption("🎨 Color Legend: **Blue** = Low Mic (< 4.00) | **Green** = Mid Mic (4.00–4.20) | **Coral** = High Mic (> 4.20)")
            st.dataframe(style_floor_map_streamlit(floor_maps[selected_ld]), use_container_width=True)

            # One-click multi-sheet Excel download in memory
            # Define Excel cell fills (light pastel shades so printed floor charts stay crisp & readable)
            fill_low = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")   # Soft Blue (< 4.00)
            fill_mid = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")   # Soft Green (4.00-4.20)
            fill_high = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")  # Soft Coral (> 4.20)

            output_buffer = io.BytesIO()
            with pd.ExcelWriter(output_buffer, engine="openpyxl") as writer:
                history_df.to_excel(writer, sheet_name="Laydown_Comparison", index=False)
            
                for ld_name, fmap in floor_maps.items():
                    sheet_title = f"{ld_name}_Floor_Map"
                    fmap.to_excel(writer, sheet_name=sheet_title)
                    ws = writer.sheets[sheet_title]
            
                    # Color-code each bale cell and auto-size column width
                    ws.column_dimensions["A"].width = 16
                    for col_idx in range(2, fmap.shape[1] + 2):
                        col_letter = ws.cell(row=1, column=col_idx).column_letter
                        ws.column_dimensions[col_letter].width = 20
                        for row_idx in range(2, fmap.shape[0] + 2):
                            cell = ws.cell(row=row_idx, column=col_idx)
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                            mic = extract_mic(cell.value)
                            if mic is not None:
                                if mic < 4.00:
                                    cell.fill = fill_low
                                elif mic > 4.20:
                                    cell.fill = fill_high
                                else:
                                    cell.fill = fill_mid
            
            inventory_df.to_excel(writer, sheet_name="Updated_Inventory_Status", index=False)
            
            st.download_button(
                label="📥 Download Complete Excel Report (All Floor Maps + Inventory)",
                data=output_buffer.getvalue(),
                file_name="BaleMix_Optimized_Schedule.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    