# PSH Master Table & LCOE Interactive Dashboard (Python + Streamlit)

A modular **Python + Streamlit** application for screening Pumped Storage Hydro (PSH) machine combinations (Separate Pump + Turbine, Pump As Turbine / PAT, and Reversible Pump-Turbine) and calculating their Levelized Cost of Energy (LCOE) in **INR/kWh**.

- **Architecture / Workflow**: Inspired by [IdahoLabResearch/HydroGenerate](https://github.com/IdahoLabResearch/HydroGenerate) (modular pipeline: *Inputs → Machine Selection → Hydraulic & Energy Sizing → Economic/LCOE Engine → Interactive Dashboard*).
- **Equations, Variables & Data**: 100% derived from your final Excel Master Table (`data/261223_PSHE_Master_Table_LCOE_INR_Expert_Review.xlsx`). No HydroGenerate equations or external assumptions are used.

## Quick Start

```bash
# 1. Unzip and enter the project folder
cd psh_lcoe_streamlit

# 2. (Optional) Create and activate a virtual environment
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run the Streamlit app
streamlit run app.py
```

## Key Features

1. **Two-Handle Head-Range Slider (No Midpoint Approximation)**
   - Select any head range `[H_min, H_max]` (e.g., `10 m – 30 m`) and instantly see **every** feasible system whose usable head range overlaps `[H_min, H_max]`.
   - Evaluates each matching system across its exact effective operating band `[max(H_min, U_min), min(H_max, U_max)]`.
   - When reservoir construction cost is `₹0/m³`, LCOE is head-invariant and shown as a single exact INR/kWh value; when reservoir cost is `> ₹0/m³`, both the exact LCOE range (`min – max`) and an interactive **Head vs. LCOE** curve across `[H_min, H_max]` are displayed.
2. **Basic + Advanced Split & Advanced Filters**
   - **Basic Inputs (always visible)**: Head range slider (`m`), Rated generating power (`kW`), Discharge duration (`hrs`), Charge duration (`hrs`), Charging electricity price (`₹/kWh`), Reservoir construction cost toggle & rate (`₹/m³`).
   - **Advanced Filters**: Strict Head + Power match vs. Head-only match, Configuration, Pump type, Turbine type, Max LCOE (`₹/kWh`), and Min Round-Trip Efficiency (`%`).
   - **Advanced Engineering & Financial Settings**: All remaining Excel inputs (`D9:D26`), editable equipment cost overrides, and a custom Master Table `.xlsx` uploader.
3. **One-Click Downloads**
   - **Download Complete Results (.xlsx)**: Multi-sheet workbook containing *Filtered Dashboard*, *Full Calculations (all 35 rows)*, *Inputs & Assumptions*, and *Sources*.
   - **Download Full Calculations (.csv)**: All 35 systems with every intermediate hydraulic and economic column.

## Project Structure

```text
psh_lcoe_streamlit/
├── app.py                                      # Streamlit UI & interactive visualizations
├── requirements.txt                            # Python dependencies
├── README.md
├── data/
│   └── 261223_PSHE_Master_Table_LCOE_INR_Expert_Review.xlsx  # Bundled final Master Table workbook
├── psh_engine/
│   ├── models.py                               # PSHInputs, FilterConfig, PSHResults dataclasses
│   ├── data_loader.py                          # Reads Master Table inputs, 35-row catalog & Sources
│   ├── selection.py                            # Range-overlap machine selection & advanced filters
│   ├── hydraulics.py                           # Exact Excel hydraulic sizing equations (Cols X–AC, AF)
│   ├── economics.py                            # Exact Excel CRF, CapEx, LCOE & ranking (D27, AG–AT)
│   ├── pipeline.py                             # Unified HydroGenerate-style pipeline + head sweep
│   └── exporter.py                             # One-click Excel (.xlsx) & CSV export
└── tests/
    └── test_excel_parity.py                    # Automated parity tests against Excel cached values
```

## Running the Verification Tests

```bash
python3 -m unittest discover -s tests -v
```
