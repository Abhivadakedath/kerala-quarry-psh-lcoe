"""One-click Excel (.xlsx) and CSV exporter for complete PSH LCOE results."""

from __future__ import annotations

from dataclasses import asdict
from datetime import datetime, timezone
from io import BytesIO
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import PSHResults


FULL_EXPORT_COLUMN_MAP = [
    ("combination_number", "Combination number"),
    ("configuration", "Configuration"),
    ("pump_type", "Pump (or pumping machine)"),
    ("turbine_type", "Turbine (or generating machine)"),
    ("num_machines", "Number of machines to buy"),
    ("pump_head_min_m", "Pump head range - minimum (metres)"),
    ("pump_head_max_m", "Pump head range - maximum (metres)"),
    ("turbine_head_min_m", "Turbine head range - minimum (metres)"),
    ("turbine_head_max_m", "Turbine head range - maximum (metres)"),
    ("turbine_power_min_kw", "Turbine power range - minimum (kilowatt)"),
    ("turbine_power_max_kw", "Turbine power range - maximum (kilowatt)"),
    ("pump_power_min_kw", "Pump motor power range - minimum (kilowatt)"),
    ("pump_power_max_kw", "Pump motor power range - maximum (kilowatt)"),
    ("pump_efficiency", "Pump hydraulic efficiency"),
    ("turbine_efficiency", "Turbine hydraulic efficiency"),
    ("pump_cost_inr_per_kw", "Pump equipment cost (Indian Rupees per kilowatt of motor power)"),
    ("turbine_cost_inr_per_kw", "Turbine equipment cost (Indian Rupees per kilowatt of generator power)"),
    ("machine_life_years", "Machine design life (years)"),
    ("data_confidence", "Data confidence"),
    ("usable_head_min_m", "Usable head range - minimum (metres)"),
    ("usable_head_max_m", "Usable head range - maximum (metres)"),
    ("head_match", "Head matches site input?"),
    ("generating_head_m", "Generating net head (metres)"),
    ("pumping_head_m", "Pumping total head (metres)"),
    ("water_flow_m3_s", "Water flow while generating (cubic metres per second)"),
    ("reservoir_volume_m3", "Usable quarry volume used (cubic metres)"),
    ("round_trip_efficiency", "Round-trip efficiency (electricity out / electricity in)"),
    ("effective_power_kw", "Calculated generating power (kilowatt)"),
    ("gen_power_match", "Calculated generating power matches turbine range?"),
    ("pump_motor_power_kw", "Pump motor power needed (kilowatt)"),
    ("pump_power_match", "Pump motor power fits pump range?"),
    ("all_criteria_match", "All selection criteria match?"),
    ("passes_all_filters", "Passes all dashboard filters?"),
    ("annual_electricity_delivered_kwh", "Electricity delivered per year (kilowatt-hours)"),
    ("penstock_slope_length_m", "Penstock slope length (metres)"),
    ("penstock_diameter_m", "Penstock internal diameter (metres)"),
    ("penstock_cost_inr", "Penstock installed cost (Indian Rupees)"),
    ("equipment_cost_inr", "Machine equipment cost (Indian Rupees)"),
    ("reservoir_cost_inr", "Reservoir construction cost (Indian Rupees)"),
    ("total_capital_cost_inr", "Total capital expenditure (Indian Rupees)"),
    ("annual_capital_charge_inr", "Annual capital charge (Indian Rupees per year)"),
    ("annual_fixed_om_inr", "Annual fixed operation and maintenance (Indian Rupees per year)"),
    ("annual_replacement_inr", "Annual machine replacement (Indian Rupees per year)"),
    ("annual_charging_cost_inr", "Annual charging electricity cost (Indian Rupees per year)"),
    ("lcoe_capital_inr_per_kwh", "Levelized cost part: capital recovery (Indian Rupees per kilowatt-hour)"),
    ("lcoe_fixed_om_inr_per_kwh", "Levelized cost part: fixed operation and maintenance (Indian Rupees per kilowatt-hour)"),
    ("lcoe_replacement_inr_per_kwh", "Levelized cost part: machine replacement (Indian Rupees per kilowatt-hour)"),
    ("lcoe_variable_om_inr_per_kwh", "Levelized cost part: variable operation and maintenance (Indian Rupees per kilowatt-hour)"),
    ("lcoe_charging_inr_per_kwh", "Levelized cost part: charging electricity (Indian Rupees per kilowatt-hour)"),
    ("lcoe_total_inr_per_kwh", "LEVELIZED COST OF ENERGY (Indian Rupees per kilowatt-hour delivered)"),
    ("rank", "Rank among matching rows (1 = lowest Levelized Cost of Energy)"),
]


def prepare_full_export_df(results: PSHResults) -> pd.DataFrame:
    """Return a clean human-readable DataFrame of all 35 rows with every calculation column."""
    cols = [src for src, _ in FULL_EXPORT_COLUMN_MAP if src in results.full_table.columns]
    rename_map = {src: dst for src, dst in FULL_EXPORT_COLUMN_MAP if src in cols}
    out = results.full_table[cols].copy()
    for bool_col in ("head_match", "gen_power_match", "pump_power_match", "all_criteria_match", "passes_all_filters"):
        if bool_col in out.columns:
            out[bool_col] = out[bool_col].map({True: "Yes", False: "No"})
    return out.rename(columns=rename_map)


def export_full_csv_bytes(results: PSHResults) -> bytes:
    """Return UTF-8-with-BOM CSV bytes for one-click download."""
    df = prepare_full_export_df(results)
    return df.to_csv(index=False).encode("utf-8-sig")


def _style_sheet(ws, header_fill_hex: str = "1F4E78") -> None:
    header_fill = PatternFill("solid", fgColor=header_fill_hex)
    header_font = Font(bold=True, color="FFFFFF", size=10)
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(1, col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

        max_len = len(str(cell.value or ""))
        for row_idx in range(2, min(ws.max_row + 1, 100)):
            val = ws.cell(row_idx, col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 12), 42)


def export_results_excel_bytes(results: PSHResults) -> bytes:
    """Create a complete multi-sheet Excel (.xlsx) workbook in memory for one-click download."""
    buf = BytesIO()
    full_df = prepare_full_export_df(results)

    input_rows = [
        {"Parameter": k, "Value": str(v)}
        for k, v in asdict(results.inputs).items()
    ]
    input_rows.append({"Parameter": "usable_quarry_volume_m3", "Value": f"{results.inputs.usable_quarry_volume_m3:.2f}"})
    input_rows.append({"Parameter": "length_to_head_ratio_L_over_H", "Value": f"{results.inputs.length_to_head_ratio:.2f}"})
    input_rows.append({"Parameter": "capital_recovery_factor_crf", "Value": f"{results.crf:.10f}"})
    input_rows.append({"Parameter": "require_power_match", "Value": str(results.filters.require_power_match)})
    input_rows.append({"Parameter": "exported_at_utc", "Value": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")})
    inputs_df = pd.DataFrame(input_rows)

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        results.dashboard_table.to_excel(writer, sheet_name="Filtered Dashboard", index=False)
        full_df.to_excel(writer, sheet_name="Full Calculations", index=False)
        inputs_df.to_excel(writer, sheet_name="Inputs & Assumptions", index=False)
        if not results.sources.empty:
            results.sources.to_excel(writer, sheet_name="Sources", index=False)

    buf.seek(0)
    wb = openpyxl.load_workbook(buf)
    for name in wb.sheetnames:
        _style_sheet(wb[name])

    out_buf = BytesIO()
    wb.save(out_buf)
    wb.close()
    out_buf.seek(0)
    return out_buf.getvalue()
