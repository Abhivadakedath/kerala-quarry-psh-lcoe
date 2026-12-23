"""Excel loader for the user's PSH Master Table & Sources workbook.

Supports both:
  - 261216+ Volume + Distance layout (D7 = horizontal distance, D21 = penstock rate, data rows 60+)
  - Older 261211 / 261209 layouts (D7 = discharge duration, data rows 56+)
"""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import BinaryIO, Union

import openpyxl
import pandas as pd

from .models import PSHInputs


DEFAULT_EXCEL_PATH = (
    Path(__file__).resolve().parent.parent
    / "data"
    / "261223_PSHE_Master_Table_LCOE_INR_Expert_Review.xlsx"
)

CATALOG_COLUMNS = [
    ("combination_number", 1),
    ("configuration", 2),
    ("pump_type", 3),
    ("turbine_type", 4),
    ("num_machines", 5),
    ("pump_head_min_m", 6),
    ("pump_head_max_m", 7),
    ("turbine_head_min_m", 8),
    ("turbine_head_max_m", 9),
    ("turbine_power_min_kw", 10),
    ("turbine_power_max_kw", 11),
    ("pump_power_min_kw", 12),
    ("pump_power_max_kw", 13),
    ("pump_efficiency", 14),
    ("turbine_efficiency", 15),
    ("pump_cost_inr_per_kw", 16),
    ("turbine_cost_inr_per_kw", 17),
    ("machine_life_years", 18),
    ("data_confidence", 19),
]


def _open_workbook(source: Union[str, Path, bytes, BinaryIO]):
    if isinstance(source, (str, Path)):
        return openpyxl.load_workbook(source, data_only=True)
    if isinstance(source, bytes):
        return openpyxl.load_workbook(BytesIO(source), data_only=True)
    source.seek(0)
    return openpyxl.load_workbook(source, data_only=True)


def _find_catalog_start_row(ws) -> int:
    for r in range(50, ws.max_row + 1):
        val = str(ws.cell(r, 1).value or "").strip().lower()
        if val == "combination number":
            return r + 1
    return 60


def load_master_workbook(
    source: Union[str, Path, bytes, BinaryIO] = DEFAULT_EXCEL_PATH,
) -> tuple[PSHInputs, pd.DataFrame, pd.DataFrame]:
    """Load default inputs, 35-row machine catalog, and Sources sheet."""
    wb = _open_workbook(source)
    if "Master Table" not in wb.sheetnames:
        raise ValueError("Workbook must contain a 'Master Table' sheet.")

    ws = wb["Master Table"]

    b6_text = str(ws["B6"].value or "").lower()
    e6_text = str(ws["E6"].value or "").lower()
    d6_is_volume = ("volume" in b6_text) or ("m3" in e6_text) or ("m³" in e6_text)

    b7_text = str(ws["B7"].value or "").lower()
    has_distance_layout = "distance" in b7_text or "penstock" in b7_text

    gross_head = float(ws["D5"].value)
    if d6_is_volume:
        sizing_mode = "volume"
        quarry_vol = float(ws["D6"].value)
        usable_frac = 1.0
        rated_power_kw = 55.0
    else:
        sizing_mode = "power"
        rated_power_kw = float(ws["D6"].value)
        quarry_vol = 17810.0
        usable_frac = 1.0

    if has_distance_layout:
        defaults = PSHInputs(
            sizing_mode=sizing_mode,
            quarry_volume_m3=quarry_vol,
            usable_volume_fraction=usable_frac,
            pit_distance_m=float(ws["D7"].value),
            head_min_m=gross_head,
            head_max_m=gross_head,
            rated_power_kw=rated_power_kw,
            discharge_hours=float(ws["D8"].value),
            charge_hours=float(ws["D9"].value),
            cycles_per_year=float(ws["D10"].value),
            availability=float(ws["D11"].value),
            charging_price_inr_per_kwh=float(ws["D12"].value),
            discount_rate=float(ws["D13"].value),
            project_life_years=float(ws["D14"].value),
            num_reservoirs=int(ws["D15"].value),
            motor_efficiency=float(ws["D16"].value),
            generator_efficiency=float(ws["D17"].value),
            electrical_efficiency=float(ws["D18"].value),
            hydraulic_head_loss=float(ws["D19"].value),
            bop_factor=float(ws["D20"].value),
            penstock_steel_rate_inr_per_kg=float(ws["D21"].value),
            reservoir_cost_inr_per_m3=float(ws["D22"].value),
            indirect_cost_fraction=float(ws["D23"].value),
            contingency_fraction=float(ws["D24"].value),
            fixed_om_fraction=float(ws["D25"].value),
            variable_om_inr_per_kwh=float(ws["D26"].value),
            include_replacement=bool(int(ws["D27"].value)),
            gravity=float(ws["D28"].value),
        )
    else:
        defaults = PSHInputs(
            sizing_mode=sizing_mode,
            quarry_volume_m3=quarry_vol,
            usable_volume_fraction=usable_frac,
            pit_distance_m=0.0,
            head_min_m=gross_head,
            head_max_m=gross_head,
            rated_power_kw=rated_power_kw,
            discharge_hours=float(ws["D7"].value),
            charge_hours=float(ws["D8"].value),
            cycles_per_year=float(ws["D9"].value),
            availability=float(ws["D10"].value),
            charging_price_inr_per_kwh=float(ws["D11"].value),
            discount_rate=float(ws["D12"].value),
            project_life_years=float(ws["D13"].value),
            num_reservoirs=int(ws["D14"].value),
            motor_efficiency=float(ws["D15"].value),
            generator_efficiency=float(ws["D16"].value),
            electrical_efficiency=float(ws["D17"].value),
            hydraulic_head_loss=float(ws["D18"].value),
            bop_factor=float(ws["D19"].value),
            penstock_steel_rate_inr_per_kg=0.0,
            reservoir_cost_inr_per_m3=float(ws["D20"].value),
            indirect_cost_fraction=float(ws["D21"].value),
            contingency_fraction=float(ws["D22"].value),
            fixed_om_fraction=float(ws["D23"].value),
            variable_om_inr_per_kwh=float(ws["D24"].value),
            include_replacement=bool(int(ws["D25"].value)),
            gravity=float(ws["D26"].value),
        )

    records = []
    row_idx = _find_catalog_start_row(ws)
    while row_idx <= ws.max_row:
        combo_val = ws.cell(row_idx, 1).value
        if combo_val is None or not isinstance(combo_val, (int, float)):
            break
        rec = {}
        for field_name, col_idx in CATALOG_COLUMNS:
            val = ws.cell(row_idx, col_idx).value
            if field_name in ("combination_number", "num_machines"):
                rec[field_name] = int(val)
            elif field_name in (
                "configuration",
                "pump_type",
                "turbine_type",
                "data_confidence",
            ):
                rec[field_name] = "" if val is None else str(val).strip()
            else:
                rec[field_name] = float(val)
        records.append(rec)
        row_idx += 1

    catalog_df = pd.DataFrame(records)

    sources_rows = []
    if "Sources" in wb.sheetnames:
        ws_src = wb["Sources"]
        for r in range(4, ws_src.max_row + 1):
            src_name = ws_src.cell(r, 1).value
            src_link = ws_src.cell(r, 2).value
            src_used = ws_src.cell(r, 3).value
            if src_name is None and src_link is None and src_used is None:
                continue
            sources_rows.append(
                {
                    "Source": "" if src_name is None else str(src_name).strip(),
                    "Link": "" if src_link is None else str(src_link).strip(),
                    "Used for": "" if src_used is None else str(src_used).strip(),
                }
            )
    sources_df = pd.DataFrame(sources_rows, columns=["Source", "Link", "Used for"])

    wb.close()
    return defaults, catalog_df, sources_df
