"""Automated verification suite confirming 100% mathematical parity with the
261216 Volume + Distance Master Table Excel across all 35 rows (Cols T..AX),
single-head numeric outputs, penstock sizing, 45 m vs 115 m LCOE differentiation,
multi-replacement discounting, and one-click exports.
"""

from __future__ import annotations

from io import BytesIO
import sys
from pathlib import Path
import unittest

import openpyxl
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from psh_engine import (
    DEFAULT_EXCEL_PATH,
    FilterConfig,
    PSHInputs,
    export_full_csv_bytes,
    export_results_excel_bytes,
    load_master_workbook,
    run_psh_analysis,
)
from psh_engine.economics import compute_replacement_pv_factor
from psh_engine.pipeline import VOLUME_DASHBOARD_COLUMNS


class TestDistancePenstockAndExcelParity(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.defaults, cls.catalog_df, cls.sources_df = load_master_workbook(
            DEFAULT_EXCEL_PATH
        )
        cls.wb = openpyxl.load_workbook(DEFAULT_EXCEL_PATH, data_only=True)
        cls.ws = cls.wb["Master Table"]

    @classmethod
    def tearDownClass(cls):
        cls.wb.close()

    def test_multi_replacement_pv_factor(self):
        r = 0.0938
        expected_15 = (1.0 + r) ** (-15) + (1.0 + r) ** (-30)
        self.assertAlmostEqual(compute_replacement_pv_factor(15, 40, r), expected_15, places=12)
        self.assertAlmostEqual(compute_replacement_pv_factor(20, 40, r), (1.0 + r) ** (-20), places=12)
        self.assertAlmostEqual(compute_replacement_pv_factor(40, 40, r), 0.0, places=12)

    def test_exact_excel_parity_volume_distance_all_35_rows(self):
        """Assert every calculated column (T..AX + D29 + D30) matches Excel at 25 m / 17,810 m3 / 250 m."""
        self.assertEqual(self.defaults.sizing_mode, "volume")
        self.assertAlmostEqual(self.defaults.quarry_volume_m3, 17810.0)
        self.assertAlmostEqual(self.defaults.pit_distance_m, 250.0)
        self.assertAlmostEqual(self.defaults.bop_factor, 0.45)
        self.assertAlmostEqual(self.defaults.penstock_steel_rate_inr_per_kg, 180.0)

        results = run_psh_analysis(
            self.catalog_df, self.defaults, FilterConfig(require_power_match=True), self.sources_df
        )

        self.assertEqual(list(results.dashboard_table.columns), VOLUME_DASHBOARD_COLUMNS)
        for col in [
            "Generating power (kW)",
            "Annual energy delivered (kWh/yr)",
            "Penstock cost (INR)",
            "LEVELIZED COST OF ENERGY (INR per kWh delivered)",
        ]:
            self.assertTrue(pd.api.types.is_numeric_dtype(results.dashboard_table[col]))

        self.assertAlmostEqual(results.crf, float(self.ws["D29"].value), places=9)
        self.assertAlmostEqual(self.defaults.length_to_head_ratio, float(self.ws["D30"].value), places=9)

        df = results.full_table
        self.assertEqual(len(df), 35)

        numeric_checks = [
            ("T", "usable_head_min_m"),
            ("U", "usable_head_max_m"),
            ("W", "generating_head_m"),
            ("X", "pumping_head_m"),
            ("Y", "water_flow_m3_s"),
            ("Z", "reservoir_volume_m3"),
            ("AA", "round_trip_efficiency"),
            ("AB", "effective_power_kw"),
            ("AD", "pump_motor_power_kw"),
            ("AG", "annual_electricity_delivered_kwh"),
            ("AH", "penstock_slope_length_m"),
            ("AI", "penstock_diameter_m"),
            ("AJ", "penstock_cost_inr"),
            ("AK", "equipment_cost_inr"),
            ("AL", "reservoir_cost_inr"),
            ("AM", "total_capital_cost_inr"),
            ("AN", "annual_capital_charge_inr"),
            ("AO", "annual_fixed_om_inr"),
            ("AP", "annual_replacement_inr"),
            ("AQ", "annual_charging_cost_inr"),
            ("AR", "lcoe_capital_inr_per_kwh"),
            ("AS", "lcoe_fixed_om_inr_per_kwh"),
            ("AT", "lcoe_replacement_inr_per_kwh"),
            ("AU", "lcoe_variable_om_inr_per_kwh"),
            ("AV", "lcoe_charging_inr_per_kwh"),
            ("AW", "lcoe_total_inr_per_kwh"),
        ]

        bool_checks = [
            ("V", "head_match"),
            ("AC", "gen_power_match"),
            ("AE", "pump_power_match"),
            ("AF", "all_criteria_match"),
        ]

        for idx in range(35):
            excel_row = 60 + idx
            row = df.iloc[idx]

            for col_letter, py_col in numeric_checks:
                expected = float(self.ws[f"{col_letter}{excel_row}"].value)
                actual = float(row[py_col])
                self.assertAlmostEqual(
                    actual,
                    expected,
                    delta=max(1e-6, abs(expected) * 1e-9),
                    msg=f"Mismatch at row {excel_row} col {col_letter} ({py_col})",
                )

            for col_letter, py_col in bool_checks:
                expected_bool = self.ws[f"{col_letter}{excel_row}"].value == "Yes"
                self.assertEqual(bool(row[py_col]), expected_bool)

            excel_rank = self.ws[f"AX{excel_row}"].value
            if excel_rank is None or excel_rank == "":
                self.assertTrue(pd.isna(row["rank"]))
            else:
                self.assertEqual(int(row["rank"]), int(excel_rank))

    def test_45m_vs_115m_and_distance_differentiate_lcoe(self):
        """Verify 45 m and 115 m no longer produce identical LCOE for the same machine,
        and longer pit distance raises LCOE."""
        inp_45_250 = PSHInputs(**{**self.defaults.__dict__, "head_min_m": 45.0, "head_max_m": 45.0, "pit_distance_m": 250.0})
        inp_115_250 = PSHInputs(**{**self.defaults.__dict__, "head_min_m": 115.0, "head_max_m": 115.0, "pit_distance_m": 250.0})
        inp_45_1000 = PSHInputs(**{**self.defaults.__dict__, "head_min_m": 45.0, "head_max_m": 45.0, "pit_distance_m": 1000.0})

        r45 = run_psh_analysis(self.catalog_df, inp_45_250, FilterConfig(require_power_match=False)).full_table
        r115 = run_psh_analysis(self.catalog_df, inp_115_250, FilterConfig(require_power_match=False)).full_table
        r45_long = run_psh_analysis(self.catalog_df, inp_45_1000, FilterConfig(require_power_match=False)).full_table

        lcoe_45_250 = float(r45[r45["combination_number"] == 10].iloc[0]["lcoe_total_inr_per_kwh"])
        lcoe_115_250 = float(r115[r115["combination_number"] == 10].iloc[0]["lcoe_total_inr_per_kwh"])
        lcoe_45_1000 = float(r45_long[r45_long["combination_number"] == 10].iloc[0]["lcoe_total_inr_per_kwh"])

        self.assertLess(lcoe_115_250, lcoe_45_250)
        self.assertGreater(lcoe_45_1000, lcoe_45_250)

    def test_one_click_exports(self):
        res = run_psh_analysis(self.catalog_df, self.defaults, FilterConfig(require_power_match=True), self.sources_df)
        xlsx_bytes = export_results_excel_bytes(res)
        wb = openpyxl.load_workbook(BytesIO(xlsx_bytes))
        self.assertEqual(
            wb.sheetnames,
            ["Filtered Dashboard", "Full Calculations", "Inputs & Assumptions", "Sources"],
        )
        csv_text = export_full_csv_bytes(res).decode("utf-8-sig")
        self.assertIn("Penstock installed cost (Indian Rupees)", csv_text)


if __name__ == "__main__":
    unittest.main()
