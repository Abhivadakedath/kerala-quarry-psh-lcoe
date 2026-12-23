"""Economic & LCOE calculation module (HydroGenerate-style stage 3).

Implements exact Excel Master Table equations (Cell D27 and Columns AG through AT),
including multi-replacement discounting and dual Volume / Target Power sizing modes.
"""

from __future__ import annotations

import numpy as np
import pandas as pd

from .models import PSHInputs


def compute_crf(discount_rate: float, project_life_years: float) -> float:
    """Excel D27: =IF($D$12=0, 1/$D$13, $D$12*(1+$D$12)^$D$13/((1+$D$12)^$D$13-1))"""
    if discount_rate == 0.0:
        return 1.0 / project_life_years
    factor = (1.0 + discount_rate) ** project_life_years
    return discount_rate * factor / (factor - 1.0)


def compute_replacement_pv_factor(
    machine_life_years: float,
    project_life_years: float,
    discount_rate: float,
) -> float:
    """Sum present-value discount factors for every replacement occurring strictly
    before the end of the project life (years R, 2R, 3R, ... < D13)."""
    if machine_life_years <= 0 or machine_life_years >= project_life_years:
        return 0.0
    pv_factor = 0.0
    year = machine_life_years
    while year < project_life_years:
        pv_factor += (1.0 + discount_rate) ** (-year)
        year += machine_life_years
    return pv_factor


def _compute_econ_at_endpoint(
    df: pd.DataFrame,
    inputs: PSHInputs,
    crf: float,
    pv_factors: pd.Series,
    eff_power_kw: pd.Series,
    pump_power_kw: pd.Series,
    reservoir_vol_m3: pd.Series,
    annual_kwh: pd.Series,
    penstock_cost_inr: pd.Series,
) -> dict[str, pd.Series]:
    """Compute equipment cost, reservoir cost, CapEx, annual charges, and 5-part LCOE at one head endpoint."""
    # Col AG: Equipment cost (INR) = IF(E=1, MAX(AU, AC)*Q, AU*Q + AC*P)
    single_unit_cost = np.maximum(eff_power_kw, pump_power_kw) * df["turbine_cost_inr_per_kw"]
    two_unit_cost = (
        eff_power_kw * df["turbine_cost_inr_per_kw"]
        + pump_power_kw * df["pump_cost_inr_per_kw"]
    )
    equipment_cost = pd.Series(
        np.where(df["num_machines"] == 1, single_unit_cost, two_unit_cost),
        index=df.index,
        dtype=float,
    )

    # Col AH: Reservoir cost (INR) = D14 * AB * D20
    reservoir_cost = inputs.num_reservoirs * reservoir_vol_m3 * inputs.reservoir_cost_inr_per_m3

    # Col AI: Total capital cost (INR) = (AG * (1 + D20) + AX + AH) * (1 + D23) * (1 + D24)
    total_capex = (
        (equipment_cost * (1.0 + inputs.bop_factor) + penstock_cost_inr + reservoir_cost)
        * (1.0 + inputs.indirect_cost_fraction)
        * (1.0 + inputs.contingency_fraction)
    )

    # Col AJ: Annual capital charge (INR/yr) = AI * D27
    annual_capital_charge = total_capex * crf

    # Col AK: Annual fixed O&M (INR/yr) = AI * D23
    annual_fixed_om = total_capex * inputs.fixed_om_fraction

    # Col AL: Annual machine replacement (INR/yr)
    annual_replacement = equipment_cost * pv_factors * crf

    # Col AM: Annual charging electricity cost (INR/yr) = AF / X * D11
    annual_charging = annual_kwh / df["round_trip_efficiency"] * inputs.charging_price_inr_per_kwh

    # Cols AN..AR: LCOE components (INR/kWh)
    lcoe_capital = annual_capital_charge / annual_kwh
    lcoe_fixed_om = annual_fixed_om / annual_kwh
    lcoe_replacement = annual_replacement / annual_kwh
    lcoe_variable_om = pd.Series(inputs.variable_om_inr_per_kwh, index=df.index, dtype=float)
    lcoe_charging = annual_charging / annual_kwh

    # Col AS: Total LCOE (INR/kWh) = SUM(AN:AR)
    lcoe_total = (
        lcoe_capital
        + lcoe_fixed_om
        + lcoe_replacement
        + lcoe_variable_om
        + lcoe_charging
    )

    return {
        "equipment_cost_inr": equipment_cost,
        "reservoir_cost_inr": reservoir_cost,
        "total_capital_cost_inr": total_capex,
        "annual_capital_charge_inr": annual_capital_charge,
        "annual_fixed_om_inr": annual_fixed_om,
        "annual_replacement_inr": annual_replacement,
        "annual_charging_cost_inr": annual_charging,
        "lcoe_capital_inr_per_kwh": lcoe_capital,
        "lcoe_fixed_om_inr_per_kwh": lcoe_fixed_om,
        "lcoe_replacement_inr_per_kwh": lcoe_replacement,
        "lcoe_variable_om_inr_per_kwh": lcoe_variable_om,
        "lcoe_charging_inr_per_kwh": lcoe_charging,
        "lcoe_total_inr_per_kwh": lcoe_total,
    }


def evaluate_economics(df: pd.DataFrame, inputs: PSHInputs) -> tuple[pd.DataFrame, float]:
    """Evaluate exact equipment cost, CapEx, annual charges, and LCOE across [H_eff_min, H_eff_max]."""
    out = df.copy()
    crf = compute_crf(inputs.discount_rate, inputs.project_life_years)

    if inputs.include_replacement:
        pv_factors = out["machine_life_years"].apply(
            lambda life: compute_replacement_pv_factor(
                float(life), inputs.project_life_years, inputs.discount_rate
            )
        )
    else:
        pv_factors = pd.Series(0.0, index=out.index, dtype=float)

    # Evaluate at H_eff_min (canonical Excel single-head value; worst-case LCOE when D20 > 0)
    econ_at_hmin = _compute_econ_at_endpoint(
        out,
        inputs,
        crf,
        pv_factors,
        out["effective_power_kw_at_hmin"],
        out["pump_motor_power_kw_at_hmin"],
        out["reservoir_volume_m3_at_hmin"],
        out["annual_electricity_delivered_kwh_at_hmin"],
        out["penstock_cost_inr_at_hmin"],
    )

    # Evaluate at H_eff_max (best-case LCOE when D20 > 0)
    econ_at_hmax = _compute_econ_at_endpoint(
        out,
        inputs,
        crf,
        pv_factors,
        out["effective_power_kw_at_hmax"],
        out["pump_motor_power_kw_at_hmax"],
        out["reservoir_volume_m3_at_hmax"],
        out["annual_electricity_delivered_kwh_at_hmax"],
        out["penstock_cost_inr_at_hmax"],
    )

    # Attach canonical columns (at H_eff_min; exact match to single-head Excel)
    for k, series in econ_at_hmin.items():
        out[k] = series

    # Attach best-case (H_eff_max) LCOE breakdown components so charts can match rank_by
    out["lcoe_capital_at_hmax_inr_per_kwh"] = econ_at_hmax["lcoe_capital_inr_per_kwh"]
    out["lcoe_fixed_om_at_hmax_inr_per_kwh"] = econ_at_hmax["lcoe_fixed_om_inr_per_kwh"]

    # Attach range bounds across [H_eff_min, H_eff_max]
    out["reservoir_cost_min_inr"] = np.minimum(
        econ_at_hmin["reservoir_cost_inr"], econ_at_hmax["reservoir_cost_inr"]
    )
    out["reservoir_cost_max_inr"] = np.maximum(
        econ_at_hmin["reservoir_cost_inr"], econ_at_hmax["reservoir_cost_inr"]
    )
    out["total_capital_cost_min_inr"] = np.minimum(
        econ_at_hmin["total_capital_cost_inr"], econ_at_hmax["total_capital_cost_inr"]
    )
    out["total_capital_cost_max_inr"] = np.maximum(
        econ_at_hmin["total_capital_cost_inr"], econ_at_hmax["total_capital_cost_inr"]
    )
    out["lcoe_min_inr_per_kwh"] = np.minimum(
        econ_at_hmin["lcoe_total_inr_per_kwh"], econ_at_hmax["lcoe_total_inr_per_kwh"]
    )
    out["lcoe_max_inr_per_kwh"] = np.maximum(
        econ_at_hmin["lcoe_total_inr_per_kwh"], econ_at_hmax["lcoe_total_inr_per_kwh"]
    )

    return out, crf


def assign_ranks(df: pd.DataFrame, rank_col: str = "lcoe_min_inr_per_kwh") -> pd.DataFrame:
    """Assign Excel-style competition rank (1 = lowest LCOE) among rows passing all filters."""
    out = df.copy()
    matched_mask = out["passes_all_filters"]
    ranks = pd.Series(pd.NA, index=out.index, dtype="Int64")

    if matched_mask.any():
        matched_vals = out.loc[matched_mask, rank_col]
        computed = matched_vals.apply(lambda v: int((matched_vals < v).sum()) + 1)
        ranks.loc[matched_mask] = computed.astype("Int64")

    out["rank"] = ranks
    return out
