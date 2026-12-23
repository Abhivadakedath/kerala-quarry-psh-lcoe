"""Machine selection & head-range overlap module (HydroGenerate-style stage 1)."""

from __future__ import annotations

import numpy as np
import pandas as pd

from .models import FilterConfig, PSHInputs


def evaluate_head_selection(
    df: pd.DataFrame,
    inputs: PSHInputs,
) -> pd.DataFrame:
    """Compute usable head range [T, U], head-range overlap [H_min, H_max],
    and effective head band [H_eff_min, H_eff_max].

    Excel formulas preserved:
      - T: usable_head_min_m = MAX(F, H)
      - U: usable_head_max_m = MIN(G, I)
      - V: head_match = (T <= U) AND (U >= H_min) AND (T <= H_max)
    """
    out = df.copy()

    out["usable_head_min_m"] = np.maximum(
        out["pump_head_min_m"], out["turbine_head_min_m"]
    )
    out["usable_head_max_m"] = np.minimum(
        out["pump_head_max_m"], out["turbine_head_max_m"]
    )

    has_valid_usable_band = out["usable_head_min_m"] <= out["usable_head_max_m"]

    out["head_match"] = (
        has_valid_usable_band
        & (out["usable_head_max_m"] >= inputs.head_min_m)
        & (out["usable_head_min_m"] <= inputs.head_max_m)
    )

    out["effective_head_min_m"] = np.where(
        out["head_match"],
        np.maximum(inputs.head_min_m, out["usable_head_min_m"]),
        inputs.head_min_m,
    )
    out["effective_head_max_m"] = np.where(
        out["head_match"],
        np.minimum(inputs.head_max_m, out["usable_head_max_m"]),
        inputs.head_max_m,
    )

    return out


def apply_criteria_and_filters(
    df: pd.DataFrame,
    filters: FilterConfig,
) -> pd.DataFrame:
    """Compute generating-power fit (Col W), pump-power fit (Col AD),
    core criteria match (Col AE), and advanced dashboard filters.

    In head-range mode (H_eff_min < H_eff_max), power fit checks whether the
    system's power band [P_at_hmin, P_at_hmax] overlaps the machine's valid
    range [P_min, P_max]. When H_eff_min == H_eff_max, this reduces identically
    to Excel's single-point check (P >= P_min AND P <= P_max).
    """
    out = df.copy()

    # Generating power match (Col W)
    out["gen_power_match"] = (
        (out["effective_power_kw_at_hmax"] >= out["turbine_power_min_kw"])
        & (out["effective_power_kw_at_hmin"] <= out["turbine_power_max_kw"])
    )

    # Pump motor power match (Col AD)
    out["pump_power_match"] = (
        (out["pump_motor_power_kw_at_hmax"] >= out["pump_power_min_kw"])
        & (out["pump_motor_power_kw_at_hmin"] <= out["pump_power_max_kw"])
    )

    if filters.require_power_match:
        out["all_criteria_match"] = (
            out["head_match"] & out["gen_power_match"] & out["pump_power_match"]
        )
    else:
        out["all_criteria_match"] = out["head_match"]

    mask = out["all_criteria_match"].copy()

    if filters.configurations:
        mask &= out["configuration"].isin(filters.configurations)
    if filters.pump_types:
        mask &= out["pump_type"].isin(filters.pump_types)
    if filters.turbine_types:
        mask &= out["turbine_type"].isin(filters.turbine_types)
    if filters.max_lcoe_inr_per_kwh is not None:
        mask &= out["lcoe_min_inr_per_kwh"] <= filters.max_lcoe_inr_per_kwh
    if filters.min_round_trip_efficiency is not None:
        mask &= out["round_trip_efficiency"] >= filters.min_round_trip_efficiency

    out["passes_all_filters"] = mask
    return out
