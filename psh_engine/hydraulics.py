"""Hydraulic, penstock & energy sizing module (HydroGenerate-style stage 2).

Supports both:
  - sizing_mode == "volume": Flow Q = V_usable / (t_d * 3600), then actual
    generating power P_gen = g * Q * H_gen * eta_t * eta_g * eta_e (different per machine).
  - sizing_mode == "power":  Target generating power P_gen = D6, then required
    flow Q = D6 / (g * H_gen * eta_t * eta_g * eta_e) and V = Q * t_d * 3600.

Also computes distance-driven mild steel penstock sizing & installed cost (Cols AV-AX):
  - Slope length L = SQRT(distance^2 + head^2)
  - Pipe diameter D = SQRT(4 * Q_max / (pi * 3.0 m/s))
  - Wall thickness t = MAX(4 mm, Barlow hoop at 1.25 * H_pump / 140 MPa + 2 mm corrosion)
  - Penstock cost = pi * D * t * L * 7850 kg/m3 * installed steel rate (INR/kg)
"""

from __future__ import annotations

import numpy as np
import pandas as pd

from .models import PSHInputs


PENSTOCK_DESIGN_VELOCITY_M_S = 3.0
PENSTOCK_SURGE_FACTOR = 1.25
PENSTOCK_ALLOWABLE_STRESS_PA = 140_000_000.0
PENSTOCK_CORROSION_ALLOWANCE_M = 0.002
PENSTOCK_MIN_THICKNESS_M = 0.004
STEEL_DENSITY_KG_M3 = 7850.0


def compute_round_trip_efficiency(df: pd.DataFrame, inputs: PSHInputs) -> pd.Series:
    """Excel Col X: =N*O*$D$16*$D$17*$D$18^2*((1-$D$19)/(1+$D$19))"""
    head_loss_ratio = (1.0 - inputs.hydraulic_head_loss) / (
        1.0 + inputs.hydraulic_head_loss
    )
    return (
        df["pump_efficiency"]
        * df["turbine_efficiency"]
        * inputs.motor_efficiency
        * inputs.generator_efficiency
        * (inputs.electrical_efficiency ** 2)
        * head_loss_ratio
    )


def compute_hydraulics_at_head(
    df: pd.DataFrame,
    inputs: PSHInputs,
    head_series: pd.Series,
    rte_series: pd.Series,
    suffix: str = "",
) -> pd.DataFrame:
    """Evaluate exact hydraulic, penstock & energy sizing at a given head series (in metres)."""
    gen_head = head_series * (1.0 - inputs.hydraulic_head_loss)
    pump_head = head_series * (1.0 + inputs.hydraulic_head_loss)

    if inputs.sizing_mode == "volume":
        usable_vol = inputs.usable_quarry_volume_m3
        water_flow = pd.Series(
            usable_vol / (inputs.discharge_hours * 3600.0),
            index=df.index,
            dtype=float,
        )
        reservoir_vol = water_flow * inputs.discharge_hours * 3600.0
        effective_power = (
            inputs.gravity
            * water_flow
            * gen_head
            * df["turbine_efficiency"]
            * inputs.generator_efficiency
            * inputs.electrical_efficiency
        )
    else:
        effective_power = pd.Series(
            inputs.rated_power_kw, index=df.index, dtype=float
        )
        water_flow = effective_power / (
            inputs.gravity
            * gen_head
            * df["turbine_efficiency"]
            * inputs.generator_efficiency
            * inputs.electrical_efficiency
        )
        reservoir_vol = water_flow * inputs.discharge_hours * 3600.0

    # Col AC: Pump motor power needed (kW) = P_gen * t_d / X / t_c
    pump_power = (
        effective_power
        * inputs.discharge_hours
        / rte_series
        / inputs.charge_hours
    )

    # Col AF: Electricity delivered per year (kWh) = P_gen * t_d * cycles * avail
    annual_kwh = (
        effective_power
        * inputs.discharge_hours
        * inputs.cycles_per_year
        * inputs.availability
    )

    # Cols AV, AW, AX: Penstock slope length, internal diameter & installed cost
    penstock_length = np.sqrt(inputs.pit_distance_m ** 2 + head_series ** 2)
    design_flow = reservoir_vol / (min(inputs.discharge_hours, inputs.charge_hours) * 3600.0)
    penstock_diameter = np.sqrt(4.0 * design_flow / (np.pi * PENSTOCK_DESIGN_VELOCITY_M_S))
    pressure_thickness = (
        1000.0
        * inputs.gravity
        * (PENSTOCK_SURGE_FACTOR * pump_head)
        * penstock_diameter
        / (2.0 * PENSTOCK_ALLOWABLE_STRESS_PA)
        + PENSTOCK_CORROSION_ALLOWANCE_M
    )
    wall_thickness = np.maximum(PENSTOCK_MIN_THICKNESS_M, pressure_thickness)
    penstock_cost = (
        np.pi
        * penstock_diameter
        * wall_thickness
        * penstock_length
        * STEEL_DENSITY_KG_M3
        * inputs.penstock_steel_rate_inr_per_kg
    )

    return pd.DataFrame(
        {
            f"generating_head_m{suffix}": gen_head,
            f"pumping_head_m{suffix}": pump_head,
            f"water_flow_m3_s{suffix}": water_flow,
            f"reservoir_volume_m3{suffix}": reservoir_vol,
            f"effective_power_kw{suffix}": effective_power,
            f"pump_motor_power_kw{suffix}": pump_power,
            f"annual_electricity_delivered_kwh{suffix}": annual_kwh,
            f"penstock_slope_length_m{suffix}": penstock_length,
            f"penstock_diameter_m{suffix}": penstock_diameter,
            f"penstock_cost_inr{suffix}": penstock_cost,
        },
        index=df.index,
    )


def evaluate_hydraulics(df: pd.DataFrame, inputs: PSHInputs) -> pd.DataFrame:
    """Add all hydraulic, penstock & energy sizing columns at both head endpoints."""
    out = df.copy()
    out["round_trip_efficiency"] = compute_round_trip_efficiency(out, inputs)

    hyd_at_min = compute_hydraulics_at_head(
        out, inputs, out["effective_head_min_m"], out["round_trip_efficiency"], suffix="_at_hmin"
    )
    hyd_at_max = compute_hydraulics_at_head(
        out, inputs, out["effective_head_max_m"], out["round_trip_efficiency"], suffix="_at_hmax"
    )

    out = pd.concat([out, hyd_at_min, hyd_at_max], axis=1)

    # Canonical aliases matching Excel Cols Y, Z, AA, AB, AC, AF, AU, AV, AW, AX
    out["generating_head_m"] = out["generating_head_m_at_hmin"]
    out["pumping_head_m"] = out["pumping_head_m_at_hmin"]
    out["water_flow_m3_s"] = out["water_flow_m3_s_at_hmin"]
    out["reservoir_volume_m3"] = out["reservoir_volume_m3_at_hmin"]
    out["effective_power_kw"] = out["effective_power_kw_at_hmin"]
    out["pump_motor_power_kw"] = out["pump_motor_power_kw_at_hmin"]
    out["annual_electricity_delivered_kwh"] = out["annual_electricity_delivered_kwh_at_hmin"]
    out["penstock_slope_length_m"] = out["penstock_slope_length_m_at_hmin"]
    out["penstock_diameter_m"] = out["penstock_diameter_m_at_hmin"]
    out["penstock_cost_inr"] = out["penstock_cost_inr_at_hmin"]

    return out
