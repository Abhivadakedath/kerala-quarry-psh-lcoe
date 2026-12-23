"""Data models for the PSH LCOE engine (HydroGenerate-inspired workflow).

Supports both:
  - sizing_mode == "volume": Site-constrained Quarry Pair Volume (m3) + Pit Distance (m) ->
    computes penstock sizing/cost, each machine's generating power (kW), and annual kWh.
  - sizing_mode == "power":  Target Rated Generating Power (kW) + Pit Distance (m) ->
    computes required working reservoir volume (m3) and penstock sizing/cost.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional
import math
import pandas as pd


@dataclass
class PSHInputs:
    """All user-configurable inputs from Master Table cells D5:D28."""

    sizing_mode: str = "volume"  # "volume" or "power"
    quarry_volume_m3: float = 17810.0
    usable_volume_fraction: float = 1.0
    pit_distance_m: float = 250.0  # D7: Horizontal GIS distance between quarry pits (m)

    head_min_m: float = 25.0
    head_max_m: float = 25.0
    rated_power_kw: float = 55.0
    discharge_hours: float = 6.0
    charge_hours: float = 6.0
    cycles_per_year: float = 300.0
    availability: float = 0.95
    charging_price_inr_per_kwh: float = 3.0
    discount_rate: float = 0.0938
    project_life_years: float = 40.0
    num_reservoirs: int = 0
    motor_efficiency: float = 0.92
    generator_efficiency: float = 0.92
    electrical_efficiency: float = 0.98
    hydraulic_head_loss: float = 0.05
    bop_factor: float = 0.45  # D20: Non-penstock BoP factor (reduced from 0.70x)
    penstock_steel_rate_inr_per_kg: float = 180.0  # D21: Installed MS steel penstock rate (INR/kg)
    reservoir_cost_inr_per_m3: float = 0.0
    indirect_cost_fraction: float = 0.12
    contingency_fraction: float = 0.10
    fixed_om_fraction: float = 0.04
    variable_om_inr_per_kwh: float = 0.185
    include_replacement: bool = True
    gravity: float = 9.81

    @property
    def usable_quarry_volume_m3(self) -> float:
        return self.quarry_volume_m3 * self.usable_volume_fraction

    @property
    def length_to_head_ratio(self) -> float:
        return math.sqrt(self.pit_distance_m ** 2 + self.head_min_m ** 2) / self.head_min_m

    def validate(self) -> None:
        if self.sizing_mode not in ("volume", "power"):
            raise ValueError("sizing_mode must be 'volume' or 'power'.")
        if self.head_min_m <= 0 or self.head_max_m <= 0:
            raise ValueError("Gross head must be positive.")
        if self.head_min_m > self.head_max_m:
            raise ValueError("Minimum head cannot exceed maximum head.")
        if self.pit_distance_m < 0:
            raise ValueError("Horizontal pit distance cannot be negative.")
        if self.penstock_steel_rate_inr_per_kg < 0:
            raise ValueError("Installed penstock steel rate cannot be negative.")
        if self.sizing_mode == "power" and self.rated_power_kw <= 0:
            raise ValueError("Rated generating power must be positive.")
        if self.sizing_mode == "volume":
            if self.quarry_volume_m3 <= 0:
                raise ValueError("Quarry pair volume must be positive.")
            if not (0 < self.usable_volume_fraction <= 1.0):
                raise ValueError("Usable volume fraction must be in (0, 1].")
        if self.discharge_hours <= 0 or self.charge_hours <= 0:
            raise ValueError("Discharge and charge durations must be positive.")
        if self.cycles_per_year <= 0 or not (0 < self.availability <= 1):
            raise ValueError("Cycles/year must be > 0 and availability in (0, 1].")
        if self.project_life_years <= 0:
            raise ValueError("Project life must be positive.")
        if not (0 <= self.hydraulic_head_loss < 1):
            raise ValueError("Hydraulic head loss must be in [0, 1).")


@dataclass
class FilterConfig:
    """Advanced filtering options applied on top of head-range matching."""

    require_power_match: bool = True
    configurations: Optional[list[str]] = None
    pump_types: Optional[list[str]] = None
    turbine_types: Optional[list[str]] = None
    max_lcoe_inr_per_kwh: Optional[float] = None
    min_round_trip_efficiency: Optional[float] = None
    rank_by: str = "lcoe_min"  # "lcoe_min" or "lcoe_max"


@dataclass
class PSHResults:
    """Structured output returned by the PSH pipeline."""

    inputs: PSHInputs
    filters: FilterConfig
    crf: float
    full_table: pd.DataFrame
    matched_table: pd.DataFrame
    dashboard_table: pd.DataFrame
    head_sensitivity: pd.DataFrame = field(default_factory=pd.DataFrame)
    sources: pd.DataFrame = field(default_factory=pd.DataFrame)
