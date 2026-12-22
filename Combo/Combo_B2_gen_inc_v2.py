#==============================================================================
#  Flex Load II: FL Reserve Calculator
#  Author:  Othman Murad, Portland State University (PSU Power Lab)
#  Advisor: Dr. Robert B. Bass
#
#  Acknowledgments
#  ---------------
#  This work was funded and supported by the Northwest Energy Efficiency
#  Alliance (NEEA) as part of the Flex Load II project.
#
#  Simulations use OCHRE (Object-oriented Controllable High-resolution
#  Residential Energy model), developed by the National Renewable Energy
#  Laboratory (NREL).
#
#  Code development and contributions:
#    - Dana P. and Jeff Dinsmore: Developed the original OCHRE simulation
#                      scripts this code builds on.
#    - Thomas Metzler: Developed the simulation code for the individual load
#                      types and integrated them into the combined (combo) code.
#    - Alex Wardwell:  Extended the code to Regulation Service.
#    - Othman Murad:   Developed the Reserve Service code: the reserve
#                      dispatcher, per-load DEC/INC control rules, the Excel
#                      link, and the TFP/FLC/FLI calculations.
#
#  Last updated: December 2026
#==============================================================================
"""
FLC Combo INC (shed) test: every home runs all its flexible loads together (water heater, HVAC,
dryer, EV, battery) in one OCHRE dwelling. The dispatcher picks units from all loads, in DEVICES order, to hold the
fleet's load reduction, reduction = baseline - controlled, at a target during the event (reserve service).

Self-contained: each load's settings and rules (command levels, when a unit can start, when it stops) are written
in this file, in the DEVICE SETTINGS and DEVICE RULES sections. They were copied from each load's
<Load>_B2_gen_inc.py; keep both in sync when a load's rules change.

v2: Excel link (target in MW, CF_baseline availability file) and review fixes; the original
Combo_B2_gen_inc.py is unchanged. Results go to the same Ready_data folders; the C scripts to use are the _v2 ones.
"""

import os
import re
import sys
import json
import math
import copy
import random
import shutil
import tempfile
import threading
import datetime as dt
import concurrent.futures
from pathlib import Path

import pandas as pd
import ochre
from tqdm import tqdm
from ochre import Dwelling
from ochre.utils.schedule import ALL_SCHEDULE_NAMES
from run_context import save_filename, save_input_folder
from Combo_A1_adjust_inputs import SETTINGS, prepare_inputs, describe, INPUT_FOLDER as A1_INPUT_FOLDER

#########################################
# USER SETTINGS
#########################################

# Test name; each test gets its own folder in Ready_data.
filename = os.environ.get('OCHRE_FILENAME', 'FLC_Combo_INC_Test')
PIPELINE = "FLC_Combo_INC_v2"
DIRECTION = "inc"

# Loads, water heater type, season, day type, homes and load parameters come from Excel through
# Combo_A1_adjust_inputs.py (SETTINGS), which also rebuilds the input files at the start of every run.
WH_TYPE = SETTINGS["wh_type"]          # "HPWH" or "ERWH"
SEASON = SETTINGS["season"]            # "summer": HVAC = air conditioning; "winter": HVAC = electric heating
DAY_TYPE = SETTINGS["day_type"]        # "weekday" or "weekend"
EVENT_DATE = SETTINGS["event_date"]    # hottest (summer) / coldest (winter) day of that type
P = SETTINGS["params"]                 # load parameters from Excel (or their defaults)
MAX_HOMES = int(os.environ.get('FLC_MAX_HOMES', 0))  # 0 = every home; a small number for a quick test

DURATION_DAYS = 2  # day 1 is warm-up, the event happens on day 2
T_RES = int(os.environ.get('OCHRE_TIMESTEP_MIN', 1))  # minutes

# Event start time, length, and the requested reserve target (kW, positive) from Excel.
if 'reserve_event' not in globals():
    reserve_event = {
        'dispatch_time': os.environ.get('OCHRE_DISPATCH_TIME', '14:00'),
        'duration': float(os.environ.get('OCHRE_DURATION_HR', 2.0)),
    }
TARGET_KW = float(os.environ.get('OCHRE_TARGET_KW') or os.environ.get('OCHRE_TARGET_REDUCTION_KW') or 250.0)
# Excel target in MW for the whole population (n = alpha x N units of the tested load). When it is set, it replaces
# TARGET_KW once the units of the tested load are counted (scale_target_mw, main block):
#   TARGET_KW (simulated fleet) = target_MW x 1000 x units simulated / (alpha x N x rho x omega x sigma)
# rho, omega and sigma only scale the target: every simulated unit can still be dispatched, so the delivery ratio is
# per enrolled unit (FLC uses the same factors, so FLC = delivery ratio x target MW either way).
TARGET_MW = float(os.environ.get('OCHRE_TARGET_MW') or 0) or None
POPULATION = float(os.environ.get('OCHRE_POPULATION') or 840457)                    # N
ADOPTION = float(os.environ.get('OCHRE_ADOPTION') or 0.503)                          # alpha
PARTICIPATION_RATE = float(os.environ.get('OCHRE_PARTICIPATION_RATE') or 1.0)       # rho
REACHABLE_RATE = float(os.environ.get('OCHRE_REACHABLE_RATE') or 1.0)               # omega
SHIFT_CONFORMANCE = float(os.environ.get('OCHRE_SHIFT_CONFORMANCE') or 1.0)         # sigma
# The fleet is held at or above the target: the target is the floor, the ceiling is TARGET_KW + BAND_KW.
# BAND_KW = BAND_PCT of the target, but at least BAND_MIN_UNITS units' worth of the loads in the test
# (set below, once the loads are known). Units are dispatched up to the middle of the band (AIM_KW), so
# units dropping out eat into the extra margin instead of pulling the fleet below the target.
BAND_PCT = 0.05
BAND_MIN_UNITS = 2
SIGN = -1  # fleet change = SIGN * (controlled - baseline), positive when the fleet is doing its job

# Control level sent to every dispatched unit: "SHED", "CP" or "GE".
LEVEL = os.environ.get('OCHRE_LEVEL', 'SHED')
assert LEVEL in ("SHED", "CP", "GE"), "INC level must be SHED, CP or GE"

# Loads in the test ("ON" or "OFF", from Excel), in dispatch priority order: units of the first load are used first,
# and above the band units of the last load are released first. WH = the HPWH or the ERWH, whichever is ON.
_on = SETTINGS["loads"]
DEVICES = {"Dryer": _on["DRYER"], "EV": _on["EV"], "Battery": _on["BATTERY"], "HVAC": _on["HVAC"],
           "WH": "ON" if "ON" in (_on["HPWH"], _on["ERWH"]) else "OFF"}

# Dispatch settings (same logic as the single-load tests).
# Pending window per load [min]: after a unit is dispatched, its expected change counts as "pending" for this long
# (so the dispatcher does not send more units for the same shortfall before the response shows up). HVAC takes a
# few minutes to show its response; the water heaters, battery, EV and dryer respond at once. Each can be changed
# with OCHRE_PENDING_MIN_<LOAD> (e.g. OCHRE_PENDING_MIN_HVAC). A unit also stays pending until its own response
# time has passed, whichever is longer.
PENDING_MIN_DEFAULTS = {"WH": 1, "HVAC": 3, "Battery": 1, "EV": 1, "Dryer": 1}
PENDING_STEPS = {d: max(1, round(float(os.environ.get(f"OCHRE_PENDING_MIN_{d.upper()}", m)) / T_RES))
                 for d, m in PENDING_MIN_DEFAULTS.items()}
# Ramp: the fleet follows a straight line from 0 at dispatch to the target at RAMP_MIN minutes, so the
# target is reached at about RAMP_MIN (within 9-11 min) without spending more units than the line needs early
# on. There is no cap on units per step: each step the fleet change is predicted PREDICT_MIN ahead and the
# units that fill the gap to the line (then to AIM_KW) are dispatched (see run_dispatch).
RAMP_MIN = 10
PREDICT_MIN = 10          # the dispatcher predicts the fleet change this far ahead (min)
PROFILE_MAX_MIN = 60      # longest time after a response kept in each load's learned delivery shape (min)
PROFILE_PRIOR_UNITS = 1   # the shape starts at 1 (the rule's kW) with the weight of this many units' data
CTRL_PRIOR_UNITS = 1      # baseline/state models: their starting guess has the weight of this many units' data
ALLOW_OVERSHOOT_RELEASE = True   # above the band, park some active units
RELEASE_GROUP_SIZE = 20          # after the event, units go back to idle in groups of this size
RELEASE_GROUP_SPACING_MIN = 15   # minutes between release groups

#########################################
# DEVICE SETTINGS (from each load's B2_gen_inc.py)
#########################################

# --- Water heater: ERWH rules (from ERWH_B2_gen_inc.py) when WH_TYPE is ERWH, HPWH rules (below) when it is HPWH ---
# WH control parameters (F); the SHED/CP/GE levels are shared by both types
# GE - Grid Emergency, CP - Critical Peak, Shed
WH_Tcontrol_GEF = 90
WH_Tcontrol_GEdeadbandF = 10
WH_Tcontrol_CPF = 110
WH_Tcontrol_CPdeadbandF = 10
WH_Tcontrol_SHEDF = 120
WH_Tcontrol_deadbandF = 10

WH_TbaselineF = 130
WH_TdeadbandF = 7
WH_Tinit = 130

# From Excel: control temperature limits (F), compressor (HPWH) or element (ERWH) power (kW).
# Tank size, UEF and element power are written into home.xml by Combo_A1_adjust_inputs.py.
if WH_TYPE == "HPWH":
    WH_MAX_F, WH_MIN_F = P["HPWH"]["MaxWaterTemp"], P["HPWH"]["MinWaterTemp"]
else:
    WH_MAX_F, WH_MIN_F = P["ERWH"]["MaxCntrlWaterTemp"], P["ERWH"]["MinCntrlWaterTemp"]
HPWH_COMP_KW = P["HPWH"]["CompPwr"]
ERWH_ELEMENT_KW = P["ERWH"]["HeatElePwr"]
WH_MAX_TANK_TEMP_C = (WH_MAX_F - 32) * 5 / 9  # equipment limit (140 F by default)
WH_PRE_HEAT_MARGIN_F = 3  # idle units this close (F) above their baseline turn-on temperature can also be dispatched

# Response time in seconds (ERWH)
WH_RESPONSE_MIN = 30
WH_RESPONSE_MAX = 90

# HPWH rules (from HPWH_B2_gen_inc.py): SHED/CP/GE lowers the setpoint until the upper tank cools to the bottom of
# the level's deadband; the unit then reheats with the heat pump forced on (RECOVERY) until reused or released.
HPWH_TbaselineF = 130
HPWH_TdeadbandF = 7
HPWH_TinitF = 128
HPWH_DUTY_CYCLE_RECOVERY = 1.0
HPWH_EXPECTED_KW = 0.9 * HPWH_COMP_KW      # assumed reduced kW per unit (0.45 kW at the 0.5 kW default)

# --- HVAC (AC in summer, heating in winter; every home has the same ASHP) ---
# AC control parameters (F)
# GE - Grid Emergency, CP - Critical Peak, Shed
AC_Tcontrol_GEF = None        # GE: AC fully off for the whole event (no safety limit)
AC_Tcontrol_GEdeadbandF = 4
AC_Tcontrol_CPF = 78      # baseline + 6
AC_Tcontrol_CPdeadbandF = 4
AC_Tcontrol_SHEDF = 76
AC_Tcontrol_deadbandF = 4

AC_TbaselineF = 72
AC_TdeadbandF = 2
AC_TinitF = 72

# Heating control parameters (F)
# GE - Grid Emergency, CP - Critical Peak, Shed
HEAT_GE_RESTART_F = 55        # GE safety limit: heating restarts when the house falls to this
HEAT_Tcontrol_GEdeadbandF = 4
HEAT_Tcontrol_GEF = HEAT_GE_RESTART_F + 0.8 * HEAT_Tcontrol_GEdeadbandF  # 58.2 F: OCHRE turns heating on at setpoint - 0.8 x deadband
HEAT_Tcontrol_CPF = 62    # baseline - 6
HEAT_Tcontrol_CPdeadbandF = 4
HEAT_Tcontrol_SHEDF = 64
HEAT_Tcontrol_deadbandF = 4

HEAT_TbaselineF = 68
HEAT_TdeadbandF = 2
HEAT_TinitF = 68

# From Excel: indoor temperature limits (F) for the level setpoints. Heating/cooling capacities are written into
# home.xml by Combo_A1_adjust_inputs.py (default: each home's own).
HVAC_MAX_INDOOR_F = P["HVAC"]["MaxIndoorTemp"]
HVAC_MIN_INDOOR_F = P["HVAC"]["MinIndoorTemp"]

# Backup electric resistance heater of the ASHP (10.5 kW in every home): 1 = enabled, 0 = disabled.
BACKUP_HEAT = int(os.environ.get('OCHRE_BACKUP_HEAT', 0))

# Response time in seconds
HVAC_RESPONSE_MIN = 30
HVAC_RESPONSE_MAX = 90

# --- Clothes dryer (homes with an electric dryer; every cycle flat at DRYER_AVG_KW) ---
DRYER_RATED_KW = P["DRYER"]["RatedPwr"]  # element power (Excel, 4.0 kW default)
DRYER_AVG_KW = 0.8 * DRYER_RATED_KW      # normal cycle power (element cycling), 3.2 kW at the default
# Power during the event as a fraction of DRYER_RATED_KW, per level. GE leaves only the drum motor on.
DRYER_SHED_FRACTION = {"SHED": 0.5, "CP": 0.25, "GE": 0.1}
DRYER_MAX_SHED_MIN = P["DRYER"]["MaxDefTime"]  # total shed/deferral minutes allowed per cycle (Excel, 30 default)
DRYER_REST_MIN = 10                    # a parked dryer runs at full power at least this long before it is shed again
DRYER_MIN_ACTIVE_BEFORE_PARK_MIN = 5   # a dispatched dryer isn't parked for overshoot before this

# --- EV (one battery EV per home) ---
DEFAULT_CHARGER_POWER_KW = P["EV"]["ChargePwr"]  # charger power given to every home's EV (Excel, 11.5 kW default)
DEFAULT_CAPACITY_KWH = P["EV"]["BattCap"]        # battery capacity given to every home's EV (Excel, 60 kWh default)
EV_SHED_PCT = 0.5
EV_CP_PCT = 0.25
EV_GE_PCT = 0
EV_DEADLINE_MARGIN_HR = 0.25  # resume this long before the last moment that still reaches the target SOC

# --- Battery (one per home, no PV) ---
BATTERY_PARAMS = {
    "capacity_kwh": P["BATTERY"]["UsableEnergyCap"],  # Usable energy capacity in kWh (Excel, 12 default)
    "capacity": P["BATTERY"]["RatedPwr"],             # Max continuous power rating in kW (Excel, 5.0 default)
    "efficiency": 0.98,         # Discharging efficiency
    "efficiency_charge": 0.98,  # Charging efficiency
    "soc_init": 0.5,            # Overwritten per home by SOC_INIT_RANGE
    "soc_min": P["BATTERY"]["SoCOpRng"][0],           # Minimum allowable SOC (Excel, 10% default)
    "soc_max": P["BATTERY"]["SoCOpRng"][1],           # Maximum allowable SOC (Excel, 100% default)
}

# Control commands in kW (+ is charging/Load Up, - is discharging/Shed)
P_Battery_SHED_KW = -0.25 * BATTERY_PARAMS['capacity']     # Discharge battery Shed
P_Battery_CP_KW = -0.5 * BATTERY_PARAMS['capacity']        # Discharge battery CP
P_Battery_GE_KW = -1.0 * BATTERY_PARAMS['capacity']        # Discharge battery GE
P_Battery_IDLE_KW = 0.0                                    # Idle

# Each home starts at a random SOC in this range (40-80%, kept inside the operating range).
BATTERY_SOC_INIT_RANGE = (max(0.4, BATTERY_PARAMS["soc_min"]), min(0.8, BATTERY_PARAMS["soc_max"]))
BATTERY_SOC_MARGIN = 0.05            # a unit needs at least this much SOC room to be dispatched

ON_KW = 0.1  # a unit counts as running when its power is above this

#########################################
# PATHS AND DERIVED VALUES
#########################################

WORKING_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(WORKING_DIR)
INPUT_FOLDER = str(A1_INPUT_FOLDER)  # Combo/Input Files, rebuilt by Combo_A1_adjust_inputs.py every run
INPUT_DIR = os.path.join(INPUT_FOLDER, "bldg")
WEATHER_FILE = os.path.join(WORKING_DIR, "Weather", "USA_OR_Portland.Intl.AP.726980_TMY3.epw")
METADATA_FILE = os.path.join(ROOT, "HPWH", "Metadata", "OR_upgrade9.csv")
# RESULTS_DIR = os.path.join(WORKING_DIR, "Ready_data", filename)
RESULTS_DIR = os.path.join(os.environ.get("OCHRE_RESULTS_ROOT") or os.path.join(WORKING_DIR, "Ready_data"), filename)
XML_NAME = "home.xml"
SCHEDULE_NAME = "in.schedules.csv"
DT = dt.timedelta(minutes=T_RES)

START = dt.datetime.combine(EVENT_DATE, dt.time()) - dt.timedelta(days=DURATION_DAYS - 1)  # warm-up day first
dispatch_t = pd.to_datetime(f"{EVENT_DATE} {reserve_event['dispatch_time']}")
event_end = dispatch_t + pd.Timedelta(hours=reserve_event['duration'])


def f_to_c(temp_f):
    return (temp_f - 32) * 5 / 9


def f_to_c_delta(delta_f):
    return delta_f * 5 / 9


def clamp(x, lo, hi):
    return max(lo, min(hi, x))


def metadata_homes(column, values):
    """Home IDs (e.g. 'bldg0000062') whose ResStock metadata column has one of these values."""
    df = pd.read_csv(METADATA_FILE, usecols=["bldg_id", column], low_memory=False)
    return {f"bldg{int(b):07d}" for b in df.loc[df[column].isin(values), "bldg_id"]}

#########################################
# DEVICE RULES (how a unit of each load is controlled, dispatched and released)
#########################################
# Every load has the same functions; the dispatcher calls them for each unit u (a dict with the unit's
# OCHRE equipment u["dev"], its dwelling u["dwelling"] and its own memory u["info"]).

class Load:
    """Defaults shared by every load."""
    HOME_IDS = None            # homes that have this load (None = every home)

    def has_load(self, home_path):
        """True when this home has the load."""
        return self.HOME_IDS is None or os.path.basename(home_path).split("-")[0] in self.HOME_IDS
    EQUIPMENT_ARGS = {}
    DWELLING_ARGS = {}
    SAVE_COLS = []
    RESPONSE_MIN_S = 0         # response time (s) after a command
    RESPONSE_MAX_S = 0
    AHEAD_MIN = 0          # >0: the dispatcher gives the rule u["base_ahead"], the unit's baseline kW over the
                           # next AHEAD_MIN minutes (to choose and size units by what they will deliver)
    CTRL_MODEL_KW = None  # a number: baseline model - a dispatched unit's change is its learned controlled power
                          # (by steps since it responded, starting at this kW) minus its own known baseline;
                          # None: its expected kW x the load's delivery shape learned during the test
    STATE_MODEL = False  # True: state model - a unit's controlled power k steps ahead is learned from units in the
                         # same tank state (rule's state_key) and baseline on/off at that step, minus its own baseline
    EXPECTED_KW_PER_UNIT = 0.0  # assumed change per dispatched unit, used to size each batch
    P_RATED_KW = 0.0           # rated power per unit (kW), for CF_baseline; set by each load

    def equipment_args(self, home_path):
        return copy.deepcopy(self.EQUIPMENT_ARGS)

    def flatten_cycles(self, dev):
        pass

    def on_start(self, u, t):
        pass

    def expected_kw(self, u, t, base_p):
        return self.EXPECTED_KW_PER_UNIT

    def can_park(self, u, t):
        return True

    def park_kw(self, u, delta):
        """Drop in the fleet change if this active unit is parked now (None: never park it on overshoot)."""
        return max(delta, 0.0)

    def able_in_baseline(self, u, t, base_p):
        """CF_baseline (TFP): could this unit respond right now in the baseline? Default = the dispatch rule."""
        return self.can_start_fresh(u, t, base_p)

    def headroom_kw(self, u, t, base_p):
        """CF_baseline (TFP): kW this unit could change in the reserve direction. DEC: room to add load up to its
        rated power; INC: the load it is drawing (that can be shed)."""
        return max(0.0, self.P_RATED_KW - base_p) if SIGN == 1 else max(0.0, base_p)


class WaterHeater(Load):
    """ERWH, INC: SHED/CP/GE = lowered setpoint, held until the unit is released (it reheats only up to that setpoint)."""
    POWER = "Water Heating Electric Power (kW)"
    P_RATED_KW = ERWH_ELEMENT_KW
    SAVE_COLS = [POWER, "Hot Water Average Temperature (C)", "Hot Water Outlet Temperature (C)", "Temperature - Indoor (C)"]
    RESPONSE_MIN_S, RESPONSE_MAX_S = WH_RESPONSE_MIN, WH_RESPONSE_MAX
    EXPECTED_KW_PER_UNIT = ERWH_ELEMENT_KW
    AHEAD_MIN = 30  # a held unit saves only the heating its baseline would do: judge it over the next 30 min
    STATE_MODEL = True  # each held unit predicted from its own tank state (see state_key and run_dispatch)
    # 12-node electric resistance tank (home.xml gives the element power)
    EQUIPMENT_ARGS = {"Electric Resistance Water Heater": {"Initial Temperature (C)": f_to_c(WH_Tinit),
                                                           "water_nodes": 12,
                                                           "Max Tank Temperature (C)": WH_MAX_TANK_TEMP_C}}
    LEVELS = {"GE": (WH_Tcontrol_GEF, WH_Tcontrol_GEdeadbandF),
              "CP": (WH_Tcontrol_CPF, WH_Tcontrol_CPdeadbandF),
              "SHED": (WH_Tcontrol_SHEDF, WH_Tcontrol_deadbandF)}

    def __init__(self):
        setpoint_f, deadband_f = self.LEVELS[LEVEL]
        self.baseline_ctrl = self.setpoint_ctrl(WH_TbaselineF, WH_TdeadbandF)
        self.level_ctrl = self.setpoint_ctrl(clamp(setpoint_f, WH_MIN_F, WH_MAX_F), deadband_f)  # within Excel limits
        self.level_on_f = clamp(setpoint_f, WH_MIN_F, WH_MAX_F) - deadband_f  # the level's element turn-on temp
        self.level_deadband_f = deadband_f

    @staticmethod
    def setpoint_ctrl(setpoint_f, deadband_f):
        return {"Water Heating": {"Setpoint": f_to_c(setpoint_f), "Deadband": f_to_c_delta(deadband_f),
                                  "Load Fraction": 1}}

    def get_device(self, dwelling):
        return dwelling.get_equipment_by_end_use("Water Heating")

    MARGIN_BINS_F = (0, 3, 6, 10, 15)  # margin of the coldest thermostat above the level's turn-on temp (F)

    def state_key(self, u):
        """Tank state for the dispatcher's state model: margin bin of the coldest thermostat above the level's
        turn-on temperature, and whether an element is heating now."""
        margin_f = self.coldest_temp(u) * 9 / 5 + 32 - self.level_on_f
        # "heating" only if it will keep heating under the level: running and still below the level's setpoint
        heating = self.running(u) and margin_f < self.level_deadband_f
        return sum(margin_f >= b for b in self.MARGIN_BINS_F), heating

    def upper_temp(self, u):
        return u["dev"].model.states[u["dev"].t_upper_idx]

    def coldest_temp(self, u):
        """The colder of the two element thermostat temperatures (lower one averaged like OCHRE does)."""
        dev = u["dev"]
        lower = (dev.model.states[dev.t_lower_idx] + dev.model.states[dev.t_lower_idx - 1]) / 2
        return min(self.upper_temp(u), lower)

    def running(self, u):
        return u["dev"].electric_kw > ON_KW

    def control(self, u, state, t):
        return self.level_ctrl if state == "active" else self.baseline_ctrl

    def limit_reached(self, u, t):
        return None  # held: leaves only on overshoot or the release after the event

    @staticmethod
    def ahead_kw(u):
        """Average baseline power over the next AHEAD_MIN minutes: what holding the unit off removes."""
        ahead = u.get("base_ahead") or [0.0]
        return sum(ahead) / len(ahead)

    def expected_kw(self, u, t, base_p):
        return self.ahead_kw(u)

    def can_park(self, u, t):
        return False  # a parked unit reheats right away (negative change): held until the release

    def can_start_fresh(self, u, t, base_p):
        # Its baseline heats within the next AHEAD_MIN minutes (holding it off saves that heating).
        return any(p > ON_KW for p in u.get("base_ahead") or [base_p])

    def can_recycle(self, u, t, base_p):
        return True  # any parked unit can go back to the level

    def priority(self, u, t):
        return -self.ahead_kw(u)  # most baseline heating saved over the next AHEAD_MIN minutes first

    def overshoot_priority(self, u, t):
        return -self.coldest_temp(u)  # warmest first: it stays off under the baseline setpoint when released


class HeatPumpWaterHeater(Load):
    """HPWH, INC (same rules as HPWH_B2_gen_inc.py): SHED/CP/GE = lowered setpoint until the upper tank cools to the
    bottom of the level's deadband; then parked in RECOVERY (heat pump forced on, HP Duty Cycle), also when it is
    parked on overshoot. Parked units can shed again. No response delay."""
    POWER = WaterHeater.POWER
    P_RATED_KW = HPWH_COMP_KW
    SAVE_COLS = WaterHeater.SAVE_COLS
    EXPECTED_KW_PER_UNIT = HPWH_EXPECTED_KW
    CTRL_MODEL_KW = 0.0  # baseline model: a shed unit's change is its own known baseline minus its learned controlled
                         # power (0 kW to start: the heat pump stops), so units whose baseline ends soon count less
    DRIFT_CORRECTION = True  # the dispatcher corrects its prediction by its running one-step error
    # home.xml gives the tank, UEF and element; Excel the compressor power
    EQUIPMENT_ARGS = {"Water Heating": {"Initial Temperature (C)": f_to_c(HPWH_TinitF),
                                        "hp_only_mode": True,
                                        "Max Tank Temperature (C)": WH_MAX_TANK_TEMP_C,
                                        "HPWH Power (W)": HPWH_COMP_KW * 1000,
                                        "Upper Node": 3,
                                        "Lower Node": 10,
                                        "Upper Node Weight": 0.75,
                                        "ext_time_res": DT}}  # required for 'HP Duty Cycle' control

    def __init__(self):
        setpoint_f, deadband_f = WaterHeater.LEVELS[LEVEL]
        setpoint_f = clamp(setpoint_f, WH_MIN_F, WH_MAX_F)  # within Excel limits
        self.min_temp_c = f_to_c(setpoint_f - deadband_f)
        self.shed_set_c = f_to_c(setpoint_f)
        self.baseline_ctrl = WaterHeater.setpoint_ctrl(HPWH_TbaselineF, HPWH_TdeadbandF)
        self.shed_ctrl = WaterHeater.setpoint_ctrl(setpoint_f, deadband_f)
        self.recovery_ctrl = {"Water Heating": {"HP Duty Cycle": HPWH_DUTY_CYCLE_RECOVERY, "Load Fraction": 1}}

    def get_device(self, dwelling):
        return dwelling.get_equipment_by_end_use("Water Heating")

    def upper_temp(self, u):
        return u["dev"].model.states[u["dev"].t_upper_idx]

    def control(self, u, state, t):
        if state == "active":
            return self.shed_ctrl
        return self.recovery_ctrl if state == "parked" else self.baseline_ctrl

    def limit_reached(self, u, t):
        return "min_temp" if self.upper_temp(u) <= self.min_temp_c else None

    def control_temp(self, u):
        """OCHRE's HPWH thermostat temperature: 3/4 upper node + 1/4 lower node."""
        s = u["dev"].model.states
        return 0.75 * s[u["dev"].t_upper_idx] + 0.25 * s[u["dev"].t_lower_idx]

    def stops_on_shed(self, u):
        """The heat pump turns off under the lowered setpoint only if its thermostat is already at or above it;
        a colder tank keeps heating and would deliver nothing."""
        return self.control_temp(u) >= self.shed_set_c + 0.1 or self.upper_temp(u) >= self.shed_set_c + 1

    def can_start_fresh(self, u, t, base_p):
        return base_p > ON_KW and self.stops_on_shed(u)  # heating in its baseline now and stops when shed

    def can_recycle(self, u, t, base_p):
        return self.stops_on_shed(u)  # a unit in RECOVERY can shed again once it is warm enough to stop

    def priority(self, u, t):
        return -self.control_temp(u)  # warmest tank first

    def overshoot_priority(self, u, t):
        return self.upper_temp(u)  # coldest SHED units go to RECOVERY first

    def park_kw(self, u, delta):
        """Parking forces the heat pump on (RECOVERY): park only units saving power now; the drop is the full
        heat pump power, not just its saving."""
        return HPWH_COMP_KW - u["dev"].electric_kw if delta > ON_KW else None


class HVAC(Load):
    """INC: SHED/CP/GE = raised (AC) or lowered (heating) setpoint; the unit stays off until its thermostat turns
    it back on, then it follows the baseline setpoint."""
    COOLING = SEASON == "summer"
    POWER = "HVAC Cooling Electric Power (kW)" if COOLING else "HVAC Heating Electric Power (kW)"
    P_RATED_KW = 3.0 if COOLING else 5.0  # assumed (HVAC size differs by home), as in the C script
    SAVE_COLS = [POWER, "Temperature - Indoor (C)", "Temperature - Outdoor (C)"]
    RESPONSE_MIN_S, RESPONSE_MAX_S = HVAC_RESPONSE_MIN, HVAC_RESPONSE_MAX
    EXPECTED_KW_PER_UNIT = 2.5 if COOLING else 4.0
    AHEAD_MIN = 10  # held off, a unit saves only while its baseline would run: judge it over the next 10 min
    DRIFT_CORRECTION = True  # the dispatcher corrects its prediction by its running one-step error
    if COOLING:
        LEVELS = {"GE": (AC_Tcontrol_GEF, AC_Tcontrol_GEdeadbandF),
                  "CP": (AC_Tcontrol_CPF, AC_Tcontrol_CPdeadbandF),
                  "SHED": (AC_Tcontrol_SHEDF, AC_Tcontrol_deadbandF)}
        BASELINE = (AC_TbaselineF, AC_TdeadbandF)
        EQUIPMENT_ARGS = {}
        DWELLING_ARGS = {"Envelope": {"initial_temp_setpoint": f_to_c(AC_TinitF)}}
    else:
        LEVELS = {"GE": (HEAT_Tcontrol_GEF, HEAT_Tcontrol_GEdeadbandF),
                  "CP": (HEAT_Tcontrol_CPF, HEAT_Tcontrol_CPdeadbandF),
                  "SHED": (HEAT_Tcontrol_SHEDF, HEAT_Tcontrol_deadbandF)}
        BASELINE = (HEAT_TbaselineF, HEAT_TdeadbandF)
        # Backup disabled = lockout temperature far below any outdoor temperature, so OCHRE never turns it on.
        EQUIPMENT_ARGS = {} if BACKUP_HEAT else {"ASHP Heater": {"Backup Lockout Temperature (C)": -1000}}
        DWELLING_ARGS = {"Envelope": {"initial_temp_setpoint": f_to_c(HEAT_TinitF)}}

    def equipment_args(self, home_path):
        """The backup setting exists only for a heat pump (ASHP); homes with another heating system get none."""
        with open(os.path.join(home_path, "home.xml"), encoding="utf-8") as f:
            has_heat_pump = "<HeatPump>" in f.read()
        return copy.deepcopy(self.EQUIPMENT_ARGS) if has_heat_pump else {}

    def __init__(self):
        self.level_setpoint_f, self.level_deadband_f = self.LEVELS[LEVEL]
        self.off = self.level_setpoint_f is None  # summer GE: AC forced off for the whole event
        self.baseline_ctrl = self.setpoint_ctrl(*self.BASELINE)
        if self.off:
            self.level_ctrl = {"HVAC Cooling": {"Load Fraction": 0}, "HVAC Heating": {"Load Fraction": 0}}
        else:
            self.level_setpoint_f = clamp(self.level_setpoint_f, HVAC_MIN_INDOOR_F, HVAC_MAX_INDOOR_F)  # Excel limits
            self.level_ctrl = self.setpoint_ctrl(self.level_setpoint_f, self.level_deadband_f)

    def setpoint_ctrl(self, setpoint_f, deadband_f):
        """Thermostat command sent every step; the other HVAC mode is kept off so it never fights this test."""
        on, off = ("HVAC Cooling", "HVAC Heating") if self.COOLING else ("HVAC Heating", "HVAC Cooling")
        return {on: {"Setpoint": f_to_c(setpoint_f), "Deadband": f_to_c_delta(deadband_f)},
                off: {"Load Fraction": 0}}

    def get_device(self, dwelling):
        return dwelling.get_equipment_by_end_use("HVAC Cooling" if self.COOLING else "HVAC Heating")

    def indoor_temp(self, u):
        return u["dwelling"].envelope.indoor_zone.temperature

    def running(self, u):
        return u["dev"].electric_kw > ON_KW

    def will_turn_off(self, u):
        """Cool enough to stop cooling (AC) or warm enough to stop heating at the level's setpoint."""
        if self.off:
            return True  # a running unit always stops when the AC is forced off
        band = u['dev'].deadband_offset * f_to_c_delta(self.level_deadband_f)
        if self.COOLING:
            return self.indoor_temp(u) < f_to_c(self.level_setpoint_f) - band
        return self.indoor_temp(u) > f_to_c(self.level_setpoint_f) + band

    def control(self, u, state, t):
        return self.level_ctrl if state == "active" else self.baseline_ctrl  # parked = back on the baseline setpoint

    def limit_reached(self, u, t):
        return "resumed" if self.running(u) else None

    def can_start_fresh(self, u, t, base_p):
        return base_p > ON_KW and self.will_turn_off(u)

    def can_recycle(self, u, t, base_p):
        return self.running(u) and self.will_turn_off(u)

    def priority(self, u, t):
        """Longest baseline run over the next AHEAD_MIN first (it saves longest), then coolest (AC) / warmest (heat)."""
        ahead = u.get("base_ahead") or [0.0]
        on = sum(p > ON_KW for p in ahead) / len(ahead)
        return -on, (self.indoor_temp(u) if self.COOLING else -self.indoor_temp(u))

    def park_kw(self, u, delta):
        """Parked = back on the baseline setpoint: park only units saving power now (an off unit whose baseline is
        off too would just turn on to catch up)."""
        return delta if delta > ON_KW else None

    def overshoot_priority(self, u, t):
        return -self.indoor_temp(u) if self.COOLING else self.indoor_temp(u)  # warmest (AC) / coldest (heat) first


class Dryer(Load):
    """INC: a running dryer is shed to the level's power (its cycle is extended by the shed time, up to
    DRYER_MAX_SHED_MIN per cycle); a cycle due to start is deferred until the dryer is released."""
    POWER = "Clothes Dryer Electric Power (kW)"
    P_RATED_KW = DRYER_RATED_KW
    SAVE_COLS = [POWER]
    EQUIPMENT_ARGS = {"Clothes Dryer": {"Max Electric Power (W)": DRYER_RATED_KW * 1000}}
    SHED_KW = DRYER_SHED_FRACTION[LEVEL] * DRYER_RATED_KW  # SHED 2.0, CP 1.0, GE 0.4 kW
    SHED_CTRL = {"Clothes Dryer": {"P Setpoint": SHED_KW}}
    BASELINE_CTRL = {}  # baseline = the dryer cycles from the home's schedule
    EXPECTED_KW_PER_UNIT = DRYER_AVG_KW - SHED_KW  # typical change per unit (1.2 kW at the default SHED level); sizes the band only

    def has_load(self, home_path):
        """Homes with an electric dryer in home.xml (A1 converts gas and propane dryers when the dryer is ON; homes
        without a dryer have none)."""
        with open(os.path.join(home_path, "home.xml"), encoding="utf-8") as f:
            m = re.search(r"<ClothesDryer>.*?<FuelType>([^<]*)</FuelType>", f.read(), re.S)
        return m is not None and m.group(1) == "electricity"

    def get_device(self, dwelling):
        return dwelling.equipment.get("Clothes Dryer")

    def flatten_cycles(self, dev):
        """Every cycle runs at DRYER_AVG_KW with the same energy as the schedule.
        OCHRE would otherwise average the partly-on first and last 15-min steps over the whole cycle (~2.9 kW)."""
        ev = dev.all_events
        hours = (ev["end_time"] - ev["start_time"]).dt.total_seconds() / 3600
        minutes = (ev["power"] * hours / DRYER_AVG_KW * 60 / T_RES).round().clip(lower=1) * T_RES
        ev["end_time"] = ev["start_time"] + pd.to_timedelta(minutes, unit="min")
        ev["power"] = DRYER_AVG_KW
        if "duration" in ev:
            ev["duration"] = ev["end_time"] - ev["start_time"]
        if "energy" in ev:
            ev["energy"] = DRYER_AVG_KW * minutes / 60
        dev.event_start = ev.loc[dev.event_index, "start_time"]
        dev.event_end = ev.loc[dev.event_index, "end_time"]
        if dev.in_event:
            dev.p_setpoint = DRYER_AVG_KW

    def running(self, u):
        return u["dev"].in_event

    def cycle_due(self, u, t):
        """The home's next cycle should be running now but hasn't started (a deferral candidate)."""
        dev = u["dev"]
        return not dev.in_event and dev.event_start <= pd.Timestamp(t) < dev.event_end

    def cycle_info(self, u):
        """Per-cycle counters, reset when the home moves on to its next cycle."""
        info = u["info"]
        if info.get("cycle") != u["dev"].event_index:
            info.update(cycle=u["dev"].event_index, shed_total=0, last_shed_t=None)
        return info

    def minutes_left(self, u, t):
        """Minutes left in the current cycle (0 when idle)."""
        if not self.running(u):
            return 0.0
        return (u["dev"].event_end - pd.Timestamp(t)).total_seconds() / 60

    def expected_kw(self, u, t, base_p):
        """Expected reduction if dispatched now: deferring removes the whole baseline power, shedding down to SHED_KW."""
        return max(0.0, base_p if not self.running(u) else base_p - self.SHED_KW)

    def on_start(self, u, t):
        u["info"]["mode"] = "shed" if self.running(u) else "defer"
        u["info"]["active_since"] = pd.Timestamp(t)
        self.cycle_info(u)

    @staticmethod
    def push_cycle(dev, start_by, end_by):
        """Moves the current cycle's start/end later; if it now runs into the home's next cycle, that cycle moves too."""
        dev.event_start += start_by
        dev.event_end += end_by
        dev.all_events.loc[dev.event_index, "start_time"] = dev.event_start
        dev.all_events.loc[dev.event_index, "end_time"] = dev.event_end
        nxt = dev.event_index + 1
        if nxt < len(dev.all_events):
            overlap = dev.event_end - dev.all_events.loc[nxt, "start_time"]
            if overlap > pd.Timedelta(0):
                dev.all_events.loc[nxt:, ["start_time", "end_time"]] += overlap

    def control(self, u, state, t):
        """DEFER: the due cycle waits one more step. SHED: reduced power, cycle end one step later.
        After a shed: the cycle's own power again."""
        dev, info, t = u["dev"], u["info"], pd.Timestamp(t)
        if state == "active":
            if info["mode"] == "defer" and not self.running(u):
                wait = t + DT - dev.event_start  # the cycle now starts next step at the earliest
                if wait > pd.Timedelta(0):
                    self.push_cycle(dev, wait, wait)
                return self.BASELINE_CTRL
            if info["mode"] == "shed" and self.running(u):
                ci = self.cycle_info(u)
                ci["shed_total"] += T_RES
                ci["last_shed_t"] = t
                info["restore"] = True
                self.push_cycle(dev, pd.Timedelta(0), DT)
                return self.SHED_CTRL
        if info.pop("restore", False) and self.running(u):
            return {"Clothes Dryer": {"P Setpoint": dev.all_events.loc[dev.event_index, "power"]}}
        return self.BASELINE_CTRL

    def limit_reached(self, u, t):
        if u["info"]["mode"] == "defer":
            return "started" if self.running(u) else None  # a deferred cycle waits until it is released
        if not self.running(u):
            return "cycle_end"
        return "max_shed" if self.cycle_info(u)["shed_total"] >= DRYER_MAX_SHED_MIN else None

    def can_shed(self, u, t):
        return self.running(u) and self.cycle_info(u)["shed_total"] < DRYER_MAX_SHED_MIN

    def can_start_fresh(self, u, t, base_p):
        return base_p > ON_KW and (self.cycle_due(u, t) or self.can_shed(u, t))

    def can_recycle(self, u, t, base_p):
        """A parked dryer can be used again: its next cycle is due (defer), or it has rested and has shed time left."""
        if base_p <= ON_KW:
            return False
        if self.cycle_due(u, t):
            return True
        last = self.cycle_info(u)["last_shed_t"]
        rested = last is None or pd.Timestamp(t) - last >= pd.Timedelta(minutes=DRYER_REST_MIN)
        return self.can_shed(u, t) and rested

    def can_park(self, u, t):
        return pd.Timestamp(t) - u["info"]["active_since"] >= pd.Timedelta(minutes=DRYER_MIN_ACTIVE_BEFORE_PARK_MIN)

    def priority(self, u, t):
        return (0 if self.cycle_due(u, t) else 1, -self.minutes_left(u, t))  # deferrals first, then longest cycle left

    def overshoot_priority(self, u, t):
        return u["info"]["active_since"]  # longest-active units are parked first


class EV(Load):
    """INC: the baseline charges at full power; SHED/CP/GE = charging limited to a share of the charger power until
    the EV must go back to full power to be charged by departure, or it leaves."""
    POWER = "EV Electric Power (kW)"
    P_RATED_KW = DEFAULT_CHARGER_POWER_KW
    SAVE_COLS = [POWER, "EV SOC (-)", "EV Parked", "EV Unmet Load (kWh)"]
    EXPECTED_KW_PER_UNIT = 5.75
    EQUIPMENT_ARGS = {"Electric Vehicle": {"vehicle_type": "BEV", "charging_level": "Level 2",
                                           "capacity": DEFAULT_CAPACITY_KWH, "max_power": DEFAULT_CHARGER_POWER_KW}}
    LEVELS = {"SHED": EV_SHED_PCT, "CP": EV_CP_PCT, "GE": EV_GE_PCT}
    LEVEL_KW = LEVELS[LEVEL] * DEFAULT_CHARGER_POWER_KW
    BASELINE_CTRL = {"EV": {"P Setpoint": DEFAULT_CHARGER_POWER_KW}}
    LEVEL_CTRL = {"EV": {"P Setpoint": LEVEL_KW}}

    def get_device(self, dwelling):
        return dwelling.get_equipment_by_end_use("EV")

    def plugged_in(self, u):
        return u["dev"].in_event

    def slack_hr(self, u, t):
        """Hours left before departure minus hours still needed (at full power) to reach the SOC OCHRE expects."""
        ev = u["dev"]
        target_soc = ev.all_events.loc[ev.event_index, "end_soc"]
        needed = max(0.0, target_soc - ev.soc) * ev.capacity / (DEFAULT_CHARGER_POWER_KW * 0.9)
        left = (ev.event_end - pd.Timestamp(t)).total_seconds() / 3600
        return left - needed

    def control(self, u, state, t):
        return self.LEVEL_CTRL if state == "active" else self.BASELINE_CTRL  # parked = full power again

    def limit_reached(self, u, t):
        if not self.plugged_in(u):
            return "departed"
        return "deadline" if self.slack_hr(u, t) <= EV_DEADLINE_MARGIN_HR else None

    def can_start_fresh(self, u, t, base_p):
        return base_p > self.LEVEL_KW + ON_KW and self.slack_hr(u, t) > 2 * EV_DEADLINE_MARGIN_HR

    def can_recycle(self, u, t, base_p):
        return False  # a resumed EV keeps charging until it leaves

    def priority(self, u, t):
        return -self.slack_hr(u, t)  # most flexible first

    def overshoot_priority(self, u, t):
        return self.slack_hr(u, t)  # least flexible units resume first


class Battery(Load):
    """INC: SHED/CP/GE = discharge at the level's power until soc_min."""
    POWER = "Battery Electric Power (kW)"
    P_RATED_KW = BATTERY_PARAMS['capacity']
    SAVE_COLS = [POWER, "Battery SOC (-)", "Battery Energy to Discharge (kWh)"]
    # "constant" makes OCHRE use the two efficiencies above; degradation is off for a 2-day test.
    EQUIPMENT_ARGS = {"Battery": {**BATTERY_PARAMS, "efficiency_type": "constant", "enable_degradation": False}}
    DWELLING_ARGS = {"save_results": False}
    LEVELS = {"SHED": P_Battery_SHED_KW, "CP": P_Battery_CP_KW, "GE": P_Battery_GE_KW}
    EXPECTED_KW_PER_UNIT = abs(LEVELS[LEVEL])  # SHED 1.25, CP 2.5, GE 5.0 kW
    BASELINE_CTRL = {"Battery": {"P Setpoint": P_Battery_IDLE_KW}}  # no PV, so the battery stays idle in the baseline
    LEVEL_CTRL = {"Battery": {"P Setpoint": LEVELS[LEVEL]}}
    SOC_MIN = BATTERY_PARAMS["soc_min"]

    def equipment_args(self, home_path):
        """Each home's own starting SOC, seeded by its ID so the baseline and controlled runs match."""
        args = copy.deepcopy(self.EQUIPMENT_ARGS)
        args["Battery"]["soc_init"] = random.Random(os.path.basename(home_path)).uniform(*BATTERY_SOC_INIT_RANGE)
        return args

    def get_device(self, dwelling):
        return dwelling.get_equipment_by_end_use("Battery")

    def soc(self, u):
        return u["dev"].soc

    def control(self, u, state, t):
        return self.LEVEL_CTRL if state == "active" else self.BASELINE_CTRL

    def limit_reached(self, u, t):
        return "empty" if self.soc(u) <= self.SOC_MIN + 0.005 else None

    def can_start_fresh(self, u, t, base_p):
        return self.soc(u) > self.SOC_MIN + BATTERY_SOC_MARGIN

    def can_recycle(self, u, t, base_p):
        return self.soc(u) > self.SOC_MIN + BATTERY_SOC_MARGIN

    def headroom_kw(self, u, t, base_p):
        """CF_baseline (INC): a battery can go from its baseline power (idle, 0 kW, no PV) down to full discharge, so
        its headroom is its rated power plus any baseline charging (the default, baseline power, would be 0)."""
        return self.P_RATED_KW + max(0.0, base_p)

    def priority(self, u, t):
        return -self.soc(u)  # fullest first

    def overshoot_priority(self, u, t):
        return self.soc(u)  # emptiest units stop first


LOADS = {"WH": HeatPumpWaterHeater if WH_TYPE == "HPWH" else WaterHeater, "HVAC": HVAC, "Dryer": Dryer, "EV": EV, "Battery": Battery}
RULES = {d: LOADS[d]() for d, on in DEVICES.items() if on == "ON"}
RANK = {d: i for i, d in enumerate(RULES)}  # dispatch order

# Target band: floor = TARGET_KW, ceiling = TARGET_KW + BAND_KW, units dispatched up to AIM_KW.
BAND_KW = max(BAND_PCT * TARGET_KW, BAND_MIN_UNITS * max(r.EXPECTED_KW_PER_UNIT for r in RULES.values()))
CEILING_KW = TARGET_KW + BAND_KW
AIM_KW = TARGET_KW + BAND_KW / 2

# Equipment and dwelling settings of every load, merged into one dwelling.
DWELLING_ARGS = {}
for rules in RULES.values():
    for key, val in rules.DWELLING_ARGS.items():
        if isinstance(val, dict):
            DWELLING_ARGS.setdefault(key, {}).update(copy.deepcopy(val))
        else:
            DWELLING_ARGS[key] = val  # e.g. the battery's "save_results": False

SAVE_COLS = ["Time", "Total Electric Power (kW)"]
for rules in RULES.values():
    SAVE_COLS += [c for c in rules.SAVE_COLS if c not in SAVE_COLS]

# OCHRE seeds the global random generator while building a Dwelling, so only one is built at a time.
_dwelling_lock = threading.Lock()

#########################################
# HELPERS
#########################################

def progress(total, what):
    """Progress line for the Excel Monitor window ("DEC baseline simulation: 42%|...| 209/498 [Elapsed | ETR]").
    The Monitor reads these lines to move its bars and estimate the time remaining."""
    return tqdm(total=total, desc=f"{DIRECTION.upper()} {what}", file=sys.__stderr__, mininterval=1.0, ascii=True,
                bar_format="{desc}: {percentage:3.0f}%|{bar}| {n_fmt}/{total_fmt} "
                           "[Elapsed: {elapsed} | ETR: {remaining}]")


def find_homes(base_dir):
    """Every folder that has a home.xml and an in.schedules.csv."""
    homes = []
    for item in sorted(os.listdir(base_dir)):
        path = os.path.join(base_dir, item)
        if os.path.isfile(os.path.join(path, XML_NAME)) and os.path.isfile(os.path.join(path, SCHEDULE_NAME)):
            homes.append(path)
    return homes


def filter_schedules(home_path):
    """Writes a temporary copy of the schedule file with only the columns OCHRE understands (outside the input folder)."""
    df = pd.read_csv(os.path.join(home_path, SCHEDULE_NAME))
    df = df[[c for c in df.columns if c in ALL_SCHEDULE_NAMES]]
    tmp_dir = os.path.join(tempfile.gettempdir(), "flc_schedules")
    os.makedirs(tmp_dir, exist_ok=True)
    out_file = os.path.join(tmp_dir, f"{os.path.basename(home_path)}_{os.getpid()}_{threading.get_ident()}.csv")
    df.to_csv(out_file, index=False)
    return out_file


def home_equipment_args(home_path):
    """Every load's equipment settings for this home (e.g. the battery's own starting SOC)."""
    args = {}
    for rules in RULES.values():
        args.update(rules.equipment_args(home_path))
    return args


def make_home(home_path, name):
    """Builds one dwelling with every load, and one unit per load the home has."""
    sched_file = filter_schedules(home_path)  # temporary, removed once the dwelling is built
    args = {
        "start_time": START,
        "time_res": DT,
        "duration": dt.timedelta(days=DURATION_DAYS),
        "hpxml_file": os.path.join(home_path, XML_NAME),
        "hpxml_schedule_file": sched_file,
        "weather_file": WEATHER_FILE,
        "verbosity": 7,
        "save_results": False,  # OCHRE keeps its results in memory; nothing is written to the home folder
        "seed": home_path,
        **copy.deepcopy(DWELLING_ARGS),
        "Equipment": home_equipment_args(home_path),
    }
    try:
        with _dwelling_lock:
            dwelling = Dwelling(name=name, **args)
    finally:
        os.remove(sched_file)  # OCHRE has read it; nothing stays behind

    home = os.path.basename(home_path)
    home_id = home.split("-")[0]
    units = {}
    for device, rules in RULES.items():
        if not rules.has_load(home_path):
            continue  # e.g. a home without an electric dryer
        dev = rules.get_device(dwelling)
        if dev is not None:
            rules.flatten_cycles(dev)  # dryer: every cycle at its flat average power, as in the single-load test
            units[device] = {"name": f"{home}|{device}", "home": home, "device": device, "rules": rules,
                             "dwelling": dwelling, "dev": dev, "info": {}}
    if not units:
        raise ValueError("no flexible load in this home")
    return {"name": home, "path": home_path, "dwelling": dwelling, "units": units,
            "sim_times": list(dwelling.sim_times)}


def home_control(home, states, t):
    """One control signal for the dwelling: each unit's command for its state, merged."""
    signal = {}
    for device, u in home["units"].items():
        for key, val in u["rules"].control(u, states.get(u["name"], "idle"), t).items():
            signal.setdefault(key, {}).update(val)
    return signal


def drop_first_day(df):
    if 'Time' not in df.columns:
        df = df.reset_index().rename(columns={'index': 'Time'})
    df['Time'] = pd.to_datetime(df['Time'])
    return df[df['Time'] >= START + pd.Timedelta(days=1)].copy()


def results_file(home_path, case):
    """Per-home baseline copy, kept outside the input folders."""
    return os.path.join(WORKING_DIR, "Baseline_cache", PIPELINE, f"{os.path.basename(home_path)}_{case}.csv")

#########################################
# BASELINE RUN (every home, full simulation)
#########################################

def run_baseline(home_path):
    """Baseline run of one home. Also records, at every event step, which units could respond (each load's
    able_in_baseline rule) and how many kW (headroom_kw), for CF_baseline (TFP): saved to
    <test>_baseline_availability.csv. A rule that raises an error counts the unit as not able and is counted, so a
    bug shows up in the console instead of only as a low CF_baseline."""
    home = make_home(home_path, f"{PIPELINE} Baseline")
    availability, failures = [], 0
    for t in home["sim_times"]:
        home["dwelling"].update(control_signal=home_control(home, {}, t))
        if dispatch_t <= t < event_end:
            for d, u in home["units"].items():
                p = u["dev"].electric_kw
                try:
                    able = bool(u["rules"].able_in_baseline(u, t, p))
                    room = float(u["rules"].headroom_kw(u, t, p)) if able else 0.0
                except Exception:
                    able, room, failures = False, 0.0, failures + 1
                availability.append({"Time": t, "Home": home["name"], "Device": d, "Able": able,
                                     "Power_kW": p, "Headroom_kW": room})
    df, _, _ = home["dwelling"].finalize()
    if 'Time' in df.columns:
        df = df.set_index('Time')
    df.index = pd.to_datetime(df.index)
    return df, availability, failures


def scale_target_mw(units_per_load):
    """Converts the Excel target (MW, whole population) to the simulated fleet (kW) with the units of the tested load,
    and resets the band around it. Single-load tests only (the Excel calculator tests one load at a time)."""
    global TARGET_KW, BAND_KW, CEILING_KW, AIM_KW
    if TARGET_MW is None:
        return
    if len(units_per_load) != 1:
        raise ValueError("OCHRE_TARGET_MW needs a single-load test; use OCHRE_TARGET_KW for multi-load tests.")
    (device, units), = units_per_load.items()
    alpha = float(os.environ.get(f"OCHRE_ADOPTION_{device.upper()}") or ADOPTION)
    scale = alpha * POPULATION * PARTICIPATION_RATE * REACHABLE_RATE * SHIFT_CONFORMANCE
    TARGET_KW = TARGET_MW * 1000 * units / scale
    BAND_KW = max(BAND_PCT * TARGET_KW, BAND_MIN_UNITS * max(r.EXPECTED_KW_PER_UNIT for r in RULES.values()))
    CEILING_KW = TARGET_KW + BAND_KW
    AIM_KW = TARGET_KW + BAND_KW / 2
    print(f"Target {TARGET_MW:g} MW for {alpha * POPULATION:,.0f} units -> {TARGET_KW:.3f} kW for the {units} "
          f"simulated {device} units (held between {TARGET_KW:.3f} and {CEILING_KW:.3f} kW)")

#########################################
# CONTROLLED RUN, PART 1: baseline control up to the event start
#########################################

def run_until_dispatch(home_path):
    home = make_home(home_path, f"{PIPELINE} Controlled")
    for i, t in enumerate(home["sim_times"]):
        home["dwelling"].update(control_signal=home_control(home, {}, t))
        if t >= dispatch_t:
            break
    home["resume_idx"] = i + 1
    return home

#########################################
# CONTROLLED RUN, PART 2: dispatch loop (all homes step together)
#########################################

def pick(ordered, kw_needed, cap, kw_of):
    """The first units of an ordered list whose expected kW (kw_of) adds up to kw_needed (none if kw_needed <= 0, at most cap)."""
    chosen, kw = [], 0.0
    for n in ordered:
        if len(chosen) >= cap or kw >= kw_needed:
            break
        chosen.append(n)
        kw += kw_of(n)
    return chosen


def run_dispatch(homes, base_kw):
    """Each step: check unit limits, pick units to dispatch or release, then step every home once.

    Predictive dispatch: each step the fleet change is predicted PREDICT_MIN ahead from what every dispatched unit
    is expected to deliver, and candidates are added where they fill the gap to the goal (the ramp line, then
    AIM_KW) right after they respond, without pushing the prediction above the band later on. A unit's expected
    delivery is
      - baseline-model loads (CTRL_MODEL_KW set): its controlled power, learned during the test by steps since it
        responded (from every dispatched unit of the load still out), minus its own known baseline at that step;
      - other loads: its expected kW at dispatch x the load's delivery shape by steps since it responded, learned
        during the test from every dispatched unit of that load (it starts flat at 1: the rule's own kW)."""
    units = {u["name"]: u for h in homes for u in h["units"].values()}
    names = sorted(units)
    sim_times = homes[0]["sim_times"]
    resume_idx = homes[0]["resume_idx"]
    event_end_idx = next((i for i, t in enumerate(sim_times) if t >= event_end), len(sim_times))
    H = max(1, round(PREDICT_MIN / T_RES))          # prediction horizon (steps)
    A_MAX = max(1, round(PROFILE_MAX_MIN / T_RES))  # longest age kept in the delivery shape (steps)

    def rules(n):
        return units[n]["rules"]

    def device(n):
        return units[n]["device"]

    def raw_kw(n, t):
        """Expected change if this unit is dispatched now (the load's own rule)."""
        return rules(n).expected_kw(units[n], t, base_kw[n].get(t, 0.0))

    def baseline_on_soon(n, i):
        """True if the unit's baseline turns on within its load's BASELINE_LOOKAHEAD_MIN (water heaters, DEC): it
        would heat anyway, so dispatching it adds nothing over the baseline."""
        look = round(getattr(rules(n), "BASELINE_LOOKAHEAD_MIN", 0) / T_RES)
        return look > 0 and any(base_kw[n].get(sim_times[j], 0.0) > ON_KW
                                for j in range(i, min(i + look + 1, len(sim_times))))

    state = {n: "idle" for n in names}  # "idle" (baseline), "active" (reserve state), or "parked"
    ever_dispatched = {n: False for n in names}
    admission_order = {}
    last_dispatch_idx = {}
    release_idx = {}
    release_scheduled = False
    active_start = {}  # start time of each unit's current active episode
    exp_kw = {}        # rule's expected change of each unit, set when it is dispatched
    respond_idx = {}   # step from which a dispatched unit follows its new command (response time)
    wait_state = {}    # state whose command the unit keeps until then
    unit_delta = {}    # measured change of each dispatched unit after the last step
    episodes = []
    log_rows = []
    # Delivery shape of each load: sum of measured change / sum of expected kW, by steps since the unit responded.
    shape_num = {d: [0.0] * A_MAX for d in RULES}
    shape_den = {d: [0.0] * A_MAX for d in RULES}
    oldest_age = {d: -1 for d in RULES}
    ctrl_num = {d: [0.0] * A_MAX for d in RULES}  # baseline-model loads: sum of controlled kW, by steps since response
    ctrl_den = {d: [0] * A_MAX for d in RULES}     # and the number of unit-steps behind it
    st_num, st_den = {}, {}  # state-model loads: controlled kW / count by (load, state, steps ahead, baseline on)
    feats = {n: units[n]["rules"].state_key(units[n]) for n in names if units[n]["rules"].STATE_MODEL}
    hist = {}                # state-model units out now: their recent (step, state) records
    prior_kw = {d: PROFILE_PRIOR_UNITS * max(RULES[d].EXPECTED_KW_PER_UNIT, 0.1) for d in RULES}
    change_prev = 0.0
    # loads with DRIFT_CORRECTION: the fleet prediction is shifted by the running per-step error of past one-step
    # predictions, times the steps ahead
    # (fades the learned shape has not seen yet)
    drift = any(getattr(r, "DRIFT_CORRECTION", False) for r in RULES.values())
    bias = 0.0
    bar = progress(len(sim_times) - resume_idx, "controlled simulation")

    def response_steps(n, i):
        """Random response time between the load's RESPONSE_MIN_S and RESPONSE_MAX_S, rounded up to whole steps."""
        lo, hi = rules(n).RESPONSE_MIN_S, rules(n).RESPONSE_MAX_S
        if hi <= 0:
            return 0
        return math.ceil(random.Random(f"{n}-{i}").uniform(lo, hi) / (60 * T_RES))

    def start(n, i):
        if not ever_dispatched[n]:
            ever_dispatched[n] = True
            admission_order[n] = len(admission_order)
        wait_state[n] = state[n]
        respond_idx[n] = i + response_steps(n, i)
        state[n] = "active"
        last_dispatch_idx[n] = i
        active_start[n] = sim_times[i]
        exp_kw[n] = raw_kw(n, sim_times[i])
        rules(n).on_start(units[n], sim_times[i])
        if n in feats:
            hist[n] = [(i - 1, (feats[n], False))]  # its state before dispatch, under the baseline

    def end(n, new_state, t, reason):
        state[n] = new_state
        episodes.append({"Home": units[n]["home"], "Device": device(n), "Command_Time": active_start.pop(n),
                         "End_Time": t, "End_Reason": reason})

    def goal(j):
        """Change wanted at step j: the ramp line from 0 at dispatch to the target at RAMP_MIN, then AIM_KW."""
        elapsed = (sim_times[j] - dispatch_t).total_seconds() / 60
        return TARGET_KW * elapsed / RAMP_MIN if elapsed < RAMP_MIN else AIM_KW

    for i in range(resume_idx, len(sim_times)):
        t = sim_times[i]
        in_event = t < event_end

        # 1) Active units that reached their limit are parked (during the event) or go idle (after).
        #    A unit is checked only after it has run at least one step on its new command.
        for n in names:
            if state[n] == "active" and i > respond_idx[n]:
                reason = rules(n).limit_reached(units[n], t)
                if reason:
                    end(n, "parked" if in_event else "idle", t, reason)

        # 2) At the event end, schedule every unit still out (active or parked) to go back to idle in groups.
        if not release_scheduled and i >= event_end_idx:
            still_out = sorted([n for n in names if state[n] in ("active", "parked")], key=lambda n: admission_order[n])
            for k, n in enumerate(still_out):
                delay_min = (k // RELEASE_GROUP_SIZE) * RELEASE_GROUP_SPACING_MIN
                release_idx[n] = event_end_idx + round(delay_min / T_RES)
            release_scheduled = True

        # 3) Candidates: never-dispatched units that qualify right now, plus parked units that can be reused,
        #    ordered by load (DEVICES order) and then by each load's own priority.
        for n in names:
            look = round(rules(n).AHEAD_MIN / T_RES)
            if look > 0:
                units[n]["base_ahead"] = [base_kw[n].get(sim_times[j], 0.0)
                                          for j in range(i, min(i + look, len(sim_times)))]
        fresh = [n for n in names if not ever_dispatched[n] and rules(n).can_start_fresh(units[n], t, base_kw[n].get(t, 0.0))
                 and not baseline_on_soon(n, i)]
        recycled = [n for n in names if state[n] == "parked" and rules(n).can_recycle(units[n], t, base_kw[n].get(t, 0.0))
                    and not baseline_on_soon(n, i)]
        candidates = sorted(fresh + recycled, key=lambda n: (RANK[device(n)], rules(n).priority(units[n], t)))
        active = [n for n in names if state[n] == "active"]

        # 4) Predict and dispatch. Delivery shape of each load this step (learned, shrunk toward 1 when data is thin;
        #    ages beyond the oldest seen keep the oldest value) and the steps after a response its peak takes.
        shp, near = {}, {}
        for d in RULES:
            w = prior_kw[d]
            s = [min(2.0, max(-1.0, (shape_num[d][a] + w) / (shape_den[d][a] + w))) for a in range(A_MAX)]
            shp[d] = (s, oldest_age[d])
            seen = s[:oldest_age[d] + 1] or [1.0]
            near[d] = 1 + min(5, next((a for a, v in enumerate(seen) if v >= 0.9 * max(seen)), 0))  # steps to its peak
        ctl = {}
        for d in RULES:
            if RULES[d].CTRL_MODEL_KW is None:
                continue
            c = [max(0.0, (ctrl_num[d][a] + CTRL_PRIOR_UNITS * RULES[d].CTRL_MODEL_KW)
                      / (ctrl_den[d][a] + CTRL_PRIOR_UNITS)) for a in range(A_MAX)]
            seen = [a for a in range(A_MAX) if ctrl_den[d][a] > 0]
            if seen:  # ages not measured yet keep the last measured value
                c = c[:seen[-1] + 1] + [c[seen[-1]]] * (A_MAX - seen[-1] - 1)
            ctl[d] = c

        def state_ctrl(n, k, bon):
            """State model: learned controlled kW of unit n k steps after its last observed state, with its
            baseline on (bon) or off then; starts at the element kW for a heating unit's next 2 steps, else 0."""
            d = device(n)
            held = state[n] == "active" and i - 1 >= respond_idx.get(n, i)  # last state observed under the level
            key = (d, (feats[n], held), min(k, H), bon)
            prior = RULES[d].EXPECTED_KW_PER_UNIT if feats[n][1] and k <= 2 else 0.0
            return (st_num.get(key, 0.0) + CTRL_PRIOR_UNITS * prior) / (st_den.get(key, 0) + CTRL_PRIOR_UNITS)

        def expect(n, j, r_idx, e):
            """Expected change of unit n at step j if it responds at r_idx with expected kW e."""
            if j < r_idx or j >= len(sim_times):
                return 0.0
            d = device(n)
            if d in ctl:
                return SIGN * (ctl[d][min(j - r_idx, A_MAX - 1)] - base_kw[n].get(sim_times[j], 0.0))
            if rules(n).STATE_MODEL:
                b = base_kw[n].get(sim_times[j], 0.0)
                return SIGN * (state_ctrl(n, j - (i - 1), b > ON_KW) - b)
            s, oldest = shp[d]
            a = j - r_idx
            a = min(a, oldest) if oldest >= 0 else 0
            return e * (s[min(a, A_MAX - 1)] if oldest >= 0 else 1.0)

        pred_now = None
        if in_event and candidates:
            js = [j for j in range(i, min(i + H, len(sim_times))) if sim_times[j] < event_end]
            # drift loads: bias is the per-step error, so it adds up over the steps ahead
            pred = {j: change_prev + (max(-BAND_KW, min(BAND_KW, bias * (j - i + 1))) if drift else 0.0)
                    for j in js}
            for n in names:
                model = rules(n).CTRL_MODEL_KW is not None or rules(n).STATE_MODEL
                if not ever_dispatched[n] or (model and state[n] == "idle"):
                    continue
                # state model: from the unit's measured change now; others: from their own prediction for now
                f0 = unit_delta.get(n, 0.0) if rules(n).STATE_MODEL else expect(n, i - 1, respond_idx[n], exp_kw[n])
                for j in js:
                    pred[j] += expect(n, j, respond_idx[n], exp_kw[n]) - f0
            gap = {j: goal(j) - pred[j] for j in js}
            room = {j: goal(j) + BAND_KW / 2 - pred[j] for j in js}
            for n in candidates:
                if all(g <= 0 for g in gap.values()):
                    break
                r_idx = i + response_steps(n, i)
                e = raw_kw(n, t)
                c = {j: expect(n, j, r_idx, e) for j in js}
                # state-model loads: credit only the step it first responds (the nearest one this step can still
                # set); later holes are filled by later steps, which see more of what held units really do
                last_near = r_idx if rules(n).STATE_MODEL else r_idx + near[device(n)]
                benefit = sum(min(c[j], max(gap[j], 0.0)) for j in js if j <= last_near and c[j] > 0)
                if benefit <= 0:
                    continue
                # state-model loads: while ramping, no band above the ramp line (whole elements would run ahead of it)
                tight = {j: BAND_KW / 2 if rules(n).STATE_MODEL and goal(j) < TARGET_KW else 0.0 for j in js}
                harm = sum(max(0.0, c[j] - max(room[j] - tight[j], 0.0)) for j in js if c[j] > 0)
                if harm > benefit or (rules(n).STATE_MODEL and harm >= benefit):
                    continue
                start(n, i)
                for j in js:
                    gap[j] -= c[j]
                    room[j] -= c[j]
            if drift and i in gap:
                pred_now = goal(i) - gap[i]  # predicted change after this step

        # 5) Hold, above the ceiling: park active units back down to the middle, last load in DEVICES order first.
        if in_event and ALLOW_OVERSHOOT_RELEASE and change_prev > CEILING_KW:
            park_kw = {n: rules(n).park_kw(units[n], unit_delta.get(n, 0.0)) for n in active
                       if state[n] == "active" and rules(n).can_park(units[n], t)}
            order = sorted([n for n in park_kw if park_kw[n] is not None],
                           key=lambda n: (-RANK[device(n)], rules(n).overshoot_priority(units[n], t)))
            for n in pick(order, change_prev - AIM_KW, len(order), lambda n: park_kw[n]):
                end(n, "parked", t, "overshoot")

        # 6) Step every home forward one timestep with the command for each unit's current state.
        step_states = {}
        for n in names:
            if state[n] in ("active", "parked") and n in release_idx and i >= release_idx[n]:
                if state[n] == "active":
                    end(n, "idle", t, "released")
                else:
                    state[n] = "idle"
            s = state[n]
            if s == "active" and i < respond_idx[n]:
                s = wait_state[n]  # still within its response time: keeps the previous command
            step_states[n] = s
        for h in homes:
            h["dwelling"].update(control_signal=home_control(h, step_states, t))

        # 7) Fleet change after this step, over every unit dispatched so far, in total and per load; each unit's
        #    change also teaches its load's delivery shape (or forecast ratio).
        row = {"Time": t}
        total = 0.0
        for d in RULES:
            dispatched = [n for n in names if ever_dispatched[n] and device(n) == d]
            change_d = 0.0
            for n in dispatched:
                b = base_kw[n].get(t, 0.0)
                dn = SIGN * (units[n]["dev"].electric_kw - b)
                unit_delta[n] = dn
                change_d += dn
                if i < respond_idx[n]:
                    continue
                if RULES[d].STATE_MODEL:
                    if state[n] == "active":
                        p, bon = units[n]["dev"].electric_kw, b > ON_KW
                        for i0, key in hist.get(n, []):
                            if 1 <= i - i0 <= H:
                                kk = (d, key, i - i0, bon)
                                st_num[kk] = st_num.get(kk, 0.0) + p
                                st_den[kk] = st_den.get(kk, 0) + 1
                elif RULES[d].CTRL_MODEL_KW is not None:
                    a = i - respond_idx[n]
                    if state[n] != "idle" and a < A_MAX:
                        ctrl_num[d][a] += units[n]["dev"].electric_kw
                        ctrl_den[d][a] += 1
                else:
                    a = i - respond_idx[n]
                    if a < A_MAX:
                        shape_num[d][a] += dn
                        shape_den[d][a] += exp_kw[n]
                        oldest_age[d] = max(oldest_age[d], a)
            row[f"Change_{d}_kW"] = change_d
            row[f"Active_{d}"] = sum(1 for n in names if device(n) == d and state[n] == "active")
            row[f"Parked_{d}"] = sum(1 for n in names if device(n) == d and state[n] == "parked")
            row[f"Dispatched_{d}"] = len(dispatched)
            total += change_d
        row["Change_kW"] = total
        if pred_now is not None:
            bias = max(-BAND_KW, min(BAND_KW, bias + 0.3 * (total - pred_now)))
        for n in feats:
            feats[n] = rules(n).state_key(units[n])  # learned apart under the baseline and under the level (held)
            if n in hist:
                if state[n] == "active":
                    hist[n] = [r for r in hist[n] if i - r[0] < H] + [(i, (feats[n], i >= respond_idx[n]))]
                else:
                    del hist[n]
        row["Candidates_Available"] = len(candidates)
        log_rows.append(row)
        change_prev = total
        bar.update(1)
    bar.close()

    # Close any active episode still open when the simulation ends.
    for n in list(active_start):
        end(n, "active", sim_times[-1] + pd.Timedelta(minutes=T_RES), "sim_end")

    return episodes, log_rows, sum(ever_dispatched.values()), len(names)

#########################################
# FINALIZE EACH HOME
#########################################

def finalize_home(home, df_base_full):
    """Collects the controlled results, checks they match baseline before the event, and saves both per home."""
    df_ctrl, _, _ = home["dwelling"].finalize()
    df_ctrl = drop_first_day(df_ctrl)
    df_base = drop_first_day(df_base_full.reset_index())

    # Same seed and same control before the event, so the home's total power must be identical.
    col = "Total Electric Power (kW)"
    pre_ctrl = df_ctrl[df_ctrl['Time'] < dispatch_t].set_index('Time')[col]
    pre_base = df_base.set_index('Time')[col].reindex(pre_ctrl.index)
    max_diff = (pre_ctrl - pre_base).abs().max() if len(pre_ctrl) else 0.0
    problem = f"{home['name']}: max |diff| = {max_diff:.6f} kW" if max_diff > 1e-6 else None

    df_ctrl = df_ctrl[[c for c in SAVE_COLS if c in df_ctrl.columns]]
    df_base = df_base[[c for c in SAVE_COLS if c in df_base.columns]]

    os.makedirs(os.path.dirname(results_file(home["path"], "baseline")), exist_ok=True)
    df_base.to_csv(results_file(home["path"], "baseline"), index=False)

    df_ctrl["Home"] = home["name"]
    df_base["Home"] = home["name"]
    return df_ctrl, df_base, problem

#########################################
# MAIN
#########################################

if __name__ == "__main__":
    save_filename(filename, pipeline=PIPELINE)
    save_input_folder(INPUT_FOLDER, pipeline=PIPELINE)
    os.makedirs(RESULTS_DIR, exist_ok=True)
    if not os.path.exists(WEATHER_FILE):
        os.makedirs(os.path.dirname(WEATHER_FILE), exist_ok=True)
        shutil.copy(Path(ochre.__file__).parent / "defaults" / "Weather" / os.path.basename(WEATHER_FILE), WEATHER_FILE)

    print(f"Excel settings: {describe()}")
    prepare_inputs()  # A step: input files with this test's water heater, tank size and HVAC values
    homes = find_homes(INPUT_DIR)
    if MAX_HOMES:
        homes = homes[:MAX_HOMES]
    print(f"Found {len(homes)} homes in {INPUT_DIR}")
    _target_text = (f"target {TARGET_MW:g} MW (converted to kW once the units are counted)" if TARGET_MW else
                    f"target {TARGET_KW} kW (held between {TARGET_KW} and {CEILING_KW:g} kW, aim {AIM_KW:g} kW)")
    print(f"Combo {PIPELINE} level {LEVEL}, {SEASON} {DAY_TYPE}, loads {list(RULES)}: {_target_text}, "
          f"event {dispatch_t} to {event_end}")

    # Baseline: every home with every load on its baseline control.
    baselines = {}
    availability_rows = []  # per event step: which units could respond, and how many kW (CF_baseline)
    rule_failures = 0
    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
        futures = {pool.submit(run_baseline, h): h for h in homes}
        with progress(len(futures), "baseline simulation") as bar:
            for f in concurrent.futures.as_completed(futures):
                try:
                    baselines[futures[f]], _avail, _fail = f.result()
                    availability_rows.extend(_avail)
                    rule_failures += _fail
                except Exception as e:
                    print(f"Baseline skipped for {os.path.basename(futures[f])}: {e}")
                bar.update(1)
    print(f"Baseline ready for {len(baselines)} homes.")
    if rule_failures:
        print(f"WARNING: the CF_baseline availability rule failed {rule_failures} times (unit-steps counted as "
              f"not able); check able_in_baseline / headroom_kw.")

    # Controlled: every home runs baseline control up to the event start.
    ctrl_homes = []
    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
        futures = {pool.submit(run_until_dispatch, h): h for h in homes if h in baselines}
        with progress(len(futures), "preparing controlled run") as bar:
            for f in concurrent.futures.as_completed(futures):
                try:
                    ctrl_homes.append(f.result())
                except Exception as e:
                    print(f"Controlled run failed for {os.path.basename(futures[f])}: {e}")
                bar.update(1)

    # Baseline power of each unit, by unit name ("home|load").
    base_kw = {}
    for h in ctrl_homes:
        df = baselines[h["path"]]
        for d, u in h["units"].items():
            base_kw[u["name"]] = df[u["rules"].POWER].to_dict()
    units_per_load = {d: sum(1 for h in ctrl_homes if d in h["units"]) for d in RULES}
    print(f"Units per load: {units_per_load}")
    scale_target_mw(units_per_load)  # Excel target (MW) -> simulated fleet (kW)

    print(f"Starting dispatch for {len(ctrl_homes)} homes...")
    episodes, log_rows, n_dispatched, n_units = run_dispatch(ctrl_homes, base_kw)
    print(f"Dispatch complete: {n_dispatched}/{n_units} units dispatched.")

    # Finalize every home and stop if any home fails the before-event check.
    all_ctrl, all_base, problems = [], [], []
    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
        futures = {pool.submit(finalize_home, h, baselines[h["path"]]): h["name"] for h in ctrl_homes}
        with progress(len(futures), "finalizing homes") as bar:
            for f in concurrent.futures.as_completed(futures):
                try:
                    df_ctrl, df_base, problem = f.result()
                    all_ctrl.append(df_ctrl)
                    all_base.append(df_base)
                    if problem:
                        problems.append(problem)
                except Exception as e:
                    print(f"Finalize failed for {futures[f]}: {e}")
                bar.update(1)
    if problems:
        print("Controlled and baseline power differ before the event:\n  " + "\n  ".join(problems))
        raise RuntimeError(f"{len(problems)} home(s) failed the before-event check; no results written.")

    # Save the run's files.
    config = {**reserve_event, "load": "Combo", "direction": DIRECTION, "level": LEVEL, "season": SEASON,
              "day_type": DAY_TYPE, "event_date": str(EVENT_DATE), "loads_on": SETTINGS["loads"],
              "load_params": SETTINGS["params"], "wh_type": WH_TYPE, "dispatch_start": str(dispatch_t), "event_end": str(event_end),
              "target_kw": TARGET_KW, "band_kw": BAND_KW, "ceiling_kw": CEILING_KW, "aim_kw": AIM_KW, "pending_min": {d: PENDING_STEPS[d] * T_RES for d in RULES}, "devices": list(RULES),
              "powers": {d: r.POWER for d, r in RULES.items()}, "units_per_load": units_per_load,
              "unit_homes": {d: sorted(h["name"] for h in ctrl_homes if d in h["units"]) for d in RULES},
              "expected_kw": {d: ("from baseline power" if d == "Dryer" else r.EXPECTED_KW_PER_UNIT)
                              for d, r in RULES.items()},
              "input_folder": INPUT_FOLDER, "n_homes": len(ctrl_homes),
              "p_rated_kw": {d: r.P_RATED_KW for d, r in RULES.items()},
              "availability_rule_failures": rule_failures,
              "target_mw": TARGET_MW, "population": POPULATION, "adoption": ADOPTION,
              "participation": PARTICIPATION_RATE, "reachable": REACHABLE_RATE, "shift_conformance": SHIFT_CONFORMANCE}
    with open(os.path.join(RESULTS_DIR, filename + "_config.json"), "w") as f:
        json.dump(config, f, indent=2)
    pd.concat(all_ctrl).sort_values(["Home", "Time"]).to_csv(
        os.path.join(RESULTS_DIR, filename + "_controlled.csv"), index=False)
    pd.concat(all_base).sort_values(["Home", "Time"]).to_csv(
        os.path.join(RESULTS_DIR, filename + "_baseline.csv"), index=False)
    pd.DataFrame(log_rows).to_csv(os.path.join(RESULTS_DIR, filename + "_log.csv"), index=False)
    # Units able to respond in the baseline, every event step (C1/C2 turn it into CF_baseline for TFP).
    _ok_homes = {h["name"] for h in ctrl_homes}
    pd.DataFrame([r for r in availability_rows if r["Home"] in _ok_homes],
                 columns=["Time", "Home", "Device", "Able", "Power_kW", "Headroom_kW"]).to_csv(
        os.path.join(RESULTS_DIR, filename + "_baseline_availability.csv"), index=False)
    pd.DataFrame(episodes, columns=["Home", "Device", "Command_Time", "End_Time", "End_Reason"]).sort_values(
        ["Home", "Device", "Command_Time"]).to_csv(os.path.join(RESULTS_DIR, filename + "_episodes.csv"), index=False)

    # Short console summary (the results script makes the full one).
    log_df = pd.DataFrame(log_rows)
    ev = log_df[(log_df['Time'] >= dispatch_t) & (log_df['Time'] < event_end)]
    print(f"Fleet change during event: mean {ev['Change_kW'].mean():.2f}, min {ev['Change_kW'].min():.2f}, "
          f"max {ev['Change_kW'].max():.2f} kW")
    for d in RULES:
        print(f"  {d}: mean {ev[f'Change_{d}_kW'].mean():.2f} kW, {int(ev[f'Dispatched_{d}'].max())} units dispatched")
    print(f"Results saved to {RESULTS_DIR}")