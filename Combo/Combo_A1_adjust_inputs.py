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
FLC Combo A step: reads the test settings sent from the Excel calculator and prepares the input files OCHRE reads.

Runs automatically at the start of Combo_B1_gen_dec.py and Combo_B2_gen_inc.py (or on its own), every time:
the water heater type, tank size and the other home.xml values can change from one test to the next.

1. Excel signals (environment variables set by excel_ochre.py; a missing, blank or 0 value uses the default):
   - Loads on/off:  OCHRE_HPWH, OCHRE_ERWH, OCHRE_HVAC, OCHRE_DRYER, OCHRE_EV, OCHRE_BATTERY = ON / OFF
     (HPWH and ERWH can't both be ON: every home has one water heater).
   - OCHRE_SEASON = summer / winter (HVAC = AC in summer, heating in winter)
   - OCHRE_DAY_TYPE = weekday / weekend (the event day is the hottest (summer) or coldest (winter) day of that type)
   - OCHRE_N_HOMES = cap on the number of input homes (blank, 0 or ALL = every home: the fleet is every home that
     OCHRE can build, about 498)
   - Load parameters: OCHRE_<LOAD>_<Parameter>, names as in the Excel parameter list (see PARAM_DEFAULTS),
     e.g. OCHRE_HPWH_TankVol = 80, OCHRE_BATTERY_RatedPwr = 7.6, OCHRE_BATTERY_SoCOpRng = 20-90.
2. Input files: copies home.xml and in.schedules.csv of every home (or the first OCHRE_N_HOMES) into
   Combo/Input Files/bldg, and writes the selected water heater and HVAC values into each home.xml. When the dryer is
   ON, gas and propane dryers are converted to electric (homes without a dryer stay without one).
"""

import os
import shutil
import datetime as dt
import xml.etree.ElementTree as ET
from pathlib import Path

import pandas as pd

WORKING_DIR = Path(__file__).resolve().parent
ROOT = WORKING_DIR.parent

#########################################
# DEFAULTS (used when Excel sends nothing, blank or 0)
#########################################

LOAD_DEFAULTS = {"HPWH": "ON", "ERWH": "OFF", "HVAC": "ON", "DRYER": "ON", "EV": "ON", "BATTERY": "ON"}
SEASON_DEFAULT = "summer"
DAY_TYPE_DEFAULT = "weekday"
N_HOMES_DEFAULT = None  # None = every home in the input folder
ELECTRIC_DRYER_CEF = 2.7  # Combined Energy Factor of every electric dryer in the input homes

# HPWH tank sizes: element capacity (BTU/h, OCHRE's resistance element) and UEF that go with each size.
HPWH_TANK_SIZES = {
    50: {"HeatingCapacity": 6887.0, "UniformEnergyFactor": 3.78},
    66: {"HeatingCapacity": 7203.0, "UniformEnergyFactor": 3.95},
    80: {"HeatingCapacity": 7334.0, "UniformEnergyFactor": 3.98},
}
BTU_PER_KWH = 3412.142

# None = no single default: each home keeps its own value (HPWH: the tank size's value; HVAC: home.xml's).
PARAM_DEFAULTS = {
    "HPWH": {
        "CompPwr": 0.5,          # Rated Compressor Power [kW] (OCHRE's default)
        "ResistPwr": None,       # Rated Resistance Element Power [kW] (default: the tank size's, 2.0 kW at 50 gal)
        "TankVol": 50,           # Tank Volume [gal]: 50, 66 or 80
        "MaxWaterTemp": 140,     # Maximum Water Temperature [F]
        "MinWaterTemp": 90,      # Minimum Water Temperature [F]
        "COPUEF": None,          # Rated UEF (default: the tank size's, 3.78 at 50 gal); OCHRE uses COP = 1.17 x UEF
    },
    "ERWH": {
        "HeatElePwr": 5.5,       # Heating Element Power [kW]
        "TankVol": 80,           # Tank Volume [gal]
        "MaxCntrlWaterTemp": 140,  # Maximum Controllable Water Temperature [F]
        "MinCntrlWaterTemp": 90,   # Minimum Controllable Water Temperature [F]
    },
    "HVAC": {
        "HeatCap": None,         # Heating Capacity [BTU/hr] (default: each home's own)
        "CoolCap": None,         # Cooling Capacity [BTU/hr] (default: each home's own)
        "MaxIndoorTemp": 95,     # Maximum Indoor Temperature [F]
        "MinIndoorTemp": 45,     # Minimum Indoor Temperature [F]
    },
    "EV": {
        "ChargePwr": 11.5,       # Rated Charging Power [kW]
        "BattCap": 60.0,         # Maximum Battery Capacity [kWh]
        "BattFlex": 99,          # Usable Battery Flexibility [%]: DEC load-up charges up to this SOC
    },
    "DRYER": {
        "RatedPwr": 4.0,         # Rated Power [kW]; normal cycle power = 0.8 x rated (3.2 kW)
        "MaxDefTime": 30,        # Maximum Deferral Time [min] (INC: shed/deferral minutes allowed per cycle)
    },
    "BATTERY": {
        "RatedPwr": 5.0,         # Rated Power [kW]
        "UsableEnergyCap": 12.0, # Usable Energy Capacity [kWh]
        "SoCOpRng": "10-100",    # State of Charge Operating Range [%], "min-max"
    },
}

#########################################
# READ THE EXCEL SIGNALS
#########################################

def _env(name):
    val = os.environ.get(name, "").strip()
    return None if val in ("", "0", "0.0", "None", "nan") else val


def _switch(load):
    val = (_env(f"OCHRE_{load}") or LOAD_DEFAULTS[load]).upper()
    if val not in ("ON", "OFF", "1", "TRUE", "FALSE"):
        raise ValueError(f"OCHRE_{load} must be ON or OFF, got {val}")
    return "ON" if val in ("ON", "1", "TRUE") else "OFF"


def _param(load, name):
    val = _env(f"OCHRE_{load}_{name}")
    default = PARAM_DEFAULTS[load][name]
    if val is None:
        return default
    return val if isinstance(default, str) else float(val)


def _soc_range(text):
    """'10-100' (or '10,100') in % -> (0.10, 1.00); one number X = the top X% of the battery (100-X to 100)."""
    parts = [float(p) for p in str(text).replace(",", "-").split("-") if p.strip()]
    lo, hi = (100 - parts[0], 100) if len(parts) == 1 else parts[:2]
    if not 0 <= lo < hi <= 100:
        raise ValueError(f"OCHRE_BATTERY_SoCOpRng must be min-max within 0-100, got {text}")
    return lo / 100, hi / 100


def event_day(season, day_type):
    """Hottest (summer, Jun-Sep) or coldest (winter, Dec-Feb) day of the day type, by daily mean outdoor temperature
    in the Portland weather file (2018 calendar; Jan 1 is skipped because day 1 is the warm-up day).
    summer weekend = 2018-07-21, summer weekday = 2018-08-09, winter weekday = 2018-01-25, winter weekend = 2018-12-02."""
    epw = WORKING_DIR / "Weather" / "USA_OR_Portland.Intl.AP.726980_TMY3.epw"
    df = pd.read_csv(epw, skiprows=8, header=None, usecols=[1, 2, 6])
    df["date"] = pd.to_datetime(dict(year=2018, month=df[1], day=df[2]))
    daily = df.groupby("date")[6].mean()
    months = [6, 7, 8, 9] if season == "summer" else [12, 1, 2]
    weekend = daily.index.dayofweek >= 5
    keep = daily.index.month.isin(months) & (daily.index > pd.Timestamp("2018-01-01")) & \
        (weekend if day_type == "weekend" else ~weekend)
    days = daily[keep]
    return (days.idxmax() if season == "summer" else days.idxmin()).date()


def _n_homes(value):
    """OCHRE_N_HOMES: blank, 0 or ALL = every home (None); otherwise a cap on the number of input homes."""
    if value is None or str(value).strip().upper() in ("", "0", "ALL"):
        return N_HOMES_DEFAULT
    return int(float(value))


def read_settings():
    loads = {load: _switch(load) for load in LOAD_DEFAULTS}
    if loads["HPWH"] == "ON" and loads["ERWH"] == "ON":
        raise ValueError("HPWH and ERWH can't both be ON (one water heater per home); pick one.")
    season = (_env("OCHRE_SEASON") or SEASON_DEFAULT).lower()
    day_type = (_env("OCHRE_DAY_TYPE") or DAY_TYPE_DEFAULT).lower()
    assert season in ("summer", "winter"), "OCHRE_SEASON must be summer or winter"
    assert day_type in ("weekday", "weekend"), "OCHRE_DAY_TYPE must be weekday or weekend"

    params = {load: {name: _param(load, name) for name in names} for load, names in PARAM_DEFAULTS.items()}
    hpwh = params["HPWH"]
    # hpwh["TankVol"] = int(hpwh["TankVol"])
    # assert hpwh["TankVol"] in HPWH_TANK_SIZES, "OCHRE_HPWH_TankVol must be 50, 66 or 80"
    requested = float(hpwh["TankVol"])
    hpwh["TankVol"] = min(HPWH_TANK_SIZES, key=lambda s: abs(s - requested))  # inputs exist for 50, 66, 80 gal only
    if hpwh["TankVol"] != requested:
        print(f"HPWH tank volume {requested:g} gal -> nearest simulated size {hpwh['TankVol']} gal")
    size = HPWH_TANK_SIZES[hpwh["TankVol"]]
    if hpwh["ResistPwr"] is None:
        hpwh["ResistPwr"] = round(size["HeatingCapacity"] / BTU_PER_KWH, 3)
    if hpwh["COPUEF"] is None:
        hpwh["COPUEF"] = size["UniformEnergyFactor"]
    params["BATTERY"]["SoCOpRng"] = _soc_range(params["BATTERY"]["SoCOpRng"])

    return {
        "loads": loads,
        "wh_type": "ERWH" if loads["ERWH"] == "ON" else "HPWH",  # HPWH when no water heater is tested
        "season": season,
        "day_type": day_type,
        "event_date": event_day(season, day_type),
        "n_homes": _n_homes(_env("OCHRE_N_HOMES")),
        "params": params,
    }


SETTINGS = read_settings()

#########################################
# INPUT FILES
#########################################

SOURCE_DIRS = {"HPWH": ROOT / "HPWH" / "HPWH All Input Files" / "bldg",
               "ERWH": ROOT / "ERWH" / "All Input Files" / "bldg"}
# HVAC-only tests use the HVAC folders' homes (picked to have a heat pump): HEAT in winter, AC in summer. The
# water heater folders have few heat pumps, so most of their homes cannot run the heat pump rules.
HVAC_SOURCE_DIRS = {"winter": ROOT / "HEAT" / "All Input Files" / "bldg",
                    "summer": ROOT / "AC" / "All Input Files" / "bldg"}
INPUT_FOLDER = WORKING_DIR / "Input Files"
INPUT_DIR = INPUT_FOLDER / "bldg"


def _tag(elem):
    return elem.tag.split('}')[-1]


def _set_child(elem, tag, value):
    """Sets an existing child element's text; returns False when the element has no such child."""
    for c in elem:
        if _tag(c) == tag:
            c.text = str(value)
            return True
    return False


def adjust_home_xml(xml_file, settings):
    """Writes the water heater and HVAC values into one home.xml; with the dryer ON, a gas or propane dryer becomes
    electric (same usage schedule, efficiency of the electric dryers)."""
    for event, (prefix, uri) in ET.iterparse(xml_file, events=['start-ns']):
        ET.register_namespace(prefix, uri)
    tree = ET.parse(xml_file)
    p = settings["params"]

    for elem in tree.getroot().iter():
        tag = _tag(elem)
        if tag == "WaterHeatingSystem":
            if settings["wh_type"] == "HPWH":
                _set_child(elem, "TankVolume", float(p["HPWH"]["TankVol"]))
                _set_child(elem, "HeatingCapacity", round(p["HPWH"]["ResistPwr"] * BTU_PER_KWH, 1))
                if not _set_child(elem, "UniformEnergyFactor", p["HPWH"]["COPUEF"]):
                    raise ValueError(f"{xml_file}: HPWH has no UniformEnergyFactor")
            else:
                _set_child(elem, "TankVolume", float(p["ERWH"]["TankVol"]))
                _set_child(elem, "HeatingCapacity", round(p["ERWH"]["HeatElePwr"] * BTU_PER_KWH, 1))
        elif tag in ("HeatingSystem", "HeatPump") and p["HVAC"]["HeatCap"] is not None:
            _set_child(elem, "HeatingCapacity", float(p["HVAC"]["HeatCap"]))
        if tag in ("CoolingSystem", "HeatPump") and p["HVAC"]["CoolCap"] is not None:
            _set_child(elem, "CoolingCapacity", float(p["HVAC"]["CoolCap"]))
        if tag == "ClothesDryer" and settings["loads"]["DRYER"] == "ON":
            _set_child(elem, "FuelType", "electricity")
            _set_child(elem, "CombinedEnergyFactor", ELECTRIC_DRYER_CEF)

    if hasattr(ET, 'indent'):
        ET.indent(tree, space="  ", level=0)
    tree.write(xml_file, encoding='UTF-8', xml_declaration=True)


def source_dir(settings=SETTINGS):
    """Input folder for this test: the HVAC folder of the season when HVAC is the only load ON (the water heaters are
    both OFF), otherwise the folder of the water heater type."""
    loads = settings["loads"]
    if loads["HVAC"] == "ON" and loads["HPWH"] == "OFF" and loads["ERWH"] == "OFF":
        return HVAC_SOURCE_DIRS[settings["season"]]
    return SOURCE_DIRS[settings["wh_type"]]


def fleet_homes(n_homes, src_dir=None):
    """The first n_homes home folders. Water heater folders: homes found in both the HPWH and the ERWH folders (same
    homes for either type). HVAC folder: that folder's homes."""
    dirs = list(SOURCE_DIRS.values()) if src_dir is None or src_dir in SOURCE_DIRS.values() else [src_dir]
    names = [sorted(p.name for p in d.iterdir() if (p / "home.xml").is_file() and (p / "in.schedules.csv").is_file())
             for d in dirs]
    common = sorted(set.intersection(*map(set, names)))
    if n_homes is None:
        return common
    if len(common) < n_homes:
        print(f"Only {len(common)} homes available; using all of them instead of {n_homes}.")
    return common[:n_homes]


def prepare_inputs(settings=SETTINGS):
    """Rebuilds Combo/Input Files/bldg for this test; returns the input folder."""
    if INPUT_FOLDER.exists():
        shutil.rmtree(INPUT_FOLDER)  # generated by this script only; rebuilt every test
    src_dir = source_dir(settings)
    homes = fleet_homes(settings["n_homes"], src_dir)
    for home in homes:
        (INPUT_DIR / home).mkdir(parents=True)
        for name in ("home.xml", "in.schedules.csv"):
            shutil.copy(src_dir / home / name, INPUT_DIR / home / name)
        adjust_home_xml(INPUT_DIR / home / "home.xml", settings)
    p = settings["params"]
    wh = (f"HPWH {p['HPWH']['TankVol']} gal" if settings["wh_type"] == "HPWH" else f"ERWH {p['ERWH']['TankVol']:g} gal")
    print(f"Input files: {len(homes)} homes from {src_dir.parent.parent.name} ({wh}) in {INPUT_DIR}")
    return str(INPUT_FOLDER)


def describe(settings=SETTINGS):
    """One-line summary for the console."""
    on = [k for k, v in settings["loads"].items() if v == "ON"]
    return (f"loads {on}, {settings['season']} {settings['day_type']} (event day {settings['event_date']}), "
            f"{'every' if settings['n_homes'] is None else settings['n_homes']} input homes")


if __name__ == "__main__":
    print(describe())
    prepare_inputs()
