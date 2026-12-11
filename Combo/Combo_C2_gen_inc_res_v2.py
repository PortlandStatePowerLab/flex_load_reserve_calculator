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
Results for Combo_B2_gen_inc.py: fleet plots (total and per load), per-unit metrics (delta_P at response,
response time, time in SHED), capacity factor, and one summary text file.

v2: for Combo_B2_gen_inc_v2.py (reads its CF_baseline availability file); adds CF_baseline, the capped delivery ratio, the spread
of the per-unit values, and <test>_results.json for the Excel calculator. The original Combo_C2_gen_inc_res.py is unchanged.
"""

import os
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")  # plots are only saved to files; the Tk backend can freeze in plt.close()
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from run_context import load_filename

#########################################
# SETTINGS (the only block that differs from Combo_C1_gen_dec_res.py)
#########################################

PIPELINE = "FLC_Combo_INC_v2"
DEFAULT_TEST = "FLC_Combo_INC_Test"
MODE = "INC - Shed"
STATE = "SHED"                 # the reserve state a dispatched unit is commanded into
SIGN = -1                       # change = SIGN * (controlled - baseline), so it is positive when working
CHANGE_NAME = "Load reduction"

ON_KW = 0.1                     # a unit counts as responding when its change is above this
PLOT_AVG_MIN = 15               # averaging window (min) for the per-unit plots
MODE_SHORT = "INC - Sh"           # short mode name used in the per-unit plot titles
RAMP_ALLOWANCE_MIN = 10         # delivery counts from first reaching the target, at the latest this long after dispatch
PLOT_MARGIN_HR = 2.0            # hours shown before and after the event in the zoomed plots
COLORS = {"WH": "#133CAD", "HVAC": "#ee5e0a", "Dryer": "#7a3db8", "EV": "#2a9d47", "Battery": "#c9a400"}

# FLC / FLI inputs: from Excel when set, these defaults otherwise.
POPULATION = float(os.environ.get('OCHRE_POPULATION') or 840457)  # N: residential customers in the study area
_SAMPLE = os.environ.get('OCHRE_SAMPLE')                           # alpha x N, if Excel sends the sample instead of alpha
ADOPTION = float(os.environ.get('OCHRE_ADOPTION') or (float(_SAMPLE) / POPULATION if _SAMPLE else 0.503))  # alpha
# Each load can have its own adoption rate (OCHRE_ADOPTION_WH, _HVAC, _DRYER, _EV, _BATTERY); default = ADOPTION.
ADOPTION_BY_LOAD = {d: float(os.environ.get(f'OCHRE_ADOPTION_{d.upper()}') or ADOPTION)
                    for d in ("WH", "HVAC", "Dryer", "EV", "Battery")}
PARTICIPATION_RATE = float(os.environ.get('OCHRE_PARTICIPATION_RATE') or 1.0)  # rho
REACHABLE_RATE = float(os.environ.get('OCHRE_REACHABLE_RATE') or 1.0)          # omega
SHIFT_CONFORMANCE = float(os.environ.get('OCHRE_SHIFT_CONFORMANCE') or 1.0)    # sigma

#########################################
# LOAD DATA
#########################################

WORKING_DIR = os.path.dirname(os.path.abspath(__file__))
test_name = os.environ.get('OCHRE_FILENAME') or load_filename(DEFAULT_TEST, pipeline=PIPELINE)
results_dir = os.path.join(os.environ.get("OCHRE_RESULTS_ROOT") or os.path.join(WORKING_DIR, "Ready_data"), test_name)
plots_dir = os.path.join(results_dir, "plots")
os.makedirs(plots_dir, exist_ok=True)


def run_file(suffix):
    return os.path.join(results_dir, test_name + suffix)


with open(run_file("_config.json")) as f:
    config = json.load(f)
dispatch_t = pd.to_datetime(config["dispatch_start"])
event_end = pd.to_datetime(config["event_end"])
TARGET_KW = config["target_kw"]
BAND_KW = config["band_kw"]
CEILING_KW = config.get("ceiling_kw", TARGET_KW + BAND_KW)  # fleet held between TARGET_KW and this
DEVICES = config["devices"]
POWERS = config["powers"]
UNITS = config["units_per_load"]

# Rated power per unit (kW) for the capacity factor: the test's own load parameters (from Excel) when saved.
_lp = config.get("load_params", {})
P_RATED_KW = {"WH": (_lp.get("ERWH", {}).get("HeatElePwr", 5.5) if config["wh_type"] == "ERWH"
                     else _lp.get("HPWH", {}).get("CompPwr", 0.5)),
              "HVAC": 3.0 if config["season"] == "summer" else 5.0,  # assumed (HVAC size differs by home)
              "Dryer": _lp.get("DRYER", {}).get("RatedPwr", 4.0),
              "EV": _lp.get("EV", {}).get("ChargePwr", 11.5),
              "Battery": _lp.get("BATTERY", {}).get("RatedPwr", 5.0)}
P_RATED_KW.update(config.get("p_rated_kw", {}))  # the B script's own values (v2), so CF_baseline and dCF match

base = pd.read_csv(run_file("_baseline.csv"), parse_dates=["Time"])
ctrl = pd.read_csv(run_file("_controlled.csv"), parse_dates=["Time"])
log = pd.read_csv(run_file("_log.csv"), parse_dates=["Time"]).set_index("Time")
episodes = pd.read_csv(run_file("_episodes.csv"), parse_dates=["Command_Time", "End_Time"])

N = ctrl["Home"].nunique()
dt_hr = ctrl.loc[ctrl["Home"] == ctrl["Home"].iloc[0], "Time"].diff().median().total_seconds() / 3600
base_fleet = base.groupby("Time")["Total Electric Power (kW)"].sum()
ctrl_fleet = ctrl.groupby("Time")["Total Electric Power (kW)"].sum()
change = log["Change_kW"]
in_event = (change.index >= dispatch_t) & (change.index < event_end)

#########################################
# PER-UNIT METRICS (one row per dispatch command)
#########################################

def unit_metrics():
    """For each command: change at response, response time, and time in the state, from that load's power."""
    rows = []
    for ep in episodes.itertuples():
        col = POWERS[ep.Device]
        c = ctrl[ctrl["Home"] == ep.Home].set_index("Time")[col]
        b = base[base["Home"] == ep.Home].set_index("Time")[col]
        # steps = (c.index >= ep.Command_Time) & (c.index < ep.End_Time)
        steps = (c.index >= ep.Command_Time) & (c.index < min(ep.End_Time, event_end))
        d = SIGN * (c[steps] - b[steps])
        responded = d > ON_KW
        t_resp = responded.idxmax() if responded.any() else None
        rows.append({"delta_p_kw": d.loc[t_resp] if t_resp is not None else np.nan,
                     "response_min": (t_resp - ep.Command_Time).total_seconds() / 60 if t_resp is not None else np.nan,
                     "time_in_state_min": steps.sum() * dt_hr * 60})
    cols = ["delta_p_kw", "response_min", "time_in_state_min"]
    return pd.concat([episodes.reset_index(drop=True), pd.DataFrame(rows, columns=cols)], axis=1)


def first_responder(df):
    """The command whose unit responded earliest (command time + response time)."""
    resp = df.dropna(subset=["response_min"])
    if resp.empty:
        return None
    t_resp = resp["Command_Time"] + pd.to_timedelta(resp["response_min"], unit="min")
    return resp.loc[t_resp.idxmin()]


def timing_stats():
    """Minutes to first reach the target, minutes held at or above it continuously after that, and % of time in the
    band (target to ceiling) after first reaching it."""
    s = change[in_event]
    ok = s >= TARGET_KW
    if not ok.any():
        return None, None, np.nan
    first = s[ok].index[0]
    after = s[s.index >= first]
    dropped = after < TARGET_KW
    hold_end = after[dropped].index[0] if dropped.any() else event_end
    pct_in_band = after.between(TARGET_KW, CEILING_KW).mean() * 100
    return (first - dispatch_t).total_seconds() / 60, (hold_end - first).total_seconds() / 60, pct_in_band


def delivery_stats():
    """Over the service period, which starts when the fleet first reaches the target, or RAMP_ALLOWANCE_MIN after
    the dispatch command if that comes first (a slow or never-reached ramp then counts as a shortfall):
    delivery ratio = average delivered / target (= CF_delivered; 1.0 = target met on average),
    minimum ratio = lowest delivered / target, and % of the service period at or above the target."""
    s = change[in_event]
    start = dispatch_t + pd.Timedelta(minutes=RAMP_ALLOWANCE_MIN)
    reached = s[s >= TARGET_KW]
    if not reached.empty:
        start = min(start, reached.index[0])
    s = s[s.index >= start]
    return s.mean() / TARGET_KW, s.min() / TARGET_KW, (s >= TARGET_KW).mean() * 100, start

#########################################
# PLOTS
#########################################

def zoom_window():
    return dispatch_t - pd.Timedelta(hours=PLOT_MARGIN_HR), event_end + pd.Timedelta(hours=PLOT_MARGIN_HR)


def finish(fig, ax, name):
    ax.axvline(dispatch_t, color='red', linestyle=':', linewidth=1.5)
    ax.axvline(event_end, color='gray', linestyle=':', linewidth=1.5)
    ax.xaxis.set_major_locator(mdates.HourLocator(interval=1))
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
    ax.legend(loc='upper left', fontsize=8)
    fig.savefig(os.path.join(plots_dir, f"{test_name}_{name}.png"), dpi=300, bbox_inches='tight')
    plt.close(fig)


def plot_fleet_power():
    lo, hi = zoom_window()
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.plot(base_fleet[lo:hi].index, base_fleet[lo:hi].values, color="#133CAD", linewidth=1.3, label='Baseline')
    ax.plot(ctrl_fleet[lo:hi].index, ctrl_fleet[lo:hi].values, color="#ee5e0a", linestyle='--', linewidth=1.3,
            label='Controlled')
    ax.set(title=f'Fleet Total Power, All Loads ({MODE}) (N={N})', xlabel='Time', ylabel='Fleet power (kW)')
    finish(fig, ax, "fleet_total_power")


def plot_change_by_load():
    """Fleet change vs. target, with each load's share stacked (positive and negative parts separately)."""
    lo, hi = zoom_window()
    w = log[lo:hi]
    fig, ax = plt.subplots(figsize=(10, 5))
    pos = [w[f"Change_{d}_kW"].clip(lower=0) for d in DEVICES]
    neg = [w[f"Change_{d}_kW"].clip(upper=0) for d in DEVICES]
    colors = [COLORS[d] for d in DEVICES]
    ax.stackplot(w.index, pos, colors=colors, alpha=0.6, labels=DEVICES)
    ax.stackplot(w.index, neg, colors=colors, alpha=0.6)
    ax.plot(w.index, w["Change_kW"], color="black", linewidth=1.3, label='Fleet total')
    ax.axhline(TARGET_KW, color='black', linestyle='--', linewidth=1.0, label=f'Target = {TARGET_KW} kW')
    ax.axhline(CEILING_KW, color='gray', linestyle=':', linewidth=1.0, label=f'Ceiling = {CEILING_KW:g} kW')
    ax.axhline(0, color='black', linewidth=0.6)
    ax.set(title=f'{CHANGE_NAME} by Load vs. Target ({MODE}) (N={N})', xlabel='Time',
           ylabel=f'{CHANGE_NAME} vs. baseline (kW)', xlim=(lo, hi))
    finish(fig, ax, "change_by_load")


def plot_active_by_load():
    lo, hi = zoom_window()
    w = log[lo:hi]
    fig, ax = plt.subplots(figsize=(10, 5))
    for d in DEVICES:
        ax.plot(w.index, w[f"Active_{d}"], color=COLORS[d], linewidth=1.3, label=f'{d} ({UNITS[d]} units)')
    ax.set(title=f'Units in {STATE} by Load ({MODE}) (N={N})', xlabel='Time', ylabel='Units (count)', xlim=(lo, hi))
    finish(fig, ax, "active_by_load")

def pop_units(d):
    """Units of this load in the population: alpha x N x rho x omega x sigma (the FLC scaling)."""
    return ADOPTION_BY_LOAD[d] * POPULATION * PARTICIPATION_RATE * REACHABLE_RATE * SHIFT_CONFORMANCE


def load_label(d):
    """Load name for plot titles and axes: HPWH or ERWH for water heaters, the device name for the other loads."""
    return config["wh_type"] if d == "WH" else d


def plot_power_and_delta_p(d, scale="unit"):
    """One load: (a) reserve, delta_P (positive = reserve, negative = rebound); (b) power, baseline and controlled.
    scale = "unit":       average per unit (kW per unit), over the homes that have this load
            "fleet":      total of the simulated units (kW)
            "population": per-unit average x alpha x N x rho x omega x sigma (MW), the same scaling as the FLC.
    From 1 h before dispatch to the end of the day, PLOT_AVG_MIN centered average. Returns the file path."""
    col = POWERS[d]
    name = load_label(d)
    homes = config.get("unit_homes", {}).get(d) or list(ctrl["Home"].unique())
    n = len(homes)
    if scale == "unit":
        factor, unit, tag = 1 / n, f"kW/{name}", "per_unit"
        who, part_a, part_b = f"Per-{name}", "(a) Reserve per unit (ΔP)", "(b) Power per unit"
        suffix = f" (average of {n} simulated {name}s)"
    elif scale == "fleet":
        factor, unit, tag = 1.0, "kW", "fleet"
        who, part_a, part_b = f"Simulated Fleet ({n} {name}s)", "(a) Fleet reserve (ΔP)", "(b) Fleet power"
        suffix = ""
    else:
        units_pop = pop_units(d)
        factor, unit, tag = units_pop / n / 1000, "MW", "population"
        who, part_a, part_b = (f"Population ({units_pop:,.0f} {name}s)", "(a) Population reserve (ΔP)",
                               "(b) Population power")
        suffix = ""
    b = base[base["Home"].isin(homes)].groupby("Time")[col].sum() * factor
    c = ctrl[ctrl["Home"].isin(homes)].groupby("Time")[col].sum() * factor
    smooth = lambda s: s.rolling(f"{PLOT_AVG_MIN}min", center=True).mean()
    lo = dispatch_t - pd.Timedelta(hours=1)
    b, c = smooth(b)[lo:], smooth(c)[lo:]
    dp = SIGN * (c - b)
    fig, (ax_a, ax_b) = plt.subplots(2, 1, figsize=(10, 8.3), sharex=True)
    for a in (ax_a, ax_b):
        a.axvspan(dispatch_t, event_end, color='grey', alpha=0.15, label='Event window')
    ax_a.fill_between(dp.index, dp.values, 0, where=dp.values > 0, color="#4f6fbf", alpha=0.45,
                      interpolate=True, label='Reserve (ΔP > 0)')
    ax_a.fill_between(dp.index, dp.values, 0, where=dp.values < 0, color="#d9534f", alpha=0.45,
                      interpolate=True, label='Rebound (ΔP < 0)')
    ax_a.plot(dp.index, dp.values, color='black', linewidth=1.0, label='ΔP')
    ax_a.axhline(0, color='black', linewidth=0.8)
    ax_a.set(title=part_a, ylabel=f'ΔP ({unit})')
    ax_a.legend(loc='upper right')
    ax_b.plot(b.index, b.values, color="#133CAD", linewidth=1.3, label='Baseline')
    ax_b.plot(c.index, c.values, color="#ee5e0a", linestyle='--', linewidth=1.3, label='Controlled')
    ax_b.set(title=part_b, xlabel='Time', ylabel=f'Power ({unit})', xlim=(dp.index[0], dp.index[-1]))
    ax_b.legend(loc='upper right')
    ax_b.xaxis.set_major_locator(mdates.HourLocator(interval=2))
    ax_b.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
    fig.suptitle(f'{who} Power and Reserve During Reserve Service Event, Combo ({MODE_SHORT}){suffix}')
    fig.tight_layout()
    path = os.path.join(plots_dir, f"{test_name}_{name}_power_and_delta_p_{tag}_plot_avg.png")
    fig.savefig(path, dpi=300, bbox_inches='tight')
    plt.close(fig)
    return path


def plot_headroom(d):
    """Units of this load able to respond, in the reserve state, and released, as % of the simulated units, from
    dispatch to PLOT_MARGIN_HR after the event. Shares carry over to the population (same % of the alpha x N units)."""
    name = load_label(d)
    n = max(UNITS[d], 1)
    w = log[dispatch_t:event_end + pd.Timedelta(hours=PLOT_MARGIN_HR)]
    avail_col = f"Candidates_{d}" if f"Candidates_{d}" in w else "Candidates_Available"
    able = "room to load up" if SIGN == 1 else "running, can shed"
    series = [(avail_col, f"Able to respond ({able})", "#2a9d47"),
              (f"Active_{d}", f"In {STATE} now", "#ee5e0a"),
              (f"Parked_{d}", "Released (reached its limit)", "#777777")]
    fig, ax = plt.subplots(figsize=(10, 4.8))
    ax.axvspan(dispatch_t, event_end, color='grey', alpha=0.15, label='Event window')
    for col, label, color in series:
        if col in w:
            ax.plot(w.index, w[col] / n * 100, color=color, linewidth=1.6, label=label)
    ax.set(title=f'{name} Fleet Headroom During the Event, Combo ({MODE_SHORT})\n'
                 f'share of the {n} simulated units (the same shares apply to all {pop_units(d):,.0f} units)',
           xlabel='Time', ylabel='Share of units (%)', ylim=(0, 100))
    ax.legend(loc='upper right', fontsize=8)
    ax.xaxis.set_major_locator(mdates.HourLocator(interval=1))
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
    fig.tight_layout()
    path = os.path.join(plots_dir, f"{test_name}_{name}_fleet_headroom.png")
    fig.savefig(path, dpi=300, bbox_inches='tight')
    plt.close(fig)
    return path


def plot_day_power(d):
    """One load over the whole event day at population scale (MW): baseline and controlled, with the reserve
    (green) and the rebound/payback (red) between them. PLOT_AVG_MIN centered average."""
    col = POWERS[d]
    name = load_label(d)
    homes = config.get("unit_homes", {}).get(d) or list(ctrl["Home"].unique())
    k = pop_units(d) / len(homes) / 1000
    day0 = dispatch_t.normalize()
    day1 = day0 + pd.Timedelta(days=1)
    smooth = lambda s: s.rolling(f"{PLOT_AVG_MIN}min", center=True).mean()
    pick = lambda df: df[df["Home"].isin(homes)].groupby("Time")[col].sum().sort_index()
    b, c = smooth(pick(base)) * k, smooth(pick(ctrl)) * k
    b, c = b[(b.index >= day0) & (b.index < day1)], c[(c.index >= day0) & (c.index < day1)]
    dp = SIGN * (c - b)
    fig, ax = plt.subplots(figsize=(11, 4.6))
    ax.axvspan(dispatch_t, event_end, color='grey', alpha=0.15, label='Event window')
    ax.plot(b.index, b.values, color="#133CAD", linewidth=1.4, label='Baseline')
    ax.plot(c.index, c.values, color="#ee5e0a", linestyle='--', linewidth=1.4, label='Controlled')
    ax.fill_between(b.index, b.values, c.values, where=dp.values > 0, color="#2a9d47", alpha=0.25,
                    interpolate=True, label='Reserve')
    ax.fill_between(b.index, b.values, c.values, where=dp.values < 0, color="#d9534f", alpha=0.25,
                    interpolate=True, label='Rebound / payback')
    t_pk = b.idxmax()
    ax.annotate(f'Baseline peak {b.max():.0f} MW', (t_pk, b.max()),
                (t_pk + pd.Timedelta(hours=1.5), b.max() * 1.05), fontsize=9, arrowprops=dict(arrowstyle='->'))
    ax.set(title=f'24-h {name} Power, Population Scale ({pop_units(d):,.0f} {name}s), Combo ({MODE_SHORT})',
           xlabel='Time', ylabel='Power (MW)', xlim=(day0, day1),
           ylim=(0, max(b.max(), c.max()) * 1.15))
    ax.legend(loc='upper left', fontsize=8, ncol=2)
    ax.xaxis.set_major_locator(mdates.HourLocator(interval=3))
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
    fig.tight_layout()
    path = os.path.join(plots_dir, f"{test_name}_{name}_day_power_population.png")
    fig.savefig(path, dpi=300, bbox_inches='tight')
    plt.close(fig)
    return path


#########################################
# MAIN
#########################################

units = unit_metrics()
units.to_csv(run_file("_unit_metrics.csv"), index=False)
plot_paths = {}
for d in DEVICES:
    plot_paths[(d, "unit")] = plot_power_and_delta_p(d, "unit")
    plot_paths[(d, "headroom")] = plot_headroom(d)
    plot_paths[(d, "day")] = plot_day_power(d)

t_reach, t_hold, pct_band = timing_stats()
delivery_ratio, min_ratio, pct_at_target, service_start = delivery_stats()
service_min = (event_end - service_start).total_seconds() / 60
event_kwh = change[in_event].sum() * dt_hr
# Controlled CF(t) = fleet delta_P(t) / sum over loads of (P_rated x number of units).
p_total = sum(P_RATED_KW[d] * UNITS[d] for d in DEVICES)
cf_ctrl = change / p_total

# FLC [MW] = dCF x Pmax x (alpha x N) x rho x omega x sigma / 1000, per load (each has its own Pmax and alpha),
# FLI [%] = FLC / (P_home x N / 1000) x 100. Absolute values, so DEC and INC are both positive.
# dCF = average change in the load's power / (Pmax x units simulated); P_home = average whole-home power per home,
# baseline run. Both are averaged over the service period, the same window as the delivery ratio, so
# FLC = delivery ratio x target scaled to alpha x N homes (x rho x omega x sigma) when every home has the load.
in_service = in_event & (log.index >= service_start)
service_hr = service_min / 60
_w = base[(base["Time"] >= service_start) & (base["Time"] < event_end)]
p_home = _w.groupby("Time")["Total Electric Power (kW)"].sum().mean() / N
_rest = PARTICIPATION_RATE * REACHABLE_RATE * SHIFT_CONFORMANCE
d_cf = {d: abs(log.loc[in_service, f"Change_{d}_kW"].mean()) / (P_RATED_KW[d] * max(UNITS[d], 1)) for d in DEVICES}
flc_mw = {d: d_cf[d] * P_RATED_KW[d] * ADOPTION_BY_LOAD[d] * POPULATION * _rest / 1000 for d in DEVICES}
fli_pct = {d: flc_mw[d] / (p_home * POPULATION / 1000) * 100 for d in DEVICES}
flc_total, fli_total = sum(flc_mw.values()), sum(fli_pct.values())
# Check (single-load runs): the requested target scaled from the units simulated to alpha x N units (alpha =
# adoption of the load), times the delivery ratio, equals the FLC.
_d0 = DEVICES[0]
target_scaled_mw = (TARGET_KW / max(UNITS[_d0], 1) * ADOPTION_BY_LOAD[_d0] * POPULATION * _rest / 1000
                    if len(DEVICES) == 1 else np.nan)
# Capped delivery ratio: each minute of the service period counts at most the target, so overshoot early in the
# event does not make up for a shortfall later (1.000 = target held the whole service period).
_s = change[in_service]
capped_ratio = float((np.minimum(_s, TARGET_KW) / TARGET_KW).mean()) if TARGET_KW else np.nan

# CF_baseline (TFP), event-window average: share of rated power that could respond in the baseline, from the
# availability file the B script writes (each load's able_in_baseline and headroom_kw rules, every event step):
#   CF_baseline(t) = sum of Headroom_kW over able units / (P_rated x units)
#   DEC headroom = P_rated - P_i (room to add load); INC headroom = P_i (load that can be shed), battery: P_rated.
# The event window is used (the time the reserve is asked for); the single-load C scripts report a full-day average.
cf_base = {d: np.nan for d in DEVICES}
_avail_file = run_file("_baseline_availability.csv")
if os.path.exists(_avail_file):
    _av = pd.read_csv(_avail_file, parse_dates=["Time"])
    _av = _av[_av["Able"].astype(bool)]
    _steps = change.index[in_event]
    for d in DEVICES:
        room = _av[_av["Device"] == d].groupby("Time")["Headroom_kW"].sum().reindex(_steps, fill_value=0.0)
        cf_base[d] = float((room / (P_RATED_KW[d] * max(UNITS[d], 1))).mean())
RULE_FAILURES = config.get("availability_rule_failures", 0)

# Per unit, for Excel: the AVERAGE over every command (same as the "Average over all units" section):
# reserve capacity = Delta_P at response (commands that got a response), sustain time = time in the state per command.
# The median and P10-P90 of the same values are reported too, to show the spread.
per_unit = {}
for d in DEVICES:
    g = units[units["Device"] == d]
    # dp, tis = g["delta_p_kw"].dropna(), g["time_in_state_min"].dropna()
    dp = g["delta_p_kw"].dropna()
    tis = g.groupby("Home")["time_in_state_min"].sum()  # total time each unit was held during the event
    q = lambda s, x: float(s.quantile(x)) if len(s) else np.nan
    per_unit[d] = {"delta_p_kw_avg": float(dp.mean()) if len(dp) else np.nan,
                   "time_in_state_min_avg": float(tis.mean()) if len(tis) else np.nan,
                   "delta_p_kw_median": q(dp, .5), "delta_p_kw_p10": q(dp, .1), "delta_p_kw_p90": q(dp, .9),
                   "time_in_state_min_median": q(tis, .5), "time_in_state_min_p10": q(tis, .1),
                   "time_in_state_min_p90": q(tis, .9),
                   "units_dispatched": int(g["Home"].nunique()), "commands": int(len(g)),
                   "commands_responded": int(len(dp))}
flc_lines = [f"{d}: dCF {d_cf[d]:.4f}, Pmax {P_RATED_KW[d]:g} kW, alpha {ADOPTION_BY_LOAD[d]:.3f} "
             f"({ADOPTION_BY_LOAD[d] * POPULATION:,.0f} units) -> FLC {flc_mw[d]:.3f} MW, FLI {fli_pct[d]:.3f} %"
             for d in DEVICES]


def first_lines(df):
    first = first_responder(df)
    if first is None:
        return ["  No unit responded"]
    return [f"  {first['Device']} in {first['Home']} (command at {first['Command_Time']})",
            f"  Delta_P at response: {first['delta_p_kw']:.3f} kW, response time {first['response_min']:.0f} min, "
            f"time in {STATE}: {first['time_in_state_min']:.1f} min"]


def average_lines(df):
    """Average over every command of each load: Delta_P at response (commands whose unit responded) and time in the
    state (all commands)."""
    lines = []
    for d in DEVICES:
        g = df[df["Device"] == d]
        if g.empty:
            continue
        resp = g.dropna(subset=["delta_p_kw"])
        dp = f"{resp['delta_p_kw'].mean():.3f} kW" if not resp.empty else "n/a"
        lines.append(f"  {d}: {len(g)} commands ({len(resp)} responded), average Delta_P at response {dp}, "
                     f"average time in {STATE}: {g['time_in_state_min'].mean():.1f} min")
    return lines or ["  No commands"]


load_lines = []
for d in DEVICES:
    u = units[units["Device"] == d]
    share = log.loc[in_event, f"Change_{d}_kW"]
    load_lines += [f"{d}: {UNITS[d]} units, {u['Home'].nunique()} dispatched, {len(u)} commands, "
                   f"average {share.mean():.3f} kW, energy {share.sum() * dt_hr:.3f} kWh, "
                   f"dCF (controlled - baseline) {share.mean() / (P_RATED_KW[d] * max(UNITS[d], 1)):.3f}"]

lines = [
    f"FLC Combo {MODE} (level {config['level']}, {config['season']}, {config['wh_type']}) -- Results Summary",
    "=" * 70,
    f"Test: {test_name}",
    f"Fleet size: {N} homes",
    f"Event: {dispatch_t} to {event_end}",
    f"Target: {TARGET_KW} kW (held between {TARGET_KW} and {CEILING_KW:g} kW)",
    f"Loads in dispatch order: {', '.join(DEVICES)}",
    "",
    "--- Timing ---",
    f"Time to reach target: {t_reach:.1f} min after dispatch" if t_reach is not None
    else "Time to reach target: the target was never reached",
    f"Time fleet held at or above target (continuous): {t_hold:.1f} min" if t_hold is not None
    else "Time fleet held at or above target (continuous): n/a",
    f"% of time in band (from first reaching target): {pct_band:.1f}%",
    "",
    f"--- Delivery (service period: {service_start:%H:%M} to {event_end:%H:%M}, {service_min:.0f} min; starts at "
    f"first reaching the target or {RAMP_ALLOWANCE_MIN} min after dispatch, whichever is first) ---",
    f"Delivery ratio (average delivered / target, = CF_delivered): {delivery_ratio:.3f}",
    f"Minimum ratio (lowest delivered / target): {min_ratio:.3f}",
    f"% of service period at or above target: {pct_at_target:.1f}%",
    f"Capped delivery ratio (each minute counted up to the target): {capped_ratio:.3f}",
    "",
    f"--- Fleet {CHANGE_NAME.lower()} (event window) ---",
    f"Average: {change[in_event].mean():.3f} kW",
    f"Minimum: {change[in_event].min():.3f} kW",
    f"Maximum: {change[in_event].max():.3f} kW",
    f"Energy: {event_kwh:.3f} kWh",
    f"Lowest value after the event (rebound): {change[change.index >= event_end].min():.3f} kW",
    "",
    "--- Each load (event window) ---",
    *load_lines,
    "",
    "--- 1st unit to respond ---",
    *first_lines(units),
    "",
    f"--- Average over all units (Delta_P at response, time in {STATE}) ---",
    *average_lines(units),
    "",
    "--- Spread over all commands (median, P10-P90) ---",
    *[f"  {d}: Delta_P at response {per_unit[d]['delta_p_kw_median']:.3f} kW "
      f"(P10-P90 {per_unit[d]['delta_p_kw_p10']:.3f}-{per_unit[d]['delta_p_kw_p90']:.3f}), "
    #   f"time in {STATE} {per_unit[d]['time_in_state_min_median']:.1f} min "
      f"total time in {STATE} per unit {per_unit[d]['time_in_state_min_median']:.1f} min "
      f"(P10-P90 {per_unit[d]['time_in_state_min_p10']:.1f}-{per_unit[d]['time_in_state_min_p90']:.1f})"
      for d in DEVICES],
    "",
    f"--- Capacity factor (P_rated per unit: {', '.join(f'{d} {P_RATED_KW[d]} kW' for d in DEVICES)}) ---",
    f"dCF (controlled - baseline, event window average): {cf_ctrl[in_event].mean():.3f}",
    *[f"CF_baseline {d} (headroom of units able to respond in the baseline, event window average): {cf_base[d]:.3f}"
      for d in DEVICES if not np.isnan(cf_base[d])],
    *([f"WARNING: the availability rule failed {RULE_FAILURES} times in the B script (counted as not able)"]
      if RULE_FAILURES else []),
    "",
    f"--- FLC and FLI, service period (N = {POPULATION:,.0f}, rho = {PARTICIPATION_RATE:g}, "
    f"omega = {REACHABLE_RATE:g}, sigma = {SHIFT_CONFORMANCE:g}) ---",
    f"P_home (whole-home baseline power per home, service-period average): {p_home:.3f} kW",
    *flc_lines,
    f"Total FLC: {flc_total:.3f} MW ({flc_total * service_hr:.3f} MWh over {service_min:.0f} min)",
    f"Total FLI: {fli_total:.3f} %",
    (f"Check: target scaled to alpha x N units ({target_scaled_mw:.3f} MW) x delivery ratio = "
     f"{target_scaled_mw * delivery_ratio:.3f} MW (should equal the FLC)" if len(DEVICES) == 1
     else "Check: target x delivery ratio applies to single-load runs only"),
    "=" * 70,
]
with open(run_file("_summary.txt"), "w") as f:
    f.write("\n".join(lines) + "\n")


# Machine-readable results for the Excel calculator (excel_ochre.py reads this file).
def _num(x):
    return None if x is None or (isinstance(x, float) and np.isnan(x)) else float(x)


results = {
    "test": test_name, "direction": "DEC" if SIGN == 1 else "INC", "mode": MODE,
    "devices": DEVICES, "units_per_load": UNITS, "n_homes": int(N),
    "event_start": str(dispatch_t), "event_end": str(event_end),
    "service_start": str(service_start), "service_min": _num(service_min),
    "target_mw": config.get("target_mw"), "target_kw_sim": _num(TARGET_KW),
    "delivery_ratio": _num(delivery_ratio), "delivery_ratio_capped": _num(capped_ratio),
    "min_ratio": _num(min_ratio), "pct_service_at_target": _num(pct_at_target),
    "time_to_target_min": _num(t_reach), "time_held_min": _num(t_hold),
    "rebound_kw_sim": _num(change[change.index >= event_end].min()),
    "p_home_kw": _num(p_home),
    "flc_mw": {d: _num(v) for d, v in flc_mw.items()}, "flc_mw_total": _num(flc_total),
    "flc_mwh_total": _num(flc_total * service_hr),
    "fli_pct": {d: _num(v) for d, v in fli_pct.items()}, "fli_pct_total": _num(fli_total),
    "dcf": {d: _num(v) for d, v in d_cf.items()},
    "cf_baseline": {d: _num(v) for d, v in cf_base.items()},
    "availability_rule_failures": RULE_FAILURES,
    "p_rated_kw": {d: _num(P_RATED_KW[d]) for d in DEVICES},
    "per_unit": {d: {k: _num(v) if isinstance(v, float) else v for k, v in per_unit[d].items()} for d in DEVICES},
    # Single-load values for the Excel cells (first load in the test)
    "excel": {"reserve_capacity_kw": _num(per_unit[_d0]["delta_p_kw_avg"]),
              "sustain_time_min": _num(per_unit[_d0]["time_in_state_min_avg"]),
              "cf_baseline": _num(cf_base[_d0]), "flc_mw": _num(flc_total), "fli_pct": _num(fli_total),
              "delivery_ratio": _num(delivery_ratio), "delivery_ratio_capped": _num(capped_ratio)},
    "plots_dir": plots_dir,
    "unit_plot": plot_paths[(_d0, "unit")],
    "headroom_plot": plot_paths[(_d0, "headroom")],
    "day_plot": plot_paths[(_d0, "day")],
    "fleet_plot": plot_paths[(_d0, "day")],  # the plot main.py places in Excel when Out_PlotAnchor exists
}
with open(run_file("_results.json"), "w") as f:
    json.dump(results, f, indent=2)
print("\n".join(lines))
print(f"\nSummary, unit metrics and plots saved to {results_dir}")