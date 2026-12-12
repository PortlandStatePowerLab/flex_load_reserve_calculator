# =============================================================================
#  Flex Load II: FL Reserve Calculator Setup and Installation
#  Author:  Othman, Portland State University (PSU Power Lab)
#  Advisor: Dr. Robert B. Bass
#
#  Acknowledgments
#  ---------------
#  This work was funded and supported by the Northwest Energy Efficiency
#  Alliance (NEEA) as part of the Flex Load II project.
#
#  Code development and contributions:
#    - Alex Wardwell: Developed the original setup and installation workflow
#                     for deploying the calculator tool from GitHub.
#    - Othman:        Adapted and extended the setup for the Reserve Service
#                     calculator.
##
#  Last updated: December 2026
# =============================================================================
"""FL Reserve Calculator: Excel -> OCHRE (Combo v2 scripts) -> Excel.

Started by the workbook's Run OCHRE button:
    python -u Code\\main.py --workbook "<full path of the .xlsm>"

Same structure as the regulation calculator's main.py:
  1. Restart inside Setup\\monitor.py (the status window, with Stop and Pin to Top).
  2. Prepare the .venv (Setup\\setup_env.py), then restart with the .venv Python.
  3. Ask for a results folder; a timestamped subfolder is created inside it.
  4. Read the Calculator inputs through the named ranges (incl. the DEC/INC level -> OCHRE_LEVEL).
  5. Run Combo B1 -> C1 (DEC) and/or B2 -> C2 (INC), as chosen by ReserveOption.
  6. Write <test>_results.json values to the Out_* names and show the per-unit plots (Calculator R2 / R27).

Progress lines for the monitor:
  OCHRE_OVERALL|<percent>|<stage>   moves the overall bar and sets the status text
  everything else printed by this script or the Combo scripts appears under "Show output".
"""
import argparse
import json
import math
import os
import subprocess
import sys
import time as clock
from datetime import datetime, time
from pathlib import Path

CODE_FOLDER = Path(__file__).resolve().parent
# COMBO_FOLDER = CODE_FOLDER / "Combo"
COMBO_FOLDER = CODE_FOLDER.parent / "Combo"

# Combo scripts per direction: (simulation, results)
SCRIPTS = {
    "DEC": ("Combo_B1_gen_dec_v2.py", "Combo_C1_gen_dec_res_v2.py"),
    "INC": ("Combo_B2_gen_inc_v2.py", "Combo_C2_gen_inc_res_v2.py"),
}

# Calculator!I6 label -> (A1 load key, short name used in folder/test names)
LOADS = {
    "Heat Pump Water Heater": ("HPWH", "HPWH"),
    "Electric Resistance Water Heater": ("ERWH", "ERWH"),
    "HVAC": ("HVAC", "HVAC"),
    "EV Charger": ("EV", "EV"),
    "Dryer": ("DRYER", "Dryer"),
    "Battery": ("BATTERY", "Battery"),
}
ALL_LOAD_KEYS = ("HPWH", "ERWH", "HVAC", "DRYER", "EV", "BATTERY")
INC_ONLY = {"DRYER", "EV"}

# Calculator level dropdowns (In_Level_DEC / In_Level_INC) -> OCHRE_LEVEL read by the B scripts
LEVELS = {
    "DEC": {"load-up": "LOAD", "advanced load-up": "ALU"},
    "INC": {"shed": "SHED", "critical peak": "CP", "grid emergency": "GE"},
}

# Out_* name -> key in the "excel" block of <test>_results.json
OUTPUTS = {
    "Out_ResCap": "reserve_capacity_kw",
    "Out_Sustain": "sustain_time_min",
    "Out_DeliveryRatio": "delivery_ratio_capped",
    "Out_CFbase": "cf_baseline",
    "Out_FLC": "flc_mw",
    "Out_FLI": "fli_pct",
}
# Per-unit power and delta-P plot shown on the Calculator sheet after a run
PLOT_SHEET = "Calculator"
PLOT_CELLS = {"DEC": "R2", "INC": "R27"}   # top-left corner of each plot
PLOT_BOX_IN = (9.0, 5.0)                   # (width, height) in inches; the plot fits inside, keeping its shape


def overall(percent, stage):
    print(f"OCHRE_OVERALL|{max(1, int(percent))}|{stage}", flush=True)


#########################################
# Reading Excel
#########################################

def rng(wb, name):
    return wb.names[name].refers_to_range


def number(value, label, positive=True):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f"{label} must be a number (got {value!r}).")
    if positive and value <= 0:
        raise ValueError(f"{label} must be greater than 0.")
    return float(value)


def fraction(value, label):
    """Rates may be typed as 0.5, 50 or 50% -> 0.5."""
    if isinstance(value, str):
        value = value.strip().rstrip("%")
        value = float(value) / 100 if value else None
    value = number(value, label)
    value = value / 100 if value > 1 else value
    if value > 1:
        raise ValueError(f"{label} must be between 0 and 100%.")
    return value


def clock_text(value):
    """Excel time (fraction of a day, datetime or '17:00') -> 'HH:MM'."""
    if isinstance(value, datetime):
        value = value.time()
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, (int, float)) and not isinstance(value, bool) and 0 <= value < 1:
        minutes = round(value * 1440) % 1440
        return f"{minutes // 60:02d}:{minutes % 60:02d}"
    if isinstance(value, str):
        for pattern in ("%H:%M", "%I:%M %p"):
            try:
                return datetime.strptime(value.strip(), pattern).strftime("%H:%M")
            except ValueError:
                pass
    raise ValueError("Start time (In_Start) must be a clock time such as 14:00.")


def load_value(cell_value, number_format):
    """One K9:K17 value -> the text A1 expects (percent cells sent as 0-100)."""
    if isinstance(cell_value, str):
        return cell_value.strip().replace("%", "").replace("–", "-")
    if isinstance(cell_value, bool):
        raise ValueError(f"Load parameter value {cell_value!r} is not a number.")
    if "%" in str(number_format or ""):
        cell_value *= 100
    return f"{cell_value:g}"


def read_inputs(wb):
    label = str(rng(wb, "In_LoadType").value or "").strip()
    if label == "Generic":
        raise ValueError("Generic loads use your own values; there is nothing to simulate.")
    if label not in LOADS:
        raise ValueError(f"Choose a flex load type in Calculator!I6 (got {label!r}).")
    load_key, short = LOADS[label]

    option = int(number(rng(wb, "ReserveOption").value, "Reserve option (ReserveOption)"))
    directions = {1: ["DEC"], 2: ["INC"], 3: ["DEC", "INC"]}.get(option)
    if directions is None:
        raise ValueError("ReserveOption must be 1 (DEC), 2 (INC) or 3 (both).")
    if load_key in INC_ONLY:
        directions = ["INC"]

    levels = {}
    for direction in directions:
        choice = str(rng(wb, f"In_Level_{direction}").value or "").strip()
        level = LEVELS[direction].get(choice.lower().replace("\u2011", "-"))
        if level is None:
            raise ValueError(f"Choose the {direction} reserve level in Calculator (In_Level_{direction}); "
                             f"got {choice!r}.")
        levels[direction] = (choice, level)

    names = rng(wb, "In_Variables").value
    cells = rng(wb, "In_Values")
    params = {}
    for name, cell in zip(names, cells):
        if name in (None, "", 0) or cell.value in (None, ""):
            continue
        params[str(name).strip()] = load_value(cell.value, cell.number_format)
    if not params:
        raise ValueError("No load parameters found in K9:K17. Import the flex load XML first.")

    season = str(rng(wb, "In_Season").value or "").strip().lower()
    day_type = str(rng(wb, "In_DayType").value or "").strip().lower()
    if season not in ("summer", "winter"):
        raise ValueError(f"Choose a season (Summer or Winter) in Calculator (In_Season); got {season!r}.")
    if day_type not in ("weekday", "weekend"):
        raise ValueError(f"Choose a day type (Weekday or Weekend) in Calculator (In_DayType); got {day_type!r}.")

    # sigma = rng(wb, "In_Sigma").value
    try:
        sigma = rng(wb, "In_Sigma").value
    except Exception:
        sigma = None  # no In_Sigma name in the workbook: shift conformance = 1
    
    return {
        "label": label, "load_key": load_key, "short": short, "directions": directions, "levels": levels,
        "device_name": str(rng(wb, "In_DeviceName").value or "").strip(),
        "params": params, "season": season, "day_type": day_type,
        "start": clock_text(rng(wb, "In_Start").value),
        "duration_hr": number(rng(wb, "In_Duration_min").value, "Duration (In_Duration_min)") / 60,
        "target_mw": number(rng(wb, "In_Target_MW").value, "Reserve target (In_Target_MW)"),
        "population": number(rng(wb, "In_Population").value, "Population (In_Population)"),
        "adoption": fraction(rng(wb, "In_Adoption").value, "Adoption rate (In_Adoption)"),
        "participation": fraction(rng(wb, "In_Participation").value, "Participation rate (In_Participation)"),
        "reachable": fraction(rng(wb, "In_Reachable").value, "Reachability (In_Reachable)"),
        # "sigma": 1.0 if sigma in (None, "") else fraction(sigma, "Shift conformance (In_Sigma)"),
        "sigma": fraction(sigma, "Shift conformance (In_Sigma)")
                 if isinstance(sigma, (int, float)) and not isinstance(sigma, bool) else 1.0,
    }


#########################################
# Running the Combo scripts
#########################################

def ochre_env(inputs, results_root, test_name, direction):
    env = dict(os.environ)
    for key in [k for k in env if k.startswith("OCHRE_")]:
        del env[key]  # start clean: no leftovers from an earlier run or a user setting
    for key in ALL_LOAD_KEYS:
        env[f"OCHRE_{key}"] = "ON" if key == inputs["load_key"] else "OFF"
    for name, value in inputs["params"].items():
        env[f"OCHRE_{inputs['load_key']}_{name}"] = value
    env.update({
        "OCHRE_LEVEL": inputs["levels"][direction][1],
        "OCHRE_SEASON": inputs["season"],
        "OCHRE_DAY_TYPE": inputs["day_type"],
        "OCHRE_DISPATCH_TIME": inputs["start"],
        "OCHRE_DURATION_HR": f"{inputs['duration_hr']:g}",
        "OCHRE_TARGET_MW": f"{inputs['target_mw']:g}",
        "OCHRE_POPULATION": f"{inputs['population']:g}",
        "OCHRE_ADOPTION": f"{inputs['adoption']:g}",
        "OCHRE_PARTICIPATION_RATE": f"{inputs['participation']:g}",
        "OCHRE_REACHABLE_RATE": f"{inputs['reachable']:g}",
        "OCHRE_SHIFT_CONFORMANCE": f"{inputs['sigma']:g}",
        "OCHRE_RESULTS_ROOT": str(results_root),
        "OCHRE_FILENAME": test_name,
        "PYTHONUNBUFFERED": "1",
    })
    #env["OCHRE_N_HOMES"] = "50"  # TEST ONLY - delete after testing
    return env


def run_combo(script, env):
    path = COMBO_FOLDER / script
    if not path.is_file():
        raise RuntimeError(f"Combo script not found: {path}")
    # Each script runs in its own process, so Combo_A1_adjust_inputs is re-imported with this run's settings.
    subprocess.run([sys.executable, "-u", str(path)], env=env, cwd=COMBO_FOLDER, check=True)


#########################################
# Writing Excel
#########################################

def write_with_retry(action, tries=30):
    """Excel refuses writes while a cell is being edited; retry for up to ~1 minute."""
    for attempt in range(tries):
        try:
            return action()
        except Exception:
            if attempt == tries - 1:
                raise
            clock.sleep(2)


def set_status(wb, text):
    try:
        write_with_retry(lambda: setattr(rng(wb, "Run_Status"), "value", text), tries=3)
    except Exception:
        pass  # the status cell is a convenience; never stop the run for it
    print(f"Status: {text}", flush=True)


def write_outputs(wb, results, skipped, target_mw):
    def write():
        for direction in ("DEC", "INC"):
            excel = results.get(direction, {}).get("excel", {})
            for name, key in OUTPUTS.items():
               #value = "N/A" if direction in skipped else excel.get(key)
                value = "N/A" if direction in skipped else excel.get(key)
                if name == "Out_DeliveryRatio" and value != "N/A" and excel.get("flc_mw") is not None:
                    value = excel["flc_mw"] / target_mw   # delivery ratio = FLC / requested reserve
                rng(wb, f"{name}_{direction}").value = value
    write_with_retry(write)


def find_unit_plot(results_root, test_name, result):
    """The per-unit power and delta-P plot written by C1/C2 for one direction (None if missing)."""
    path = result.get("unit_plot")
    if path and Path(path).is_file():
        return path
    hits = sorted((Path(results_root) / test_name).glob("*per_unit_plot_avg.png"))
    return str(hits[0]) if hits else None


def plot_size(path):
    """Width and height in points that fit PLOT_BOX_IN without stretching the image."""
    from PIL import Image
    with Image.open(path) as img:
        w_px, h_px = img.size
    box_w, box_h = PLOT_BOX_IN[0] * 72, PLOT_BOX_IN[1] * 72
    scale = min(box_w / w_px, box_h / h_px)
    return w_px * scale, h_px * scale


def insert_plots(wb, results, results_root, short):
    """Show each direction's per-unit plot on the Calculator sheet (DEC at R2, INC at R27)."""
    sheet = wb.sheets[PLOT_SHEET]
    for direction, cell_address in PLOT_CELLS.items():
        name = f"OCHRE_Plot_{direction}"
        path = None
        if direction in results:
            path = find_unit_plot(results_root, f"{short}_{direction}", results[direction])

        def place():
            if name in [p.name for p in sheet.pictures]:
                sheet.pictures[name].delete()          # remove the previous run's plot
            if path:
                cell = sheet.range(cell_address)
                width, height = plot_size(path)
                sheet.pictures.add(path, name=name, left=cell.left, top=cell.top, width=width, height=height)
                outline = sheet.shapes[name].api.Line     # 1 pt black border around the plot
                outline.Visible = True
                outline.ForeColor.RGB = 0                 # black
                outline.Weight = 1                        # points
                
        write_with_retry(place)
        if direction in results and not path:
            print(f"{direction}: per-unit plot not found in the results folder; nothing placed at {cell_address}.")


#########################################
# Main (same start-up chain as the regulation calculator)
#########################################

def results_subfolder(parent, short):
    folder = Path(parent) / f"Reserve_{short}_{datetime.now():%Y%m%d_%H%M}"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def simulate(wb, results_parent):
    inputs = read_inputs(wb)
    results_root = results_subfolder(results_parent, inputs["short"])
    write_with_retry(lambda: setattr(rng(wb, "Run_Folder"), "value", str(results_root)))
    print(f"Load: {inputs['label']} {inputs['device_name']}".rstrip())
    levels_text = " and ".join(f"{d} {inputs['levels'][d][0]}" for d in inputs["directions"])
    print(f"Reserve: {levels_text}, target {inputs['target_mw']:g} MW, "
          f"{inputs['season']} {inputs['day_type']} {inputs['start']} for {inputs['duration_hr'] * 60:g} min")
    print(f"Results folder: {results_root}", flush=True)
    print(f"OCHRE_PLAN|{','.join(inputs['directions'])}", flush=True)

    skipped = {"DEC", "INC"} - set(inputs["directions"])
    share = 96 / len(inputs["directions"])
    results = {}
    for i, direction in enumerate(inputs["directions"]):
        test_name = f"{inputs['short']}_{direction}"
        env = ochre_env(inputs, results_root, test_name, direction)
        b_script, c_script = SCRIPTS[direction]
        start = 1 + i * share

        overall(start, f"{direction}: simulating the fleet (baseline and controlled)...")
        set_status(wb, f"Running {direction} simulation...")
        run_combo(b_script, env)

        overall(start + share * 0.92, f"{direction}: calculating results...")
        run_combo(c_script, env)

        results_file = results_root / test_name / f"{test_name}_results.json"
        if not results_file.is_file():
            raise RuntimeError(f"{c_script} did not write {results_file}")
        results[direction] = json.loads(results_file.read_text(encoding="utf-8"))

    overall(97, "Writing results to Excel...")
    write_outputs(wb, results, skipped, inputs["target_mw"])
    insert_plots(wb, results, results_root, inputs["short"])
    set_status(wb, f"Done {datetime.now():%Y-%m-%d %H:%M}")
    print(json.dumps({d: r.get("excel") for d, r in results.items()}, indent=2), flush=True)


def main():
    from Setup import setup_env

    parser = argparse.ArgumentParser(description="Run the FL Reserve Calculator simulation")
    parser.add_argument("--workbook", help="Excel workbook to read")
    parser.add_argument("--output-folder", help="Existing folder for the results; prompts when omitted")
    parser.add_argument("--inside-monitor", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--environment-ready", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()

    # 1. Restart inside the status window.
    if not args.inside_monitor:
        monitor_script = CODE_FOLDER / "Setup" / "monitor.py"
        command = [sys.executable, "-u", str(monitor_script),
                   "--py_exe", sys.executable, "--script", str(Path(__file__).resolve()),
                   "--script-args", "--inside-monitor", *sys.argv[1:]]
        subprocess.run(command, check=True, cwd=setup_env.PROJECT_FOLDER)
        return

    if not args.workbook:
        from tkinter import Tk
        from tkinter.filedialog import askopenfilename
        dialog = Tk()
        dialog.withdraw()
        try:
            args.workbook = askopenfilename(
                title="Select the FL Reserve Calculator workbook", parent=dialog,
                initialdir=setup_env.PROJECT_FOLDER, filetypes=[("Excel workbooks", "*.xlsm *.xlsx")])
        finally:
            dialog.destroy()
        if not args.workbook:
            raise RuntimeError("No workbook selected; simulation cancelled.")

    # 2. Prepare the .venv, then restart with its Python.
    if not args.environment_ready:
        python_venv = setup_env.prepare_environment()
        command = [str(python_venv), "-u", str(Path(__file__).resolve()),
                   "--environment-ready", "--inside-monitor",
                   "--workbook", str(Path(args.workbook).resolve())]
        if args.output_folder:
            command.extend(["--output-folder", args.output_folder])
        subprocess.run(command, check=True, cwd=setup_env.PROJECT_FOLDER)
        return

    # 3-6. Results folder, inputs, simulation, outputs.
    import xlwings as xw
    wb = xw.Book(args.workbook)
    try:
        overall(1, "Choose a results folder...")
        results_parent = setup_env.resolve_results_folder(args.output_folder)
        simulate(wb, results_parent)
    except BaseException as error:
        set_status(wb, f"Failed: {error}"[:250])
        raise


if __name__ == "__main__":
    main()