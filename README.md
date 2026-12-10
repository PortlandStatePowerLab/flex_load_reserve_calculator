# Flex Load Reserve Calculator

An Excel calculator that estimates how much **reserve** a fleet of residential flexible loads can provide to the grid, and for how long.
Behind the workbook, the building simulator [OCHRE](https://github.com/NREL/OCHRE) simulates hundreds of Portland-area homes and scales
the response to the population you enter.

- **Loads:** heat pump water heater (HPWH), electric resistance water heater (ERWH), HVAC heat pump, EV charger, clothes dryer, home battery
- **Reserve directions:** **DEC** (loads take in extra power: Load-up / Advanced Load-up) and **INC** (loads shed power: Shed / Critical Peak / Grid Emergency)
- **Main results:** Flex Load Capacity (**FLC**, MW delivered), Flex Load Impact (**FLI**, % of residential demand), delivery ratio, and plots

---

## Requirements

- Windows 10 or 11
- Microsoft Excel (desktop) with macros allowed
- **[Python 3.12.10](https://www.python.org/downloads/release/python-31210/)** (Windows installer, 64-bit), installed before setup.
  On managed PCs this may need approval from your IT support.
- Internet connection for the first setup
- About 7 GB of free disk space (simulation homes + Python packages)

OCHRE and all other Python packages are installed automatically by `Install.bat` - no manual setup needed.

---

## Quick start

1. **Download** this repository: green **Code** button -> **Download ZIP**, then unzip it to a folder of your choice
   (or `git clone` it).
2. **Double-click `Install.bat`** in that folder.
   A progress window checks for Python 3.12.10, creates a `.venv` with OCHRE and the required packages, and downloads
   the simulation homes. First run: about 10-20 minutes. A pop-up tells you when it is done.
   If Python 3.12.10 is missing, setup stops and offers to open the download page; install it and run `Install.bat` again.
3. **Open `FL Reserve Calculator.xlsm`** and click **Enable Content** if Excel asks.

---

## Using the calculator

1. **Type of Flex Load:** pick the load.
2. **Import Flex Load:** choose a device file from `Device XML Templates` (a real product example, or your own copy with edited values).
3. **Simulation inputs:** reserve target (MW), DEC/INC level, season, day type, start time and duration.
4. **Fleet inputs:** population, adoption, participation and reachability.
5. **Reserve to Simulate:** DEC only, INC only, or both (dryer and EV charger: INC only).
6. **Run OCHRE:** pick a results folder. A status window shows progress; results and plots return to the workbook.

All output files (time series, summaries, plots) are saved in a time-stamped folder inside the results folder you picked.
See the **User Manual** for details on every input and result.

---

## What is in this repository

| Path | Contents |
|---|---|
| `FL Reserve Calculator.xlsm` | The calculator |
| `Install.bat` | One-click setup |
| `Code/` | Excel <-> OCHRE link (`main.py`) and setup scripts (`Setup/`) |
| `Combo/` | Simulation and results scripts, Portland weather file |
| `Device XML Templates/` | Device files for each load type |
| `requirements.txt` | Exact Python package versions |

The simulation homes (about 360 MB download) are published as a GitHub Release (`homes-v1`) and are downloaded by `Install.bat`.

---

## Troubleshooting

| Problem | What to do |
|---|---|
| "Windows protected your PC" when starting `Install.bat` | Click **More info -> Run anyway** (shown for files downloaded from the internet). |
| Excel says macros are blocked | Run `Install.bat` again (it unblocks the files), or right-click the workbook -> **Properties** -> tick **Unblock**. |
| "Python 3.12.10 is required but was not found" | Install [Python 3.12.10 (64-bit)](https://www.python.org/downloads/release/python-31210/) (on a company PC, ask IT), then run `Install.bat` again. Other Python versions do not work with this version of the tool. |
| Setup stops during a download | Check the internet connection and run `Install.bat` again - finished steps are skipped. |
| Anything else | See `install.log` in the tool folder, or the Monitor window's **Show output** after a run. |

---

## Acknowledgements

Developed by the Portland State University Power Engineering Lab with funding from the Northwest Energy Efficiency Alliance (NEEA).
Building simulations use OCHRE, developed at the National Renewable Energy Laboratory (NREL).

---

## Contributors

- Othman Murad - reserve calculator (this repository)
- Alex Wardwell - [alex_neea_flex_load_26](https://github.com/PortlandStatePowerLab/alex_neea_flex_load_26)
- Thomas Metzler - [thomas_neea_flex_load_26](https://github.com/PortlandStatePowerLab/thomas_neea_flex_load_26)
