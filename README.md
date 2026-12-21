# Fuel, Insurance & Indices Updater

A Windows desktop app that collects fuel prices, compulsory car insurance rates and economic indices, then writes the files for the monthly update: text files, Access databases (`.mdb`) and the `par_dlk.dat` / `par_rech.dat` parameter files.

<p align="center">
  <img src="docs/images/fuel.png" alt="Fuel prices screen" width="820">
</p>

## What it does

| Screen | Source | Output |
|---|---|---|
| **Fuel prices** | Paz price list. Self-service 95 from Delekulator, then the Migdal API | Text file, `.mdb`, updated `par_dlk.dat` |
| **Compulsory insurance** | Capital Market Authority site: 37 scenarios (24 private, 10 commercial, 3 special) | Table image, `.mdb`, updated `par_rech.dat` |
| **Indices** | CBS API (11 indices) and US BLS (CPI) | `madadimMMYY.txt` |

- **Waits for the indices:** if CBS hasn't published all 11 indices yet, the app keeps checking every 2 minutes and fetches them as soon as they are all up. A button cancels the wait.
- **Missing values stay empty:** a value that isn't found yet is never copied from an earlier row or invented.
- **Daily check:** fuel and insurance are also checked automatically every morning ([see below](#daily-automatic-check)).

<table>
  <tr>
    <td><img src="docs/images/insurance.png" alt="Compulsory insurance screen"></td>
    <td><img src="docs/images/madadim.png" alt="Indices screen"></td>
  </tr>
</table>

## Logs

Logs appear in a separate **Log window**, not in a console:

- **Opens on failure:** the window opens by itself when a fetch fails, with the reason in a red banner at the top.
- **Opens any time:** the **לוג** button at the bottom of the sidebar opens it whenever you like.
- **Colour-coded:** errors are red, warnings yellow and successful steps green. Lines are in English.
- **Saved to disk:** every run is also written to a daily file, `logs/YYYY-MM-DD.log`, next to the EXE. Files are kept for 30 days.
- **Buttons:** *Open logs folder*, *Copy all* (handy for sending a log on) and *Clear view*.

<p align="center">
  <img src="docs/images/log_window.png" alt="Log window after a failure" width="760">
</p>

## Setup

Requirements: Windows, Python, Google Chrome and Microsoft Access (for the DAO engine that writes `.mdb` files). The daily check also needs Outlook, signed in.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Copy `config_local.example.py` to `config_local.py` and fill in the server paths and email. The file is not tracked; any setting it leaves out comes from `config.py`.

```powershell
python main_app.py
```

Output is written under `BASE_PARAMETERS_PATH` (default `Desktop\parametrsUpdate`), in the `DELEK`, `BituahRechev` and `Madadim` folders.

## Build the EXE

Builds are named by date (`AutoDDMMYY`). Copy the latest spec (`Auto211226V3.spec`), change both `name=` values, then build:

```powershell
.\.venv\Scripts\python.exe -m PyInstaller --noconfirm Auto211226V3.spec
```

The app is in `dist\<name>\`. Keep the whole folder together and point the desktop shortcut to the EXE inside it. Rebuild after every change to the code.

## Daily automatic check

`auto_check.py` runs from Windows Task Scheduler every day at 10:00. It skips days 12–15 of the month, while the monthly release is being prepared.

1. **Compare:** checks the Paz prices and the insurance data against the parameter files on the server.
2. **Update:** if there is new data, it runs the same fetch as the app's buttons.
3. **Publish:** moves the new rows into that month's KNE file in the monthly update folder (`kne_publisher.py`) and updates the dates in `srvfiles.xml` (`srv_updater.py`).
4. **Report:** emails what was done, or the error.

Before any file is replaced it is backed up. If something doesn't match, the check stops and the email says exactly what happened.

```powershell
.\.venv\Scripts\python.exe auto_check.py --check-only --no-email   # check only, no changes
powershell -ExecutionPolicy Bypass -File .\install_schedule.ps1     # register the scheduled task
```

## Project structure

| Path | Purpose |
|---|---|
| `main_app.py` | Desktop interface (CustomTkinter) |
| `app_logging.py` | Log window feed and daily log files |
| `UpdateDelek/` · `BituahRechev/` · `Madadim/` | Fuel, insurance and indices collection |
| `auto_check.py` · `kne_publisher.py` · `srv_updater.py` | Daily check and publishing to the monthly folder |
| `config.py` · `config_local.example.py` | Settings |

**Built with** Python · CustomTkinter · Requests · curl_cffi · Selenium · Beautiful Soup · DAO / pywin32 · Matplotlib · PyInstaller
