# DSP World Stats to Excel

Extracts **every single statistic and time-series graph point** from any Dyson Sphere Program (`.dsv`) save file into a formatted, chart-equipped multi-sheet Excel workbook (`.xlsx`) without launching the game.

## Usage

Run directly (automatically resolves `xlsxwriter` via `uv`):

```bash
./dsp_stats_to_excel.py "/path/to/save.dsv" -o output.xlsx
```

Or with defaults (reads Steam `_lastexit_.dsv` and writes `<save_stem>_all_statistics.xlsx` in the current directory):

```bash
uv run --script dsp_stats_to_excel.py
```

### Options

- `save_file`: Path to any `.dsv` file (optional; defaults to Steam's `_lastexit_.dsv`).
- `-o, --output`: Output `.xlsx` path (optional; defaults to `<save_stem>_all_statistics.xlsx`).
- `--game-dir`: Path to the Dyson Sphere Program installation folder for mapping item IDs to English names.

## Sheets Generated

1. **`Dashboard`** — Executive KPI summary cards (world profile, power & research snapshot, science matrix rates, remaining galaxy vein reserves) + **6 native Excel charts** (Top 15 Items, Science Matrix Rates, Power 1h, Power 100h, Research Hash Rate 5m, Universe Matrix & Solar Sails 10h).
2. **`Global_Items_Summary`** — Galaxy-wide production, consumption, `/min` rates, net balances (green/red formatted), and flags across all 7 windows (`10s`..`All-Time`).
3. **`Factory_Summary`** — Per-factory summary mapped to `PlanetID` (`Star · Planet`, `Starter` / `Gas Giant`), energy consumption (`TJ` / `GWh`), 1-min power (`MW`), and grid load `%`.
4. **`Galaxy_Vein_Summary`** & **`Galaxy_Planet_Veins`** — Remaining resource vein reserves across all explored planets (`GalaxyData`).
5. **`Factory_Items_Summary`** — Every `(FactoryIndex, PlanetID, ItemID)` row with `/min` rates, all 14 totals, net balance, and all 12 ring-buffer cursors.
6. **`Factory_Power_Summary`** — Every `(FactoryIndex, PlanetID, PowerCategory)` row with 1-min `MW`, all-time `GWh`, all 7 energy totals (`J`), and all 6 cursors.
7. **`FirstCreated_IDs`** — Items in order of first creation.
8. **`Research_History_TS`** — `tech_hashed_history` samples (`300` entries).
9. **`Global_Power_TS`** & **`Global_KeyItems_10h`** — Rolled-up galaxy-wide power (`3,600` rows across 6 windows) and key items (`10h` window).
10. **`Global_Items_TS`** — Every tracked item rolled up galaxy-wide across all 6 windows (`600` points each, unpruned).
11. **`Power_TimeSeries`** — Complete unpruned per-factory power ring buffers (`Energy_J`, `AvgPower_MW`, `SecondsAgo` / `MinutesAgo` / `HoursAgo`).
12. **`Items_TS_10s`**, **`Items_TS_1m`**, **`Items_TS_10m`**, **`Items_TS_1h`**, **`Items_TS_10h`**, **`Items_TS_100h`** — Complete unpruned per-factory item production & consumption ring buffers (`Produced`, `Consumed`, `Prod_Rate_PerMin`, `Cons_Rate_PerMin`), auto-chunked if any sheet exceeds Excel's 1,048,576-row limit.
13. **`Kill_Summary` / `Kill_TimeSeries`** & **`Traffic_Summary` / `Traffic_TimeSeries`** — Automatically included whenever the save contains active kill or traffic entries.
