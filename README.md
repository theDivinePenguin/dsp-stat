# DSP World Stats to Excel

Extracts **all** statistics and time-series graph ring buffers from any Dyson Sphere Program (`.dsv`) save file directly into a multi-sheet Excel workbook (`.xlsx`) without launching the game.

## Usage

Run directly (automatically handles the `xlsxwriter` dependency via `uv`):

```bash
./dsp_stats_to_excel.py "/path/to/save.dsv" -o output.xlsx
```

Or with defaults (reads `_lastexit_.dsv` and writes `<save_stem>_all_statistics.xlsx` in the current directory):

```bash
uv run --script dsp_stats_to_excel.py
```

### Options

- `save_file`: Path to any `.dsv` file (optional; defaults to Steam's `_lastexit_.dsv`).
- `-o, --output`: Output `.xlsx` path (optional; defaults to `<save_stem>_all_statistics.xlsx`).
- `--game-dir`: Path to Dyson Sphere Program install folder for mapping item IDs to English names.

## Sheets Generated

- `Overview` — World metadata, seed, playtime, game version, Dyson sphere tick generation, and totals.
- `Global_Items_Summary` — Galaxy-wide totals across all 7 windows (`10s`..`All-Time`).
- `Factory_Summary` — Per-factory tracked counts, energy consumption, and power totals.
- `Factory_Items_Summary` — Every `(FactoryIndex, ItemID)` row with all 14 totals and 12 ring-buffer cursors.
- `Factory_Power_Summary` — Every `(FactoryIndex, PowerCategory)` row with all 7 totals and 6 cursors.
- `FirstCreated_IDs` — Items in order of first creation.
- `Research_History_TS` — `tech_hashed_history` samples (`300` entries).
- `Power_TimeSeries` — Chronologically unrolled `PowerStat` ring-buffer samples (`Energy_J`, `AvgPower_MW`).
- `Items_TS_10s`, `Items_TS_1m`, `Items_TS_10m`, `Items_TS_1h`, `Items_TS_10h`, `Items_TS_100h` — Chronologically unrolled `ProductStat` ring-buffer samples split by window (auto-chunked if any sheet exceeds Excel's 1,048,576-row limit).
- `Kill_Summary` / `Kill_TimeSeries` and `Traffic_Summary` / `Traffic_TimeSeries` — Automatically included whenever the save contains active kill or traffic statistics.

