# DSP World Stats (Excel & Interactive HTML Dashboard)

Extracts **every statistic, planet vein reserve, and time-series graph ring buffer** from any Dyson Sphere Program (`.dsv`) save file directly into either:

1. **A minimalistic, self-contained HTML telemetry dashboard** (`dsp_stats_to_html.py`) with real item icons, vein icons, and DSP logos extracted directly from `DSPGAME_Data`.
2. **A full-data, chart-equipped Excel workbook** (`dsp_stats_to_excel.py`) containing every summary table and all raw time-series points.

## HTML Dashboard Usage

```bash
./dsp_stats_to_html.py "/path/to/save.dsv" -o dashboard.html
```

Or with defaults (reads Steam `_lastexit_.dsv` and writes `<save_stem>_dashboard.html`):

```bash
uv run --script dsp_stats_to_html.py
```

### Dashboard Features
- **Overview:** KPI cards (Dyson Sphere `GW`, Grid Power `MW`, Research Rate, Universe Matrix, Galaxy Footprint), Science Matrix strip with real game icons, interactive Power Grid & Research charts, Top Items bars, and 1-minute Bottleneck/Surplus spotlight.
- **Production & Items:** Instant search, status filters (`Active`, `Deficit`, `Surplus`, `First Created`), `/min` vs `/sec` toggle, 10h SVG sparklines, and a click-to-open **Item Inspector Drawer** with multi-window graphs and per-planet breakdown.
- **Time-Series Explorer:** Interactive Canvas chart workbench for any item (or item overlay comparison) and any planet/galaxy scope across all 6 windows (`10s`–`100h`), with crosshair tooltips, click-drag zoom, and CSV export.
- **Planets & Power:** Sortable table of all built planets (`Star · Planet`) with click-to-inspect planet power charts and local item tables.
- **Galaxy Veins:** Remaining resource reserves with real vein icons across all explored planets, filterable by rare ores and built/unbuilt status.

## Excel Workbook Usage

```bash
./dsp_stats_to_excel.py "/path/to/save.dsv" -o output.xlsx
```

Generates 19+ sheets: `Dashboard` (with 6 native Excel charts), `Global_Items_Summary`, `Factory_Summary`, `Galaxy_Vein_Summary`, `Galaxy_Planet_Veins`, `Factory_Items_Summary`, `Factory_Power_Summary`, `FirstCreated_IDs`, `Research_History_TS`, `Global_Power_TS`, `Global_KeyItems_10h`, `Global_Items_TS`, `Power_TimeSeries`, `Items_TS_10s`..`Items_TS_100h`, and optional `Kill_*` / `Traffic_*` sheets.

### Shared Module
- `dsp_parser.py` — Shared `.dsv` binary parser, `GalaxyData` vein parser, `PlanetFactory` mapper, and `UnityPy` game icon/logo extractor (cached in `~/.cache/dsp-stat/icons_v1.json`).
