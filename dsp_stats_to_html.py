#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["UnityPy>=1.20", "pillow>=10.0"]
# ///
"""Generate a minimalistic, feature-rich self-contained HTML dashboard from any DSP (.dsv) save file."""

from __future__ import annotations

import argparse
import html
import json
import os
from collections import defaultdict
from typing import Any

from dsp_parser import (
    DEFAULT_GAME_DIR,
    DEFAULT_SAVE_PATH,
    POWER_CAT_LABELS,
    SCIENCE_IDS,
    VEIN_TYPES,
    WINDOWS,
    extract_game_icons,
    format_planet_label,
    load_item_metadata,
    parse_save_stats,
    unroll_ring,
)


def compact_series(arr: list[int | float]) -> list[int | float] | None:
    """Return None if all elements are zero so idle windows take zero payload space."""
    return arr if any(arr) else None


def build_payload(parsed: dict[str, Any], id_to_name: dict[int, str], icons: dict[str, Any]) -> dict[str, Any]:
    """Build a compact JSON payload containing all world, factory, vein, item, and time-series data."""
    meta = parsed["meta"]
    factories = parsed["factories"]
    galaxy_planets = parsed["galaxy_planets"]
    first_create_ids = list(parsed["first_create_ids"])
    nonzero_favs = {v for _, v in parsed["nonzero_favs"]}
    fc_set = set(first_create_ids)

    # Global items summary + rolled-up TS
    global_items_totals: dict[int, list[int]] = defaultdict(lambda: [0] * 14)
    global_fac_cnt: dict[int, int] = defaultdict(int)
    for fac in factories:
        for iid, _, _, tot in fac["products"]:
            global_fac_cnt[iid] += 1
            for j in range(min(len(tot), 14)):
                global_items_totals[iid][j] += tot[j]

    sorted_item_ids = [iid for iid, _ in sorted(global_items_totals.items(), key=lambda kv: kv[1][6], reverse=True)]

    # Build item catalog
    items_meta: dict[str, Any] = {}
    for iid in sorted_item_ids:
        t = global_items_totals[iid]
        items_meta[str(iid)] = {
            "id": iid,
            "name": id_to_name.get(iid, f"Item {iid}"),
            "facCount": global_fac_cnt[iid],
            "tot": t,
            "first": iid in fc_set,
            "fav": iid in nonzero_favs,
        }

    # Global item TS: { itemId: [ [prod600|null, cons600|null] for 6 windows ] }
    global_items_ts: dict[str, list[list[list[int] | None]]] = {}
    for iid in sorted_item_ids:
        global_items_ts[str(iid)] = [[None, None] for _ in range(len(WINDOWS))]

    # Per-factory item summaries + TS
    factory_items: list[dict[str, Any]] = []
    factory_items_ts: dict[str, list[list[list[int] | None]]] = {}

    for fac in factories:
        fi = fac["fi"]
        for iid, cnt, cursors, tot in fac["products"]:
            t14 = list(tot[:14])
            factory_items.append({
                "fi": fi,
                "id": iid,
                "tot": t14,
            })
            win_list: list[list[list[int] | None]] = []
            for w_idx in range(len(WINDOWS)):
                p_arr = unroll_ring(cnt, cursors[w_idx], w_idx * 600, 600)
                c_arr = unroll_ring(cnt, cursors[6 + w_idx], 3600 + w_idx * 600, 600)
                win_list.append([compact_series(p_arr), compact_series(c_arr)])
                # Accumulate into global TS
                g_slot = global_items_ts[str(iid)][w_idx]
                if any(p_arr):
                    if g_slot[0] is None:
                        g_slot[0] = list(p_arr)
                    else:
                        gp = g_slot[0]
                        for k in range(600):
                            gp[k] += p_arr[k]
                if any(c_arr):
                    if g_slot[1] is None:
                        g_slot[1] = list(c_arr)
                    else:
                        gc = g_slot[1]
                        for k in range(600):
                            gc[k] += c_arr[k]
            factory_items_ts[f"{fi}:{iid}"] = win_list

    # Power summaries + Global & Per-Factory Power TS (stored in MW rounded to 3 decimals for clean JS display)
    global_power_ts: list[list[list[float] | None]] = [[None] * 6 for _ in range(len(WINDOWS))]
    factories_out: list[dict[str, Any]] = []
    factory_power_ts: dict[str, list[list[list[float] | None]]] = {}

    for fac in factories:
        fi = fac["fi"]
        pow_summary = {}
        fac_pts: list[list[list[float] | None]] = [[None] * 6 for _ in range(len(WINDOWS))]
        for pi, eng, pcursors, ptot in fac["powers"]:
            pow_summary[str(pi)] = list(ptot[:7])
            if pi < 6:
                for w_idx, (_, bucket_sec) in enumerate(WINDOWS):
                    raw_arr = unroll_ring(eng, pcursors[w_idx], w_idx * 600, 600)
                    if any(raw_arr):
                        scale_mw = 1.0 / (bucket_sec * 1e6)
                        mw_arr = [round(v * scale_mw, 3) for v in raw_arr]
                        fac_pts[w_idx][pi] = mw_arr
                        if global_power_ts[w_idx][pi] is None:
                            global_power_ts[w_idx][pi] = list(mw_arr)
                        else:
                            g_pw = global_power_ts[w_idx][pi]
                            for k in range(600):
                                g_pw[k] = round(g_pw[k] + mw_arr[k], 3)
        factory_power_ts[str(fi)] = fac_pts
        factories_out.append({
            "fi": fi,
            "pid": fac["pid"],
            "label": fac["planet_label"],
            "isGas": fac["is_gas"],
            "itemCount": len(fac["products"]),
            "eConsJ": fac["energy_consumption"],
            "pow": pow_summary,
        })

    # Galaxy Veins
    fac_pid_map = {f["pid"]: (f["fi"] == 0, f["is_gas"], f["fi"]) for f in factories if f["pid"]}
    global_veins: dict[str, int] = defaultdict(int)
    vein_planet_cnt: dict[str, int] = defaultdict(int)
    planets_out = []
    for gp in galaxy_planets:
        pid = gp["pid"]
        is_st, is_g, built_fi = fac_pid_map.get(pid, (False, None, None))
        v_dict = {str(vt): amt for vt, amt in gp["veins"].items() if amt > 0}
        for vt_s, amt in v_dict.items():
            global_veins[vt_s] += amt
            vein_planet_cnt[vt_s] += 1
        planets_out.append({
            "pid": pid,
            "star": pid // 100,
            "orbit": pid % 100,
            "label": format_planet_label(pid, is_g, is_starter=is_st),
            "builtFi": built_fi,
            "land": round(gp["land"], 4),
            "groups": gp["vein_groups"],
            "veins": v_dict,
        })

    return {
        "meta": meta,
        "windows": [{"name": n, "bucketSec": s} for n, s in WINDOWS],
        "scienceIds": SCIENCE_IDS,
        "powerCats": {str(k): v for k, v in POWER_CAT_LABELS.items()},
        "veinTypes": {str(k): v for k, v in VEIN_TYPES.items()},
        "icons": icons,
        "techHashes": list(parsed["tech_hashes"]),
        "firstCreated": first_create_ids,
        "itemOrder": sorted_item_ids,
        "items": items_meta,
        "globalItemsTS": global_items_ts,
        "factories": factories_out,
        "factoryItems": factory_items,
        "factoryItemsTS": factory_items_ts,
        "globalPowerTS": global_power_ts,
        "factoryPowerTS": factory_power_ts,
        "globalVeins": dict(global_veins),
        "veinPlanetCount": dict(vein_planet_cnt),
        "galaxyPlanets": planets_out,
        "killCount": len(parsed["kill_rows"]),
        "trafficCount": len(parsed["traffic_rows"]),
    }


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>__TITLE__ — DSP World Telemetry</title>
<style>
  :root {
    --bg: #090b0f;
    --surface: #10141b;
    --surface-2: #161b24;
    --surface-3: #1d2430;
    --border: rgba(255, 255, 255, 0.08);
    --border-strong: rgba(255, 255, 255, 0.16);
    --text: #e6edf3;
    --text-dim: #8b949e;
    --text-faint: #586069;
    --cyan: #38bdf8;
    --amber: #f59e0b;
    --emerald: #34d399;
    --rose: #fb7185;
    --violet: #a78bfa;
    --mono: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
    --sans: Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
  }
  * { box-sizing: border-box; }
  html, body {
    margin: 0; padding: 0;
    background: var(--bg); color: var(--text);
    font-family: var(--sans); font-size: 13px; line-height: 1.5;
    -webkit-font-smoothing: antialiased;
  }
  ::-webkit-scrollbar { width: 8px; height: 8px; }
  ::-webkit-scrollbar-track { background: var(--bg); }
  ::-webkit-scrollbar-thumb { background: #262e3d; border-radius: 4px; }

  .app { max-width: 1520px; margin: 0 auto; padding: 0 24px 64px; }

  /* Topbar */
  .topbar {
    position: sticky; top: 0; z-index: 40;
    background: rgba(9, 11, 15, 0.88);
    backdrop-filter: blur(12px);
    border-bottom: 1px solid var(--border);
    margin: 0 -24px 24px; padding: 12px 24px;
  }
  .topbar-inner {
    max-width: 1472px; margin: 0 auto;
    display: flex; align-items: center; justify-content: space-between; gap: 16px; flex-wrap: wrap;
  }
  .brand { display: flex; align-items: center; gap: 12px; }
  .brand img.emblem { width: 32px; height: 32px; border-radius: 6px; object-fit: contain; }
  .brand img.wordmark { height: 22px; object-fit: contain; opacity: 0.92; }
  .world-pill {
    display: inline-flex; align-items: center; gap: 8px;
    padding: 4px 10px; border-radius: 6px;
    background: var(--surface-2); border: 1px solid var(--border);
    font-size: 12px; color: var(--text-dim);
  }
  .world-pill strong { color: var(--text); font-weight: 600; }
  .mono { font-family: var(--mono); font-variant-numeric: tabular-nums; }

  /* Tabs */
  .nav { display: flex; align-items: center; gap: 4px; flex-wrap: wrap; }
  .nav-btn {
    background: transparent; border: 1px solid transparent; color: var(--text-dim);
    padding: 6px 12px; border-radius: 6px; cursor: pointer; font-size: 12.5px; font-weight: 500;
    transition: all 0.12s ease;
  }
  .nav-btn:hover { color: var(--text); background: var(--surface); }
  .nav-btn.active {
    color: var(--text); background: var(--surface-2);
    border-color: var(--border-strong);
  }

  /* Layout primitives */
  .view { display: none; }
  .view.active { display: block; animation: fadeIn 0.14s ease; }
  @keyframes fadeIn { from { opacity: 0; transform: translateY(2px); } to { opacity: 1; transform: none; } }

  .kpi-grid {
    display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 12px; margin-bottom: 20px;
  }
  .card {
    background: var(--surface); border: 1px solid var(--border);
    border-radius: 10px; padding: 16px;
  }
  .card-sm { padding: 14px 16px; }
  .kpi-label { font-size: 11px; text-transform: uppercase; letter-spacing: 0.06em; color: var(--text-dim); margin-bottom: 6px; }
  .kpi-val { font-size: 22px; font-weight: 600; font-family: var(--mono); font-variant-numeric: tabular-nums; letter-spacing: -0.02em; }
  .kpi-sub { font-size: 11.5px; color: var(--text-dim); margin-top: 4px; font-family: var(--mono); }

  .sec-head {
    display: flex; align-items: center; justify-content: space-between; gap: 12px;
    margin-bottom: 12px; flex-wrap: wrap;
  }
  .sec-title { font-size: 13px; font-weight: 600; color: var(--text); letter-spacing: -0.01em; }
  .sec-sub { font-size: 11.5px; color: var(--text-dim); }

  .grid-2 { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 16px; margin-bottom: 16px; }
  @media (max-width: 1024px) { .grid-2 { grid-template-columns: 1fr; } }

  /* Science strip */
  .sci-grid {
    display: grid; grid-template-columns: repeat(auto-fit, minmax(195px, 1fr));
    gap: 10px; margin-bottom: 20px;
  }
  .sci-card {
    background: var(--surface); border: 1px solid var(--border); border-radius: 10px;
    padding: 12px 14px; display: flex; flex-direction: column; gap: 8px;
    cursor: pointer; transition: border-color 0.12s;
  }
  .sci-card:hover { border-color: var(--border-strong); }
  .sci-top { display: flex; align-items: center; gap: 10px; }
  .sci-top img { width: 28px; height: 28px; object-fit: contain; }
  .sci-name { font-size: 12px; font-weight: 500; color: var(--text); line-height: 1.2; }
  .sci-rates { display: flex; justify-content: space-between; font-family: var(--mono); font-size: 12px; }
  .bar-track { height: 4px; background: var(--surface-3); border-radius: 2px; overflow: hidden; }
  .bar-fill { height: 100%; border-radius: 2px; }

  /* Controls & Inputs */
  .controls { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; margin-bottom: 14px; }
  .input, .select {
    background: var(--surface); border: 1px solid var(--border); color: var(--text);
    border-radius: 7px; padding: 7px 11px; font-size: 12.5px; outline: none;
    font-family: var(--sans);
  }
  .input:focus, .select:focus { border-color: var(--cyan); }
  .input-search { min-width: 240px; flex: 1; max-width: 360px; }

  .seg {
    display: inline-flex; background: var(--surface); border: 1px solid var(--border);
    border-radius: 7px; padding: 2px; gap: 2px;
  }
  .seg-btn {
    background: transparent; border: none; color: var(--text-dim);
    padding: 4px 10px; border-radius: 5px; font-size: 12px; cursor: pointer; font-weight: 500;
  }
  .seg-btn:hover { color: var(--text); }
  .seg-btn.active { background: var(--surface-3); color: var(--text); }

  .btn {
    background: var(--surface-2); border: 1px solid var(--border); color: var(--text);
    padding: 6px 12px; border-radius: 7px; font-size: 12px; cursor: pointer; font-weight: 500;
  }
  .btn:hover { border-color: var(--border-strong); background: var(--surface-3); }

  /* Tables */
  .table-wrap {
    background: var(--surface); border: 1px solid var(--border);
    border-radius: 10px; overflow: auto; max-height: 70vh;
  }
  table { width: 100%; border-collapse: collapse; font-size: 12.5px; }
  th {
    position: sticky; top: 0; z-index: 5;
    background: var(--surface-2); color: var(--text-dim);
    font-size: 11px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.04em;
    text-align: left; padding: 10px 12px; border-bottom: 1px solid var(--border);
    cursor: pointer; user-select: none; white-space: nowrap;
  }
  th:hover { color: var(--text); }
  th.num, td.num { text-align: right; font-family: var(--mono); font-variant-numeric: tabular-nums; }
  td {
    padding: 8px 12px; border-bottom: 1px solid var(--border);
    white-space: nowrap; color: var(--text);
  }
  tr:last-child td { border-bottom: none; }
  tbody tr { transition: background 0.08s; }
  tbody tr.clickable { cursor: pointer; }
  tbody tr:hover { background: rgba(255, 255, 255, 0.03); }

  .item-cell { display: flex; align-items: center; gap: 9px; }
  .item-cell img { width: 22px; height: 22px; object-fit: contain; flex-shrink: 0; }
  .badge {
    display: inline-block; padding: 1px 6px; border-radius: 4px;
    font-size: 10.5px; font-weight: 500; font-family: var(--mono);
    background: var(--surface-3); color: var(--text-dim); border: 1px solid var(--border);
  }
  .badge-cyan { color: var(--cyan); border-color: rgba(56, 189, 248, 0.25); background: rgba(56, 189, 248, 0.08); }
  .badge-amber { color: var(--amber); border-color: rgba(245, 158, 11, 0.25); background: rgba(245, 158, 11, 0.08); }
  .badge-emerald { color: var(--emerald); border-color: rgba(52, 211, 153, 0.25); background: rgba(52, 211, 153, 0.08); }
  .badge-rose { color: var(--rose); border-color: rgba(251, 113, 133, 0.25); background: rgba(251, 113, 133, 0.08); }

  .pos { color: var(--emerald); }
  .neg { color: var(--rose); }
  .c-cyan { color: var(--cyan); }
  .c-amber { color: var(--amber); }

  /* Canvas Chart */
  .chart-box { position: relative; width: 100%; height: 280px; }
  .chart-box.tall { height: 420px; }
  canvas.chart { width: 100%; height: 100%; display: block; cursor: crosshair; }
  .tooltip {
    position: absolute; pointer-events: none; z-index: 20; display: none;
    background: rgba(16, 20, 27, 0.96); border: 1px solid var(--border-strong);
    border-radius: 8px; padding: 8px 10px; font-size: 11.5px;
    box-shadow: 0 8px 24px rgba(0, 0, 0, 0.45); min-width: 155px;
  }
  .tooltip .tt-t { color: var(--text-dim); font-family: var(--mono); margin-bottom: 4px; border-bottom: 1px solid var(--border); padding-bottom: 3px; }
  .tooltip .tt-row { display: flex; justify-content: space-between; gap: 14px; font-family: var(--mono); line-height: 1.5; }

  .legend { display: flex; align-items: center; gap: 14px; font-size: 11.5px; color: var(--text-dim); flex-wrap: wrap; }
  .legend-dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; margin-right: 5px; }

  /* Horizontal compare bars */
  .hbar-list { display: flex; flex-direction: column; gap: 9px; }
  .hbar-row { display: grid; grid-template-columns: 170px 1fr 90px; align-items: center; gap: 10px; cursor: pointer; }
  .hbar-row:hover .hbar-name { color: var(--cyan); }
  .hbar-name { display: flex; align-items: center; gap: 7px; font-size: 12px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .hbar-name img { width: 18px; height: 18px; object-fit: contain; flex-shrink: 0; }
  .hbar-track { height: 8px; background: var(--surface-3); border-radius: 4px; overflow: hidden; position: relative; }
  .hbar-val { text-align: right; font-family: var(--mono); font-size: 11.5px; color: var(--text-dim); }

  /* Drawer / Modal */
  .drawer-backdrop {
    position: fixed; inset: 0; z-index: 60; background: rgba(0, 0, 0, 0.65);
    display: none; justify-content: flex-end;
  }
  .drawer-backdrop.open { display: flex; }
  .drawer {
    width: min(820px, 96vw); height: 100%; overflow-y: auto;
    background: var(--bg); border-left: 1px solid var(--border-strong);
    padding: 24px; display: flex; flex-direction: column; gap: 18px;
  }
  .drawer-head { display: flex; align-items: center; justify-content: space-between; gap: 12px; }

  /* Vein cards */
  .vein-grid {
    display: grid; grid-template-columns: repeat(auto-fill, minmax(190px, 1fr));
    gap: 10px; margin-bottom: 18px;
  }
  .vein-card {
    background: var(--surface); border: 1px solid var(--border); border-radius: 10px;
    padding: 12px 14px; display: flex; align-items: center; gap: 12px;
    cursor: pointer; transition: border-color 0.12s;
  }
  .vein-card:hover, .vein-card.active { border-color: var(--cyan); }
  .vein-card img { width: 32px; height: 32px; object-fit: contain; }

  /* Custom Item Picker dropdown */
  .picker { position: relative; min-width: 270px; }
  .picker-btn {
    width: 100%; display: flex; align-items: center; justify-content: space-between; gap: 8px;
    background: var(--surface); border: 1px solid var(--border); color: var(--text);
    border-radius: 7px; padding: 6px 10px; cursor: pointer; font-size: 12.5px;
  }
  .picker-btn:hover { border-color: var(--border-strong); }
  .picker-menu {
    position: absolute; top: calc(100% + 4px); left: 0; width: 320px; max-height: 360px;
    background: var(--surface-2); border: 1px solid var(--border-strong); border-radius: 8px;
    box-shadow: 0 12px 32px rgba(0, 0, 0, 0.55); z-index: 50; display: none; flex-direction: column;
  }
  .picker-menu.open { display: flex; }
  .picker-menu input {
    margin: 8px; background: var(--surface); border: 1px solid var(--border);
    color: var(--text); border-radius: 6px; padding: 6px 9px; font-size: 12px; outline: none;
  }
  .picker-list { overflow-y: auto; flex: 1; padding: 0 4px 6px; }
  .picker-opt {
    display: flex; align-items: center; justify-content: space-between; gap: 8px;
    padding: 6px 8px; border-radius: 5px; cursor: pointer; font-size: 12px;
  }
  .picker-opt:hover { background: var(--surface-3); }
  .picker-opt img { width: 18px; height: 18px; object-fit: contain; }
</style>
</head>
<body>
<div class="app">
  <header class="topbar">
    <div class="topbar-inner">
      <div class="brand">
        <img id="brand-emblem" class="emblem" alt="DSP" />
        <img id="brand-wordmark" class="wordmark" alt="Dyson Sphere Program" />
        <div id="world-pill" class="world-pill"></div>
      </div>
      <nav class="nav" id="nav-tabs">
        <button class="nav-btn active" data-tab="overview">Overview</button>
        <button class="nav-btn" data-tab="items">Production & Items</button>
        <button class="nav-btn" data-tab="explorer">Time-Series Explorer</button>
        <button class="nav-btn" data-tab="planets">Planets & Power</button>
        <button class="nav-btn" data-tab="veins">Galaxy Veins</button>
      </nav>
    </div>
  </header>

  <!-- OVERVIEW -->
  <section id="tab-overview" class="view active">
    <div class="kpi-grid" id="overview-kpis"></div>
    <div class="sec-head">
      <div>
        <div class="sec-title">Science Matrices</div>
        <div class="sec-sub">1-minute production vs consumption rate and all-time totals (click any matrix to inspect)</div>
      </div>
    </div>
    <div class="sci-grid" id="science-strip"></div>

    <div class="grid-2">
      <div class="card">
        <div class="sec-head">
          <div>
            <div class="sec-title">Galaxy Power Grid</div>
            <div class="sec-sub">Generation vs consumption (MW)</div>
          </div>
          <div class="seg" id="ov-power-win">
            <button class="seg-btn" data-win="1">1m</button>
            <button class="seg-btn" data-win="2">10m</button>
            <button class="seg-btn active" data-win="3">1h</button>
            <button class="seg-btn" data-win="4">10h</button>
            <button class="seg-btn" data-win="5">100h</button>
          </div>
        </div>
        <div class="legend" style="margin-bottom:8px;">
          <span><i class="legend-dot" style="background:var(--emerald)"></i>Generation</span>
          <span><i class="legend-dot" style="background:var(--rose)"></i>Consumption</span>
          <span><i class="legend-dot" style="background:var(--amber)"></i>Acc. Charging</span>
        </div>
        <div class="chart-box"><canvas id="ov-power-canvas" class="chart"></canvas><div class="tooltip" id="ov-power-tt"></div></div>
      </div>

      <div class="card">
        <div class="sec-head">
          <div>
            <div class="sec-title">Research Speed</div>
            <div class="sec-sub" id="ov-research-sub">Last 5 minutes (hashes/sec)</div>
          </div>
        </div>
        <div class="legend" style="margin-bottom:8px;">
          <span><i class="legend-dot" style="background:var(--violet)"></i>Hashes / sec</span>
        </div>
        <div class="chart-box"><canvas id="ov-research-canvas" class="chart"></canvas><div class="tooltip" id="ov-research-tt"></div></div>
      </div>
    </div>

    <div class="grid-2">
      <div class="card">
        <div class="sec-head">
          <div>
            <div class="sec-title">Top Items — All-Time Produced</div>
            <div class="sec-sub">Click any item to inspect graphs & planet breakdown</div>
          </div>
        </div>
        <div class="hbar-list" id="ov-top-items"></div>
      </div>

      <div class="card">
        <div class="sec-head">
          <div>
            <div class="sec-title">Active Net Balance Spotlight (1m)</div>
            <div class="sec-sub">Largest current deficits vs surpluses (/min)</div>
          </div>
        </div>
        <div class="hbar-list" id="ov-net-items"></div>
      </div>
    </div>
  </section>

  <!-- ITEMS -->
  <section id="tab-items" class="view">
    <div class="controls">
      <input id="items-search" class="input input-search" type="search" placeholder="Search items by name or ID..." />
      <div class="seg" id="items-filter">
        <button class="seg-btn active" data-f="all">All</button>
        <button class="seg-btn" data-f="active">Active (1m &gt; 0)</button>
        <button class="seg-btn" data-f="deficit">Deficit</button>
        <button class="seg-btn" data-f="surplus">Surplus</button>
        <button class="seg-btn" data-f="first">First Created</button>
      </div>
      <div class="seg" id="items-unit">
        <button class="seg-btn active" data-u="min">/ min</button>
        <button class="seg-btn" data-u="sec">/ sec</button>
      </div>
      <span class="sec-sub mono" id="items-count"></span>
    </div>
    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th data-sort="name">Item</th>
            <th class="num" data-sort="facCount">Planets</th>
            <th class="num" data-sort="p1m">Prod (1m)</th>
            <th class="num" data-sort="c1m">Cons (1m)</th>
            <th class="num" data-sort="n1m">Net (1m)</th>
            <th class="num" data-sort="p1h">Prod (1h)</th>
            <th class="num" data-sort="p10h">Prod (10h)</th>
            <th class="num" data-sort="pAll">All-Time Prod</th>
            <th class="num" data-sort="cAll">All-Time Cons</th>
            <th>10h Trend</th>
          </tr>
        </thead>
        <tbody id="items-tbody"></tbody>
      </table>
    </div>
  </section>

  <!-- TIME-SERIES EXPLORER -->
  <section id="tab-explorer" class="view">
    <div class="card" style="margin-bottom:16px;">
      <div class="controls" style="margin-bottom:10px;">
        <div class="seg" id="exp-mode">
          <button class="seg-btn active" data-m="item">Item Graphs</button>
          <button class="seg-btn" data-m="power">Power Grid Graphs</button>
        </div>
        <select id="exp-scope" class="select"></select>
        <div id="exp-item-picker-wrap"></div>
        <div id="exp-compare-picker-wrap"></div>
        <div class="seg" id="exp-win">
          <button class="seg-btn" data-win="0">10s</button>
          <button class="seg-btn" data-win="1">1m</button>
          <button class="seg-btn" data-win="2">10m</button>
          <button class="seg-btn active" data-win="3">1h</button>
          <button class="seg-btn" data-win="4">10h</button>
          <button class="seg-btn" data-win="5">100h</button>
        </div>
        <div class="seg" id="exp-unit">
          <button class="seg-btn active" data-u="rate">Rate (/min)</button>
          <button class="seg-btn" data-u="raw">Bucket Raw</button>
        </div>
        <button id="exp-reset-zoom" class="btn" style="display:none;">Reset Zoom</button>
        <button id="exp-csv" class="btn">Export CSV</button>
      </div>
      <div class="sec-head" style="margin-bottom:6px;">
        <div class="legend" id="exp-legend"></div>
        <div class="sec-sub mono" id="exp-stats-bar">Drag across chart to zoom · Double-click to reset</div>
      </div>
      <div class="chart-box tall"><canvas id="exp-canvas" class="chart"></canvas><div class="tooltip" id="exp-tt"></div></div>
    </div>
  </section>

  <!-- PLANETS & POWER -->
  <section id="tab-planets" class="view">
    <div class="table-wrap" style="margin-bottom:16px;">
      <table>
        <thead>
          <tr>
            <th data-psort="fi">#</th>
            <th data-psort="label">Planet</th>
            <th class="num" data-psort="itemCount">Items</th>
            <th class="num" data-psort="gen1m">Gen (1m MW)</th>
            <th class="num" data-psort="cons1m">Cons (1m MW)</th>
            <th class="num" data-psort="load">Grid Load</th>
            <th class="num" data-psort="eGwh">Factory Energy (GWh)</th>
            <th class="num" data-psort="genAll">All-Time Gen (GWh)</th>
          </tr>
        </thead>
        <tbody id="planets-tbody"></tbody>
      </table>
    </div>
    <div id="planet-detail" class="card" style="display:none;"></div>
  </section>

  <!-- GALAXY VEINS -->
  <section id="tab-veins" class="view">
    <div class="vein-grid" id="vein-cards"></div>
    <div class="controls">
      <input id="vein-search" class="input input-search" type="search" placeholder="Filter by Star, Planet ID (e.g. 104)..." />
      <div class="seg" id="vein-filter">
        <button class="seg-btn active" data-vf="all">All Explored</button>
        <button class="seg-btn" data-vf="rare">Has Rare Ores</button>
        <button class="seg-btn" data-vf="unbuilt">Unbuilt Only</button>
        <button class="seg-btn" data-vf="built">Built Only</button>
      </div>
      <span class="sec-sub mono" id="vein-count"></span>
    </div>
    <div class="table-wrap">
      <table>
        <thead id="vein-thead"></thead>
        <tbody id="vein-tbody"></tbody>
      </table>
    </div>
  </section>
</div>

<!-- ITEM INSPECTOR DRAWER -->
<div class="drawer-backdrop" id="drawer-bg">
  <div class="drawer" id="drawer"></div>
</div>

<script id="dsp-data" type="application/json">__JSON_DATA__</script>
<script>
(() => {
  const DATA = JSON.parse(document.getElementById("dsp-data").textContent);
  const M = DATA.meta;

  // Formatters
  const fmtInt = n => Math.round(n).toLocaleString();
  const fmtNum = (n, d = 2) => Number(n).toLocaleString(undefined, { minimumFractionDigits: d, maximumFractionDigits: d });
  const fmtCompact = n => {
    const a = Math.abs(n);
    if (a >= 1e9) return (n / 1e9).toFixed(2) + "B";
    if (a >= 1e6) return (n / 1e6).toFixed(2) + "M";
    if (a >= 1e3) return (n / 1e3).toFixed(1) + "K";
    return Math.round(n).toString();
  };
  const fmtPowerMW = mw => Math.abs(mw) >= 1000 ? `${(mw / 1000).toFixed(2)} GW` : `${mw.toFixed(1)} MW`;
  const fmtTimeAgo = sec => {
    if (sec < 60) return `-${sec.toFixed(1)}s`;
    if (sec < 3600) return `-${(sec / 60).toFixed(1)}m`;
    return `-${(sec / 3600).toFixed(2)}h`;
  };
  const itemIcon = id => DATA.icons.items[String(id)] || "";
  const veinIcon = vid => DATA.icons.veins[String(vid)] || "";
  const itemImg = (id, cls = "") => {
    const src = itemIcon(id);
    return src ? `<img src="${src}" class="${cls}" alt="" />` : "";
  };

  // Topbar branding
  const emblem = DATA.icons.logos["DSPLOGO-128"];
  const wordmark = DATA.icons.logos["dsp-logo-flat-en"];
  const emblemEl = document.getElementById("brand-emblem");
  const wordEl = document.getElementById("brand-wordmark");
  if (emblem) emblemEl.src = emblem; else emblemEl.style.display = "none";
  if (wordmark) wordEl.src = wordmark; else wordEl.style.display = "none";

  document.getElementById("world-pill").innerHTML = `
    <strong>${M.world_name}</strong>
    <span class="mono">v${M.game_version} · ${M.playtime_hours.toFixed(1)}h · Seed ${M.galaxy_seed} · ${M.star_count}★ · ${M.resource_multiplier}×</span>
  `;

  // Tab switching
  const tabBtns = document.querySelectorAll(".nav-btn");
  function switchTab(tab) {
    tabBtns.forEach(b => b.classList.toggle("active", b.dataset.tab === tab));
    document.querySelectorAll(".view").forEach(v => v.classList.toggle("active", v.id === `tab-${tab}`));
    if (tab === "overview") renderOverviewCharts();
    if (tab === "explorer") renderExplorer();
  }
  tabBtns.forEach(b => b.addEventListener("click", () => switchTab(b.dataset.tab)));

  // Generic Interactive Canvas Line Chart
  function drawLineChart(canvas, tooltipEl, opts) {
    const dpr = window.devicePixelRatio || 1;
    const rect = canvas.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    canvas.width = Math.round(rect.width * dpr);
    canvas.height = Math.round(rect.height * dpr);
    const ctx = canvas.getContext("2d");
    ctx.scale(dpr, dpr);

    const W = rect.width, H = rect.height;
    const pad = { l: 58, r: 16, t: 14, b: 28 };
    const cw = W - pad.l - pad.r;
    const ch = H - pad.t - pad.b;

    const { series, xLabels, zoomRange, onZoom } = opts;
    const len = xLabels.length;
    const i0 = zoomRange ? zoomRange[0] : 0;
    const i1 = zoomRange ? zoomRange[1] : len - 1;
    const span = Math.max(1, i1 - i0);

    let yMin = 0, yMax = 0;
    for (const s of series) {
      for (let i = i0; i <= i1; i++) {
        const v = s.data[i] ?? 0;
        if (v < yMin) yMin = v;
        if (v > yMax) yMax = v;
      }
    }
    if (yMax === yMin) yMax = yMin + 1;
    const yPad = (yMax - yMin) * 0.08;
    yMax += yPad;
    if (yMin < 0) yMin -= yPad;

    const xOf = i => pad.l + ((i - i0) / span) * cw;
    const yOf = v => pad.t + ch - ((v - yMin) / (yMax - yMin)) * ch;

    function renderBase(hoverIdx = -1, dragStart = null, dragEnd = null) {
      ctx.clearRect(0, 0, W, H);

      // Grid lines
      ctx.strokeStyle = "rgba(255,255,255,0.06)";
      ctx.lineWidth = 1;
      ctx.fillStyle = "#8b949e";
      ctx.font = "11px " + getComputedStyle(document.body).getPropertyValue("--mono");
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      const ticks = 5;
      for (let t = 0; t <= ticks; t++) {
        const val = yMin + ((yMax - yMin) * t) / ticks;
        const y = yOf(val);
        ctx.beginPath();
        ctx.moveTo(pad.l, y);
        ctx.lineTo(W - pad.r, y);
        ctx.stroke();
        ctx.fillText(fmtCompact(val), pad.l - 8, y);
      }

      // X ticks
      ctx.textAlign = "center";
      ctx.textBaseline = "top";
      const xTicks = 6;
      for (let t = 0; t <= xTicks; t++) {
        const idx = Math.round(i0 + (span * t) / xTicks);
        const x = xOf(idx);
        ctx.fillText(xLabels[idx] || "", x, H - pad.b + 8);
      }

      // Zero line if negative values exist
      if (yMin < 0) {
        ctx.strokeStyle = "rgba(255,255,255,0.16)";
        ctx.beginPath();
        ctx.moveTo(pad.l, yOf(0));
        ctx.lineTo(W - pad.r, yOf(0));
        ctx.stroke();
      }

      // Series
      for (const s of series) {
        ctx.strokeStyle = s.color;
        ctx.lineWidth = s.width || 1.75;
        ctx.beginPath();
        for (let i = i0; i <= i1; i++) {
          const x = xOf(i);
          const y = yOf(s.data[i] ?? 0);
          if (i === i0) ctx.moveTo(x, y);
          else ctx.lineTo(x, y);
        }
        ctx.stroke();

        if (s.fill) {
          ctx.lineTo(xOf(i1), yOf(Math.max(yMin, 0)));
          ctx.lineTo(xOf(i0), yOf(Math.max(yMin, 0)));
          ctx.closePath();
          ctx.fillStyle = s.fill;
          ctx.fill();
        }
      }

      // Drag selection overlay
      if (dragStart !== null && dragEnd !== null) {
        const xA = Math.min(dragStart, dragEnd), xB = Math.max(dragStart, dragEnd);
        ctx.fillStyle = "rgba(56, 189, 248, 0.14)";
        ctx.fillRect(xA, pad.t, xB - xA, ch);
        ctx.strokeStyle = "rgba(56, 189, 248, 0.5)";
        ctx.strokeRect(xA, pad.t, xB - xA, ch);
      }

      // Hover crosshair
      if (hoverIdx >= i0 && hoverIdx <= i1) {
        const hx = xOf(hoverIdx);
        ctx.strokeStyle = "rgba(255,255,255,0.28)";
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(hx, pad.t);
        ctx.lineTo(hx, pad.t + ch);
        ctx.stroke();

        for (const s of series) {
          const hy = yOf(s.data[hoverIdx] ?? 0);
          ctx.fillStyle = s.color;
          ctx.beginPath();
          ctx.arc(hx, hy, 3.5, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    }

    renderBase();

    let dragging = false, dragX0 = 0, dragX1 = 0;
    const xToIdx = x => {
      const ratio = Math.max(0, Math.min(1, (x - pad.l) / cw));
      return Math.round(i0 + ratio * span);
    };

    canvas.onmousedown = e => {
      if (!onZoom) return;
      const r = canvas.getBoundingClientRect();
      dragging = true;
      dragX0 = Math.max(pad.l, Math.min(W - pad.r, e.clientX - r.left));
      dragX1 = dragX0;
    };
    canvas.onmousemove = e => {
      const r = canvas.getBoundingClientRect();
      const mx = e.clientX - r.left;
      const my = e.clientY - r.top;
      if (dragging) {
        dragX1 = Math.max(pad.l, Math.min(W - pad.r, mx));
        renderBase(-1, dragX0, dragX1);
        tooltipEl.style.display = "none";
        return;
      }
      if (mx < pad.l || mx > W - pad.r || my < pad.t || my > pad.t + ch) {
        tooltipEl.style.display = "none";
        renderBase(-1);
        return;
      }
      const idx = xToIdx(mx);
      renderBase(idx);
      let rows = `<div class="tt-t">${xLabels[idx]}</div>`;
      for (const s of series) {
        const v = s.data[idx] ?? 0;
        rows += `<div class="tt-row"><span style="color:${s.color}">${s.name}</span><span>${s.fmt ? s.fmt(v) : fmtNum(v, 1)}</span></div>`;
      }
      tooltipEl.innerHTML = rows;
      tooltipEl.style.display = "block";
      const ttW = tooltipEl.offsetWidth || 160;
      const left = mx + 14 + ttW > W ? mx - ttW - 14 : mx + 14;
      tooltipEl.style.left = Math.max(4, left) + "px";
      tooltipEl.style.top = Math.max(4, Math.min(H - 80, my - 10)) + "px";
    };
    canvas.onmouseup = () => {
      if (!dragging) return;
      dragging = false;
      if (onZoom && Math.abs(dragX1 - dragX0) > 10) {
        const a = xToIdx(Math.min(dragX0, dragX1));
        const b = xToIdx(Math.max(dragX0, dragX1));
        if (b - a >= 4) onZoom([a, b]);
      } else {
        renderBase(-1);
      }
    };
    canvas.onmouseleave = () => {
      if (dragging) { dragging = false; }
      tooltipEl.style.display = "none";
      renderBase(-1);
    };
    canvas.ondblclick = () => { if (onZoom) onZoom(null); };
  }

  // Build Overview
  const gen1mMW = DATA.factories.reduce((a, f) => a + ((f.pow["0"]?.[1] || 0) / 60 / 1e6), 0);
  const cons1mMW = DATA.factories.reduce((a, f) => a + ((f.pow["1"]?.[1] || 0) / 60 / 1e6), 0);
  const loadPct = gen1mMW > 0 ? (cons1mMW / gen1mMW) * 100 : 0;
  const uMat = DATA.items["6006"]?.tot || Array(14).fill(0);

  document.getElementById("overview-kpis").innerHTML = `
    <div class="card card-sm">
      <div class="kpi-label">Dyson Sphere Output</div>
      <div class="kpi-val c-cyan">${fmtNum(M.dyson_sphere_gen_GW, 2)} GW</div>
      <div class="kpi-sub">${fmtInt(M.dyson_sphere_gen_current_tick_J)} J / tick</div>
    </div>
    <div class="card card-sm">
      <div class="kpi-label">Grid Power (1m Avg)</div>
      <div class="kpi-val pos">${fmtPowerMW(gen1mMW)}</div>
      <div class="kpi-sub">Load ${fmtPowerMW(cons1mMW)} (${loadPct.toFixed(1)}%)</div>
    </div>
    <div class="card card-sm">
      <div class="kpi-label">Research Speed (1m)</div>
      <div class="kpi-val" style="color:var(--violet)">${fmtInt(M.tech_hashes_last_1m)}/m</div>
      <div class="kpi-sub">${fmtInt(M.tech_hashes_buffer_total)} in 5m buffer</div>
    </div>
    <div class="card card-sm">
      <div class="kpi-label">Universe Matrix (1m)</div>
      <div class="kpi-val c-cyan">${fmtInt(uMat[1])}/m</div>
      <div class="kpi-sub">Cons ${fmtInt(uMat[8])}/m · Total ${fmtCompact(uMat[6])}</div>
    </div>
    <div class="card card-sm">
      <div class="kpi-label">Galaxy Footprint</div>
      <div class="kpi-val">${M.factory_count} Planets</div>
      <div class="kpi-sub">${M.explored_planets_count} explored · ${DATA.itemOrder.length} items</div>
    </div>
  `;

  // Science strip
  const sciColors = { 6001: "#38bdf8", 6002: "#fb7185", 6003: "#f59e0b", 6004: "#a78bfa", 6005: "#34d399", 6006: "#e2e8f0" };
  document.getElementById("science-strip").innerHTML = DATA.scienceIds.map(sid => {
    const it = DATA.items[String(sid)] || { name: `Matrix ${sid}`, tot: Array(14).fill(0) };
    const p1m = it.tot[1], c1m = it.tot[8], pAll = it.tot[6];
    const ratio = c1m > 0 ? Math.min(100, (p1m / c1m) * 100) : (p1m > 0 ? 100 : 0);
    return `
      <div class="sci-card" data-inspect="${sid}">
        <div class="sci-top">
          ${itemImg(sid)}
          <div class="sci-name">${it.name.replace(" Matrix", "")}</div>
        </div>
        <div class="sci-rates">
          <span class="c-cyan">+${fmtInt(p1m)}/m</span>
          <span class="c-amber">-${fmtInt(c1m)}/m</span>
        </div>
        <div class="bar-track"><div class="bar-fill" style="width:${ratio}%;background:${sciColors[sid]}"></div></div>
        <div class="sec-sub mono">Total: ${fmtInt(pAll)}</div>
      </div>
    `;
  }).join("");
  document.querySelectorAll("[data-inspect]").forEach(el => {
    el.addEventListener("click", () => openItemDrawer(Number(el.dataset.inspect)));
  });

  // Top 12 items & Deficit/Surplus spotlight
  const maxAll = Math.max(1, ...DATA.itemOrder.slice(0, 12).map(id => DATA.items[String(id)].tot[6]));
  document.getElementById("ov-top-items").innerHTML = DATA.itemOrder.slice(0, 12).map(id => {
    const it = DATA.items[String(id)];
    const w = (it.tot[6] / maxAll) * 100;
    return `
      <div class="hbar-row" data-inspect="${id}">
        <div class="hbar-name">${itemImg(id)}<span>${it.name}</span></div>
        <div class="hbar-track"><div class="bar-fill" style="width:${w}%;background:var(--cyan)"></div></div>
        <div class="hbar-val">${fmtCompact(it.tot[6])}</div>
      </div>
    `;
  }).join("");

  const activeNets = DATA.itemOrder
    .map(id => ({ id, it: DATA.items[String(id)], net: DATA.items[String(id)].tot[1] - DATA.items[String(id)].tot[8] }))
    .filter(x => x.net !== 0);
  const deficits = activeNets.filter(x => x.net < 0).sort((a, b) => a.net - b.net).slice(0, 6);
  const surpluses = activeNets.filter(x => x.net > 0).sort((a, b) => b.net - a.net).slice(0, 6);
  const maxAbsNet = Math.max(1, ...deficits.map(x => -x.net), ...surpluses.map(x => x.net));
  document.getElementById("ov-net-items").innerHTML = [...deficits, ...surpluses].map(({ id, it, net }) => {
    const w = (Math.abs(net) / maxAbsNet) * 100;
    const col = net < 0 ? "var(--rose)" : "var(--emerald)";
    const sign = net > 0 ? "+" : "";
    return `
      <div class="hbar-row" data-inspect="${id}">
        <div class="hbar-name">${itemImg(id)}<span>${it.name}</span></div>
        <div class="hbar-track"><div class="bar-fill" style="width:${w}%;background:${col}"></div></div>
        <div class="hbar-val" style="color:${col}">${sign}${fmtInt(net)}/m</div>
      </div>
    `;
  }).join("");
  document.querySelectorAll(".hbar-row[data-inspect]").forEach(el => {
    el.addEventListener("click", () => openItemDrawer(Number(el.dataset.inspect)));
  });

  let ovPowerWin = 3;
  document.getElementById("ov-power-win").addEventListener("click", e => {
    if (!e.target.dataset.win) return;
    ovPowerWin = Number(e.target.dataset.win);
    document.querySelectorAll("#ov-power-win .seg-btn").forEach(b => b.classList.toggle("active", Number(b.dataset.win) === ovPowerWin));
    renderOverviewCharts();
  });

  function renderOverviewCharts() {
    const bSec = DATA.windows[ovPowerWin].bucketSec;
    const xLbls = Array.from({ length: 600 }, (_, i) => fmtTimeAgo((599 - i) * bSec));
    const pw = DATA.globalPowerTS[ovPowerWin];
    drawLineChart(document.getElementById("ov-power-canvas"), document.getElementById("ov-power-tt"), {
      xLabels: xLbls,
      series: [
        { name: "Generation", color: "#34d399", data: pw[0] || Array(600).fill(0), fmt: fmtPowerMW, fill: "rgba(52,211,153,0.08)" },
        { name: "Consumption", color: "#fb7185", data: pw[1] || Array(600).fill(0), fmt: fmtPowerMW },
        { name: "Acc. Charge", color: "#f59e0b", data: pw[2] || Array(600).fill(0), fmt: fmtPowerMW },
      ],
    });

    const th = DATA.techHashes;
    if (th.length) {
      const rLbls = th.map((_, i) => `-${th.length - 1 - i}s`);
      drawLineChart(document.getElementById("ov-research-canvas"), document.getElementById("ov-research-tt"), {
        xLabels: rLbls,
        series: [{ name: "Hashes/sec", color: "#a78bfa", data: th, fmt: v => `${fmtInt(v)} /s`, fill: "rgba(167,139,250,0.10)" }],
      });
    }
  }
  renderOverviewCharts();

  // =========================================================================
  // ITEMS TABLE + SPARKLINES + DRAWER
  // =========================================================================
  let itemFilter = "all", itemUnit = "min", itemSort = { col: "pAll", dir: -1 }, itemQuery = "";
  function makeSparkline(iid) {
    const ts = DATA.globalItemsTS[String(iid)]?.[4];
    const arr = ts?.[0];
    if (!arr) return `<span class="sec-sub">—</span>`;
    // Downsample 600 -> 60 points for ultra-crisp SVG sparkline
    const pts = [];
    let mx = 1;
    for (let i = 0; i < 60; i++) {
      let sum = 0;
      for (let k = 0; k < 10; k++) sum += arr[i * 10 + k];
      pts.push(sum);
      if (sum > mx) mx = sum;
    }
    const coords = pts.map((v, i) => `${(i / 59) * 90},${22 - (v / mx) * 18}`).join(" ");
    return `<svg width="90" height="24" viewBox="0 0 90 24"><polyline fill="none" stroke="#38bdf8" stroke-width="1.4" points="${coords}" /></svg>`;
  }

  function renderItemsTable() {
    const mult = itemUnit === "sec" ? 1 / 60 : 1;
    const unitLbl = itemUnit === "sec" ? "/s" : "/m";
    let rows = DATA.itemOrder.map(id => {
      const it = DATA.items[String(id)];
      const t = it.tot;
      return {
        id, name: it.name, facCount: it.facCount, first: it.first,
        p1m: t[1] * mult, c1m: t[8] * mult, n1m: (t[1] - t[8]) * mult,
        p1h: t[3], p10h: t[4], pAll: t[6], cAll: t[13],
      };
    });

    if (itemQuery) {
      const q = itemQuery.toLowerCase();
      rows = rows.filter(r => r.name.toLowerCase().includes(q) || String(r.id).includes(q));
    }
    if (itemFilter === "active") rows = rows.filter(r => r.p1m > 0 || r.c1m > 0);
    else if (itemFilter === "deficit") rows = rows.filter(r => r.n1m < 0);
    else if (itemFilter === "surplus") rows = rows.filter(r => r.n1m > 0);
    else if (itemFilter === "first") rows = rows.filter(r => r.first);

    rows.sort((a, b) => {
      const va = a[itemSort.col], vb = b[itemSort.col];
      if (typeof va === "string") return va.localeCompare(vb) * itemSort.dir;
      return (va - vb) * itemSort.dir;
    });

    document.getElementById("items-count").textContent = `${rows.length} items`;
    document.getElementById("items-tbody").innerHTML = rows.map(r => {
      const netCls = r.n1m > 0 ? "pos" : (r.n1m < 0 ? "neg" : "");
      const netSign = r.n1m > 0 ? "+" : "";
      const fmtRate = v => itemUnit === "sec" ? fmtNum(v, 2) : fmtInt(v);
      return `
        <tr class="clickable" data-inspect="${r.id}">
          <td>
            <div class="item-cell">
              ${itemImg(r.id)}
              <div>
                <div>${r.name}</div>
                <div class="sec-sub mono">#${r.id}</div>
              </div>
            </div>
          </td>
          <td class="num">${r.facCount}</td>
          <td class="num c-cyan">${fmtRate(r.p1m)}${unitLbl}</td>
          <td class="num c-amber">${fmtRate(r.c1m)}${unitLbl}</td>
          <td class="num ${netCls}">${netSign}${fmtRate(r.n1m)}${unitLbl}</td>
          <td class="num">${fmtInt(r.p1h)}</td>
          <td class="num">${fmtInt(r.p10h)}</td>
          <td class="num">${fmtInt(r.pAll)}</td>
          <td class="num">${fmtInt(r.cAll)}</td>
          <td>${makeSparkline(r.id)}</td>
        </tr>
      `;
    }).join("");

    document.querySelectorAll("#items-tbody [data-inspect]").forEach(el => {
      el.addEventListener("click", () => openItemDrawer(Number(el.dataset.inspect)));
    });
  }

  document.getElementById("items-search").addEventListener("input", e => { itemQuery = e.target.value.trim(); renderItemsTable(); });
  document.getElementById("items-filter").addEventListener("click", e => {
    if (!e.target.dataset.f) return;
    itemFilter = e.target.dataset.f;
    document.querySelectorAll("#items-filter .seg-btn").forEach(b => b.classList.toggle("active", b.dataset.f === itemFilter));
    renderItemsTable();
  });
  document.getElementById("items-unit").addEventListener("click", e => {
    if (!e.target.dataset.u) return;
    itemUnit = e.target.dataset.u;
    document.querySelectorAll("#items-unit .seg-btn").forEach(b => b.classList.toggle("active", b.dataset.u === itemUnit));
    renderItemsTable();
  });
  document.querySelectorAll("#tab-items th[data-sort]").forEach(th => {
    th.addEventListener("click", () => {
      const col = th.dataset.sort;
      itemSort = { col, dir: itemSort.col === col ? -itemSort.dir : -1 };
      renderItemsTable();
    });
  });
  renderItemsTable();

  // =========================================================================
  // ITEM INSPECTOR DRAWER
  // =========================================================================
  const drawerBg = document.getElementById("drawer-bg");
  const drawerEl = document.getElementById("drawer");
  drawerBg.addEventListener("click", e => { if (e.target === drawerBg) drawerBg.classList.remove("open"); });

  function openItemDrawer(iid, winIdx = 3) {
    const it = DATA.items[String(iid)];
    if (!it) return;
    const fRows = DATA.factoryItems
      .filter(x => x.id === iid)
      .sort((a, b) => (b.tot[6] + b.tot[13]) - (a.tot[6] + a.tot[13]));

    drawerEl.innerHTML = `
      <div class="drawer-head">
        <div class="item-cell">
          ${itemImg(iid)}
          <div>
            <div style="font-size:17px;font-weight:600;">${it.name}</div>
            <div class="sec-sub mono">Item #${iid} · Active on ${it.facCount} planet(s)</div>
          </div>
        </div>
        <div style="display:flex;gap:8px;">
          <button class="btn" id="dr-open-exp">Open in Explorer</button>
          <button class="btn" id="dr-close">Close</button>
        </div>
      </div>
      <div class="kpi-grid" style="margin-bottom:0;">
        <div class="card card-sm"><div class="kpi-label">1m Prod / Cons</div><div class="kpi-val c-cyan">${fmtInt(it.tot[1])}<span style="color:var(--text-dim);font-size:14px;"> / ${fmtInt(it.tot[8])}</span></div></div>
        <div class="card card-sm"><div class="kpi-label">1h Prod / Cons</div><div class="kpi-val">${fmtCompact(it.tot[3])}<span style="color:var(--text-dim);font-size:14px;"> / ${fmtCompact(it.tot[10])}</span></div></div>
        <div class="card card-sm"><div class="kpi-label">All-Time Prod / Cons</div><div class="kpi-val">${fmtCompact(it.tot[6])}<span style="color:var(--text-dim);font-size:14px;"> / ${fmtCompact(it.tot[13])}</span></div></div>
      </div>
      <div class="card">
        <div class="sec-head">
          <div class="sec-title">Galaxy Rate (/min)</div>
          <div class="seg" id="dr-win">
            ${DATA.windows.map((w, i) => `<button class="seg-btn ${i === winIdx ? "active" : ""}" data-win="${i}">${w.name}</button>`).join("")}
          </div>
        </div>
        <div class="chart-box"><canvas id="dr-canvas" class="chart"></canvas><div class="tooltip" id="dr-tt"></div></div>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Planet</th><th class="num">Prod 1m</th><th class="num">Cons 1m</th><th class="num">All-Time Prod</th><th class="num">All-Time Cons</th></tr></thead>
          <tbody>
            ${fRows.map(fr => {
              const fac = DATA.factories[fr.fi];
              return `<tr>
                <td>${fac.label}</td>
                <td class="num c-cyan">${fmtInt(fr.tot[1])}/m</td>
                <td class="num c-amber">${fmtInt(fr.tot[8])}/m</td>
                <td class="num">${fmtInt(fr.tot[6])}</td>
                <td class="num">${fmtInt(fr.tot[13])}</td>
              </tr>`;
            }).join("")}
          </tbody>
        </table>
      </div>
    `;
    drawerBg.classList.add("open");
    document.getElementById("dr-close").onclick = () => drawerBg.classList.remove("open");
    document.getElementById("dr-open-exp").onclick = () => {
      drawerBg.classList.remove("open");
      expMode = "item"; expItemA = iid; expScope = "global";
      switchTab("explorer");
    };
    const renderDrChart = wIdx => {
      const bSec = DATA.windows[wIdx].bucketSec;
      const mult = 60 / bSec;
      const gts = DATA.globalItemsTS[String(iid)][wIdx];
      const xLbls = Array.from({ length: 600 }, (_, i) => fmtTimeAgo((599 - i) * bSec));
      const pData = (gts[0] || Array(600).fill(0)).map(v => v * mult);
      const cData = (gts[1] || Array(600).fill(0)).map(v => v * mult);
      drawLineChart(document.getElementById("dr-canvas"), document.getElementById("dr-tt"), {
        xLabels: xLbls,
        series: [
          { name: "Produced /min", color: "#38bdf8", data: pData, fill: "rgba(56,189,248,0.08)" },
          { name: "Consumed /min", color: "#f59e0b", data: cData },
        ],
      });
    };
    renderDrChart(winIdx);
    document.getElementById("dr-win").addEventListener("click", e => {
      if (!e.target.dataset.win) return;
      const w = Number(e.target.dataset.win);
      document.querySelectorAll("#dr-win .seg-btn").forEach(b => b.classList.toggle("active", Number(b.dataset.win) === w));
      renderDrChart(w);
    });
  }

  // =========================================================================
  // TIME-SERIES EXPLORER WORKBENCH
  // =========================================================================
  let expMode = "item", expScope = "global", expItemA = DATA.itemOrder.includes(6006) ? 6006 : DATA.itemOrder[0], expItemB = null;
  let expWin = 3, expUnit = "rate", expZoom = null;

  const scopeSel = document.getElementById("exp-scope");
  scopeSel.innerHTML = `<option value="global">Galaxy Total (All ${DATA.factories.length} Planets)</option>` +
    DATA.factories.map(f => `<option value="${f.fi}">${f.label}</option>`).join("");
  scopeSel.onchange = e => { expScope = e.target.value; expZoom = null; renderExplorer(); };

  function buildItemPicker(containerId, currentId, allowNone, onPick) {
    const wrap = document.getElementById(containerId);
    const curItem = currentId ? DATA.items[String(currentId)] : null;
    wrap.innerHTML = `
      <div class="picker">
        <button class="picker-btn" type="button">
          <span class="item-cell">${curItem ? itemImg(curItem.id) + `<span>${curItem.name}</span>` : `<span style="color:var(--text-dim)">${allowNone ? "+ Compare Item (optional)" : "Select Item"}</span>`}</span>
          <span style="color:var(--text-dim)">▾</span>
        </button>
        <div class="picker-menu">
          <input type="search" placeholder="Search item..." />
          <div class="picker-list"></div>
        </div>
      </div>
    `;
    const btn = wrap.querySelector(".picker-btn");
    const menu = wrap.querySelector(".picker-menu");
    const search = wrap.querySelector("input");
    const list = wrap.querySelector(".picker-list");

    function fill(q = "") {
      const ql = q.toLowerCase();
      let htmlOpts = allowNone ? `<div class="picker-opt" data-id=""><span>None (clear overlay)</span></div>` : "";
      for (const id of DATA.itemOrder) {
        const it = DATA.items[String(id)];
        if (ql && !it.name.toLowerCase().includes(ql) && !String(id).includes(ql)) continue;
        htmlOpts += `<div class="picker-opt" data-id="${id}"><span class="item-cell">${itemImg(id)}<span>${it.name}</span></span><span class="sec-sub mono">#${id}</span></div>`;
      }
      list.innerHTML = htmlOpts;
      list.querySelectorAll(".picker-opt").forEach(opt => {
        opt.onclick = () => {
          menu.classList.remove("open");
          onPick(opt.dataset.id ? Number(opt.dataset.id) : null);
        };
      });
    }
    btn.onclick = e => {
      e.stopPropagation();
      document.querySelectorAll(".picker-menu.open").forEach(m => { if (m !== menu) m.classList.remove("open"); });
      menu.classList.toggle("open");
      if (menu.classList.contains("open")) { fill(); search.focus(); }
    };
    search.oninput = e => fill(e.target.value);
    menu.onclick = e => e.stopPropagation();
  }
  document.addEventListener("click", () => document.querySelectorAll(".picker-menu.open").forEach(m => m.classList.remove("open")));

  document.getElementById("exp-mode").onclick = e => {
    if (!e.target.dataset.m) return;
    expMode = e.target.dataset.m; expZoom = null;
    document.querySelectorAll("#exp-mode .seg-btn").forEach(b => b.classList.toggle("active", b.dataset.m === expMode));
    renderExplorer();
  };
  document.getElementById("exp-win").onclick = e => {
    if (!e.target.dataset.win) return;
    expWin = Number(e.target.dataset.win); expZoom = null;
    document.querySelectorAll("#exp-win .seg-btn").forEach(b => b.classList.toggle("active", Number(b.dataset.win) === expWin));
    renderExplorer();
  };
  document.getElementById("exp-unit").onclick = e => {
    if (!e.target.dataset.u) return;
    expUnit = e.target.dataset.u;
    document.querySelectorAll("#exp-unit .seg-btn").forEach(b => b.classList.toggle("active", b.dataset.u === expUnit));
    renderExplorer();
  };
  document.getElementById("exp-reset-zoom").onclick = () => { expZoom = null; renderExplorer(); };

  let lastExplorerSeries = null, lastExplorerLabels = null;
  function renderExplorer() {
    const bSec = DATA.windows[expWin].bucketSec;
    const xLbls = Array.from({ length: 600 }, (_, i) => fmtTimeAgo((599 - i) * bSec));
    const itemWrap = document.getElementById("exp-item-picker-wrap");
    const cmpWrap = document.getElementById("exp-compare-picker-wrap");
    const unitSeg = document.getElementById("exp-unit");
    document.getElementById("exp-reset-zoom").style.display = expZoom ? "inline-block" : "none";

    let series = [];
    if (expMode === "item") {
      itemWrap.style.display = "block";
      cmpWrap.style.display = "block";
      unitSeg.style.display = "inline-flex";
      buildItemPicker("exp-item-picker-wrap", expItemA, false, id => { expItemA = id; expZoom = null; renderExplorer(); });
      buildItemPicker("exp-compare-picker-wrap", expItemB, true, id => { expItemB = id; expZoom = null; renderExplorer(); });

      const mult = expUnit === "rate" ? (60 / bSec) : 1;
      const getPair = iid => {
        if (expScope === "global") return DATA.globalItemsTS[String(iid)]?.[expWin] || [null, null];
        return DATA.factoryItemsTS[`${expScope}:${iid}`]?.[expWin] || [null, null];
      };
      const [pA, cA] = getPair(expItemA);
      const nameA = DATA.items[String(expItemA)]?.name || expItemA;
      series.push({ name: `${nameA} Prod`, color: "#38bdf8", data: (pA || Array(600).fill(0)).map(v => v * mult), fill: "rgba(56,189,248,0.08)" });
      series.push({ name: `${nameA} Cons`, color: "#f59e0b", data: (cA || Array(600).fill(0)).map(v => v * mult) });
      if (expItemB) {
        const [pB, cB] = getPair(expItemB);
        const nameB = DATA.items[String(expItemB)]?.name || expItemB;
        series.push({ name: `${nameB} Prod`, color: "#34d399", data: (pB || Array(600).fill(0)).map(v => v * mult) });
        series.push({ name: `${nameB} Cons`, color: "#a78bfa", data: (cB || Array(600).fill(0)).map(v => v * mult) });
      }
    } else {
      itemWrap.style.display = "none";
      cmpWrap.style.display = "none";
      unitSeg.style.display = "none";
      const pw = expScope === "global" ? DATA.globalPowerTS[expWin] : DATA.factoryPowerTS[String(expScope)][expWin];
      series = [
        { name: "Generation", color: "#34d399", data: pw[0] || Array(600).fill(0), fmt: fmtPowerMW, fill: "rgba(52,211,153,0.08)" },
        { name: "Consumption", color: "#fb7185", data: pw[1] || Array(600).fill(0), fmt: fmtPowerMW },
        { name: "Acc. Charging", color: "#f59e0b", data: pw[2] || Array(600).fill(0), fmt: fmtPowerMW },
        { name: "Acc. Discharging", color: "#38bdf8", data: pw[3] || Array(600).fill(0), fmt: fmtPowerMW },
      ];
    }

    lastExplorerSeries = series;
    lastExplorerLabels = xLbls;

    document.getElementById("exp-legend").innerHTML = series.map(s => `<span><i class="legend-dot" style="background:${s.color}"></i>${s.name}</span>`).join("");

    const i0 = expZoom ? expZoom[0] : 0, i1 = expZoom ? expZoom[1] : 599;
    const primary = series[0].data.slice(i0, i1 + 1);
    const avg = primary.reduce((a, b) => a + b, 0) / primary.length;
    const maxV = Math.max(...primary);
    document.getElementById("exp-stats-bar").textContent = `${series[0].name} · Avg: ${fmtNum(avg, 1)} · Peak: ${fmtNum(maxV, 1)} (${xLbls[i0]} to ${xLbls[i1]})`;

    drawLineChart(document.getElementById("exp-canvas"), document.getElementById("exp-tt"), {
      xLabels: xLbls,
      series,
      zoomRange: expZoom,
      onZoom: zr => { expZoom = zr; renderExplorer(); },
    });
  }

  document.getElementById("exp-csv").onclick = () => {
    if (!lastExplorerSeries) return;
    const header = ["TimeAgo", ...lastExplorerSeries.map(s => `"${s.name}"`)].join(",");
    const lines = [header];
    for (let i = 0; i < lastExplorerLabels.length; i++) {
      lines.push([lastExplorerLabels[i], ...lastExplorerSeries.map(s => s.data[i])].join(","));
    }
    const blob = new Blob([lines.join("\n")], { type: "text/csv" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `${M.world_name}_${expMode}_${DATA.windows[expWin].name}.csv`;
    a.click();
  };

  // =========================================================================
  // PLANETS & POWER
  // =========================================================================
  let pSort = { col: "eGwh", dir: -1 }, selectedPlanetFi = null;
  function renderPlanetsTable() {
    const rows = DATA.factories.map(f => {
      const g1 = (f.pow["0"]?.[1] || 0) / 60 / 1e6;
      const c1 = (f.pow["1"]?.[1] || 0) / 60 / 1e6;
      return {
        fi: f.fi, label: f.label, itemCount: f.itemCount,
        gen1m: g1, cons1m: c1, load: g1 > 0 ? (c1 / g1) : 0,
        eGwh: f.eConsJ / 3.6e12, genAll: (f.pow["0"]?.[6] || 0) / 3.6e12,
      };
    }).sort((a, b) => {
      const va = a[pSort.col], vb = b[pSort.col];
      return (typeof va === "string" ? va.localeCompare(vb) : va - vb) * pSort.dir;
    });

    document.getElementById("planets-tbody").innerHTML = rows.map(r => `
      <tr class="clickable" data-pfi="${r.fi}">
        <td class="mono">${r.fi}</td>
        <td>${r.label}</td>
        <td class="num">${r.itemCount}</td>
        <td class="num pos">${fmtPowerMW(r.gen1m)}</td>
        <td class="num neg">${fmtPowerMW(r.cons1m)}</td>
        <td class="num">${(r.load * 100).toFixed(1)}%</td>
        <td class="num">${fmtNum(r.eGwh, 2)}</td>
        <td class="num">${fmtNum(r.genAll, 2)}</td>
      </tr>
    `).join("");

    document.querySelectorAll("#planets-tbody [data-pfi]").forEach(tr => {
      tr.onclick = () => openPlanetDetail(Number(tr.dataset.pfi));
    });
  }
  document.querySelectorAll("#tab-planets th[data-psort]").forEach(th => {
    th.onclick = () => {
      const col = th.dataset.psort;
      pSort = { col, dir: pSort.col === col ? -pSort.dir : -1 };
      renderPlanetsTable();
    };
  });

  function openPlanetDetail(fi, winIdx = 3) {
    selectedPlanetFi = fi;
    const fac = DATA.factories[fi];
    const items = DATA.factoryItems.filter(x => x.fi === fi).sort((a, b) => (b.tot[6] + b.tot[13]) - (a.tot[6] + a.tot[13]));
    const box = document.getElementById("planet-detail");
    box.style.display = "block";
    box.innerHTML = `
      <div class="sec-head">
        <div>
          <div class="sec-title">${fac.label} (Factory #${fi})</div>
          <div class="sec-sub mono">${fac.itemCount} tracked items · All-time factory energy: ${fmtNum(fac.eConsJ / 3.6e12, 2)} GWh</div>
        </div>
        <div class="seg" id="pd-win">
          ${DATA.windows.map((w, i) => `<button class="seg-btn ${i === winIdx ? "active" : ""}" data-win="${i}">${w.name}</button>`).join("")}
        </div>
      </div>
      <div class="chart-box" style="margin-bottom:16px;"><canvas id="pd-canvas" class="chart"></canvas><div class="tooltip" id="pd-tt"></div></div>
      <div class="table-wrap" style="max-height:360px;">
        <table>
          <thead><tr><th>Item</th><th class="num">Prod 1m</th><th class="num">Cons 1m</th><th class="num">All-Time Prod</th><th class="num">All-Time Cons</th></tr></thead>
          <tbody>
            ${items.map(x => `
              <tr class="clickable" data-inspect="${x.id}">
                <td><div class="item-cell">${itemImg(x.id)}<span>${DATA.items[String(x.id)]?.name || x.id}</span></div></td>
                <td class="num c-cyan">${fmtInt(x.tot[1])}/m</td>
                <td class="num c-amber">${fmtInt(x.tot[8])}/m</td>
                <td class="num">${fmtInt(x.tot[6])}</td>
                <td class="num">${fmtInt(x.tot[13])}</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      </div>
    `;
    box.querySelectorAll("[data-inspect]").forEach(el => el.onclick = () => openItemDrawer(Number(el.dataset.inspect)));
    const drawPd = w => {
      const bSec = DATA.windows[w].bucketSec;
      const xLbls = Array.from({ length: 600 }, (_, i) => fmtTimeAgo((599 - i) * bSec));
      const pw = DATA.factoryPowerTS[String(fi)][w];
      drawLineChart(document.getElementById("pd-canvas"), document.getElementById("pd-tt"), {
        xLabels: xLbls,
        series: [
          { name: "Generation", color: "#34d399", data: pw[0] || Array(600).fill(0), fmt: fmtPowerMW, fill: "rgba(52,211,153,0.08)" },
          { name: "Consumption", color: "#fb7185", data: pw[1] || Array(600).fill(0), fmt: fmtPowerMW },
          { name: "Acc. Charge", color: "#f59e0b", data: pw[2] || Array(600).fill(0), fmt: fmtPowerMW },
        ],
      });
    };
    drawPd(winIdx);
    document.getElementById("pd-win").onclick = e => {
      if (!e.target.dataset.win) return;
      const w = Number(e.target.dataset.win);
      document.querySelectorAll("#pd-win .seg-btn").forEach(b => b.classList.toggle("active", Number(b.dataset.win) === w));
      drawPd(w);
    };
    box.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }
  renderPlanetsTable();

  // =========================================================================
  // GALAXY VEINS
  // =========================================================================
  const veinKeys = Object.keys(DATA.veinTypes).map(Number).sort((a, b) => a - b);
  let veinFilter = "all", veinQuery = "", veinSort = { col: "pid", dir: 1 }, selectedVeinFilter = null;

  document.getElementById("vein-cards").innerHTML = veinKeys.map(vid => {
    const amt = DATA.globalVeins[String(vid)] || 0;
    const pcnt = DATA.veinPlanetCount[String(vid)] || 0;
    const icon = veinIcon(vid);
    return `
      <div class="vein-card" data-vid="${vid}">
        ${icon ? `<img src="${icon}" alt="" />` : ""}
        <div>
          <div style="font-size:12px;font-weight:500;">${DATA.veinTypes[String(vid)]}</div>
          <div class="mono" style="font-size:15px;font-weight:600;">${fmtCompact(amt)}</div>
          <div class="sec-sub mono">${pcnt} planets</div>
        </div>
      </div>
    `;
  }).join("");
  document.querySelectorAll(".vein-card").forEach(el => {
    el.onclick = () => {
      const vid = Number(el.dataset.vid);
      selectedVeinFilter = selectedVeinFilter === vid ? null : vid;
      document.querySelectorAll(".vein-card").forEach(c => c.classList.toggle("active", Number(c.dataset.vid) === selectedVeinFilter));
      renderVeinsTable();
    };
  });

  document.getElementById("vein-thead").innerHTML = `<tr>
    <th data-vsort="pid">Planet</th>
    <th class="num" data-vsort="land">Land %</th>
    <th class="num" data-vsort="groups">Groups</th>
    ${veinKeys.map(v => `<th class="num" data-vsort="v_${v}">${DATA.veinTypes[String(v)].replace(" Crystal", "").replace(" Ore", "")}</th>`).join("")}
  </tr>`;

  function renderVeinsTable() {
    let rows = DATA.galaxyPlanets.slice();
    if (veinQuery) {
      const q = veinQuery.toLowerCase();
      rows = rows.filter(p => p.label.toLowerCase().includes(q) || String(p.pid).includes(q));
    }
    if (veinFilter === "rare") rows = rows.filter(p => Object.keys(p.veins).some(k => Number(k) >= 8));
    else if (veinFilter === "built") rows = rows.filter(p => p.builtFi !== null);
    else if (veinFilter === "unbuilt") rows = rows.filter(p => p.builtFi === null);
    if (selectedVeinFilter) rows = rows.filter(p => (p.veins[String(selectedVeinFilter)] || 0) > 0);

    rows.sort((a, b) => {
      const c = veinSort.col;
      const getV = p => c.startsWith("v_") ? (p.veins[c.slice(2)] || 0) : p[c];
      const va = getV(a), vb = getV(b);
      return (va - vb) * veinSort.dir;
    });

    document.getElementById("vein-count").textContent = `${rows.length} planets`;
    document.getElementById("vein-tbody").innerHTML = rows.map(p => `
      <tr>
        <td>
          ${p.label}
          ${p.builtFi !== null ? `<span class="badge badge-emerald">Built #${p.builtFi}</span>` : ""}
        </td>
        <td class="num">${(p.land * 100).toFixed(0)}%</td>
        <td class="num">${p.groups}</td>
        ${veinKeys.map(v => {
          const amt = p.veins[String(v)] || 0;
          return `<td class="num" style="color:${amt ? "var(--text)" : "var(--text-faint)"}">${amt ? fmtCompact(amt) : "·"}</td>`;
        }).join("")}
      </tr>
    `).join("");
  }

  document.getElementById("vein-search").oninput = e => { veinQuery = e.target.value.trim(); renderVeinsTable(); };
  document.getElementById("vein-filter").onclick = e => {
    if (!e.target.dataset.vf) return;
    veinFilter = e.target.dataset.vf;
    document.querySelectorAll("#vein-filter .seg-btn").forEach(b => b.classList.toggle("active", b.dataset.vf === veinFilter));
    renderVeinsTable();
  };
  document.querySelectorAll("#vein-thead th[data-vsort]").forEach(th => {
    th.onclick = () => {
      const col = th.dataset.vsort;
      veinSort = { col, dir: veinSort.col === col ? -veinSort.dir : -1 };
      renderVeinsTable();
    };
  });
  renderVeinsTable();

  window.addEventListener("resize", () => {
    if (document.getElementById("tab-overview").classList.contains("active")) renderOverviewCharts();
    if (document.getElementById("tab-explorer").classList.contains("active")) renderExplorer();
  });
})();
</script>
</body>
</html>
"""


def write_html(payload: dict[str, Any], out_path: str) -> str:
    """Serialize payload into the minimalistic self-contained HTML template."""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    # Escape </script> if present inside JSON string data
    json_str = json.dumps(payload, separators=(",", ":")).replace("</", "<\\/")
    title = html.escape(payload["meta"]["world_name"])
    page = HTML_TEMPLATE.replace("__TITLE__", title).replace("__JSON_DATA__", json_str)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(page)
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate a minimalistic interactive HTML dashboard (with real game icons & logo) from a DSP .dsv save."
    )
    parser.add_argument(
        "save_file",
        nargs="?",
        default=DEFAULT_SAVE_PATH,
        help="Path to the .dsv save file (defaults to Steam _lastexit_.dsv).",
    )
    parser.add_argument(
        "-o", "--output",
        default=None,
        help="Output .html path (defaults to <save_stem>_dashboard.html in the current directory).",
    )
    parser.add_argument(
        "--game-dir",
        default=DEFAULT_GAME_DIR,
        help="Path to the Dyson Sphere Program installation folder (for item names & icons).",
    )
    parser.add_argument(
        "--no-icons",
        action="store_true",
        help="Skip extracting icon/logo textures from DSPGAME_Data.",
    )
    args = parser.parse_args()

    save_path = os.path.expanduser(args.save_file)
    if not os.path.isfile(save_path):
        raise FileNotFoundError(f"Save file not found: {save_path}")

    if args.output:
        out_path = os.path.expanduser(args.output)
    else:
        stem = os.path.splitext(os.path.basename(save_path))[0]
        out_path = os.path.join(os.getcwd(), f"{stem}_dashboard.html")

    game_dir = os.path.expanduser(args.game_dir)
    id_to_name, id_to_icon = load_item_metadata(game_dir)
    parsed = parse_save_stats(save_path)
    item_ids = sorted({iid for f in parsed["factories"] for iid, *_ in f["products"]})

    if args.no_icons:
        icons = {"logos": {}, "items": {}, "veins": {}}
    else:
        icons = extract_game_icons(game_dir, item_ids, id_to_icon, icon_size=48)

    payload = build_payload(parsed, id_to_name, icons)
    write_html(payload, out_path)

    m = parsed["meta"]
    print(
        f"Generated {out_path} ({os.path.getsize(out_path):,} bytes) for "
        f"{m['world_name']} (v{m['game_version']}, {m['playtime_hours']:.2f}h, "
        f"{m['factory_count']} factories, {len(icons['items'])} item icons, "
        f"{len(icons['veins'])} vein icons, {len(icons['logos'])} logos)"
    )


if __name__ == "__main__":
    main()

