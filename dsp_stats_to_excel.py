#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["xlsxwriter>=3.2"]
# ///
"""Export all Dyson Sphere Program (.dsv) world statistics and graph time series to a formatted Excel (.xlsx) workbook."""

from __future__ import annotations

import argparse
import os
from collections import defaultdict
from typing import Any

import xlsxwriter

from dsp_parser import (
    DEFAULT_GAME_DIR,
    DEFAULT_SAVE_PATH,
    POWER_CAT_LABELS,
    SCIENCE_IDS,
    VEIN_TYPES,
    WINDOWS,
    format_planet_label,
    load_item_names,
    parse_save_stats,
)

EXCEL_MAX_ROWS = 1_048_576


class ChunkedSheetWriter:
    """Stream rows with header formatting, freeze panes, autofilter, and auto-rollover at 1,048,576 rows."""

    def __init__(
        self,
        wb: xlsxwriter.Workbook,
        base_name: str,
        headers: list[str],
        hdr_fmt: Any,
        col_widths: list[int] | None = None,
        col_formats: list[Any] | None = None,
    ):
        self.wb = wb
        self.base_name = base_name
        self.headers = headers
        self.hdr_fmt = hdr_fmt
        self.col_widths = col_widths
        self.col_formats = col_formats
        self.part = 0
        self.row = 0
        self.ws = None
        self._new_sheet()

    def _new_sheet(self) -> None:
        self.part += 1
        name = self.base_name if self.part == 1 else f"{self.base_name}_p{self.part}"
        self.ws = self.wb.add_worksheet(name[:31])
        self.ws.write_row(0, 0, self.headers, self.hdr_fmt)
        self.ws.freeze_panes(1, 0)
        self.ws.autofilter(0, 0, 0, len(self.headers) - 1)
        if self.col_widths:
            for c, w in enumerate(self.col_widths):
                fmt = self.col_formats[c] if self.col_formats and c < len(self.col_formats) else None
                self.ws.set_column(c, c, w, fmt)
        self.row = 1

    def write(self, values: list[Any]) -> None:
        if self.row >= EXCEL_MAX_ROWS:
            self._new_sheet()
        self.ws.write_row(self.row, 0, values)
        self.row += 1


def write_excel(parsed: dict[str, Any], id_to_name: dict[int, str], out_path: str) -> str:
    """Write a readable, formatted, chart-equipped Excel workbook containing every statistic."""
    meta = parsed["meta"]
    tech_hashes = parsed["tech_hashes"]
    factories = parsed["factories"]
    galaxy_planets = parsed["galaxy_planets"]
    first_create_ids = parsed["first_create_ids"]
    nonzero_favs = parsed["nonzero_favs"]
    kill_rows = parsed["kill_rows"]
    traffic_rows = parsed["traffic_rows"]

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb = xlsxwriter.Workbook(out_path, {"constant_memory": True})

    title_fmt = wb.add_format({"bold": True, "font_size": 16, "font_color": "#1F4E78"})
    sec_fmt = wb.add_format({"bold": True, "font_size": 11, "bg_color": "#D9E1F2", "font_color": "#1F4E78", "border": 1})
    hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "border": 1})
    lbl_fmt = wb.add_format({"bold": True, "bg_color": "#F2F4F8", "border": 1})
    val_txt_fmt = wb.add_format({"border": 1})
    int_fmt = wb.add_format({"num_format": "#,##0"})
    dec_fmt = wb.add_format({"num_format": "#,##0.00"})
    pct_fmt = wb.add_format({"num_format": "0.0%"})
    card_int_fmt = wb.add_format({"num_format": "#,##0", "border": 1})
    card_dec_fmt = wb.add_format({"num_format": "#,##0.00", "border": 1})
    card_pct_fmt = wb.add_format({"num_format": "0.0%", "border": 1})
    pos_fmt = wb.add_format({"font_color": "#006100", "bg_color": "#C6EFCE"})
    neg_fmt = wb.add_format({"font_color": "#9C0006", "bg_color": "#FFC7CE"})

    global_items: dict[int, list[int]] = defaultdict(lambda: [0] * 14)
    global_fac_cnt: dict[int, int] = defaultdict(int)
    for fac in factories:
        for iid, _, _, tot in fac["products"]:
            global_fac_cnt[iid] += 1
            for j in range(min(len(tot), 14)):
                global_items[iid][j] += tot[j]

    sorted_global_items = sorted(global_items.items(), key=lambda kv: kv[1][6], reverse=True)
    global_veins: dict[int, int] = defaultdict(int)
    for gp in galaxy_planets:
        for vt, amt in gp["veins"].items():
            global_veins[vt] += amt

    pow_gen_1m_mw = sum(
        (next((ptot[1] for pi, _, _, ptot in f["powers"] if pi == 0), 0) / 60.0 / 1e6) for f in factories
    )
    pow_cons_1m_mw = sum(
        (next((ptot[1] for pi, _, _, ptot in f["powers"] if pi == 1), 0) / 60.0 / 1e6) for f in factories
    )
    pow_gen_all_gwh = sum(
        (next((ptot[-1] for pi, _, _, ptot in f["powers"] if pi == 0), 0) / 3.6e12) for f in factories
    )
    pow_cons_all_gwh = sum(
        (next((ptot[-1] for pi, _, _, ptot in f["powers"] if pi == 1), 0) / 3.6e12) for f in factories
    )

    # 1. Dashboard
    dash = wb.add_worksheet("Dashboard")
    dash.hide_gridlines(2)
    dash.set_column(0, 0, 32)
    dash.set_column(1, 1, 22)
    dash.set_column(2, 2, 18)
    dash.set_column(3, 3, 18)
    dash.set_column(4, 4, 4)

    dash.write(0, 0, f"Dyson Sphere Program — World Statistics ({meta['world_name']})", title_fmt)

    dash.write_row(2, 0, ["World & Save Profile", "Value"], sec_fmt)
    world_kpis = [
        ("World Name", meta["world_name"], val_txt_fmt),
        ("Player Account", meta["user_name"], val_txt_fmt),
        ("Game Version", meta["game_version"], val_txt_fmt),
        ("Created Version", meta["created_version"], val_txt_fmt),
        ("Last Saved (UTC)", meta["saved_utc"], val_txt_fmt),
        ("Playtime (Hours)", meta["playtime_hours"], card_dec_fmt),
        ("Galaxy Seed", meta["galaxy_seed"], card_int_fmt),
        ("Star Count", meta["star_count"], card_int_fmt),
        ("Resource Multiplier", meta["resource_multiplier"], card_dec_fmt),
        ("Explored Planets", meta["explored_planets_count"], card_int_fmt),
        ("Active Factory Planets", meta["factory_count"], card_int_fmt),
        ("Tracked Factory-Item Pairs", meta["tracked_factory_item_rows"], card_int_fmt),
        ("Dyson Sphere Power (GW)", meta["dyson_sphere_gen_GW"], card_dec_fmt),
    ]
    r = 3
    for k, v, fmt in world_kpis:
        dash.write(r, 0, k, lbl_fmt)
        dash.write(r, 1, v, fmt)
        r += 1

    r += 1
    dash.write_row(r, 0, ["Power & Research Snapshot", "Value"], sec_fmt)
    r += 1
    power_kpis = [
        ("Power Generation (1m avg MW)", pow_gen_1m_mw, card_dec_fmt),
        ("Power Consumption (1m avg MW)", pow_cons_1m_mw, card_dec_fmt),
        ("Grid Load % (Cons / Gen)", (pow_cons_1m_mw / pow_gen_1m_mw) if pow_gen_1m_mw else 0.0, card_pct_fmt),
        ("All-Time Generation (GWh)", pow_gen_all_gwh, card_dec_fmt),
        ("All-Time Consumption (GWh)", pow_cons_all_gwh, card_dec_fmt),
        ("Factory Energy Consumed (GWh)", meta["total_factory_energy_consumption_GWh"], card_dec_fmt),
        ("Research Hashes (Last 1m)", meta["tech_hashes_last_1m"], card_int_fmt),
        ("Research Hashes (5m Buffer)", meta["tech_hashes_buffer_total"], card_int_fmt),
    ]
    for k, v, fmt in power_kpis:
        dash.write(r, 0, k, lbl_fmt)
        dash.write(r, 1, v, fmt)
        r += 1

    r += 1
    dash.write_row(r, 0, ["Science Matrix", "Prod / min", "Cons / min", "All-Time Prod"], sec_fmt)
    r += 1
    sci_start_row = r
    for sid in SCIENCE_IDS:
        t = global_items.get(sid, [0] * 14)
        dash.write(r, 0, id_to_name.get(sid, f"Item {sid}"), lbl_fmt)
        dash.write(r, 1, t[1], card_int_fmt)
        dash.write(r, 2, t[8], card_int_fmt)
        dash.write(r, 3, t[6], card_int_fmt)
        r += 1
    sci_end_row = r - 1

    r += 1
    dash.write_row(r, 0, ["Galaxy Vein Reserves", "Remaining Amount"], sec_fmt)
    r += 1
    for vt, vname in VEIN_TYPES.items():
        if global_veins.get(vt, 0) > 0:
            dash.write(r, 0, vname, lbl_fmt)
            dash.write(r, 1, global_veins[vt], card_int_fmt)
            r += 1

    top_n = min(15, len(sorted_global_items))
    if top_n > 0:
        c1 = wb.add_chart({"type": "bar"})
        c1.add_series({
            "name": "All-Time Produced",
            "categories": ["Global_Items_Summary", 1, 1, top_n, 1],
            "values": ["Global_Items_Summary", 1, 12, top_n, 12],
            "fill": {"color": "#2F75B5"},
        })
        c1.add_series({
            "name": "All-Time Consumed",
            "categories": ["Global_Items_Summary", 1, 1, top_n, 1],
            "values": ["Global_Items_Summary", 1, 19, top_n, 19],
            "fill": {"color": "#ED7D31"},
        })
        c1.set_title({"name": "Top 15 Items — All-Time Produced vs Consumed"})
        c1.set_y_axis({"reverse": True})
        c1.set_size({"width": 660, "height": 380})
        dash.insert_chart("F2", c1)

    c2 = wb.add_chart({"type": "column"})
    c2.add_series({
        "name": "Prod / min",
        "categories": ["Dashboard", sci_start_row, 0, sci_end_row, 0],
        "values": ["Dashboard", sci_start_row, 1, sci_end_row, 1],
        "fill": {"color": "#4472C4"},
    })
    c2.add_series({
        "name": "Cons / min",
        "categories": ["Dashboard", sci_start_row, 0, sci_end_row, 0],
        "values": ["Dashboard", sci_start_row, 2, sci_end_row, 2],
        "fill": {"color": "#C00000"},
    })
    c2.set_title({"name": "Science Matrices — Current Rate (/min)"})
    c2.set_size({"width": 660, "height": 340})
    dash.insert_chart("P2", c2)

    c3 = wb.add_chart({"type": "line"})
    c3.add_series({
        "name": "Generation (MW)",
        "categories": ["Global_Power_TS", 1801, 3, 2400, 3],
        "values": ["Global_Power_TS", 1801, 5, 2400, 5],
        "line": {"color": "#548235", "width": 1.75},
    })
    c3.add_series({
        "name": "Consumption (MW)",
        "categories": ["Global_Power_TS", 1801, 3, 2400, 3],
        "values": ["Global_Power_TS", 1801, 6, 2400, 6],
        "line": {"color": "#C00000", "width": 1.75},
    })
    c3.set_title({"name": "Galaxy Power — Last 1 Hour (MW)"})
    c3.set_x_axis({"name": "Minutes Ago"})
    c3.set_y_axis({"name": "MW"})
    c3.set_size({"width": 660, "height": 340})
    dash.insert_chart("F22", c3)

    c4 = wb.add_chart({"type": "line"})
    c4.add_series({
        "name": "Generation (MW)",
        "categories": ["Global_Power_TS", 3001, 4, 3600, 4],
        "values": ["Global_Power_TS", 3001, 5, 3600, 5],
        "line": {"color": "#548235", "width": 1.75},
    })
    c4.add_series({
        "name": "Consumption (MW)",
        "categories": ["Global_Power_TS", 3001, 4, 3600, 4],
        "values": ["Global_Power_TS", 3001, 6, 3600, 6],
        "line": {"color": "#C00000", "width": 1.75},
    })
    c4.set_title({"name": "Galaxy Power — Last 100 Hours (MW)"})
    c4.set_x_axis({"name": "Hours Ago"})
    c4.set_y_axis({"name": "MW"})
    c4.set_size({"width": 660, "height": 340})
    dash.insert_chart("P22", c4)

    if tech_hashes:
        c5 = wb.add_chart({"type": "line"})
        c5.add_series({
            "name": "Hashes / sec",
            "categories": ["Research_History_TS", 1, 1, len(tech_hashes), 1],
            "values": ["Research_History_TS", 1, 2, len(tech_hashes), 2],
            "line": {"color": "#7030A0", "width": 1.75},
        })
        c5.set_title({"name": "Research Speed — Last 5 Minutes (Hashes/s)"})
        c5.set_x_axis({"name": "Seconds Ago"})
        c5.set_size({"width": 660, "height": 320})
        dash.insert_chart("F41", c5)

    c6 = wb.add_chart({"type": "line"})
    c6.add_series({
        "name": "Universe Matrix Prod/min",
        "categories": ["Global_KeyItems_10h", 1, 1, 600, 1],
        "values": ["Global_KeyItems_10h", 1, 2, 600, 2],
        "line": {"color": "#00B0F0", "width": 1.75},
    })
    c6.add_series({
        "name": "Universe Matrix Cons/min",
        "categories": ["Global_KeyItems_10h", 1, 1, 600, 1],
        "values": ["Global_KeyItems_10h", 1, 3, 600, 3],
        "line": {"color": "#7030A0", "width": 1.5},
    })
    c6.add_series({
        "name": "Solar Sail Prod/min",
        "categories": ["Global_KeyItems_10h", 1, 1, 600, 1],
        "values": ["Global_KeyItems_10h", 1, 4, 600, 4],
        "line": {"color": "#FFC000", "width": 1.5},
    })
    c6.set_title({"name": "Universe Matrix & Solar Sail — Last 10 Hours (/min)"})
    c6.set_x_axis({"name": "Hours Ago"})
    c6.set_y_axis({"name": "Items / min"})
    c6.set_size({"width": 660, "height": 320})
    dash.insert_chart("P41", c6)

    # 2. Global_Items_Summary
    fc_set = set(first_create_ids)
    fav_set = {v for _, v in nonzero_favs}

    ws = wb.add_worksheet("Global_Items_Summary")
    gis_headers = [
        "ItemID", "ItemName", "FactoriesTracking",
        "Prod_1m_PerMin", "Cons_1m_PerMin", "Net_1m_PerMin",
        "Prod_10s", "Prod_1m", "Prod_10m", "Prod_1h", "Prod_10h", "Prod_100h", "Prod_Total",
        "Cons_10s", "Cons_1m", "Cons_10m", "Cons_1h", "Cons_10h", "Cons_100h", "Cons_Total",
        "Net_Total", "IsFirstCreated", "IsFavorite",
    ]
    ws.write_row(0, 0, gis_headers, hdr_fmt)
    ws.freeze_panes(1, 2)
    ws.autofilter(0, 0, max(1, len(sorted_global_items)), len(gis_headers) - 1)
    ws.set_column(0, 0, 10, int_fmt)
    ws.set_column(1, 1, 32)
    ws.set_column(2, 20, 16, int_fmt)
    ws.set_column(21, 22, 14)

    for r, (iid, t) in enumerate(sorted_global_items, start=1):
        ws.write_row(
            r,
            0,
            [
                iid, id_to_name.get(iid, f"Unknown_{iid}"), global_fac_cnt[iid],
                t[1], t[8], t[1] - t[8], *t[:14], t[6] - t[13], iid in fc_set, iid in fav_set,
            ],
        )
    if sorted_global_items:
        ws.conditional_format(1, 5, len(sorted_global_items), 5, {"type": "cell", "criteria": ">", "value": 0, "format": pos_fmt})
        ws.conditional_format(1, 5, len(sorted_global_items), 5, {"type": "cell", "criteria": "<", "value": 0, "format": neg_fmt})
        ws.conditional_format(1, 20, len(sorted_global_items), 20, {"type": "cell", "criteria": ">", "value": 0, "format": pos_fmt})
        ws.conditional_format(1, 20, len(sorted_global_items), 20, {"type": "cell", "criteria": "<", "value": 0, "format": neg_fmt})

    # 3. Factory_Summary
    ws = wb.add_worksheet("Factory_Summary")
    fs_headers = [
        "FactoryIndex", "PlanetID", "PlanetLabel", "PlanetKind", "TrackedItems",
        "EnergyCons_TJ", "EnergyCons_GWh",
        "Gen_1m_MW", "Cons_1m_MW", "GridLoad_Pct",
        "Gen_AllTime_GWh", "Cons_AllTime_GWh",
        "AccCharge_AllTime_GJ", "AccDisch_AllTime_GJ", "Cat4_AllTime_GJ", "Cat5_AllTime_GJ",
    ]
    ws.write_row(0, 0, fs_headers, hdr_fmt)
    ws.freeze_panes(1, 3)
    ws.autofilter(0, 0, max(1, len(factories)), len(fs_headers) - 1)
    ws.set_column(0, 1, 12, int_fmt)
    ws.set_column(2, 2, 30)
    ws.set_column(3, 3, 14)
    ws.set_column(4, 4, 14, int_fmt)
    ws.set_column(5, 8, 16, dec_fmt)
    ws.set_column(9, 9, 14, pct_fmt)
    ws.set_column(10, 15, 18, dec_fmt)

    for r, fac in enumerate(factories, start=1):
        p = {pi: ptot for pi, _, _, ptot in fac["powers"]}
        gen_1m_mw = (p[0][1] / 60.0 / 1e6) if 0 in p and len(p[0]) > 1 else 0.0
        cons_1m_mw = (p[1][1] / 60.0 / 1e6) if 1 in p and len(p[1]) > 1 else 0.0
        load_pct = (cons_1m_mw / gen_1m_mw) if gen_1m_mw > 0 else 0.0
        kind = "Gas Giant" if fac["is_gas"] else ("Terrestrial" if fac["is_gas"] is False else "Unknown")
        ws.write_row(
            r,
            0,
            [
                fac["fi"], fac["pid"] or 0, fac["planet_label"], kind, len(fac["products"]),
                fac["energy_consumption"] / 1e12, fac["energy_consumption"] / 3.6e12,
                gen_1m_mw, cons_1m_mw, load_pct,
                (p[0][-1] / 3.6e12) if 0 in p and p[0] else 0.0,
                (p[1][-1] / 3.6e12) if 1 in p and p[1] else 0.0,
                (p[2][-1] / 1e9) if 2 in p and p[2] else 0.0,
                (p[3][-1] / 1e9) if 3 in p and p[3] else 0.0,
                (p[4][-1] / 1e9) if 4 in p and p[4] else 0.0,
                (p[5][-1] / 1e9) if 5 in p and p[5] else 0.0,
            ],
        )

    # 4. Galaxy_Vein_Summary & Galaxy_Planet_Veins
    vein_ids = sorted(VEIN_TYPES.keys())
    ws = wb.add_worksheet("Galaxy_Vein_Summary")
    ws.write_row(0, 0, ["VeinTypeID", "ResourceName", "TotalRemainingVeins", "PlanetsWithResource"], hdr_fmt)
    ws.freeze_panes(1, 0)
    ws.set_column(0, 0, 12, int_fmt)
    ws.set_column(1, 1, 30)
    ws.set_column(2, 3, 22, int_fmt)
    for r, vt in enumerate(vein_ids, start=1):
        p_cnt = sum(1 for gp in galaxy_planets if gp["veins"].get(vt, 0) > 0)
        ws.write_row(r, 0, [vt, VEIN_TYPES[vt], global_veins.get(vt, 0), p_cnt])

    ws = wb.add_worksheet("Galaxy_Planet_Veins")
    gp_headers = ["PlanetID", "StarIndex", "OrbitIndex", "PlanetLabel", "LandPercent", "VeinGroups", *[VEIN_TYPES[v] for v in vein_ids]]
    ws.write_row(0, 0, gp_headers, hdr_fmt)
    ws.freeze_panes(1, 4)
    ws.autofilter(0, 0, max(1, len(galaxy_planets)), len(gp_headers) - 1)
    ws.set_column(0, 2, 12, int_fmt)
    ws.set_column(3, 3, 24)
    ws.set_column(4, 4, 14, pct_fmt)
    ws.set_column(5, len(gp_headers) - 1, 18, int_fmt)
    fac_pid_map = {f["pid"]: (f["fi"] == 0, f["is_gas"]) for f in factories if f["pid"]}
    for r, gp in enumerate(galaxy_planets, start=1):
        pid = gp["pid"]
        is_st, is_g = fac_pid_map.get(pid, (False, None))
        ws.write_row(
            r,
            0,
            [
                pid, pid // 100, pid % 100, format_planet_label(pid, is_g, is_starter=is_st),
                gp["land"], gp["vein_groups"], *[gp["veins"].get(vt, 0) for vt in vein_ids],
            ],
        )

    # 5. Factory_Items_Summary
    fis_headers = [
        "FactoryIndex", "PlanetID", "PlanetLabel", "ItemID", "ItemName",
        "Prod_1m_PerMin", "Cons_1m_PerMin", "Net_1m_PerMin",
        "Prod_10s", "Prod_1m", "Prod_10m", "Prod_1h", "Prod_10h", "Prod_100h", "Prod_Total",
        "Cons_10s", "Cons_1m", "Cons_10m", "Cons_1h", "Cons_10h", "Cons_100h", "Cons_Total",
        "Net_Total", *[f"Cursor_{i}" for i in range(12)],
    ]
    ws = wb.add_worksheet("Factory_Items_Summary")
    ws.write_row(0, 0, fis_headers, hdr_fmt)
    ws.freeze_panes(1, 5)
    ws.autofilter(0, 0, max(1, meta["tracked_factory_item_rows"]), len(fis_headers) - 1)
    ws.set_column(0, 1, 12, int_fmt)
    ws.set_column(2, 2, 28)
    ws.set_column(3, 3, 10, int_fmt)
    ws.set_column(4, 4, 30)
    ws.set_column(5, len(fis_headers) - 1, 15, int_fmt)

    r = 1
    for fac in factories:
        fi, pid, plabel = fac["fi"], fac["pid"] or 0, fac["planet_label"]
        for iid, _, cursors, tot in fac["products"]:
            ws.write_row(
                r,
                0,
                [
                    fi, pid, plabel, iid, id_to_name.get(iid, f"Unknown_{iid}"),
                    tot[1], tot[8], tot[1] - tot[8], *tot[:14], tot[6] - tot[13], *cursors[:12],
                ],
            )
            r += 1

    # 6. Factory_Power_Summary
    fps_headers = [
        "FactoryIndex", "PlanetID", "PlanetLabel", "PowerCategoryIndex", "PowerCategoryLabel",
        "Avg_1m_MW", "AllTime_GWh",
        "Total_10s_J", "Total_1m_J", "Total_10m_J", "Total_1h_J", "Total_10h_J", "Total_100h_J", "Total_AllTime_J",
        *[f"Cursor_{i}" for i in range(6)],
    ]
    ws = wb.add_worksheet("Factory_Power_Summary")
    ws.write_row(0, 0, fps_headers, hdr_fmt)
    ws.freeze_panes(1, 5)
    ws.autofilter(0, 0, max(1, meta["tracked_factory_power_rows"]), len(fps_headers) - 1)
    ws.set_column(0, 1, 12, int_fmt)
    ws.set_column(2, 2, 28)
    ws.set_column(3, 3, 16, int_fmt)
    ws.set_column(4, 4, 24)
    ws.set_column(5, 6, 16, dec_fmt)
    ws.set_column(7, len(fps_headers) - 1, 18, int_fmt)

    r = 1
    for fac in factories:
        fi, pid, plabel = fac["fi"], fac["pid"] or 0, fac["planet_label"]
        for pi, _, pcursors, ptot in fac["powers"]:
            pt_pad = list(ptot[:7]) + [0] * max(0, 7 - len(ptot))
            ws.write_row(
                r,
                0,
                [
                    fi, pid, plabel, pi, POWER_CAT_LABELS.get(pi, f"Category_{pi}"),
                    pt_pad[1] / 60.0 / 1e6, pt_pad[6] / 3.6e12, *pt_pad, *pcursors[:6],
                ],
            )
            r += 1

    # 7. FirstCreated_IDs & Research_History_TS
    ws = wb.add_worksheet("FirstCreated_IDs")
    ws.write_row(0, 0, ["OrderIndex", "ItemID", "ItemName"], hdr_fmt)
    ws.freeze_panes(1, 0)
    ws.set_column(0, 1, 14, int_fmt)
    ws.set_column(2, 2, 32)
    for r, iid in enumerate(first_create_ids, start=1):
        ws.write_row(r, 0, [r - 1, iid, id_to_name.get(iid, f"Unknown_{iid}")])

    ws = wb.add_worksheet("Research_History_TS")
    ws.write_row(0, 0, ["SampleIndex", "SecondsAgo", "TechHashes_PerSec"], hdr_fmt)
    ws.freeze_panes(1, 0)
    ws.set_column(0, 2, 20, int_fmt)
    n_th = len(tech_hashes)
    for r, val in enumerate(tech_hashes, start=1):
        idx = r - 1
        ws.write_row(r, 0, [idx, n_th - 1 - idx, val])

    # 8. Global_Power_TS
    gp_ts = wb.add_worksheet("Global_Power_TS")
    gp_ts_headers = [
        "Window", "SampleAgeIndex", "SecondsAgo", "MinutesAgo", "HoursAgo",
        "Gen_MW", "Cons_MW", "NetSurplus_MW", "AccCharge_MW", "AccDisch_MW", "Cat4_MW", "Cat5_MW",
    ]
    gp_ts.write_row(0, 0, gp_ts_headers, hdr_fmt)
    gp_ts.freeze_panes(1, 2)
    gp_ts.autofilter(0, 0, 3600, len(gp_ts_headers) - 1)
    gp_ts.set_column(0, 0, 10)
    gp_ts.set_column(1, 1, 14, int_fmt)
    gp_ts.set_column(2, 11, 15, dec_fmt)

    r = 1
    for w_idx, (w_name, bucket_sec) in enumerate(WINDOWS):
        base = w_idx * 600
        scale_mw = 1.0 / (bucket_sec * 1e6)
        cat_series = [[0.0] * 600 for _ in range(6)]
        for fac in factories:
            for pi, eng, pcursors, _ in fac["powers"]:
                if pi < 6:
                    cur_local = (pcursors[w_idx] - base) % 600
                    for age in range(600):
                        cat_series[pi][age] += eng[base + ((cur_local + age) % 600)] * scale_mw
        for age in range(600):
            sec_ago = (599 - age) * bucket_sec
            gen_mw, cons_mw = cat_series[0][age], cat_series[1][age]
            gp_ts.write_row(
                r,
                0,
                [
                    w_name, age, sec_ago, sec_ago / 60.0, sec_ago / 3600.0,
                    gen_mw, cons_mw, gen_mw - cons_mw,
                    cat_series[2][age], cat_series[3][age], cat_series[4][age], cat_series[5][age],
                ],
            )
            r += 1

    # 9. Global_KeyItems_10h
    ws_key = wb.add_worksheet("Global_KeyItems_10h")
    ws_key.write_row(
        0,
        0,
        [
            "SampleAgeIndex", "HoursAgo",
            "UniverseMatrix_Prod_PerMin", "UniverseMatrix_Cons_PerMin",
            "SolarSail_Prod_PerMin", "SolarSail_Cons_PerMin",
            "Rocket_Prod_PerMin", "Rocket_Cons_PerMin",
        ],
        hdr_fmt,
    )
    ws_key.freeze_panes(1, 2)
    ws_key.set_column(0, 0, 14, int_fmt)
    ws_key.set_column(1, 7, 24, dec_fmt)

    w_idx_10h, b_sec_10h = 4, 60.0
    p_base_10h, c_base_10h = w_idx_10h * 600, 3600 + w_idx_10h * 600
    key_agg = {iid: ([0] * 600, [0] * 600) for iid in (6006, 1501, 1503)}
    for fac in factories:
        for iid, cnt, cursors, _ in fac["products"]:
            if iid in key_agg:
                p_cur = (cursors[w_idx_10h] - p_base_10h) % 600
                c_cur = (cursors[6 + w_idx_10h] - c_base_10h) % 600
                pa, ca = key_agg[iid]
                for age in range(600):
                    pa[age] += cnt[p_base_10h + ((p_cur + age) % 600)]
                    ca[age] += cnt[c_base_10h + ((c_cur + age) % 600)]
    for age in range(600):
        hrs_ago = ((599 - age) * b_sec_10h) / 3600.0
        ws_key.write_row(
            age + 1,
            0,
            [
                age, hrs_ago,
                key_agg[6006][0][age], key_agg[6006][1][age],
                key_agg[1501][0][age], key_agg[1501][1][age],
                key_agg[1503][0][age], key_agg[1503][1][age],
            ],
        )

    # 10. Global_Items_TS
    git_writer = ChunkedSheetWriter(
        wb,
        "Global_Items_TS",
        ["Window", "ItemID", "ItemName", "SampleAgeIndex", "SecondsAgo", "MinutesAgo", "HoursAgo", "Produced", "Consumed", "Prod_Rate_PerMin", "Cons_Rate_PerMin"],
        hdr_fmt,
        col_widths=[10, 10, 30, 14, 14, 14, 14, 14, 14, 16, 16],
        col_formats=[None, int_fmt, None, int_fmt, dec_fmt, dec_fmt, dec_fmt, int_fmt, int_fmt, dec_fmt, dec_fmt],
    )
    for w_idx, (w_name, bucket_sec) in enumerate(WINDOWS):
        p_base, c_base = w_idx * 600, 3600 + w_idx * 600
        per_min_mult = 60.0 / bucket_sec
        agg_prod: dict[int, list[int]] = defaultdict(lambda: [0] * 600)
        agg_cons: dict[int, list[int]] = defaultdict(lambda: [0] * 600)
        for fac in factories:
            for iid, cnt, cursors, _ in fac["products"]:
                p_cur = (cursors[w_idx] - p_base) % 600
                c_cur = (cursors[6 + w_idx] - c_base) % 600
                ap, ac = agg_prod[iid], agg_cons[iid]
                for age in range(600):
                    ap[age] += cnt[p_base + ((p_cur + age) % 600)]
                    ac[age] += cnt[c_base + ((c_cur + age) % 600)]
        for iid, _ in sorted_global_items:
            iname = id_to_name.get(iid, f"Unknown_{iid}")
            ap, ac = agg_prod[iid], agg_cons[iid]
            for age in range(600):
                sec_ago = (599 - age) * bucket_sec
                pv, cv = ap[age], ac[age]
                git_writer.write([
                    w_name, iid, iname, age, sec_ago, sec_ago / 60.0, sec_ago / 3600.0,
                    pv, cv, pv * per_min_mult, cv * per_min_mult,
                ])

    # 11. Power_TimeSeries
    pow_writer = ChunkedSheetWriter(
        wb,
        "Power_TimeSeries",
        [
            "FactoryIndex", "PlanetID", "PlanetLabel", "PowerCategoryIndex", "PowerCategoryLabel",
            "Window", "SampleAgeIndex", "RawBufferIndex", "SecondsAgo", "MinutesAgo", "HoursAgo",
            "Energy_J", "AvgPower_MW",
        ],
        hdr_fmt,
        col_widths=[12, 10, 28, 16, 24, 10, 14, 14, 14, 14, 14, 18, 14],
        col_formats=[int_fmt, int_fmt, None, int_fmt, None, None, int_fmt, int_fmt, dec_fmt, dec_fmt, dec_fmt, int_fmt, dec_fmt],
    )
    for fac in factories:
        fi, pid, plabel = fac["fi"], fac["pid"] or 0, fac["planet_label"]
        for pi, eng, pcursors, _ in fac["powers"]:
            cat_label = POWER_CAT_LABELS.get(pi, f"Category_{pi}")
            for w_idx, (w_name, bucket_sec) in enumerate(WINDOWS):
                base = w_idx * 600
                cur_local = (pcursors[w_idx] - base) % 600
                scale_mw = 1.0 / (bucket_sec * 1e6)
                for age in range(600):
                    buf_idx = base + ((cur_local + age) % 600)
                    e_val = eng[buf_idx]
                    sec_ago = (599 - age) * bucket_sec
                    pow_writer.write([
                        fi, pid, plabel, pi, cat_label, w_name, age, buf_idx,
                        sec_ago, sec_ago / 60.0, sec_ago / 3600.0, e_val, e_val * scale_mw,
                    ])

    # 12. Items_TS_10s..Items_TS_100h
    for w_idx, (w_name, bucket_sec) in enumerate(WINDOWS):
        item_writer = ChunkedSheetWriter(
            wb,
            f"Items_TS_{w_name}",
            [
                "FactoryIndex", "PlanetID", "PlanetLabel", "ItemID", "ItemName",
                "SampleAgeIndex", "SecondsAgo", "MinutesAgo", "HoursAgo",
                "Produced", "Consumed", "Prod_Rate_PerMin", "Cons_Rate_PerMin",
            ],
            hdr_fmt,
            col_widths=[12, 10, 28, 10, 30, 14, 14, 14, 14, 14, 14, 16, 16],
            col_formats=[int_fmt, int_fmt, None, int_fmt, None, int_fmt, dec_fmt, dec_fmt, dec_fmt, int_fmt, int_fmt, dec_fmt, dec_fmt],
        )
        prod_base, cons_base = w_idx * 600, 3600 + w_idx * 600
        per_min_mult = 60.0 / bucket_sec
        for fac in factories:
            fi, pid, plabel = fac["fi"], fac["pid"] or 0, fac["planet_label"]
            for iid, cnt, cursors, _ in fac["products"]:
                iname = id_to_name.get(iid, f"Unknown_{iid}")
                p_cur = (cursors[w_idx] - prod_base) % 600
                c_cur = (cursors[6 + w_idx] - cons_base) % 600
                for age in range(600):
                    p_val = cnt[prod_base + ((p_cur + age) % 600)]
                    c_val = cnt[cons_base + ((c_cur + age) % 600)]
                    sec_ago = (599 - age) * bucket_sec
                    item_writer.write([
                        fi, pid, plabel, iid, iname, age,
                        sec_ago, sec_ago / 60.0, sec_ago / 3600.0,
                        p_val, c_val, p_val * per_min_mult, c_val * per_min_mult,
                    ])

    # 13. Kill & Traffic (when active)
    if kill_rows:
        ws = wb.add_worksheet("Kill_Summary")
        ws.write_row(
            0, 0,
            ["Scope", "ScopeIndex", "ModelIndex", *[f"Total_{i}" for i in range(7)], *[f"Cursor_{i}" for i in range(6)]],
            hdr_fmt,
        )
        ws.freeze_panes(1, 0)
        for r, (scope, sidx, model_idx, _, cursors, tot) in enumerate(kill_rows, start=1):
            ws.write_row(r, 0, [scope, sidx, model_idx, *tot[:7], *cursors[:6]])

        kill_writer = ChunkedSheetWriter(
            wb,
            "Kill_TimeSeries",
            ["Scope", "ScopeIndex", "ModelIndex", "Window", "SampleAgeIndex", "SecondsAgo", "Kills"],
            hdr_fmt,
        )
        for scope, sidx, model_idx, cnt, cursors, _ in kill_rows:
            for w_idx, (w_name, bucket_sec) in enumerate(WINDOWS):
                base = w_idx * 600
                cur_local = (cursors[w_idx] - base) % 600
                for age in range(600):
                    val = cnt[base + ((cur_local + age) % 600)]
                    kill_writer.write([scope, sidx, model_idx, w_name, age, (599 - age) * bucket_sec, val])

    if traffic_rows:
        ws = wb.add_worksheet("Traffic_Summary")
        ws.write_row(
            0, 0,
            ["Scope", "ScopeIndex", "ItemID", "ItemName", *[f"Total_{i}" for i in range(21)], *[f"Cursor_{i}" for i in range(18)]],
            hdr_fmt,
        )
        ws.freeze_panes(1, 0)
        for r, (scope, sidx, iid, _, cursors, tot) in enumerate(traffic_rows, start=1):
            ws.write_row(r, 0, [scope, sidx, iid, id_to_name.get(iid, f"Unknown_{iid}"), *tot[:21], *cursors[:18]])

        traf_writer = ChunkedSheetWriter(
            wb,
            "Traffic_TimeSeries",
            ["Scope", "ScopeIndex", "ItemID", "ItemName", "SeriesIdx", "SampleAgeIndex", "Count"],
            hdr_fmt,
        )
        for scope, sidx, iid, cnt, cursors, _ in traffic_rows:
            iname = id_to_name.get(iid, f"Unknown_{iid}")
            n_series = len(cursors)
            win_len = len(cnt) // n_series if n_series else 0
            for s_idx in range(n_series):
                base = s_idx * win_len
                cur_local = (cursors[s_idx] - base) % win_len
                for age in range(win_len):
                    val = cnt[base + ((cur_local + age) % win_len)]
                    traf_writer.write([scope, sidx, iid, iname, s_idx, age, val])

    wb.close()
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Export all Dyson Sphere Program (.dsv) statistics and time-series graphs to a formatted Excel (.xlsx) workbook."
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
        help="Output .xlsx path (defaults to <save_stem>_all_statistics.xlsx in the current directory).",
    )
    parser.add_argument(
        "--game-dir",
        default=DEFAULT_GAME_DIR,
        help="Path to the Dyson Sphere Program installation folder (for item name lookup).",
    )
    args = parser.parse_args()

    save_path = os.path.expanduser(args.save_file)
    if not os.path.isfile(save_path):
        raise FileNotFoundError(f"Save file not found: {save_path}")

    if args.output:
        out_path = os.path.expanduser(args.output)
    else:
        stem = os.path.splitext(os.path.basename(save_path))[0]
        out_path = os.path.join(os.getcwd(), f"{stem}_all_statistics.xlsx")

    id_to_name = load_item_names(os.path.expanduser(args.game_dir))
    parsed = parse_save_stats(save_path)
    write_excel(parsed, id_to_name, out_path)

    m = parsed["meta"]
    print(
        f"Exported {os.path.basename(save_path)} ({m['world_name']}, v{m['game_version']}, "
        f"{m['playtime_hours']:.2f}h, {m['factory_count']} factories, "
        f"{m['explored_planets_count']} explored planets, "
        f"{m['tracked_factory_item_rows']} item trackers) -> {out_path} ({os.path.getsize(out_path):,} bytes)"
    )


if __name__ == "__main__":
    main()
