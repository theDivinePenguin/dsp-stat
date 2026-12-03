#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["xlsxwriter>=3.2"]
# ///
"""Export all Dyson Sphere Program (.dsv) world statistics and graph time series to Excel (.xlsx)."""

from __future__ import annotations

import argparse
import datetime
import glob
import os
import struct
from collections import defaultdict
from typing import Any

import xlsxwriter

DEFAULT_SAVE_PATH = os.path.expanduser(
    "~/.local/share/Steam/steamapps/compatdata/1366540/"
    "pfx/drive_c/users/steamuser/Documents/Dyson Sphere Program/Save/_lastexit_.dsv"
)
DEFAULT_GAME_DIR = os.path.expanduser(
    "~/.local/share/Steam/steamapps/common/Dyson Sphere Program"
)

EXCEL_MAX_ROWS = 1_048_576

WINDOWS = [
    ("10s", 1.0 / 60.0),
    ("1m", 0.1),
    ("10m", 1.0),
    ("1h", 6.0),
    ("10h", 60.0),
    ("100h", 600.0),
]

POWER_CAT_LABELS = {
    0: "Category_0_Generation",
    1: "Category_1_Consumption",
    2: "Category_2_AccumulatorCharge",
    3: "Category_3_AccumulatorDischarge",
    4: "Category_4_MechaOrOther",
    5: "Category_5_LogisticsOrOther",
}

SYNTHETIC_ITEM_NAMES = {
    11901: "Synthetic_ID_11901 (Dyson Swarm/Sail)",
    11902: "Synthetic_ID_11902 (Dyson Structure Points)",
    11903: "Synthetic_ID_11903 (Dyson Cell Points)",
}


def read_csharp_string(data: bytes, pos: int) -> tuple[str, int]:
    """Read a .NET BinaryReader length-prefixed UTF-8 string."""
    length = 0
    shift = 0
    while True:
        b = data[pos]
        pos += 1
        length |= (b & 0x7F) << shift
        if not (b & 0x80):
            break
        shift += 7
    s = data[pos : pos + length].decode("utf-8", errors="replace")
    return s, pos + length


def load_item_names(game_dir: str) -> dict[int, str]:
    """Extract ItemProto ID -> English Name mapping from DSP Locale + resources.assets."""
    id_to_name = dict(SYNTHETIC_ITEM_NAMES)
    locale_dir = os.path.join(game_dir, "Locale", "1033")
    assets_path = os.path.join(game_dir, "DSPGAME_Data", "resources.assets")
    if not os.path.isdir(locale_dir) or not os.path.isfile(assets_path):
        return id_to_name

    en_map: dict[str, str] = {}
    for fn in glob.glob(os.path.join(locale_dir, "*.txt")):
        with open(fn, encoding="utf-16-le", errors="replace") as f:
            for line in f:
                parts = line.strip("\ufeff\r\n").split("\t")
                if len(parts) >= 4 and parts[0] not in en_map:
                    en_map[parts[0]] = parts[3]

    # Locate ItemProtoSet region via Iron Ore marker ("铁矿")
    iron_zh = "铁矿".encode("utf-8")
    iron_pat = struct.pack("<I", len(iron_zh)) + iron_zh
    file_size = os.path.getsize(assets_path)
    with open(assets_path, "rb") as f:
        scan_start = max(0, file_size - 50_000_000)
        f.seek(scan_start)
        tail = f.read()
    idx_iron = tail.find(iron_pat)
    if idx_iron == -1:
        return id_to_name

    region_start = max(0, idx_iron - 10_000)
    assets = tail[region_start : idx_iron + 350_000]

    for zh, en in en_map.items():
        b = zh.encode("utf-8")
        if not (2 <= len(b) <= 64):
            continue
        pat = struct.pack("<I", len(b)) + b
        idx = assets.find(pat)
        while idx != -1:
            after = idx + 4 + ((len(b) + 3) // 4) * 4
            if after + 8 <= len(assets):
                item_id, sid = struct.unpack_from("<ii", assets, after)
                if 1000 <= item_id <= 20000 and sid == 0 and item_id not in id_to_name:
                    id_to_name[item_id] = en
            idx = assets.find(pat, idx + 4)

    return id_to_name


def locate_gamestatdata(data: bytes) -> tuple[int, int]:
    """Dynamically locate (GameStatData_offset, ProductionStatistics_offset) in any DSP save."""
    pat = struct.pack("<II", 0, 3600)
    limit = min(len(data), 100_000_000)
    idx = 0
    while True:
        idx = data.find(pat, idx, limit)
        if idx == -1:
            break
        if idx >= 16:
            npow = struct.unpack_from("<I", data, idx - 4)[0]
            if 1 <= npow <= 12:
                p = idx
                ok = True
                for _ in range(npow):
                    if p + 8 > len(data):
                        ok = False
                        break
                    pwver, neng = struct.unpack_from("<II", data, p)
                    if pwver != 0 or neng != 3600:
                        ok = False
                        break
                    p += 8 + neng * 8
                    if p + 4 > len(data):
                        ok = False
                        break
                    ncur = struct.unpack_from("<I", data, p)[0]
                    if not (1 <= ncur <= 20):
                        ok = False
                        break
                    p += 4 + ncur * 4
                    if p + 4 > len(data):
                        ok = False
                        break
                    ntot = struct.unpack_from("<I", data, p)[0]
                    if not (1 <= ntot <= 20):
                        ok = False
                        break
                    p += 4 + ntot * 8
                if ok and p + 4 <= len(data) and struct.unpack_from("<I", data, p)[0] == 12000:
                    off_npow = idx - 4
                    # Standard ProductStat v1 size = 28980 bytes (7200*4 + 12*4 + 14*8 + 24)
                    for pcount in range(0, 1000):
                        hdr = off_npow - 12 - pcount * 28980
                        if hdr < 16:
                            break
                        ver, cap, cur = struct.unpack_from("<III", data, hdr)
                        if ver == 1 and cur - 1 == pcount and 0 < cap <= 5000:
                            ps_ver, fac_count = struct.unpack_from("<II", data, hdr - 8)
                            if ps_ver == 0 and 1 <= fac_count <= 2000:
                                prod_stat_start = hdr - 8
                                for back in range(8, 250_000, 4):
                                    if prod_stat_start - back < 0:
                                        break
                                    gver, ntech = struct.unpack_from("<II", data, prod_stat_start - back)
                                    if (
                                        gver in (1, 2, 3)
                                        and 0 <= ntech < 50000
                                        and prod_stat_start - back + 8 + ntech * 4 == prod_stat_start
                                    ):
                                        return prod_stat_start - back, prod_stat_start
        idx += 4
    raise RuntimeError("Could not locate GameStatData/ProductionStatistics in save file.")


def parse_header_and_desc(data: bytes) -> dict[str, Any]:
    """Parse VFSAVE header, AccountData, Dyson sphere tick gen, and GameDesc."""
    magic = data[:6]
    if magic != b"VFSAVE":
        raise ValueError(f"Not a valid DSP .dsv file (magic={magic!r})")

    file_len, save_ver = struct.unpack_from("<QI", data, 6)
    sandbox, peace = struct.unpack_from("<BB", data, 18)
    maj, min_, rel, bld = struct.unpack_from("<IIII", data, 20)
    game_tick, now_ticks, png_size = struct.unpack_from("<QQI", data, 36)
    saved_dt = datetime.datetime(1, 1, 1) + datetime.timedelta(microseconds=now_ticks // 10)

    pos = 56 + png_size
    # AccountData
    acc_ver, acc_plat, acc_uid = struct.unpack_from("<IIQ", data, pos)
    user_name, pos = read_csharp_string(data, pos + 16)
    dyson_gen = struct.unpack_from("<Q", data, pos)[0]
    pos += 8

    # GameData header
    gd_ver, gd_patch = struct.unpack_from("<II", data, pos)
    pos += 8
    pos += 16  # gd_acc ver, plat, uid
    _, pos = read_csharp_string(data, pos)
    world_name, pos = read_csharp_string(data, pos)

    # GameDesc (supports v9 and v10 cleanly)
    desc_ver = struct.unpack_from("<I", data, pos)[0]
    creation_tick, cmaj, cmin, crel, cbld = struct.unpack_from("<QIIII", data, pos + 4)
    galaxy_algo, galaxy_seed, star_count, player_proto = struct.unpack_from("<IIII", data, pos + 28)

    if desc_ver >= 10:
        res_mult = struct.unpack_from("<f", data, pos + 48)[0]
        num_themes = struct.unpack_from("<I", data, pos + 52)[0]
        b_off = pos + 56 + num_themes * 4
    else:
        res_mult = struct.unpack_from("<f", data, pos + 44)[0]
        num_themes = struct.unpack_from("<I", data, pos + 48)[0]
        b_off = pos + 52 + num_themes * 4

    ach_en, desc_peace, desc_sandbox = struct.unpack_from("<BBB", data, b_off)

    return {
        "world_name": world_name,
        "user_name": user_name,
        "save_version": save_ver,
        "game_data_version": gd_ver,
        "game_data_patch": gd_patch,
        "game_version": f"{maj}.{min_}.{rel}.{bld}",
        "created_version": f"{cmaj}.{cmin}.{crel}.{cbld}",
        "saved_utc": saved_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "playtime_ticks": game_tick,
        "playtime_hours": game_tick / 60.0 / 3600.0,
        "galaxy_algo": galaxy_algo,
        "galaxy_seed": galaxy_seed,
        "star_count": star_count,
        "resource_multiplier": res_mult,
        "sandbox_mode": bool(sandbox or desc_sandbox),
        "peace_mode": bool(peace or desc_peace),
        "achievement_enabled": bool(ach_en),
        "dyson_sphere_gen_current_tick_J": dyson_gen,
        "dyson_sphere_gen_GW": dyson_gen * 60.0 / 1e9,
        "file_length_header": file_len,
    }


def parse_kill_pool(data: bytes, pos: int) -> tuple[list[tuple[int, tuple[int, ...], tuple[int, ...], tuple[int, ...]]], int]:
    """Parse one AstroKillStat block."""
    ver, cap, cur = struct.unpack_from("<III", data, pos)
    pos += 12
    entries = []
    for _ in range(cur - 1):
        kv, ncnt = struct.unpack_from("<II", data, pos)
        pos += 8
        cnt = struct.unpack_from(f"<{ncnt}i", data, pos)
        pos += ncnt * 4
        ncur = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        cursors = struct.unpack_from(f"<{ncur}i", data, pos)
        pos += ncur * 4
        ntot = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        tot = struct.unpack_from(f"<{ntot}i", data, pos)
        pos += ntot * 4
        model_idx = struct.unpack_from("<i", data, pos)[0]
        pos += 4
        entries.append((model_idx, cnt, cursors, tot))
    nksp = struct.unpack_from("<I", data, pos)[0]
    pos += 4 + nksp * 4
    return entries, pos


def parse_traffic_pool(data: bytes, pos: int) -> tuple[list[tuple[int, tuple[int, ...], tuple[int, ...], tuple[int, ...]]], int]:
    """Parse one AstroTrafficStat block."""
    ver, cap, cur = struct.unpack_from("<III", data, pos)
    pos += 12
    entries = []
    for _ in range(cur - 1):
        tv, ncnt = struct.unpack_from("<II", data, pos)
        pos += 8
        cnt = struct.unpack_from(f"<{ncnt}i", data, pos)
        pos += ncnt * 4
        ncur = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        cursors = struct.unpack_from(f"<{ncur}i", data, pos)
        pos += ncur * 4
        ntot = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        tot = struct.unpack_from(f"<{ntot}q", data, pos)
        pos += ntot * 8
        item_id = struct.unpack_from("<i", data, pos)[0]
        pos += 4
        entries.append((item_id, cnt, cursors, tot))
    nidx = struct.unpack_from("<I", data, pos)[0]
    pos += 4 + nidx * 4
    return entries, pos


def parse_save_stats(save_path: str) -> dict[str, Any]:
    """Parse all header metadata and GameStatData sections from a .dsv file."""
    with open(save_path, "rb") as f:
        data = f.read()

    meta = parse_header_and_desc(data)
    meta["save_path"] = os.path.abspath(save_path)
    meta["file_size_bytes"] = len(data)

    gs_start, ps_start = locate_gamestatdata(data)
    gver, ntech = struct.unpack_from("<II", data, gs_start)
    tech_hashes = struct.unpack_from(f"<{ntech}i", data, gs_start + 8)

    pos = ps_start
    ps_ver, fac_count = struct.unpack_from("<II", data, pos)
    pos += 8

    factories = []
    for fi in range(fac_count):
        ver, cap, cur = struct.unpack_from("<III", data, pos)
        pos += 12
        products = []
        for _ in range(cur - 1):
            pver, ncnt = struct.unpack_from("<II", data, pos)
            pos += 8
            cnt = struct.unpack_from(f"<{ncnt}i", data, pos)
            pos += ncnt * 4
            ncur = struct.unpack_from("<I", data, pos)[0]
            pos += 4
            cursors = struct.unpack_from(f"<{ncur}i", data, pos)
            pos += ncur * 4
            ntot = struct.unpack_from("<I", data, pos)[0]
            pos += 4
            tot = struct.unpack_from(f"<{ntot}q", data, pos)
            pos += ntot * 8
            item_id = struct.unpack_from("<i", data, pos)[0]
            pos += 4
            products.append((item_id, cnt, cursors, tot))

        npow = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        powers = []
        for pi in range(npow):
            pwver, neng = struct.unpack_from("<II", data, pos)
            pos += 8
            eng = struct.unpack_from(f"<{neng}q", data, pos)
            pos += neng * 8
            ncur = struct.unpack_from("<I", data, pos)[0]
            pos += 4
            pcursors = struct.unpack_from(f"<{ncur}i", data, pos)
            pos += ncur * 4
            ntot = struct.unpack_from("<I", data, pos)[0]
            pos += 4
            ptot = struct.unpack_from(f"<{ntot}q", data, pos)
            pos += ntot * 8
            powers.append((pi, eng, pcursors, ptot))

        nidx = struct.unpack_from("<I", data, pos)[0]
        pos += 4 + nidx * 4
        econs = struct.unpack_from("<q", data, pos)[0]
        pos += 8
        factories.append({
            "fi": fi,
            "products": products,
            "powers": powers,
            "energy_consumption": econs,
        })

    nfc = struct.unpack_from("<I", data, pos)[0]
    pos += 4
    first_create_ids = struct.unpack_from(f"<{nfc}i", data, pos)
    pos += nfc * 4
    nfav = struct.unpack_from("<I", data, pos)[0]
    pos += 4
    fav_ids = struct.unpack_from(f"<{nfav}i", data, pos)
    pos += nfav * 4
    nonzero_favs = [(i, v) for i, v in enumerate(fav_ids) if v != 0]

    # KillStatistics (if gver >= 1)
    kill_rows = []
    if gver >= 1:
        kver, nsk = struct.unpack_from("<II", data, pos)
        pos += 8
        for si in range(nsk):
            avail = data[pos]
            pos += 1
            if avail == 1:
                entries, pos = parse_kill_pool(data, pos)
                for e in entries:
                    kill_rows.append(("Star", si, *e))
        nfk = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        for fi in range(nfk):
            avail = data[pos]
            pos += 1
            if avail == 1:
                entries, pos = parse_kill_pool(data, pos)
                for e in entries:
                    kill_rows.append(("Factory", fi, *e))
        avail = data[pos]
        pos += 1
        if avail == 1:
            entries, pos = parse_kill_pool(data, pos)
            for e in entries:
                kill_rows.append(("Mecha", 0, *e))
        nkillfav = struct.unpack_from("<I", data, pos)[0]
        pos += 4 + nkillfav * 4

    # TrafficStatistics (if gver >= 2)
    traffic_rows = []
    if gver >= 2:
        tver, nst = struct.unpack_from("<II", data, pos)
        pos += 8
        for si in range(nst):
            avail = data[pos]
            pos += 1
            if avail == 1:
                entries, pos = parse_traffic_pool(data, pos)
                for e in entries:
                    traffic_rows.append(("Star", si, *e))
        nft = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        for fi in range(nft):
            avail = data[pos]
            pos += 1
            if avail == 1:
                entries, pos = parse_traffic_pool(data, pos)
                for e in entries:
                    traffic_rows.append(("Factory", fi, *e))

    meta.update({
        "factory_count": fac_count,
        "tracked_factory_item_rows": sum(len(f["products"]) for f in factories),
        "tracked_factory_power_rows": sum(len(f["powers"]) for f in factories),
        "total_factory_energy_consumption_J": sum(f["energy_consumption"] for f in factories),
        "total_factory_energy_consumption_GWh": sum(f["energy_consumption"] for f in factories) / 3.6e12,
        "tech_hash_samples": len(tech_hashes),
        "tech_hashes_buffer_total": sum(tech_hashes),
        "tech_hashes_last_1m": sum(tech_hashes[-60:]) if tech_hashes else 0,
        "first_created_count": len(first_create_ids),
        "favorite_items_nonzero_count": len(nonzero_favs),
        "kill_stats_active_entries": len(kill_rows),
        "traffic_stats_active_entries": len(traffic_rows),
    })

    return {
        "meta": meta,
        "tech_hashes": tech_hashes,
        "factories": factories,
        "first_create_ids": first_create_ids,
        "nonzero_favs": nonzero_favs,
        "kill_rows": kill_rows,
        "traffic_rows": traffic_rows,
    }


class ChunkedSheetWriter:
    """Automatically roll over to _part2, _part3, ... if rows exceed Excel's 1,048,576-row limit."""

    def __init__(self, wb: xlsxwriter.Workbook, base_name: str, headers: list[str], hdr_fmt: Any):
        self.wb = wb
        self.base_name = base_name
        self.headers = headers
        self.hdr_fmt = hdr_fmt
        self.part = 0
        self.row = 0
        self.ws = None
        self._new_sheet()

    def _new_sheet(self) -> None:
        self.part += 1
        name = self.base_name if self.part == 1 else f"{self.base_name}_p{self.part}"
        self.ws = self.wb.add_worksheet(name[:31])
        self.ws.write_row(0, 0, self.headers, self.hdr_fmt)
        self.row = 1

    def write(self, values: list[Any]) -> None:
        if self.row >= EXCEL_MAX_ROWS:
            self._new_sheet()
        self.ws.write_row(self.row, 0, values)
        self.row += 1


def write_excel(parsed: dict[str, Any], id_to_name: dict[int, str], out_path: str) -> str:
    """Write all parsed statistics and unrolled graph time series to an .xlsx workbook."""
    meta = parsed["meta"]
    tech_hashes = parsed["tech_hashes"]
    factories = parsed["factories"]
    first_create_ids = parsed["first_create_ids"]
    nonzero_favs = parsed["nonzero_favs"]
    kill_rows = parsed["kill_rows"]
    traffic_rows = parsed["traffic_rows"]

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb = xlsxwriter.Workbook(out_path, {"constant_memory": True})
    hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF"})

    # 1. Overview
    ws = wb.add_worksheet("Overview")
    ws.write_row(0, 0, ["Metric", "Value"], hdr_fmt)
    for r, (k, v) in enumerate(meta.items(), start=1):
        ws.write_row(r, 0, [k, v])
    ws.set_column(0, 0, 38)
    ws.set_column(1, 1, 70)

    # 2. Global_Items_Summary
    global_items: dict[int, list[int]] = defaultdict(lambda: [0] * 14)
    global_fac_cnt: dict[int, int] = defaultdict(int)
    for fac in factories:
        for iid, _, _, tot in fac["products"]:
            global_fac_cnt[iid] += 1
            for j in range(min(len(tot), 14)):
                global_items[iid][j] += tot[j]

    fc_set = set(first_create_ids)
    fav_set = {v for _, v in nonzero_favs}

    ws = wb.add_worksheet("Global_Items_Summary")
    ws.write_row(
        0,
        0,
        [
            "ItemID", "ItemName", "FactoriesTracking",
            "Prod_10s", "Prod_1m", "Prod_10m", "Prod_1h", "Prod_10h", "Prod_100h", "Prod_Total",
            "Cons_10s", "Cons_1m", "Cons_10m", "Cons_1h", "Cons_10h", "Cons_100h", "Cons_Total",
            "Net_Total", "IsFirstCreated", "IsFavorite",
        ],
        hdr_fmt,
    )
    for r, (iid, t) in enumerate(sorted(global_items.items(), key=lambda kv: kv[1][6], reverse=True), start=1):
        ws.write_row(
            r,
            0,
            [
                iid,
                id_to_name.get(iid, f"Unknown_{iid}"),
                global_fac_cnt[iid],
                *t[:14],
                t[6] - t[13],
                iid in fc_set,
                iid in fav_set,
            ],
        )

    # 3. Factory_Summary
    ws = wb.add_worksheet("Factory_Summary")
    ws.write_row(
        0,
        0,
        [
            "FactoryIndex", "TrackedItemsCount", "EnergyConsumption_J", "EnergyConsumption_GWh",
            "Pow0_Gen_1m_J", "Pow0_Gen_AllTime_J",
            "Pow1_Cons_1m_J", "Pow1_Cons_AllTime_J",
            "Pow2_AllTime_J", "Pow3_AllTime_J", "Pow4_AllTime_J", "Pow5_AllTime_J",
        ],
        hdr_fmt,
    )
    for r, fac in enumerate(factories, start=1):
        p = {pi: ptot for pi, _, _, ptot in fac["powers"]}
        ws.write_row(
            r,
            0,
            [
                fac["fi"],
                len(fac["products"]),
                fac["energy_consumption"],
                fac["energy_consumption"] / 3.6e12,
                p[0][1] if 0 in p and len(p[0]) > 1 else 0,
                p[0][-1] if 0 in p and p[0] else 0,
                p[1][1] if 1 in p and len(p[1]) > 1 else 0,
                p[1][-1] if 1 in p and p[1] else 0,
                p[2][-1] if 2 in p and p[2] else 0,
                p[3][-1] if 3 in p and p[3] else 0,
                p[4][-1] if 4 in p and p[4] else 0,
                p[5][-1] if 5 in p and p[5] else 0,
            ],
        )

    # 4. Factory_Items_Summary
    ws = wb.add_worksheet("Factory_Items_Summary")
    ws.write_row(
        0,
        0,
        [
            "FactoryIndex", "ItemID", "ItemName",
            "Prod_10s", "Prod_1m", "Prod_10m", "Prod_1h", "Prod_10h", "Prod_100h", "Prod_Total",
            "Cons_10s", "Cons_1m", "Cons_10m", "Cons_1h", "Cons_10h", "Cons_100h", "Cons_Total",
            *[f"Cursor_{i}" for i in range(12)],
        ],
        hdr_fmt,
    )
    r = 1
    for fac in factories:
        fi = fac["fi"]
        for iid, _, cursors, tot in fac["products"]:
            ws.write_row(r, 0, [fi, iid, id_to_name.get(iid, f"Unknown_{iid}"), *tot[:14], *cursors[:12]])
            r += 1

    # 5. Factory_Power_Summary
    ws = wb.add_worksheet("Factory_Power_Summary")
    ws.write_row(
        0,
        0,
        [
            "FactoryIndex", "PowerCategoryIndex", "PowerCategoryLabel",
            "Total_10s_J", "Total_1m_J", "Total_10m_J", "Total_1h_J", "Total_10h_J", "Total_100h_J", "Total_AllTime_J",
            *[f"Cursor_{i}" for i in range(6)],
        ],
        hdr_fmt,
    )
    r = 1
    for fac in factories:
        fi = fac["fi"]
        for pi, _, pcursors, ptot in fac["powers"]:
            pt_pad = list(ptot[:7]) + [0] * max(0, 7 - len(ptot))
            ws.write_row(r, 0, [fi, pi, POWER_CAT_LABELS.get(pi, f"Category_{pi}"), *pt_pad, *pcursors[:6]])
            r += 1

    # 6. FirstCreated_IDs
    ws = wb.add_worksheet("FirstCreated_IDs")
    ws.write_row(0, 0, ["OrderIndex", "ItemID", "ItemName"], hdr_fmt)
    for r, iid in enumerate(first_create_ids, start=1):
        ws.write_row(r, 0, [r - 1, iid, id_to_name.get(iid, f"Unknown_{iid}")])

    # 7. Research_History_TS
    ws = wb.add_worksheet("Research_History_TS")
    ws.write_row(0, 0, ["SampleIndex_OldestToNewest", "SecondsAgo", "TechHashes"], hdr_fmt)
    n_th = len(tech_hashes)
    for r, val in enumerate(tech_hashes, start=1):
        idx = r - 1
        ws.write_row(r, 0, [idx, n_th - 1 - idx, val])

    # 8. Power_TimeSeries (auto-chunked if > 1,048,576 rows)
    pow_writer = ChunkedSheetWriter(
        wb,
        "Power_TimeSeries",
        [
            "FactoryIndex", "PowerCategoryIndex", "PowerCategoryLabel", "Window",
            "SampleAgeIndex", "RawBufferIndex", "SecondsAgo", "Energy_J", "AvgPower_MW",
        ],
        hdr_fmt,
    )
    for fac in factories:
        fi = fac["fi"]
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
                    pow_writer.write([fi, pi, cat_label, w_name, age, buf_idx, sec_ago, e_val, e_val * scale_mw])

    # 9. Item Time-Series Sheets (one base sheet per window, auto-chunked if > 1,048,576 rows)
    for w_idx, (w_name, bucket_sec) in enumerate(WINDOWS):
        item_writer = ChunkedSheetWriter(
            wb,
            f"Items_TS_{w_name}",
            ["FactoryIndex", "ItemID", "ItemName", "SampleAgeIndex", "SecondsAgo", "Produced", "Consumed"],
            hdr_fmt,
        )
        prod_base = w_idx * 600
        cons_base = 3600 + w_idx * 600
        for fac in factories:
            fi = fac["fi"]
            for iid, cnt, cursors, _ in fac["products"]:
                iname = id_to_name.get(iid, f"Unknown_{iid}")
                p_cur = (cursors[w_idx] - prod_base) % 600
                c_cur = (cursors[6 + w_idx] - cons_base) % 600
                for age in range(600):
                    p_val = cnt[prod_base + ((p_cur + age) % 600)]
                    c_val = cnt[cons_base + ((c_cur + age) % 600)]
                    sec_ago = (599 - age) * bucket_sec
                    item_writer.write([fi, iid, iname, age, sec_ago, p_val, c_val])

    # 10. Optional KillStatistics (if any active entries exist in the save)
    if kill_rows:
        ws = wb.add_worksheet("Kill_Summary")
        ws.write_row(
            0,
            0,
            ["Scope", "ScopeIndex", "ModelIndex", *[f"Total_{i}" for i in range(7)], *[f"Cursor_{i}" for i in range(6)]],
            hdr_fmt,
        )
        for r, (scope, sidx, model_idx, cnt, cursors, tot) in enumerate(kill_rows, start=1):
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

    # 11. Optional TrafficStatistics (if any active entries exist in the save)
    if traffic_rows:
        ws = wb.add_worksheet("Traffic_Summary")
        ws.write_row(
            0,
            0,
            [
                "Scope", "ScopeIndex", "ItemID", "ItemName",
                *[f"Total_{i}" for i in range(21)],
                *[f"Cursor_{i}" for i in range(18)],
            ],
            hdr_fmt,
        )
        for r, (scope, sidx, iid, cnt, cursors, tot) in enumerate(traffic_rows, start=1):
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
        description="Export all Dyson Sphere Program (.dsv) statistics and time-series graphs to an Excel (.xlsx) workbook."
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
        f"{m['tracked_factory_item_rows']} item trackers) -> {out_path} ({os.path.getsize(out_path):,} bytes)"
    )


if __name__ == "__main__":
    main()

