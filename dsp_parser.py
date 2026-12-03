"""Shared Dyson Sphere Program (.dsv) save parser and game-asset extractor."""

from __future__ import annotations

import base64
import datetime
import glob
import io
import json
import os
import re
import struct
from collections import defaultdict
from typing import Any

DEFAULT_SAVE_PATH = os.path.expanduser(
    "~/.local/share/Steam/steamapps/compatdata/1366540/"
    "pfx/drive_c/users/steamuser/Documents/Dyson Sphere Program/Save/_lastexit_.dsv"
)
DEFAULT_GAME_DIR = os.path.expanduser(
    "~/.local/share/Steam/steamapps/common/Dyson Sphere Program"
)

WINDOWS: list[tuple[str, float]] = [
    ("10s", 1.0 / 60.0),
    ("1m", 0.1),
    ("10m", 1.0),
    ("1h", 6.0),
    ("10h", 60.0),
    ("100h", 600.0),
]

POWER_CAT_LABELS: dict[int, str] = {
    0: "Generation",
    1: "Consumption",
    2: "Accumulator Charging",
    3: "Accumulator Discharging",
    4: "Category 4",
    5: "Category 5",
}

SYNTHETIC_ITEM_NAMES: dict[int, str] = {
    11901: "Synthetic ID 11901 (Dyson Swarm/Sail)",
    11902: "Synthetic ID 11902 (Dyson Structure Points)",
    11903: "Synthetic ID 11903 (Dyson Cell Points)",
}

SYNTHETIC_ITEM_SPRITES: dict[int, str] = {
    11901: "solar-collector",
    11902: "1502",
    11903: "shell-proto-icon-2",
}

VEIN_TYPES: dict[int, str] = {
    1: "Iron Ore",
    2: "Copper Ore",
    3: "Silicon Ore",
    4: "Titanium Ore",
    5: "Stone",
    6: "Coal",
    7: "Crude Oil",
    8: "Fire Ice",
    9: "Kimberlite Ore",
    10: "Fractal Silicon",
    11: "Organic Crystal",
    12: "Optical Grating Crystal",
    13: "Spiniform Stalagmite Crystal",
    14: "Unipolar Magnet",
}

VEIN_SPRITES: dict[int, str] = {
    1: "iron-vein-80px",
    2: "copper-vein-80px",
    3: "silicium-vein-80px",
    4: "titanium-vein-80px",
    5: "stone-vein-80px",
    6: "coal-vein-80px",
    7: "oil-vein-80px",
    8: "fireice-vein-80px",
    9: "diamond-vein-80px",
    10: "fractal-vein-80px",
    11: "crysrub-vein-80px",
    12: "grat-vein-80px",
    13: "bamboo-vein-80px",
    14: "mag-vein-80px",
}

SCIENCE_IDS: list[int] = [6001, 6002, 6003, 6004, 6005, 6006]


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


def format_planet_label(pid: int | None, is_gas: bool | None = None, is_starter: bool = False) -> str:
    """Format a DSP planet ID (starIndex * 100 + orbitIndex) into a human-readable label."""
    if pid is None or pid <= 0:
        return "Unknown Planet"
    star_idx = pid // 100
    orbit_idx = pid % 100
    label = f"Star {star_idx:02d} · Planet {orbit_idx}"
    tags = []
    if is_starter:
        tags.append("Starter")
    if is_gas:
        tags.append("Gas Giant")
    if tags:
        label += f" ({', '.join(tags)})"
    return label


def load_item_metadata(game_dir: str) -> tuple[dict[int, str], dict[int, str]]:
    """Extract ItemProto ID -> English Name and ID -> Icon Sprite Name from DSP game files."""
    id_to_name = dict(SYNTHETIC_ITEM_NAMES)
    id_to_icon = dict(SYNTHETIC_ITEM_SPRITES)

    locale_dir = os.path.join(game_dir, "Locale", "1033")
    assets_path = os.path.join(game_dir, "DSPGAME_Data", "resources.assets")
    if not os.path.isdir(locale_dir) or not os.path.isfile(assets_path):
        return id_to_name, id_to_icon

    en_map: dict[str, str] = {}
    for fn in glob.glob(os.path.join(locale_dir, "*.txt")):
        with open(fn, encoding="utf-16-le", errors="replace") as f:
            for line in f:
                parts = line.strip("\ufeff\r\n").split("\t")
                if len(parts) >= 4 and parts[0] not in en_map:
                    en_map[parts[0]] = parts[3]

    iron_zh = "铁矿".encode("utf-8")
    iron_pat = struct.pack("<I", len(iron_zh)) + iron_zh
    file_size = os.path.getsize(assets_path)
    with open(assets_path, "rb") as f:
        scan_start = max(0, file_size - 50_000_000)
        f.seek(scan_start)
        tail = f.read()
    idx_iron = tail.find(iron_pat)
    if idx_iron == -1:
        return id_to_name, id_to_icon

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
                    m = re.search(rb"Icons/[A-Za-z0-9_/-]+", assets[after : after + 220])
                    if m:
                        id_to_icon[item_id] = m.group(0).decode("ascii").rsplit("/", 1)[-1]
            idx = assets.find(pat, idx + 4)

    return id_to_name, id_to_icon


def load_item_names(game_dir: str) -> dict[int, str]:
    """Convenience wrapper returning ItemID -> English Name."""
    id_to_name, _ = load_item_metadata(game_dir)
    return id_to_name


def extract_game_icons(
    game_dir: str,
    item_ids: list[int],
    id_to_icon: dict[int, str],
    icon_size: int = 48,
) -> dict[str, Any]:
    """Extract DSP logos, item icons, and vein icons as base64 WebP/PNG data URIs using UnityPy."""
    assets_dir = os.path.join(game_dir, "DSPGAME_Data")
    if not os.path.isdir(assets_dir):
        return {"logos": {}, "items": {}, "veins": {}}

    cache_path = os.path.expanduser("~/.cache/dsp-stat/icons_v1.json")
    cache: dict[str, Any] = {"logos": {}, "items": {}, "veins": {}}
    if os.path.isfile(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                cached = json.load(f)
            if cached.get("game_dir") == os.path.abspath(game_dir) and cached.get("icon_size") == icon_size:
                cache = cached
        except Exception:
            pass

    needed_items = {iid for iid in item_ids if str(iid) not in cache.get("items", {})}
    needed_veins = {vid for vid in VEIN_SPRITES if str(vid) not in cache.get("veins", {})}
    needed_logos = {"DSPLOGO-128", "dsp-logo-flat-en"} - set(cache.get("logos", {}).keys())

    if not needed_items and not needed_veins and not needed_logos:
        return cache

    try:
        import UnityPy
        from PIL import Image
    except ImportError:
        return cache

    def img_to_data_uri(pil_img: Image.Image, max_size: int | None = None, fmt: str = "WEBP") -> str:
        im = pil_img.convert("RGBA")
        if max_size is not None:
            im.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        if fmt == "WEBP":
            im.save(buf, format="WEBP", quality=85, method=4)
            mime = "image/webp"
        else:
            im.save(buf, format="PNG", optimize=True)
            mime = "image/png"
        return f"data:{mime};base64,{base64.b64encode(buf.getvalue()).decode('ascii')}"

    # Map sprite names we want to extract
    sprite_targets: dict[str, list[tuple[str, str]]] = defaultdict(list)
    for iid in needed_items:
        sname = id_to_icon.get(iid)
        if sname:
            sprite_targets[sname].append(("items", str(iid)))
        sprite_targets[str(iid)].append(("items", str(iid)))
    for vid, sname in VEIN_SPRITES.items():
        if vid in needed_veins:
            sprite_targets[sname].append(("veins", str(vid)))

    env = UnityPy.load(assets_dir)
    for obj in env.objects:
        if obj.type.name == "Sprite":
            d = obj.read()
            name = d.m_Name
            if name in sprite_targets:
                try:
                    uri = img_to_data_uri(d.image, max_size=icon_size)
                    for bucket, key in sprite_targets[name]:
                        if key not in cache[bucket]:
                            cache[bucket][key] = uri
                except Exception:
                    pass
        elif obj.type.name == "Texture2D":
            d = obj.read()
            name = d.m_Name
            if name in needed_logos:
                try:
                    max_sz = 280 if "flat" in name else 96
                    cache["logos"][name] = img_to_data_uri(d.image, max_size=max_sz, fmt="PNG")
                except Exception:
                    pass

    cache["game_dir"] = os.path.abspath(game_dir)
    cache["icon_size"] = icon_size
    try:
        os.makedirs(os.path.dirname(cache_path), exist_ok=True)
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(cache, f)
    except Exception:
        pass

    return cache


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


def parse_galaxy_data(data: bytes, gs_start: int) -> list[dict[str, Any]]:
    """Parse explored/scanned planet vein data from GalaxyData right before GameStatData."""
    end_marker = gs_start - 2
    if end_marker < 16 or struct.unpack_from("<i", data, end_marker - 4)[0] != -1:
        return []

    tail_pos = end_marker - 4
    while tail_pos >= 8:
        pid, flag = struct.unpack_from("<ii", data, tail_pos - 8)
        if 100 < pid < 10000 and flag == 1:
            tail_pos -= 8
        else:
            break

    chain_end = tail_pos if (tail_pos >= 4 and struct.unpack_from("<i", data, tail_pos - 4)[0] == -1) else end_marker

    search_start = max(0, chain_end - 500_000)
    for pid_test in (101, 102, 103, 104):
        for ver_test in (0, 1):
            pat = struct.pack("<II", pid_test, ver_test)
            idx = search_start
            while True:
                idx = data.find(pat, idx, chain_end - 4)
                if idx == -1:
                    break
                if ver_test == 0:
                    land = struct.unpack_from("<f", data, idx + 8)[0]
                    if not (0.0 <= land <= 1.0):
                        idx += 4
                        continue
                cur = idx
                planets: list[dict[str, Any]] = []
                ok = True
                while cur <= chain_end:
                    pid = struct.unpack_from("<i", data, cur)[0]
                    cur += 4
                    if pid == -1:
                        break
                    if not (100 < pid < 10000):
                        ok = False
                        break
                    pver = struct.unpack_from("<i", data, cur)[0]
                    cur += 4
                    if pver == 1:
                        planets.append({"pid": pid, "land": 0.0, "vein_groups": 0, "veins": {}})
                        continue
                    if pver != 0:
                        ok = False
                        break
                    lnd = struct.unpack_from("<f", data, cur)[0]
                    cur += 4 + 48
                    nvg = struct.unpack_from("<i", data, cur)[0]
                    cur += 4
                    if not (0 <= nvg <= 1000):
                        ok = False
                        break
                    veins: dict[int, int] = defaultdict(int)
                    for _ in range(max(0, nvg - 1)):
                        vg_ver, vtype, vx, vy, vz, vcnt, vamt = struct.unpack_from("<Ii3fiq", data, cur)
                        cur += 32
                        if vtype > 0:
                            veins[vtype] += vamt
                    planets.append({
                        "pid": pid,
                        "land": lnd,
                        "vein_groups": max(0, nvg - 1),
                        "veins": dict(veins),
                    })
                if ok and cur == chain_end:
                    return planets
                idx += 4
    return []


def locate_factory_planets(
    data: bytes, gs_end_hint: int, scanned_pids: set[int], expected_count: int
) -> list[dict[str, Any]]:
    """Locate PlanetFactory headers in file order to map FactoryIndex -> PlanetID & PlanetType."""
    if not scanned_pids:
        return []
    found = []
    for nmod_val in (80802, 8450):
        pat = struct.pack("<I", nmod_val)
        idx = gs_end_hint
        while True:
            idx = data.find(pat, idx, len(data) - 64)
            if idx == -1:
                break
            if idx >= 20:
                ver, pid, theme, algo, style, nmod = struct.unpack_from("<6i", data, idx - 20)
                if (
                    1 <= ver <= 30
                    and pid in scanned_pids
                    and 1 <= theme <= 50
                    and 0 <= algo <= 50
                    and 0 <= style <= 50
                    and idx + 4 + nmod + 8 <= len(data)
                ):
                    z1, z2 = struct.unpack_from("<II", data, idx + 4 + nmod)
                    if z1 == 0 and z2 == 0:
                        found.append((
                            idx - 20,
                            {"pid": pid, "theme": theme, "is_gas": nmod_val == 8450},
                        ))
            idx += 4
    found.sort(key=lambda x: x[0])
    seen_pids = set()
    result = []
    for _, info in found:
        if info["pid"] not in seen_pids:
            seen_pids.add(info["pid"])
            result.append(info)
    if len(result) == expected_count:
        return result
    return []


def parse_header_and_desc(data: bytes) -> tuple[dict[str, Any], int]:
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
    pos += 16
    user_name, pos = read_csharp_string(data, pos)
    dyson_gen = struct.unpack_from("<Q", data, pos)[0]
    pos += 8

    gd_ver, gd_patch = struct.unpack_from("<II", data, pos)
    pos += 8 + 16
    _, pos = read_csharp_string(data, pos)
    world_name, pos = read_csharp_string(data, pos)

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
    }, b_off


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
    """Parse header, GalaxyData veins, GameStatData, and factory planet mappings."""
    with open(save_path, "rb") as f:
        data = f.read()

    meta, _ = parse_header_and_desc(data)
    meta["save_path"] = os.path.abspath(save_path)
    meta["file_size_bytes"] = len(data)

    gs_start, ps_start = locate_gamestatdata(data)
    galaxy_planets = parse_galaxy_data(data, gs_start)
    scanned_pids = {p["pid"] for p in galaxy_planets}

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

    factory_planets = locate_factory_planets(data, pos, scanned_pids, fac_count)
    for fi, fac in enumerate(factories):
        if fi < len(factory_planets):
            info = factory_planets[fi]
            fac["pid"] = info["pid"]
            fac["is_gas"] = info["is_gas"]
            fac["planet_label"] = format_planet_label(info["pid"], info["is_gas"], is_starter=(fi == 0))
        else:
            fac["pid"] = None
            fac["is_gas"] = None
            fac["planet_label"] = f"Factory {fi}"

    meta.update({
        "factory_count": fac_count,
        "explored_planets_count": len(galaxy_planets),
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
        "galaxy_planets": galaxy_planets,
        "first_create_ids": first_create_ids,
        "nonzero_favs": nonzero_favs,
        "kill_rows": kill_rows,
        "traffic_rows": traffic_rows,
    }


def unroll_ring(arr: tuple[int, ...] | list[int], cursor: int, base: int, length: int = 600) -> list[int]:
    """Unroll a DSP ring buffer slice [base : base+length] in chronological order (oldest -> newest)."""
    cur_local = (cursor - base) % length
    return [arr[base + ((cur_local + age) % length)] for age in range(length)]
