#!/usr/bin/env python3
"""
convert.py — h-Space 幸薈 Market Research Excel → JSON converter
Reads source/hspace_market_research.xlsx and source/Activity Master List.xlsx
Outputs JSON files to data/ directory for the Cloudflare Pages dashboard.

Usage:
    python convert.py              # run once
    python convert.py --watch      # re-run every 30 seconds
"""

import json
import os
import sys
import time
import statistics
import argparse
from datetime import date
from pathlib import Path
from typing import Optional, Tuple, List, Dict

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)

# ---------------------------------------------------------------------------
# Paths (script-relative so it can be run from any directory)
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).parent.resolve()
SOURCE_DIR = SCRIPT_DIR / "source"
DATA_DIR = SCRIPT_DIR / "data"

MARKET_FILE = SOURCE_DIR / "hspace_market_research.xlsx"
ACTIVITY_FILE = SOURCE_DIR / "Activity Master List.xlsx"

# ---------------------------------------------------------------------------
# Hardcoded geographic coordinates
# ---------------------------------------------------------------------------
COORDS = {
    "h-Space":                         (22.2682, 114.1333),
    "YWCA":                            (22.2835, 114.2196),
    "香港復康會_藍田":                    (22.3064, 114.2328),
    "YMCA_九龍":                        (22.2969, 114.1722),
    "YMCA_港青":                        (22.2950, 114.1742),
    "YMCA_新界":                        (22.3835, 114.1870),
    "紀利華木球會":                       (22.2712, 114.1842),
    "Merry_Swimas_九龍公園":             (22.3010, 114.1688),
    "Merry_Swimas_荔枝角":              (22.3352, 114.1478),
    "香港體育會_荃景圍":                  (22.3762, 114.1134),
    "香港體育會_城門谷":                  (22.3715, 114.1780),
    "香港體育會_九龍公園":                (22.2998, 114.1697),
    "The_Pool_Things_九龍公園":          (22.3022, 114.1675),
    "The_Pool_Things_觀塘":             (22.3115, 114.2265),
    "The_Pool_Things_摩士公園":          (22.3386, 114.1935),
    "The_Pool_Things_堅尼地城":          (22.2812, 114.1281),
    "The_Pool_Things_荔枝角":           (22.3362, 114.1468),
    "The_Pool_Things_維多利亞公園":       (22.2831, 114.1908),
    "康文署_葵盛":                       (22.3627, 114.1342),
}

# h-Space area label
HSPACE_AREA = "港島·薄扶林"

# Org that is h-Space itself — exclude from competitors
HSPACE_ORG_KEYWORD = "香港傷健協會賽馬會傷健營"

# Column indices (0-based) for market research sheets
COL_ORG        = 0   # 機構名稱
COL_AREA       = 1   # 地區
COL_TYPE       = 2   # 性質
COL_COURSE     = 3   # 課程名稱
COL_DURATION   = 4   # 堂數時長（分鐘）
COL_CAPACITY   = 5   # 班額上限（人）
COL_INSTRUCTOR = 6   # 導師資歷
COL_PRICE      = 7   # 單堂價格（HKD）
COL_PKG_COUNT  = 8   # 套票堂數
COL_PKG_PRICE  = 9   # 套票價格（HKD）
COL_MONTHLY    = 10  # 月費（HKD）
COL_MEMBERSHIP = 11  # 會籍要求
COL_FACILITY   = 12  # 設施水準（1-5）
COL_CHANNEL    = 13  # 查詢渠道
COL_DATE       = 14  # 查詢日期
COL_NOTES      = 15  # 備註

# Column indices for Activity Master List "Vitality 躍動" sheet
ACT_NAME     = 0   # 活動名稱
ACT_DURATION = 6   # 時長 (Hour)
ACT_CAPACITY = 7   # 參加人數
ACT_PRICE    = 19  # 實際收費 (正價)

# Category metadata
CATEGORIES = {
    "水中健體": {
        "sheet": "水中健體",
        "category_en": "Aquatic Fitness",
        "output_file": "aquatic_fitness.json",
        "hspace_keyword": ("水中", "水健", "水Fit", "水袋"),
        "hspace_facility": 5,
    },
    "水中物理治療": {
        "sheet": "水中物理治療",
        "category_en": "Aquatic Physiotherapy",
        "output_file": "aquatic_physio.json",
        "hspace_keyword": None,   # no h-Space courses for physio
        "hspace_facility": 5,
    },
    "瑜珈": {
        "sheet": "瑜珈",
        "category_en": "Yoga",
        "output_file": "yoga.json",
        "hspace_keyword": None,
        "hspace_facility": 4,
    },
    "Mindfulness": {
        "sheet": "Mindfulness",
        "category_en": "Mindfulness",
        "output_file": "mindfulness.json",
        "hspace_keyword": None,
        "hspace_facility": 4,
    },
}

TYPE_MAP = {
    "公立": "pub",
    "NGO":  "ngo",
    "私立": "prv",
}

# ---------------------------------------------------------------------------
# Coordinate matching
# ---------------------------------------------------------------------------

def _norm(s: str) -> str:
    """Lowercase, strip spaces for loose matching."""
    return s.replace(" ", "").replace("　", "").lower()


def _get_coords_for_org(org: str, area: str) -> Optional[Tuple[float, float]]:
    """
    Return (lat, lng) for a competitor org+area combination.
    Tries increasingly loose matching against COORDS keys.
    """
    o = _norm(org or "")
    a = _norm(area or "")

    # Merry Swimas — check area for pool location
    if "merryswimas" in o or "Merry" in (org or ""):
        if "荔枝角" in (area or ""):
            return COORDS["Merry_Swimas_荔枝角"]
        return COORDS["Merry_Swimas_九龍公園"]

    # The Pool Things — check area
    if "thepoolthings" in o or "Pool Things" in (org or "") or "poolthings" in o:
        for loc in ["觀塘", "摩士公園", "堅尼地城", "荔枝角", "維多利亞公園", "維多利亞"]:
            if loc in (area or ""):
                key = f"The_Pool_Things_{loc}"
                if key in COORDS:
                    return COORDS[key]
        return COORDS["The_Pool_Things_九龍公園"]  # default

    # YMCA variants
    if "ymca" in o or "青年會" in (org or ""):
        if "港青" in (org or "") or "港青" in (area or ""):
            return COORDS["YMCA_港青"]
        if "新界" in (org or "") or "沙田" in (area or ""):
            return COORDS["YMCA_新界"]
        # default to 九龍
        return COORDS["YMCA_九龍"]

    # YWCA
    if "ywca" in o or "女青年會" in (org or ""):
        return COORDS["YWCA"]

    # 香港復康會
    if "復康會" in (org or ""):
        return COORDS["香港復康會_藍田"]

    # 紀利華木球會
    if "紀利華" in (org or ""):
        return COORDS["紀利華木球會"]

    # 香港體育會 — area may contain several pools separated by "；" or "/"
    if "香港體育會" in (org or ""):
        # Return first match; build_map_markers calls this per-row so each row
        # resolves independently via its area string.
        for loc_key, keywords in [
            ("香港體育會_荃景圍",   ["荃景圍"]),
            ("香港體育會_城門谷",   ["城門谷"]),
            ("香港體育會_九龍公園", ["九龍公園"]),
        ]:
            if any(kw in (area or "") for kw in keywords):
                return COORDS[loc_key]
        return COORDS["香港體育會_荃景圍"]  # default

    # 康文署 — check area
    if "康文署" in (org or "") or "康樂及文化事務署" in (org or ""):
        if "葵盛" in (area or "") or "葵盛" in (org or ""):
            return COORDS["康文署_葵盛"]
        return COORDS["康文署_葵盛"]

    # 協康會 — 薄扶林
    if "協康會" in (org or ""):
        return (22.2710, 114.1320)

    return None


# ---------------------------------------------------------------------------
# Statistics helpers
# ---------------------------------------------------------------------------

def _quartile(data: list[float], q: float) -> float:
    """
    Compute quartile using linear interpolation (same as numpy percentile default).
    q in [0, 100].
    """
    if not data:
        return 0.0
    s = sorted(data)
    n = len(s)
    if n == 1:
        return s[0]
    idx = (q / 100) * (n - 1)
    lo = int(idx)
    hi = lo + 1
    if hi >= n:
        return float(s[-1])
    frac = idx - lo
    return s[lo] + frac * (s[hi] - s[lo])


def compute_box(prices: list[float]) -> dict:
    if not prices:
        return {"min": None, "q1": None, "median": None, "q3": None, "max": None}
    s = sorted(prices)
    return {
        "min":    round(_quartile(s, 0),   2),
        "q1":     round(_quartile(s, 25),  2),
        "median": round(_quartile(s, 50),  2),
        "q3":     round(_quartile(s, 75),  2),
        "max":    round(_quartile(s, 100), 2),
    }


def compute_stats(all_prices: list[float],
                  ngo_prices: list[float],
                  prv_prices: list[float]) -> dict:
    def safe_median(lst):
        return round(statistics.median(lst), 2) if lst else None

    def safe_min(lst):
        return min(lst) if lst else None

    def safe_max(lst):
        return max(lst) if lst else None

    return {
        "ngo_median":     safe_median(ngo_prices),
        "ngo_min":        safe_min(ngo_prices),
        "ngo_max":        safe_max(ngo_prices),
        "private_median": safe_median(prv_prices),
        "all_median":     safe_median(all_prices),
        "all_min":        safe_min(all_prices),
        "all_max":        safe_max(all_prices),
    }


# ---------------------------------------------------------------------------
# Data readers
# ---------------------------------------------------------------------------

def read_market_sheet(wb, sheet_name: str) -> list[dict]:
    """
    Read a competitor market research sheet.
    Returns list of row dicts (header row skipped, empty orgs skipped,
    h-Space self-entry excluded).
    """
    if sheet_name not in wb.sheetnames:
        return []
    ws = wb[sheet_name]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        org = row[COL_ORG]
        if not org:
            continue
        org = str(org).strip()
        if not org:
            continue
        # Exclude h-Space's own entry
        if HSPACE_ORG_KEYWORD in org:
            continue
        rows.append({
            "org":        org,
            "area":       str(row[COL_AREA]).strip() if row[COL_AREA] else "",
            "type":       str(row[COL_TYPE]).strip() if row[COL_TYPE] else "",
            "course":     str(row[COL_COURSE]).strip() if row[COL_COURSE] else "",
            "duration":   row[COL_DURATION],
            "capacity":   row[COL_CAPACITY],
            "instructor": row[COL_INSTRUCTOR],
            "price":      row[COL_PRICE],
            "pkg_count":  row[COL_PKG_COUNT],
            "pkg_price":  row[COL_PKG_PRICE],
            "monthly":    row[COL_MONTHLY],
            "membership": str(row[COL_MEMBERSHIP]).strip() if row[COL_MEMBERSHIP] else "",
            "facility":   row[COL_FACILITY],
            "channel":    str(row[COL_CHANNEL]).strip() if row[COL_CHANNEL] else "",
            "notes":      str(row[COL_NOTES]).strip() if row[COL_NOTES] else "",
        })
    return rows


def _short_org(org: str) -> str:
    """Derive a short org label for display."""
    # Common substitutions
    replacements = [
        ("香港基督教女青年會 YWCA Y Fitness", "YWCA"),
        ("香港中華基督教青年會 YMCA 九龍會所", "YMCA 九龍"),
        ("香港中華基督教青年會 YMCA 新界會所", "YMCA 新界"),
        ("香港中華基督教青年會 YMCA 港青游泳學院", "YMCA 港青"),
        ("香港復康會適健中心（HK Wellness Centre）", "香港復康會"),
        ("香港體育會（HK Sport Association）", "香港體育會"),
        ("康樂及文化事務署（康文署）葵盛游泳池", "康文署 葵盛"),
        ("康樂及文化事務署（康文署）", "康文署"),
    ]
    for full, short in replacements:
        if full in org:
            return short
    # Fallback: first 10 chars
    return org[:10] if len(org) > 10 else org


def rows_to_competitors(rows: list[dict]) -> list[dict]:
    """Convert raw row dicts to competitor JSON objects."""
    competitors = []
    for r in rows:
        price = r["price"]
        try:
            price = float(price) if price is not None else None
        except (ValueError, TypeError):
            price = None

        lat, lng = (None, None)
        coords = _get_coords_for_org(r["org"], r["area"])
        if coords:
            lat, lng = coords

        duration = r["duration"]
        try:
            duration = int(duration) if duration is not None else None
        except (ValueError, TypeError):
            duration = None

        capacity = r["capacity"]
        try:
            capacity = int(capacity) if capacity is not None else None
        except (ValueError, TypeError):
            capacity = None

        facility = r["facility"]
        try:
            facility = int(facility) if facility is not None else None
        except (ValueError, TypeError):
            facility = None

        competitors.append({
            "org":        r["org"],
            "org_short":  _short_org(r["org"]),
            "course":     r["course"],
            "type":       r["type"],
            "price":      price,
            "facility":   facility,
            "duration_min": duration,
            "capacity":   capacity,
            "area":       r["area"],
            "lat":        lat,
            "lng":        lng,
            "membership": r["membership"],
            "notes":      r["notes"],
        })
    return competitors


def read_hspace_courses(category_keyword: Optional[str]) -> List[Dict]:
    """
    Read h-Space courses from Activity Master List.xlsx / Vitality 躍動 sheet.
    Returns courses where name contains category_keyword and price > 0.
    """
    if not category_keyword or not ACTIVITY_FILE.exists():
        return []

    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb_act = openpyxl.load_workbook(ACTIVITY_FILE, data_only=True)

    if "Vitality 躍動" not in wb_act.sheetnames:
        return []

    ws = wb_act["Vitality 躍動"]
    courses = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = row[ACT_NAME]
        if not name or not isinstance(name, str):
            continue
        name = name.strip()
        keywords = (category_keyword,) if isinstance(category_keyword, str) else category_keyword
        if not any(kw in name for kw in keywords):
            continue

        price_val = row[ACT_PRICE] if len(row) > ACT_PRICE else None
        try:
            price = float(price_val) if price_val is not None else 0.0
        except (ValueError, TypeError):
            price = 0.0

        if price <= 0:
            continue

        duration_hr = row[ACT_DURATION] if len(row) > ACT_DURATION else None
        try:
            duration_min = int(float(duration_hr) * 60) if duration_hr is not None else None
        except (ValueError, TypeError):
            duration_min = None

        capacity_val = row[ACT_CAPACITY] if len(row) > ACT_CAPACITY else None
        try:
            capacity = int(capacity_val) if capacity_val is not None else None
        except (ValueError, TypeError):
            capacity = None

        courses.append({
            "name":         name,
            "price":        int(price),
            "duration_min": duration_min,
            "capacity":     capacity,
        })
    return courses


EXTRA_MARKERS = [
    # 香港體育會 multi-pool row uses combined area string; add all 3 locations explicitly
    {"org": "香港體育會", "org_short": "香港體育會（荃景圍）", "type": "私立",
     "area": "新界 · 荃景圍", "key": "香港體育會_荃景圍",
     "price_note": "水中健體班 $199–$290"},
    {"org": "香港體育會", "org_short": "香港體育會（城門谷）", "type": "私立",
     "area": "新界 · 城門谷", "key": "香港體育會_城門谷",
     "price_note": "水中健體班 $199–$290"},
    {"org": "香港體育會", "org_short": "香港體育會（九龍公園）", "type": "私立",
     "area": "九龍 · 九龍公園", "key": "香港體育會_九龍公園",
     "price_note": "水中健體班 $199–$290"},
    # The Pool Things has 6 pools — all come through the area-based coord lookup
    # but the duplicate-coord check collapses them; force unique entry per pool
    {"org": "The Pool Things", "org_short": "The Pool Things（觀塘）",   "type": "私立",
     "area": "九龍 · 觀塘",   "key": "The_Pool_Things_觀塘",   "price_note": "燃脂 $200 / 復健 $250"},
    {"org": "The Pool Things", "org_short": "The Pool Things（摩士公園）","type": "私立",
     "area": "九龍 · 黃大仙", "key": "The_Pool_Things_摩士公園","price_note": "燃脂 $200 / 復健 $250"},
    {"org": "The Pool Things", "org_short": "The Pool Things（堅尼地城）","type": "私立",
     "area": "港島 · 堅尼地城","key": "The_Pool_Things_堅尼地城","price_note": "燃脂 $200 / 復健 $250"},
    {"org": "The Pool Things", "org_short": "The Pool Things（荔枝角）",  "type": "私立",
     "area": "九龍 · 荔枝角", "key": "The_Pool_Things_荔枝角",  "price_note": "燃脂 $200 / 復健 $250"},
    {"org": "The Pool Things", "org_short": "The Pool Things（維多利亞公園）","type": "私立",
     "area": "港島 · 銅鑼灣","key": "The_Pool_Things_維多利亞公園","price_note": "燃脂 $200 / 復健 $250"},
    {"org": "Merry Swimas", "org_short": "Merry Swimas（荔枝角公園）","type": "私立",
     "area": "九龍 · 荔枝角公園","key": "Merry_Swimas_荔枝角","price_note": "水中運動 $200 / 體驗班 $250"},
]


def build_map_markers(competitors: list[dict],
                      category_en: str,
                      hspace_courses: list[dict]) -> list[dict]:
    """
    Build unique map markers from competitor list + h-Space.
    One marker per unique (lat, lng) location.
    """
    markers: dict[tuple, dict] = {}

    # h-Space marker
    hs_lat, hs_lng = COORDS["h-Space"]
    if hspace_courses:
        popup_parts = [f"{c['name']} ${c['price']}" for c in hspace_courses]
        popup_price = " / ".join(popup_parts)
    else:
        popup_price = ""

    markers[(hs_lat, hs_lng)] = {
        "name":        "h-Space 幸薈",
        "type":        "hs",
        "lat":         hs_lat,
        "lng":         hs_lng,
        "area":        HSPACE_AREA,
        "popup_price": popup_price,
    }

    # Competitor markers
    for comp in competitors:
        if comp["lat"] is None or comp["lng"] is None:
            continue
        key = (comp["lat"], comp["lng"])
        t = TYPE_MAP.get(comp["type"], "prv")

        if key not in markers:
            markers[key] = {
                "name":        comp["org_short"],
                "type":        t,
                "lat":         comp["lat"],
                "lng":         comp["lng"],
                "area":        comp["area"],
                "popup_price": f"{comp['course']} ${comp['price']}" if comp["price"] else comp["course"],
            }
        else:
            # Enrich existing marker if prices differ
            existing = markers[key]
            new_price_str = f"{comp['course']} ${comp['price']}" if comp["price"] else comp["course"]
            if new_price_str not in existing["popup_price"]:
                existing["popup_price"] = existing["popup_price"] + " / " + new_price_str if existing["popup_price"] else new_price_str

    # Inject extra static markers for multi-location orgs
    for em in EXTRA_MARKERS:
        if em["key"] not in COORDS:
            continue
        lat, lng = COORDS[em["key"]]
        key = (lat, lng)
        if key not in markers:
            t = TYPE_MAP.get(em["type"], "prv")
            markers[key] = {
                "name":        em["org_short"],
                "type":        t,
                "lat":         lat,
                "lng":         lng,
                "area":        em["area"],
                "popup_price": em["price_note"],
            }

    return list(markers.values())


# ---------------------------------------------------------------------------
# Build one category JSON
# ---------------------------------------------------------------------------

def build_category_json(category: str, meta_cfg: dict, wb_market) -> dict:
    sheet_name = meta_cfg["sheet"]
    rows = read_market_sheet(wb_market, sheet_name)
    competitors = rows_to_competitors(rows)

    hspace_courses = []
    if meta_cfg["hspace_keyword"]:
        hspace_courses = read_hspace_courses(meta_cfg["hspace_keyword"])

    # Price lists for stats
    all_prices  = [c["price"] for c in competitors if c["price"] is not None]
    ngo_prices  = [c["price"] for c in competitors if c["price"] is not None and c["type"] == "NGO"]
    prv_prices  = [c["price"] for c in competitors if c["price"] is not None and c["type"] == "私立"]
    pub_prices  = [c["price"] for c in competitors if c["price"] is not None and c["type"] == "公立"]
    hs_prices   = [c["price"] for c in hspace_courses if c.get("price")]

    # Unique orgs (for competitor_count)
    unique_orgs = len({c["org"] for c in competitors})

    map_markers = build_map_markers(competitors, meta_cfg["category_en"], hspace_courses)

    today = date.today().isoformat()

    result = {
        "meta": {
            "category":              category,
            "category_en":           meta_cfg["category_en"],
            "updated":               today,
            "competitor_count":      unique_orgs,
            "competitor_course_count": len(competitors),
        },
        "hspace": {
            "facility": meta_cfg["hspace_facility"],
            "courses":  hspace_courses,
        },
        "competitors": competitors,
        "map_markers": map_markers,
        "stats":       compute_stats(all_prices, ngo_prices, prv_prices),
        "box_plot": {
            "public":  compute_box(pub_prices),
            "ngo":     compute_box(ngo_prices),
            "private": compute_box(prv_prices),
            "hspace":  compute_box(hs_prices),
        },
    }

    if not competitors:
        result["meta"]["note"] = "No competitor data yet — sheet is empty."

    return result


# ---------------------------------------------------------------------------
# Main conversion run
# ---------------------------------------------------------------------------

def run_conversion() -> list[dict]:
    """
    Run full conversion. Returns summary rows for printing.
    """
    if not MARKET_FILE.exists():
        print(f"ERROR: Market research file not found: {MARKET_FILE}")
        sys.exit(1)

    DATA_DIR.mkdir(parents=True, exist_ok=True)

    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb_market = openpyxl.load_workbook(MARKET_FILE, data_only=True)

    summary = []

    for category, meta_cfg in CATEGORIES.items():
        data = build_category_json(category, meta_cfg, wb_market)
        out_path = DATA_DIR / meta_cfg["output_file"]
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

        stats = data["stats"]
        n_comp = data["meta"]["competitor_course_count"]
        n_hs   = len(data["hspace"]["courses"])
        summary.append({
            "category":    category,
            "category_en": meta_cfg["category_en"],
            "competitors": n_comp,
            "hs_courses":  n_hs,
            "all_median":  stats["all_median"],
            "ngo_median":  stats["ngo_median"],
            "file":        str(out_path),
        })

    return summary


def print_summary(summary: list[dict]) -> None:
    """Print a formatted summary table to stdout."""
    print()
    print("=" * 76)
    print(f"  h-Space Market Research Converter — {date.today().isoformat()}")
    print("=" * 76)
    col = "{:<20} {:>10} {:>9} {:>11} {:>10}"
    print(col.format("Category", "Comp.courses", "HS crs", "All med$", "NGO med$"))
    print("-" * 76)
    for row in summary:
        print(col.format(
            row["category_en"][:20],
            row["competitors"],
            row["hs_courses"],
            str(row["all_median"]) if row["all_median"] is not None else "—",
            str(row["ngo_median"]) if row["ngo_median"] is not None else "—",
        ))
    print("-" * 76)
    print("Output files:")
    for row in summary:
        print(f"  {row['file']}")
    print()


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Convert h-Space market research Excel files to JSON."
    )
    parser.add_argument(
        "--watch",
        action="store_true",
        help="Re-run conversion every 30 seconds (Ctrl-C to stop).",
    )
    args = parser.parse_args()

    if args.watch:
        print(f"Watch mode — converting every 30 seconds. Ctrl-C to stop.")
        while True:
            try:
                summary = run_conversion()
                print_summary(summary)
                time.sleep(30)
            except KeyboardInterrupt:
                print("\nStopped.")
                break
    else:
        summary = run_conversion()
        print_summary(summary)


if __name__ == "__main__":
    main()
