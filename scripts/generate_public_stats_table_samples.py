# -*- coding: utf-8 -*-
"""Fetch public statistics and render complex table PDFs for evidence tests."""

from __future__ import annotations

import csv
import json
import math
import time
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "data" / "input" / "business_capture_samples" / "05_public_stats_tables"
PAGES_DIR = OUT_DIR / "pages"
RAW_DIR = OUT_DIR / "source_data"

COUNTRIES = ["US", "JP", "DE", "CN", "IN", "BR", "GB", "FR"]
YEARS = list(range(2019, 2026))
SNAPSHOT_YEAR = 2023
INDICATORS = {
    "NY.GDP.MKTP.CD": {
        "short": "GDP",
        "name": "GDP (current US$)",
        "unit": "current US$",
    },
    "SP.POP.TOTL": {
        "short": "Population",
        "name": "Population, total",
        "unit": "persons",
    },
    "SL.UEM.TOTL.ZS": {
        "short": "Unemployment",
        "name": "Unemployment, total (% of labor force)",
        "unit": "%",
    },
    "FP.CPI.TOTL.ZG": {
        "short": "Inflation",
        "name": "Inflation, consumer prices (annual %)",
        "unit": "%",
    },
}

API_DOC_URL = "https://datahelpdesk.worldbank.org/knowledgebase/articles/898581-api-basic-call-structures"
API_TERMS_URL = "https://www.worldbank.org/en/about/legal/terms-of-use-for-datasets"
API_BASE = "https://api.worldbank.org/v2"


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        Path(r"C:\Windows\Fonts\NotoSansJP-VF.ttf"),
        Path(r"C:\Windows\Fonts\meiryob.ttc" if bold else r"C:\Windows\Fonts\meiryo.ttc"),
        Path(r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


F = {
    "title": font(48, True),
    "h1": font(34, True),
    "h2": font(26, True),
    "body": font(22),
    "small": font(18),
    "tiny": font(15),
    "micro": font(13),
    "body_b": font(22, True),
    "small_b": font(18, True),
    "tiny_b": font(15, True),
}


def fetch_json(url: str, *, attempts: int = 3) -> Any:
    req = urllib.request.Request(url, headers={"User-Agent": "CaptureFrameTestData/1.0"})
    last_error: Exception | None = None
    for attempt in range(1, attempts + 1):
        try:
            with urllib.request.urlopen(req, timeout=35) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception as exc:  # noqa: BLE001 - retry transient API/network failures.
            last_error = exc
            if attempt < attempts:
                time.sleep(1.5 * attempt)
    raise RuntimeError(f"Failed to fetch {url}") from last_error


def wb_url(path: str, params: dict[str, str]) -> str:
    return f"{API_BASE}/{path}?{urllib.parse.urlencode(params)}"


def fetch_world_bank_data() -> dict[str, Any]:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    country_path = f"country/{';'.join(COUNTRIES)}"
    country_url = wb_url(country_path, {"format": "json", "per_page": "200"})
    country_payload = fetch_json(country_url)

    indicator_payloads: dict[str, Any] = {}
    indicator_urls: dict[str, str] = {}
    date_range = f"{YEARS[0]}:{YEARS[-1]}"
    for code in INDICATORS:
        path = f"country/{';'.join(COUNTRIES)}/indicator/{code}"
        url = wb_url(
            path,
            {
                "format": "json",
                "date": date_range,
                "per_page": "500",
            },
        )
        indicator_payloads[code] = fetch_json(url)
        indicator_urls[code] = url

    raw = {
        "fetched_at_utc": datetime.now(timezone.utc).isoformat(),
        "source": "World Bank Indicators API / World Development Indicators",
        "api_doc_url": API_DOC_URL,
        "terms_url": API_TERMS_URL,
        "country_url": country_url,
        "indicator_urls": indicator_urls,
        "country_payload": country_payload,
        "indicator_payloads": indicator_payloads,
    }
    (RAW_DIR / "world_bank_wdi_raw.json").write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")
    return raw


def normalize(raw: dict[str, Any]) -> tuple[dict[str, dict[str, Any]], dict[tuple[str, str, int], float | None]]:
    country_meta: dict[str, dict[str, Any]] = {}
    for row in (raw["country_payload"][1] or []):
        iso3 = row.get("id")
        iso2 = row.get("iso2Code")
        country_meta[iso2] = {
            "iso2": iso2,
            "iso3": iso3,
            "name": row.get("name") or iso2,
            "region": (row.get("region") or {}).get("value") or "",
            "income": (row.get("incomeLevel") or {}).get("value") or "",
            "capital": row.get("capitalCity") or "",
        }

    values: dict[tuple[str, str, int], float | None] = {}
    rows_for_csv: list[dict[str, Any]] = []
    for code, payload in raw["indicator_payloads"].items():
        for row in (payload[1] or []):
            iso3 = row.get("countryiso3code") or ""
            year = int(row.get("date"))
            value = row.get("value")
            values[(iso3, code, year)] = float(value) if value is not None else None
            rows_for_csv.append(
                {
                    "country_iso3": iso3,
                    "country": (row.get("country") or {}).get("value") or "",
                    "indicator_code": code,
                    "indicator": INDICATORS[code]["name"],
                    "year": year,
                    "value": value,
                    "unit": INDICATORS[code]["unit"],
                    "decimal": row.get("decimal"),
                    "footnote": row.get("footnote") or "",
                }
            )

    with (OUT_DIR / "world_bank_wdi_selected_2019_2025.csv").open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["country_iso3", "country", "indicator_code", "indicator", "year", "value", "unit", "decimal", "footnote"],
        )
        writer.writeheader()
        writer.writerows(rows_for_csv)

    return country_meta, values


def val(values: dict[tuple[str, str, int], float | None], iso3: str, code: str, year: int) -> float | None:
    return values.get((iso3, code, year))


def gdp_pc(values: dict[tuple[str, str, int], float | None], iso3: str, year: int) -> float | None:
    gdp = val(values, iso3, "NY.GDP.MKTP.CD", year)
    pop = val(values, iso3, "SP.POP.TOTL", year)
    if gdp is None or not pop:
        return None
    return gdp / pop


def fmt(value: float | None, kind: str) -> str:
    if value is None:
        return "n/a"
    if kind == "gdp_bn":
        return f"{value / 1_000_000_000:,.1f}"
    if kind == "pop_m":
        return f"{value / 1_000_000:,.1f}"
    if kind == "pct":
        return f"{value:.1f}"
    if kind == "usd":
        return f"{value:,.0f}"
    return f"{value:,.2f}"


def text_wh(draw: ImageDraw.ImageDraw, text: str, ft: ImageFont.ImageFont) -> tuple[int, int]:
    box = draw.textbbox((0, 0), text, font=ft)
    return box[2] - box[0], box[3] - box[1]


def draw_text_fit(
    draw: ImageDraw.ImageDraw,
    rect: tuple[int, int, int, int],
    text: str,
    ft: ImageFont.ImageFont,
    fill=(30, 30, 30),
    align: str = "left",
) -> None:
    x1, y1, x2, y2 = rect
    max_w = max(1, x2 - x1 - 12)
    display = str(text)
    while display and text_wh(draw, display, ft)[0] > max_w:
        display = display[:-2] + "…"
    tw, th = text_wh(draw, display, ft)
    if align == "right":
        tx = x2 - tw - 8
    elif align == "center":
        tx = x1 + (x2 - x1 - tw) // 2
    else:
        tx = x1 + 8
    ty = y1 + (y2 - y1 - th) // 2 - 1
    draw.text((tx, ty), display, font=ft, fill=fill)


def draw_cell(
    draw: ImageDraw.ImageDraw,
    rect: tuple[int, int, int, int],
    text: str,
    ft: ImageFont.ImageFont,
    *,
    bg=(255, 255, 255),
    outline=(100, 108, 118),
    fill=(30, 30, 30),
    align="left",
    width=1,
) -> None:
    draw.rectangle(rect, fill=bg, outline=outline, width=width)
    draw_text_fit(draw, rect, text, ft, fill=fill, align=align)


def draw_wrapped(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int],
    text: str,
    ft: ImageFont.ImageFont,
    max_width: int,
    *,
    line_gap: int = 8,
    fill=(70, 70, 70),
) -> int:
    x, y = xy
    lines: list[str] = []
    for para in text.split("\n"):
        current = ""
        for ch in para:
            candidate = current + ch
            if text_wh(draw, candidate, ft)[0] <= max_width or not current:
                current = candidate
            else:
                lines.append(current)
                current = ch
        lines.append(current)
    for line in lines:
        draw.text((x, y), line, font=ft, fill=fill)
        y += text_wh(draw, line or " ", ft)[1] + line_gap
    return y


def page_base(title: str, subtitle: str) -> tuple[Image.Image, ImageDraw.ImageDraw]:
    img = Image.new("RGB", (2400, 1700), (252, 253, 255))
    draw = ImageDraw.Draw(img)
    draw.ink = 0
    draw.text((70, 52), title, font=F["title"], fill=(24, 42, 68))
    draw.text((72, 118), subtitle, font=F["small"], fill=(78, 88, 100))
    draw.line((70, 165, 2330, 165), fill=(45, 96, 142), width=4)
    return img, draw


def sorted_countries(country_meta: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    countries = [country_meta[c] for c in COUNTRIES if c in country_meta]
    return sorted(countries, key=lambda c: (c["region"], c["name"]))


def missing_latest(values: dict[tuple[str, str, int], float | None], iso3: str) -> str:
    missing = [meta["short"] for code, meta in INDICATORS.items() if val(values, iso3, code, YEARS[-1]) is None]
    return "2025 present" if not missing else "2025 missing: " + ", ".join(missing)


def render_page_1(country_meta: dict[str, dict[str, Any]], values: dict[tuple[str, str, int], float | None]) -> Image.Image:
    img, d = page_base(
        "World Bank WDI Public Statistics - Complex Table PDF",
        f"Selected economies, snapshot year {SNAPSHOT_YEAR}; values fetched from World Bank Indicators API.",
    )
    x0, y0 = 70, 235
    col_w = [210, 230, 80, 250, 180, 160, 160, 160, 170, 300]
    xs = [x0]
    for w in col_w:
        xs.append(xs[-1] + w)

    groups = [
        ("Identification", 0, 4),
        ("Scale indicators", 4, 6),
        ("Labor & prices", 6, 8),
        ("Derived / data status", 8, 10),
    ]
    for label, start, end in groups:
        draw_cell(d, (xs[start], y0, xs[end], y0 + 50), label, F["small_b"], bg=(224, 234, 245), align="center", width=2)
    headers = [
        "Region",
        "Economy",
        "ISO3",
        "Income level",
        "GDP 2023\nUS$bn",
        "Population\nmillion",
        "Unemp.\n%",
        "Inflation\n%",
        "GDP pc\nUS$",
        "Latest-year status",
    ]
    for i, header in enumerate(headers):
        draw_cell(d, (xs[i], y0 + 50, xs[i + 1], y0 + 115), header, F["tiny_b"], bg=(236, 241, 247), align="center")

    y = y0 + 115
    current_region = ""
    for c in sorted_countries(country_meta):
        if c["region"] != current_region:
            current_region = c["region"]
            draw_cell(d, (xs[0], y, xs[-1], y + 44), current_region, F["small_b"], bg=(245, 248, 252), fill=(38, 74, 116))
            y += 44
        iso3 = c["iso3"]
        row = [
            "",
            c["name"],
            iso3,
            c["income"],
            fmt(val(values, iso3, "NY.GDP.MKTP.CD", SNAPSHOT_YEAR), "gdp_bn"),
            fmt(val(values, iso3, "SP.POP.TOTL", SNAPSHOT_YEAR), "pop_m"),
            fmt(val(values, iso3, "SL.UEM.TOTL.ZS", SNAPSHOT_YEAR), "pct"),
            fmt(val(values, iso3, "FP.CPI.TOTL.ZG", SNAPSHOT_YEAR), "pct"),
            fmt(gdp_pc(values, iso3, SNAPSHOT_YEAR), "usd"),
            missing_latest(values, iso3),
        ]
        for i, cell in enumerate(row):
            bg = (255, 255, 255) if i != 9 else (255, 250, 235)
            align = "right" if i in {4, 5, 6, 7, 8} else "left"
            draw_cell(d, (xs[i], y, xs[i + 1], y + 66), cell, F["tiny"], bg=bg, align=align)
        y += 66

    foot = (
        "Units: GDP is shown in billions of current US dollars; population is shown in millions; GDP pc is derived locally as GDP/population. "
        "A status cell reports whether values for the latest requested year, 2025, were returned by the API. "
        "Source: World Bank Indicators API, World Development Indicators."
    )
    draw_wrapped(d, (75, 1430), foot, F["small"], 2200)
    d.text((75, 1605), f"API docs: {API_DOC_URL}", font=F["tiny"], fill=(70, 70, 70))
    return img


def render_page_2(country_meta: dict[str, dict[str, Any]], values: dict[tuple[str, str, int], float | None]) -> Image.Image:
    img, d = page_base(
        "Multi-Year Indicator Matrix",
        "Each year has three subcolumns: GDP current US$bn, unemployment %, and inflation %. n/a means no value was returned by the API.",
    )
    x0, y0 = 55, 230
    country_w = 170
    sub_w = 96
    xs = [x0, x0 + country_w]
    for _ in YEARS:
        for _sub in range(3):
            xs.append(xs[-1] + sub_w)
    draw_cell(d, (x0, y0, x0 + country_w, y0 + 92), "Economy", F["tiny_b"], bg=(229, 237, 247), align="center", width=2)
    x = x0 + country_w
    for year in YEARS:
        draw_cell(d, (x, y0, x + sub_w * 3, y0 + 46), str(year), F["small_b"], bg=(220, 232, 245), align="center", width=2)
        for label in ["GDP", "Unemp.", "Infl."]:
            draw_cell(d, (x, y0 + 46, x + sub_w, y0 + 92), label, F["micro"], bg=(236, 242, 248), align="center")
            x += sub_w
    y = y0 + 92
    for idx, c in enumerate(sorted_countries(country_meta)):
        iso3 = c["iso3"]
        row_bg = (255, 255, 255) if idx % 2 == 0 else (248, 250, 253)
        draw_cell(d, (x0, y, x0 + country_w, y + 64), c["name"], F["micro"], bg=row_bg)
        x = x0 + country_w
        for year in YEARS:
            cells = [
                fmt(val(values, iso3, "NY.GDP.MKTP.CD", year), "gdp_bn"),
                fmt(val(values, iso3, "SL.UEM.TOTL.ZS", year), "pct"),
                fmt(val(values, iso3, "FP.CPI.TOTL.ZG", year), "pct"),
            ]
            for cell in cells:
                bg = (252, 239, 229) if cell == "n/a" else row_bg
                draw_cell(d, (x, y, x + sub_w, y + 64), cell, F["micro"], bg=bg, align="right")
                x += sub_w
        y += 64
    note = (
        "This deliberately dense matrix tests row/column intersection, multi-level headers, year groups, n/a cells, and numeric comparison. "
        "Comments may ask for a single cell, adjacent cells across years, or all cells satisfying a threshold such as inflation > 5%."
    )
    draw_wrapped(d, (70, 1410), note, F["small"], 2200)
    return img


def availability_counts(values: dict[tuple[str, str, int], float | None], iso3: str, code: str) -> tuple[int, list[int]]:
    missing = [year for year in YEARS if val(values, iso3, code, year) is None]
    return len(YEARS) - len(missing), missing


def render_page_3(country_meta: dict[str, dict[str, Any]], values: dict[tuple[str, str, int], float | None]) -> Image.Image:
    img, d = page_base(
        "Ranking and Data Availability Audit",
        "Derived rankings and availability heatmap from the same World Bank API data cache.",
    )
    countries = sorted_countries(country_meta)
    rank_rows = []
    for c in countries:
        pc = gdp_pc(values, c["iso3"], SNAPSHOT_YEAR)
        rank_rows.append((pc if pc is not None else -1, c))
    rank_rows.sort(reverse=True, key=lambda item: item[0])

    x0, y0 = 70, 235
    col_w = [90, 240, 150, 180, 180, 260]
    xs = [x0]
    for w in col_w:
        xs.append(xs[-1] + w)
    draw_cell(d, (x0, y0, xs[-1], y0 + 48), f"GDP per capita ranking ({SNAPSHOT_YEAR})", F["small_b"], bg=(224, 234, 245), align="center", width=2)
    headers = ["Rank", "Economy", "GDP pc US$", "GDP US$bn", "Population m", "Interpretation cue"]
    for i, header in enumerate(headers):
        draw_cell(d, (xs[i], y0 + 48, xs[i + 1], y0 + 96), header, F["tiny_b"], bg=(236, 241, 247), align="center")
    y = y0 + 96
    for rank, (pc, c) in enumerate(rank_rows, start=1):
        iso3 = c["iso3"]
        cue = ">= 50k" if pc >= 50_000 else ("population scale" if c["name"] in {"India", "China"} else "")
        row = [
            str(rank),
            c["name"],
            fmt(pc, "usd"),
            fmt(val(values, iso3, "NY.GDP.MKTP.CD", SNAPSHOT_YEAR), "gdp_bn"),
            fmt(val(values, iso3, "SP.POP.TOTL", SNAPSHOT_YEAR), "pop_m"),
            cue,
        ]
        for i, cell in enumerate(row):
            bg = (255, 255, 255) if rank % 2 else (248, 250, 253)
            if i == 5 and cue:
                bg = (239, 248, 238)
            align = "right" if i in {0, 2, 3, 4} else "left"
            draw_cell(d, (xs[i], y, xs[i + 1], y + 52), cell, F["tiny"], bg=bg, align=align)
        y += 52

    hx0, hy0 = 1300, 235
    h_col_w = [190, 190, 190, 190, 190]
    hxs = [hx0]
    for w in h_col_w:
        hxs.append(hxs[-1] + w)
    draw_cell(d, (hx0, hy0, hxs[-1], hy0 + 48), f"Availability by indicator ({YEARS[0]}-{YEARS[-1]})", F["small_b"], bg=(224, 234, 245), align="center", width=2)
    headers = ["Economy", "GDP", "Population", "Unemp.", "Inflation"]
    for i, header in enumerate(headers):
        draw_cell(d, (hxs[i], hy0 + 48, hxs[i + 1], hy0 + 96), header, F["tiny_b"], bg=(236, 241, 247), align="center")
    y = hy0 + 96
    for idx, c in enumerate(countries):
        iso3 = c["iso3"]
        draw_cell(d, (hxs[0], y, hxs[1], y + 56), c["name"], F["micro"], bg=(255, 255, 255) if idx % 2 == 0 else (248, 250, 253))
        for col, code in enumerate(INDICATORS, start=1):
            count, missing = availability_counts(values, iso3, code)
            text = f"{count}/{len(YEARS)}"
            if missing:
                text += " miss " + ",".join(str(m)[-2:] for m in missing[:3])
            bg = (222, 242, 222) if not missing else ((255, 242, 204) if count >= len(YEARS) - 2 else (252, 223, 223))
            draw_cell(d, (hxs[col], y, hxs[col + 1], y + 56), text, F["micro"], bg=bg, align="center")
        y += 56

    facts_y = 940
    d.rounded_rectangle((70, facts_y, 2330, 1355), radius=8, fill=(248, 250, 253), outline=(160, 170, 185), width=2)
    d.text((100, facts_y + 28), "Generated evidence cues", font=F["h2"], fill=(24, 42, 68))
    facts = generated_facts(country_meta, values)
    draw_wrapped(d, (100, facts_y + 85), "\n".join(f"- {fact}" for fact in facts), F["small"], 2180, line_gap=10)
    d.text((75, 1548), "Source attribution: World Bank Indicators API / World Development Indicators. Generated locally for Capture Frame testing.", font=F["small"], fill=(70, 70, 70))
    d.text((75, 1592), f"Dataset terms: {API_TERMS_URL}", font=F["tiny"], fill=(70, 70, 70))
    return img


def generated_facts(country_meta: dict[str, dict[str, Any]], values: dict[tuple[str, str, int], float | None]) -> list[str]:
    countries = sorted_countries(country_meta)
    top_gdp = max(countries, key=lambda c: val(values, c["iso3"], "NY.GDP.MKTP.CD", SNAPSHOT_YEAR) or -1)
    top_unemp = max(countries, key=lambda c: val(values, c["iso3"], "SL.UEM.TOTL.ZS", SNAPSHOT_YEAR) or -1)
    high_pc = [
        c["name"]
        for c in countries
        if (gdp_pc(values, c["iso3"], SNAPSHOT_YEAR) or 0) >= 50_000
    ]
    high_infl_2022 = [
        c["name"]
        for c in countries
        if (val(values, c["iso3"], "FP.CPI.TOTL.ZG", 2022) or -999) > 5
    ]
    missing_2025 = []
    for c in countries:
        missing = [meta["short"] for code, meta in INDICATORS.items() if val(values, c["iso3"], code, YEARS[-1]) is None]
        if missing:
            missing_2025.append(f"{c['name']}: {', '.join(missing)}")
    return [
        f"Highest GDP in {SNAPSHOT_YEAR}: {top_gdp['name']} ({fmt(val(values, top_gdp['iso3'], 'NY.GDP.MKTP.CD', SNAPSHOT_YEAR), 'gdp_bn')} US$bn).",
        f"Highest unemployment in {SNAPSHOT_YEAR}: {top_unemp['name']} ({fmt(val(values, top_unemp['iso3'], 'SL.UEM.TOTL.ZS', SNAPSHOT_YEAR), 'pct')}%).",
        "GDP per capita >= 50,000 US$: " + (", ".join(high_pc) if high_pc else "none in selected economies"),
        "Inflation > 5% in 2022: " + (", ".join(high_infl_2022) if high_infl_2022 else "none in selected economies"),
        "2025 missing indicators: " + ("; ".join(missing_2025[:8]) if missing_2025 else "none in selected economies"),
    ]


def save_pages_and_pdf(pages: list[Image.Image]) -> Path:
    PAGES_DIR.mkdir(parents=True, exist_ok=True)
    page_paths = [
        PAGES_DIR / "wb_public_stats_page_001_macro_snapshot.png",
        PAGES_DIR / "wb_public_stats_page_002_year_matrix.png",
        PAGES_DIR / "wb_public_stats_page_003_ranking_availability.png",
    ]
    for page, path in zip(pages, page_paths):
        page.save(path)
    pdf_path = OUT_DIR / "wb_public_stats_complex_tables.pdf"
    pages[0].save(pdf_path, "PDF", resolution=180, save_all=True, append_images=pages[1:])
    return pdf_path


def build_cases(country_meta: dict[str, dict[str, Any]], values: dict[tuple[str, str, int], float | None]) -> dict[str, Any]:
    countries = sorted_countries(country_meta)
    top_gdp = max(countries, key=lambda c: val(values, c["iso3"], "NY.GDP.MKTP.CD", SNAPSHOT_YEAR) or -1)
    top_unemp = max(countries, key=lambda c: val(values, c["iso3"], "SL.UEM.TOTL.ZS", SNAPSHOT_YEAR) or -1)
    high_pc = [c for c in countries if (gdp_pc(values, c["iso3"], SNAPSHOT_YEAR) or 0) >= 50_000]
    high_infl_2022 = [c for c in countries if (val(values, c["iso3"], "FP.CPI.TOTL.ZG", 2022) or -999) > 5]
    missing_2025 = [
        c for c in countries if any(val(values, c["iso3"], code, YEARS[-1]) is None for code in INDICATORS)
    ]
    pdf_rel = "05_public_stats_tables/wb_public_stats_complex_tables.pdf"
    page_rel = {
        1: "05_public_stats_tables/pages/wb_public_stats_page_001_macro_snapshot.png",
        2: "05_public_stats_tables/pages/wb_public_stats_page_002_year_matrix.png",
        3: "05_public_stats_tables/pages/wb_public_stats_page_003_ranking_availability.png",
    }

    def case(case_id: str, page: int, comment: str, case_type: str, min_boxes: int, max_boxes: int, evidence: list[dict[str, str]], tags: list[str]) -> dict[str, Any]:
        return {
            "id": case_id,
            "document": pdf_rel,
            "page": page,
            "image": page_rel[page],
            "comment": comment,
            "case_type": case_type,
            "expected_box_count": {"min": min_boxes, "max": max_boxes},
            "expected_evidence": evidence,
            "difficulty_tags": tags,
            "source": "World Bank Indicators API / World Development Indicators",
        }

    cases = [
        case(
            "WB-TBL-001",
            1,
            f"{SNAPSHOT_YEAR}年のGDPが最も大きい国は {top_gdp['name']} です。",
            "ranked_table_lookup",
            1,
            2,
            [
                {
                    "role": "result_row",
                    "should_box": f"Page 1の {top_gdp['name']} 行。GDP 2023 US$bn の値 {fmt(val(values, top_gdp['iso3'], 'NY.GDP.MKTP.CD', SNAPSHOT_YEAR), 'gdp_bn')} を含める。",
                    "box_policy": "row_or_country_and_gdp_cell",
                }
            ],
            ["public_stats", "ranking", "multi_level_header"],
        ),
        case(
            "WB-TBL-002",
            2,
            "Japan の2020年と2021年のGDPを比較する根拠を示してください。",
            "adjacent_year_cells",
            2,
            2,
            [
                {"role": "source", "should_box": "Page 2のJapan行、2020年グループ内のGDPセル。", "box_policy": "table_cell"},
                {"role": "source", "should_box": "Page 2のJapan行、2021年グループ内のGDPセル。", "box_policy": "table_cell"},
            ],
            ["public_stats", "row_column_intersection", "year_comparison"],
        ),
        case(
            "WB-TBL-003",
            1,
            f"{SNAPSHOT_YEAR}年の失業率が最も高い国は {top_unemp['name']} です。",
            "ranked_table_lookup",
            1,
            2,
            [
                {
                    "role": "result_row",
                    "should_box": f"Page 1の {top_unemp['name']} 行。Unemp. % の値 {fmt(val(values, top_unemp['iso3'], 'SL.UEM.TOTL.ZS', SNAPSHOT_YEAR), 'pct')} を含める。",
                    "box_policy": "row_or_unemployment_cell",
                }
            ],
            ["public_stats", "max_value", "indicator_column"],
        ),
        case(
            "WB-TBL-004",
            3,
            "一人当たりGDPが50,000 US$以上の国をすべて示してください。",
            "threshold_multi_row",
            max(1, len(high_pc)),
            max(1, len(high_pc)),
            [
                {
                    "role": "source",
                    "should_box": "Page 3のGDP per capita rankingで、Interpretation cueが「>= 50k」またはGDP pc US$が50,000以上の各行: "
                    + (", ".join(c["name"] for c in high_pc) if high_pc else "該当なし"),
                    "box_policy": "one_box_per_matching_row",
                }
            ],
            ["public_stats", "threshold", "multiple_rows"],
        ),
        case(
            "WB-TBL-005",
            1,
            "India は人口規模が大きい一方で一人当たりGDPが低いことが分かります。",
            "multi_column_same_row_evidence",
            1,
            2,
            [
                {
                    "role": "source",
                    "should_box": "Page 1のIndia行。Population million と GDP pc US$ の両方が分かる範囲。",
                    "box_policy": "same_row_multi_cell",
                }
            ],
            ["public_stats", "same_row_evidence", "implicit_comparison"],
        ),
        case(
            "WB-TBL-006",
            3,
            "2025年に未取得データがある国と指標を確認できます。",
            "availability_heatmap",
            1,
            max(1, len(missing_2025) * len(INDICATORS)),
            [
                {
                    "role": "source",
                    "should_box": "Page 3右側のAvailability heatmapで、miss 25 と表示されたセル。該当国: "
                    + (", ".join(c["name"] for c in missing_2025) if missing_2025 else "なし"),
                    "box_policy": "matching_heatmap_cells",
                }
            ],
            ["public_stats", "missing_data", "heatmap"],
        ),
        case(
            "WB-TBL-007",
            2,
            "2022年にインフレ率が5%を超えた国を示してください。",
            "threshold_multi_cell",
            max(1, len(high_infl_2022)),
            max(1, len(high_infl_2022)),
            [
                {
                    "role": "source",
                    "should_box": "Page 2の2022年グループ内Infl.列で5.0を超える各セル。該当国: "
                    + (", ".join(c["name"] for c in high_infl_2022) if high_infl_2022 else "なし"),
                    "box_policy": "one_box_per_matching_cell_or_row",
                }
            ],
            ["public_stats", "threshold", "year_group_header"],
        ),
        case(
            "WB-TBL-008",
            1,
            "GDPの値はUS$bn単位で表示されています。",
            "header_and_footnote_evidence",
            1,
            2,
            [
                {
                    "role": "context",
                    "should_box": "Page 1のヘッダー「GDP 2023 US$bn」または脚注の「GDP is shown in billions of current US dollars」。",
                    "box_policy": "header_or_footnote",
                }
            ],
            ["public_stats", "header", "unit_context"],
        ),
        case(
            "WB-TBL-009",
            3,
            "このPDFのデータ出典はWorld Bank WDIです。",
            "source_attribution",
            1,
            2,
            [
                {
                    "role": "context",
                    "should_box": "Page 3下部のSource attribution行、またはPage 1のSource脚注。",
                    "box_policy": "source_note",
                }
            ],
            ["public_stats", "source_note", "footer"],
        ),
        case(
            "WB-TBL-010",
            3,
            f"{SNAPSHOT_YEAR}年のGDP per capitaランキングの1位と2位を示してください。",
            "top_n_rows",
            2,
            2,
            [
                {"role": "source", "should_box": "Page 3左側ランキング表のRank 1行。", "box_policy": "rank_row"},
                {"role": "source", "should_box": "Page 3左側ランキング表のRank 2行。", "box_policy": "rank_row"},
            ],
            ["public_stats", "ranking", "multiple_rows"],
        ),
    ]
    return {
        "dataset": "public_stats_complex_tables",
        "version": "2026-05-31",
        "root": "data/input/business_capture_samples",
        "document": pdf_rel,
        "source": {
            "name": "World Bank Indicators API / World Development Indicators",
            "api_doc_url": API_DOC_URL,
            "terms_url": API_TERMS_URL,
        },
        "cases": cases,
    }


def write_cases_md(cases: dict[str, Any]) -> None:
    lines = [
        "# Public Stats Complex Table Evidence Test Cases",
        "",
        "World Bank Indicators API / World Development Indicators から取得した公開統計データを、複雑な表形式のPDFに整形したテストケースです。",
        "",
        f"- PDF: `{cases['document']}`",
        "- 元データ: `05_public_stats_tables/source_data/world_bank_wdi_raw.json`",
        "- CSV: `05_public_stats_tables/world_bank_wdi_selected_2019_2025.csv`",
        "",
        "| ID | Page | コメント | 評価観点 | 期待枠数 |",
        "|---|---:|---|---|---|",
    ]
    for c in cases["cases"]:
        lines.append(
            f"| {c['id']} | {c['page']} | {c['comment']} | {c['case_type']} | {c['expected_box_count']['min']}-{c['expected_box_count']['max']} |"
        )
    lines.extend(
        [
            "",
            "## Source",
            "",
            f"- API docs: {API_DOC_URL}",
            f"- Dataset terms: {API_TERMS_URL}",
        ]
    )
    (OUT_DIR / "public_stats_table_test_cases.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_manifest(raw: dict[str, Any], pdf_path: Path, cases: dict[str, Any]) -> None:
    page_files = sorted(str(p.relative_to(OUT_DIR)).replace("\\", "/") for p in PAGES_DIR.glob("*.png"))
    manifest = {
        "dataset": "public_stats_complex_tables",
        "created_by": "scripts/generate_public_stats_table_samples.py",
        "created_at_utc": datetime.now(timezone.utc).isoformat(),
        "source": {
            "name": "World Bank Indicators API / World Development Indicators",
            "api_doc_url": API_DOC_URL,
            "terms_url": API_TERMS_URL,
            "country_url": raw["country_url"],
            "indicator_urls": raw["indicator_urls"],
        },
        "outputs": {
            "pdf": str(pdf_path.relative_to(OUT_DIR)).replace("\\", "/"),
            "pages": page_files,
            "raw_json": "source_data/world_bank_wdi_raw.json",
            "csv": "world_bank_wdi_selected_2019_2025.csv",
            "test_cases_json": "public_stats_table_test_cases.json",
            "test_cases_md": "public_stats_table_test_cases.md",
        },
        "case_count": len(cases["cases"]),
        "notes": [
            "The PDF is generated locally from public World Bank API data and is image-based for vision/OCR testing.",
            "Tables intentionally include multi-level headers, grouped rows, dense numeric columns, derived values, threshold/ranking cues, and availability cells.",
        ],
    }
    (OUT_DIR / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    PAGES_DIR.mkdir(parents=True, exist_ok=True)
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    raw = fetch_world_bank_data()
    country_meta, values = normalize(raw)
    pages = [
        render_page_1(country_meta, values),
        render_page_2(country_meta, values),
        render_page_3(country_meta, values),
    ]
    pdf_path = save_pages_and_pdf(pages)
    cases = build_cases(country_meta, values)
    (OUT_DIR / "public_stats_table_test_cases.json").write_text(json.dumps(cases, ensure_ascii=False, indent=2), encoding="utf-8")
    write_cases_md(cases)
    write_manifest(raw, pdf_path, cases)
    readme = f"""# Public Stats Complex Tables

World Bank Indicators API / World Development Indicators から取得した公開統計データを、複雑な表形式のPDFとページ画像に変換したテストデータです。

## Outputs

- `wb_public_stats_complex_tables.pdf`: 3ページの複雑表PDF
- `pages/`: PDF各ページと同じ内容のPNG
- `source_data/world_bank_wdi_raw.json`: APIレスポンスのキャッシュ
- `world_bank_wdi_selected_2019_2025.csv`: 正規化CSV
- `public_stats_table_test_cases.json`: 根拠囲みテストケース
- `public_stats_table_test_cases.md`: 確認用一覧

## Source

- API docs: {API_DOC_URL}
- Dataset terms: {API_TERMS_URL}

再生成:

```powershell
python scripts/generate_public_stats_table_samples.py
```
"""
    (OUT_DIR / "README.md").write_text(readme, encoding="utf-8")
    print(f"Generated public stats complex table dataset under {OUT_DIR}")
    print(f"PDF: {pdf_path}")
    time.sleep(0.1)


if __name__ == "__main__":
    main()
