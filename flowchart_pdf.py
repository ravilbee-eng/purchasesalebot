import html as html_lib
import os
from datetime import datetime
from io import BytesIO
from pathlib import Path
import pandas as pd
import pymupdf

# --- FONT HELPERS ---

BASE_DIR = Path(__file__).resolve().parent
LOCAL_FONTS_DIR = str(BASE_DIR / "fonts")
WINDOWS_FONTS_DIR = r"C:\Windows\Fonts"
LINUX_FONTS_DIR = "/usr/share/fonts/truetype/custom"

FONT_SEARCH_DIRS = [
    d for d in (LOCAL_FONTS_DIR, LINUX_FONTS_DIR, WINDOWS_FONTS_DIR) if os.path.isdir(d)
]

def _find_font_file(candidates: list[str]) -> tuple[str | None, str | None]:
    """Returns (directory, exact_filename) using case-insensitive matching for Linux compatibility."""
    for folder in FONT_SEARCH_DIRS:
        try:
            existing = {f.lower(): f for f in os.listdir(folder)}
        except OSError:
            continue
        for candidate in candidates:
            if candidate.lower() in existing:
                return folder, existing[candidate.lower()]
    return None, None


_reg_dir, FONT_REGULAR_FILE = _find_font_file(["segoeui.ttf", "arial.ttf", "DejaVuSans.ttf"])
_bold_dir, FONT_BOLD_FILE = _find_font_file(["segoeuib.ttf", "arialbd.ttf", "DejaVuSans-Bold.ttf"])
_khmer_dir, FONT_KHMER_FILE = _find_font_file([
    "KhmerOSSiemreap.ttf",
    "KhmerOSsiemreap.ttf",
    "Khmer OS Siemreap.ttf",
    "KhmerOSbattambang.ttf",
    "KhmerUI.ttf",
])

# Build a PyMuPDF Archive pointing to the directory containing Khmer OS Siemreap (or primary fonts)
_primary_font_dir = _khmer_dir or _reg_dir or (FONT_SEARCH_DIRS[0] if FONT_SEARCH_DIRS else None)
FONT_ARCHIVE = pymupdf.Archive(_primary_font_dir) if _primary_font_dir else None

def _build_font_css() -> str:
    rules = []
    # If regular/bold fonts are in a different directory than _primary_font_dir, load them via file:// URI
    if FONT_REGULAR_FILE and _reg_dir:
        src = FONT_REGULAR_FILE if _reg_dir == _primary_font_dir else Path(_reg_dir, FONT_REGULAR_FILE).as_uri()
        rules.append(f'@font-face {{ font-family: "UIReg"; src: url("{src}"); }}')
    if FONT_BOLD_FILE and _bold_dir:
        src = FONT_BOLD_FILE if _bold_dir == _primary_font_dir else Path(_bold_dir, FONT_BOLD_FILE).as_uri()
        rules.append(f'@font-face {{ font-family: "UIBold"; src: url("{src}"); }}')
    if FONT_KHMER_FILE and _khmer_dir:
        src = FONT_KHMER_FILE if _khmer_dir == _primary_font_dir else Path(_khmer_dir, FONT_KHMER_FILE).as_uri()
        rules.append(f'@font-face {{ font-family: "KhmerOS"; src: url("{src}"); }}')
    return "\n".join(rules)

BASE_FONT_CSS = _build_font_css()


def _has_khmer(text: str) -> bool:
    return any("\u1780" <= ch <= "\u17ff" for ch in text)


def _fmt_amount(val: float) -> str:
    if abs(val - round(val)) < 0.005:
        return f"{val:,.0f}"
    return f"{val:,.2f}"


def _fmt_usd_short(khr_val: float) -> str:
    usd = khr_val / 4000.0
    sign = "-" if usd < 0 else ""
    u = abs(usd)
    if u >= 1_000_000_000:
        s = f"{u / 1_000_000_000:.1f}".rstrip("0").rstrip(".")
        return f"{sign}${s}B"
    if u >= 1_000_000:
        s = f"{u / 1_000_000:.1f}".rstrip("0").rstrip(".")
        return f"{sign}${s}M"
    if u >= 1_000:
        s = f"{u / 1_000:.1f}".rstrip("0").rstrip(".")
        return f"{sign}${s}K"
    return f"{sign}${u:,.0f}"


def _truncate(text: str, max_len: int) -> str:
    text = " ".join(text.split())
    if len(text) <= max_len:
        return text
    return text[: max_len - 1].rstrip() + "…"


def normalize_tin_9(tin: str) -> str:
    """
    Extracts the core 9-digit taxpayer ID from GDT TIN/BIN formats
    (e.g. 'L001-901234567' or 'K002-901234567' -> '901234567').
    """
    if not tin:
        return ""
    s = str(tin).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    digits = "".join(ch for ch in s if ch.isdigit())
    if len(digits) >= 9:
        return digits[-9:]
    return s.upper()


def build_fake_match_set(fake_list: list | None) -> set[str]:
    """Builds a normalized set of 9-digit TINs and uppercase names for buffer matching."""
    fake_set: set[str] = set()
    if not fake_list:
        return fake_set
    for entry in fake_list:
        t = normalize_tin_9(entry.get("tin", ""))
        n = str(entry.get("name", "")).strip().upper()
        if t:
            fake_set.add(t)
        if n:
            fake_set.add(n)
    return fake_set

# --- DATA AGGREGATION ---


def _aggregate_side(
    frames: list[pd.DataFrame],
    sheet_type: str,
    fake_set: set | None=None,
    top_n: int=5,
) -> dict:
    if not frames:
        return {
            "total_amount": 0.0,
            "total_vat": 0.0,
            "buffer_vat": 0.0,
            "tx_count": 0,
            "entity_count": 0,
            "top5": [],
            "top_n": top_n,
            "others_amount": 0.0,
            "others_count": 0,
            "others_share": 0.0,
            "others_inv": 0,
            "others_desc": "",
            "years": [],
            "by_year": {},
            "buf_by_year": {},
            "buffers": [],
            "buffers_total_count": 0,
            "buffers_amount": 0.0,
            "buffers_share": 0.0,
            "buffers_others_count": 0,
            "buffers_others_amount": 0.0,
            "buffers_others_share": 0.0,
            "buffers_others_inv": 0,
            "buffers_others_desc": "",
        }

    df = pd.concat(frames, ignore_index=True)
    dates = pd.to_datetime(df.iloc[:, 1], dayfirst=True, format="mixed", errors="coerce")
    years = sorted(dates.dropna().dt.year.astype(int).unique().tolist())

    if sheet_type == "PURCHASE":
        tin_col, name_col, desc_col = 4, 5, 15
        amt_series = (
            pd.to_numeric(df.iloc[:, 7], errors="coerce").fillna(0.0)
            +pd.to_numeric(df.iloc[:, 8], errors="coerce").fillna(0.0)
        )
        vat_local = pd.to_numeric(df.iloc[:, 10], errors="coerce").fillna(0.0) if df.shape[1] > 10 else 0.0
        vat_import = pd.to_numeric(df.iloc[:, 11], errors="coerce").fillna(0.0) if df.shape[1] > 11 else 0.0
        vat_series = vat_local + vat_import
    else:
        tin_col, name_col, desc_col = 5, 6, 21
        amt_series = (
            pd.to_numeric(df.iloc[:, 8], errors="coerce").fillna(0.0)
            + (pd.to_numeric(df.iloc[:, 9], errors="coerce").fillna(0.0) if df.shape[1] > 9 else 0.0)
        )
        vat_series = pd.to_numeric(df.iloc[:, 11], errors="coerce").fillna(0.0) if df.shape[1] > 11 else 0.0

    desc_series = (
        df.iloc[:, desc_col].fillna("").astype(str).str.strip()
        if df.shape[1] > desc_col
        else pd.Series([""] * len(df), index=df.index)
    )

    temp = pd.DataFrame({
        "name": df.iloc[:, name_col].fillna("").astype(str).str.strip(),
        "tin": df.iloc[:, tin_col].fillna("").astype(str).str.strip(),
        "amt": amt_series,
        "vat": vat_series,
        "year": dates.dt.year,
        "desc": desc_series,
    })
    temp = temp[(temp["name"] != "") | (temp["tin"] != "")].copy()

    if temp.empty:
        return {
            "total_amount": 0.0,
            "total_vat": 0.0,
            "buffer_vat": 0.0,
            "tx_count": len(df),
            "entity_count": 0,
            "top5": [],
            "top_n": top_n,
            "others_amount": 0.0,
            "others_count": 0,
            "others_share": 0.0,
            "others_inv": 0,
            "others_desc": "",
            "years": years,
            "by_year": {},
            "buf_by_year": {},
            "buffers": [],
            "buffers_total_count": 0,
            "buffers_amount": 0.0,
            "buffers_share": 0.0,
            "buffers_others_count": 0,
            "buffers_others_amount": 0.0,
            "buffers_others_share": 0.0,
            "buffers_others_inv": 0,
            "buffers_others_desc": "",
        }

    year_grouped = temp.dropna(subset=["year"]).groupby("year")["amt"].sum()
    by_year = {int(yr): float(val) for yr, val in year_grouped.items()}

    # Use TIN as fallback key if name is blank
    temp["key"] = temp.apply(
        lambda r: r["name"] if r["name"] else f"TIN: {r['tin']}", axis=1
    )

    def _first_non_empty(series: pd.Series) -> str:
        for val in series:
            if val:
                return val
        return ""

    grouped = (
        temp.groupby("key", as_index=False)
        .agg(amt=("amt", "sum"), tin=("tin", _first_non_empty), inv_count=("amt", "count"))
        .sort_values(by=["amt", "key"], ascending=[False, True])
        .reset_index(drop=True)
    )

    valid_desc = temp[~temp["desc"].str.lower().isin(["", "nan", "none", "-"])]
    desc_map: dict[str, str] = {}
    if not valid_desc.empty:
        desc_agg = (
            valid_desc.groupby(["key", "desc"], as_index=False)["amt"]
            .sum()
            .sort_values(by=["key", "amt"], ascending=[True, False])
        )
        desc_map = (
            desc_agg.groupby("key")["desc"]
            .apply(lambda s: ", ".join(s.head(2).tolist()))
            .to_dict()
        )

    def _top_desc_for_keys(keys: set[str]) -> str:
        if valid_desc.empty or not keys:
            return ""
        sub = valid_desc[valid_desc["key"].isin(keys)]
        if sub.empty:
            return ""
        top_d = sub.groupby("desc")["amt"].sum().sort_values(ascending=False).head(2).index.tolist()
        return ", ".join(top_d)

    total_amount = float(grouped["amt"].sum())
    # entity_count = len(grouped)
    denom = total_amount if total_amount > 0 else 1.0

    # --- Separate buffer (fake) entities if fake_set provided ---
    buffers = []
    buffers_total_count = 0
    buffers_total_inv = 0
    buffers_amount = 0.0
    buffers_share = 0.0
    buffers_others_count = 0
    buffers_others_amount = 0.0
    buffers_others_share = 0.0
    buffers_others_inv = 0
    buffers_others_desc = ""
    buf_by_year: dict[int, float] = {}
    total_vat = float(temp["vat"].sum())
    buffer_vat = 0.0

    if fake_set:

        def _is_buffer(row) -> bool:
            tin_norm = normalize_tin_9(row["tin"])
            name_norm = row["key"].strip().upper()
            return (tin_norm != "" and tin_norm in fake_set) or (name_norm != "" and name_norm in fake_set)

        is_buf = grouped.apply(_is_buffer, axis=1)
        buf_df = grouped[is_buf].reset_index(drop=True)
        grouped = grouped[~is_buf].reset_index(drop=True)

        if not buf_df.empty:
            buf_keys = set(buf_df["key"])
            buf_temp = temp[temp["key"].isin(buf_keys)]
            buf_yr_grouped = buf_temp.dropna(subset=["year"]).groupby("year")["amt"].sum()
            buf_by_year = {int(yr): float(val) for yr, val in buf_yr_grouped.items()}
            buffer_vat = float(buf_temp["vat"].sum())

        buffers_total_count = len(buf_df)
        buffers_total_inv = int(buf_df["inv_count"].sum()) if buffers_total_count > 0 else 0
        buffers_amount = float(buf_df["amt"].sum()) if buffers_total_count > 0 else 0.0
        buffers_share = (buffers_amount / denom) * 100.0 if total_amount > 0 else 0.0

        for b_idx, row in buf_df.head(top_n).iterrows():
            amt = float(row["amt"])
            buffers.append({
                "rank": b_idx + 1,
                "name": row["key"],
                "tin": row["tin"],
                "amount": amt,
                "share": (amt / denom) * 100.0 if total_amount > 0 else 0.0,
                "inv_count": int(row["inv_count"]),
                "desc": desc_map.get(row["key"], ""),
            })

        buf_others_df = buf_df.iloc[top_n:]
        buffers_others_count = len(buf_others_df)
        buffers_others_amount = float(buf_others_df["amt"].sum()) if buffers_others_count > 0 else 0.0
        buffers_others_share = (buffers_others_amount / denom) * 100.0 if total_amount > 0 else 0.0
        buffers_others_inv = int(buf_others_df["inv_count"].sum()) if buffers_others_count > 0 else 0
        buffers_others_desc = _top_desc_for_keys(set(buf_others_df["key"])) if buffers_others_count > 0 else ""

    # Recalculate top_n/others from non-buffer group
    entity_count = len(grouped)

    top5 = []
    for idx, row in grouped.head(top_n).iterrows():
        amt = float(row["amt"])
        top5.append({
            "rank": idx + 1,
            "name": row["key"],
            "tin": row["tin"],
            "amount": amt,
            "share": (amt / denom) * 100.0 if total_amount > 0 else 0.0,
            "inv_count": int(row["inv_count"]),
            "desc": desc_map.get(row["key"], ""),
        })

    others_df = grouped.iloc[top_n:]
    others_count = len(others_df)
    others_amount = float(others_df["amt"].sum()) if others_count > 0 else 0.0
    others_share = (others_amount / denom) * 100.0 if total_amount > 0 else 0.0
    others_inv = int(others_df["inv_count"].sum()) if others_count > 0 else 0
    others_desc = _top_desc_for_keys(set(others_df["key"])) if others_count > 0 else ""

    return {
        "total_amount": total_amount,
        "total_vat": total_vat,
        "buffer_vat": buffer_vat,
        "tx_count": len(temp),
        "entity_count": entity_count,
        "top5": top5,
        "top_n": top_n,
        "others_amount": others_amount,
        "others_count": others_count,
        "others_share": others_share,
        "others_inv": others_inv,
        "others_desc": others_desc,
        "years": years,
        "by_year": by_year,
        "buf_by_year": buf_by_year,
        "buffers": buffers,
        "buffers_total_count": buffers_total_count,
        "buffers_total_inv": buffers_total_inv,
        "buffers_amount": buffers_amount,
        "buffers_share": buffers_share,
        "buffers_others_count": buffers_others_count,
        "buffers_others_amount": buffers_others_amount,
        "buffers_others_share": buffers_others_share,
        "buffers_others_inv": buffers_others_inv,
        "buffers_others_desc": buffers_others_desc,
    }


def _extract_company_name(raw_title: str) -> str:
    if not raw_title or not isinstance(raw_title, str):
        return "Company Purchase & Sale"
    text = " ".join(raw_title.split())
    marker = "របស់"
    idx = text.find(marker)
    if idx != -1:
        after = text[idx + len(marker):].strip(" :-–—\t")
        if after:
            return after
    return text


def _extract_company_tin(sheet_names: list[str]) -> str:
    """Extracts company TIN from sheet names formatted as <TIN>_PURCHASE or <TIN>_SALE."""
    for sh_name in sheet_names:
        s = str(sh_name).strip()
        upper = s.upper()
        for suffix in ("_PURCHASE", "_SALE"):
            if upper.endswith(suffix):
                tin_part = s[: -len(suffix)].strip(" _")
                if tin_part:
                    return tin_part
    return ""


def extract_purchase_sale_summary(
    merged_sheets: dict,
    fake_list: list | None=None,
    sup_top_n: int=5,
) -> dict:
    """
    Aggregates Purchase and Sale frames from merged_sheets into a summary
    with Top N Suppliers (default 5, or 3/5/7 when buffers exist) and Top 5 Customers ranked by amount.
    If fake_list is provided (list of {tin, name} dicts), buffer suppliers are separated.
    """
    pur_frames = []
    sale_frames = []
    titles = []

    for sh_name, content in merged_sheets.items():
        if content.get("title"):
            titles.append(content["title"])
        upper_name = sh_name.upper()
        if upper_name.endswith("PURCHASE"):
            pur_frames.extend(content["frames"])
        elif upper_name.endswith("SALE"):
            sale_frames.extend(content["frames"])

    # Build normalised fake_set from 9-digit TINs + uppercase names
    fake_set: set | None = build_fake_match_set(fake_list) or None

    purchase = _aggregate_side(pur_frames, "PURCHASE", fake_set=fake_set, top_n=sup_top_n)
    cus_top_n = 7 if fake_set else 5
    sale = _aggregate_side(sale_frames, "SALE", top_n=cus_top_n)  # Top 7 customers when Buffer List is active
    all_years = sorted(set(purchase["years"]) | set(sale["years"]))

    yearly_breakdown = [
        {
            "year": yr,
            "purchase": purchase["by_year"].get(yr, 0.0),
            "buffer": purchase.get("buf_by_year", {}).get(yr, 0.0),
            "sale": sale["by_year"].get(yr, 0.0),
        }
        for yr in all_years
    ]

    company_title = _extract_company_name(titles[0]) if titles else "Company Purchase & Sale"
    company_tin = _extract_company_tin(list(merged_sheets.keys()))
    net_amount = sale["total_amount"] - purchase["total_amount"]

    return {
        "company_title": company_title,
        "company_tin": company_tin,
        "years": all_years,
        "yearly_breakdown": yearly_breakdown,
        "purchase": purchase,
        "sale": sale,
        "net_amount": net_amount,
    }

# --- PDF DRAWING HELPERS ---


def _rgb(hex_color: str) -> tuple[float, float, float]:
    h = hex_color.lstrip("#")
    return tuple(int(h[i: i + 2], 16) / 255.0 for i in (0, 2, 4))


class _FontRegistry:

    def __init__(self, page: pymupdf.Page):
        self.page = page
        self.reg_name = "UIReg" if FONT_REGULAR_FILE else "sans-serif"
        self.bold_name = "UIBold" if FONT_BOLD_FILE else self.reg_name
        self.khmer_name = "KhmerOS" if FONT_KHMER_FILE else self.reg_name

    def pick(self, text: str, bold: bool=False) -> str:
        if _has_khmer(text):
            return self.khmer_name
        return self.bold_name if bold else self.reg_name


def _draw_text(
    page: pymupdf.Page,
    rect: pymupdf.Rect,
    text: str,
    fontsize: float,
    fontfamily: str,
    color_hex: str,
    align: str="left",
    bold: bool=False,
):
    """Renders text using PyMuPDF Story/htmlbox so Khmer OpenType shaping is 100% accurate."""
    escaped = html_lib.escape(text)
    weight = "bold" if bold else "normal"
    # Use KhmerOS as fallback so mixed English + Khmer strings shape cleanly
    family_stack = f"'{fontfamily}', 'KhmerOS', sans-serif"
    html = (
        f"<style>{BASE_FONT_CSS}</style>"
        f'<div style="margin:0;padding:0;font-family:{family_stack};'
        f'font-size:{fontsize}pt;font-weight:{weight};color:{color_hex};'
        f'text-align:{align};line-height:1.25;">{escaped}</div>'
    )
    page.insert_htmlbox(rect, html, archive=FONT_ARCHIVE)


def _draw_arrowhead(
    page: pymupdf.Page,
    x: float,
    y: float,
    color: tuple[float, float, float],
    width: float,
):
    arrow_len = 6.5
    arrow_half_h = max(3.2, width * 1.4)
    tip = pymupdf.Point(x, y)
    top = pymupdf.Point(x - arrow_len, y - arrow_half_h)
    bot = pymupdf.Point(x - arrow_len, y + arrow_half_h)
    page.draw_polyline([top, tip, bot, top], color=color, fill=color, width=0.5)


def _draw_flow_arrow(
    page: pymupdf.Page,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color: tuple[float, float, float],
    width: float,
    turn_ratio: float=0.5,
):
    """Draws a clean orthogonal stepped arrow with slightly rounded corners."""
    end_x = x2 - 5.0
    dy = y2 - y1

    if abs(dy) < 2.0:
        page.draw_line(pymupdf.Point(x1, y1), pymupdf.Point(end_x, y2), color=color, width=width)
    else:
        mid_x = x1 + (end_x - x1) * turn_ratio
        sgn = 1.0 if dy > 0 else -1.0
        r = min(8.0, abs(dy) / 2.0, abs(mid_x - x1) * 0.45, abs(end_x - mid_x) * 0.45)

        page.draw_line(pymupdf.Point(x1, y1), pymupdf.Point(mid_x - r, y1), color=color, width=width)
        page.draw_bezier(
            pymupdf.Point(mid_x - r, y1),
            pymupdf.Point(mid_x, y1),
            pymupdf.Point(mid_x, y1),
            pymupdf.Point(mid_x, y1 + sgn * r),
            color=color,
            width=width,
        )
        page.draw_line(
            pymupdf.Point(mid_x, y1 + sgn * r),
            pymupdf.Point(mid_x, y2 - sgn * r),
            color=color,
            width=width,
        )
        page.draw_bezier(
            pymupdf.Point(mid_x, y2 - sgn * r),
            pymupdf.Point(mid_x, y2),
            pymupdf.Point(mid_x, y2),
            pymupdf.Point(mid_x + r, y2),
            color=color,
            width=width,
        )
        page.draw_line(pymupdf.Point(mid_x + r, y2), pymupdf.Point(end_x, y2), color=color, width=width)

    _draw_arrowhead(page, x2, y2, color, width)


def _draw_converging_bus(
    page: pymupdf.Page,
    src_x: float,
    src_ys: list[float],
    dst_x: float,
    dst_y: float,
    color: tuple[float, float, float],
    width: float=1.6,
    bus_ratio: float=0.5,
):
    """Draws multiple left branches merging into one vertical bus and a single arrow into hub."""
    if not src_ys:
        return
    if len(src_ys) == 1:
        _draw_flow_arrow(page, src_x, src_ys[0], dst_x, dst_y, color, width, turn_ratio=bus_ratio)
        return

    bus_x = src_x + (dst_x - src_x) * bus_ratio
    y_min = min(min(src_ys), dst_y)
    y_max = max(max(src_ys), dst_y)
    r = min(8.0, abs(bus_x - src_x) * 0.45, abs(dst_x - bus_x) * 0.45, (y_max - y_min) / 2.0)

    # Vertical collector spine
    if y_max - y_min > 2 * r:
        page.draw_line(
            pymupdf.Point(bus_x, y_min + r),
            pymupdf.Point(bus_x, y_max - r),
            color=color,
            width=width,
        )

    for sy in src_ys:
        if abs(sy - y_min) < 0.5:
            page.draw_line(pymupdf.Point(src_x, sy), pymupdf.Point(bus_x - r, sy), color=color, width=width)
            page.draw_bezier(
                pymupdf.Point(bus_x - r, sy),
                pymupdf.Point(bus_x, sy),
                pymupdf.Point(bus_x, sy),
                pymupdf.Point(bus_x, sy + r),
                color=color,
                width=width,
            )
        elif abs(sy - y_max) < 0.5:
            page.draw_line(pymupdf.Point(src_x, sy), pymupdf.Point(bus_x - r, sy), color=color, width=width)
            page.draw_bezier(
                pymupdf.Point(bus_x - r, sy),
                pymupdf.Point(bus_x, sy),
                pymupdf.Point(bus_x, sy),
                pymupdf.Point(bus_x, sy - r),
                color=color,
                width=width,
            )
        else:
            page.draw_line(pymupdf.Point(src_x, sy), pymupdf.Point(bus_x, sy), color=color, width=width)

    # Single merged arrow into Company Hub (with rounded corner if dst_y is at spine extreme)
    if abs(dst_y - y_min) < 0.5 and y_max - y_min > 2 * r:
        page.draw_bezier(
            pymupdf.Point(bus_x, dst_y + r),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x + r, dst_y),
            color=color,
            width=width + 0.3,
        )
        page.draw_line(pymupdf.Point(bus_x + r, dst_y), pymupdf.Point(dst_x - 5.0, dst_y), color=color, width=width + 0.3)
    elif abs(dst_y - y_max) < 0.5 and y_max - y_min > 2 * r:
        page.draw_bezier(
            pymupdf.Point(bus_x, dst_y - r),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x + r, dst_y),
            color=color,
            width=width + 0.3,
        )
        page.draw_line(pymupdf.Point(bus_x + r, dst_y), pymupdf.Point(dst_x - 5.0, dst_y), color=color, width=width + 0.3)
    else:
        page.draw_line(pymupdf.Point(bus_x, dst_y), pymupdf.Point(dst_x - 5.0, dst_y), color=color, width=width + 0.3)
    _draw_arrowhead(page, dst_x, dst_y, color, width + 0.3)


def _draw_diverging_bus(
    page: pymupdf.Page,
    src_x: float,
    src_y: float,
    dst_x: float,
    dst_ys: list[float],
    color: tuple[float, float, float],
    width: float=1.6,
):
    """Draws a single trunk from hub into one vertical bus branching out to arrows for each customer."""
    if not dst_ys:
        return
    if len(dst_ys) == 1:
        _draw_flow_arrow(page, src_x, src_y, dst_x, dst_ys[0], color, width, turn_ratio=0.5)
        return

    bus_x = (src_x + dst_x) / 2.0
    y_min = min(min(dst_ys), src_y)
    y_max = max(max(dst_ys), src_y)
    r = min(8.0, abs(dst_x - bus_x) * 0.45, (y_max - y_min) / 2.0)

    # Single trunk out of Company Hub
    page.draw_line(pymupdf.Point(src_x, src_y), pymupdf.Point(bus_x, src_y), color=color, width=width + 0.3)

    # Vertical distributor spine
    if y_max - y_min > 2 * r:
        page.draw_line(
            pymupdf.Point(bus_x, y_min + r),
            pymupdf.Point(bus_x, y_max - r),
            color=color,
            width=width,
        )

    for dy in dst_ys:
        if abs(dy - y_min) < 0.5:
            page.draw_bezier(
                pymupdf.Point(bus_x, dy + r),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x + r, dy),
                color=color,
                width=width,
            )
            page.draw_line(pymupdf.Point(bus_x + r, dy), pymupdf.Point(dst_x - 5.0, dy), color=color, width=width)
        elif abs(dy - y_max) < 0.5:
            page.draw_bezier(
                pymupdf.Point(bus_x, dy - r),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x + r, dy),
                color=color,
                width=width,
            )
            page.draw_line(pymupdf.Point(bus_x + r, dy), pymupdf.Point(dst_x - 5.0, dy), color=color, width=width)
        else:
            page.draw_line(pymupdf.Point(bus_x, dy), pymupdf.Point(dst_x - 5.0, dy), color=color, width=width)

        _draw_arrowhead(page, dst_x, dy, color, width)


def _draw_entity_card(
    page: pymupdf.Page,
    fonts: _FontRegistry,
    rect: pymupdf.Rect,
    item: dict,
    accent_hex: str,
    soft_bg_hex: str,
    border_hex: str,
):
    accent = _rgb(accent_hex)
    soft_bg = _rgb(soft_bg_hex)
    border = _rgb(border_hex)
    white = _rgb("#FFFFFF")
    bar_track = _rgb("#E2E8F0")

    # Card background & border
    page.draw_rect(rect, color=border, fill=white, width=0.9, radius=0.08)

    is_compact = rect.height <= 52

    # Left rank badge strip
    badge_rect = (
        pymupdf.Rect(rect.x0 + 7, rect.y0 + 4, rect.x0 + 29, rect.y0 + 18)
        if is_compact
        else pymupdf.Rect(rect.x0 + 7, rect.y0 + 5, rect.x0 + 30, rect.y0 + 21)
    )
    page.draw_rect(badge_rect, color=accent, fill=soft_bg, width=0.8, radius=0.25)
    badge_dy = 0.5 if is_compact else 1
    rank_val = item["rank"]
    rank_label = f"#{rank_val}" if isinstance(rank_val, int) else str(rank_val)
    _draw_text(
        page,
        pymupdf.Rect(badge_rect.x0, badge_rect.y0 + badge_dy, badge_rect.x1, badge_rect.y1 + badge_dy),
        rank_label,
        fontsize=7.2 if is_compact else 7.8,
        fontfamily=fonts.bold_name,
        color_hex=accent_hex,
        align="center",
        bold=True,
    )

    # Entity Name (full width to right card border, HarfBuzz-shaped for Khmer + English)
    name_str = _truncate(item["name"], 48)
    name_rect = (
        pymupdf.Rect(rect.x0 + 34, rect.y0 + 3, rect.x1 - 6, rect.y0 + 19)
        if is_compact
        else pymupdf.Rect(rect.x0 + 35, rect.y0 + 4, rect.x1 - 6, rect.y0 + 22)
    )
    _draw_text(
        page,
        name_rect,
        name_str,
        fontsize=7.4 if is_compact else 7.7,
        fontfamily=fonts.pick(name_str, bold=True),
        color_hex=accent_hex,
        align="left",
        bold=not _has_khmer(name_str),
    )

    # TIN/BIN • Inv count on left + Amount (KHR & short USD) on right (tightened closer to Name)
    inv_cnt = item.get("inv_count")
    if item.get("sub_label"):
        sub_str = item["sub_label"]
    else:
        tin_part = f"TIN: {item['tin']}" if item["tin"] else "TIN: —"
        sub_str = f"{tin_part} • {inv_cnt:,} Inv" if inv_cnt else tin_part

    tin_rect = (
        pymupdf.Rect(rect.x0 + 34, rect.y0 + 16, rect.x0 + 142, rect.y0 + 27)
        if is_compact
        else pymupdf.Rect(rect.x0 + 35, rect.y0 + 19, rect.x0 + 142, rect.y0 + 32)
    )
    _draw_text(
        page,
        tin_rect,
        _truncate(sub_str, 34),
        fontsize=6.1 if is_compact else 6.4,
        fontfamily=fonts.reg_name,
        color_hex="#64748B",
        align="left",
    )

    amt_str = f"{_fmt_amount(item['amount'])}  ({_fmt_usd_short(item['amount'])})"
    amt_rect = (
        pymupdf.Rect(rect.x0 + 132, rect.y0 + 16, rect.x1 - 7, rect.y0 + 27)
        if is_compact
        else pymupdf.Rect(rect.x0 + 132, rect.y0 + 19, rect.x1 - 7, rect.y0 + 32)
    )
    _draw_text(
        page,
        amt_rect,
        amt_str,
        fontsize=6.8 if is_compact else 7.1,
        fontfamily=fonts.bold_name,
        color_hex=accent_hex,
        align="right",
        bold=True,
    )

    # Item / Service Description (left-aligned with TIN above)
    raw_desc = (item.get("desc") or "").strip()
    desc_text = _truncate(raw_desc, 58) if raw_desc else "—"
    desc_rect = (
        pymupdf.Rect(rect.x0 + 34, rect.y0 + 27, rect.x1 - 8, rect.y0 + 40)
        if is_compact
        else pymupdf.Rect(rect.x0 + 35, rect.y0 + 31, rect.x1 - 8, rect.y0 + 45)
    )
    _draw_text(
        page,
        desc_rect,
        desc_text,
        fontsize=6.1 if is_compact else 6.4,
        fontfamily=fonts.pick(desc_text),
        color_hex="#475569" if raw_desc else "#94A3B8",
        align="left",
    )

    # Progress bar moved up close to Description + Percentage right after the bar
    bar_x0 = rect.x0 + 8
    bar_x1 = rect.x1 - 40
    bar_y0 = rect.y0 + (40 if is_compact else 46)
    bar_y1 = rect.y0 + (43 if is_compact else 50)
    page.draw_rect(
        pymupdf.Rect(bar_x0, bar_y0, bar_x1, bar_y1),
        color=None,
        fill=bar_track,
        radius=0.4,
    )
    fill_ratio = max(0.02, min(1.0, item["share"] / 100.0))
    fill_x1 = bar_x0 + (bar_x1 - bar_x0) * fill_ratio
    page.draw_rect(
        pymupdf.Rect(bar_x0, bar_y0, fill_x1, bar_y1),
        color=None,
        fill=accent,
        radius=0.4,
    )
    _draw_text(
        page,
        pymupdf.Rect(rect.x1 - 39, bar_y0 - 4, rect.x1 - 7, bar_y1 + 4),
        f"{item['share']:.1f}%",
        fontsize=6.4 if is_compact else 6.7,
        fontfamily=fonts.bold_name,
        color_hex=accent_hex,
        align="right",
        bold=True,
    )


def generate_flowchart_pdf(summary: dict) -> BytesIO:
    """
    Renders a single-page Landscape vector PDF flowchart of the company's
    Purchase -> Company -> Sale summary with Top 5 Suppliers and Top 5 Customers.
    Page height expands dynamically so all buffer enterprises and yearly rows fit cleanly.
    """
    pur = summary["purchase"]
    sal = summary["sale"]

    start_y = 120
    buffers = pur.get("buffers", [])
    has_buffers = len(buffers) > 0
    sup_top_n = pur.get("top_n", 5)
    cus_top_n = sal.get("top_n", 5)

    # Compact cards (48pt) when buffers/Top 7 active so Left & Right align cleanly; 56pt default
    sup_card_h = 48 if has_buffers else 56
    sup_card_gap = 5 if has_buffers else 9
    sup_others_h = sup_card_h
    buf_gap = 5

    cus_card_h = 48 if (has_buffers or cus_top_n > 5) else 56
    cus_card_gap = 6 if (has_buffers or cus_top_n > 5) else 9
    cus_others_h = cus_card_h

    # Pre-calculate column bottom Y so page height fits all data cleanly
    if pur["top5"]:
        left_bottom = start_y + len(pur["top5"]) * (sup_card_h + sup_card_gap)
        if pur["others_count"] > 0:
            left_bottom += sup_others_h + 8
    else:
        left_bottom = 300 if not has_buffers else start_y

    if has_buffers:
        left_bottom += 30 + len(buffers) * (sup_card_h + buf_gap) + 24 + 8
        if pur.get("buffers_others_count", 0) > 0:
            left_bottom += sup_card_h + buf_gap

    if sal["top5"]:
        right_bottom = start_y + len(sal["top5"]) * (cus_card_h + cus_card_gap)
        if sal["others_count"] > 0:
            right_bottom += cus_others_h + 8
    else:
        right_bottom = 300

    yearly_rows = summary.get("yearly_breakdown", [])
    display_years = yearly_rows[-10:] if len(yearly_rows) > 10 else yearly_rows
    tbl_h = (28 + len(display_years) * 14) if display_years else 0
    vat_h = 68 if has_buffers else 54
    tbl_y0 = 390
    vat_y0 = (tbl_y0 + tbl_h + 8) if display_years else 390
    hub_bottom = vat_y0 + vat_h + 10

    content_bottom = max(left_bottom, right_bottom, hub_bottom)
    page_h = max(595, content_bottom + 48)

    doc = pymupdf.open()
    page = doc.new_page(width=842, height=page_h)  # A4 Landscape width, dynamic height
    fonts = _FontRegistry(page)

    # Palette
    bg_page = _rgb("#F8FAFC")
    navy = _rgb("#0F172A")
    slate_dark = _rgb("#1E293B")
    white = _rgb("#FFFFFF")
    blue_hex, blue_soft, blue_border = "#1D4ED8", "#EFF6FF", "#BFDBFE"
    green_hex, green_soft, green_border = "#047857", "#ECFDF5", "#A7F3D0"
    blue_rgb = _rgb(blue_hex)
    green_rgb = _rgb(green_hex)

    # Full page background
    page.draw_rect(page.rect, color=None, fill=bg_page)

    # --- HEADER BANNER ---
    header_rect = pymupdf.Rect(0, 0, 842, 66)
    page.draw_rect(header_rect, color=None, fill=navy)

    _draw_text(
        page,
        pymupdf.Rect(28, 12, 560, 40),
        "PURCHASE & SALE FLOWCHART SUMMARY",
        fontsize=14.5,
        fontfamily=fonts.bold_name,
        color_hex="#FFFFFF",
        align="left",
        bold=True,
    )

    years_str = ", ".join(str(y) for y in summary["years"]) if summary["years"] else "All Periods"
    subtitle = f"{_truncate(summary['company_title'], 100)}   •   Period: {years_str}"
    _draw_text(
        page,
        pymupdf.Rect(28, 37, 620, 60),
        subtitle,
        fontsize=8.8,
        fontfamily=fonts.pick(subtitle),
        color_hex="#CBD5E1",
        align="left",
    )

    sup_label_n = len(pur["top5"]) if pur["top5"] else sup_top_n
    buf_label_n = len(buffers)
    cus_label_n = len(sal["top5"]) if sal["top5"] else cus_top_n

    gen_date = datetime.now().strftime("%Y-%m-%d %H:%M")
    if has_buffers:
        if sup_label_n == buf_label_n:
            top_badge = f"TOP {sup_label_n} SUPPLIERS/BUFFERS | TOP {cus_label_n} CUSTOMERS"
        else:
            top_badge = f"TOP {sup_label_n} SUPPLIERS / {buf_label_n} BUFFERS | TOP {cus_label_n} CUSTOMERS"
        top_badge_size = 7.9
    elif sup_label_n != 5 or cus_label_n != 5:
        top_badge = f"TOP {sup_label_n} SUPPLIERS | TOP {cus_label_n} CUSTOMERS"
        top_badge_size = 8.4
    else:
        top_badge = "TOP 5 RANKING"
        top_badge_size = 9.2
    _draw_text(
        page,
        pymupdf.Rect(560, 15, 814, 35),
        top_badge,
        fontsize=top_badge_size,
        fontfamily=fonts.bold_name,
        color_hex="#38BDF8",
        align="right",
        bold=True,
    )
    _draw_text(
        page,
        pymupdf.Rect(620, 36, 814, 56),
        f"Generated: {gen_date}",
        fontsize=7.8,
        fontfamily=fonts.reg_name,
        color_hex="#94A3B8",
        align="right",
    )

    # --- COLUMN HEADERS ---
    left_x0, left_x1 = 24, 266
    mid_x0, mid_x1 = 316, 526
    right_x0, right_x1 = 576, 818

    # Left column header
    page.draw_rect(
        pymupdf.Rect(left_x0, 82, left_x1, 106),
        color=_rgb(blue_border),
        fill=_rgb(blue_soft),
        width=0.9,
        radius=0.15,
    )
    _draw_text(
        page,
        pymupdf.Rect(left_x0 + 8, 87, left_x1 - 8, 106),
        f"TOP {sup_label_n} SUPPLIERS (PURCHASE)",
        fontsize=8.8,
        fontfamily=fonts.bold_name,
        color_hex=blue_hex,
        align="center",
        bold=True,
    )

    # Center column header
    page.draw_rect(
        pymupdf.Rect(mid_x0, 82, mid_x1, 106),
        color=slate_dark,
        fill=slate_dark,
        width=0.9,
        radius=0.15,
    )
    _draw_text(
        page,
        pymupdf.Rect(mid_x0 + 8, 87, mid_x1 - 8, 106),
        "COMPANY SUMMARY",
        fontsize=8.8,
        fontfamily=fonts.bold_name,
        color_hex="#FFFFFF",
        align="center",
        bold=True,
    )

    # Right column header
    page.draw_rect(
        pymupdf.Rect(right_x0, 82, right_x1, 106),
        color=_rgb(green_border),
        fill=_rgb(green_soft),
        width=0.9,
        radius=0.15,
    )
    _draw_text(
        page,
        pymupdf.Rect(right_x0 + 8, 87, right_x1 - 8, 106),
        f"TOP {cus_label_n} CUSTOMERS (SALE)",
        fontsize=8.8,
        fontfamily=fonts.bold_name,
        color_hex=green_hex,
        align="center",
        bold=True,
    )

    # --- CENTER COMPANY HUB ---
    hub_rect = pymupdf.Rect(mid_x0, 120, mid_x1, hub_bottom)
    page.draw_rect(hub_rect, color=_rgb("#CBD5E1"), fill=white, width=1.2, radius=0.05)

    # Hub top banner (taller to fit full company name)
    hub_banner = pymupdf.Rect(mid_x0, 120, mid_x1, 178)
    page.draw_rect(hub_banner, color=None, fill=slate_dark, radius=0.05)
    # Square off bottom corners of banner
    page.draw_rect(pymupdf.Rect(mid_x0, 164, mid_x1, 178), color=None, fill=slate_dark)

    comp_label = summary["company_title"]  # full name, no truncation
    comp_tin = summary.get("company_tin", "")
    if comp_tin:
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, 123, mid_x1 - 8, 150),
            comp_label,
            fontsize=8.6,
            fontfamily=fonts.pick(comp_label, bold=True),
            color_hex="#FFFFFF",
            align="center",
            bold=not _has_khmer(comp_label),
        )
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, 149, mid_x1 - 8, 163),
            f"TIN: {comp_tin}",
            fontsize=7.6,
            fontfamily=fonts.bold_name,
            color_hex="#38BDF8",
            align="center",
            bold=True,
        )
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, 163, mid_x1 - 8, 176),
            f"Period: {years_str}",
            fontsize=7.4,
            fontfamily=fonts.reg_name,
            color_hex="#94A3B8",
            align="center",
        )
    else:
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, 125, mid_x1 - 8, 162),
            comp_label,
            fontsize=9,
            fontfamily=fonts.pick(comp_label, bold=True),
            color_hex="#FFFFFF",
            align="center",
            bold=not _has_khmer(comp_label),
        )
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, 162, mid_x1 - 8, 177),
            f"Period: {years_str}",
            fontsize=8,
            fontfamily=fonts.reg_name,
            color_hex="#94A3B8",
            align="center",
        )

    # Metric 1 (TOP): Total Sale (Outflow) — center Y = 216.0
    sal_box = pymupdf.Rect(mid_x0 + 12, 186, mid_x1 - 12, 246)
    page.draw_rect(sal_box, color=_rgb(green_border), fill=_rgb(green_soft), width=0.8, radius=0.1)
    _draw_text(
        page,
        pymupdf.Rect(sal_box.x0 + 10, sal_box.y0 + 6, sal_box.x1 - 10, sal_box.y0 + 20),
        "TOTAL SALE (OUTFLOW)",
        fontsize=7.4,
        fontfamily=fonts.bold_name,
        color_hex=green_hex,
        align="left",
        bold=True,
    )
    _draw_text(
        page,
        pymupdf.Rect(sal_box.x0 + 10, sal_box.y0 + 20, sal_box.x1 - 10, sal_box.y0 + 42),
        f"{_fmt_amount(sal['total_amount'])}  ({_fmt_usd_short(sal['total_amount'])})",
        fontsize=10.2,
        fontfamily=fonts.bold_name,
        color_hex="#0F172A",
        align="left",
        bold=True,
    )
    _draw_text(
        page,
        pymupdf.Rect(sal_box.x0 + 10, sal_box.y0 + 42, sal_box.x1 - 10, sal_box.y0 + 56),
        f"{sal['entity_count']:,} Customers  •  {sal['tx_count']:,} Invoices",
        fontsize=7.2,
        fontfamily=fonts.reg_name,
        color_hex="#64748B",
        align="left",
    )

    # Metric 2 (MIDDLE): Total Purchase (Inflow) — center Y = 284.0
    pur_box = pymupdf.Rect(mid_x0 + 12, 254, mid_x1 - 12, 314)
    page.draw_rect(pur_box, color=_rgb(blue_border), fill=_rgb(blue_soft), width=0.8, radius=0.1)
    _draw_text(
        page,
        pymupdf.Rect(pur_box.x0 + 10, pur_box.y0 + 6, pur_box.x1 - 10, pur_box.y0 + 20),
        "TOTAL PURCHASE (INFLOW)",
        fontsize=7.4,
        fontfamily=fonts.bold_name,
        color_hex=blue_hex,
        align="left",
        bold=True,
    )
    _draw_text(
        page,
        pymupdf.Rect(pur_box.x0 + 10, pur_box.y0 + 20, pur_box.x1 - 10, pur_box.y0 + 42),
        f"{_fmt_amount(pur['total_amount'])}  ({_fmt_usd_short(pur['total_amount'])})",
        fontsize=10.2,
        fontfamily=fonts.bold_name,
        color_hex="#0F172A",
        align="left",
        bold=True,
    )
    buf_count = pur.get("buffers_total_count", len(buffers))
    if buf_count > 0:
        total_sup = pur["entity_count"] + buf_count
        pur_sub_text = f"{total_sup:,} Suppliers ({pur['entity_count']:,} + {buf_count:,} Buffers)  •  {pur['tx_count']:,} Invoices"
        pur_sub_size = 6.5
    else:
        pur_sub_text = f"{pur['entity_count']:,} Suppliers  •  {pur['tx_count']:,} Invoices"
        pur_sub_size = 7.2
    _draw_text(
        page,
        pymupdf.Rect(pur_box.x0 + 10, pur_box.y0 + 42, pur_box.x1 - 10, pur_box.y0 + 56),
        pur_sub_text,
        fontsize=pur_sub_size,
        fontfamily=fonts.reg_name,
        color_hex="#64748B",
        align="left",
    )

    # Metric 3: Net Difference
    net_val = summary["net_amount"]
    net_accent_hex = "#690069"
    net_bg = _rgb("#e1eaff")
    net_border = _rgb("#d573f8")

    net_box = pymupdf.Rect(mid_x0 + 12, 322, mid_x1 - 12, 366)
    page.draw_rect(net_box, color=net_border, fill=net_bg, width=0.8, radius=0.1)
    _draw_text(
        page,
        pymupdf.Rect(net_box.x0 + 10, net_box.y0 + 5, net_box.x0 + 124, net_box.y0 + 19),
        "NET BALANCE (SALE - PURCHASE)",
        fontsize=6.1,
        fontfamily=fonts.bold_name,
        color_hex="#64748B",
        align="left",
        bold=True,
    )
    margin_pct = (net_val / sal["total_amount"] * 100.0) if sal["total_amount"] > 0 else 0.0
    _draw_text(
        page,
        pymupdf.Rect(net_box.x0 + 120, net_box.y0 + 5, net_box.x1 - 10, net_box.y0 + 19),
        f"Margin: {margin_pct:+.1f}%",
        fontsize=6.3,
        fontfamily=fonts.bold_name,
        color_hex=net_accent_hex,
        align="right",
        bold=True,
    )
    net_prefix = "+" if net_val > 0 else ""
    _draw_text(
        page,
        pymupdf.Rect(net_box.x0 + 10, net_box.y0 + 20, net_box.x1 - 10, net_box.y0 + 40),
        f"{net_prefix}{_fmt_amount(net_val)}  ({_fmt_usd_short(net_val)})",
        fontsize=9.6,
        fontfamily=fonts.bold_name,
        color_hex=net_accent_hex,
        align="left",
        bold=True,
    )

    # Top N Concentration line (evenly centered between net_box 366 and tbl_y0 390)
    top5_pur_share = sum(x["share"] for x in pur["top5"])
    top5_sal_share = sum(x["share"] for x in sal["top5"])
    if has_buffers:
        top_buf_share = sum(x["share"] for x in buffers)
        share_label = f"Top {sup_label_n} Sup: {top5_pur_share:.1f}% | Top {buf_label_n} Buf: {top_buf_share:.1f}% | Top {cus_label_n} Cus: {top5_sal_share:.1f}%"
        share_size = 6.1
    elif sup_label_n == cus_label_n:
        share_label = f"Top {sup_label_n} Share: Suppliers {top5_pur_share:.1f}% | Customers {top5_sal_share:.1f}%"
        share_size = 7.2
    else:
        share_label = f"Top {sup_label_n} Sup: {top5_pur_share:.1f}% | Top {cus_label_n} Cus: {top5_sal_share:.1f}%"
        share_size = 7.2
    _draw_text(
        page,
        pymupdf.Rect(mid_x0 + 12, 372, mid_x1 - 12, 386),
        share_label,
        fontsize=share_size,
        fontfamily=fonts.bold_name,
        color_hex="#64748B",
        align="center",
        bold=True,
    )

    # Yearly Purchase & Sale Breakdown Table
    if display_years:
        tbl_box = pymupdf.Rect(mid_x0 + 12, tbl_y0, mid_x1 - 12, tbl_y0 + tbl_h)
        page.draw_rect(tbl_box, color=_rgb("#E2E8F0"), fill=_rgb("#F8FAFC"), width=0.8, radius=0.08)

        rows_html = ""
        if has_buffers:
            tbl_font = "6.0pt"
            pad = "2px 2px"
            hdr_cols = (
                f'<th style="text-align:left;padding:{pad};">Year</th>'
                f'<th style="text-align:right;padding:{pad};">Purchase (Inc.Buf)</th>'
                f'<th style="text-align:right;padding:{pad};color:#B91C1C;">Buffer</th>'
                f'<th style="text-align:right;padding:{pad};">Sale</th>'
            )
            for yr_row in display_years:
                rows_html += (
                    f'<tr>'
                    f'<td style="padding:{pad};font-weight:bold;color:#0F172A;border-top:1px solid #E2E8F0;">{yr_row["year"]}</td>'
                    f'<td style="padding:{pad};text-align:right;color:{blue_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["purchase"])}</td>'
                    f'<td style="padding:{pad};text-align:right;color:#B91C1C;border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row.get("buffer", 0.0))}</td>'
                    f'<td style="padding:{pad};text-align:right;color:{green_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["sale"])}</td>'
                    f'</tr>'
                )
        else:
            tbl_font = "6.9pt"
            pad = "2px 4px"
            hdr_cols = (
                f'<th style="text-align:left;padding:{pad};">Year</th>'
                f'<th style="text-align:right;padding:{pad};">Purchase</th>'
                f'<th style="text-align:right;padding:{pad};">Sale</th>'
            )
            for yr_row in display_years:
                rows_html += (
                    f'<tr>'
                    f'<td style="padding:{pad};font-weight:bold;color:#0F172A;border-top:1px solid #E2E8F0;">{yr_row["year"]}</td>'
                    f'<td style="padding:{pad};text-align:right;color:{blue_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["purchase"])}</td>'
                    f'<td style="padding:{pad};text-align:right;color:{green_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["sale"])}</td>'
                    f'</tr>'
                )

        tbl_html = (
            f"<style>{BASE_FONT_CSS}</style>"
            f'<div style="font-family:\'{fonts.reg_name}\',sans-serif;font-size:7pt;margin:0;padding:0;">'
            f'<div style="font-family:\'{fonts.bold_name}\',sans-serif;font-weight:bold;font-size:7pt;'
            f'color:#475569;margin-bottom:4px;letter-spacing:0.3px;">ANNUAL SUMMARY BY YEAR</div>'
            f'<table style="width:100%;border-collapse:collapse;font-size:{tbl_font};">'
            f'<thead><tr style="color:#64748B;font-weight:bold;">{hdr_cols}</tr></thead>'
            f'<tbody>{rows_html}</tbody>'
            f'</table></div>'
        )
        page.insert_htmlbox(
            pymupdf.Rect(tbl_box.x0 + 5, tbl_box.y0 + 6, tbl_box.x1 - 5, tbl_box.y1 - 4),
            tbl_html,
            archive=FONT_ARCHIVE,
        )

    # --- VAT SUMMARY & BUFFER VAT RISK BOX ---
    vat_box = pymupdf.Rect(mid_x0 + 12, vat_y0, mid_x1 - 12, vat_y0 + vat_h)
    page.draw_rect(vat_box, color=_rgb("#E2E8F0"), fill=_rgb("#F8FAFC"), width=0.8, radius=0.08)

    out_vat = sal.get("total_vat", 0.0)
    in_vat = pur.get("total_vat", 0.0)
    buf_vat = pur.get("buffer_vat", 0.0)
    net_vat = out_vat - in_vat

    vat_rows_html = (
        f'<tr>'
        f'<td style="padding:1.5px 2px;color:#475569;border-top:1px solid #E2E8F0;">Output VAT (Sale)</td>'
        f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:{green_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(out_vat)} ({_fmt_usd_short(out_vat)})</td>'
        f'</tr>'
        f'<tr>'
        f'<td style="padding:1.5px 2px;color:#475569;border-top:1px solid #E2E8F0;">Input VAT (Purchase)</td>'
        f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:{blue_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(in_vat)} ({_fmt_usd_short(in_vat)})</td>'
        f'</tr>'
    )
    if has_buffers:
        vat_rows_html += (
            f'<tr>'
            f'<td style="padding:1.5px 2px;color:#B91C1C;font-weight:bold;border-top:1px solid #E2E8F0;">Buffer VAT Risk</td>'
            f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:#B91C1C;border-top:1px solid #E2E8F0;">{_fmt_amount(buf_vat)} ({_fmt_usd_short(buf_vat)})</td>'
            f'</tr>'
        )
    net_vat_color = green_hex if net_vat >= 0 else "#B91C1C"
    vat_rows_html += (
        f'<tr>'
        f'<td style="padding:1.5px 2px;font-weight:bold;color:#0F172A;border-top:1px solid #CBD5E1;">Net VAT (Out - In)</td>'
        f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:{net_vat_color};border-top:1px solid #CBD5E1;">{_fmt_amount(net_vat)} ({_fmt_usd_short(net_vat)})</td>'
        f'</tr>'
    )

    vat_html = (
        f"<style>{BASE_FONT_CSS}</style>"
        f'<div style="font-family:\'{fonts.reg_name}\',sans-serif;font-size:6.5pt;margin:0;padding:0;">'
        f'<div style="font-family:\'{fonts.bold_name}\',sans-serif;font-weight:bold;font-size:6.8pt;'
        f'color:#475569;margin-bottom:3px;letter-spacing:0.3px;">VAT SUMMARY (OUTPUT vs INPUT)</div>'
        f'<table style="width:100%;border-collapse:collapse;font-size:6.4pt;">'
        f'<tbody>{vat_rows_html}</tbody>'
        f'</table></div>'
    )
    page.insert_htmlbox(
        pymupdf.Rect(vat_box.x0 + 6, vat_box.y0 + 5, vat_box.x1 - 6, vat_box.y1 - 4),
        vat_html,
        archive=FONT_ARCHIVE,
    )

    # --- LEFT SIDE: TOP 5 SUPPLIERS + FLOW ARROWS ---
    red_hex = "#B91C1C"
    red_soft = "#FEF2F2"
    red_border_hex = "#FECACA"
    red_rgb = _rgb(red_hex)

    # Target Y coordinates inside Total Purchase box [254..314] (center = 284.0)
    pur_arrow_y = 274.0
    buf_arrow_y = 294.0
    sal_arrow_y = 216.0  # Center Y of Total Sale box [186..246]

    cur_y = start_y
    if pur["top5"]:
        pur_ys = []
        for idx, item in enumerate(pur["top5"]):
            y0 = start_y + idx * (sup_card_h + sup_card_gap)
            rect = pymupdf.Rect(left_x0, y0, left_x1, y0 + sup_card_h)
            _draw_entity_card(page, fonts, rect, item, blue_hex, blue_soft, blue_border)
            pur_ys.append(y0 + sup_card_h / 2)

        cur_y = start_y + len(pur["top5"]) * (sup_card_h + sup_card_gap)

        if pur["others_count"] > 0:
            orect = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + sup_others_h)
            other_sup_item = {
                "rank": "...",
                "name": "Other Suppliers",
                "tin": "",
                "sub_label": f"{pur['others_count']:,} supplier(s) • {pur.get('others_inv', 0):,} Inv",
                "desc": pur.get("others_desc", ""),
                "amount": pur["others_amount"],
                "share": pur["others_share"],
            }
            _draw_entity_card(page, fonts, orect, other_sup_item, blue_hex, blue_soft, blue_border)
            pur_ys.append(cur_y + sup_others_h / 2)
            cur_y += sup_others_h + 8

        _draw_converging_bus(
            page, left_x1 + 2, pur_ys, mid_x0 - 2, pur_arrow_y, blue_rgb, width=1.6, bus_ratio=0.35
        )
    elif not has_buffers:
        empty_rect = pymupdf.Rect(left_x0, 220, left_x1, 300)
        page.draw_rect(empty_rect, color=_rgb("#CBD5E1"), fill=white, width=0.9, radius=0.1)
        _draw_text(
            page,
            pymupdf.Rect(left_x0 + 12, 248, left_x1 - 12, 280),
            "No Purchase Data Found",
            fontsize=9.2,
            fontfamily=fonts.bold_name,
            color_hex="#64748B",
            align="center",
            bold=True,
        )

    # --- BUFFER (FAKE) ENTERPRISES SECTION ---
    if has_buffers:
        buf_hdr = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + 24)
        page.draw_rect(buf_hdr, color=_rgb(red_border_hex), fill=_rgb(red_hex), width=0.9, radius=0.15)
        _draw_text(
            page,
            pymupdf.Rect(buf_hdr.x0 + 8, buf_hdr.y0 + 5, buf_hdr.x1 - 8, buf_hdr.y1),
            f"\u26a0\ufe0f  TOP {buf_label_n} BUFFERS",
            fontsize=8.6,
            fontfamily=fonts.bold_name,
            color_hex="#FFFFFF",
            align="center",
            bold=True,
        )
        cur_y += 30

        buf_ys = []
        for buf in buffers:
            brect = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + sup_card_h)
            _draw_entity_card(page, fonts, brect, buf, red_hex, red_soft, red_border_hex)
            buf_ys.append(cur_y + sup_card_h / 2)
            cur_y += sup_card_h + buf_gap

        if pur.get("buffers_others_count", 0) > 0:
            borect = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + sup_card_h)
            other_buf_item = {
                "rank": "...",
                "name": "Other Buffers",
                "tin": "",
                "sub_label": f"{pur['buffers_others_count']:,} buffer(s) • {pur.get('buffers_others_inv', 0):,} Inv",
                "desc": pur.get("buffers_others_desc", ""),
                "amount": pur["buffers_others_amount"],
                "share": pur["buffers_others_share"],
            }
            _draw_entity_card(page, fonts, borect, other_buf_item, red_hex, red_soft, red_border_hex)
            buf_ys.append(cur_y + sup_card_h / 2)
            cur_y += sup_card_h + buf_gap

        buf_inv_total = pur.get("buffers_total_inv", sum(b.get("inv_count", 0) for b in buffers))
        tot_row = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + 24)
        page.draw_rect(tot_row, color=_rgb(red_hex), fill=_rgb("#FEE2E2"), width=0.8, radius=0.12)
        _draw_text(
            page,
            pymupdf.Rect(tot_row.x0 + 5, tot_row.y0 + 6, tot_row.x1 - 5, tot_row.y1 - 2),
            f"Total Buffers: {_fmt_amount(pur['buffers_amount'])} ({_fmt_usd_short(pur['buffers_amount'])}) • {buf_inv_total:,} Inv • {pur['buffers_share']:.1f}%",
            fontsize=6.6,
            fontfamily=fonts.bold_name,
            color_hex=red_hex,
            align="center",
            bold=True,
        )
        cur_y += 24

        # Red converging arrow to Total Purchase (only from buffer cards, not Total Buffers row)
        _draw_converging_bus(
            page, left_x1 + 2, buf_ys, mid_x0 - 2, buf_arrow_y, red_rgb, width=1.4, bus_ratio=0.68
        )

    # --- RIGHT SIDE: TOP 5 CUSTOMERS + FLOW ARROWS ---
    if sal["top5"]:
        sal_ys = []
        for idx, item in enumerate(sal["top5"]):
            y0 = start_y + idx * (cus_card_h + cus_card_gap)
            rect = pymupdf.Rect(right_x0, y0, right_x1, y0 + cus_card_h)
            _draw_entity_card(page, fonts, rect, item, green_hex, green_soft, green_border)
            sal_ys.append(y0 + cus_card_h / 2)

        if sal["others_count"] > 0:
            oy0 = start_y + len(sal["top5"]) * (cus_card_h + cus_card_gap)
            orect = pymupdf.Rect(right_x0, oy0, right_x1, oy0 + cus_others_h)
            other_cus_item = {
                "rank": "...",
                "name": "Other Customers",
                "tin": "",
                "sub_label": f"{sal['others_count']:,} customer(s) • {sal.get('others_inv', 0):,} Inv",
                "desc": sal.get("others_desc", ""),
                "amount": sal["others_amount"],
                "share": sal["others_share"],
            }
            _draw_entity_card(page, fonts, orect, other_cus_item, green_hex, green_soft, green_border)
            sal_ys.append(oy0 + cus_others_h / 2)

        _draw_diverging_bus(page, mid_x1 + 2, sal_arrow_y, right_x0 - 2, sal_ys, green_rgb, width=1.6)
    else:
        empty_rect = pymupdf.Rect(right_x0, 220, right_x1, 300)
        page.draw_rect(empty_rect, color=_rgb("#CBD5E1"), fill=white, width=0.9, radius=0.1)
        _draw_text(
            page,
            pymupdf.Rect(right_x0 + 12, 248, right_x1 - 12, 280),
            "No Sale Data Found",
            fontsize=9.2,
            fontfamily=fonts.bold_name,
            color_hex="#64748B",
            align="center",
            bold=True,
        )

    # --- FOOTER ---
    footer_y = page_h - 35
    page.draw_line(
        pymupdf.Point(24, footer_y),
        pymupdf.Point(818, footer_y),
        color=_rgb("#E2E8F0"),
        width=0.8,
    )
    _draw_text(
        page,
        pymupdf.Rect(24, footer_y + 6, 620, footer_y + 26),
        "E-Filing Merger and Flowchart Bot | SVT  •  Purchase basis: Taxable + Non-Taxable Purchase  |  Sale basis: Taxable + Non-Taxable Sale",
        fontsize=7.3,
        fontfamily=fonts.reg_name,
        color_hex="#64748B",
        align="left",
    )
    _draw_text(
        page,
        pymupdf.Rect(620, footer_y + 6, 818, footer_y + 26),
        "Page 1 / 1",
        fontsize=7.3,
        fontfamily=fonts.reg_name,
        color_hex="#64748B",
        align="right",
    )

    pdf_stream = BytesIO()
    doc.subset_fonts()
    doc.save(pdf_stream, garbage=4, deflate=True)
    doc.close()
    pdf_stream.seek(0)
    return pdf_stream
