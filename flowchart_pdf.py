import html as html_lib
import logging
import os
import re
import shutil
import subprocess
from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
import pandas as pd
import pymupdf

logger = logging.getLogger(__name__)

# --- FONT HELPERS ---

BASE_DIR = Path(__file__).resolve().parent
LOCAL_FONTS_DIR = BASE_DIR / "fonts"
LINUX_CUSTOM_FONTS_DIR = Path("/usr/share/fonts/truetype/custom")

_FONT_EXTENSIONS = {".ttf", ".otf"}
_KHMER_RUN_RE = re.compile(
    r"([\u1780-\u17ff\u19e0-\u19ff]+(?:[\s\u200b-\u200d]+[\u1780-\u17ff\u19e0-\u19ff]+)*[\u200b-\u200d]*)"
)


def _get_font_search_dirs() -> list[Path]:
    candidates: list[Path] = [
        LOCAL_FONTS_DIR,
        Path.cwd() / "fonts",
        LINUX_CUSTOM_FONTS_DIR,
        Path("/usr/share/fonts"),
        Path("/usr/local/share/fonts"),
        Path.home() / ".local" / "share" / "fonts",
        Path.home() / ".fonts",
        Path("/nix/var/nix/profiles/default/share/fonts"),
        Path.home() / ".nix-profile" / "share" / "fonts",
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
    ]
    local_appdata = os.environ.get("LOCALAPPDATA")
    if local_appdata:
        candidates.append(Path(local_appdata) / "Microsoft" / "Windows" / "Fonts")

    seen: set[Path] = set()
    existing: list[Path] = []
    for folder in candidates:
        try:
            resolved = folder.resolve()
        except OSError:
            resolved = folder
        if resolved not in seen and folder.is_dir():
            seen.add(resolved)
            existing.append(folder)
    return existing


FONT_SEARCH_DIRS = _get_font_search_dirs()


def _index_font_files(search_dirs: list[Path]) -> tuple[dict[str, Path], dict[str, Path]]:
    """Indexes .ttf/.otf font files across search directories (first-seen wins)."""
    exact_map: dict[str, Path] = {}
    norm_map: dict[str, Path] = {}
    for folder in search_dirs:
        for root, _, files in os.walk(folder, followlinks=True):
            for fname in sorted(files):
                ext = Path(fname).suffix.lower()
                if ext not in _FONT_EXTENSIONS:
                    continue
                fpath = Path(root, fname)
                low = fname.lower()
                if low not in exact_map:
                    exact_map[low] = fpath
                norm_key = re.sub(r"[^a-z0-9]", "", Path(fname).stem.lower())
                if norm_key and norm_key not in norm_map:
                    norm_map[norm_key] = fpath
    return exact_map, norm_map


_FONT_EXACT_MAP, _FONT_NORM_MAP = _index_font_files(FONT_SEARCH_DIRS)


def _load_valid_font(path: Path) -> tuple[bytes, pymupdf.Font] | None:
    try:
        data = path.read_bytes()
        font = pymupdf.Font(fontbuffer=data)
        return data, font
    except Exception:
        return None


def _fc_match_font(patterns: list[str], validator) -> Path | None:
    """Queries fontconfig (`fc-match`) as a Linux/Nix fallback and validates glyphs."""
    fc_match = shutil.which("fc-match")
    if not fc_match:
        return None
    for pattern in patterns:
        try:
            res = subprocess.run(
                [fc_match, "-f", "%{file}\n", pattern],
                capture_output=True,
                text=True,
                timeout=2,
                check=False,
            )
            fpath_str = res.stdout.strip().splitlines()[0].strip() if res.stdout.strip() else ""
            if not fpath_str:
                continue
            fpath = Path(fpath_str)
            if fpath.suffix.lower() not in _FONT_EXTENSIONS or not fpath.is_file():
                continue
            loaded = _load_valid_font(fpath)
            if loaded and validator(loaded[1]):
                return fpath
        except Exception:
            continue
    return None


def _find_font_path(
    candidates: list[str],
    fc_patterns: list[str] | None = None,
    validator=None,
) -> Path | None:
    for candidate in candidates:
        cand_path = _FONT_EXACT_MAP.get(candidate.lower())
        if cand_path is None:
            norm_key = re.sub(r"[^a-z0-9]", "", Path(candidate).stem.lower())
            cand_path = _FONT_NORM_MAP.get(norm_key)
        if cand_path is not None:
            loaded = _load_valid_font(cand_path)
            if loaded and (validator is None or validator(loaded[1])):
                return cand_path
    if fc_patterns and validator is not None:
        return _fc_match_font(fc_patterns, validator)
    return None


def _has_latin_glyphs(font: pymupdf.Font) -> bool:
    return font.has_glyph(ord("A")) != 0 and font.has_glyph(ord("0")) != 0


def _has_khmer_glyphs(font: pymupdf.Font) -> bool:
    return font.has_glyph(0x1780) != 0 and font.has_glyph(0x17D2) != 0


_REG_CANDIDATES = [
    "segoeui.ttf",
    "arial.ttf",
    "LiberationSans-Regular.ttf",
    "DejaVuSans.ttf",
    "NotoSans-Regular.ttf",
    "FreeSans.ttf",
    "Ubuntu-R.ttf",
    "Roboto-Regular.ttf",
    "Carlito-Regular.ttf",
]
_BOLD_CANDIDATES = [
    "segoeuib.ttf",
    "arialbd.ttf",
    "LiberationSans-Bold.ttf",
    "DejaVuSans-Bold.ttf",
    "NotoSans-Bold.ttf",
    "FreeSansBold.ttf",
    "Ubuntu-B.ttf",
    "Roboto-Bold.ttf",
    "Carlito-Bold.ttf",
]
_KHMER_CANDIDATES = [
    "KhmerOSSiemreap.ttf",
    "KhmerOSsiemreap.ttf",
    "Khmer OS Siemreap.ttf",
    "KhmerOSbattambang.ttf",
    "Khmer OS Battambang.ttf",
    "KhmerOS.ttf",
    "Khmer OS.ttf",
    "KhmerUI.ttf",
    "NotoSansKhmer-Regular.ttf",
    "NotoSerifKhmer-Regular.ttf",
]

FONT_REGULAR_PATH = _find_font_path(
    _REG_CANDIDATES,
    fc_patterns=[
        "Liberation Sans:style=Regular",
        "DejaVu Sans:style=Book",
        "Noto Sans:style=Regular",
        "sans-serif:style=Regular",
    ],
    validator=_has_latin_glyphs,
)
FONT_BOLD_PATH = _find_font_path(
    _BOLD_CANDIDATES,
    fc_patterns=[
        "Liberation Sans:style=Bold",
        "DejaVu Sans:style=Bold",
        "Noto Sans:style=Bold",
        "sans-serif:style=Bold",
    ],
    validator=_has_latin_glyphs,
)
FONT_KHMER_PATH = _find_font_path(
    _KHMER_CANDIDATES,
    fc_patterns=[
        "Khmer OS Siemreap",
        "Khmer OS Battambang",
        "Noto Sans Khmer",
        "Khmer OS",
    ],
    validator=_has_khmer_glyphs,
)

FONT_REGULAR_FILE = FONT_REGULAR_PATH.name if FONT_REGULAR_PATH else None
FONT_BOLD_FILE = FONT_BOLD_PATH.name if FONT_BOLD_PATH else None
FONT_KHMER_FILE = FONT_KHMER_PATH.name if FONT_KHMER_PATH else None


def _build_font_archive_and_css() -> tuple[pymupdf.Archive | None, str, set[str]]:
    """
    Bundles all resolved and local ./fonts/ fonts into a single in-memory
    pymupdf.Archive so @font-face rules never rely on file:// URIs or OS font paths.
    """
    archive = pymupdf.Archive()
    added_by_path: dict[Path, str] = {}
    used_entries: set[str] = set()
    rules: list[str] = []
    khmer_family_names: set[str] = {"KhmerOS"}

    def _add_to_archive(fpath: Path | None, preferred_key: str | None = None) -> tuple[str | None, pymupdf.Font | None]:
        if fpath is None:
            return None, None
        try:
            resolved = fpath.resolve()
        except OSError:
            resolved = fpath
        loaded = _load_valid_font(fpath)
        if not loaded:
            return None, None
        data, font = loaded
        if resolved in added_by_path:
            return added_by_path[resolved], font

        ext = fpath.suffix.lower()
        if preferred_key:
            key = preferred_key
        else:
            safe_stem = re.sub(r"[^A-Za-z0-9_.-]", "_", fpath.stem) or "font"
            key = f"{safe_stem}{ext}"
            idx = 1
            while key in used_entries:
                key = f"{safe_stem}_{idx}{ext}"
                idx += 1

        archive.add(data, key)
        used_entries.add(key)
        added_by_path[resolved] = key
        return key, font

    reg_key, _ = _add_to_archive(
        FONT_REGULAR_PATH,
        f"__ui_reg{FONT_REGULAR_PATH.suffix.lower()}" if FONT_REGULAR_PATH else None,
    )
    bold_key, _ = _add_to_archive(
        FONT_BOLD_PATH,
        f"__ui_bold{FONT_BOLD_PATH.suffix.lower()}" if FONT_BOLD_PATH else None,
    )
    khmer_key, _ = _add_to_archive(
        FONT_KHMER_PATH,
        f"__khmer_os{FONT_KHMER_PATH.suffix.lower()}" if FONT_KHMER_PATH else None,
    )

    if reg_key:
        rules.append(f'@font-face {{ font-family: "UIReg"; src: url("{reg_key}"); font-weight: normal; }}')
    if bold_key:
        rules.append(f'@font-face {{ font-family: "UIBold"; src: url("{bold_key}"); font-weight: normal; }}')
        rules.append(f'@font-face {{ font-family: "UIBold"; src: url("{bold_key}"); font-weight: bold; }}')
        if reg_key:
            rules.append(f'@font-face {{ font-family: "UIReg"; src: url("{bold_key}"); font-weight: bold; }}')
    elif reg_key:
        rules.append(f'@font-face {{ font-family: "UIBold"; src: url("{reg_key}"); font-weight: normal; }}')
        rules.append(f'@font-face {{ font-family: "UIBold"; src: url("{reg_key}"); font-weight: bold; }}')

    if khmer_key:
        rules.append(f'@font-face {{ font-family: "KhmerOS"; src: url("{khmer_key}"); font-weight: normal; }}')
        rules.append(f'@font-face {{ font-family: "KhmerOS"; src: url("{khmer_key}"); font-weight: bold; }}')

    # Also embed & register every custom font inside ./fonts/ (e.g. KhmerOSsiemreap, KhmerOSbattambang, etc.)
    if LOCAL_FONTS_DIR.is_dir():
        for root, _, files in os.walk(LOCAL_FONTS_DIR, followlinks=True):
            for fname in sorted(files):
                fpath = Path(root, fname)
                if fpath.suffix.lower() not in _FONT_EXTENSIONS:
                    continue
                entry_key, font_obj = _add_to_archive(fpath)
                if not entry_key or font_obj is None:
                    continue
                is_kh = _has_khmer_glyphs(font_obj)
                aliases: list[str] = [fpath.stem]
                internal_name = (font_obj.name or "").strip()
                if internal_name:
                    aliases.append(internal_name)
                    base_name = re.sub(r"\s+(Regular|Bold|Italic|Oblique)$", "", internal_name, flags=re.IGNORECASE).strip()
                    if base_name:
                        aliases.append(base_name)
                seen_alias: set[str] = set()
                for alias in aliases:
                    clean_alias = alias.replace('"', "").replace("'", "").strip()
                    if not clean_alias or clean_alias in seen_alias:
                        continue
                    seen_alias.add(clean_alias)
                    if is_kh:
                        khmer_family_names.add(clean_alias)
                    rules.append(f'@font-face {{ font-family: "{clean_alias}"; src: url("{entry_key}"); font-weight: normal; }}')
                    rules.append(f'@font-face {{ font-family: "{clean_alias}"; src: url("{entry_key}"); font-weight: bold; }}')

    if not used_entries:
        logger.warning("No font files found in %s; falling back to PyMuPDF built-in fonts.", FONT_SEARCH_DIRS)
        return None, "", khmer_family_names

    return archive, "\n".join(rules), khmer_family_names


FONT_ARCHIVE, BASE_FONT_CSS, _KHMER_FAMILY_NAMES = _build_font_archive_and_css()
logger.info(
    "Flowchart PDF fonts loaded | reg=%s | bold=%s | khmer=%s | search_dirs=%s",
    FONT_REGULAR_PATH,
    FONT_BOLD_PATH,
    FONT_KHMER_PATH,
    [str(d) for d in FONT_SEARCH_DIRS],
)


def _has_khmer(text: str) -> bool:
    return any(("\u1780" <= ch <= "\u17ff") or ("\u19e0" <= ch <= "\u19ff") for ch in text)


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


LOCAL_TZ = timezone(timedelta(hours=7))


class _FontRegistry:

    def __init__(self, page: pymupdf.Page):
        self.page = page
        self.khmer_name = "KhmerOS" if FONT_KHMER_FILE else ("UIReg" if FONT_REGULAR_FILE else "sans-serif")
        self.reg_name = self.khmer_name
        self.bold_name = self.khmer_name

    def pick(self, text: str, bold: bool=False) -> str:
        return self.khmer_name


def _format_html_text(text: str, fontfamily: str) -> str:
    """
    Wraps Khmer script runs in explicit <span style="font-family:'KhmerOS'"> tags
    if a non-Khmer fontfamily was explicitly passed for a string containing Khmer.
    """
    if not text:
        return ""
    if not FONT_KHMER_FILE or not _has_khmer(text) or fontfamily in _KHMER_FAMILY_NAMES:
        return html_lib.escape(text)

    parts: list[str] = []
    for idx, segment in enumerate(_KHMER_RUN_RE.split(text)):
        if not segment:
            continue
        escaped_seg = html_lib.escape(segment)
        if idx % 2 == 1:
            parts.append(f'<span style="font-family:\'KhmerOS\';font-weight:normal;">{escaped_seg}</span>')
        else:
            parts.append(escaped_seg)
    return "".join(parts)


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
    formatted = _format_html_text(text, fontfamily)
    weight = "bold" if (bold and fontfamily not in _KHMER_FAMILY_NAMES) else "normal"
    family_stack = f"'{fontfamily}', 'KhmerOS', sans-serif" if FONT_KHMER_FILE else f"'{fontfamily}', sans-serif"
    html = (
        f"<style>{BASE_FONT_CSS}</style>"
        f'<div style="margin:0;padding:0;font-family:{family_stack};'
        f'font-size:{fontsize}pt;font-weight:{weight};color:{color_hex};'
        f'text-align:{align};line-height:1.25;">{formatted}</div>'
    )
    page.insert_htmlbox(rect, html, archive=FONT_ARCHIVE)


def _draw_anchor_dot(
    page: pymupdf.Page,
    x: float,
    y: float,
    color: tuple[float, float, float],
    radius: float=2.1,
):
    page.draw_circle(
        pymupdf.Point(x, y),
        radius,
        color=_rgb("#FFFFFF"),
        fill=color,
        width=0.6,
    )


def _draw_arrowhead(
    page: pymupdf.Page,
    x: float,
    y: float,
    color: tuple[float, float, float],
    width: float,
):
    arrow_len = 6.2
    arrow_half_h = max(3.0, width * 1.45)
    notch_x = x - arrow_len * 0.78
    tip = pymupdf.Point(x, y)
    top = pymupdf.Point(x - arrow_len, y - arrow_half_h)
    notch = pymupdf.Point(notch_x, y)
    bot = pymupdf.Point(x - arrow_len, y + arrow_half_h)
    page.draw_polyline([top, tip, bot, notch, top], color=color, fill=color, width=0.4)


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
    end_x = x2 - 4.8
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

    _draw_anchor_dot(page, x1, y1, color, radius=2.1)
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

    if y_max - y_min < 2.0:
        for sy in src_ys:
            page.draw_line(pymupdf.Point(src_x, sy), pymupdf.Point(bus_x, sy), color=color, width=width)
            _draw_anchor_dot(page, src_x, sy, color, radius=2.0)
        page.draw_line(pymupdf.Point(bus_x, dst_y), pymupdf.Point(dst_x - 4.8, dst_y), color=color, width=width + 0.3)
        _draw_arrowhead(page, dst_x, dst_y, color, width + 0.3)
        return

    r = min(8.0, abs(bus_x - src_x) * 0.45, abs(dst_x - bus_x) * 0.45, (y_max - y_min) / 2.0)
    dst_at_min = abs(dst_y - y_min) < 0.5
    dst_at_max = abs(dst_y - y_max) < 0.5
    src_at_min = any(abs(sy - y_min) < 0.5 for sy in src_ys)
    src_at_max = any(abs(sy - y_max) < 0.5 for sy in src_ys)

    # Vertical collector spine
    if y_max - y_min > 2 * r:
        page.draw_line(
            pymupdf.Point(bus_x, y_min + r),
            pymupdf.Point(bus_x, y_max - r),
            color=color,
            width=width,
        )

    for sy in src_ys:
        if abs(sy - y_min) < 0.5 and not dst_at_min:
            page.draw_line(pymupdf.Point(src_x, sy), pymupdf.Point(bus_x - r, sy), color=color, width=width)
            page.draw_bezier(
                pymupdf.Point(bus_x - r, sy),
                pymupdf.Point(bus_x, sy),
                pymupdf.Point(bus_x, sy),
                pymupdf.Point(bus_x, sy + r),
                color=color,
                width=width,
            )
        elif abs(sy - y_max) < 0.5 and not dst_at_max:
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
        _draw_anchor_dot(page, src_x, sy, color, radius=2.0)

    # Single merged arrow into Company Hub
    if dst_at_min and not src_at_min and y_max - y_min > 2 * r:
        page.draw_bezier(
            pymupdf.Point(bus_x, dst_y + r),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x + r, dst_y),
            color=color,
            width=width + 0.3,
        )
        page.draw_line(pymupdf.Point(bus_x + r, dst_y), pymupdf.Point(dst_x - 4.8, dst_y), color=color, width=width + 0.3)
    elif dst_at_max and not src_at_max and y_max - y_min > 2 * r:
        page.draw_bezier(
            pymupdf.Point(bus_x, dst_y - r),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x, dst_y),
            pymupdf.Point(bus_x + r, dst_y),
            color=color,
            width=width + 0.3,
        )
        page.draw_line(pymupdf.Point(bus_x + r, dst_y), pymupdf.Point(dst_x - 4.8, dst_y), color=color, width=width + 0.3)
    else:
        page.draw_line(pymupdf.Point(bus_x, dst_y), pymupdf.Point(dst_x - 4.8, dst_y), color=color, width=width + 0.3)
        if dst_at_min and src_at_min and y_max - y_min > 2 * r:
            page.draw_line(pymupdf.Point(bus_x, dst_y), pymupdf.Point(bus_x, dst_y + r), color=color, width=width)
        elif dst_at_max and src_at_max and y_max - y_min > 2 * r:
            page.draw_line(pymupdf.Point(bus_x, dst_y), pymupdf.Point(bus_x, dst_y - r), color=color, width=width)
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

    if y_max - y_min < 2.0:
        page.draw_line(pymupdf.Point(src_x, src_y), pymupdf.Point(bus_x, src_y), color=color, width=width + 0.3)
        _draw_anchor_dot(page, src_x, src_y, color, radius=2.2)
        for dy in dst_ys:
            page.draw_line(pymupdf.Point(bus_x, dy), pymupdf.Point(dst_x - 4.8, dy), color=color, width=width)
            _draw_arrowhead(page, dst_x, dy, color, width)
        return

    r = min(8.0, abs(bus_x - src_x) * 0.45, abs(dst_x - bus_x) * 0.45, (y_max - y_min) / 2.0)
    src_at_min = abs(src_y - y_min) < 0.5
    src_at_max = abs(src_y - y_max) < 0.5
    dst_at_min = any(abs(dy - y_min) < 0.5 for dy in dst_ys)
    dst_at_max = any(abs(dy - y_max) < 0.5 for dy in dst_ys)

    # Single trunk out of Company Hub (smoothly curved into spine if src_y is an extreme)
    if src_at_min and not dst_at_min and y_max - y_min > 2 * r:
        page.draw_line(pymupdf.Point(src_x, src_y), pymupdf.Point(bus_x - r, src_y), color=color, width=width + 0.3)
        page.draw_bezier(
            pymupdf.Point(bus_x - r, src_y),
            pymupdf.Point(bus_x, src_y),
            pymupdf.Point(bus_x, src_y),
            pymupdf.Point(bus_x, src_y + r),
            color=color,
            width=width + 0.3,
        )
    elif src_at_max and not dst_at_max and y_max - y_min > 2 * r:
        page.draw_line(pymupdf.Point(src_x, src_y), pymupdf.Point(bus_x - r, src_y), color=color, width=width + 0.3)
        page.draw_bezier(
            pymupdf.Point(bus_x - r, src_y),
            pymupdf.Point(bus_x, src_y),
            pymupdf.Point(bus_x, src_y),
            pymupdf.Point(bus_x, src_y - r),
            color=color,
            width=width + 0.3,
        )
    else:
        page.draw_line(pymupdf.Point(src_x, src_y), pymupdf.Point(bus_x, src_y), color=color, width=width + 0.3)
        if src_at_min and dst_at_min and y_max - y_min > 2 * r:
            page.draw_line(pymupdf.Point(bus_x, src_y), pymupdf.Point(bus_x, src_y + r), color=color, width=width)
        elif src_at_max and dst_at_max and y_max - y_min > 2 * r:
            page.draw_line(pymupdf.Point(bus_x, src_y), pymupdf.Point(bus_x, src_y - r), color=color, width=width)
    _draw_anchor_dot(page, src_x, src_y, color, radius=2.2)

    # Vertical distributor spine
    if y_max - y_min > 2 * r:
        page.draw_line(
            pymupdf.Point(bus_x, y_min + r),
            pymupdf.Point(bus_x, y_max - r),
            color=color,
            width=width,
        )

    for dy in dst_ys:
        if abs(dy - y_min) < 0.5 and not src_at_min:
            page.draw_bezier(
                pymupdf.Point(bus_x, dy + r),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x + r, dy),
                color=color,
                width=width,
            )
            page.draw_line(pymupdf.Point(bus_x + r, dy), pymupdf.Point(dst_x - 4.8, dy), color=color, width=width)
        elif abs(dy - y_max) < 0.5 and not src_at_max:
            page.draw_bezier(
                pymupdf.Point(bus_x, dy - r),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x, dy),
                pymupdf.Point(bus_x + r, dy),
                color=color,
                width=width,
            )
            page.draw_line(pymupdf.Point(bus_x + r, dy), pymupdf.Point(dst_x - 4.8, dy), color=color, width=width)
        else:
            page.draw_line(pymupdf.Point(bus_x, dy), pymupdf.Point(dst_x - 4.8, dy), color=color, width=width)

        _draw_arrowhead(page, dst_x, dy, color, width)


def _draw_entity_card(
    page: pymupdf.Page,
    fonts: _FontRegistry,
    rect: pymupdf.Rect,
    item: dict,
    accent_hex: str,
    soft_bg_hex: str,
    border_hex: str,
    title_hex: str | None=None,
    name_hex: str | None=None,
    is_others: bool=False,
):
    accent = _rgb(accent_hex)
    soft_bg = _rgb(soft_bg_hex)
    border = _rgb("#CBD5E1" if is_others else border_hex)
    card_bg = _rgb("#F8FAFC" if is_others else "#FFFFFF")
    bar_track = _rgb("#E2E8F0")
    shadow_color = _rgb("#E2E8F0")

    accent_text_hex = title_hex or accent_hex
    name_color_hex = name_hex or (accent_text_hex if not is_others else "#334155")
    amt_color_hex = "#0F172A" if not is_others else "#1E293B"
    badge_bg = _rgb("#F1F5F9") if is_others else soft_bg
    badge_border = _rgb("#94A3B8") if is_others else accent
    badge_text_hex = "#475569" if is_others else accent_text_hex

    # Subtle drop shadow + card background & border
    shadow_rect = pymupdf.Rect(rect.x0 + 1.2, rect.y0 + 1.5, rect.x1 + 1.2, rect.y1 + 1.5)
    page.draw_rect(shadow_rect, color=None, fill=shadow_color, radius=0.08)
    page.draw_rect(rect, color=border, fill=card_bg, width=0.95, radius=0.08)

    # Subtle left accent strip on top-ranked cards
    if not is_others:
        strip_rect = pymupdf.Rect(rect.x0 + 0.6, rect.y0 + 5, rect.x0 + 3.0, rect.y1 - 5)
        page.draw_rect(strip_rect, color=None, fill=accent, radius=0.4)

    is_compact = rect.height <= 52
    extra_h = max(0.0, rect.height - 56.0)
    mid_shift = extra_h * 0.28
    desc_shift = extra_h * 0.52

    # Left rank badge strip
    badge_rect = (
        pymupdf.Rect(rect.x0 + 7, rect.y0 + 4, rect.x0 + 29, rect.y0 + 18)
        if is_compact
        else pymupdf.Rect(rect.x0 + 7, rect.y0 + 5, rect.x0 + 30, rect.y0 + 21)
    )
    page.draw_rect(badge_rect, color=badge_border, fill=badge_bg, width=0.85, radius=0.25)
    badge_dy = 0.5 if is_compact else 1
    rank_val = item["rank"]
    rank_label = f"#{rank_val}" if isinstance(rank_val, int) else str(rank_val)
    _draw_text(
        page,
        pymupdf.Rect(badge_rect.x0, badge_rect.y0 + badge_dy, badge_rect.x1, badge_rect.y1 + badge_dy),
        rank_label,
        fontsize=7.2 if is_compact else 7.8,
        fontfamily=fonts.bold_name,
        color_hex=badge_text_hex,
        align="center",
        bold=True,
    )

    # Entity Name (full width to right card border, HarfBuzz-shaped for Khmer + English)
    name_str = _truncate(item["name"], 48)
    name_rect = (
        pymupdf.Rect(rect.x0 + 34, rect.y0 + 3, rect.x1 - 6, rect.y0 + 19)
        if is_compact
        else pymupdf.Rect(rect.x0 + 35, rect.y0 + 4 + extra_h * 0.08, rect.x1 - 6, rect.y0 + 22 + extra_h * 0.08)
    )
    _draw_text(
        page,
        name_rect,
        name_str,
        fontsize=7.5 if is_compact else 7.8,
        fontfamily=fonts.pick(name_str, bold=True),
        color_hex=name_color_hex,
        align="left",
        bold=True,
    )

    # TIN/BIN • Inv count on left + Amount (KHR & short USD) on right
    inv_cnt = item.get("inv_count")
    if item.get("sub_label"):
        sub_str = item["sub_label"]
    else:
        tin_part = f"TIN: {item['tin']}" if item["tin"] else "TIN: —"
        sub_str = f"{tin_part} • {inv_cnt:,} Inv" if inv_cnt else tin_part

    tin_rect = (
        pymupdf.Rect(rect.x0 + 34, rect.y0 + 16, rect.x0 + 142, rect.y0 + 27)
        if is_compact
        else pymupdf.Rect(rect.x0 + 35, rect.y0 + 19 + mid_shift, rect.x0 + 142, rect.y0 + 32 + mid_shift)
    )
    _draw_text(
        page,
        tin_rect,
        _truncate(sub_str, 34),
        fontsize=6.2 if is_compact else 6.5,
        fontfamily=fonts.reg_name,
        color_hex="#475569",
        align="left",
    )

    amt_str = f"{_fmt_amount(item['amount'])}  ({_fmt_usd_short(item['amount'])})"
    amt_rect = (
        pymupdf.Rect(rect.x0 + 132, rect.y0 + 16, rect.x1 - 7, rect.y0 + 27)
        if is_compact
        else pymupdf.Rect(rect.x0 + 132, rect.y0 + 19 + mid_shift, rect.x1 - 7, rect.y0 + 32 + mid_shift)
    )
    _draw_text(
        page,
        amt_rect,
        amt_str,
        fontsize=6.9 if is_compact else 7.2,
        fontfamily=fonts.bold_name,
        color_hex=amt_color_hex,
        align="right",
        bold=True,
    )

    # Item / Service Description (left-aligned with TIN above)
    raw_desc = (item.get("desc") or "").strip()
    desc_text = _truncate(raw_desc, 58) if raw_desc else "—"
    desc_rect = (
        pymupdf.Rect(rect.x0 + 34, rect.y0 + 27, rect.x1 - 8, rect.y0 + 40)
        if is_compact
        else pymupdf.Rect(rect.x0 + 35, rect.y0 + 31 + desc_shift, rect.x1 - 8, rect.y0 + 45 + desc_shift)
    )
    _draw_text(
        page,
        desc_rect,
        desc_text,
        fontsize=6.2 if is_compact else 6.5,
        fontfamily=fonts.pick(desc_text),
        color_hex="#334155" if raw_desc else "#94A3B8",
        align="left",
    )

    # Progress bar + Percentage right after the bar
    bar_x0 = rect.x0 + 8
    bar_x1 = rect.x1 - 40
    bar_y0 = rect.y1 - (8.0 if is_compact else 10.0)
    bar_y1 = bar_y0 + (3.0 if is_compact else 4.0)
    page.draw_rect(
        pymupdf.Rect(bar_x0, bar_y0, bar_x1, bar_y1),
        color=None,
        fill=bar_track,
        radius=0.45,
    )
    fill_ratio = max(0.02, min(1.0, item["share"] / 100.0))
    fill_x1 = bar_x0 + (bar_x1 - bar_x0) * fill_ratio
    page.draw_rect(
        pymupdf.Rect(bar_x0, bar_y0, fill_x1, bar_y1),
        color=None,
        fill=accent,
        radius=0.45,
    )
    _draw_text(
        page,
        pymupdf.Rect(rect.x1 - 39, bar_y0 - 4, rect.x1 - 7, bar_y1 + 4),
        f"{item['share']:.1f}%",
        fontsize=6.5 if is_compact else 6.8,
        fontfamily=fonts.bold_name,
        color_hex=accent_text_hex,
        align="right",
        bold=True,
    )


def _fit_cards_to_target(
    n_cards: int,
    base_h: float,
    base_gap: float,
    max_h: float,
    max_gap: float,
    base_bottom: float,
    target_bottom: float,
) -> tuple[float, float]:
    """Smoothly scales card height and gap within visual limits to align column bottoms."""
    if n_cards < 2 or target_bottom <= base_bottom:
        return base_h, base_gap
    extra = target_bottom - base_bottom
    max_h_extra = n_cards * max(0.0, max_h - base_h)
    h_extra = min(extra * 0.45, max_h_extra)
    rem = extra - h_extra
    max_g_extra = (n_cards - 1) * max(0.0, max_gap - base_gap)
    g_extra = min(rem, max_g_extra)
    # If gap hits cap and height still has room, let height absorb remainder
    rem2 = rem - g_extra
    if rem2 > 0 and h_extra < max_h_extra:
        h_extra = min(max_h_extra, h_extra + rem2)
    return base_h + h_extra / n_cards, base_gap + g_extra / (n_cards - 1)


def generate_flowchart_pdf(summary: dict) -> BytesIO:
    """
    Renders a single-page Landscape vector PDF flowchart of the company's
    Purchase -> Company -> Sale summary with Top 5 Suppliers and Top 5 Customers.
    All three columns (Left, Center, Right) dynamically balance height and spacing
    based on the actual number of cards and yearly rows.
    """
    pur = summary["purchase"]
    sal = summary["sale"]

    start_y = 94.0
    buffers = pur.get("buffers", [])
    has_buffers = len(buffers) > 0
    sup_top_n = pur.get("top_n", 5)
    cus_top_n = sal.get("top_n", 5)

    n_sup_cards = len(pur["top5"]) + (1 if pur["others_count"] > 0 else 0)
    n_buf_cards = (len(buffers) + (1 if pur.get("buffers_others_count", 0) > 0 else 0)) if has_buffers else 0
    total_left_cards = n_sup_cards + n_buf_cards
    n_cus_cards = len(sal["top5"]) + (1 if sal["others_count"] > 0 else 0)

    # Adaptive base card sizing based on actual card count per column
    if total_left_cards <= 6:
        sup_card_h, sup_card_gap = 56.0, 9.0
    elif total_left_cards <= 8:
        sup_card_h, sup_card_gap = 52.0, 7.0
    else:
        sup_card_h, sup_card_gap = 48.0, 6.0
    buf_gap = sup_card_gap
    sup_buf_sec_gap = 10.0 if n_sup_cards > 0 else 0.0
    buf_hdr_h, buf_hdr_gap = 24.0, 6.0
    buf_tot_gap, buf_tot_h = 6.0, 24.0

    if n_cus_cards <= 6:
        cus_card_h, cus_card_gap = 56.0, 9.0
    else:
        cus_card_h, cus_card_gap = 50.0, 7.0

    left_sup_h = (
        n_sup_cards * sup_card_h + max(0, n_sup_cards - 1) * sup_card_gap
        if n_sup_cards > 0
        else (80.0 if not has_buffers else 0.0)
    )
    left_buf_h = (
        sup_buf_sec_gap + buf_hdr_h + buf_hdr_gap
        + n_buf_cards * sup_card_h + max(0, n_buf_cards - 1) * buf_gap
        + buf_tot_gap + buf_tot_h
    ) if has_buffers else 0.0
    left_nat_bottom = start_y + left_sup_h + left_buf_h

    right_nat_h = (
        n_cus_cards * cus_card_h + max(0, n_cus_cards - 1) * cus_card_gap
        if n_cus_cards > 0
        else 80.0
    )
    right_nat_bottom = start_y + right_nat_h

    yearly_rows = summary.get("yearly_breakdown", [])
    display_years = yearly_rows[-10:] if len(yearly_rows) > 10 else yearly_rows
    tbl_h = (28.0 + len(display_years) * 14.0) if display_years else 0.0
    vat_h = 68.0 if has_buffers else 54.0

    banner_h = 58.0
    sal_h = 60.0
    pur_h = 60.0
    net_h = 44.0
    share_h = 16.0
    gap_banner_sal = 8.0
    gap_sal_pur = 8.0
    gap_pur_net = 8.0
    gap_net_share = 6.0
    gap_share_tbl = 6.0 if display_years else 0.0
    gap_tbl_vat = 8.0 if display_years else 6.0
    gap_vat_bot = 10.0

    center_nat_bottom = (
        start_y + banner_h + gap_banner_sal + sal_h + gap_sal_pur + pur_h + gap_pur_net
        + net_h + gap_net_share + share_h + gap_share_tbl + tbl_h + gap_tbl_vat + vat_h + gap_vat_bot
    )

    target_side_bottom = max(left_nat_bottom, right_nat_bottom, center_nat_bottom)

    # Harmonize Left column spacing toward target_side_bottom
    if left_nat_bottom < target_side_bottom and total_left_cards >= 2:
        if not has_buffers and n_sup_cards >= 2:
            sup_card_h, sup_card_gap = _fit_cards_to_target(
                n_sup_cards, sup_card_h, sup_card_gap,
                max_h=64.0 if n_sup_cards >= 3 else 62.0,
                max_gap=20.0 if n_sup_cards >= 3 else 14.0,
                base_bottom=left_nat_bottom,
                target_bottom=target_side_bottom,
            )
        elif has_buffers:
            extra_l = target_side_bottom - left_nat_bottom
            sec_add = min(extra_l * 0.2, 10.0) if n_sup_cards > 0 else 0.0
            sup_buf_sec_gap += sec_add
            sup_card_h, sup_card_gap = _fit_cards_to_target(
                total_left_cards, sup_card_h, sup_card_gap,
                max_h=56.0, max_gap=12.0,
                base_bottom=left_nat_bottom + sec_add,
                target_bottom=target_side_bottom,
            )
            buf_gap = sup_card_gap
    sup_others_h = sup_card_h

    # Harmonize Right column spacing toward target_side_bottom
    if right_nat_bottom < target_side_bottom and n_cus_cards >= 2:
        cus_card_h, cus_card_gap = _fit_cards_to_target(
            n_cus_cards, cus_card_h, cus_card_gap,
            max_h=64.0 if n_cus_cards >= 3 else 62.0,
            max_gap=24.0 if n_cus_cards >= 4 else (18.0 if n_cus_cards == 3 else 14.0),
            base_bottom=right_nat_bottom,
            target_bottom=target_side_bottom,
        )
    cus_others_h = cus_card_h

    # Keep Center Hub at its fixed natural size and spacing (no stretching)
    hub_bottom = center_nat_bottom
    sal_y0 = start_y + banner_h + gap_banner_sal
    pur_y0 = sal_y0 + sal_h + gap_sal_pur
    net_y0 = pur_y0 + pur_h + gap_pur_net
    share_y0 = net_y0 + net_h + gap_net_share
    tbl_y0 = share_y0 + share_h + gap_share_tbl
    vat_y0 = (tbl_y0 + tbl_h + gap_tbl_vat) if display_years else (share_y0 + share_h + gap_tbl_vat)

    left_actual_bottom = start_y + (
        (n_sup_cards * sup_card_h + max(0, n_sup_cards - 1) * sup_card_gap)
        if n_sup_cards > 0
        else (80.0 if not has_buffers else 0.0)
    ) + (
        (sup_buf_sec_gap + buf_hdr_h + buf_hdr_gap
         + n_buf_cards * sup_card_h + max(0, n_buf_cards - 1) * buf_gap
         + buf_tot_gap + buf_tot_h)
        if has_buffers else 0.0
    )
    right_actual_bottom = start_y + (
        (n_cus_cards * cus_card_h + max(0, n_cus_cards - 1) * cus_card_gap)
        if n_cus_cards > 0
        else 80.0
    )
    content_bottom = max(left_actual_bottom, right_actual_bottom, hub_bottom)
    page_h = max(540.0, content_bottom + 46.0)

    doc = pymupdf.open()
    page = doc.new_page(width=842, height=page_h)  # A4 Landscape width, dynamic height
    fonts = _FontRegistry(page)

    # Palette
    bg_page = _rgb("#F1F5F9")
    navy = _rgb("#0F172A")
    slate_dark = _rgb("#1E293B")
    white = _rgb("#FFFFFF")
    blue_hex, blue_title_hex, blue_soft, blue_border = "#2563EB", "#1E40AF", "#EFF6FF", "#93C5FD"
    green_hex, green_title_hex, green_soft, green_border = "#059669", "#065F46", "#ECFDF5", "#6EE7B7"
    blue_rgb = _rgb(blue_hex)
    green_rgb = _rgb(green_hex)

    # Full page background
    page.draw_rect(page.rect, color=None, fill=bg_page)

    # --- HEADER BANNER ---
    header_rect = pymupdf.Rect(0, 0, 842, 52)
    page.draw_rect(header_rect, color=None, fill=navy)
    page.draw_rect(pymupdf.Rect(0, 50, 842, 52), color=None, fill=_rgb("#0284C7"))

    _draw_text(
        page,
        pymupdf.Rect(28, 7, 560, 31),
        "PURCHASE & SALE FLOWCHART SUMMARY",
        fontsize=13.5,
        fontfamily=fonts.bold_name,
        color_hex="#FFFFFF",
        align="left",
        bold=True,
    )

    years_str = ", ".join(str(y) for y in summary["years"]) if summary["years"] else "All Periods"
    subtitle = f"{_truncate(summary['company_title'], 100)}   •   Period: {years_str}"
    _draw_text(
        page,
        pymupdf.Rect(28, 28, 620, 48),
        subtitle,
        fontsize=8.4,
        fontfamily=fonts.pick(subtitle),
        color_hex="#E2E8F0",
        align="left",
    )

    sup_label_n = len(pur["top5"]) if pur["top5"] else sup_top_n
    buf_label_n = len(buffers)
    cus_label_n = len(sal["top5"]) if sal["top5"] else cus_top_n

    gen_date = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d")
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
        top_badge_size = 9.0
    _draw_text(
        page,
        pymupdf.Rect(560, 9, 814, 28),
        top_badge,
        fontsize=top_badge_size,
        fontfamily=fonts.bold_name,
        color_hex="#38BDF8",
        align="right",
        bold=True,
    )
    _draw_text(
        page,
        pymupdf.Rect(560, 28, 814, 46),
        f"Generated: {gen_date}",
        fontsize=7.6,
        fontfamily=fonts.reg_name,
        color_hex="#CBD5E1",
        align="right",
    )

    # --- COLUMN HEADERS ---
    left_x0, left_x1 = 24, 266
    mid_x0, mid_x1 = 316, 526
    right_x0, right_x1 = 576, 818
    col_hdr_y0, col_hdr_y1 = 62, 84

    # Left column header
    page.draw_rect(
        pymupdf.Rect(left_x0, col_hdr_y0, left_x1, col_hdr_y1),
        color=_rgb(blue_border),
        fill=_rgb("#DBEAFE"),
        width=0.95,
        radius=0.15,
    )
    _draw_text(
        page,
        pymupdf.Rect(left_x0 + 8, col_hdr_y0 + 4, left_x1 - 8, col_hdr_y1),
        f"TOP {sup_label_n} SUPPLIERS (PURCHASE)",
        fontsize=8.6,
        fontfamily=fonts.bold_name,
        color_hex=blue_title_hex,
        align="center",
        bold=True,
    )

    # Center column header
    page.draw_rect(
        pymupdf.Rect(mid_x0, col_hdr_y0, mid_x1, col_hdr_y1),
        color=slate_dark,
        fill=slate_dark,
        width=0.95,
        radius=0.15,
    )
    _draw_text(
        page,
        pymupdf.Rect(mid_x0 + 8, col_hdr_y0 + 4, mid_x1 - 8, col_hdr_y1),
        "COMPANY SUMMARY",
        fontsize=8.6,
        fontfamily=fonts.bold_name,
        color_hex="#FFFFFF",
        align="center",
        bold=True,
    )

    # Right column header
    page.draw_rect(
        pymupdf.Rect(right_x0, col_hdr_y0, right_x1, col_hdr_y1),
        color=_rgb(green_border),
        fill=_rgb("#D1FAE5"),
        width=0.95,
        radius=0.15,
    )
    _draw_text(
        page,
        pymupdf.Rect(right_x0 + 8, col_hdr_y0 + 4, right_x1 - 8, col_hdr_y1),
        f"TOP {cus_label_n} CUSTOMERS (SALE)",
        fontsize=8.6,
        fontfamily=fonts.bold_name,
        color_hex=green_title_hex,
        align="center",
        bold=True,
    )

    # --- CENTER COMPANY HUB ---
    hub_rect = pymupdf.Rect(mid_x0, start_y, mid_x1, hub_bottom)
    page.draw_rect(
        pymupdf.Rect(hub_rect.x0 + 1.5, hub_rect.y0 + 1.8, hub_rect.x1 + 1.5, hub_rect.y1 + 1.8),
        color=None,
        fill=_rgb("#E2E8F0"),
        radius=0.05,
    )
    page.draw_rect(hub_rect, color=_rgb("#CBD5E1"), fill=white, width=1.1, radius=0.05)

    # Hub top banner (taller to fit full company name)
    hub_banner = pymupdf.Rect(mid_x0, start_y, mid_x1, start_y + banner_h)
    page.draw_rect(hub_banner, color=None, fill=slate_dark, radius=0.05)
    # Square off bottom corners of banner
    page.draw_rect(pymupdf.Rect(mid_x0, start_y + banner_h - 14, mid_x1, start_y + banner_h), color=None, fill=slate_dark)

    comp_label = summary["company_title"]  # full name, no truncation
    comp_tin = summary.get("company_tin", "")
    if comp_tin:
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, start_y + 3, mid_x1 - 8, start_y + 30),
            comp_label,
            fontsize=8.6,
            fontfamily=fonts.pick(comp_label, bold=True),
            color_hex="#FFFFFF",
            align="center",
            bold=True,
        )
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, start_y + 29, mid_x1 - 8, start_y + 43),
            f"TIN: {comp_tin}",
            fontsize=7.6,
            fontfamily=fonts.bold_name,
            color_hex="#38BDF8",
            align="center",
            bold=True,
        )
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, start_y + 43, mid_x1 - 8, start_y + 56),
            f"Period: {years_str}",
            fontsize=7.4,
            fontfamily=fonts.reg_name,
            color_hex="#CBD5E1",
            align="center",
        )
    else:
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, start_y + 5, mid_x1 - 8, start_y + 42),
            comp_label,
            fontsize=9,
            fontfamily=fonts.pick(comp_label, bold=True),
            color_hex="#FFFFFF",
            align="center",
            bold=True,
        )
        _draw_text(
            page,
            pymupdf.Rect(mid_x0 + 8, start_y + 42, mid_x1 - 8, start_y + 57),
            f"Period: {years_str}",
            fontsize=8,
            fontfamily=fonts.reg_name,
            color_hex="#CBD5E1",
            align="center",
        )

    # Metric 1 (TOP): Total Sale (Outflow)
    sal_box = pymupdf.Rect(mid_x0 + 12, sal_y0, mid_x1 - 12, sal_y0 + sal_h)
    page.draw_rect(sal_box, color=_rgb(green_border), fill=_rgb(green_soft), width=0.9, radius=0.1)
    page.draw_rect(pymupdf.Rect(sal_box.x0 + 0.6, sal_box.y0 + 6, sal_box.x0 + 3.0, sal_box.y1 - 6), color=None, fill=green_rgb, radius=0.4)
    _draw_text(
        page,
        pymupdf.Rect(sal_box.x0 + 10, sal_box.y0 + 6, sal_box.x1 - 10, sal_box.y0 + 20),
        "TOTAL SALE (OUTFLOW)",
        fontsize=7.4,
        fontfamily=fonts.bold_name,
        color_hex=green_title_hex,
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
        color_hex="#475569",
        align="left",
    )

    # Metric 2 (MIDDLE): Total Purchase (Inflow)
    pur_box = pymupdf.Rect(mid_x0 + 12, pur_y0, mid_x1 - 12, pur_y0 + pur_h)
    page.draw_rect(pur_box, color=_rgb(blue_border), fill=_rgb(blue_soft), width=0.9, radius=0.1)
    page.draw_rect(pymupdf.Rect(pur_box.x0 + 0.6, pur_box.y0 + 6, pur_box.x0 + 3.0, pur_box.y1 - 6), color=None, fill=blue_rgb, radius=0.4)
    _draw_text(
        page,
        pymupdf.Rect(pur_box.x0 + 10, pur_box.y0 + 6, pur_box.x1 - 10, pur_box.y0 + 20),
        "TOTAL PURCHASE (INFLOW)",
        fontsize=7.4,
        fontfamily=fonts.bold_name,
        color_hex=blue_title_hex,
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
        color_hex="#475569",
        align="left",
    )

    # Metric 3: Net Difference (Indigo when >= 0, Rose-Red when negative)
    net_val = summary["net_amount"]
    if net_val >= 0:
        net_accent_hex = "#4338CA"
        net_value_hex = "#312E81"
        net_bg = _rgb("#EEF2FF")
        net_border = _rgb("#A5B4FC")
    else:
        net_accent_hex = "#B91C1C"
        net_value_hex = "#7F1D1D"
        net_bg = _rgb("#FFF1F2")
        net_border = _rgb("#FDA4AF")

    net_box = pymupdf.Rect(mid_x0 + 12, net_y0, mid_x1 - 12, net_y0 + net_h)
    page.draw_rect(net_box, color=net_border, fill=net_bg, width=0.9, radius=0.1)
    page.draw_rect(pymupdf.Rect(net_box.x0 + 0.6, net_box.y0 + 5, net_box.x0 + 3.0, net_box.y1 - 5), color=None, fill=_rgb(net_accent_hex), radius=0.4)
    _draw_text(
        page,
        pymupdf.Rect(net_box.x0 + 10, net_box.y0 + 5, net_box.x0 + 124, net_box.y0 + 19),
        "NET BALANCE (SALE - PURCHASE)",
        fontsize=6.1,
        fontfamily=fonts.bold_name,
        color_hex="#475569",
        align="left",
        bold=True,
    )
    margin_pct = (net_val / sal["total_amount"] * 100.0) if sal["total_amount"] > 0 else 0.0
    _draw_text(
        page,
        pymupdf.Rect(net_box.x0 + 120, net_box.y0 + 5, net_box.x1 - 10, net_box.y0 + 19),
        f"Margin: {margin_pct:+.1f}%",
        fontsize=6.4,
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
        color_hex=net_value_hex,
        align="left",
        bold=True,
    )

    # Top N Concentration line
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
        pymupdf.Rect(mid_x0 + 12, share_y0, mid_x1 - 12, share_y0 + share_h),
        share_label,
        fontsize=share_size,
        fontfamily=fonts.bold_name,
        color_hex="#475569",
        align="center",
        bold=True,
    )

    # Yearly Purchase & Sale Breakdown Table
    if display_years:
        tbl_box = pymupdf.Rect(mid_x0 + 12, tbl_y0, mid_x1 - 12, tbl_y0 + tbl_h)
        page.draw_rect(tbl_box, color=_rgb("#CBD5E1"), fill=_rgb("#F8FAFC"), width=0.85, radius=0.08)

        rows_html = ""
        if has_buffers:
            tbl_font = "6.0pt"
            pad = "2px 2px"
            hdr_cols = (
                f'<th style="text-align:left;padding:{pad};">Year</th>'
                f'<th style="text-align:right;padding:{pad};">Purchase (Inc.Buf)</th>'
                f'<th style="text-align:right;padding:{pad};color:#DC2626;">Buffer</th>'
                f'<th style="text-align:right;padding:{pad};">Sale</th>'
            )
            for yr_row in display_years:
                rows_html += (
                    f'<tr>'
                    f'<td style="padding:{pad};font-weight:bold;color:#0F172A;border-top:1px solid #E2E8F0;">{yr_row["year"]}</td>'
                    f'<td style="padding:{pad};text-align:right;color:{blue_title_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["purchase"])}</td>'
                    f'<td style="padding:{pad};text-align:right;color:#B91C1C;border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row.get("buffer", 0.0))}</td>'
                    f'<td style="padding:{pad};text-align:right;color:{green_title_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["sale"])}</td>'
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
                    f'<td style="padding:{pad};text-align:right;color:{blue_title_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["purchase"])}</td>'
                    f'<td style="padding:{pad};text-align:right;color:{green_title_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(yr_row["sale"])}</td>'
                    f'</tr>'
                )

        tbl_html = (
            f"<style>{BASE_FONT_CSS}</style>"
            f'<div style="font-family:\'{fonts.reg_name}\',\'UIReg\',sans-serif;font-size:6.8pt;margin:0;padding:0;">'
            f'<div style="font-family:\'{fonts.bold_name}\',\'UIBold\',sans-serif;font-weight:bold;font-size:6.8pt;'
            f'color:#334155;margin-bottom:4px;letter-spacing:0.3px;">ANNUAL SUMMARY BY YEAR</div>'
            f'<table style="width:100%;border-collapse:collapse;font-size:{tbl_font};">'
            f'<thead><tr style="color:#475569;font-weight:bold;">{hdr_cols}</tr></thead>'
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
    page.draw_rect(vat_box, color=_rgb("#CBD5E1"), fill=_rgb("#F8FAFC"), width=0.85, radius=0.08)

    out_vat = sal.get("total_vat", 0.0)
    in_vat = pur.get("total_vat", 0.0)
    buf_vat = pur.get("buffer_vat", 0.0)
    net_vat = out_vat - in_vat

    vat_rows_html = (
        f'<tr>'
        f'<td style="padding:1.5px 2px;color:#334155;border-top:1px solid #E2E8F0;">Output VAT (Sale)</td>'
        f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:{green_title_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(out_vat)} ({_fmt_usd_short(out_vat)})</td>'
        f'</tr>'
        f'<tr>'
        f'<td style="padding:1.5px 2px;color:#334155;border-top:1px solid #E2E8F0;">Input VAT (Purchase)</td>'
        f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:{blue_title_hex};border-top:1px solid #E2E8F0;">{_fmt_amount(in_vat)} ({_fmt_usd_short(in_vat)})</td>'
        f'</tr>'
    )
    if has_buffers:
        vat_rows_html += (
            f'<tr>'
            f'<td style="padding:1.5px 2px;color:#B91C1C;font-weight:bold;border-top:1px solid #E2E8F0;">Buffer VAT Risk</td>'
            f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:#B91C1C;border-top:1px solid #E2E8F0;">{_fmt_amount(buf_vat)} ({_fmt_usd_short(buf_vat)})</td>'
            f'</tr>'
        )
    net_vat_color = green_title_hex if net_vat >= 0 else "#B91C1C"
    vat_rows_html += (
        f'<tr>'
        f'<td style="padding:1.5px 2px;font-weight:bold;color:#0F172A;border-top:1px solid #CBD5E1;">Net VAT (Out - In)</td>'
        f'<td style="padding:1.5px 2px;text-align:right;font-weight:bold;color:{net_vat_color};border-top:1px solid #CBD5E1;">{_fmt_amount(net_vat)} ({_fmt_usd_short(net_vat)})</td>'
        f'</tr>'
    )

    vat_html = (
        f"<style>{BASE_FONT_CSS}</style>"
        f'<div style="font-family:\'{fonts.reg_name}\',\'UIReg\',sans-serif;font-size:6.3pt;margin:0;padding:0;">'
        f'<div style="font-family:\'{fonts.bold_name}\',\'UIBold\',sans-serif;font-weight:bold;font-size:6.6pt;'
        f'color:#334155;margin-bottom:3px;letter-spacing:0.3px;">VAT SUMMARY (OUTPUT vs INPUT)</div>'
        f'<table style="width:100%;border-collapse:collapse;font-size:6.2pt;">'
        f'<tbody>{vat_rows_html}</tbody>'
        f'</table></div>'
    )
    page.insert_htmlbox(
        pymupdf.Rect(vat_box.x0 + 6, vat_box.y0 + 5, vat_box.x1 - 6, vat_box.y1 - 4),
        vat_html,
        archive=FONT_ARCHIVE,
    )

    # --- LEFT SIDE: TOP 5 SUPPLIERS + FLOW ARROWS ---
    red_hex = "#DC2626"
    red_title_hex = "#991B1B"
    red_soft = "#FEF2F2"
    red_border_hex = "#FCA5A5"
    red_rgb = _rgb(red_hex)

    # Target Y coordinates aligned dynamically to Total Purchase & Total Sale boxes
    if has_buffers:
        pur_arrow_y = pur_box.y0 + pur_h * 0.34
        buf_arrow_y = pur_box.y0 + pur_h * 0.68
    else:
        pur_arrow_y = (pur_box.y0 + pur_box.y1) / 2.0
        buf_arrow_y = pur_arrow_y
    sal_arrow_y = (sal_box.y0 + sal_box.y1) / 2.0

    cur_y = start_y
    if pur["top5"]:
        pur_ys = []
        for idx, item in enumerate(pur["top5"]):
            rect = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + sup_card_h)
            _draw_entity_card(
                page, fonts, rect, item, blue_hex, blue_soft, blue_border,
                title_hex=blue_title_hex, name_hex="#000000",
            )
            pur_ys.append(cur_y + sup_card_h / 2)
            cur_y += sup_card_h + (sup_card_gap if idx < len(pur["top5"]) - 1 else 0.0)

        if pur["others_count"] > 0:
            cur_y += sup_card_gap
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
            _draw_entity_card(
                page, fonts, orect, other_sup_item, blue_hex, blue_soft, blue_border,
                title_hex=blue_title_hex, name_hex="#000000", is_others=True,
            )
            pur_ys.append(cur_y + sup_others_h / 2)
            cur_y += sup_others_h

        _draw_converging_bus(
            page, left_x1 + 1.2, pur_ys, mid_x0 - 0.5, pur_arrow_y, blue_rgb, width=1.6, bus_ratio=0.35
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
        cur_y += sup_buf_sec_gap
        buf_hdr = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + buf_hdr_h)
        page.draw_rect(buf_hdr, color=_rgb("#B91C1C"), fill=_rgb("#B91C1C"), width=0.9, radius=0.15)
        # Draw crisp vector warning icon so no external symbol font is needed
        warn_cx = buf_hdr.x0 + 70
        warn_cy = buf_hdr.y0 + 12.2
        warn_pts = [
            pymupdf.Point(warn_cx, warn_cy - 5.2),
            pymupdf.Point(warn_cx - 5.5, warn_cy + 4.4),
            pymupdf.Point(warn_cx + 5.5, warn_cy + 4.4),
            pymupdf.Point(warn_cx, warn_cy - 5.2),
        ]
        page.draw_polyline(warn_pts, color=white, fill=_rgb("#FACC15"), width=0.9)
        page.draw_line(
            pymupdf.Point(warn_cx, warn_cy - 2.3),
            pymupdf.Point(warn_cx, warn_cy + 1.1),
            color=_rgb("#7F1D1D"),
            width=1.2,
        )
        page.draw_circle(pymupdf.Point(warn_cx, warn_cy + 2.8), 0.7, color=_rgb("#7F1D1D"), fill=_rgb("#7F1D1D"))
        _draw_text(
            page,
            pymupdf.Rect(buf_hdr.x0 + 16, buf_hdr.y0 + 5, buf_hdr.x1 - 4, buf_hdr.y1),
            f"TOP {buf_label_n} BUFFERS",
            fontsize=8.6,
            fontfamily=fonts.bold_name,
            color_hex="#FFFFFF",
            align="center",
            bold=True,
        )
        cur_y += buf_hdr_h + buf_hdr_gap

        buf_ys = []
        for b_i, buf in enumerate(buffers):
            brect = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + sup_card_h)
            _draw_entity_card(page, fonts, brect, buf, red_hex, red_soft, red_border_hex, title_hex=red_title_hex)
            buf_ys.append(cur_y + sup_card_h / 2)
            cur_y += sup_card_h + (buf_gap if b_i < len(buffers) - 1 else 0.0)

        if pur.get("buffers_others_count", 0) > 0:
            if buffers:
                cur_y += buf_gap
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
            _draw_entity_card(
                page, fonts, borect, other_buf_item, red_hex, red_soft, red_border_hex,
                title_hex=red_title_hex, is_others=True,
            )
            buf_ys.append(cur_y + sup_card_h / 2)
            cur_y += sup_card_h

        cur_y += buf_tot_gap
        buf_inv_total = pur.get("buffers_total_inv", sum(b.get("inv_count", 0) for b in buffers))
        tot_row = pymupdf.Rect(left_x0, cur_y, left_x1, cur_y + buf_tot_h)
        page.draw_rect(tot_row, color=_rgb("#DC2626"), fill=_rgb("#FEE2E2"), width=0.85, radius=0.12)
        _draw_text(
            page,
            pymupdf.Rect(tot_row.x0 + 5, tot_row.y0 + 6, tot_row.x1 - 5, tot_row.y1 - 2),
            f"Total Buffers: {_fmt_amount(pur['buffers_amount'])} ({_fmt_usd_short(pur['buffers_amount'])}) • {buf_inv_total:,} Inv • {pur['buffers_share']:.1f}%",
            fontsize=6.6,
            fontfamily=fonts.bold_name,
            color_hex=red_title_hex,
            align="center",
            bold=True,
        )
        cur_y += buf_tot_h

        # Red converging arrow to Total Purchase (only from buffer cards, not Total Buffers row)
        _draw_converging_bus(
            page, left_x1 + 1.2, buf_ys, mid_x0 - 0.5, buf_arrow_y, red_rgb, width=1.4, bus_ratio=0.68
        )

    # --- RIGHT SIDE: TOP 5 CUSTOMERS + FLOW ARROWS ---
    if sal["top5"]:
        sal_ys = []
        for idx, item in enumerate(sal["top5"]):
            y0 = start_y + idx * (cus_card_h + cus_card_gap)
            rect = pymupdf.Rect(right_x0, y0, right_x1, y0 + cus_card_h)
            _draw_entity_card(
                page, fonts, rect, item, green_hex, green_soft, green_border,
                title_hex=green_title_hex, name_hex="#000000",
            )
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
            _draw_entity_card(
                page, fonts, orect, other_cus_item, green_hex, green_soft, green_border,
                title_hex=green_title_hex, name_hex="#000000", is_others=True,
            )
            sal_ys.append(oy0 + cus_others_h / 2)

        _draw_diverging_bus(page, mid_x1 + 1.5, sal_arrow_y, right_x0 - 0.5, sal_ys, green_rgb, width=1.6)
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
    # Keep full embedded TrueType font (cmap/GSUB/GPOS intact) so all PDF viewers recognize Khmer OS Siemreap
    doc.save(pdf_stream, garbage=4, deflate=True)
    doc.close()
    pdf_stream.seek(0)
    return pdf_stream
