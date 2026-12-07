"""Read and clean an Aconex document-register export.

The cleaning rules are the ones that matter on a real site:

* the header row is found automatically (Aconex puts title rows above it);
* duplicate rows that only differ by a ``.zip`` file are dropped;
* only the LATEST revision of each document is kept;
* every drawing is tagged with a floor, discipline, system and status code;
* a drawing that covers joined zones ("Zone-03A & 03B") counts once per zone.
"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd
import yaml


# --------------------------------------------------------------------------
# Config
# --------------------------------------------------------------------------
def load_config(path: str | Path) -> dict:
    with open(path, encoding="utf-8") as fh:
        return yaml.safe_load(fh)


# --------------------------------------------------------------------------
# Reading
# --------------------------------------------------------------------------
def _find_header_row(raw: pd.DataFrame, aliases: list[str], scan: int = 30) -> int:
    wanted = {a.strip().lower() for a in aliases}
    for i in range(min(scan, len(raw))):
        cells = {str(v).strip().lower() for v in raw.iloc[i].tolist()}
        if cells & wanted:
            return i
    raise ValueError(
        f"Could not find a header row containing any of {aliases} "
        f"in the first {scan} rows."
    )


def read_export(path: str | Path, cfg: dict) -> pd.DataFrame:
    """Read an .xlsx/.xls/.csv Aconex export and return standard columns."""
    path = Path(path)
    if path.suffix.lower() == ".csv":
        raw = pd.read_csv(path, header=None, dtype=str)
    else:
        raw = pd.read_excel(path, header=None, dtype=str)

    col_cfg = cfg["columns"]
    header_row = _find_header_row(raw, col_cfg["doc_no"])
    raw.columns = [str(c).strip() for c in raw.iloc[header_row]]
    df = raw.iloc[header_row + 1:].reset_index(drop=True)

    out = pd.DataFrame()
    for key, aliases in col_cfg.items():
        match = next((a for a in aliases if a in df.columns), None)
        if match is None:
            if key in ("doc_no", "title", "status"):
                raise ValueError(f"Required column '{key}' not found. Tried: {aliases}")
            out[key] = ""
        else:
            out[key] = df[match].fillna("").astype(str).str.strip()

    return out[out["doc_no"] != ""].reset_index(drop=True)


# --------------------------------------------------------------------------
# Cleaning
# --------------------------------------------------------------------------
def _rev_key(rev: str) -> tuple[int, str]:
    """Sortable key for revisions like 'Rev-02', '02', 'C01', 'B'."""
    nums = re.findall(r"\d+", rev or "")
    return (int(nums[-1]) if nums else -1, (rev or "").upper())


def drop_zip_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    """Drop .zip rows that duplicate a real drawing (same doc + revision)."""
    df = df.copy()
    df["_is_zip"] = df["file"].str.lower().str.endswith(".zip") | \
        df["doc_no"].str.lower().str.endswith(".zip")
    df["doc_no"] = df["doc_no"].str.replace(r"\.zip$", "", regex=True, flags=re.I)
    df = df.sort_values("_is_zip")  # keep the non-zip row first
    df = df.drop_duplicates(subset=["doc_no", "revision"], keep="first")
    return df.drop(columns="_is_zip")


def keep_latest_revision(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["_rk"] = df["revision"].map(_rev_key)
    df["_dt"] = pd.to_datetime(df["date"], errors="coerce", dayfirst=True)
    df = df.sort_values(["doc_no", "_rk", "_dt"])
    df = df.drop_duplicates(subset="doc_no", keep="last")
    return df.drop(columns=["_rk", "_dt"]).reset_index(drop=True)


# --------------------------------------------------------------------------
# Classification
# --------------------------------------------------------------------------
def classify_floor(title: str, doc_no: str, floors: list[dict]) -> str:
    for text in (title, doc_no):
        for fl in floors:
            if any(re.search(p, text, flags=re.I) for p in fl["patterns"]):
                return fl["code"]
    return "Unassigned"


def classify_system(title: str, disciplines: dict) -> tuple[str, str]:
    t = title.lower()
    for discipline, systems in disciplines.items():
        for s in systems:
            if any(x.lower() in t for x in s.get("exclude", [])):
                continue
            if any(k.lower() in t for k in s["keywords"]):
                return discipline, s["system"]
    return "Unassigned", "Unassigned"


def classify_status(status: str, statuses: list[dict]) -> str:
    s = status.strip()
    for st in statuses:
        if any(re.search(p, s, flags=re.I) for p in st["match"]):
            return st["code"]
    return statuses[-1]["code"]


_ZONE_RE = re.compile(r"zones?[\s\-_]*([0-9A-Z]+(?:\s*(?:&|,|and|/)\s*(?:zone[\s\-_]*)?[0-9A-Z]+)*)",
                      flags=re.I)


def zone_count(title: str) -> int:
    """'Zone-03A & 03B' -> 2, 'Zone-01' -> 1, no zone -> 1."""
    m = _ZONE_RE.search(title)
    if not m:
        return 1
    parts = re.split(r"\s*(?:&|,|\band\b|/)\s*", m.group(1), flags=re.I)
    return max(1, len([p for p in parts if p.strip()]))


# --------------------------------------------------------------------------
# Pipeline
# --------------------------------------------------------------------------
def build_register(path: str | Path, cfg: dict) -> pd.DataFrame:
    """Read -> de-duplicate -> latest revision -> classify. One row per drawing."""
    df = read_export(path, cfg)
    df = drop_zip_duplicates(df)
    df = keep_latest_revision(df)

    df["floor"] = [classify_floor(t, d, cfg["floors"]) for t, d in zip(df["title"], df["doc_no"])]
    ds = [classify_system(t, cfg["disciplines"]) for t in df["title"]]
    df["discipline"] = [d for d, _ in ds]
    df["system"] = [s for _, s in ds]
    df["status_code"] = [classify_status(s, cfg["statuses"]) for s in df["status"]]
    df["items"] = [zone_count(t) for t in df["title"]] if cfg.get("count_joined_zones", True) else 1
    return df
