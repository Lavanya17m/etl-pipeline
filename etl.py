"""Config-driven ETL: many sources -> pandas -> DuckDB."""
import io
import json
import logging
import os
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

import duckdb
import pandas as pd
import requests
import yaml

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("etl")

DB_PATH = os.getenv("DB_PATH", "warehouse.duckdb")


# ---------- Extract ----------
def fetch_bytes(location: str, headers: dict | None = None) -> bytes:
    if location.startswith(("http://", "https://")):
        headers = {k: os.path.expandvars(str(v)) for k, v in (headers or {}).items()}
        r = requests.get(location, headers=headers, timeout=60)
        r.raise_for_status()
        return r.content
    return Path(location).read_bytes()


def read_json(raw: bytes, opts: dict) -> pd.DataFrame:
    opts = dict(opts)
    data = json.loads(raw)
    for key in filter(None, opts.pop("path", "").split(".")):
        data = data[key]
    return pd.json_normalize(data, **opts)


READERS = {
    "csv": lambda raw, o: pd.read_csv(io.BytesIO(raw), **o),
    "excel": lambda raw, o: pd.read_excel(io.BytesIO(raw), **o),
    "parquet": lambda raw, o: pd.read_parquet(io.BytesIO(raw), **o),
    "json": read_json,
}


def extract(cfg: dict) -> pd.DataFrame:
    raw = fetch_bytes(cfg["location"], cfg.get("headers"))
    return READERS[cfg["type"]](raw, cfg.get("options", {}))


# ---------- Transform ----------
def transform(df: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    df = df.copy()
    df.columns = (
        df.columns.astype(str).str.strip().str.lower()
        .str.replace(r"[^0-9a-z]+", "_", regex=True).str.strip("_")
    )
    df = df.dropna(how="all")
    for col in df.select_dtypes(include=["object", "string"]):
        df[col] = df[col].map(lambda v: v.strip() if isinstance(v, str) else v)
    for col in cfg.get("date_columns", []):
        df[col] = pd.to_datetime(df[col], errors="coerce")
    df = df.drop_duplicates()
    df["_source"] = cfg["name"]
    df["_loaded_at"] = datetime.now(timezone.utc)
    return df


# ---------- Load ----------
def load(con: duckdb.DuckDBPyConnection, df: pd.DataFrame, cfg: dict) -> None:
    table = re.sub(r"\W+", "_", cfg["name"]).lower()
    con.register("df_view", df)
    if cfg.get("mode", "replace") == "append":
        con.execute(f'CREATE TABLE IF NOT EXISTS "{table}" AS SELECT * FROM df_view WHERE 1=0')
        con.execute(f'INSERT INTO "{table}" SELECT * FROM df_view')
    else:
        con.execute(f'CREATE OR REPLACE TABLE "{table}" AS SELECT * FROM df_view')
    con.unregister("df_view")


def main(config_path: str = "sources.yaml") -> int:
    sources = yaml.safe_load(Path(config_path).read_text())["sources"]
    con = duckdb.connect(DB_PATH)
    failures = []
    for cfg in sources:
        try:
            df = transform(extract(cfg), cfg)
            load(con, df, cfg)
            log.info("OK   %-25s %6d rows", cfg["name"], len(df))
        except Exception as e:  # one bad source shouldn't stop the other 19
            log.error("FAIL %-25s %s", cfg["name"], e)
            failures.append(cfg["name"])
    con.close()
    log.info("Done: %d/%d succeeded", len(sources) - len(failures), len(sources))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main(*sys.argv[1:]))
