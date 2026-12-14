import os
from pathlib import Path
import duckdb
import pandas as pd
import streamlit as st


def _parquet_dir(data_dir: str) -> Path:
    p = Path(data_dir) / "parquet_cache"
    p.mkdir(parents=True, exist_ok=True)
    return p


@st.cache_resource(show_spinner=False)
def _get_shared_duckdb():
    """Single shared in-memory DuckDB instance; call .cursor() per query for thread-safety."""
    con = duckdb.connect(database=":memory:")
    con.execute("SET memory_limit = '600MB';")
    con.execute("SET threads = 2;")
    return con


def save_sheets_to_parquet(data_dict: dict, data_dir: str) -> int:
    """Converts every sheet DataFrame into a compressed .parquet file."""
    p_dir = _parquet_dir(data_dir)
    saved = 0
    for sheet_name, df in (data_dict or {}).items():
        if not isinstance(df, pd.DataFrame) or df.empty:
            continue
        out_path = p_dir / f"{sheet_name}.parquet"
        tmp_path = p_dir / f"{sheet_name}.parquet.tmp"
        df_clean = df.copy()
        for col in df_clean.select_dtypes(include=["object"]).columns:
            df_clean[col] = df_clean[col].astype(str)
        df_clean.to_parquet(tmp_path, index=False, compression="snappy")
        os.replace(tmp_path, out_path)
        saved += 1
    return saved


def _parquet_version(path: Path):
    if not path.exists():
        return None
    st_info = path.stat()
    return (st_info.st_mtime_ns, st_info.st_size)


@st.cache_data(show_spinner=False, max_entries=24)
def _read_parquet_cached(path_str: str, version_sig) -> pd.DataFrame:
    """Shared across ALL users (unlike session_state). Instant <0.05s read."""
    cur = _get_shared_duckdb().cursor()
    try:
        return cur.execute(f"SELECT * FROM read_parquet('{path_str}')").df()
    finally:
        cur.close()


def load_sheets_from_parquet(data_dir: str, sheet_names: tuple) -> dict:
    """Loads only the requested module sheets from Parquet with shared caching."""
    p_dir = _parquet_dir(data_dir)
    result = {}
    for name in sheet_names:
        pq_path = p_dir / f"{name}.parquet"
        ver = _parquet_version(pq_path)
        if ver is not None:
            result[name] = _read_parquet_cached(str(pq_path).replace("\\", "/"), ver)
    return result


def query_sheet_sql(data_dir: str, sheet_name: str, where_clauses: list[str] = None, limit: int = None) -> pd.DataFrame:
    """Run ultra-fast SQL filtering directly on Parquet (zero full-table RAM copy)."""
    pq_path = _parquet_dir(data_dir) / f"{sheet_name}.parquet"
    if not pq_path.exists():
        return pd.DataFrame()
    path_sql = str(pq_path).replace("\\", "/")
    sql = f"SELECT * FROM read_parquet('{path_sql}')"
    if where_clauses:
        sql += " WHERE " + " AND ".join(where_clauses)
    if limit:
        sql += f" LIMIT {int(limit)}"
    cur = _get_shared_duckdb().cursor()
    try:
        return cur.execute(sql).df()
    finally:
        cur.close()
