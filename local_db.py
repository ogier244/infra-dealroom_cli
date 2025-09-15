"""
local_db.py — SQLite-backed local storage for AssetBase CLI.
Replaces Azure SQL. All data is stored inside the user's project documents folder.
"""

import sqlite3
import struct
import uuid
import json
from pathlib import Path
from typing import List, Dict, Optional, Any
import numpy as np


def get_db_path(project_dir: Path) -> Path:
    return project_dir / "project.db"


def get_connection(project_dir: Path) -> sqlite3.Connection:
    conn = sqlite3.connect(str(get_db_path(project_dir)))
    conn.row_factory = sqlite3.Row
    return conn


def init_db(project_dir: Path) -> None:
    """Create all tables if they don't exist."""
    with get_connection(project_dir) as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS project_info (
                project_id   TEXT PRIMARY KEY,
                name         TEXT,
                country      TEXT,
                type         TEXT,
                asset_type   TEXT,
                project_type TEXT,
                stage        TEXT,
                stage_summary TEXT,
                stage_detail  TEXT,
                equity_amount REAL,
                debt_amount   REAL,
                grants_amount REAL,
                equity_raised REAL,
                debt_raised   REAL,
                grants_raised REAL,
                is_scalable   INTEGER,
                cod           TEXT,
                offtake       TEXT,
                mwh           REAL,
                grid          TEXT,
                company_headquarter TEXT,
                website       TEXT,
                fte           INTEGER,
                ceo           TEXT,
                created_at    TEXT DEFAULT (datetime('now'))
            );

            CREATE TABLE IF NOT EXISTS project_files (
                id               TEXT PRIMARY KEY,
                project_id       TEXT,
                original_filename TEXT,
                suggested_title  TEXT,
                category         TEXT,
                description      TEXT,
                keywords         TEXT,
                file_path        TEXT,
                file_type        TEXT
            );

            CREATE TABLE IF NOT EXISTS document_chunks (
                id               TEXT PRIMARY KEY,
                project_id       TEXT,
                file_id          TEXT,
                chunk_text       TEXT,
                start_idx        INTEGER,
                end_idx          INTEGER,
                embedding        BLOB,
                combined_embedding BLOB,
                chunk_title      TEXT,
                chunk_keywords   TEXT
            );

            CREATE TABLE IF NOT EXISTS project_financials (
                id         TEXT PRIMARY KEY,
                project_id TEXT,
                revenue_y1  REAL, revenue_y2  REAL, revenue_y3  REAL, revenue_y4  REAL,
                revenue_y5  REAL, revenue_y6  REAL, revenue_y7  REAL, revenue_y8  REAL,
                revenue_y9  REAL, revenue_y10 REAL,
                ebitda_y1   REAL, ebitda_y2   REAL, ebitda_y3   REAL, ebitda_y4   REAL,
                ebitda_y5   REAL, ebitda_y6   REAL, ebitda_y7   REAL, ebitda_y8   REAL,
                ebitda_y9   REAL, ebitda_y10  REAL,
                net_income_y1  REAL, net_income_y2  REAL, net_income_y3  REAL,
                net_income_y4  REAL, net_income_y5  REAL, net_income_y6  REAL,
                net_income_y7  REAL, net_income_y8  REAL, net_income_y9  REAL,
                net_income_y10 REAL,
                cash_flow_y1  REAL, cash_flow_y2  REAL, cash_flow_y3  REAL,
                cash_flow_y4  REAL, cash_flow_y5  REAL, cash_flow_y6  REAL,
                cash_flow_y7  REAL, cash_flow_y8  REAL, cash_flow_y9  REAL,
                cash_flow_y10 REAL
            );

            CREATE TABLE IF NOT EXISTS analysis_results (
                id         TEXT PRIMARY KEY,
                project_id TEXT,
                key        TEXT,
                value      TEXT
            );
        """)


# ── Serialisation helpers ──────────────────────────────────────────────────────

def serialize_vector(vector: np.ndarray) -> bytes:
    return struct.pack(f'{len(vector)}f', *vector)


def deserialize_vector(binary_data: bytes) -> np.ndarray:
    return np.array(struct.unpack(f'{len(binary_data) // 4}f', binary_data))


# ── project_info ──────────────────────────────────────────────────────────────

def save_project_info(project_dir: Path, info: Dict[str, Any]) -> str:
    """Insert or replace project info. Returns project_id."""
    project_id = info.get("project_id") or str(uuid.uuid4())
    info["project_id"] = project_id
    columns = [
        "project_id", "name", "country", "type", "asset_type", "project_type",
        "stage", "stage_summary", "stage_detail",
        "equity_amount", "debt_amount", "grants_amount",
        "equity_raised", "debt_raised", "grants_raised",
        "is_scalable", "cod", "offtake", "mwh", "grid",
        "company_headquarter", "website", "fte", "ceo",
    ]
    values = {col: info.get(col) for col in columns}
    placeholders = ", ".join(f":{c}" for c in columns)
    col_list = ", ".join(columns)
    with get_connection(project_dir) as conn:
        conn.execute(
            f"INSERT OR REPLACE INTO project_info ({col_list}) VALUES ({placeholders})",
            values
        )
    return project_id


def get_project_info(project_dir: Path, project_id: str) -> Optional[Dict]:
    with get_connection(project_dir) as conn:
        row = conn.execute(
            "SELECT * FROM project_info WHERE project_id = ?", (project_id,)
        ).fetchone()
    return dict(row) if row else None


# ── project_files ─────────────────────────────────────────────────────────────

def save_file_record(project_dir: Path, record: Dict[str, Any]) -> str:
    file_id = record.get("id") or str(uuid.uuid4())
    with get_connection(project_dir) as conn:
        conn.execute(
            """INSERT OR REPLACE INTO project_files
               (id, project_id, original_filename, suggested_title, category,
                description, keywords, file_path, file_type)
               VALUES (:id, :project_id, :original_filename, :suggested_title,
                       :category, :description, :keywords, :file_path, :file_type)""",
            {
                "id": file_id,
                "project_id": record["project_id"],
                "original_filename": record.get("original_filename", ""),
                "suggested_title": record.get("suggested_title", ""),
                "category": record.get("category", "Other"),
                "description": record.get("description", ""),
                "keywords": record.get("keywords", ""),
                "file_path": record.get("file_path", ""),
                "file_type": record.get("file_type", ""),
            }
        )
    return file_id


def get_all_files(project_dir: Path, project_id: str) -> List[Dict]:
    with get_connection(project_dir) as conn:
        rows = conn.execute(
            "SELECT * FROM project_files WHERE project_id = ?", (project_id,)
        ).fetchall()
    return [dict(r) for r in rows]


# ── document_chunks ───────────────────────────────────────────────────────────

def save_chunk(project_dir: Path, chunk_data: Dict[str, Any]) -> None:
    chunk_id = chunk_data.get("id") or str(uuid.uuid4())
    embedding = chunk_data.get("embedding")
    combined = chunk_data.get("combined_embedding")
    with get_connection(project_dir) as conn:
        conn.execute(
            """INSERT OR REPLACE INTO document_chunks
               (id, project_id, file_id, chunk_text, start_idx, end_idx,
                embedding, combined_embedding, chunk_title, chunk_keywords)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                chunk_id,
                chunk_data["project_id"],
                chunk_data.get("file_id", ""),
                chunk_data.get("chunk_text", ""),
                chunk_data.get("start_idx", 0),
                chunk_data.get("end_idx", 0),
                serialize_vector(embedding) if embedding is not None else None,
                serialize_vector(combined) if combined is not None else None,
                chunk_data.get("chunk_title", ""),
                chunk_data.get("chunk_keywords", ""),
            )
        )


def get_all_chunks_info(project_dir: Path, project_id: str) -> List[Dict]:
    """Return chunks joined with file metadata — mirrors production query."""
    with get_connection(project_dir) as conn:
        rows = conn.execute(
            """SELECT c.id, c.chunk_text, c.chunk_title, c.embedding,
                      f.original_filename
               FROM document_chunks c
               LEFT JOIN project_files f ON c.file_id = f.id
               WHERE c.project_id = ?""",
            (project_id,)
        ).fetchall()
    result = []
    for row in rows:
        d = dict(row)
        if d["embedding"]:
            d["embedding"] = d["embedding"]  # keep as raw bytes; callers deserialise
        result.append(d)
    return result


def get_chunks_by_ids(project_dir: Path, chunk_ids: List[str]) -> List[Dict]:
    if not chunk_ids:
        return []
    placeholders = ",".join("?" * len(chunk_ids))
    with get_connection(project_dir) as conn:
        rows = conn.execute(
            f"SELECT chunk_text, chunk_title FROM document_chunks WHERE id IN ({placeholders})",
            chunk_ids
        ).fetchall()
    return [dict(r) for r in rows]


# ── project_financials ────────────────────────────────────────────────────────

def _parse_year_dict(raw: Any) -> Dict[str, float]:
    """Accept either a JSON string or already-parsed dict."""
    if isinstance(raw, str):
        try:
            return json.loads(raw)
        except (json.JSONDecodeError, TypeError):
            return {}
    if isinstance(raw, dict):
        return raw
    return {}


def save_financials(project_dir: Path, project_id: str, metrics: Dict[str, Any]) -> None:
    """
    metrics keys: revenues, ebitda, net_income, cash_flow
    Each value is either a JSON string or a dict mapping year keys (Y1..Y10 or
    actual year integers) to floats.
    """
    def extract(raw, n):
        d = _parse_year_dict(raw)
        # normalise keys: might be "Y1"/"Y2" or "2024"/"2025" etc.
        vals = list(d.values())
        padded = (vals + [0.0] * n)[:n]
        return [float(v) if v is not None else 0.0 for v in padded]

    rev = extract(metrics.get("revenues", {}), 10)
    ebi = extract(metrics.get("ebitda", {}), 10)
    ni  = extract(metrics.get("net_income", {}), 10)
    cf  = extract(metrics.get("cash_flow", {}), 10)

    row = {
        "id": str(uuid.uuid4()),
        "project_id": project_id,
    }
    for i in range(1, 11):
        row[f"revenue_y{i}"]    = rev[i - 1]
        row[f"ebitda_y{i}"]     = ebi[i - 1]
        row[f"net_income_y{i}"] = ni[i - 1]
        row[f"cash_flow_y{i}"]  = cf[i - 1]

    cols = ", ".join(row.keys())
    placeholders = ", ".join(f":{k}" for k in row.keys())
    with get_connection(project_dir) as conn:
        conn.execute(
            f"INSERT OR REPLACE INTO project_financials ({cols}) VALUES ({placeholders})",
            row
        )


def get_financials(project_dir: Path, project_id: str) -> Optional[Dict]:
    with get_connection(project_dir) as conn:
        row = conn.execute(
            "SELECT * FROM project_financials WHERE project_id = ?", (project_id,)
        ).fetchone()
    if not row:
        return None
    d = dict(row)
    # Re-shape into {metric: {Y1: val, …, Y10: val}}
    result: Dict[str, Dict[str, float]] = {
        "revenues": {}, "ebitda": {}, "net_income": {}, "cash_flow": {}
    }
    for i in range(1, 11):
        result["revenues"][f"Y{i}"]    = d.get(f"revenue_y{i}", 0.0)
        result["ebitda"][f"Y{i}"]      = d.get(f"ebitda_y{i}", 0.0)
        result["net_income"][f"Y{i}"]  = d.get(f"net_income_y{i}", 0.0)
        result["cash_flow"][f"Y{i}"]   = d.get(f"cash_flow_y{i}", 0.0)
    return result


# ── analysis_results ──────────────────────────────────────────────────────────

def save_analysis_result(project_dir: Path, project_id: str, key: str, value: Any) -> None:
    with get_connection(project_dir) as conn:
        conn.execute(
            """INSERT OR REPLACE INTO analysis_results (id, project_id, key, value)
               VALUES (?, ?, ?, ?)""",
            (str(uuid.uuid4()), project_id, key, json.dumps(value))
        )


def get_analysis_results(project_dir: Path, project_id: str) -> Dict[str, Any]:
    with get_connection(project_dir) as conn:
        rows = conn.execute(
            "SELECT key, value FROM analysis_results WHERE project_id = ?",
            (project_id,)
        ).fetchall()
    return {row["key"]: json.loads(row["value"]) for row in rows}
