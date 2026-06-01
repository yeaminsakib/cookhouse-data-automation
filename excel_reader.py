"""
excel_reader.py
Reads CSV file with columns: Time, Name, UserID
All other columns are ignored.
"""

import logging
from pathlib import Path
from typing import Optional

import pandas as pd

logger = logging.getLogger(__name__)

REQUIRED_COLUMNS = {"Time", "Name", "UserID"}


class ExcelReadError(Exception):
    pass


def read_employee_data(filepath: str) -> list[dict]:
    path = Path(filepath)
    if not path.exists():
        raise ExcelReadError(f"File not found: {filepath}")
    if path.suffix.lower() != ".csv":
        raise ExcelReadError(f"File must be a .csv file, got: {path.suffix}")

    logger.info(f"Reading CSV file: {filepath}")

    try:
        df = pd.read_csv(filepath, dtype=str, encoding="utf-8")
    except UnicodeDecodeError:
        try:
            df = pd.read_csv(filepath, dtype=str, encoding="cp1252")
        except Exception as e:
            raise ExcelReadError(f"Failed to read CSV: {e}") from e
    except Exception as e:
        raise ExcelReadError(f"Failed to read CSV: {e}") from e

    # Normalise column names
    df.columns = [str(c).strip() for c in df.columns]

    # Check required columns exist
    missing = REQUIRED_COLUMNS - set(df.columns)
    if missing:
        raise ExcelReadError(
            f"Missing required columns: {missing}\n"
            f"Found columns: {list(df.columns)}\n"
            f"Required columns: Time, Name, UserID"
        )

    # Keep ONLY Time, Name, UserID — drop everything else
    df = df[["Time", "Name", "UserID"]].copy()

    # Strip whitespace
    for col in ["Time", "Name", "UserID"]:
        df[col] = df[col].astype(str).str.strip()

    # Drop fully empty rows
    df.dropna(how="all", inplace=True)

    # Drop rows where any required field is empty or nan
    before = len(df)
    mask = df.isin(["", "nan", "None", "NaN", "none"]).any(axis=1)
    df = df[~mask]
    dropped = before - len(df)
    if dropped:
        logger.warning(f"Dropped {dropped} row(s) with missing values.")

    if df.empty:
        raise ExcelReadError("No valid data rows found after filtering.")

    records = df.to_dict(orient="records")
    logger.info(f"Loaded {len(records)} valid records.")
    return records


def validate_row(row: dict) -> tuple[bool, Optional[str]]:
    for col in ["Time", "Name", "UserID"]:
        val = str(row.get(col, "")).strip()
        if not val or val.lower() in ("nan", "none"):
            return False, f"Missing value for '{col}'"
    return True, None
