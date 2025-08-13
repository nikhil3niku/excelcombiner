from __future__ import annotations

import io
import re
from dataclasses import dataclass
from typing import Dict, Iterable, List, Optional, Tuple

import numpy as np
import pandas as pd
from rapidfuzz import fuzz, process as rf_process


TARGET_COLUMNS = [
    "GSTIN_of_supplier",
    "Trade_Legal_name",
    "Document_Number",
    "Document_Date",
    "Document_Value",
    "Taxable_Value",
    "Integrated_Tax",
    "Central_Tax",
    "State_UT_Tax",
    "Cess",
]

COLUMN_SYNONYMS: Dict[str, List[str]] = {
    "GSTIN_of_supplier": [
        "gstin_of_supplier","gstin","supplier_gstin","supplier gstin","gstin no","gst no",
        "supplier gst no","party gstin","vendor gstin","gst number","gstin number"
    ],
    "Trade_Legal_name": [
        "trade_legal_name","trade name","legal name","supplier name","party name","vendor name",
        "name of supplier","counterparty","seller name","customer name"
    ],
    "Document_Number": [
        "document_number","invoice number","inv number","inv no","invoice no","doc no","bill no",
        "voucher no","voucher number","ref no","reference no","document no","doc number"
    ],
    "Document_Date": [
        "document_date","invoice date","bill date","date","voucher date","doc date","document dt",
        "posting date","posting dt"
    ],
    "Document_Value": [
        "document_value","invoice value","invoice amount","total invoice value","bill amount",
        "gross amount","total amount","total value","grand total","amount with tax","invoice total"
    ],
    "Taxable_Value": [
        "taxable_value","taxable amount","assessable value","net value","value before tax",
        "basic value","taxable base","taxable"
    ],
    "Integrated_Tax": [
        "integrated_tax","igst","igst amount","igst amt"
    ],
    "Central_Tax": [
        "central_tax","cgst","cgst amount","cgst amt"
    ],
    "State_UT_Tax": [
        "state_ut_tax","sgst","utgst","sgst amount","utgst amount","sgst amt","utgst amt","state tax","ut tax"
    ],
    "Cess": [
        "cess","cess amount","cess amt","compensation cess"
    ],
}

NOTE_HINT_COLNAMES = [
    "document_type","doc type","note type","voucher type","type","doctype","reason","remarks"
]

@dataclass
class ProcessConfig:
    make_debit_and_credit_negative: bool = True
    fuzzy_match_threshold: int = 80
    keep_source_sheet_column: bool = True


def _normalize_columns(columns: Iterable[str]) -> List[str]:
    return [re.sub(r"\s+", " ", str(c)).strip().lower() for c in columns]


def _find_best_match(
    source_cols: List[str], candidates: List[str], threshold: int
) -> Optional[str]:
    if not source_cols:
        return None
    match, score, _ = rf_process.extractOne(
        query="|".join(candidates), choices=source_cols, scorer=fuzz.token_set_ratio
    )
    return match if (score or 0) >= threshold else None


def _map_columns(df: pd.DataFrame, cfg: ProcessConfig) -> Tuple[pd.DataFrame, Dict[str, Optional[str]]]:
    normalized = _normalize_columns(df.columns)
    mapping: Dict[str, Optional[str]] = {}
    rename: Dict[str, str] = {}

    for target, synonyms in COLUMN_SYNONYMS.items():
        best = _find_best_match(normalized, [target.replace("_", " ")] + synonyms, cfg.fuzzy_match_threshold)
        mapping[target] = best
        if best is not None:
            original_name = df.columns[normalized.index(best)]
            rename[original_name] = target

    mapped = df.rename(columns=rename, errors="ignore")
    for target in TARGET_COLUMNS:
        if target not in mapped.columns:
            mapped[target] = np.nan

    return mapped, mapping


def _coerce_numeric(series: pd.Series) -> pd.Series:
    s = (
        series.astype(str)
        .str.replace(r"[\s]", "", regex=True)
        .str.replace(",", "", regex=False)
        .str.replace(r"[₹$]", "", regex=True)
    )
    s = s.str.replace(r"^\((.*)\)$", r"-\1", regex=True)
    return pd.to_numeric(s, errors="coerce")


def _coerce_date(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    dt = pd.to_datetime(s, errors="coerce", dayfirst=True, infer_datetime_format=True)
    return dt.dt.date


def _detect_note_sign(sheet_name: str, df: pd.DataFrame) -> int:
    text = sheet_name.lower()
    if "credit" in text or "debit" in text:
        return -1
    for col in df.columns:
        lower = str(col).lower()
        if any(key in lower for key in NOTE_HINT_COLNAMES):
            vals = df[col].astype(str).str.lower()
            if vals.str.contains("credit").any() or vals.str.contains("debit").any():
                return -1
    return 1


def process_excel(file_like: io.BytesIO | str, cfg: ProcessConfig | None = None) -> Tuple[pd.DataFrame, Dict[str, Dict[str, Optional[str]]]]:
    cfg = cfg or ProcessConfig()
    xl = pd.ExcelFile(file_like)
    combined: List[pd.DataFrame] = []
    mappings_per_sheet: Dict[str, Dict[str, Optional[str]]] = {}

    for sheet in xl.sheet_names:
        raw = xl.parse(sheet_name=sheet, dtype=str)
        if raw.empty:
            continue

        mapped, mapping = _map_columns(raw, cfg)
        mappings_per_sheet[sheet] = mapping

        cols = TARGET_COLUMNS.copy()
        if cfg.keep_source_sheet_column:
            mapped["Source_Sheet"] = sheet
            cols = cols + ["Source_Sheet"]
        df = mapped[cols]

        for num_col in ["Document_Value", "Taxable_Value", "Integrated_Tax", "Central_Tax", "State_UT_Tax", "Cess"]:
            df[num_col] = _coerce_numeric(df[num_col])

        df["Document_Date"] = _coerce_date(df["Document_Date"])

        tax_cols = ["Integrated_Tax", "Central_Tax", "State_UT_Tax", "Cess"]
        df["Total_Tax"] = df[tax_cols].sum(axis=1, skipna=True)
        missing_value = df["Document_Value"].isna()
        df.loc[missing_value, "Document_Value"] = (df.loc[missing_value, "Taxable_Value"].fillna(0) + df.loc[missing_value, "Total_Tax"].fillna(0))

        sign = _detect_note_sign(sheet, raw)
        if cfg.make_debit_and_credit_negative and sign < 0:
            for col in ["Document_Value", "Taxable_Value", "Integrated_Tax", "Central_Tax", "State_UT_Tax", "Cess", "Total_Tax"]:
                df[col] = -1 * df[col]

        combined.append(df)

    if not combined:
        return pd.DataFrame(columns=TARGET_COLUMNS + ["Total_Tax"]), mappings_per_sheet

    result = pd.concat(combined, ignore_index=True)

    final_cols = TARGET_COLUMNS + ["Total_Tax"]
    if cfg.keep_source_sheet_column and "Source_Sheet" in result.columns:
        final_cols += ["Source_Sheet"]
    result = result[final_cols]

    result = result.sort_values(by=["Document_Date", "GSTIN_of_supplier", "Document_Number"], kind="stable", na_position="last").reset_index(drop=True)
    return result, mappings_per_sheet


def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Combined") -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    return output.getvalue()