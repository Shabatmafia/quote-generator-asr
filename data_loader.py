"""Excel loading and validation for JotForm quote submissions.

Responsible for:
- Reading the .xlsx export
- Resolving expected columns through FIELD_ALIASES (unchanged from the
  original generate_proposal.py so existing exports keep working)
- Returning one canonical record (pd.Series) per submission row
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, List, Optional

import pandas as pd

# ---------------------------------------------------------------------------
# Expected columns. Each canonical field maps to one or more possible column
# headers found in the JotForm export. (Copied verbatim from the original
# script so behaviour is identical.)
# ---------------------------------------------------------------------------
FIELD_ALIASES = {
    "Proposal Date": ["Proposal Date"],
    "Client Name": ["Client Name"],
    "Lead Producer": ["Lead Producer", "Producer"],
    "Secondary Producer": ["Secondary Producer", "Producer Role"],
    "Named Insureds": ["Named Insureds"],
    "Street": ["Street"],
    "City": ["City"],
    "State": ["State"],
    "ZIP": ["ZIP"],
    "Driver 1 Name": ["Driver 1 Name"],
    "Driver 1 DL#": ["Driver 1 DL#"],
    "Driver 1 State": ["Driver 1 State"],
    "Driver 2 Name": ["Driver 2 Name"],
    "Driver 2 DL#": ["Driver 2 DL#"],
    "Driver 2 State": ["Driver 2 State"],
    "Vehicle 1 VIN": ["Vehicle 1 VIN"],
    "Vehicle 1 Year": ["Vehicle 1 Year"],
    "Vehicle 1 Make": ["Vehicle 1 Make"],
    "Vehicle 1 Model": ["Vehicle 1 Model"],
    "Vehicle 2 VIN": ["Vehicle 2 VIN"],
    "Vehicle 2 Year": ["Vehicle 2 Year"],
    "Vehicle 2 Make": ["Vehicle 2 Make"],
    "Vehicle 2 Model": ["Vehicle 2 Model"],
    "Expiring Carrier": ["Expiring Carrier"],
    "Current BI Limit": ["Current BI Limit"],
    "Current PD Limit": ["Current PD Limit"],
    "Current UIM Limit": ["Current UIM Limit"],
    "Current MED Limit": ["Current MED Limit"],
    "Current TE Limit": ["Current TE Limit"],
    "Current Annual Premium": ["Current Annual Premium"],
    "New Carrier": ["New Carrier"],
    "New Renewal BI Limit": ["New Renewal BI Limit", "New BI Limit"],
    "New Renewal PD Limit": ["New Renewal PD Limit", "New PD Limit"],
    "New Renewal UIM Limit": ["New Renewal UIM Limit", "New UIM Limit"],
    "New Renewal MED Limit": ["New Renewal MED Limit", "New MED Limit"],
    "New Renewal TE Limit": ["New Renewal TE Limit", "New TE Limit"],
    "New Premium": ["New Premium"],
    "A.M. Best Rating": ["A.M. Best Rating"],
    "Policy Date": ["Policy Date"],
    "LOB": ["LOB"],
    "Current PIP Limit": ["Current PIP Limit"],
    "Current Collision Deductible": ["Current Collision Deductible"],
    "Current Comp Deductible": ["Current Comp Deductible"],
    "New PIP Limit": ["New PIP Limit"],
    "New Collision Deductible": ["New Collision Deductible"],
    "New Comp Deductible": ["New Comp Deductible"],
    "Billing Method": ["Billing Method"],
}

# Optional identifying columns that JotForm exports sometimes include.
# Shown in the table if present, but never required.
OPTIONAL_ID_ALIASES = {
    "Submission Date": ["Submission Date", "Submission Date and Time", "Created At"],
    "Submission ID": ["Submission ID", "SubmissionID", "Quote ID", "ID"],
    "Company Name": ["Company Name", "Company"],
}

# Fields that must contain a value for a quote to be generated.
REQUIRED_ROW_FIELDS = ["Client Name", "Proposal Date"]


class ExcelLoadError(Exception):
    """Raised when the Excel file cannot be loaded or is invalid."""


def load_submissions(excel_path: Path) -> List[pd.Series]:
    """Read the JotForm Excel export and return one canonical record per row.

    Raises ExcelLoadError with a user-friendly message on any problem.
    """
    excel_path = Path(excel_path)

    # --- File-level validation (friendly messages only, no raw errors) ----
    if not excel_path.exists():
        raise ExcelLoadError(
            "That file could not be found.\n\nPlease try selecting it again."
        )
    if excel_path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ExcelLoadError(
            "That doesn't look like an Excel file.\n\n"
            "Please select the .xlsx file exported from JotForm."
        )

    try:
        df = pd.read_excel(excel_path, engine="openpyxl")
    except Exception as exc:  # corrupt file, password-protected, etc.
        raise ExcelLoadError(
            "This file could not be opened.\n\n"
            "Wrong file selected — please export from JotForm again."
        ) from exc

    if df.empty:
        raise ExcelLoadError(
            "This file contains no submissions.\n\n"
            "Please export from JotForm again."
        )

    # --- Column resolution (unchanged logic from the original script) ----
    resolved_columns = {}
    missing = []
    for field, aliases in FIELD_ALIASES.items():
        found = next((alias for alias in aliases if alias in df.columns), None)
        if found is None:
            missing.append(field)
        else:
            resolved_columns[field] = found
    if missing:
        # The columns don't match what the JotForm export should contain.
        raise ExcelLoadError(
            "Wrong file selected — please export from JotForm again.\n\n"
            "(This file is missing the expected quote information.)"
        )

    # Optional identifying columns (not required)
    optional_columns = {}
    for field, aliases in OPTIONAL_ID_ALIASES.items():
        found = next((alias for alias in aliases if alias in df.columns), None)
        if found is not None:
            optional_columns[field] = found

    # --- Build one canonical record per row ------------------------------
    rows: List[pd.Series] = []
    for idx in range(len(df)):
        canonical = {field: df.iloc[idx][col] for field, col in resolved_columns.items()}
        for field, col in optional_columns.items():
            canonical[field] = df.iloc[idx][col]
        rows.append(pd.Series(canonical))
    return rows


def display_value(value: Any) -> str:
    """Human-friendly rendering of a cell value for the table / preview."""
    if pd.isna(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return str(value.date())
    return str(value).strip()


def missing_required_fields(row: pd.Series) -> List[str]:
    """Return the names of required fields that are empty in this row."""
    return [f for f in REQUIRED_ROW_FIELDS if not display_value(row.get(f))]


def get_optional(row: pd.Series, field: str) -> Optional[str]:
    """Return an optional field's display value, or None if absent."""
    if field in row.index:
        return display_value(row[field])
    return None


# ---------------------------------------------------------------------------
# Auto-detection of the latest JotForm export, so the user can skip the
# file dialog entirely. Only files whose names look like the JotForm export
# are considered (we never silently open unrelated spreadsheets).
# ---------------------------------------------------------------------------
EXPORT_NAME_HINTS = ("auto_insurance_proposal", "proposal_form", "jotform")


def find_export_candidates(limit: int = 5) -> List[Path]:
    """Newest JotForm-looking .xlsx files from Downloads and Desktop."""
    candidates: List[Path] = []
    for folder in (Path.home() / "Downloads", Path.home() / "Desktop"):
        try:
            if folder.exists():
                candidates.extend(
                    p for p in folder.glob("*.xlsx")
                    if not p.name.startswith("~$")
                    and any(h in p.name.lower() for h in EXPORT_NAME_HINTS)
                )
        except Exception:
            continue  # an unreadable folder must never crash the app
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[:limit]
