"""Quote/proposal generation engine.

All PowerPoint manipulation logic is preserved unchanged from the original
generate_proposal.py. The only structural change: instead of looping over
every row in the spreadsheet, `generate_quote()` accepts a single row and
produces a single .pptx file.
"""

from __future__ import annotations

import re
import sys
from copy import deepcopy
from pathlib import Path
from typing import Any, List, Tuple

import pandas as pd
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
TEMPLATE_FILENAME = "Proposal  PERSONAL AUTO 23mar2026.pptx"
OUTPUT_DIR_NAME = "Quotes"
SLIDE_REPLACE_LIMIT = 5


class QuoteGenerationError(Exception):
    """Raised when a quote cannot be generated (missing template, etc.)."""


def app_base_dir() -> Path:
    """Folder containing the app.

    Works both when running as a plain script and when frozen into a
    PyInstaller .exe (where __file__ points inside the bundle).
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def default_template_path() -> Path:
    """Find the template automatically — the user is never asked.

    Search order:
    1. Next to the .exe / script (lets the agency swap templates without
       rebuilding the app)
    2. Inside the PyInstaller bundle (template embedded via --add-data)
    """
    beside_app = app_base_dir() / TEMPLATE_FILENAME
    if beside_app.exists():
        return beside_app
    # sys._MEIPASS is the temp folder PyInstaller unpacks bundled data into
    bundle_dir = getattr(sys, "_MEIPASS", None)
    if bundle_dir:
        bundled = Path(bundle_dir) / TEMPLATE_FILENAME
        if bundled.exists():
            return bundled
    return beside_app  # not found; generate_quote() reports it nicely


def _desktop_dir() -> Path:
    """Locate the user's Desktop folder (Windows-API first, then fallbacks)."""
    if sys.platform == "win32":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            # CSIDL 0x10 = Desktop directory (also works with OneDrive desktops)
            ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf)
            if buf.value:
                return Path(buf.value)
        except Exception:
            pass
    candidate = Path.home() / "Desktop"
    return candidate if candidate.exists() else Path.home()


def default_output_dir() -> Path:
    """'Quotes' folder on the user's Desktop; created automatically."""
    out = _desktop_dir() / OUTPUT_DIR_NAME
    out.mkdir(parents=True, exist_ok=True)
    return out


# ---------------------------------------------------------------------------
# Value normalisation helpers (unchanged from original script)
# ---------------------------------------------------------------------------
def normalize_value(value: Any) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return str(value.date())
    return str(value).strip()


def normalize_value_or_na(value: Any) -> str:
    normalized = normalize_value(value)
    return normalized if normalized else "N/A"


def format_date_for_filename(value: Any) -> str:
    if pd.isna(value):
        return "UnknownDate"
    try:
        ts = pd.to_datetime(value)
        return ts.strftime("%Y%m%d")
    except (ValueError, TypeError):
        cleaned = re.sub(r"[^A-Za-z0-9_-]", "", str(value))
        return cleaned or "UnknownDate"


def sanitize_filename_part(value: str) -> str:
    cleaned = re.sub(r'[<>:"/|?*]', "", value)
    cleaned = re.sub(r"\s+", "_", cleaned).strip("_ ")
    return cleaned or "Client"


def get_named_insured_lines(named_insureds: str) -> List[str]:
    return [part.strip() for part in named_insureds.split(",") if part.strip()]


# ---------------------------------------------------------------------------
# Placeholder mapping (unchanged from original script)
# ---------------------------------------------------------------------------
def build_text_mapping(row: pd.Series) -> Tuple[dict, List[str], str]:
    client_name = normalize_value(row["Client Name"])
    proposal_date = normalize_value(row["Proposal Date"])
    lead_producer = normalize_value(row["Lead Producer"])
    secondary_producer = normalize_value(row["Secondary Producer"])
    if lead_producer and secondary_producer:
        producer_text = f"{lead_producer} / {secondary_producer}"
    else:
        producer_text = lead_producer or secondary_producer

    named_insureds_raw = normalize_value(row["Named Insureds"])
    named_insured_lines = get_named_insured_lines(named_insureds_raw)
    named_insureds_text = "\n".join(named_insured_lines)

    address = ", ".join(
        part for part in [
            normalize_value(row["Street"]),
            normalize_value(row["City"]),
            normalize_value(row["State"]),
            normalize_value(row["ZIP"]),
        ]
        if part
    )

    mapping = {
        "SUSAN LOMAN": client_name,
        "TEST CO #2": client_name,
        "March 21, 2026": proposal_date.upper(),
        "Lillian Wilson, Broker": producer_text.upper(),
        "Susan Loman\nRichard Loman": named_insureds_text,
        "2821 N Ocean Blvd Fort Lauderdale Florida 33308": address,
        "Expiring carrier": normalize_value(row["Expiring Carrier"]),
        "Limit - BI": normalize_value(row["Current BI Limit"]),
        "Limit - PD": normalize_value(row["Current PD Limit"]),
        "Limit - UIM": normalize_value(row["Current UIM Limit"]),
        "Limit - MED": normalize_value(row["Current MED Limit"]),
        "Limit -TE": normalize_value(row["Current TE Limit"]),
        "Limit -PIP": normalize_value(row["Current PIP Limit"]),
        "DED - Col": normalize_value(row["Current Collision Deductible"]),
        "DEC-COMP": normalize_value(row["Current Comp Deductible"]),
        "Old Prem": normalize_value(row["Current Annual Premium"]),
        "New carrier": normalize_value(row["New Carrier"]),
        "new- BI": normalize_value(row["New Renewal BI Limit"]),
        "new- PD": normalize_value(row["New Renewal PD Limit"]),
        "new - UIM": normalize_value(row["New Renewal UIM Limit"]),
        "new - MED": normalize_value(row["New Renewal MED Limit"]),
        "new-TE": normalize_value(row["New Renewal TE Limit"]),
        "new -PIP": normalize_value(row["New PIP Limit"]),
        "new - Col": normalize_value(row["New Collision Deductible"]),
        "new-COMP": normalize_value(row["New Comp Deductible"]),
        "new -prem": normalize_value(row["New Premium"]),
        "LOB": normalize_value(row["LOB"]).upper(),
        "Ambest": normalize_value(row["A.M. Best Rating"]),
        "Commercial General Liability": normalize_value(row["LOB"]).upper(),
    }

    return mapping, named_insured_lines, client_name


# ---------------------------------------------------------------------------
# PowerPoint shape/text helpers (unchanged from original script)
# ---------------------------------------------------------------------------
def iter_shapes(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes)
        else:
            yield shape


def replace_in_runs(paragraph, mapping: dict) -> None:
    for run in paragraph.runs:
        text = run.text or ""
        if not text:
            continue
        new_text = text
        for placeholder in sorted(mapping.keys(), key=len, reverse=True):
            if placeholder and placeholder in new_text:
                new_text = new_text.replace(placeholder, mapping[placeholder])
        if new_text != text:
            run.text = new_text


def set_cell_text(cell, new_text: str) -> None:
    tf = cell.text_frame
    paragraphs = list(tf.paragraphs)
    if not paragraphs:
        cell.text = new_text
        return
    first_p = paragraphs[0]
    runs = list(first_p.runs)
    if runs:
        runs[0].text = new_text
        for run in runs[1:]:
            run.text = ""
    else:
        first_p.text = new_text
    txBody = tf._txBody
    for extra in paragraphs[1:]:
        txBody.remove(extra._p)


def replace_text_on_slide(slide, mapping: dict) -> None:
    for shape in iter_shapes(slide.shapes):
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                replace_in_runs(paragraph, mapping)
        elif shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    for paragraph in cell.text_frame.paragraphs:
                        replace_in_runs(paragraph, mapping)


def fill_slide2_named_insureds_textbox(slide, insured_lines: List[str]) -> None:
    if not insured_lines:
        return
    for shape in iter_shapes(slide.shapes):
        if not shape.has_text_frame:
            continue
        tf = shape.text_frame
        has_susan = any("Susan Loman" in p.text for p in tf.paragraphs)
        has_richard = any("Richard Loman" in p.text for p in tf.paragraphs)
        if not (has_susan and has_richard):
            continue

        template_p = deepcopy(tf.paragraphs[0]._p)
        txBody = tf._txBody
        for paragraph in list(tf.paragraphs):
            txBody.remove(paragraph._p)

        a_r = qn("a:r")
        a_t = qn("a:t")
        for name in insured_lines:
            new_p = deepcopy(template_p)
            runs = new_p.findall(a_r)
            if runs:
                t_elem = runs[0].find(a_t)
                if t_elem is None:
                    t_elem = runs[0].makeelement(a_t, {})
                    runs[0].append(t_elem)
                t_elem.text = name
                for extra in runs[1:]:
                    new_p.remove(extra)
            else:
                r = new_p.makeelement(a_r, {})
                t = new_p.makeelement(a_t, {})
                t.text = name
                r.append(t)
                new_p.append(r)
            txBody.append(new_p)
        return


def fill_driver_table(slide, row_data: pd.Series) -> None:
    for shape in iter_shapes(slide.shapes):
        if not shape.has_table:
            continue
        table = shape.table
        header_text = " ".join(cell.text for cell in table.rows[0].cells)
        if "Name" not in header_text:
            continue
        if "VIN" in header_text:
            continue

        drivers = [
            (
                normalize_value(row_data["Driver 1 Name"]),
                normalize_value(row_data["Driver 1 DL#"]),
                normalize_value(row_data["Driver 1 State"]),
            ),
            (
                normalize_value_or_na(row_data["Driver 2 Name"]),
                normalize_value_or_na(row_data["Driver 2 DL#"]),
                normalize_value_or_na(row_data["Driver 2 State"]),
            ),
        ]

        for i, (name, dl, state) in enumerate(drivers, start=1):
            if i >= len(table.rows):
                break
            row = table.rows[i]
            set_cell_text(row.cells[1], name)
            set_cell_text(row.cells[2], dl)
            set_cell_text(row.cells[3], state)
        return


def fill_vehicle_table(slide, row_data: pd.Series) -> None:
    for shape in iter_shapes(slide.shapes):
        if not shape.has_table:
            continue
        table = shape.table
        header_text = " ".join(cell.text for cell in table.rows[0].cells)
        if "VIN" not in header_text:
            continue

        vehicles = [
            (
                normalize_value(row_data["Vehicle 1 VIN"]),
                normalize_value(row_data["Vehicle 1 Make"]),
                normalize_value(row_data["Vehicle 1 Model"]),
                normalize_value(row_data["Vehicle 1 Year"]),
            ),
            (
                normalize_value_or_na(row_data["Vehicle 2 VIN"]),
                normalize_value_or_na(row_data["Vehicle 2 Make"]),
                normalize_value_or_na(row_data["Vehicle 2 Model"]),
                normalize_value_or_na(row_data["Vehicle 2 Year"]),
            ),
        ]

        for i, (vin, make, model, year) in enumerate(vehicles, start=1):
            if i >= len(table.rows):
                break
            row = table.rows[i]
            set_cell_text(row.cells[1], vin)
            set_cell_text(row.cells[2], make)
            set_cell_text(row.cells[3], model)
            set_cell_text(row.cells[4], year)
        return


def fill_slide3_address_table(slide, address: str) -> None:
    if not address:
        return
    for shape in iter_shapes(slide.shapes):
        if not shape.has_table:
            continue
        table = shape.table
        for row in table.rows:
            for cell in row.cells:
                cell_text = cell.text
                if "Ocean Blvd" in cell_text or "Fort Lauderdale" in cell_text or "2821" in cell_text:
                    set_cell_text(cell, address)
                    return


def replace_slide1_title3(slide, proposal_date: str, lob: str) -> None:
    a_rPr = qn("a:rPr")
    a_t = qn("a:t")
    targets = []
    if proposal_date:
        targets.append(("March 21, 2026", proposal_date.upper()))
    if lob:
        targets.append(("Commercial General Liability", lob.upper()))
    if not targets:
        return

    for shape in iter_shapes(slide.shapes):
        if shape.name != "Title 3" or not shape.has_text_frame:
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                text = run.text or ""
                if not text:
                    continue
                applicable = [(p, v) for p, v in targets if p in text]
                if not applicable:
                    continue

                original_rPr = run._r.find(a_rPr)
                preserved_rPr = deepcopy(original_rPr) if original_rPr is not None else None

                new_text = text
                for placeholder, value in applicable:
                    new_text = new_text.replace(placeholder, value)

                t_elem = run._r.find(a_t)
                if t_elem is not None:
                    t_elem.text = new_text
                else:
                    run.text = new_text

                if preserved_rPr is not None:
                    current_rPr = run._r.find(a_rPr)
                    if current_rPr is not None:
                        run._r.remove(current_rPr)
                    run._r.insert(0, preserved_rPr)
        return


def replace_client_name_on_slide1(slide, client_name: str) -> None:
    if not client_name:
        return
    for shape in iter_shapes(slide.shapes):
        if not shape.has_text_frame:
            continue
        for paragraph in shape.text_frame.paragraphs:
            full_text = "".join(run.text or "" for run in paragraph.runs)
            if "SUSAN LOMAN" not in full_text:
                continue
            new_text = full_text.replace("SUSAN LOMAN", client_name)
            if not paragraph.runs:
                continue
            paragraph.runs[0].text = new_text
            for run in paragraph.runs[1:]:
                run.text = ""


# ---------------------------------------------------------------------------
# Output file naming (unchanged from original script)
# ---------------------------------------------------------------------------
def find_unique_output_path(base_name: str, output_dir: Path) -> Path:
    candidate = output_dir / base_name
    if not candidate.exists():
        return candidate
    stem = candidate.stem
    suffix = candidate.suffix
    index = 2
    while True:
        alternate = output_dir / f"{stem}_{index}{suffix}"
        if not alternate.exists():
            return alternate
        index += 1


def build_output_filename(proposal_date: Any, client_name: str) -> str:
    date_part = format_date_for_filename(proposal_date)
    client_part = sanitize_filename_part(client_name)
    return f"{date_part}_{client_part}.pptx"


def existing_quotes_for_row(row: pd.Series, output_dir: Path) -> List[Path]:
    """Return already-generated quote files for this row (used by the GUI
    to warn about duplicate generation)."""
    client_name = normalize_value(row["Client Name"])
    base = build_output_filename(row["Proposal Date"], client_name)
    stem = Path(base).stem
    if not output_dir.exists():
        return []
    return sorted(
        p for p in output_dir.glob(f"{stem}*.pptx")
        if p.stem == stem or re.fullmatch(re.escape(stem) + r"_\d+", p.stem)
    )


# ---------------------------------------------------------------------------
# Single-row quote generation (the original main() loop body, extracted)
# ---------------------------------------------------------------------------
def generate_quote(
    row: pd.Series,
    template_path: Path | None = None,
    output_dir: Path | None = None,
) -> Path:
    """Generate one proposal .pptx from a single submission row.

    Returns the path of the saved file. Raises QuoteGenerationError on
    failure. The slide-filling logic is identical to the original script.
    """
    template_path = Path(template_path) if template_path else default_template_path()
    output_dir = Path(output_dir) if output_dir else default_output_dir()
    output_dir.mkdir(parents=True, exist_ok=True)  # ensure output folder exists

    if not template_path.exists():
        raise QuoteGenerationError(
            "The proposal template could not be found.\n\n"
            f"Please place the file '{TEMPLATE_FILENAME}' in the same folder "
            "as this application, or contact your administrator."
        )

    try:
        mapping, named_insured_lines, client_name = build_text_mapping(row)
        prs = Presentation(template_path)

        # Walk the first SLIDE_REPLACE_LIMIT slides and apply replacements
        for slide_index, slide in enumerate(prs.slides, start=1):
            if slide_index > SLIDE_REPLACE_LIMIT:
                break

            if slide_index == 1:
                # Slide 1 needs formatting-preserving replacement of the
                # client name, date and LOB, so those keys are excluded from
                # the generic mapping pass.
                replace_client_name_on_slide1(slide, client_name)
                replace_slide1_title3(
                    slide,
                    normalize_value(row["Proposal Date"]),
                    normalize_value(row["LOB"]),
                )
                excluded = {
                    "SUSAN LOMAN",
                    "TEST CO #2",
                    "March 21, 2026",
                    "Commercial General Liability",
                }
                slide_mapping = {k: v for k, v in mapping.items() if k not in excluded}
                replace_text_on_slide(slide, slide_mapping)
                continue

            if slide_index == 2:
                fill_slide2_named_insureds_textbox(slide, named_insured_lines)

            if slide_index == 3:
                fill_driver_table(slide, row)
                fill_vehicle_table(slide, row)
                fill_slide3_address_table(
                    slide, mapping["2821 N Ocean Blvd Fort Lauderdale Florida 33308"]
                )

            replace_text_on_slide(slide, mapping)

        output_filename = build_output_filename(row["Proposal Date"], client_name)
        output_path = find_unique_output_path(output_filename, output_dir)
        prs.save(output_path)
        return output_path
    except QuoteGenerationError:
        raise
    except Exception as exc:
        # Never surface raw Python errors to staff. Details go to a log file
        # the administrator can check; the user sees a friendly message.
        _log_error(exc)
        raise QuoteGenerationError(
            "The quote could not be created. The submission data may be "
            "incomplete or in an unexpected format.\n\n"
            "Please try another submission, or contact your administrator."
        ) from exc


def _log_error(exc: Exception) -> None:
    """Append technical error details to Quotes/error_log.txt for debugging."""
    try:
        import datetime
        import traceback
        log_path = default_output_dir() / "error_log.txt"
        with open(log_path, "a", encoding="utf-8") as fh:
            fh.write(f"\n--- {datetime.datetime.now():%Y-%m-%d %H:%M:%S} ---\n")
            fh.write("".join(traceback.format_exception(type(exc), exc, exc.__traceback__)))
    except Exception:
        pass  # logging must never crash the app
