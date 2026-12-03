"""
Excel Formula Recalculation Script
Recalculates all formulas in an Excel file using LibreOffice
"""

import json
import os
import platform
import subprocess
import sys
import zipfile
from pathlib import Path

from office.soffice import get_soffice_env

from openpyxl import load_workbook

MACRO_FILENAME = "Module1.xba"

# Seconds between timeout's SIGTERM and its SIGKILL (`timeout -k`).
KILL_AFTER_S = 10
# subprocess returncode when timeout's SIGKILL also killed timeout itself. A literal, since
# signal.SIGKILL does not exist on Windows.
SIGKILL_RC = -9

RECALCULATE_MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub RecalculateAndSave()
      ThisComponent.calculateAll()

      ' Auto-fit column widths on all sheets, used columns only: LibreOffice 7.4+
      ' sheets have 16384 columns, and fitting every one outruns the recalc timeout.
      Dim oSheets As Object
      oSheets = ThisComponent.getSheets()
      Dim i As Long
      For i = 0 To oSheets.getCount() - 1
        Dim oSheet As Object
        oSheet = oSheets.getByIndex(i)
        Dim oCursor As Object
        oCursor = oSheet.createCursor()
        oCursor.gotoEndOfUsedArea(False)
        Dim oCols As Object
        oCols = oSheet.getColumns()
        Dim j As Long
        For j = 0 To oCursor.getRangeAddress().EndColumn
          Dim oCol As Object
          oCol = oCols.getByIndex(j)
          oCol.OptimalWidth = True
          ' Add padding (150 = 1.5mm in 1/100mm units)
          oCol.Width = oCol.Width + 150
        Next j
      Next i

      ThisComponent.store()
      ThisComponent.close(True)
    End Sub
</script:module>"""


def has_gtimeout():
    try:
        subprocess.run(["gtimeout", "--version"], capture_output=True, timeout=1, check=False)
        return True
    except (FileNotFoundError, subprocess.TimeoutExpired):
        return False


def lo_profile_dir() -> Path:
    """The LibreOffice profile recalc owns. The user's own profile is never read or written."""
    cache = os.environ.get("XDG_CACHE_HOME") or os.path.join(os.path.expanduser("~"), ".cache")
    return Path(cache).absolute() / "budget-planner" / "lo-profile"


def lo_profile_arg() -> str:
    return "-env:UserInstallation=" + lo_profile_dir().as_uri()


def setup_libreoffice_macro():
    macro_dir = lo_profile_dir() / "user" / "basic" / "Standard"
    macro_file = macro_dir / MACRO_FILENAME

    # Exact match, not a substring check: the profile is recalc's own, so an older macro is replaced.
    if macro_file.exists() and macro_file.read_text() == RECALCULATE_MACRO:
        return True

    if not macro_dir.exists():
        # First run: LibreOffice creates the profile, including the Standard library that lists Module1.
        subprocess.run(
            ["soffice", lo_profile_arg(), "--headless", "--terminate_after_init"],
            capture_output=True,
            timeout=10,
            env=get_soffice_env(),
        )
        macro_dir.mkdir(parents=True, exist_ok=True)

    try:
        macro_file.write_text(RECALCULATE_MACRO)
        return True
    except Exception:
        return False


def recalc(filename, timeout=30):
    if not Path(filename).exists():
        return {"error": f"File {filename} does not exist", "timed_out": False}

    abs_path = str(Path(filename).absolute())

    if not setup_libreoffice_macro():
        return {"error": "Failed to setup LibreOffice macro", "timed_out": False}

    cmd = [
        "soffice",
        lo_profile_arg(),
        "--headless",
        "--norestore",
        "vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application",
        abs_path,
    ]

    # -k: oosplash catches the SIGTERM and lives on, and a bare `timeout` then waits on it
    # forever. SIGKILL follows KILL_AFTER_S later, sent to timeout's whole process group,
    # timeout included, so the run ends with returncode SIGKILL_RC instead of 124.
    if platform.system() == "Linux":
        cmd = ["timeout", "-k", str(KILL_AFTER_S), str(timeout)] + cmd
    elif platform.system() == "Darwin" and has_gtimeout():
        cmd = ["gtimeout", "-k", str(KILL_AFTER_S), str(timeout)] + cmd

    # Preserve chart XML — LibreOffice strips series data references on save
    chart_backups = {}
    with zipfile.ZipFile(abs_path, "r") as zin:
        for name in zin.namelist():
            if name.startswith("xl/charts/") and name.endswith(".xml"):
                chart_backups[name] = zin.read(name)

    mtime_before = os.stat(abs_path).st_mtime_ns
    result = subprocess.run(cmd, capture_output=True, text=True, env=get_soffice_env())

    # A timeout with the file unmodified is an error: the macro never stored, so any
    # cached values in it predate this run. A timeout after the macro's store() (LibreOffice
    # lingering on exit) changed the mtime and goes on to the value checks below.
    timed_out = result.returncode in (124, SIGKILL_RC)
    if timed_out and os.stat(abs_path).st_mtime_ns == mtime_before:
        return {
            "error": f"LibreOffice timed out after {timeout}s without saving the workbook",
            "timed_out": True,
        }
    if not timed_out and result.returncode != 0:
        error_msg = result.stderr or "Unknown error during recalculation"
        if "Module1" in error_msg or "RecalculateAndSave" not in error_msg:
            return {"error": "LibreOffice macro not configured properly", "timed_out": False}
        return {"error": error_msg, "timed_out": False}

    # Restore chart XML that LibreOffice mangled
    if chart_backups:
        tmp_path = abs_path + ".tmp"
        with zipfile.ZipFile(abs_path, "r") as zin, zipfile.ZipFile(tmp_path, "w") as zout:
            for item in zin.infolist():
                if item.filename in chart_backups:
                    zout.writestr(item, chart_backups[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))
        os.replace(tmp_path, abs_path)

    try:
        wb = load_workbook(filename, data_only=True)

        # Hard errors: indicate formula bugs. #N/A on the Trends sheet is
        # tracked separately because NA() is an intentional chart-clipping
        # idiom there (T10/T13 helper rows). On any other sheet, #N/A is
        # a real error (e.g. VLOOKUP miss) and must be reported as such.
        excel_errors = [
            "#VALUE!",
            "#DIV/0!",
            "#REF!",
            "#NAME?",
            "#NULL!",
            "#NUM!",
            "#N/A",
        ]
        error_details = {err: [] for err in excel_errors}
        na_locations: list[str] = []
        total_errors = 0

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None and isinstance(cell.value, str):
                        # Trends-only NA exemption: NA() is an intentional
                        # chart-clipping idiom on Trends helper rows (T10/T13).
                        # On any other sheet, #N/A is a real error.
                        if sheet_name == "Trends" and "#N/A" in cell.value:
                            na_locations.append(f"{sheet_name}!{cell.coordinate}")
                            continue
                        for err in excel_errors:
                            if err in cell.value:
                                location = f"{sheet_name}!{cell.coordinate}"
                                error_details[err].append(location)
                                total_errors += 1
                                break

        result = {
            "status": "success" if total_errors == 0 else "errors_found",
            "total_errors": total_errors,
            "error_summary": {},
            "na_count": len(na_locations),
        }

        for err_type, locations in error_details.items():
            if locations:
                result["error_summary"][err_type] = {
                    "count": len(locations),
                    "locations": locations[:20],
                }
        if na_locations:
            result["na_summary"] = {
                "count": len(na_locations),
                "locations": na_locations[:20],
            }

        wb_formulas = load_workbook(filename, data_only=False)
        formula_count = 0
        formula_coords: list[tuple[str, str]] = []
        for sheet_name in wb_formulas.sheetnames:
            ws = wb_formulas[sheet_name]
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                        formula_count += 1
                        formula_coords.append((sheet_name, cell.coordinate))
        wb_formulas.close()

        result["total_formulas"] = formula_count

        # ── Did the calc engine actually run? ──
        # LibreOffice can silently no-op on a workbook (it has, on
        # Excel-saved files) and leave every formula cell as an empty
        # <v></v> shell. openpyxl then reads None for all of them, and
        # `data_only=True` tests see None whether the formula is correct,
        # wrong, or never evaluated — so a green suite proves nothing.
        # A formula legitimately returning "" also reads as None, hence
        # the deliberately conservative rule: only a workbook where NOT A
        # SINGLE formula produced a value counts as un-recalculated.
        values_present = 0
        for sheet_name, coord in formula_coords:
            if wb[sheet_name][coord].value is not None:
                values_present += 1
        result["formula_values_present"] = values_present

        if formula_count > 0 and values_present == 0:
            result["status"] = "not_recalculated"
            result["hint"] = (
                "LibreOffice produced no cached values — the recalc did not run. "
                "Do NOT trust a passing pytest run against this file."
            )

        wb.close()

        result["timed_out"] = timed_out
        return result

    except Exception as e:
        return {"error": str(e), "timed_out": timed_out}


def main():
    if len(sys.argv) < 2:
        print("Usage: python recalc.py <excel_file> [timeout_seconds]")
        print("\nRecalculates all formulas in an Excel file using LibreOffice")
        print("\nReturns JSON with error details:")
        print("  - status: 'success' or 'errors_found'")
        print("  - total_errors: Total number of Excel errors found")
        print("  - total_formulas: Number of formulas in the file")
        print("  - error_summary: Breakdown by error type with locations")
        print("    - #VALUE!, #DIV/0!, #REF!, #NAME?, #NULL!, #NUM!")
        print("  - na_count: #N/A cells (intentional NA() — e.g., chart clipping)")
        print("  - formula_values_present: formula cells that produced a value")
        print("  - timed_out: LibreOffice hit the timeout (an error if it never saved)")
        print("\nLibreOffice runs on its own profile: $XDG_CACHE_HOME/budget-planner/lo-profile")
        print("(default ~/.cache/...), never the user's.")
        print("\nExits non-zero on 'errors_found' / 'not_recalculated' / 'error'.")
        sys.exit(1)

    filename = sys.argv[1]
    timeout = int(sys.argv[2]) if len(sys.argv) > 2 else 30

    result = recalc(filename, timeout)
    print(json.dumps(result, indent=2))

    # Exit non-zero so `make check` (recalc && pytest) actually gates. Before
    # this, main() always returned 0 — a workbook full of #REF! or one the
    # calc engine never touched still let the suite run and "pass".
    if result.get("status") != "success":
        sys.exit(1)


if __name__ == "__main__":
    main()
