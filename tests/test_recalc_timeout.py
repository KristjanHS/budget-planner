"""scripts/recalc.py against a stub ``soffice``: timeout handling and the profile it uses.

No LibreOffice needed. The stub stands in for a hung LibreOffice: it ignores SIGTERM,
so only ``timeout -k``'s SIGKILL ends it, and it never touches the workbook.
"""

import importlib
import os
import platform
import re
import shutil
import stat
import zipfile
from pathlib import Path

import openpyxl
import pytest

from tests.conftest import SCRIPTS_DIR

HUNG_SOFFICE = """#!/bin/sh
case "$*" in *--terminate_after_init*) exit 0 ;; esac
trap '' TERM
sleep 30
"""

# Logs its arguments and exits at once, as if the macro had run on an already recalculated file.
LOGGING_SOFFICE = """#!/bin/sh
echo "$*" >> "$(dirname "$0")/args.log"
exit 0
"""


@pytest.fixture
def recalc(monkeypatch, tmp_path):
    """recalc.py imported in-process, with HOME and XDG_CACHE_HOME under tmp_path."""
    monkeypatch.syspath_prepend(str(SCRIPTS_DIR))
    monkeypatch.setenv("HOME", str(tmp_path / "home"))
    monkeypatch.setenv("XDG_CACHE_HOME", str(tmp_path / "cache"))
    module = importlib.import_module("recalc")
    monkeypatch.setattr(module, "KILL_AFTER_S", 1)
    return module


def _stub_soffice(monkeypatch, tmp_path: Path, script: str) -> Path:
    bin_dir = tmp_path / "bin"
    bin_dir.mkdir()
    stub = bin_dir / "soffice"
    stub.write_text(script)
    stub.chmod(stub.stat().st_mode | stat.S_IXUSR)
    monkeypatch.setenv("PATH", f"{bin_dir}{os.pathsep}{os.environ['PATH']}")
    return bin_dir


def _workbook_with_cached_values(path: Path) -> Path:
    """A1=1, A2==A1*2 with the cached value 2, as a file Excel or LibreOffice last saved holds."""
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws["A1"] = 1
    ws["A2"] = "=A1*2"
    wb.save(path)
    sheet = "xl/worksheets/sheet1.xml"
    with zipfile.ZipFile(path) as zin:
        parts = {name: zin.read(name) for name in zin.namelist()}
    # openpyxl writes the empty value as <v />, <v/> or <v></v>, depending on version and XML backend.
    xml, n = re.subn(r"(<f>A1\*2</f>)<v(?:\s*/>|></v>)", r"\1<v>2</v>", parts[sheet].decode())
    assert n == 1
    parts[sheet] = xml.encode()
    with zipfile.ZipFile(path, "w") as zout:
        for name, data in parts.items():
            zout.writestr(name, data)
    # Precondition: the value is really cached, so "no values" (not_recalculated) can't be
    # what fails the run below.
    cached = openpyxl.load_workbook(path, data_only=True).active
    assert cached is not None and cached["A2"].value == 2
    return path


@pytest.mark.skipif(
    platform.system() != "Linux" or shutil.which("timeout") is None,
    reason="recalc.py wraps soffice in coreutils timeout on Linux only",
)
def test_hung_soffice_on_workbook_with_cached_values_is_not_success(recalc, monkeypatch, tmp_path):
    _stub_soffice(monkeypatch, tmp_path, HUNG_SOFFICE)
    wb_path = _workbook_with_cached_values(tmp_path / "cached.xlsx")

    out = recalc.recalc(str(wb_path), timeout=1)

    assert out.get("status") != "success", out
    assert out["timed_out"] is True, out
    assert "timed out" in out["error"], out


@pytest.mark.skipif(os.name != "posix", reason="the stub soffice is a shell script")
def test_recalc_uses_its_own_profile_never_the_users(recalc, monkeypatch, tmp_path):
    bin_dir = _stub_soffice(monkeypatch, tmp_path, LOGGING_SOFFICE)
    wb_path = _workbook_with_cached_values(tmp_path / "cached.xlsx")

    out = recalc.recalc(str(wb_path), timeout=5)

    profile = tmp_path / "cache" / "budget-planner" / "lo-profile"
    assert out["timed_out"] is False, out
    calls = (bin_dir / "args.log").read_text().splitlines()
    assert calls, "stub soffice never ran"
    assert all(f"-env:UserInstallation={profile.as_uri()}" in call.split() for call in calls), calls
    assert (profile / "user" / "basic" / "Standard" / "Module1.xba").read_text() == recalc.RECALCULATE_MACRO
    home = tmp_path / "home"
    assert not (home / ".config" / "libreoffice").exists()
    assert not (home / "Library" / "Application Support" / "LibreOffice").exists()
