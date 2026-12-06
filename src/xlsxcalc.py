"""Values read back from a recalculated scenario workbook.

Two engines, both independent of the Python arithmetic that checks them:

* **LibreOffice** (preferred): a real spreadsheet application. The portable
  runtime is provisioned only when it is missing, and its profile forces
  OOXMLRecalcMode=always, so every formula is evaluated on load.
* **`formulas` 1.3.4**: a Python Excel engine, used when the LibreOffice runtime
  cannot be provisioned here.

The scenario workbooks are written by openpyxl, which stores formulas with no
cached results. A number read back therefore cannot be a stale value copied
from the file: it was computed by whichever engine opened it.
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, os.path.dirname(__file__))

import formulas  # noqa: E402
import openpyxl  # noqa: E402
import lambda_guard  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
TMP = ROOT / "tmp"

_CELL = re.compile(r"!([A-Z]+)(\d+)$")
_SHEET = (re.compile(r"\]'?([^'\]]+)'?!"), re.compile(r"'?([A-Z0-9_]+)'?!"))


def _key(reference):
    """('32_RETRO_PAY', 'Q6') from an engine reference string."""
    cell = _CELL.search(reference)
    if not cell:
        return None
    sheet = _SHEET[0].search(reference) or _SHEET[1].search(reference)
    return ((sheet.group(1).upper() if sheet else ""),
            cell.group(1) + cell.group(2))


def engine_safe(path):
    """A copy without LAMBDA(...) names, which `formulas` 1.3.4 cannot parse.

    Stripping is proved safe first: each LAMBDA name is checked against every
    worksheet formula, and the call raises if any formula calls one, so the
    copy can never change a computed value.
    """
    wb = openpyxl.load_workbook(str(path))
    lam = lambda_guard.names(wb)
    if not lam:
        return path
    used = lambda_guard.usage(wb, lam)
    if used:
        raise RuntimeError("worksheet formulas call LAMBDA names %s; engine check would be unsafe" % used[:5])
    lambda_guard.strip(wb, lam)
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", prefix="engine_safe_")
    os.close(fd)
    wb.save(tmp)
    return tmp


def formula_values(path):
    """Every cell value, computed by the Python `formulas` engine."""
    solution = formulas.ExcelModel().loads(str(engine_safe(path))).finish().calculate()
    values = {}
    for reference, cell in solution.items():
        key = _key(reference)
        if key is None:
            continue
        try:
            value = cell.value[0, 0]
        except Exception:
            value = cell
        values[key] = value
    return values


_SOFFICE = None


def soffice():
    """The portable LibreOffice binary, or None when it cannot be provisioned."""
    global _SOFFICE
    if _SOFFICE is None:
        try:
            import verify_libreoffice as lo
            _SOFFICE = lo.provision()
        except (SystemExit, Exception):  # no runtime here: fall back to formulas
            _SOFFICE = ""
    return _SOFFICE or None


def office_values(path, seconds):
    """Every cell value after LibreOffice recalculated the file, or None."""
    binary = soffice()
    if binary is None:
        return None
    import verify_libreoffice as lo
    env = lo.lo_env(binary)
    registry = Path(env["HOME"]) / ".config/libreoffice/4/user/registrymodifications.xcu"
    registry.parent.mkdir(parents=True, exist_ok=True)
    registry.write_text(lo.PROFILE, encoding="utf-8")
    TMP.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="scn_", dir=str(TMP)))
    try:
        run = subprocess.run(
            [str(binary), "--headless", "--norestore", "--nologo", "--nodefault",
             "--nolockcheck", "--nofirststartwizard", "--convert-to", "xlsx",
             "--outdir", str(work), str(path)],
            capture_output=True, text=True, env=env, timeout=900)
        produced = work / Path(path).name
        if run.returncode != 0 or not produced.exists():
            return None
        book = openpyxl.load_workbook(produced, data_only=True)
        values = {}
        for ws in book.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    values[(ws.title.upper(), cell.coordinate)] = cell.value
        return values
    finally:
        shutil.rmtree(work, ignore_errors=True)


def values(path):
    """(cell values, seconds, engine name) — LibreOffice first, `formulas` second."""
    started = time.time()
    cells = office_values(path, started)
    if cells is not None:
        return cells, time.time() - started, "libreoffice"
    cells = formula_values(path)
    return cells, time.time() - started, f"formulas {formulas.__version__}"
