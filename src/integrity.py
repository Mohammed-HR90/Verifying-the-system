"""Static reference-integrity audit.

Every name used inside a formula must exist. The Python formula engine silently
treats an unknown name as zero, which once hid three missing names that real
LibreOffice surfaced as #NAME?. This module makes that class of defect
impossible to ship: build.py refuses to save if any reference is undefined.
"""
import re

# CamelCase names too. The first pattern was upper-case only, so a name such as
# Separation_Emp or TS_Emp was invisible to this audit: build.py passed, V19
# passed, and only LibreOffice saw the #NAME?. Every defined name in this workbook
# is CamelCase with an underscore, so the token must accept lower-case letters.
_TOKEN = re.compile(r"(?<![A-Za-z0-9_.])([A-Z][A-Za-z0-9]*(?:_[A-Za-z0-9]+)+)\b")


def undefined_names(wb):
    """Return {token: 'SHEET!CELL'} for underscore names used but not defined."""
    names = {str(n).upper() for n in wb.defined_names}
    missing = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not (isinstance(f, str) and f.startswith("=")):
                    continue
                s = re.sub(r'"[^"]*"', "", f)          # string literals
                s = re.sub(r"(?:'[^']*'|[A-Za-z0-9_]+)!", "", s)  # sheet qualifiers
                s = re.sub(r"\[[^\]]*\]", "", s)        # structured references
                for tok in _TOKEN.findall(s):
                    # names are stored upper-case; the token keeps its CamelCase,
                    # so comparing it raw made every CamelCase name look missing.
                    if tok.upper() in names:
                        continue
                    missing.setdefault(tok, f"{ws.title}!{cell.coordinate}")
    return missing
