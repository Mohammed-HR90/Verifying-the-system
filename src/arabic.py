"""Arabic text normalisation helpers.

The legal library stores Arabic verbatim, so we never rewrite stored text.
Normalisation is applied only at match time (search, citation matching, audit)
so that hamza/ta-marbuta/alef-maqsura variants and Arabic-Indic digits do not
break lookups.
"""

import re

# Arabic-Indic and Extended Arabic-Indic digits -> ASCII digits
_DIGITS = str.maketrans(
    "٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹",
    "01234567890123456789",
)

# Hamza variants -> bare alef (hamza on seat becomes plain alef)
_HAMZA = {
    "أ": "ا", "إ": "ا", "آ": "ا",
    "ؤ": "و", "ئ": "ي",
}

# Ta marbuta -> ha; alef maqsura -> ya
_EXTRA = {"ة": "ه", "ى": "ي"}

_TATWEEL = "\u0640"
_DIACRITICS = re.compile(r"[\u064B-\u065F\u0670\u06D6-\u06ED]")


def normalize(text):
    """Return a normalised form of Arabic text for matching/search.

    Safe to call on non-Arabic or None input (returns '' for None).
    """
    if text is None:
        return ""
    s = str(text)
    s = s.translate(_DIGITS)
    for k, v in _HAMZA.items():
        s = s.replace(k, v)
    for k, v in _EXTRA.items():
        s = s.replace(k, v)
    s = s.replace(_TATWEEL, "")
    s = _DIACRITICS.sub("", s)
    # collapse whitespace
    s = re.sub(r"\s+", " ", s).strip()
    return s


