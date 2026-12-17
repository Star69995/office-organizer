"""Pure text rules (no Word, no GUI): what each action does to one paragraph's text.

Kept separate so they can be unit-tested. The Word side (word_session.py) only applies the result.
"""

import re

# --- WhatsApp timestamps ---------------------------------------------------------------------

_LRM_RLM = "\u200e\u200f"

# Several known export formats. Applied in this order, each only if the paragraph starts with it.
_DATE_PATTERNS = [
    # e.g. "[10/19/26, 5:00:03 PM] "
    re.compile(
        rf"[{_LRM_RLM}]*\[\d{{1,2}}[./]\d{{1,2}}[./]\d{{2,4}},\s*"
        r"\d{1,2}:\d{2}(:\d{2})?\s*([AaPp][Mm])?\]\s*"
    ),
    re.compile(r"\[\d{1,2}:\d{2},\s*\d{1,2}[./]\d{1,2}[./]\d{4}\]\s*"),
    re.compile(r" ?\[\d{1,2}\.\d{1,2}\.\d{4}, \d{1,2}:\d{2}:\d{2}] "),
    re.compile(r"\[\d{1,2}:\d{2}, \d{1,2}\.\d{1,2}\.\d{4}\]"),
    re.compile(r"\[\d{1,2}:\d{2},\s*\d{1,2}\/\d{1,2}\/\d{4}\]\s*"),
    re.compile(r"\d{1,2}\.\d{1,2}\.\d{4}, \d{1,2}:\d{2} - .*?"),
]

_DATE = r"\d{1,4}[./-]\d{1,2}[./-]\d{1,4}"
_TIME = r"\d{1,2}:\d{2}(?::\d{2})?\s*(?:[AaPp]\.?[Mm]\.?)?"
_STAMP = rf"(?:{_DATE},?\s*{_TIME}|{_TIME},?\s*{_DATE})"
_GENERIC = re.compile(rf"[{_LRM_RLM}]*(?:\[\s*{_STAMP}\s*\]\s*|{_STAMP}\s*-\s*)")


def remove_dates(text: str) -> str:
    """Strip a known WhatsApp-export timestamp from the start of a paragraph."""
    for pattern in _DATE_PATTERNS:
        if pattern.match(text):
            text = pattern.sub("", text)
    return text


def remove_dates_generic(text: str) -> str:
    """Looser variant: any date+time stamp (either order, any of "./-", 12/24h) at the start."""
    if _GENERIC.match(text):
        return _GENERIC.sub("", text, count=1)
    return text


# --- Punctuation ------------------------------------------------------------------------------


def arrange_punctuation(text: str) -> str:
    """
    Return text (one paragraph, without its end mark) with the spacing around
    punctuation fixed: no space before , . ! ? and one space after.
    """
    punctuation = [",", r"\.", "!", r"\?"]
    # The regexes below expect whitespace after a punctuation mark at the end of
    # the paragraph, so keep a temporary end mark while editing.
    edited = text + "\r"

    for p in punctuation:
        edited = re.sub(rf"(\s)({p})(\s)", r"\2\3", edited)
        edited = re.sub(rf"(\w)({p})(\w)", r"\1\2 \3", edited)
        edited = re.sub(rf"(\w)(\s)({p})(\w)", r"\1\3 \4", edited)

    if "  " in edited:
        edited = re.sub(r"\s\s+", " ", edited)

    # exactly one space before and after "-"
    edited = re.sub("-", " - ", edited)
    edited = re.sub(r"\s*-\s*", " - ", edited)

    # no space after "." inside a date
    edited = re.sub(r"(\d)\.\s+(\d)", r"\1.\2", edited)
    edited = re.sub(r"(\d)\.\s+(\d)", r"\1.\2", edited)

    return edited.removesuffix("\r")
