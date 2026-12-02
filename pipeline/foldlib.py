"""Gemeinsame Text-Normalisierung. MUSS identisch zur JS-Version in app/web/src/fold.js sein."""
import re, unicodedata

_NON = re.compile(r"[^a-z0-9]+")


def fold(s: str) -> str:
    if not s:
        return ""
    s = s.lower().replace("\u00df", "ss")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = _NON.sub(" ", s)
    s = s.replace("ae", "a").replace("oe", "o").replace("ue", "u")
    return " ".join(s.split())


def tokens(s: str):
    f = fold(s)
    return f.split(" ") if f else []
