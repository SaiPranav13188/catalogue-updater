"""Text, number and unit normalisation helpers.

Everything here is pure (no I/O) so it is easy to unit-test.
"""
from __future__ import annotations

import math
import re
import unicodedata
from dataclasses import dataclass
from typing import Dict, Iterable, List, Optional, Tuple

# Latin letters/digits plus the Devanagari block (catalogue names contain Hindi).
_TOKEN_RE = re.compile(r"[0-9a-zऀ-ॿ]+")
_NUMBER_RE = re.compile(r"-?\d+(?:[.,]\d+)*")
_MISSING_TOKENS = {"", "-", "--", "na", "n/a", "nan", "none", "null", "nil", "#n/a", "#value!", "#div/0!", "#ref!"}


# --------------------------------------------------------------------------- #
# Numbers
# --------------------------------------------------------------------------- #
def parse_number(value) -> Optional[float]:
    """Parse messy numeric cells: 55, '55', ' ₹55.00 ', '1,200', '55/-', '2 kg'.

    Returns None for blanks, error values and text with no number in it.
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return None
        return float(value)
    text = str(value).strip().lower()
    if text in _MISSING_TOKENS:
        return None
    text = text.replace("₹", "").replace("rs.", "").replace("rs", "").replace("inr", "")
    match = _NUMBER_RE.search(text)
    if not match:
        return None
    raw = match.group(0)
    if raw.count(",") and raw.count("."):
        raw = raw.replace(",", "")
    elif raw.count(",") == 1 and len(raw.split(",")[1]) != 3:
        raw = raw.replace(",", ".")  # European decimal comma, e.g. '0,25'
    else:
        raw = raw.replace(",", "")
    try:
        return float(raw)
    except ValueError:
        return None


def is_blank(value) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    return str(value).strip().lower() in _MISSING_TOKENS


def clean_number(x: Optional[float]):
    """Return an int when the float is integral (so Excel shows 55 not 55.0)."""
    if x is None:
        return None
    if float(x).is_integer():
        return int(x)
    return round(float(x), 6)


# --------------------------------------------------------------------------- #
# Units / pack sizes
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class Measure:
    """A pack size expressed in a base unit of a unit family.

    family: weight_g | volume_ml | count | bundle | punnet | dozen
    low/high: amount range in the base unit (equal for exact sizes).
    """

    family: str
    low: float
    high: float

    @property
    def mid(self) -> float:
        return (self.low + self.high) / 2.0

    def describe(self) -> str:
        unit = {"weight_g": "gm", "volume_ml": "ml"}.get(self.family, self.family)
        fmt = lambda v: str(clean_number(v))
        if self.low == self.high:
            return f"{fmt(self.low)} {unit}"
        return f"{fmt(self.low)}-{fmt(self.high)} {unit}"


class UnitTable:
    def __init__(self, units_cfg: Dict[str, Dict[str, float]]):
        self.lookup: Dict[str, Tuple[str, float]] = {}
        for family, members in units_cfg.items():
            for name, factor in members.items():
                self.lookup[_unit_key(name)] = (family, float(factor))

    def resolve(self, unit) -> Optional[Tuple[str, float]]:
        if is_blank(unit):
            return None
        key = _unit_key(str(unit))
        if key in self.lookup:
            return self.lookup[key]
        # Units such as '250gm' (number glued to unit) -> strip the number.
        stripped = re.sub(r"[\d.]+", "", key)
        return self.lookup.get(stripped)

    def measure(self, amount, unit) -> Optional[Measure]:
        """Measure for `amount` `unit`, e.g. (0.25, 'kg') -> weight 250 g."""
        resolved = self.resolve(unit)
        if resolved is None:
            return None
        family, factor = resolved
        qty = parse_number(amount)
        if qty is None:
            # Unit with an embedded number, e.g. '250gm'.
            qty = parse_number(unit)
            if qty is None:
                return None
            return Measure(family, qty * factor, qty * factor)
        unit_number = parse_number(unit)
        if unit_number is not None and unit_number > 0:
            # e.g. quantity=250, unit='250gm' -> the unit already carries the size.
            return Measure(family, unit_number * factor, unit_number * factor)
        return Measure(family, qty * factor, qty * factor)

    def measure_from_text(self, text) -> Optional[Measure]:
        """Extract a size/range from free text like '950 - 1050 gm' or '450-550 gm'."""
        if is_blank(text):
            return None
        t = str(text).lower()
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:-|to|–)\s*(\d+(?:\.\d+)?)\s*([a-z]+)", t)
        if m:
            resolved = self.resolve(m.group(3))
            if resolved:
                fam, f = resolved
                lo, hi = sorted((float(m.group(1)) * f, float(m.group(2)) * f))
                return Measure(fam, lo, hi)
        m = re.search(r"(\d+(?:\.\d+)?)\s*([a-z]+)", t)
        if m:
            resolved = self.resolve(m.group(2))
            if resolved:
                fam, f = resolved
                v = float(m.group(1)) * f
                return Measure(fam, v, v)
        return None


def _unit_key(unit: str) -> str:
    return re.sub(r"[^a-z0-9.]", "", unicodedata.normalize("NFKC", unit).lower())


def measures_compatible(a: Measure, b: Measure, tolerance: float) -> bool:
    """True when two pack sizes describe the same pack (same family, overlapping size)."""
    if a.family != b.family:
        return False
    lo_a, hi_a = a.low * (1 - tolerance), a.high * (1 + tolerance)
    return not (b.high < lo_a or b.low > hi_a)


# --------------------------------------------------------------------------- #
# Text
# --------------------------------------------------------------------------- #
def normalise_header(text) -> str:
    if text is None:
        return ""
    t = unicodedata.normalize("NFKC", str(text)).lower()
    t = re.sub(r"[_\-./]+", " ", t)
    t = re.sub(r"[^a-z0-9 ]", "", t)
    return re.sub(r"\s+", " ", t).strip()


class TextNormaliser:
    """Turns a product name into canonical tokens.

    'Palak / Spinach - Natural'  -> ['spinach']
    'Cauliflower, 1 pc'          -> ['cauliflower']
    'Shimla Mirch (Yellow)'      -> ['capsicum', 'yellow']
    """

    def __init__(self, stopwords: Iterable[str], synonyms: Dict[str, str]):
        self.stopwords = {s.lower() for s in stopwords}
        syn = {k.lower(): v.lower() for k, v in synonyms.items() if not k.startswith("_")}
        self.phrase_synonyms = sorted(
            ((k, v) for k, v in syn.items() if " " in k), key=lambda kv: -len(kv[0])
        )
        self.word_synonyms = {k: v for k, v in syn.items() if " " not in k}

    def basic(self, text) -> str:
        if text is None:
            return ""
        t = unicodedata.normalize("NFKC", str(text)).lower()
        t = t.replace("&", " and ")
        t = re.sub(r"[‐-―]", "-", t)  # unicode dashes
        return re.sub(r"\s+", " ", t).strip()

    def tokens(self, text) -> List[str]:
        t = " " + " ".join(_TOKEN_RE.findall(self.basic(text))) + " "
        for phrase, canon in self.phrase_synonyms:
            t = t.replace(" " + phrase + " ", " " + canon + " ")
        out: List[str] = []
        for tok in t.split():
            if tok.isdigit() or re.fullmatch(r"\d+[a-z]{0,3}", tok):
                continue  # quantities such as '1', '250gm' are not part of the name
            tok = self.word_synonyms.get(tok, tok)
            if tok in self.stopwords or len(tok) < 2:
                continue
            if tok not in out:
                out.append(tok)
        return out

    def aliases(self, text) -> List[Tuple[List[str], bool]]:
        """Alternative names hidden in one catalogue name.

        Returns (tokens, is_primary).  Primary aliases are the full name, the
        part before ' - ' / '(' and each side of a '/'.  Text in parentheses is
        a secondary alias (it is often an ingredient or origin, e.g.
        'Kanji Drink (Beetroot)'), so it scores lower.
        """
        base = self.basic(text)
        seen = set()
        out: List[Tuple[List[str], bool]] = []

        def add(fragment: str, primary: bool):
            toks = self.tokens(fragment)
            key = tuple(sorted(toks))
            if toks and key not in seen:
                seen.add(key)
                out.append((toks, primary))

        add(base, True)
        head = re.split(r"\s-\s|\s-|-\s|\(|–", base)[0]
        add(head, True)
        no_paren = re.sub(r"\([^)]*\)?", " ", base)
        add(no_paren, True)
        add(re.split(r"\s-\s|\s-|-\s|–", no_paren)[0], True)
        # 'Rose Apple/Panneer', 'Palak / Spinach': each side of '/' is a full name.
        # 'Coriander/Dhaniya Powder', 'Flax/Tisi/Agase seeds': the trailing words
        # of the last part belong to the single-word parts too ('Coriander Powder').
        parts = [p.strip() for p in head.split("/") if p.strip()]
        if len(parts) > 1:
            tail = parts[-1].split()[1:]
            for p in parts:
                if p is not parts[-1] and len(p.split()) == 1 and tail:
                    p = " ".join([p] + tail)
                add(p, True)
        for inner in re.findall(r"\(([^)]*)\)?", base):
            for part in inner.split("/"):
                add(part, False)
        return out
