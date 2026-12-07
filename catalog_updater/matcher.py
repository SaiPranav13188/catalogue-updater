"""Intelligent product matching between farmer extract rows and catalogue rows.

Two-stage matching
==================
1. *Product* (parent name) matching -- which catalogue product is it?
   * Names are normalised: case, punctuation, quantities ('1 pc'), filler words
     ('Natural', 'Organic', 'Fresh') and regional synonyms (Palak -> Spinach,
     Shimla Mirch -> Capsicum) are handled by TextNormaliser.
   * Catalogue names are split into aliases ('Palak / Spinach',
     'Rose Apple/Panneer', 'Raw Banana (For Curry)').
   * Similarity is an IDF-weighted, typo-tolerant token F1 score: rare,
     distinctive words ('capsicum', 'mint') count much more than common
     ones ('leaf', 'green', 'apple').  Word order never matters, and spelling
     mistakes are tolerated per word ('Yelow Capsicm').
   * A whole-string comparison catches glued words ('YellowCapsicum').
   * Small context bonuses (same sub-category, preferred category) break ties.

2. *Variant* (child SKU) matching -- which pack of that product?
   * The farmer's Pack Size + Unit (0.25 kg) is compared with each variant's
     quantity/unit (250 gm) and with ranges written in the variant name
     ('950 - 1050 gm'), so 'Yellow Capsicum 0.25 kg' goes to the 250 gm SKU,
     not the 500 gm one.

Outcomes: MATCHED (applied automatically), REVIEW (ambiguous -> human) or
UNMATCHED (product is not in the catalogue).  Every decision carries a
human-readable reason.
"""
from __future__ import annotations

import math
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from rapidfuzz import fuzz, process

from .normalize import Measure, TextNormaliser, UnitTable, measures_compatible

MATCHED, REVIEW, UNMATCHED = "MATCHED", "REVIEW", "UNMATCHED"


@dataclass
class CatalogueItem:
    row: int
    product_id: object
    item_code: object
    parent_name: str
    child_name: str
    price: Optional[float]
    mrp: Optional[float]
    stock: Optional[float]
    category: str
    sub_category: str
    measures: List[Measure] = field(default_factory=list)

    @property
    def variant_label(self) -> str:
        child = (self.child_name or "").strip()
        size = self.measures[0].describe() if self.measures else ""
        if child in {"", "-"}:
            return size
        return f"{child} ({size})" if size and size not in child else child

    @property
    def display(self) -> str:
        v = self.variant_label
        return f"{self.parent_name.strip()} | {v}" if v else self.parent_name.strip()


@dataclass
class ProductGroup:
    key: str
    name: str
    items: List[CatalogueItem]
    aliases: List[Tuple[List[str], bool, str]]  # tokens, is_primary, joined-no-space
    category: str
    sub_category: str


@dataclass
class Candidate:
    group: ProductGroup
    name_score: float
    rank_score: float
    reason: str
    compatible: List[CatalogueItem] = field(default_factory=list)
    family_ok: bool = True


@dataclass
class MatchResult:
    status: str
    item: Optional[CatalogueItem]
    score: float
    reason: str
    candidates: List[Candidate]
    method: str = "fuzzy"


class Matcher:
    def __init__(self, items: Sequence[CatalogueItem], normaliser: TextNormaliser,
                 units: UnitTable, cfg: dict):
        self.norm = normaliser
        self.units = units
        self.cfg = cfg
        self.low_weight = {w.lower() for w in cfg.get("low_weight_words", [])}
        self.groups = self._build_groups(items)
        self._build_index()

    # ------------------------------------------------------------------ setup
    def _build_groups(self, items: Sequence[CatalogueItem]) -> List[ProductGroup]:
        by_key: Dict[str, List[CatalogueItem]] = defaultdict(list)
        for it in items:
            by_key[self.norm.basic(it.parent_name)].append(it)
        groups = []
        for key, members in by_key.items():
            aliases = [(toks, prim, "".join(toks)) for toks, prim in self.norm.aliases(members[0].parent_name)]
            cats = [m.category for m in members if m.category]
            subs = [m.sub_category for m in members if m.sub_category]
            groups.append(ProductGroup(
                key, members[0].parent_name.strip(), members, aliases,
                max(set(cats), key=cats.count) if cats else "",
                max(set(subs), key=subs.count) if subs else "",
            ))
        return groups

    def _build_index(self) -> None:
        df: Dict[str, int] = defaultdict(int)
        self.token_groups: Dict[str, set] = defaultdict(set)
        for gi, g in enumerate(self.groups):
            toks = {t for a in g.aliases for t in a[0]}
            for t in toks:
                df[t] += 1
                self.token_groups[t].add(gi)
        n = len(self.groups)
        self.idf = {t: math.log((n + 1) / (c + 1)) + 1.0 for t, c in df.items()}
        self.max_idf = math.log(n + 1) + 1.0
        self.vocab = list(self.token_groups)
        self.alias_strings = [(gi, ai, a[2]) for gi, g in enumerate(self.groups) for ai, a in enumerate(g.aliases)]

    # ---------------------------------------------------------------- scoring
    def _w(self, tok: str) -> float:
        """Word weight = rarity (IDF); origins/marketing words ('Ooty', 'Combo') count less."""
        w = self.idf.get(tok, self.max_idf)
        if tok in self.low_weight:
            w *= self.cfg.get("low_weight_factor", 0.3)
        return w

    def token_sim(self, a: str, b: str) -> float:
        if a == b:
            return 1.0
        if min(len(a), len(b)) < 4:
            return 0.0
        short, long_ = sorted((a, b), key=len)
        if len(short) >= 5 and long_.startswith(short) and len(long_) - len(short) <= 2:
            return 0.92  # plural / inflection: 'capsicums', 'tomatoe'
        r = fuzz.ratio(a, b) / 100.0
        return r if r >= self.cfg["token_similarity_min"] else 0.0

    def name_similarity(self, ftoks: List[str], ctoks: List[str]) -> float:
        if not ftoks or not ctoks:
            return 0.0
        best_f = [max(self.token_sim(f, c) for c in ctoks) for f in ftoks]
        best_c = [max(self.token_sim(c, f) for f in ftoks) for c in ctoks]
        recall = sum(self._w(f) * s for f, s in zip(ftoks, best_f)) / sum(self._w(f) for f in ftoks)
        precision = sum(self._w(c) * s for c, s in zip(ctoks, best_c)) / sum(self._w(c) for c in ctoks)
        if recall + precision == 0:
            return 0.0
        return 2 * recall * precision / (recall + precision)

    def _context_bonus(self, g: ProductGroup, farmer_category: str) -> Tuple[float, List[str]]:
        c = self.cfg
        bonus, notes = 0.0, []
        if g.category in c.get("preferred_categories", []):
            bonus += c["category_bonus"]
        if g.category in c.get("deprioritised_categories", []):
            bonus -= c["deprioritised_penalty"]
            notes.append(f"category '{g.category}'")
        if farmer_category and g.sub_category:
            if self.norm.basic(farmer_category) == self.norm.basic(g.sub_category):
                bonus += c["subcategory_bonus"]
        return bonus, notes

    # -------------------------------------------------------------- variants
    def compatible_items(self, g: ProductGroup, measure: Optional[Measure]) -> Tuple[List[CatalogueItem], bool]:
        """Variants of `g` whose pack matches `measure`; second value says whether
        any variant is at least in the same unit family (weight/count/...)."""
        if measure is None:
            return list(g.items), True
        tol = self.cfg["pack_size_tolerance"]
        exact = [it for it in g.items if any(measures_compatible(measure, m, tol) for m in it.measures)]
        family_ok = any(m.family == measure.family for it in g.items for m in it.measures) or not any(
            it.measures for it in g.items)
        return exact, family_ok

    # ------------------------------------------------------------------ match
    def candidates(self, name: str, category: str, measure: Optional[Measure]) -> List[Candidate]:
        ftoks = self.norm.tokens(name)
        if not ftoks:
            return []
        fjoined = "".join(ftoks)
        # Candidate retrieval: groups sharing a (fuzzy) token, plus whole-string near-duplicates.
        gids = set()
        for f in ftoks:
            for tok, score, _ in process.extract(f, self.vocab, scorer=fuzz.ratio, limit=25,
                                                 score_cutoff=self.cfg["token_similarity_min"] * 100 - 1):
                if self.token_sim(f, tok) > 0:
                    gids |= self.token_groups[tok]
        glued = {}
        for _, score, idx in process.extract(fjoined, [a[2] for a in self.alias_strings],
                                             scorer=fuzz.ratio, limit=10, score_cutoff=90):
            gi, ai, _ = self.alias_strings[idx]
            gids.add(gi)
            weight = 1.0 if self.groups[gi].aliases[ai][1] else self.cfg["secondary_alias_weight"]
            glued[gi] = max(glued.get(gi, 0.0), score / 100.0 * weight)

        out: List[Candidate] = []
        sec_w = self.cfg["secondary_alias_weight"]
        for gi in gids:
            g = self.groups[gi]
            best, best_alias, best_prim = 0.0, None, True
            for toks, prim, _ in g.aliases:
                s = self.name_similarity(ftoks, toks) * (1.0 if prim else sec_w)
                if s > best:
                    best, best_alias, best_prim = s, toks, prim
            if glued.get(gi, 0) * 0.97 > best:
                best, best_alias = glued[gi] * 0.97, ["(whole-name)"]
            if best <= 0:
                continue
            bonus, notes = self._context_bonus(g, category)
            compat, family_ok = self.compatible_items(g, measure)
            rank = best + bonus - (0.15 if not family_ok else 0.0)
            reason = f"name similarity {best:.2f} via '{' '.join(best_alias)}'"
            if not best_prim:
                reason += " (secondary alias)"
            if notes:
                reason += "; " + ", ".join(notes)
            out.append(Candidate(g, round(best, 4), round(rank, 4), reason, compat, family_ok))
        out.sort(key=lambda c: (-c.rank_score, -c.name_score, c.group.name))
        return out

    def match(self, name: str, category: str, measure: Optional[Measure]) -> MatchResult:
        c = self.cfg
        cands = self.candidates(name, category, measure)
        top_n = cands[: max(c["max_candidates_reported"], 3)]
        if not cands:
            return MatchResult(UNMATCHED, None, 0.0, "no catalogue product shares a meaningful word", [])
        best = cands[0]
        pack_txt = measure.describe() if measure else "unknown pack size"

        if best.name_score < c["review_threshold"] or (
                not best.family_ok and best.name_score < c["auto_match_threshold"]):
            why = f"best name similarity {best.name_score:.2f} < {c['review_threshold']}"
            if not best.family_ok and best.name_score >= c["review_threshold"]:
                why = (f"closest product '{best.group.name}' sold in a different unit type "
                       f"than {pack_txt}")
            return MatchResult(UNMATCHED, None, best.name_score, f"not in catalogue ({why})", top_n)

        # Competing products with near-identical score -> ambiguous.
        rivals = [x for x in cands[1:]
                  if x.name_score >= c["review_threshold"] and x.family_ok
                  and best.rank_score - x.rank_score < c["ambiguity_margin"]]
        if rivals:
            names = "; ".join(f"'{x.group.name}' ({x.name_score:.2f})" for x in [best] + rivals[:2])
            return MatchResult(REVIEW, None, best.name_score,
                               f"ambiguous: several catalogue products match equally well: {names}", top_n)

        if best.name_score < c["auto_match_threshold"]:
            return MatchResult(REVIEW, None, best.name_score,
                               f"low-confidence name match to '{best.group.name}' "
                               f"({best.name_score:.2f} < {c['auto_match_threshold']})", top_n)

        variants = ", ".join(sorted({it.variant_label or "-" for it in best.group.items}))
        if not best.family_ok:
            return MatchResult(REVIEW, None, best.name_score,
                               f"name matches '{best.group.name}' but unit differs: farmer pack {pack_txt}, "
                               f"catalogue variants {variants}", top_n)
        if len(best.compatible) == 1:
            it = best.compatible[0]
            how = "single variant" if len(best.group.items) == 1 else f"variant chosen by pack size {pack_txt}"
            if measure is None and len(best.group.items) == 1:
                how = "single variant (farmer pack size missing)"
            return MatchResult(MATCHED, it, best.name_score, f"{best.reason}; {how}", top_n)
        if not best.compatible:
            return MatchResult(REVIEW, None, best.name_score,
                               f"product '{best.group.name}' found but no variant has pack size {pack_txt} "
                               f"(catalogue variants: {variants})", top_n)
        return MatchResult(REVIEW, None, best.name_score,
                           f"product '{best.group.name}' found but {len(best.compatible)} variants fit "
                           f"pack size {pack_txt}: "
                           + "; ".join(f"row {it.row} {it.variant_label}" for it in best.compatible), top_n)
