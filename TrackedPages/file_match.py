"""Pairs Current Pages files with Proposed Pages files by the closest name.

There is no fixed naming format, so a name is first read for what it says
("KS 04-01-2026 BOP Retail Rate Pages.xlsx" and "Kansas_Businessowners-Retail_proposed_v2.xlsx"
are both Kansas / BOP / Retail), and those facts count for more than the wording:

  state, line of business, market, program   recognised however they are written
  other words                                compared one by one, typos and short forms allowed
  version (v2, 2.0), date                    only decide between names that are otherwise equal
  "current", "proposed", "rate pages" ...    ignored

Every current file is scored against every proposed file and the best set of
one-to-one pairs overall is chosen (not first come, first served). Two files that
name a different state, line, market or program are never paired automatically;
the user can still do it on the review board (see match_board.py).

To teach it another way of writing something, add it to LINES, MARKETS, PROGRAMS
or IGNORED below.
"""
import os
import re
from collections import Counter
from dataclasses import dataclass, field
from difflib import SequenceMatcher, get_close_matches
from functools import lru_cache
from typing import Dict, FrozenSet, Iterable, List, Optional, Sequence, Tuple

import numpy as np

from config.constants import STATE_ABBREVIATIONS

# ── What a name can say: {shown as: ways to write it} ─────────────────────────
LINES: Dict[str, List[str]] = {
    "BA":         ["ba", "business auto", "commercial auto"],
    "Farm Auto":  ["fa", "farm auto"],
    "BOP":        ["bop", "businessowners", "businessowner", "business owners", "business owner"],
    "CP":         ["cp", "commercial property"],
    "Farm CP":    ["fcp", "farm cp", "farm commercial property", "farm property"],
    "GL":         ["gl", "general liability"],
    "Work Comp":  ["wc", "work comp", "workers comp", "workers compensation"],
}
MARKETS: Dict[str, List[str]] = {
    "Small Market":  ["sm", "small market", "small markets", "small"],
    "Middle Market": ["mm", "middle market", "middle markets", "mid market", "middle"],
}
PROGRAMS: Dict[str, List[str]] = {
    "All Programs":       ["all programs", "all program"],
    "All Peril":          ["all peril", "all perils"],
    "Hab":                ["hab", "habitational"],
    "Auto Service":       ["auto service", "auto services"],
    "Food Service":       ["food service", "food services"],
    "Service":            ["service", "services"],
    "Retail":             ["retail"],
    "Office":             ["office", "offices"],
    "Wholesale":          ["wholesale", "wholesalers"],
    "Optional Coverages": ["optional coverages", "optional coverage"],
    "Rating Plans":       ["rating plans", "rating plan"],
    "Class Modifier":     ["class modifier", "class modifiers"],
    "Common Rules":       ["common rules", "common rule"],
    "Additional Rules":   ["additional rules", "additional rule"],
}
STATES: Dict[str, List[str]] = {ab: [name.lower()] for name, ab in STATE_ABBREVIATIONS.items()}
STATES["DC"].append("washington dc")

IGNORED = set("""
    current curr cur proposed proposal prop existing prior new old rate rates page pages ratepage ratepages tracked final draft clean
    copy of the for and to with version ver rev revision revised update updated eff effective date dated
    pre xlsx xls excel
""".split())

# ── How much each part of a name counts ───────────────────────────────────────
FACTS = {"state": 4.0, "line": 2.5, "market": 2.0, "program": 3.0}
FACT_NAMES = {"state": "state", "line": "line of business", "market": "market", "program": "program"}
ONE_SIDED     = 0.4     # only one of the two names says it: counts this much against the pair
WORD_WEIGHT    = 1.0
VERSION_WEIGHT = 0.4
LETTERS_SHARE  = 0.15   # how alike the letters are; the rest comes from the facts and words above
INSIDE_SHARE   = 0.25   # credit for a short name that is all in a longer one

MIN_SCORE   = 0.30      # below this two names have too little in common to pair them
CHECK_SCORE = 0.75      # below this a pair is shown as "to check"
CLOSE_CALL  = 0.015     # another file within this of the pair's score: "to check" too

# Two-letter states that are also everyday words: only read as a state when written in
# capitals, or when the name starts or ends with them ("in effect", "ok to file").
_WORD_STATES = {"in", "or", "me", "hi", "ok", "oh", "co", "id"}
_STATE_CODES = {ab.lower(): ab for ab in STATES}


def _phrases(*groups) -> Dict[Tuple[str, ...], Tuple[str, str]]:
    return {tuple(way.split()): (fact, value)
            for fact, table in groups for value, ways in table.items() for way in ways}

_PHRASES = _phrases(("state", STATES), ("line", LINES), ("market", MARKETS), ("program", PROGRAMS))
_LONGEST = max(map(len, _PHRASES))
_GLUED   = {"".join(p): p for p in _PHRASES if len(p) > 1}                   # "ratingplans"
_VOCAB   = sorted({w for p in _PHRASES for w in p if len(w) >= 5})           # words worth fixing typos in
_KNOWN   = {w for p in _PHRASES for w in p} | IGNORED | set(_STATE_CODES)
_CODES   = sorted((w.upper() for ways in LINES.values() for w in ways if len(w) <= 3), key=len, reverse=True)

_MONTH = (r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|"
          r"sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)")
_DATES = [re.compile(p, re.I) for p in (
    r"(?<!\d)\d{4}([-_./ ])\d{1,2}\1\d{1,2}(?!\d)",                          # 2026-04-01
    r"(?<!\d)\d{1,2}([-_./ ])\d{1,2}\1(?:\d{4}|\d{2})(?!\d)",                # 04-01-2026, 4.1.26
    r"(?<!\d)20\d\d(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(?!\d)",          # 20260401
    r"(?<!\d)(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])20\d\d(?!\d)",          # 04012026
    rf"(?<![a-z]){_MONTH}[-_., ]*\d{{1,2}}(?:st|nd|rd|th)?[-_., ]+(?:20)?\d\d(?!\d)",   # April 1, 2026
    rf"(?<!\d)\d{{1,2}}(?:st|nd|rd|th)?[-_., ]*{_MONTH}[-_., ]*(?:20)?\d\d(?!\d)",      # 01Apr2026
    rf"(?<![a-z]){_MONTH}[-_., ]*(?:20)?\d\d(?!\d)",                         # Apr 2026
    r"(?<![a-z\d])(?:q[1-4][-_ ]*20\d\d|20\d\d[-_ ]*q[1-4])(?!\d)",          # Q1 2026
    r"(?<!\d)\d{1,2}[-_/]20\d\d(?!\d)",                                      # 04-2026
    r"(?<!\d)20[1-4]\d(?!\d)",                                               # 2026
)]
_COPY_NO  = re.compile(r"\(\d{1,2}\)")                                       # "name (1).xlsx"
_VERSION  = re.compile(r"(?<![a-z])(?:version|ver|rev|v)[-_. ]?(\d+(?:\.\d+)*)(?!\d)", re.I)
_DECIMAL  = re.compile(r"(pre[-_ ]?)?(?<![\d.])(\d+\.\d+)(?![\d.])", re.I)   # 2.0, Pre 2.0
_CAMEL    = re.compile(r"(?<=[a-z])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])|(?<=[A-Za-z])(?=\d)|(?<=\d)(?=[A-Za-z])")


@dataclass(frozen=True)
class NameInfo:
    name: str
    facts: Dict[str, FrozenSet[str]]
    words: Tuple[str, ...]
    versions: FrozenSet[str]
    tokens: FrozenSet[str]
    letters: Counter = field(repr=False)         # pairs of letters, without dates and ignored words
    raw_letters: Counter = field(repr=False)     # pairs of letters of the name as it is


@dataclass
class Pair:
    current: int
    proposed: int
    score: float
    level: str           # "good" | "check"
    note: str = ""       # why it needs a check


def _bigrams(text: str) -> Counter:
    return Counter(text[i:i + 2] for i in range(len(text) - 1)) or Counter([text])

def _dice(a: Counter, b: Counter) -> float:
    total = sum(a.values()) + sum(b.values())
    return 2 * sum((a & b).values()) / total if total else 0.0


@lru_cache(maxsize=4096)
def _fix_typo(word: str) -> str:
    """'reatil' -> 'retail'. Only words nobody would mistake for another known one."""
    if word in _KNOWN or word in _GLUED or len(word) < 5 or word.isdigit():
        return word
    close = get_close_matches(word, _VOCAB, n=1, cutoff=0.82)
    return close[0] if close else word


def _split_codes(token: str) -> List[str]:
    """'KSBOP' -> KS, BOP (only whole codes, only in capitals)."""
    for code in _CODES:
        for state, line in ((token[:-len(code)], token[-len(code):]), (token[len(code):], token[:len(code)])):
            if line == code and state in STATES:
                return [state, line]
    return [token]


@lru_cache(maxsize=4096)
def read_name(filename: str) -> NameInfo:
    """What a file name says (see the top of this file)."""
    stem = os.path.splitext(filename)[0]
    text = stem
    for pattern in _DATES:
        text = pattern.sub(" ", text)
    text = _COPY_NO.sub(" ", text)
    versions = {f"v{m.group(1)}" for m in _VERSION.finditer(text)}
    text = _VERSION.sub(" ", text)
    versions |= {("pre" if m.group(1) else "") + m.group(2) for m in _DECIMAL.finditer(text)}
    text = _DECIMAL.sub(" ", text)

    raw = [t for part in re.split(r"[^A-Za-z0-9]+", text) for t in _CAMEL.split(part) if t]
    raw = [piece for t in raw for piece in _split_codes(t)]
    tokens: List[str] = []
    spelled: List[str] = []                       # the same tokens, as typed
    for t in raw:
        low = _fix_typo(t.lower())
        for piece in _GLUED.get(low, (low,)):
            tokens.append(piece); spelled.append(t)

    # known names first, longest first ("auto service" before "service")
    facts: Dict[str, set] = {f: set() for f in FACTS}
    left: List[int] = []
    i = 0
    while i < len(tokens):
        for size in range(min(_LONGEST, len(tokens) - i), 0, -1):
            hit = _PHRASES.get(tuple(tokens[i:i + size]))
            if hit:
                facts[hit[0]].add(hit[1]); i += size
                break
        else:
            left.append(i); i += 1

    # then two-letter states
    shouting = stem.upper() == stem
    sure, maybe = [], []
    for i in left:
        if tokens[i] in _STATE_CODES:
            clear = tokens[i] not in _WORD_STATES or (spelled[i].isupper() and not shouting)
            (sure if clear else maybe).append(i)
    if not sure and not facts["state"]:
        sure = [i for i in maybe if i in (0, len(tokens) - 1)][:1]
    facts["state"] |= {_STATE_CODES[tokens[i]] for i in sure}

    words = tuple(tokens[i] for i in left if i not in sure and tokens[i] not in IGNORED)
    plain = " ".join([v.lower() for f in FACTS for v in sorted(facts[f])] + sorted(words))
    return NameInfo(filename, {f: frozenset(v) for f, v in facts.items()}, words, frozenset(versions),
                    frozenset(tokens), _bigrams(plain), _bigrams(re.sub(r"\s+", " ", stem.lower())))


def conflict(a: NameInfo, b: NameInfo) -> Optional[str]:
    """The first fact both names state but disagree on ("state"), or None."""
    return next((f for f in FACTS if a.facts[f] and b.facts[f] and not a.facts[f] & b.facts[f]), None)


@lru_cache(maxsize=65536)
def _word_likeness(a: str, b: str) -> float:
    if a == b:
        return 1.0
    if a.isdigit() or b.isdigit():
        return 0.0
    short, long_ = sorted((a, b), key=len)
    if len(short) >= 3 and long_.startswith(short):      # "cov" / "coverage"
        return 0.85
    if len(short) < 4:
        return 0.0
    ratio = SequenceMatcher(None, a, b, autojunk=False).ratio()
    return ratio if ratio >= 0.78 else 0.0


def _initials(value: str) -> str:
    return "".join(w[0] for w in value.lower().split())


def similarity(a: NameInfo, b: NameInfo, weight_of=lambda word: WORD_WEIGHT) -> float:
    """0 to 1: how much the two names say the same thing."""
    said   = [0.0, 0.0]                                  # weight of what each name says ...
    shared = [0.0, 0.0]                                  # ... and of the part the other one says too
    used: Tuple[set, set] = (set(), set())               # words spent as initials of a program
    for fact, weight in FACTS.items():
        sides = (a.facts[fact], b.facts[fact])
        if all(sides):
            like = 2 * len(sides[0] & sides[1]) / (len(sides[0]) + len(sides[1]))
            for k in (0, 1):
                said[k] += weight; shared[k] += weight * like
        elif any(sides):
            # "RP" next to "Rating Plans": the short name in one, the full name in the other
            full = 0 if sides[0] else 1
            short = {_initials(v) for v in sides[full] if " " in v} & set((b, a)[full].words)
            if short:
                used[1 - full].update(short)
                for k in (0, 1):
                    said[k] += weight; shared[k] += weight * 0.8
            else:
                said[full] += ONE_SIDED * weight

    rest = [[w for w in info.words if w not in gone] for info, gone in zip((a, b), used)]
    for k in (0, 1):
        said[k] += sum(map(weight_of, rest[k]))
    likes = sorted(((_word_likeness(p, q), i, j) for i, p in enumerate(rest[0]) for j, q in enumerate(rest[1])),
                   key=lambda t: (-t[0], t[1], t[2]))
    done: Tuple[set, set] = (set(), set())
    for like, i, j in likes:
        if not like:
            break
        if i not in done[0] and j not in done[1]:
            done[0].add(i); done[1].add(j)
            shared[0] += like * weight_of(rest[0][i]); shared[1] += like * weight_of(rest[1][j])

    if not sum(said):                                    # nothing but dates and ignored words
        return 0.5 * _dice(a.raw_letters, b.raw_letters)
    # A short name that is all in a long one ("Symbols" / "Symbols table for the filing team")
    inside = max((shared[k] / said[k] for k in (0, 1) if said[k]), default=0.0)
    if a.versions or b.versions:
        for k in (0, 1):
            said[k] += VERSION_WEIGHT
            shared[k] += VERSION_WEIGHT if a.versions & b.versions else 0.0
    wording = (1 - INSIDE_SHARE) * sum(shared) / sum(said) + INSIDE_SHARE * inside
    return min(1.0, (1 - LETTERS_SHARE) * wording + LETTERS_SHARE * _dice(a.letters, b.letters))


def _best_assignment(value: np.ndarray) -> List[Tuple[int, int]]:
    """One-to-one pairs with the highest total value (Hungarian method)."""
    flipped = value.shape[0] > value.shape[1]
    cost = -(value.T if flipped else value)
    n, m = cost.shape
    u, v = np.zeros(n + 1), np.zeros(m + 1)
    match = np.zeros(m + 1, dtype=int); way = np.zeros(m + 1, dtype=int)
    for i in range(1, n + 1):
        match[0] = i; j0 = 0
        low = np.full(m + 1, np.inf); seen = np.zeros(m + 1, dtype=bool)
        while True:
            seen[j0] = True
            i0 = match[j0]
            reach = cost[i0 - 1] - u[i0] - v[1:]
            better = ~seen[1:] & (reach < low[1:])
            low[1:][better] = reach[better]; way[1:][better] = j0
            j1 = int(np.argmin(np.where(seen, np.inf, low)))
            step = low[j1]
            u[match[seen]] += step; v[seen] -= step; low[~seen] -= step
            j0 = j1
            if match[j0] == 0:
                break
        while j0:
            match[j0] = match[way[j0]]; j0 = way[j0]
    found = [(int(match[j]) - 1, j - 1) for j in range(1, m + 1) if match[j]]
    return sorted((j, i) if flipped else (i, j) for i, j in found)


def match_names(current: Sequence[str], proposed: Sequence[str],
                avoid: Iterable[Tuple[int, int]] = ()) -> List[Pair]:
    """The closest one-to-one pairs between two lists of file names, as indexes into
    them. `avoid` holds pairs that must not be suggested (the user broke them up)."""
    if not current or not proposed:
        return []
    cur, prop = [read_name(n) for n in current], [read_name(n) for n in proposed]
    avoid = set(avoid)

    # A word most files carry ("Nationwide") says little about which file is which.
    seen_in = Counter(w for info in cur + prop for w in set(info.words))
    count = len(cur) + len(prop)
    weights = {w: WORD_WEIGHT * (1.0 - 0.75 * (n - 1) / max(1, count - 1)) for w, n in seen_in.items()}

    score = np.zeros((len(cur), len(prop)))              # 0 = cannot be paired
    for i, a in enumerate(cur):
        for j, b in enumerate(prop):
            if (i, j) not in avoid and not conflict(a, b):
                score[i, j] = max(similarity(a, b, weights.__getitem__), 1e-6)

    value = np.where(score >= MIN_SCORE, score, 0.0) ** 3     # cubed: a very close pair is not given up for two so-so ones
    for i, j in zip(*np.nonzero(value)):                      # equally close: the nearer date / wording decides
        value[i, j] += 0.004 * _dice(cur[i].raw_letters, prop[j].raw_letters)
    chosen = [(i, j) for i, j in _best_assignment(value) if value[i, j] > 0]

    # one file left on each side, and nothing says they differ: they belong together
    left_c = set(range(len(cur))) - {i for i, _ in chosen}
    left_p = set(range(len(prop))) - {j for _, j in chosen}
    last = None
    if len(left_c) == len(left_p) == 1:
        i, j = left_c.pop(), left_p.pop()
        if score[i, j] > 0:
            last = (i, j); chosen.append(last)

    pairs = []
    for i, j in sorted(chosen):
        s = float(score[i, j])
        rivals = [(score[i, k], prop[k].name) for k in range(len(prop)) if k != j] + \
                 [(score[k, j], cur[k].name) for k in range(len(cur)) if k != i]
        close, rival = max(rivals, default=(0.0, ""))
        same_name = cur[i].name.lower() == prop[j].name.lower()
        if (i, j) == last:
            note = "Paired because they are the only two files left. The names have little in common."
        elif close >= s - CLOSE_CALL and not same_name:
            note = f"“{rival}” is an equally close name."
        elif s < CHECK_SCORE:
            note = "Closest name found, but the two names " + ("have little in common." if s < 0.55 else "are not fully alike.")
        else:
            note = ""
        pairs.append(Pair(i, j, s, "check" if note else "good", note))
    return pairs
