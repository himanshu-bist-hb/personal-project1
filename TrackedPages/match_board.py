"""The drag and drop board where the user reviews which files are compared.

review_matches() pairs the uploaded files by the closest name (file_match.py), shows
the board (board/index.html, a Streamlit component: plain HTML and JavaScript, nothing
to install or build) and returns the pairs as they stand, with the user's corrections.
"""
import hashlib
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import streamlit as st
import streamlit.components.v1 as components

from TrackedPages.file_match import FACT_NAMES, match_names, read_name

_board = components.declare_component("match_board", path=str(Path(__file__).parent / "board"))

Row = List[Optional[str]]      # [current file id, proposed file id]; None = empty place


@dataclass
class Matches:
    pairs: List[Tuple[object, object]]     # (current file, proposed file), in board order
    unpaired_current: List[object]
    unpaired_proposed: List[object]

    @property
    def key(self) -> Tuple[Tuple[str, str], ...]:
        """Same key = same pairs, whatever their order."""
        return tuple(sorted((_file_id(c), _file_id(p)) for c, p in self.pairs))


def _file_id(f) -> str:
    return str(getattr(f, "file_id", None) or f"{f.name}:{f.size}")


def _unique(files) -> Dict[str, object]:
    return {_file_id(f): f for f in files}


def _card(file_id: str, f) -> dict:
    """What the board shows and needs to know about one file."""
    facts = read_name(f.name).facts
    return {"id": file_id, "name": f.name,
            "tile": "/".join(sorted(facts["state"])) if len(facts["state"]) <= 2 else "",
            "says": " · ".join(v for k in facts if k != "state" for v in sorted(facts[k])),
            "facts": {k: sorted(v) for k, v in facts.items()}}


def _suggest(cur: Dict[str, object], prop: Dict[str, object], old: Optional[dict]) -> dict:
    """The starting board for these files. Corrections already made (old) are kept for
    the files that are still there, so adding one more file does not undo them."""
    cur_ids, prop_ids = list(cur), list(prop)
    kept: List[Row] = []
    confirmed: List[Row] = []
    avoid = set()
    if old:
        old_auto = {(c, p) for c, p, *_ in old["auto"]}
        old_now  = {(c, p) for c, p in old["rows"] if c and p}
        right = {(c, p) for c, p in old["confirmed"]}
        kept  = [[c, p] for c, p in old["rows"] if (c, p) in (old_now - old_auto) | right and c in cur and p in prop]
        confirmed = [row for row in kept if tuple(row) in right]
        avoid = {(c, p) for c, p in old_auto - old_now if c in cur and p in prop}

    def match(cs: List[str], ps: List[str], skip=()) -> List[list]:
        at_c, at_p = {c: i for i, c in enumerate(cs)}, {p: i for i, p in enumerate(ps)}
        found = match_names([cur[c].name for c in cs], [prop[p].name for p in ps],
                            [(at_c[c], at_p[p]) for c, p in skip if c in at_c and p in at_p])
        # the ones to check come first, the least alike on top
        found.sort(key=lambda m: (m.level != "check", m.score if m.level == "check" else 0))
        return [[cs[m.current], ps[m.proposed], round(m.score * 100), m.level, m.note] for m in found]

    def board(pairs: List[Row]) -> List[Row]:
        used = {x for row in pairs for x in row}
        return pairs + [[c, None] for c in cur_ids if c not in used] + [[None, p] for p in prop_ids if p not in used]

    auto = match(cur_ids, prop_ids)
    auto_rows = board([a[:2] for a in auto])
    if not kept and not avoid:
        return {"auto": auto, "auto_rows": auto_rows, "rows": auto_rows, "confirmed": []}
    taken = {x for row in kept for x in row}
    rest = match([c for c in cur_ids if c not in taken], [p for p in prop_ids if p not in taken], avoid)
    known = {(a[0], a[1]) for a in auto}
    auto += [a for a in rest if (a[0], a[1]) not in known]       # so that they show their score too
    return {"auto": auto, "auto_rows": auto_rows, "rows": board([a[:2] for a in rest] + kept),
            "confirmed": confirmed}


def _valid_rows(rows, cur: Dict[str, object], prop: Dict[str, object]) -> bool:
    """Every file exactly once, on its own side."""
    try:
        return (sorted(c for c, _ in rows if c) == sorted(cur) and sorted(p for _, p in rows if p) == sorted(prop))
    except (TypeError, ValueError):
        return False


def review_matches(current_files, proposed_files, key: str) -> Matches:
    cur, prop = _unique(current_files), _unique(proposed_files)
    signature = hashlib.sha1("|".join([*cur, "//", *prop]).encode("utf-8")).hexdigest()[:16]

    store = f"_{key}_state"
    state = st.session_state.get(store)
    if state is None or state["signature"] != signature:
        state = {"signature": signature, **_suggest(cur, prop, state)}
        st.session_state[store] = state

    moved = _board(signature=signature, current=[_card(i, f) for i, f in cur.items()],
                   proposed=[_card(i, f) for i, f in prop.items()], auto=state["auto"],
                   autoRows=state["auto_rows"], rows=state["rows"], confirmed=state["confirmed"],
                   factNames=FACT_NAMES, key=key, default=None)
    # an answer for earlier files can still be around right after an upload: not for this board
    if moved and moved.get("signature") == signature and _valid_rows(moved.get("rows"), cur, prop):
        state["rows"]      = [list(r) for r in moved["rows"]]
        state["confirmed"] = [list(r) for r in moved.get("confirmed", []) if list(r) in state["rows"]]

    rows = state["rows"]
    return Matches(pairs=[(cur[c], prop[p]) for c, p in rows if c and p],
                   unpaired_current=[cur[c] for c, p in rows if c and not p],
                   unpaired_proposed=[prop[p] for c, p in rows if p and not c])
