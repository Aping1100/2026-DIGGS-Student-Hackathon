"""
Geotechnical knowledge base.

knowledge/geotech_kb.json holds short, self-written method notes (formulas, limits,
where to look them up).  It does not contain text or figures copied from the books.
Every design tool cites the entries it uses by id.
"""

import json
import os
from functools import lru_cache
from typing import Any, Dict, List, Optional

_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "knowledge", "geotech_kb.json")


@lru_cache(maxsize=1)
def load() -> Dict[str, Any]:
    with open(_PATH, encoding="utf-8") as fh:
        return json.load(fh)


def _source_text(ref: List[str]) -> str:
    book, where = ref
    return f"{load()['sources'][book]['short']}, {where}"


def _expand(entry: Dict[str, Any]) -> Dict[str, Any]:
    return {**entry, "sources": [_source_text(s) for s in entry["sources"]]}


def entries(topic: Optional[str] = None, tool: Optional[str] = None) -> List[Dict[str, Any]]:
    out = []
    for e in load()["entries"]:
        if topic and e["topic"] != topic:
            continue
        if tool and tool not in e["tools"]:
            continue
        out.append(_expand(e))
    return out


def references(ids: List[str]) -> List[Dict[str, Any]]:
    """Entries for the given ids, in the given order. An unknown id is a programming error."""
    index = {e["id"]: e for e in load()["entries"]}
    return [_expand(index[i]) for i in dict.fromkeys(ids)]
