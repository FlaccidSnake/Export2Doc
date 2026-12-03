"""Pure export logic with no Anki imports, so it can be tested on its own.

build_document(notes, settings) -> (blocks, stats)

blocks are dicts:
    {"type": "heading",   "level": 1-9, "text": str}
    {"type": "paragraph", "runs": [{"text": str, "b": True, "i": True, "u": True, "sup": True, "sub": True}, ...]}
(a run only carries the formatting keys that are on; "\\n" in text is a line break, "\\t" a tab)
"""
import re
from html.parser import HTMLParser
from typing import Dict, List, Optional, Tuple
from urllib.parse import unquote

NOFLAGS = frozenset()
Run = Tuple[str, frozenset]

_SOUND = re.compile(r"\[sound:[^\]]*\]")
_BLOCK = {"div", "p", "li", "tr", "ul", "ol", "table", "blockquote", "h1", "h2", "h3", "h4", "h5", "h6"}
_VOID = {"hr", "input", "meta", "link", "wbr", "col", "area", "base", "embed", "source", "track"}
_SKIP = {"style", "script"}


# --- HTML -> runs ---

class _Conv(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.runs: List[Run] = []
        self.stack: List[Tuple[str, frozenset]] = []
        self.skip = 0

    def _flags(self) -> frozenset:
        f = set()
        for _t, fl in self.stack:
            f |= fl
        return frozenset(f)

    def _emit(self, text: str):
        if text:
            self.runs.append((text, self._flags()))

    def _at_line_start(self) -> bool:
        return not self.runs or self.runs[-1][0].endswith("\n")

    def _nl(self):
        if not self._at_line_start():
            self.runs.append(("\n", NOFLAGS))

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        a = dict(attrs)
        if tag in _SKIP:
            self.skip += 1
            return
        if self.skip:
            return
        if tag == "br":
            self.runs.append(("\n", NOFLAGS))
            return
        if tag == "img":
            name = unquote((a.get("src") or "").split("?")[0].split("/")[-1])
            if name:
                self._emit(f"({name})")
            return
        if tag in _VOID:
            return
        flags = set()
        if tag in ("b", "strong"):
            flags.add("b")
        elif tag in ("i", "em"):
            flags.add("i")
        elif tag == "u":
            flags.add("u")
        elif tag == "sup":
            flags.add("sup")
        elif tag == "sub":
            flags.add("sub")
        style = (a.get("style") or "").lower()
        if style:
            if re.search(r"font-weight:\s*(bold|[6-9]00)", style):
                flags.add("b")
            if re.search(r"font-style:\s*italic", style):
                flags.add("i")
            if re.search(r"text-decoration[^;]*underline", style):
                flags.add("u")
            if re.search(r"vertical-align:\s*super", style):
                flags.add("sup")
            if re.search(r"vertical-align:\s*sub", style):
                flags.add("sub")
        if tag in _BLOCK:
            self._nl()
        if tag == "li":
            self._emit("• ")
        self.stack.append((tag, frozenset(flags)))

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in _SKIP:
            self.skip = max(0, self.skip - 1)
            return
        if self.skip:
            return
        for i in range(len(self.stack) - 1, -1, -1):
            if self.stack[i][0] == tag:
                del self.stack[i:]
                break
        if tag in _BLOCK:
            self._nl()

    def handle_data(self, data):
        if self.skip:
            return
        text = re.sub(r"\s+", " ", data)
        if self._at_line_start():
            text = text.lstrip(" ")
        self._emit(text)


def _trim(runs: List[Run]) -> List[Run]:
    runs = [r for r in runs if r[0]]
    while runs and not runs[-1][0].strip(" \n"):
        runs.pop()
    if runs:
        runs[-1] = (runs[-1][0].rstrip(" \n"), runs[-1][1])
    while runs and not runs[0][0].strip(" \n"):
        runs.pop(0)
    if runs:
        runs[0] = (runs[0][0].lstrip(" \n"), runs[0][1])
    return runs


def html_to_runs(s: str, remove_breaks: bool = False) -> List[Run]:
    p = _Conv()
    p.feed(_SOUND.sub("", s or ""))
    p.close()
    runs = _trim(p.runs)
    if remove_breaks:
        runs = _trim([(re.sub(r"\s*\n\s*", " ", t), f) for t, f in runs])
    return runs


def _plain(runs: List[Run]) -> str:
    return "".join(t for t, _ in runs)


def _lit(text: str) -> List[Run]:
    return [(text, NOFLAGS)] if text else []


def _join(parts: List[List[Run]], delim: str) -> List[Run]:
    out: List[Run] = []
    for p in parts:
        if not _plain(p).strip():
            continue
        if out:
            out += _lit(delim)
        out += p
    return out


# --- cloze ---

_CLOZE_OPEN = re.compile(r"\{\{c(\d+)::")


def find_clozes(s: str) -> List[dict]:
    """Nesting-aware cloze parser. Returns a tree of {n,start,content_start,sep,end,close_end,children}."""
    stack: List[Optional[dict]] = []
    found: List[dict] = []
    i = 0
    while i < len(s):
        if s.startswith("{{", i):
            m = _CLOZE_OPEN.match(s, i)
            if m:
                stack.append({"n": int(m.group(1)), "start": i, "content_start": m.end(),
                              "sep": None, "children": []})
                i = m.end()
            else:
                stack.append(None)
                i += 2
        elif s.startswith("}}", i):
            if stack:
                c = stack.pop()
                if c:
                    c["end"] = i
                    c["close_end"] = i + 2
                    found.append(c)
            i += 2
        elif s.startswith("::", i) and stack and stack[-1] and stack[-1]["sep"] is None:
            stack[-1]["sep"] = i
            i += 2
        else:
            i += 1
    found.sort(key=lambda c: c["start"])
    roots: List[dict] = []
    chain: List[dict] = []
    for c in found:
        while chain and chain[-1]["close_end"] <= c["start"]:
            chain.pop()
        (chain[-1]["children"] if chain else roots).append(c)
        chain.append(c)
    return roots


def cloze_numbers(tree: List[dict]) -> List[int]:
    nums = set()

    def walk(nodes):
        for c in nodes:
            nums.add(c["n"])
            walk(c["children"])
    walk(tree)
    return sorted(nums)


def question_pieces(text: str, tree: List[dict], hidden: int) -> list:
    """Pieces ('s', a, b) = slice of source, ('l', text, ref_index) = literal; cloze `hidden` shown as [...]/[hint]."""
    out: list = []

    def walk(a, b, nodes):
        pos = a
        for c in nodes:
            if c["start"] > pos:
                out.append(("s", pos, c["start"]))
            if c["n"] == hidden:
                if c["sep"] is not None and c["end"] > c["sep"] + 2:
                    out.extend([("l", "[", c["start"]), ("s", c["sep"] + 2, c["end"]), ("l", "]", c["start"])])
                else:
                    out.append(("l", "[...]", c["start"]))
            else:
                walk(c["content_start"], c["sep"] if c["sep"] is not None else c["end"], c["children"])
            pos = c["close_end"]
        if pos < b:
            out.append(("s", pos, b))

    walk(0, len(text), tree)
    return out


def _slice_runs(runs: List[Run], a: int, b: int) -> List[Run]:
    out, pos = [], 0
    for t, f in runs:
        lo, hi = max(a, pos), min(b, pos + len(t))
        if lo < hi:
            out.append((t[lo - pos:hi - pos], f))
        pos += len(t)
        if pos >= b:
            break
    return out


def _flags_at(runs: List[Run], idx: int) -> frozenset:
    pos = 0
    for t, f in runs:
        if pos <= idx < pos + len(t):
            return f
        pos += len(t)
    return NOFLAGS


def _apply_pieces(runs: List[Run], pieces: list) -> List[Run]:
    out: List[Run] = []
    for p in pieces:
        if p[0] == "s":
            out += _slice_runs(runs, p[1], p[2])
        else:
            out.append((p[1], _flags_at(runs, p[2])))
    return out


# --- per-note paragraphs ---

def _field_runs(note: dict, name: str, rb: bool) -> List[Run]:
    return html_to_runs(note["fields"].get(name, ""), rb)


def _cloze_paragraphs(note, card, s, stats) -> List[List[Run]]:
    rb, delim = s["remove_line_breaks"], s["delimiter"]
    main = _field_runs(note, card["question"][0], rb)
    if not _plain(main).strip():
        stats["placeholders"] += 1
        main = _lit("QUESTION")
    extras = _join([_field_runs(note, f, rb) for f in card["answer"]], delim)
    answer = main + (_lit(delim) + extras if extras else [])
    text = _plain(main)
    tree = find_clozes(text)
    nums = cloze_numbers(tree)
    if s["cloze_mode"] == "merged" or not nums:
        return [answer]
    paras: List[List[Run]] = []
    for n in nums:
        paras.append(_apply_pieces(main, question_pieces(text, tree, n)))
        paras.append(answer)
    return paras


def _basic_paragraphs(note, card, s, stats) -> List[List[Run]]:
    rb, delim = s["remove_line_breaks"], s["delimiter"]
    q = _join([_field_runs(note, f, rb) for f in card["question"]], delim)
    a = _join([_field_runs(note, f, rb) for f in card["answer"]], delim)
    if not q:
        stats["placeholders"] += 1
        q = _lit("QUESTION")
    if not a:
        stats["placeholders"] += 1
        a = _lit("ANSWER")
    if s["basic_mode"] == "split":
        return [q, a]
    if s.get("wrapper"):
        a = _lit(s["wrapper"][0]) + a + _lit(s["wrapper"][1])
    return [q + _lit(delim) + a]


def _natural(s: str) -> list:
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def _to_dicts(runs: List[Run]) -> List[dict]:
    out: List[dict] = []
    for t, f in runs:
        if not t:
            continue
        if out and out[-1]["_f"] == f:
            out[-1]["text"] += t
        else:
            out.append({"text": t, "_f": f})
    for r in out:
        for flag in r.pop("_f"):
            r[flag] = True
    return out


# --- document ---

def build_document(notes: List[dict], settings: dict) -> Tuple[List[dict], dict]:
    segs: List[str] = settings["tag_path"]
    n = len(segs)
    depth = max(1, min(9, int(settings["heading_depth"])))
    alpha = settings.get("ordering") == "alpha"
    stats = {"notes_exported": 0, "unmatched_skipped": 0, "other_count": 0,
             "placeholders": 0, "paragraphs": 0}

    def make_entry(note) -> Optional[dict]:
        nts = settings["notetypes"].get(note["ntid"])
        if not nts:
            return None
        paras: List[List[Run]] = []
        if nts["is_cloze"]:
            paras = _cloze_paragraphs(note, nts["cards"][0], settings, stats)
        else:
            for card in nts["cards"]:
                if card["export"] and (not note["card_ords"] or card["ord"] in note["card_ords"]):
                    paras += _basic_paragraphs(note, card, settings, stats)
        if not paras:
            return None
        return {"id": note["id"], "paras": paras, "key": _natural(_plain(paras[0]))}

    root = {"name": None, "children": {}, "entries": []}
    other: List[dict] = []
    for note in notes:
        entry = make_entry(note)
        if entry is None:
            continue
        paths: Dict[tuple, List[str]] = {}
        for tag in note["tags"]:
            parts = tag.split("::")
            low = [p.lower() for p in parts]
            idx = next((i for i in range(len(low) - n + 1) if low[i:i + n] == segs), None)
            if idx is None:
                continue
            path = parts[idx:idx + depth]
            paths.setdefault(tuple(p.lower() for p in path), path)
        if not paths:
            other.append(entry)
            continue
        for path in paths.values():
            node = root
            for part in path:
                node = node["children"].setdefault(
                    part.lower(), {"name": part, "children": {}, "entries": []})
            node["entries"].append(entry)

    blocks: List[dict] = []
    written = set()

    def write_entries(entries):
        entries = sorted(entries, key=(lambda e: (e["key"], e["id"])) if alpha else (lambda e: e["id"]))
        for e in entries:
            written.add(e["id"])
            for p in e["paras"]:
                blocks.append({"type": "paragraph", "runs": _to_dicts(p)})
                stats["paragraphs"] += 1

    def emit(node, level):
        if level > 0:
            blocks.append({"type": "heading", "level": level, "text": node["name"].replace("_", " ")})
        write_entries(node["entries"])
        for child in sorted(node["children"].values(), key=lambda c: _natural(c["name"])):
            emit(child, level + 1)

    emit(root, 0)
    stats["other_count"] = len(other)
    if other:
        if settings.get("skip_other"):
            stats["unmatched_skipped"] = len(other)
        else:
            blocks.append({"type": "heading", "level": 1, "text": "Other"})
            write_entries(other)
    stats["notes_exported"] = len(written)
    return blocks, stats
