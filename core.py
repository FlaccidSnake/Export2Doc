"""Pure export logic with no Anki imports, so it can be tested on its own.

build_document(notes, settings) -> (blocks, stats)

blocks are dicts:
    {"type": "heading",   "level": 1-10, "text": str}   (level 1 = Title, level n = Heading n-1)
    {"type": "paragraph", "runs": [{"text": str, "b": True, "i": True, "u": True, "sup": True, "sub": True}, ...]}
(a run only carries the formatting keys that are on, plus optional "size" (pt), "color" and "highlight" (RRGGBB), "font" (name);
"\\n" in text is a line break, "\\t" a tab). Run keys: b i u strike sup sub size color.
"""
import random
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
        elif tag in ("u", "ins"):
            flags.add("u")
        elif tag in ("s", "strike", "del"):
            flags.add("strike")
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
            if re.search(r"text-decoration[^;]*line-through", style):
                flags.add("strike")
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


def _fmt_flags(fm: dict) -> frozenset:
    """Formatting flags a field's settings add to its text, wrappers and delimiter."""
    flags = {k for k in ("b", "i", "u", "strike") if fm.get(k)}
    if fm.get("size"):
        flags.add(f"size:{int(fm['size'])}")
    if fm.get("color"):
        flags.add("color:" + str(fm["color"]).lstrip("#").upper())
    if fm.get("hl"):
        flags.add("hl:" + str(fm["hl"]).lstrip("#").upper())
    return frozenset(flags)


def _styled(runs: List[Run], fm: dict) -> List[Run]:
    """Apply a field's wrapper and formatting to all its runs."""
    if not runs or not fm:
        return runs
    if fm.get("wrap"):
        runs = [(fm["wrap"][0], NOFLAGS)] + runs + [(fm["wrap"][1], NOFLAGS)]
    extra = _fmt_flags(fm)
    return [(t, f | extra) for t, f in runs]


def _with_font(runs: List[Run], name: str) -> List[Run]:
    """Give every run the question or answer font from the config (no-op if none is set)."""
    if not name:
        return runs
    extra = frozenset({f"font:{name}"})
    return [(t, f | extra) for t, f in runs]


def _part(note: dict, name: str, card: dict, rb: bool, default_delim: str):
    """(runs, delimiter placed after this field, formatting flags of the field)."""
    fm = card.get("fmt", {}).get(name, {})
    runs = _styled(html_to_runs(note["fields"].get(name, ""), rb), fm)
    return runs, (fm.get("delim") or default_delim), _fmt_flags(fm)


def _join(parts) -> Tuple[List[Run], Optional[str], frozenset]:
    """Join non-empty parts; each delimiter carries the formatting of the field it follows.
    Returns (runs, last delimiter used, that field's flags)."""
    out: List[Run] = []
    last, last_flags = None, NOFLAGS
    for runs, delim, flags in parts:
        if not _plain(runs).strip():
            continue
        if out and last:
            out.append((last, last_flags))
        out += runs
        last, last_flags = delim, flags
    return out, last, last_flags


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


def _plain_range(a: int, b: int, nodes: List[dict], out: list):
    """Pieces for text[a:b] with any nested cloze wrappers removed (their text is kept)."""
    pos = a
    for c in nodes:
        if c["start"] > pos:
            out.append(("s", pos, c["start"]))
        _plain_range(c["content_start"], c["sep"] if c["sep"] is not None else c["end"], c["children"], out)
        pos = c["close_end"]
    if pos < b:
        out.append(("s", pos, b))


def bank_pieces(text: str, tree: List[dict], numbered: bool):
    """Word-bank mode: every top-level cloze becomes a blank ([1: ...] when numbered, else [...]).
    Returns (question pieces, one list of pieces per blank holding the text that was removed)."""
    out: list = []
    items: List[list] = []
    pos = 0
    for k, c in enumerate(tree, 1):
        if c["start"] > pos:
            out.append(("s", pos, c["start"]))
        head = f"[{k}: " if numbered else "["
        if c["sep"] is not None and c["end"] > c["sep"] + 2:
            out.extend([("l", head, c["start"]), ("s", c["sep"] + 2, c["end"]), ("l", "]", c["start"])])
        else:
            out.append(("l", head + "...]", c["start"]))
        item: list = []
        _plain_range(c["content_start"], c["sep"] if c["sep"] is not None else c["end"], c["children"], item)
        items.append(item)
        pos = c["close_end"]
    if pos < len(text):
        out.append(("s", pos, len(text)))
    return out, items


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

def _bank_paragraphs(front_builder, main, text, tree, answer, bank, s) -> List[List[Run]]:
    """Front with numbered (or plain) blanks, then the bank in place of the back, then optionally the full back."""
    shuffle, inline = bool(bank.get("shuffle")), bank.get("layout") == "inline"
    q_pieces, item_pieces = bank_pieces(text, tree, numbered=not shuffle)
    question = front_builder(_apply_pieces(main, q_pieces))
    items = [_trim(_apply_pieces(main, p)) for p in item_pieces]
    order = list(range(len(items)))
    if shuffle:
        rng = random.Random()
        for _ in range(10):  # make sure the shuffled order really differs from the original
            rng.shuffle(order)
            if order != sorted(order):
                break

    def entry(pos: int, idx: int) -> List[Run]:
        if not shuffle:
            return [(f"{pos + 1}. ", NOFLAGS)] + items[idx]  # numbers match the blanks
        return ([] if inline else [("• ", NOFLAGS)]) + items[idx]

    bold = frozenset({"b"})
    runs: List[Run] = []
    if inline or s["remove_line_breaks"]:
        runs.append(("Bank: ", bold))
        joiner = (bank.get("delim") or "; ") if inline else " "
        for pos, idx in enumerate(order):
            if pos:
                runs.append((joiner, NOFLAGS))
            runs += entry(pos, idx)
    else:
        runs.append(("Bank:", bold))
        for pos, idx in enumerate(order):
            runs.append(("\n", NOFLAGS))
            runs += entry(pos, idx)
    paras = [question, _with_font(runs, s.get("answer_font", ""))]
    if bank.get("full"):
        paras.append(answer)
    return paras


def _cloze_paragraphs(note, card, s, stats, nts) -> List[List[Run]]:
    rb, dd = s["remove_line_breaks"], s["delimiter"]
    front_fields = card.get("front") if "front" in card else card.get("question", [])
    back_fields = card.get("back") if "back" in card else card.get("answer", [])
    cloze_field = nts.get("locked_field") or (front_fields[0] if front_fields else None)

    main, md, mf = _part(note, cloze_field, card, rb, dd)
    if not _plain(main).strip():
        stats["placeholders"] += 1
        main, md, mf = _lit("QUESTION"), dd, NOFLAGS

    back_parts = [(main, md, mf) if f == cloze_field else _part(note, f, card, rb, dd) for f in back_fields]
    back_runs, _d, _f = _join(back_parts)
    if not back_runs:
        stats["placeholders"] += 1
        back_runs = _lit("ANSWER")
    answer = _with_font(back_runs, s.get("answer_font", ""))

    text = _plain(main)
    tree = find_clozes(text)
    nums = cloze_numbers(tree)
    if nts.get("mode", "merged") == "merged" or not nums:
        seen = set()
        merged_fields = []
        for f in front_fields + back_fields:
            if f not in seen:
                seen.add(f)
                merged_fields.append(f)
        order = card.get("order") or merged_fields
        ordered_merged = [f for f in order if f in seen] + [f for f in merged_fields if f not in order]
        merged_parts = [(main, md, mf) if f == cloze_field else _part(note, f, card, rb, dd)
                        for f in ordered_merged]
        merged_runs, _d, _f = _join(merged_parts)
        return [_with_font(merged_runs or back_runs, s.get("answer_font", ""))]

    def build_front(cloze_runs: List[Run]) -> List[Run]:
        front_parts = [(cloze_runs, md, mf) if f == cloze_field else _part(note, f, card, rb, dd)
                       for f in front_fields]
        joined, _d, _f = _join(front_parts)
        if not joined:
            stats["placeholders"] += 1
            joined = _lit("QUESTION")
        return _with_font(joined, s.get("question_font", ""))

    bank = nts.get("bank") or {}
    if bank.get("on") and len(tree) >= 2:  # a bank of one item would just give the answer away
        return _bank_paragraphs(build_front, main, text, tree, answer, bank, s)
    paras: List[List[Run]] = []
    for n in nums:
        paras.append(build_front(_apply_pieces(main, question_pieces(text, tree, n))))
        paras.append(answer)
    return paras


def _basic_paragraphs(note, card, s, stats, mode) -> List[List[Run]]:
    rb, dd = s["remove_line_breaks"], s["delimiter"]
    front_fields = card.get("front") if "front" in card else card.get("question", [])
    back_fields = card.get("back") if "back" in card else card.get("answer", [])
    q, qd, qf = _join([_part(note, f, card, rb, dd) for f in front_fields])
    a, _d, _f = _join([_part(note, f, card, rb, dd) for f in back_fields])
    if not q:
        stats["placeholders"] += 1
        q, qd, qf = _lit("QUESTION"), dd, NOFLAGS
    if not a:
        stats["placeholders"] += 1
        a = _lit("ANSWER")
    qfont, afont = s.get("question_font", ""), s.get("answer_font", "")
    if mode == "split":
        return [_with_font(q, qfont), _with_font(a, afont)]
    return [_with_font(q + ([(qd, qf)] if qd else []), qfont) + _with_font(a, afont)]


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
            if flag.startswith("size:"):
                r["size"] = int(flag[5:])
            elif flag.startswith("color:"):
                r["color"] = flag[6:]
            elif flag.startswith("hl:"):
                r["highlight"] = flag[3:]
            elif flag.startswith("font:"):
                r["font"] = flag[5:]
            else:
                r[flag] = True
    return out


# --- document ---

def build_document(notes: List[dict], settings: dict) -> Tuple[List[dict], dict]:
    segs: List[str] = settings["tag_path"]
    n = len(segs)
    depth = max(1, min(10, int(settings["heading_depth"])))
    alpha = settings.get("ordering") == "alpha"
    stats = {"notes_exported": 0, "unmatched_skipped": 0, "other_count": 0,
             "placeholders": 0, "paragraphs": 0}

    def make_entry(note) -> Optional[dict]:
        nts = settings["notetypes"].get(note["ntid"])
        if not nts:
            return None
        paras: List[List[Run]] = []
        if nts["is_cloze"]:
            paras = _cloze_paragraphs(note, nts["cards"][0], settings, stats, nts)
        else:
            for card in nts["cards"]:
                if card["export"] and (not note["card_ords"] or card["ord"] in note["card_ords"]):
                    paras += _basic_paragraphs(note, card, settings, stats, nts.get("mode", "merged"))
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