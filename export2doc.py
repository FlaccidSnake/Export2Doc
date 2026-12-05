"""Export selected notes to .docx: browser hook and dialog (UI layer). File: export2doc.py

The heavy lifting lives in two modules that are written separately:
    core.build_document(notes, settings) -> (blocks, stats)
    docx_writer.write_docx(path, blocks)
They are imported lazily at export time.
"""
import html
import os
import re
import textwrap
import traceback
from typing import Dict, List, Optional

from aqt import mw, gui_hooks, theme
from aqt.qt import *
from aqt.utils import qconnect, showWarning, tooltip

try:
    from .config_dialog import show_config_dialog
except ImportError:  # config_dialog.py not written yet: Anki's JSON editor is used
    show_config_dialog = None

DEFAULT_CONFIG = {
    "heading_depth": 4,
    "card_ordering": "creation",
    "skip_other_section": False,
    "merged_default": True,
    "field_delimiter": " — ",
    "bank_delimiter": "; ",
    "remove_line_breaks": False,
    "question_font": "",
    "answer_font": "",
    "last_export_dir": "",
    "saved_notetypes": {},
}

IMAGE_OCCLUSION_KIND = 6  # originalStockKind of the stock Image Occlusion note type
MODEL_CLOZE = 1

# Per-session settings, keyed by note type id. Never written to disk.
_SESSION: Dict[int, "NTState"] = {}


# --- CONFIG / SMALL HELPERS ---

def get_config() -> dict:
    conf = dict(DEFAULT_CONFIG)
    conf.update(mw.addonManager.getConfig(mw.addonManager.addonFromModule(__name__)) or {})
    return conf


def _split_path(text: str) -> List[str]:
    return [p.strip().lower() for p in text.split("::") if p.strip()]


def tag_matches(tag: str, segs: List[str]) -> bool:
    """True if the segments occur consecutively, at any depth, in the tag (case-insensitive)."""
    parts = [p.lower() for p in tag.split("::")]
    n = len(segs)
    return n > 0 and any(parts[i:i + n] == segs for i in range(len(parts) - n + 1))


def _unescape(s: str) -> str:
    return s.replace("\\t", "\t").replace("\\n", "\n")


def _show_escaped(s: str) -> str:
    return s.replace("\t", "\\t").replace("\n", "\\n")


_FIELD_REF = re.compile(r"\{\{([^}]+)\}\}")


def _default_question(qfmt: str, fields: List[str]) -> Optional[str]:
    """First field referenced on the card's front template."""
    for m in _FIELD_REF.finditer(qfmt):
        tok = m.group(1).strip()
        if not tok or tok[0] in "#^/":
            continue
        name = tok.split(":")[-1].strip()
        if name in fields:
            return name
    return None


# --- SESSION STATE ---

WRAPPERS = {
    "none": ("None", None),
    "paren": ("( )", ("(", ")")),
    "square": ("[ ]", ("[", "]")),
    "curly": ("{ }", ("{", "}")),
    "angle": ("< >", ("<", ">")),
    "dquote": ("“ ”", ("“", "”")),
    "squote": ("‘ ’", ("‘", "’")),
    "sdquote": ("\" \"", ('"', '"')),
    "ssquote": ("' '", ("'", "'")),
    "guil": ("« »", ("«", "»")),
}


def _clean_fmt(v) -> dict:
    """Validate one field's saved settings: wrap key, delim, size, colour, b/i/u/strike."""
    if not isinstance(v, dict):
        return {}
    out = {}
    if v.get("wrap") in WRAPPERS and v["wrap"] != "none":
        out["wrap"] = v["wrap"]
    if isinstance(v.get("delim"), str) and v["delim"]:
        out["delim"] = v["delim"]
    if isinstance(v.get("size"), int) and not isinstance(v["size"], bool) and 1 <= v["size"] <= 72:
        out["size"] = v["size"]
    for ck in ("color", "hl"):
        if isinstance(v.get(ck), str) and re.fullmatch(r"[0-9A-Fa-f]{6}", v[ck]):
            out[ck] = v[ck].upper()
    for k in ("b", "i", "u", "strike"):
        if v.get(k) is True:
            out[k] = True
    return out


def _resolve_fmt(card: "CardState") -> dict:
    """Per-field settings in the form core.py expects (wrapper pair, unescaped delimiter)."""
    out = {}
    for f, d in card.fmt.items():
        e = {}
        pair = WRAPPERS.get(d.get("wrap", "none"), (None, None))[1]
        if pair:
            e["wrap"] = list(pair)
        if d.get("delim"):
            e["delim"] = _unescape(d["delim"])
        for k in ("size", "color", "hl", "b", "i", "u", "strike"):
            if d.get(k):
                e[k] = d[k]
        if e:
            out[f] = e
    return out


NT_KEY = "__nt__"  # note-type level entry inside a saved note type
BANK_DEFAULT = {"on": False, "layout": "list", "shuffle": False, "full": False, "delim": ""}


def _default_mode() -> str:
    return "merged" if get_config().get("merged_default", True) else "split"


def _cloze_field(qfmt: str, fields: List[str]) -> Optional[str]:
    """The field used with the cloze filter, e.g. {{cloze:Text}} (not just the first field on the template)."""
    for m in _FIELD_REF.finditer(qfmt):
        parts = [p.strip() for p in m.group(1).split(":")]
        if "cloze" in parts[:-1] and parts[-1] in fields:
            return parts[-1]
    return _default_question(qfmt, fields)


class CardState:
    def __init__(self, ord_: int, name: str, default_q: Optional[str], fields: List[str], is_cloze: bool = False):
        self.ord = ord_
        self.name = name
        self.fields = fields
        self.default_q = default_q
        self.is_cloze = is_cloze
        self.export = True
        self.reset()

    def default_front(self) -> set:
        if self.default_q:
            return {self.default_q}
        return {self.fields[0]} if self.fields else set()

    def default_back(self) -> set:
        if self.is_cloze:
            return set(self.fields)
        return set(self.fields) - self.default_front()

    def reset(self):
        self.ignored = set()
        self.order = list(self.fields)     # output order of all fields
        self.fset = self.default_front()   # fields shown on the front paragraph
        self.bset = self.default_back()    # fields shown on the back paragraph
        self.fmt = {}  # field -> {wrap, delim, size, color, hl, b, i, u, strike}

    def is_default(self) -> bool:
        return (self.export and not self.ignored and self.order == self.fields
                and self.fset == self.default_front() and self.bset == self.default_back()
                and not self.fmt)


class NTState:
    def __init__(self, nt: dict, signature):
        self.id = nt["id"]
        self.name = nt["name"]
        self.signature = signature
        self.is_cloze = nt.get("type") == MODEL_CLOZE
        self.fields = [f["name"] for f in nt["flds"]]
        self.cards = [
            CardState(
                t["ord"],
                t["name"],
                (_cloze_field if self.is_cloze else _default_question)(t["qfmt"], self.fields),
                self.fields,
                is_cloze=self.is_cloze,
            )
            for t in nt["tmpls"]
        ]
        self.current = 0  # index of the card shown in the dropdown
        self.expanded = False
        self.mode = _default_mode()  # merged / split
        self.bank = dict(BANK_DEFAULT)  # word-bank options (cloze types)
        # for cloze types this field holds the cloze text and cannot be ignored or removed from Front
        self.locked_field = (self.cards[0].default_q or self.fields[0]) if self.is_cloze else None
        if self.locked_field:
            for c in self.cards:
                c.fset.add(self.locked_field)

    @property
    def multi_card(self) -> bool:
        return not self.is_cloze and len(self.cards) > 1

    def shown_card(self) -> CardState:
        return self.cards[self.current]

    def split(self, card: CardState):
        """(front_fields, back_fields) in output order, ignored fields removed."""
        avail = [f for f in card.order if f not in card.ignored]
        front = [f for f in avail if f in card.fset]
        back = [f for f in avail if f in card.bset]
        if self.is_cloze and self.locked_field and self.locked_field not in front:
            front = [self.locked_field] + front
        if not front and avail:
            front = [avail[0]]
        if not back and avail:
            back = [avail[-1]]
        return front, back

    def toggle_ignore(self, field: str):
        if field == self.locked_field:
            return
        c = self.shown_card()
        (c.ignored.discard if field in c.ignored else c.ignored.add)(field)

    def set_fmt(self, field: str, key: str, value):
        """Set (or clear, for None/''/False/'none') one formatting key of a field on the shown card."""
        c = self.shown_card()
        d = c.fmt.setdefault(field, {})
        if value in (None, "", False, "none"):
            d.pop(key, None)
        else:
            d[key] = value
        if not d:
            c.fmt.pop(field, None)

    def set_export(self, idx: int, value: bool) -> bool:
        if not value and sum(1 for c in self.cards if c.export) <= 1:
            return False
        self.cards[idx].export = value
        return True

    def reset_card(self):
        self.shown_card().reset()
        if self.locked_field:
            self.shown_card().fset.add(self.locked_field)

    def apply_to_all(self) -> int:
        """Copy the shown card's field settings to every other exported card. Returns how many changed."""
        src = self.shown_card()
        n = 0
        for c in self.cards:
            if c is src or not c.export:
                continue
            c.ignored = set(src.ignored)
            c.order = list(src.order)
            c.fset = set(src.fset)
            c.bset = set(src.bset)
            c.fmt = {k: dict(v) for k, v in src.fmt.items()}
            n += 1
        return n

    # -- saving to config (only non-default cards are stored, keeping config.json small)
    def to_saved(self) -> dict:
        out = {}
        for c in self.cards:
            if c.is_default():
                continue
            d = {}
            if not c.export:
                d["export"] = False
            if c.ignored:
                d["ignored"] = sorted(c.ignored)
            if c.order != self.fields:
                d["order"] = list(c.order)
            if c.fset != c.default_front():
                d["front"] = [f for f in c.order if f in c.fset]
            if c.bset != c.default_back():
                d["back"] = [f for f in c.order if f in c.bset]
            if c.fmt:
                d["fmt"] = {k: dict(v) for k, v in c.fmt.items()}
            out[c.name] = d
        nt = {}
        if self.mode != _default_mode():
            nt["mode"] = self.mode
        bank = {k: v for k, v in self.bank.items() if v != BANK_DEFAULT[k]}
        if bank:
            nt["bank"] = bank
        if nt:
            out[NT_KEY] = nt
        return out

    def apply_saved(self, saved: dict):
        by_name = {c.name: c for c in self.cards}
        nt = saved.get(NT_KEY)
        if isinstance(nt, dict):
            if nt.get("mode") in ("merged", "split"):
                self.mode = nt["mode"]
            if isinstance(nt.get("bank"), dict):
                for k, v in nt["bank"].items():
                    if k in ("on", "shuffle", "full") and isinstance(v, bool):
                        self.bank[k] = v
                    elif k == "layout" and v in ("list", "inline"):
                        self.bank[k] = v
                    elif k == "delim" and isinstance(v, str):
                        self.bank[k] = v
        for name, d in saved.items():
            c = by_name.get(name)
            if c is None or not isinstance(d, dict):
                continue
            c.export = bool(d.get("export", True))
            if "ignored" in d:
                c.ignored = {f for f in d["ignored"] if f in self.fields and f != self.locked_field}
            if "order" in d:
                order = list(dict.fromkeys(f for f in d["order"] if f in self.fields))
                c.order = order + [f for f in self.fields if f not in order]
            if "front" in d:
                c.fset = {f for f in d["front"] if f in self.fields}
            elif "question" in d:  # backward compatibility with earlier saved configs
                c.fset = {f for f in d["question"] if f in self.fields}
                if "back" not in d and not self.is_cloze:
                    c.bset = set(self.fields) - c.fset
            if "back" in d:
                c.bset = {f for f in d["back"] if f in self.fields}
            if self.locked_field:
                c.fset.add(self.locked_field)
            if isinstance(d.get("fmt"), dict):
                cleaned = {f: _clean_fmt(v) for f, v in d["fmt"].items() if f in self.fields}
                c.fmt = {f: v for f, v in cleaned.items() if v}


def _raw_config() -> dict:
    return mw.addonManager.getConfig(mw.addonManager.addonFromModule(__name__)) or {}


def has_saved(st: NTState) -> bool:
    return st.name in (_raw_config().get("saved_notetypes") or {})


def save_notetype(st: NTState) -> bool:
    """Store this note type's non-default settings. Returns False if there was nothing to store
    (any previously saved entry is then removed)."""
    raw = _raw_config()
    saved = dict(raw.get("saved_notetypes") or {})
    data = st.to_saved()
    if data:
        saved[st.name] = data
    else:
        saved.pop(st.name, None)
    raw["saved_notetypes"] = saved
    mw.addonManager.writeConfig(mw.addonManager.addonFromModule(__name__), raw)
    return bool(data)


def forget_notetype(st: NTState):
    raw = _raw_config()
    saved = dict(raw.get("saved_notetypes") or {})
    saved.pop(st.name, None)
    raw["saved_notetypes"] = saved
    mw.addonManager.writeConfig(mw.addonManager.addonFromModule(__name__), raw)


def _get_state(nt: dict) -> NTState:
    sig = (
        tuple(f["name"] for f in nt["flds"]),
        tuple((t["name"], t["qfmt"]) for t in nt["tmpls"]),
    )
    st = _SESSION.get(nt["id"])
    if st is None or st.signature != sig:
        st = NTState(nt, sig)
        saved = (get_config().get("saved_notetypes") or {}).get(nt["name"])
        if saved:
            st.apply_saved(saved)
        _SESSION[nt["id"]] = st
    return st


# --- WIDGETS ---

class FlowLayout(QLayout):
    def __init__(self, parent=None, margin=0, spacing=-1):
        super().__init__(parent)
        if parent is not None:
            self.setContentsMargins(margin, margin, margin, margin)
        self.setSpacing(spacing)
        self.item_list = []

    def __del__(self):
        item = self.takeAt(0)
        while item:
            item = self.takeAt(0)

    def addItem(self, item):
        self.item_list.append(item)

    def count(self):
        return len(self.item_list)

    def itemAt(self, index):
        if 0 <= index < len(self.item_list):
            return self.item_list[index]
        return None

    def takeAt(self, index):
        if 0 <= index < len(self.item_list):
            return self.item_list.pop(index)
        return None

    def expandingDirections(self):
        return Qt.Orientation(0)

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, width):
        return self._do_layout(QRect(0, 0, width, 0), True)

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self._do_layout(rect, False)

    def sizeHint(self):
        return self.minimumSize()

    def minimumSize(self):
        size = QSize()
        for item in self.item_list:
            size = size.expandedTo(item.minimumSize())
        m = self.contentsMargins()
        size += QSize(m.left() + m.right(), m.top() + m.bottom())
        return size

    def _do_layout(self, rect, test_only):
        left, top, right, bottom = self.getContentsMargins()
        eff = rect.adjusted(left, top, -right, -bottom)
        x, y, line_height = eff.x(), eff.y(), 0
        for item in self.item_list:
            sp = self.spacing()
            next_x = x + item.sizeHint().width() + sp
            if next_x - sp > eff.right() and line_height > 0:
                x = eff.x()
                y = y + line_height + sp
                next_x = x + item.sizeHint().width() + sp
                line_height = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), item.sizeHint()))
            x = next_x
            line_height = max(line_height, item.sizeHint().height())
        return y + line_height - rect.y() + bottom


class Chip(QFrame):
    """Clickable pill in the style of the Tag Audit buttons."""
    clicked = pyqtSignal()

    def __init__(self, text: str, glyph: str = "✕", hover: str = "#e81123",
                 tip: str = "", locked: bool = False, parent=None):
        super().__init__(parent)
        self.hover_color = hover
        self.struck = False
        self.locked = locked
        self._hover = False
        self.setCursor(Qt.CursorShape.ForbiddenCursor if locked else Qt.CursorShape.PointingHandCursor)
        self.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        self.setMinimumHeight(28)
        self.setFrameShape(QFrame.Shape.NoFrame)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(8, 4, 8, 4)
        lay.setSpacing(5)
        self.glyph_label = QLabel(glyph)
        self.glyph_label.setFixedWidth(12)
        self.glyph_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.text_label = QLabel(text)
        lay.addWidget(self.glyph_label)
        lay.addWidget(self.text_label)
        if tip:
            self.setToolTip(tip)
        self._restyle()

    def set_struck(self, value: bool):
        self.struck = value
        self._restyle()

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton and not self.locked:
            self.clicked.emit()

    def enterEvent(self, event):
        self._hover = True
        self._restyle()
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._hover = False
        self._restyle()
        super().leaveEvent(event)

    def _restyle(self):
        night = theme.theme_manager.night_mode
        if night:
            bg, border, fg, bg_off, fg_off = "#404040", "#202020", "#ddd", "#2d2d2d", "#666"
        else:
            bg, border, fg, bg_off, fg_off = "#fcfcfc", "#ccc", "#333", "#e0e0e0", "#888"
        lbl = "background: transparent; border: none;"
        if self.struck:
            frame_bg, frame_border = bg_off, border
            glyph_css, text_css = f"color: {fg_off}; {lbl}", f"color: {fg_off}; text-decoration: line-through; {lbl}"
        elif self._hover and not self.locked:
            frame_bg = frame_border = self.hover_color
            glyph_css, text_css = f"color: white; font-weight: bold; {lbl}", f"color: white; {lbl}"
        else:
            frame_bg, frame_border = bg, border
            glyph_css, text_css = f"color: transparent; {lbl}", f"color: {fg}; {lbl}"
        self.setStyleSheet(
            f"Chip {{ background-color: {frame_bg}; border: 1px solid {frame_border}; border-radius: 4px; }}"
        )
        self.glyph_label.setStyleSheet(glyph_css)
        self.text_label.setStyleSheet(text_css)


def _clear_flow(flow: FlowLayout):
    while flow.count():
        item = flow.takeAt(0)
        w = item.widget()
        if w:
            w.setParent(None)
            w.deleteLater()


class TagPickerDialog(QDialog):
    def __init__(self, parent, tag_counts: Dict[str, int]):
        super().__init__(parent)
        self.setWindowTitle("Select tag")
        self.resize(560, 360)
        self.chosen: Optional[str] = None
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Tags found in the selected notes. Click one to use it; "
                             "you can trim parent levels in the text box afterwards."))
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        host = QWidget()
        flow = FlowLayout()
        flow.setContentsMargins(0, 0, 0, 0)
        host.setLayout(flow)
        for tag in sorted(tag_counts, key=str.lower):
            chip = Chip(f"{tag} ({tag_counts[tag]})", glyph="✓", hover="#2ea043", tip=tag)
            chip.clicked.connect(lambda t=tag: self._pick(t))
            flow.addWidget(chip)
        scroll.setWidget(host)
        lay.addWidget(scroll)

    def _pick(self, tag: str):
        self.chosen = tag
        self.accept()


DRAG_MIME = "application/x-export2doc-field"
COL_W = {"handle": 18, "x": 30, "q": 28, "a": 28, "wrap": 84, "delim": 64, "fmt": 64}


def _plain(s: str, n: int = 60) -> str:
    t = html.unescape(re.sub(r"<[^>]+>", " ", s or ""))
    t = " ".join(t.split())
    return t[:n] + "…" if len(t) > n else t


def _tip(text: str, width: int = 70) -> str:
    """Plain-text tooltips don't wrap by themselves, so break long ones into lines."""
    return "\n".join(textwrap.fill(p, width) for p in text.split("\n"))


class XButton(QToolButton):
    hovered = pyqtSignal(bool)

    def enterEvent(self, event):
        self.hovered.emit(True)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self.hovered.emit(False)
        super().leaveEvent(event)


class DragHandle(QLabel):
    def __init__(self, row, field: str):
        super().__init__("⠿")
        self.row, self.field = row, field
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setCursor(Qt.CursorShape.SizeAllCursor)
        self.setToolTip("Drag to reorder")
        self._press = None

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._press = e.position().toPoint()

    def mouseMoveEvent(self, e):
        if self._press is None or not (e.buttons() & Qt.MouseButton.LeftButton):
            return
        if (e.position().toPoint() - self._press).manhattanLength() < QApplication.startDragDistance():
            return
        self._press = None
        drag = QDrag(self)
        mime = QMimeData()
        mime.setData(DRAG_MIME, self.field.encode("utf-8"))
        drag.setMimeData(mime)
        drag.setPixmap(self.row.grab())
        drag.exec(Qt.DropAction.MoveAction)

    def mouseReleaseEvent(self, e):
        self._press = None


class RowsContainer(QWidget):
    dropped = pyqtSignal(str, int)  # field name, target index among all rows

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(0, 0, 0, 0)
        self.lay.setSpacing(2)
        # insertion marker shown while dragging
        self.line = QFrame(self)
        self.line.setFixedHeight(3)
        self.line.setStyleSheet("background: #4a9eff; border-radius: 1px;")
        self.line.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.line.hide()

    def _rows(self) -> list:
        return [w for w in (self.lay.itemAt(i).widget() for i in range(self.lay.count())) if w is not None]

    def _index_at(self, y: int) -> int:
        idx = 0
        for i, w in enumerate(self._rows()):
            if y > w.geometry().center().y():
                idx = i + 1
        return idx

    def _show_line(self, idx: int):
        rows = self._rows()
        if not rows:
            return
        if idx <= 0:
            y = rows[0].geometry().top()
        elif idx >= len(rows):
            y = rows[-1].geometry().bottom() + 1
        else:
            y = (rows[idx - 1].geometry().bottom() + rows[idx].geometry().top()) // 2
        self.line.setGeometry(4, max(0, y - 1), max(0, self.width() - 8), 3)
        self.line.show()
        self.line.raise_()

    def dragEnterEvent(self, e):
        if e.mimeData().hasFormat(DRAG_MIME):
            e.acceptProposedAction()

    def dragMoveEvent(self, e):
        if e.mimeData().hasFormat(DRAG_MIME):
            self._show_line(self._index_at(int(e.position().y())))
            e.acceptProposedAction()

    def dragLeaveEvent(self, e):
        self.line.hide()

    def dropEvent(self, e):
        self.line.hide()
        if not e.mimeData().hasFormat(DRAG_MIME):
            return
        name = bytes(e.mimeData().data(DRAG_MIME)).decode("utf-8")
        idx = self._index_at(int(e.position().y()))
        e.acceptProposedAction()
        self.dropped.emit(name, idx)


DEFAULT_BODY_SIZE = 10  # pt, the body text size written into the document


class SizeSpin(QSpinBox):
    """Font size box where 0 means "Default". Stepping either way from Default starts at the default size
    (not at 1), so it doesn't look as if the default size were 0."""

    def stepBy(self, steps: int):
        if self.value() == self.minimum():
            first = DEFAULT_BODY_SIZE + (steps - 1 if steps > 0 else steps + 1)
            self.setValue(max(1, min(first, self.maximum())))
        else:
            super().stepBy(steps)


class FormatDialog(QDialog):
    """Font size, text colour, highlight colour, bold, italic, underline and strikethrough for one field."""

    _BTN_CSS = ("QToolButton { border: 1px solid gray; border-radius: 4px; padding: 0px 10px; }"
                "QToolButton:hover { background: rgba(128,128,128,60); }")

    def __init__(self, parent, field: str, cur: dict):
        super().__init__(parent)
        self.setWindowTitle(f"Format: {field}")
        self.vals = {"color": cur.get("color"), "hl": cur.get("hl")}
        self.btns = {}
        lay = QFormLayout(self)
        self.size = SizeSpin()
        self.size.setRange(0, 72)
        self.size.setSpecialValueText("Default")
        self.size.setSuffix(" pt")
        self.size.setValue(int(cur.get("size") or 0))
        lay.addRow("Font size", self.size)
        lay.addRow("Text colour", self._color_row("color", "Choose a text colour"))
        hl_tip = _tip("Choose a highlight colour. Text left on its default colour switches to black or white "
                      "automatically in Word, so it stays readable; there is no need to set a text colour yourself.")
        hl_lbl = QLabel("Highlight colour")
        hl_lbl.setToolTip(hl_tip)
        lay.addRow(hl_lbl, self._color_row("hl", hl_tip))
        self.cbs = {}
        for key, label in (("b", "Bold"), ("i", "Italic"), ("u", "Underline"), ("strike", "Strikethrough")):
            cb = QCheckBox(label)
            cb.setChecked(bool(cur.get(key)))
            self.cbs[key] = cb
            lay.addRow(cb)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        qconnect(buttons.accepted, self.accept)
        qconnect(buttons.rejected, self.reject)
        lay.addRow(buttons)

    def _color_row(self, key: str, tip: str) -> QHBoxLayout:
        btn = QToolButton()
        btn.setFixedSize(104, 26)
        btn.setToolTip(tip)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        reset = QToolButton()
        reset.setText("Reset")
        reset.setFixedSize(64, 26)
        reset.setStyleSheet(self._BTN_CSS)
        reset.setCursor(Qt.CursorShape.PointingHandCursor)
        reset.setToolTip("Go back to the default")
        qconnect(btn.clicked, lambda: self._pick(key))
        qconnect(reset.clicked, lambda: self._set(key, None))
        self.btns[key] = btn
        row = QHBoxLayout()
        row.addWidget(btn)
        row.addWidget(reset)
        row.addStretch()
        self._paint(key)
        return row

    def _paint(self, key: str):
        btn, val = self.btns[key], self.vals[key]
        if val:
            btn.setText("")
            btn.setStyleSheet(f"QToolButton {{ background: #{val}; border: 1px solid gray; border-radius: 4px; }}")
        else:
            btn.setText("Choose…")
            btn.setStyleSheet(self._BTN_CSS)

    def _set(self, key: str, val):
        self.vals[key] = val
        self._paint(key)

    def _pick(self, key: str):
        cur = self.vals[key]
        start = QColor("#" + cur) if cur else QColor("#FFFF00" if key == "hl" else "#000000")
        c = QColorDialog.getColor(start, self)
        if c.isValid():
            self._set(key, c.name()[1:].upper())

    def result_fmt(self) -> dict:
        out = {"size": self.size.value() or None, "color": self.vals["color"], "hl": self.vals["hl"]}
        for k, cb in self.cbs.items():
            out[k] = cb.isChecked()
        return out


class LetterBox(QToolButton):
    """Box that shows its letter (F or B) when checked. The panel owns the state, so clicks never toggle it."""

    def __init__(self, letter: str, color: str):
        super().__init__()
        self.color = color
        self.setText(letter)
        self.setCheckable(True)
        self.setFixedSize(COL_W["q"] - 2, 24)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.toggled.connect(lambda _c: self._paint())
        self._paint()

    def nextCheckState(self):
        pass

    def _paint(self):
        if self.isChecked():
            self.setStyleSheet(
                f"QToolButton {{ border: 1px solid {self.color}; border-radius: 4px; background: {self.color};"
                " color: white; font-weight: bold; }"
                "QToolButton:disabled { background: rgba(128,128,128,110); border-color: rgba(128,128,128,110); }")
        else:
            self.setStyleSheet(
                "QToolButton { border: 1px solid gray; border-radius: 4px; color: transparent; }"
                "QToolButton:hover:enabled { color: gray; }"
                "QToolButton:disabled { border-color: rgba(128,128,128,80); }")


class FieldRow(QFrame):
    """handle | skip (✕) | F | B | field | wrapper | delimiter | format"""

    def __init__(self, panel, field: str, card: CardState, locked: bool, cloze: bool, is_f: bool, is_b: bool):
        super().__init__()
        self.setObjectName("fieldrow")
        self.ignored = field in card.ignored
        fm = card.fmt.get(field, {})
        lay = QHBoxLayout(self)
        lay.setContentsMargins(4, 2, 4, 2)
        lay.setSpacing(6)

        handle = DragHandle(self, field)
        handle.setFixedWidth(COL_W["handle"])
        lay.addWidget(handle)

        self.x_btn = XButton()
        self.x_btn.setText("✕")
        self.x_btn.setFixedSize(COL_W["x"], 24)
        self.x_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        if locked:
            self.x_btn.setEnabled(False)
            self.x_btn.setToolTip("Contains the cloze text; always exported.")
        else:
            self.x_btn.setToolTip("Include this field again" if self.ignored else "Leave this field out of the export")
        self.x_btn.hovered.connect(self._style)
        qconnect(self.x_btn.clicked, lambda: panel._on_x(field))
        lay.addWidget(self.x_btn)

        self.f_box = LetterBox("F", "#4a9eff")
        self.b_box = LetterBox("B", "#2ea043")
        self.f_box.setChecked(is_f and not self.ignored)
        self.b_box.setChecked(is_b and not self.ignored)
        if locked:
            self.f_box.setToolTip(_tip(
                "Selected on both Front and Back by default because the cloze field provides the blanked "
                "prompt on the front and the revealed text on the back. Front is always enabled for the cloze field."
            ))
            self.b_box.setToolTip(_tip(
                "Selected on both Front and Back by default because the cloze field provides the blanked "
                "prompt on the front and the revealed text on the back. Untick Back if you don't want the "
                "cloze text repeated on the back."
            ))
            self.f_box.setEnabled(False)
            self.b_box.setEnabled(not self.ignored)
        else:
            self.f_box.setToolTip("Show this field on the front paragraph")
            self.b_box.setToolTip("Show this field on the back paragraph")
            self.f_box.setEnabled(not self.ignored)
            self.b_box.setEnabled(not self.ignored)
        qconnect(self.f_box.clicked, lambda: panel._on_fb(field, "f"))
        qconnect(self.b_box.clicked, lambda: panel._on_fb(field, "b"))
        lay.addWidget(self.f_box)
        lay.addWidget(self.b_box)

        self.name = QLabel(field)
        lay.addWidget(self.name, 1)

        self.wrap = QComboBox()
        for key, (label, _pair) in WRAPPERS.items():
            self.wrap.addItem(label, key)
        self.wrap.setCurrentIndex(max(0, self.wrap.findData(fm.get("wrap", "none"))))
        self.wrap.setFixedWidth(COL_W["wrap"])
        self.wrap.setToolTip("Wrap this field in brackets or quotes")
        qconnect(self.wrap.activated, lambda _i: panel._on_wrap(field, self.wrap.currentData()))
        lay.addWidget(self.wrap)

        self.delim = QLineEdit(fm.get("delim", ""))
        self.delim.setPlaceholderText(_show_escaped(get_config()["field_delimiter"]) or "default")
        self.delim.setFixedWidth(COL_W["delim"])
        self.delim.setToolTip(_tip("Text placed after this field, before the next one (it takes this field's "
                              "formatting). Blank uses the default delimiter. \\t = tab, \\n = line break."))
        qconnect(self.delim.textEdited, lambda t: panel._on_delim(field, t))
        lay.addWidget(self.delim)

        self.fmt_btn = QToolButton()
        self.fmt_btn.setFixedSize(COL_W["fmt"], 24)
        self.fmt_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.fmt_btn.setStyleSheet(
            "QToolButton { border: 1px solid gray; border-radius: 4px; padding: 0px 4px; }"
            "QToolButton:hover:enabled { background: rgba(128,128,128,60); }"
            "QToolButton:disabled { color: gray; border-color: rgba(128,128,128,80); }")
        bits = [f"{k}: {fm[k]}" for k in ("size", "color", "hl") if fm.get(k)]
        bits += [n for k, n in (("b", "bold"), ("i", "italic"), ("u", "underline"), ("strike", "strikethrough"))
                 if fm.get(k)]
        if bits:
            self.fmt_btn.setText("Aa ●")
            self.fmt_btn.setToolTip("Formatting: " + ", ".join(bits))
        else:
            self.fmt_btn.setText("Aa")
            self.fmt_btn.setToolTip("Font size, colour, bold, italic, underline, strikethrough")
        qconnect(self.fmt_btn.clicked, lambda: panel._on_fmt(field))
        lay.addWidget(self.fmt_btn)
        self._style(False)

    def _style(self, hover: bool):
        bg = "rgba(232,17,35,60)" if hover else "transparent"
        self.setStyleSheet(f"#fieldrow {{ background: {bg}; border-radius: 4px; }}")
        self.name.setStyleSheet("color: gray; text-decoration: line-through;" if self.ignored else "")
        for w in (self.wrap, self.delim, self.fmt_btn):
            w.setEnabled(not self.ignored)
        # the ✕ only shows on hover, or once the field is skipped
        idle = ("color: gray; background: rgba(128,128,128,90);" if self.ignored else "color: transparent;")
        self.x_btn.setStyleSheet(
            f"QToolButton {{ border: 1px solid gray; border-radius: 4px; {idle} }}"
            "QToolButton:hover:enabled { background: #e81123; color: white; border-color: #e81123; }")


def _contrast(hex6: str) -> str:
    """Black or white text, whichever reads better on this background (what Word's automatic colour does)."""
    r, g, b = (int(hex6[i:i + 2], 16) for i in (0, 2, 4))
    return "#000000" if 0.299 * r + 0.587 * g + 0.114 * b > 140 else "#ffffff"


def _runs_html(runs: List[dict]) -> str:
    """Render core's run dicts as rich text for the example preview."""
    out = []
    for r in runs:
        t = html.escape(r["text"]).replace("\n", "<br>").replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
        css = []
        if r.get("b"):
            css.append("font-weight:bold")
        if r.get("i"):
            css.append("font-style:italic")
        deco = [x for k, x in (("u", "underline"), ("strike", "line-through")) if r.get(k)]
        if deco:
            css.append("text-decoration:" + " ".join(deco))
        if r.get("color"):
            css.append(f"color:#{r['color']}")
        if r.get("highlight"):
            css.append(f"background-color:#{r['highlight']}")
            if not r.get("color"):
                css.append(f"color:{_contrast(r['highlight'])}")
        if r.get("size"):
            css.append(f"font-size:{r['size']}pt")
        if r.get("font"):
            css.append(f"font-family:{r['font'].replace(chr(39), '')}")
        if r.get("sup"):
            t = f"<sup>{t}</sup>"
        elif r.get("sub"):
            t = f"<sub>{t}</sub>"
        out.append(f"<span style='{';'.join(css)}'>{t}</span>")
    return "".join(out)


class FormatPreviewHelper:
    @staticmethod
    def css(d: dict) -> str:
        css = []
        if d.get("b"):
            css.append("font-weight:bold")
        if d.get("i"):
            css.append("font-style:italic")
        deco = [x for k, x in (("u", "underline"), ("strike", "line-through")) if d.get(k)]
        if deco:
            css.append("text-decoration:" + " ".join(deco))
        if d.get("color"):
            css.append(f"color:#{d['color']}")
        if d.get("hl"):
            css.append(f"background-color:#{d['hl']}")
            if not d.get("color"):
                css.append(f"color:{_contrast(d['hl'])}")
        return ";".join(css)


class NTPanel(QWidget):
    """One note type: collapsible, with a card selector and the merged field table."""

    def __init__(self, state: NTState, count: int, sample: dict, parent=None):
        super().__init__(parent)
        self.s = state
        self.sample = sample
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 8)
        title = f"{state.name}  ({count} note{'s' if count != 1 else ''}" + (", cloze)" if state.is_cloze else ")")

        self.header = QToolButton()
        self.header.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.header.setText(" " + title)
        self.header.setCursor(Qt.CursorShape.PointingHandCursor)
        self.header.setToolTip("Click to show or hide this note type's fields")
        self.header.setStyleSheet("QToolButton { border: none; font-weight: bold; }")
        qconnect(self.header.clicked, self._toggle)
        outer.addWidget(self.header)

        self.body = QWidget()
        body = QVBoxLayout(self.body)
        body.setContentsMargins(18, 2, 0, 0)
        outer.addWidget(self.body)

        # card selector row (types with several cards)
        self.sel_row = QWidget()
        row = QHBoxLayout(self.sel_row)
        row.setContentsMargins(0, 0, 0, 0)
        row.addWidget(QLabel("Card:"))
        self.card_combo = QComboBox()
        qconnect(self.card_combo.activated, self._on_card)
        row.addWidget(self.card_combo)
        self.export_cb = QCheckBox("Export this card")
        self.export_cb.setToolTip("Every note of this type outputs this card as its own paragraph(s).")
        qconnect(self.export_cb.toggled, self._on_export)
        row.addWidget(self.export_cb)
        reset_btn = QPushButton("Reset this card")
        qconnect(reset_btn.clicked, self._on_reset)
        apply_btn = QPushButton("Apply to all cards")
        apply_btn.setToolTip(_tip("Copy this card's fields, order, wrappers, delimiters and formatting "
                             "to every other exported card."))
        qconnect(apply_btn.clicked, self._on_apply)
        row.addWidget(reset_btn)
        row.addWidget(apply_btn)
        row.addStretch()
        body.addWidget(self.sel_row)

        # column headings
        head = QWidget()
        hl = QHBoxLayout(head)
        hl.setContentsMargins(4, 0, 4, 0)
        hl.setSpacing(6)

        def col(text, width=None, tip=""):
            lbl = QLabel(text)
            lbl.setStyleSheet("color: gray; font-weight: bold;")
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter if width else Qt.AlignmentFlag.AlignLeft)
            if width:
                lbl.setFixedWidth(width)
            if tip:
                lbl.setToolTip(tip)
            hl.addWidget(lbl, 0 if width else 1)

        col("", COL_W["handle"])
        col("Skip", COL_W["x"], "Click ✕ to leave a field out. The row turns red on hover, then grey and struck through.")
        col("F", COL_W["q"], "Click to include the field on the front paragraph.")
        col("B", COL_W["a"], "Click to include the field on the back paragraph.")
        col("Field")
        col("Wrapper", COL_W["wrap"])
        col("Delim.", COL_W["delim"], "Text placed after the field, before the next one.")
        col("Format", COL_W["fmt"])
        body.addWidget(head)

        self.rows = RowsContainer()
        qconnect(self.rows.dropped, self._on_drop)
        body.addWidget(self.rows)

        self.preview = QFrame()
        self.preview.setStyleSheet("QFrame { border: 1px solid gray; border-radius: 4px; }"
                                   "QLabel { border: none; }")
        pv = QVBoxLayout(self.preview)
        pv.setContentsMargins(10, 8, 10, 8)
        pv.addWidget(_hint("Preview"))
        self.preview.setToolTip("The first selected note of this type, using the settings above.")
        self.prev_q = QLabel()
        self.prev_a = QLabel()
        for l in (self.prev_q, self.prev_a):
            l.setWordWrap(True)
            l.setTextFormat(Qt.TextFormat.RichText)
            pv.addWidget(l)
        body.addWidget(self.preview)

        srow = QHBoxLayout()
        self.save_btn = QPushButton("Save for this note type")
        self.save_btn.setToolTip(_tip("Remember these settings (all cards) in the add-on config, so they load "
                                 "automatically next time. Only changes from the defaults are stored."))
        qconnect(self.save_btn.clicked, self._on_save)
        self.forget_btn = QPushButton("Forget saved")
        qconnect(self.forget_btn.clicked, self._on_forget)
        srow.addWidget(self.save_btn)
        srow.addWidget(self.forget_btn)
        srow.addStretch()
        body.addLayout(srow)

        self.refresh()

    # -- state -> widgets
    def refresh(self):
        s = self.s
        card = s.shown_card()
        self.header.setArrowType(Qt.ArrowType.DownArrow if s.expanded else Qt.ArrowType.RightArrow)
        self.body.setVisible(s.expanded)
        self.sel_row.setVisible(s.multi_card)
        if s.multi_card:
            self.card_combo.blockSignals(True)
            self.card_combo.clear()
            self.card_combo.addItems([c.name for c in s.cards])
            self.card_combo.setCurrentIndex(s.current)
            self.card_combo.blockSignals(False)
            self.export_cb.blockSignals(True)
            self.export_cb.setChecked(card.export)
            self.export_cb.blockSignals(False)
        self.forget_btn.setVisible(has_saved(s))

        lay = self.rows.lay
        while lay.count():
            w = lay.takeAt(0).widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()
        front, back = s.split(card)
        for f in card.order:
            lay.addWidget(FieldRow(self, f, card, f == s.locked_field, s.is_cloze, f in front, f in back))
        self._update_preview()

    def _delim(self, card: CardState, f: str) -> str:
        d = _unescape(card.fmt.get(f, {}).get("delim") or get_config()["field_delimiter"])
        return d.replace("\t", " ⇥ ").replace("\n", " ↵ ")

    def _group_html(self, card: CardState, fields: List[str]) -> str:
        out = ""
        for k, f in enumerate(fields):
            if k:
                pcss = FormatPreviewHelper.css(card.fmt.get(fields[k - 1], {}))
                out += f"<span style='{pcss}'>{html.escape(self._delim(card, fields[k - 1]))}</span>"
            d = card.fmt.get(f, {})
            txt = html.escape(_plain(self.sample.get(f, "")) or f"[{f} is empty]")
            pair = WRAPPERS.get(d.get("wrap", "none"), (None, None))[1]
            if pair:
                txt = html.escape(pair[0]) + txt + html.escape(pair[1])
            out += f"<span style='{FormatPreviewHelper.css(d)}'>{txt}</span>"
        return out

    def _update_preview(self):
        card = self.s.shown_card()
        front, back = self.s.split(card)
        front_html = self._group_html(card, front)
        self.prev_q.setText(f"<b style='color:#4a9eff'>FRONT</b>&nbsp;&nbsp;"
                            + (front_html or "<i>FRONT</i>"))
        self.prev_a.setText(f"<b style='color:#2ea043'>BACK</b>&nbsp;&nbsp;&nbsp;&nbsp;"
                            + (self._group_html(card, back) or "<i>BACK</i>"))

    # -- handlers
    def _toggle(self):
        self.s.expanded = not self.s.expanded
        self.refresh()

    def _on_card(self, idx: int):
        self.s.current = idx
        self.refresh()

    def _on_export(self, checked: bool):
        if not self.s.set_export(self.s.current, checked):
            tooltip("At least one card must be exported.")
        self.refresh()

    def _on_x(self, field: str):
        self.s.toggle_ignore(field)
        self.refresh()

    def _on_fb(self, field: str, side: str):
        """Toggle whether `field` appears on the front ('f') or back ('b') paragraph."""
        if side == "f" and field == self.s.locked_field:
            return
        card = self.s.shown_card()
        front, back = self.s.split(card)
        if side == "f":
            if field in front:
                if field not in back:
                    tooltip("Tick Back first, or click ✕ to skip this field.")
                    return
                if len(front) == 1:
                    tooltip("At least one Front field is required.")
                    return
                card.fset.discard(field)
            else:
                card.fset.add(field)
        else:
            if field in back:
                if field not in front:
                    tooltip("Tick Front first, or click ✕ to skip this field.")
                    return
                if len(back) == 1:
                    tooltip("At least one Back field is required.")
                    return
                card.bset.discard(field)
            else:
                card.bset.add(field)
        self.refresh()

    def _on_wrap(self, field: str, key: str):
        self.s.set_fmt(field, "wrap", key)
        self._update_preview()

    def _on_delim(self, field: str, text: str):
        self.s.set_fmt(field, "delim", text)
        self._update_preview()

    def _on_fmt(self, field: str):
        dlg = FormatDialog(self, field, self.s.shown_card().fmt.get(field, {}))
        if dlg.exec():
            for k, v in dlg.result_fmt().items():
                self.s.set_fmt(field, k, v)
            self.refresh()

    def _on_drop(self, name: str, idx: int):
        order = self.s.shown_card().order
        if name not in order:
            return
        old = order.index(name)
        order.pop(old)
        if idx > old:
            idx -= 1
        order.insert(max(0, min(idx, len(order))), name)
        QTimer.singleShot(0, self.refresh)  # rebuild after the drag has fully finished

    def _on_reset(self):
        self.s.reset_card()
        self.refresh()

    def _on_apply(self):
        n = self.s.apply_to_all()
        tooltip(f"Applied to {n} other card(s)." if n else "No other exported cards to apply to.")

    def _on_save(self):
        if save_notetype(self.s):
            tooltip(f"Saved settings for \"{self.s.name}\".")
        else:
            tooltip("Everything is at its defaults, so nothing is stored (any saved entry was removed).")
        self.refresh()

    def _on_forget(self):
        forget_notetype(self.s)
        tooltip(f"Removed saved settings for \"{self.s.name}\".")
        self.refresh()


class FormatGroup(QGroupBox):
    """Merged/split choice for one note type, plus word-bank options for cloze types."""
    changed = pyqtSignal()

    def __init__(self, st: NTState, conf: dict, bank_stats=None):
        super().__init__(f"{st.name}  ({'cloze' if st.is_cloze else 'basic'})")
        self.s = st
        self.bank_stats = bank_stats  # (notes with 2+ clozes, notes of this type)
        v = QVBoxLayout(self)
        if st.is_cloze:
            merged_txt = "Merged: one paragraph per note, full text with {{c1::…}} wrappers"
            split_txt = "Split: a front paragraph (cloze hidden as [...] or [hint]), then a back paragraph"
        else:
            merged_txt = "Merged: Front<delimiter>Back in one paragraph"
            split_txt = "Split: front and back on separate paragraphs"
        self.merged_rb = QRadioButton(merged_txt)
        self.split_rb = QRadioButton(split_txt)
        (self.split_rb if st.mode == "split" else self.merged_rb).setChecked(True)
        v.addWidget(self.merged_rb)
        v.addWidget(self.split_rb)
        if st.is_cloze:
            self.bank_cb = QCheckBox("Word bank")
            self.bank_cb.setToolTip(_tip(
                "Hides every cloze at once (numbered in order unless shuffled) and puts the removed text in a "
                "bank under the front paragraph, in place of the back paragraph. Notes with a single cloze "
                "are exported normally."))
            self.bank_cb.setChecked(st.bank["on"])
            self.bank_wrap = QWidget()  # indented under the Split option
            bw = QVBoxLayout(self.bank_wrap)
            bw.setContentsMargins(22, 0, 0, 0)
            bw.addWidget(self.bank_cb)
            self.bank_box = QWidget()
            bl = QVBoxLayout(self.bank_box)
            bl.setContentsMargins(22, 0, 0, 0)
            lrow = QHBoxLayout()
            lrow.addWidget(QLabel("Bank layout:"))
            self.layout_combo = QComboBox()
            self.layout_combo.addItem("List (one item per line)", "list")
            self.layout_combo.addItem("In-line list", "inline")
            self.layout_combo.setCurrentIndex(max(0, self.layout_combo.findData(st.bank["layout"])))
            lrow.addWidget(self.layout_combo)
            self.delim_label = QLabel("Delimiter:")
            lrow.addWidget(self.delim_label)
            self.delim_edit = QLineEdit(st.bank["delim"])
            self.delim_edit.setPlaceholderText(_show_escaped(conf["bank_delimiter"]))
            self.delim_edit.setFixedWidth(70)
            self.delim_edit.setToolTip("Text between items in an in-line bank. Blank uses the default "
                                       "from the add-on config.")
            lrow.addWidget(self.delim_edit)
            lrow.addStretch()
            bl.addLayout(lrow)
            self.shuffle_cb = QCheckBox("Shuffle the bank (blanks are then not numbered)")
            self.shuffle_cb.setChecked(st.bank["shuffle"])
            self.full_cb = QCheckBox("Include the full answer")
            self.full_cb.setChecked(st.bank["full"])
            bl.addWidget(self.shuffle_cb)
            bl.addWidget(self.full_cb)
            self.bank_info = _hint("")
            bl.addWidget(self.bank_info)
            bw.addWidget(self.bank_box)
            v.addWidget(self.bank_wrap)
            for sig in (self.bank_cb.toggled, self.shuffle_cb.toggled, self.full_cb.toggled):
                qconnect(sig, lambda _c: self._on_bank())
            qconnect(self.layout_combo.currentIndexChanged, lambda _i: self._on_bank())
            qconnect(self.delim_edit.textEdited, lambda _t: self._on_bank())
        qconnect(self.merged_rb.toggled, lambda _c: self._on_mode())
        self._sync()

    def _on_mode(self):
        self.s.mode = "split" if self.split_rb.isChecked() else "merged"
        self._sync()
        self.changed.emit()

    def _on_bank(self):
        b = self.s.bank
        b["on"] = self.bank_cb.isChecked()
        b["layout"] = self.layout_combo.currentData()
        b["shuffle"] = self.shuffle_cb.isChecked()
        b["full"] = self.full_cb.isChecked()
        b["delim"] = self.delim_edit.text()
        self._sync()
        self.changed.emit()

    def _sync(self):
        if not self.s.is_cloze:
            return
        split = self.s.mode == "split"
        self.bank_wrap.setVisible(split)
        self.bank_box.setVisible(split and self.s.bank["on"])
        multi, total = self.bank_stats or (0, 0)
        self.bank_info.setVisible(multi < total)
        self.bank_info.setText(f"{multi} of {total} selected notes have two or more clozes. The others "
                               "are exported as normal split (one blank, then the back paragraph).")
        is_inline = self.s.bank["layout"] == "inline"
        self.delim_label.setVisible(is_inline)
        self.delim_edit.setVisible(is_inline)


# --- MAIN DIALOG ---

PAGE_ORG, PAGE_FIELDS, PAGE_FORMAT = range(3)
PAGE_TITLES = {
    PAGE_ORG: "Organisation",
    PAGE_FIELDS: "Fields, front and back",
    PAGE_FORMAT: "Format",
}


def _scrolled(widget: QWidget) -> QScrollArea:
    sa = QScrollArea()
    sa.setWidgetResizable(True)
    sa.setFrameShape(QFrame.Shape.NoFrame)
    sa.setWidget(widget)
    return sa


def _hint(text: str) -> QLabel:
    lbl = QLabel(text)
    lbl.setWordWrap(True)
    lbl.setStyleSheet("color: gray;")
    return lbl


class ExportDialog(QDialog):
    def __init__(self, browser, note_ids: List[int]):
        super().__init__(browser)
        self.conf = get_config()
        self.setWindowTitle("Export selected to .docx file")
        self.resize(760, 580)
        self.setMinimumSize(580, 440)
        self._load(note_ids)
        if self.notes:
            self._build_ui()

    # -- data
    def _load(self, note_ids: List[int]):
        self.notes: List[dict] = []
        self.states: Dict[int, NTState] = {}
        self.counts: Dict[int, int] = {}
        self.samples: Dict[int, dict] = {}
        self.first_notes: Dict[int, dict] = {}
        self.tag_counts: Dict[str, int] = {}
        self.io_excluded = 0
        for nid in note_ids:
            try:
                note = mw.col.get_note(nid)
                nt = mw.col.models.get(note.mid)
                if not nt:
                    continue
                if nt.get("originalStockKind") == IMAGE_OCCLUSION_KIND:
                    self.io_excluded += 1
                    continue
                ords = mw.col.db.list("select ord from cards where nid = ? order by ord", nid)
                self.notes.append({
                    "id": nid,
                    "ntid": note.mid,
                    "tags": list(note.tags),
                    "fields": dict(note.items()),
                    "card_ords": ords,
                })
                self.states[note.mid] = _get_state(nt)
                self.counts[note.mid] = self.counts.get(note.mid, 0) + 1
                self.samples.setdefault(note.mid, dict(note.items()))
                self.first_notes.setdefault(note.mid, self.notes[-1])
                for t in note.tags:
                    self.tag_counts[t] = self.tag_counts.get(t, 0) + 1
            except Exception:
                continue
        self.has_cloze = any(s.is_cloze for s in self.states.values())
        self.has_basic = any(not s.is_cloze for s in self.states.values())
        if len(self.states) == 1:
            next(iter(self.states.values())).expanded = True

    # -- UI
    def _build_ui(self):
        lay = QVBoxLayout(self)
        self.step_label = QLabel()
        self.step_label.setStyleSheet("font-size: 15px; font-weight: bold;")
        lay.addWidget(self.step_label)

        self.stack = QStackedWidget()
        self.page_widgets = {
            PAGE_ORG: self._build_org_page(),
            PAGE_FIELDS: self._build_fields_page(),
            PAGE_FORMAT: self._build_format_page(),
        }
        for pid in sorted(self.page_widgets):
            self.stack.addWidget(self.page_widgets[pid])
        lay.addWidget(self.stack, 1)

        self.order = [p for p in (PAGE_ORG, PAGE_FIELDS, PAGE_FORMAT)]
        self.pos = 0

        btns = QHBoxLayout()
        self.cancel_btn = QPushButton("Cancel")
        self.back_btn = QPushButton("Back")
        self.next_btn = QPushButton("Next")
        self.export_btn = QPushButton("Export…")
        qconnect(self.cancel_btn.clicked, self.reject)
        qconnect(self.back_btn.clicked, lambda: self._go(-1))
        qconnect(self.next_btn.clicked, lambda: self._go(1))
        qconnect(self.export_btn.clicked, self._do_export)
        btns.addWidget(self.cancel_btn)
        btns.addStretch()
        btns.addWidget(self.back_btn)
        btns.addWidget(self.next_btn)
        btns.addWidget(self.export_btn)
        lay.addLayout(btns)
        self._show_page()

    def _build_org_page(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)

        row = QHBoxLayout()
        lbl = QLabel("Tag hierarchy:")
        tip = _tip("The tag hierarchy decides the heading hierarchy. For Biology::Cells::Mitochondria, "
                   "\"Biology\" is the top heading (Title), \"Cells\" is Heading 1 and \"Mitochondria\" is "
                   "Heading 2. The top heading is the highest-level tag written here, i.e. the part with no :: "
                   "to its left. You can trim parent tags: typing Cells::Mitochondria starts the headings at "
                   "\"Cells\". Each note becomes a paragraph under the heading of its matching tag. "
                   "Only tags found in the selected notes are used.")
        lbl.setToolTip(tip)
        self.tag_edit = QLineEdit()
        self.tag_edit.setPlaceholderText("e.g. Biology::Cells")
        self.tag_edit.setToolTip(tip)
        pick = QPushButton("Select tag")
        qconnect(pick.clicked, self._pick_tag)
        row.addWidget(lbl)
        row.addWidget(self.tag_edit, 1)
        row.addWidget(pick)
        lay.addLayout(row)
        self.tag_status = QLabel()
        self.tag_status.setWordWrap(True)
        lay.addWidget(self.tag_status)

        self.skip_other_cb = QCheckBox("Leave out notes that don't have this tag")
        self.skip_other_cb.setChecked(bool(self.conf["skip_other_section"]))
        self.skip_other_cb.setToolTip(_tip(
            "Selected notes that don't have the tag above are normally added at the end of the document under "
            "a heading called \"Other\". Tick this to leave them out of the export instead."))
        lay.addWidget(self.skip_other_cb)

        lay.addSpacing(10)
        drow = QHBoxLayout()
        drow.addWidget(QLabel("Heading depth:"))
        self.depth_spin = QSpinBox()
        self.depth_spin.setRange(1, 10)
        self.depth_spin.setValue(max(1, min(10, int(self.conf["heading_depth"]))))
        drow.addWidget(self.depth_spin)
        drow.addStretch()
        lay.addLayout(drow)
        depth_tip = _tip("Up to 10 levels: the top level is Word's Title, then Heading 1 to Heading 9. Tags deeper "
                         "than this limit don't get their own heading; their notes sit under the deepest heading.")
        self.depth_spin.setToolTip(depth_tip)
        drow.itemAt(0).widget().setToolTip(depth_tip)

        lay.addSpacing(10)
        orow = QHBoxLayout()
        orow.addWidget(QLabel("Card ordering within each heading:"))
        self.order_combo = QComboBox()
        self.order_combo.addItem("Creation date", "creation")
        self.order_combo.addItem("Alphabetical", "alpha")
        self.order_combo.setCurrentIndex(1 if self.conf["card_ordering"] == "alpha" else 0)
        orow.addWidget(self.order_combo)
        orow.addStretch()
        lay.addLayout(orow)
        order_tip = _tip("Applies to the notes within each heading. Sub-headings always follow the browser's "
                         "order (alphabetical / numerical).")
        self.order_combo.setToolTip(order_tip)
        orow.itemAt(0).widget().setToolTip(order_tip)

        if self.io_excluded:
            warn = QLabel(f"{self.io_excluded} Image Occlusion note(s) in the selection can't be exported and are excluded.")
            warn.setWordWrap(True)
            warn.setStyleSheet("color: #d9822b;")
            lay.addWidget(warn)
        lay.addStretch()

        qconnect(self.tag_edit.textChanged, lambda _t: self._update_tag_status())
        qconnect(self.depth_spin.valueChanged, lambda _v: self._update_tag_status())
        self._update_tag_status()
        return _scrolled(w)

    def _build_fields_page(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        self.field_panels: List[NTPanel] = []
        for ntid in sorted(self.states, key=lambda i: -self.counts[i]):
            p = NTPanel(self.states[ntid], self.counts[ntid], self.samples[ntid])
            self.field_panels.append(p)
            lay.addWidget(p)
        lay.addStretch()
        return _scrolled(w)

    def _build_format_page(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        self.format_groups = []
        for ntid in sorted(self.states, key=lambda i: -self.counts[i]):
            g = FormatGroup(self.states[ntid], self.conf, self._bank_stats(ntid))
            qconnect(g.changed, self._update_example)
            self.format_groups.append(g)
            lay.addWidget(g)

        box = QGroupBox("General")
        v = QVBoxLayout(box)
        self.nobreak_cb = QCheckBox("Remove line breaks inside fields (keeps each note on one line)")
        self.nobreak_cb.setChecked(bool(self.conf["remove_line_breaks"]))
        v.addWidget(self.nobreak_cb)
        lay.addWidget(box)

        ex = QGroupBox("Example output (first selected note of each note type)")
        ev = QVBoxLayout(ex)
        self.example_label = QLabel()
        self.example_label.setWordWrap(True)
        self.example_label.setTextFormat(Qt.TextFormat.RichText)
        self.example_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        ev.addWidget(self.example_label)
        lay.addWidget(ex)
        qconnect(self.nobreak_cb.toggled, lambda _c: self._update_example())
        lay.addStretch()
        return _scrolled(w)

    def _bank_stats(self, ntid: int):
        """How many selected notes of a cloze type have two or more clozes (the minimum for a word bank)."""
        st = self.states[ntid]
        if not st.is_cloze:
            return None
        from . import core
        multi = total = 0
        for n in self.notes:
            if n["ntid"] != ntid:
                continue
            total += 1
            runs = core.html_to_runs(n["fields"].get(st.locked_field, ""))
            if len(core.find_clozes("".join(t for t, _ in runs))) >= 2:
                multi += 1
        return multi, total

    def _update_example(self):
        """Run the real export on the first note of each type and show the resulting paragraphs."""
        try:
            from . import core
            settings = self._build_settings()
            settings["tag_path"] = ["example"]
            settings["heading_depth"] = 1
            parts = []
            for ntid in sorted(self.states, key=lambda i: -self.counts[i])[:4]:
                note = dict(self.first_notes[ntid], tags=["example"])
                blocks, _stats = core.build_document([note], settings)
                paras = [b for b in blocks if b["type"] == "paragraph"][:6]
                body = "".join(f"<p style='margin:2px 0 2px 12px; white-space:pre-wrap'>{_runs_html(b['runs'])}</p>"
                               for b in paras)
                parts.append(f"<b>{html.escape(self.states[ntid].name)}</b>{body}")
            self.example_label.setText("<br>".join(parts))
        except Exception:
            self.example_label.setText("<i>(no example available)</i>")

    # -- tag handling
    def _pick_tag(self):
        dlg = TagPickerDialog(self, self.tag_counts)
        if dlg.exec() and dlg.chosen:
            self.tag_edit.setText(dlg.chosen)

    def _match_count(self) -> int:
        segs = _split_path(self.tag_edit.text())
        if not segs:
            return 0
        return sum(1 for n in self.notes if any(tag_matches(t, segs) for t in n["tags"]))

    def _update_tag_status(self):
        segs = _split_path(self.tag_edit.text())
        if not segs:
            self.tag_status.setText("Enter a tag or click \"Select tag\".")
            self.tag_status.setStyleSheet("color: gray;")
            return
        n = self._match_count()
        if n == 0:
            self.tag_status.setText("No tag in the selected notes contains this path. "
                                    "It must exist on at least one selected note.")
            self.tag_status.setStyleSheet("color: #e81123;")
            return
        msg = f"{n} of {len(self.notes)} selected notes match."
        if len(segs) > self.depth_spin.value():
            msg += (f" The path has {len(segs)} levels but the depth limit is {self.depth_spin.value()}; "
                    "the deepest headings will be capped.")
        self.tag_status.setText(msg)
        self.tag_status.setStyleSheet("color: #2ea043;")

    # -- navigation
    def _show_page(self):
        pid = self.order[self.pos]
        self.stack.setCurrentWidget(self.page_widgets[pid])
        if pid == PAGE_FORMAT:
            self._update_example()
        self.step_label.setText(f"Step {self.pos + 1} of {len(self.order)}: {PAGE_TITLES[pid]}")
        last = self.pos == len(self.order) - 1
        self.back_btn.setEnabled(self.pos > 0)
        self.next_btn.setVisible(not last)
        self.export_btn.setVisible(last)
        for p in getattr(self, "field_panels", []):
            p.refresh()

    def _go(self, delta: int):
        if delta > 0 and self.order[self.pos] == PAGE_ORG and self._match_count() == 0:
            showWarning("Enter a tag that exists in the selected notes (use \"Select tag\" to pick one).")
            return
        self.pos = max(0, min(len(self.order) - 1, self.pos + delta))
        self._show_page()

    # -- export
    def _build_settings(self) -> dict:
        delimiter = _unescape(self.conf["field_delimiter"] or " — ")
        notetypes = {}
        for ntid, st in self.states.items():
            notetypes[ntid] = {
                "name": st.name,
                "is_cloze": st.is_cloze,
                "locked_field": st.locked_field,
                "fields": list(st.fields),
                "mode": st.mode,
                "bank": {"on": bool(st.is_cloze and st.mode == "split" and st.bank["on"]),
                         "layout": st.bank["layout"], "shuffle": st.bank["shuffle"], "full": st.bank["full"],
                         "delim": _unescape(st.bank["delim"] or self.conf["bank_delimiter"] or "; ")},
                "cards": [dict(zip(("front", "back"), st.split(c)),
                               ord=c.ord, name=c.name, export=c.export,
                               order=[f for f in c.order if f not in c.ignored],
                               ignored=sorted(c.ignored), fmt=_resolve_fmt(c)) for c in st.cards],
            }
        return {
            "tag_path": _split_path(self.tag_edit.text()),
            "heading_depth": self.depth_spin.value(),
            "ordering": self.order_combo.currentData(),
            "skip_other": self.skip_other_cb.isChecked(),
            "delimiter": delimiter,
            "remove_line_breaks": self.nobreak_cb.isChecked(),
            "question_font": (self.conf.get("question_font") or "").strip(),
            "answer_font": (self.conf.get("answer_font") or "").strip(),
            "notetypes": notetypes,
        }

    def _do_export(self):
        last = get_config().get("last_export_dir") or ""
        start = os.path.join(last if os.path.isdir(last) else os.path.expanduser("~"), "anki_export.docx")
        path, _ = QFileDialog.getSaveFileName(self, "Save export", start, "Word document (*.docx)")
        if not path:
            return
        if not path.lower().endswith(".docx"):
            path += ".docx"
        raw = _raw_config()
        raw["last_export_dir"] = os.path.dirname(path)  # remembered across Anki restarts
        mw.addonManager.writeConfig(mw.addonManager.addonFromModule(__name__), raw)
        try:
            from . import core, docx_writer
        except ImportError as e:
            showWarning(f"The export engine isn't installed yet (core.py / docx_writer.py): {e}")
            return
        try:
            settings = self._build_settings()
            blocks, stats = core.build_document(self.notes, settings)
            docx_writer.write_docx(path, blocks)
        except Exception:
            showWarning("Export failed:\n\n" + traceback.format_exc())
            return
        self._show_success(path, stats or {})
        self.accept()

    def _show_success(self, path: str, stats: dict):
        lines = [f"<b>Exported {stats.get('notes_exported', '?')} notes</b> to:<br>{path}"]
        if stats.get("unmatched_skipped"):
            lines.append(f"{stats['unmatched_skipped']} note(s) with no matching tag were skipped.")
        if self.io_excluded:
            lines.append(f"{self.io_excluded} Image Occlusion note(s) were excluded.")
        lines.append(
            "<br><i>Tip:</i> to re-import these notes, use the <b>Mass Add</b> add-on: copy the paragraphs "
            "from the document and paste them into its box, with the same field delimiter set there. "
            "Merged mode re-imports best; split mode puts front and back on separate lines."
        )
        box = QMessageBox(self)
        box.setWindowTitle("Export complete")
        box.setIcon(QMessageBox.Icon.Information)
        box.setTextFormat(Qt.TextFormat.RichText)
        box.setText("<br>".join(lines))
        box.exec()


# --- BROWSER HOOK ---

def open_export_dialog(browser):
    note_ids = list(browser.selected_notes())
    if not note_ids:
        tooltip("No notes selected")
        return
    dlg = ExportDialog(browser, note_ids)
    if not dlg.notes:
        tooltip("Nothing to export (Image Occlusion notes are not supported).")
        return
    dlg.exec()


def _on_context_menu(browser, menu):
    if not browser.selected_notes():
        return
    action = menu.addAction("Export selected to .docx…")
    qconnect(action.triggered, lambda: open_export_dialog(browser))


def init_addon():
    if show_config_dialog:
        mw.addonManager.setConfigAction(mw.addonManager.addonFromModule(__name__), show_config_dialog)
    gui_hooks.browser_will_show_context_menu.append(_on_context_menu)