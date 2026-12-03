"""Export selected notes to .docx: browser hook and dialog (UI layer). File: export2doc.py

The heavy lifting lives in two modules that are written separately:
    core.build_document(notes, settings) -> (blocks, stats)
    docx_writer.write_docx(path, blocks)
They are imported lazily at export time.
"""
import html
import re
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
    "field_delimiter": "—",
    "wrap_answer": True,
    "answer_wrapper": "“”",
    "remove_line_breaks": False,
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
    return s.replace("\\t", "\t")


def _show_escaped(s: str) -> str:
    return s.replace("\t", "\\t")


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

class CardState:
    def __init__(self, ord_: int, name: str, default_q: Optional[str], fields: List[str]):
        self.ord = ord_
        self.name = name
        self.fields = fields
        self.default_q = default_q
        self.export = True
        self.reset()

    def default_set(self) -> set:
        return {self.default_q} if self.default_q else set()

    def reset(self):
        self.ignored = set()
        self.order = list(self.fields)  # output order of all fields
        self.qset = self.default_set()  # fields that make up the question

    def is_default(self) -> bool:
        return (self.export and not self.ignored and self.order == self.fields
                and self.qset == self.default_set())


class NTState:
    def __init__(self, nt: dict, signature):
        self.id = nt["id"]
        self.name = nt["name"]
        self.signature = signature
        self.is_cloze = nt.get("type") == MODEL_CLOZE
        self.fields = [f["name"] for f in nt["flds"]]
        self.cards = [
            CardState(t["ord"], t["name"], _default_question(t["qfmt"], self.fields), self.fields)
            for t in nt["tmpls"]
        ]
        self.current = 0  # index of the card shown in the dropdown
        self.expanded = False
        # for cloze types this field holds the cloze text and cannot be ignored
        self.locked_field = (self.cards[0].default_q or self.fields[0]) if self.is_cloze else None

    @property
    def multi_card(self) -> bool:
        return not self.is_cloze and len(self.cards) > 1

    def shown_card(self) -> CardState:
        return self.cards[self.current]

    def split(self, card: CardState):
        """(question_fields, answer_fields) in output order, ignored fields removed."""
        avail = [f for f in card.order if f not in card.ignored]
        if self.is_cloze:
            return [self.locked_field], [f for f in avail if f != self.locked_field]
        q = [f for f in avail if f in card.qset]
        if not q and avail:
            q = [avail[0]]
        return q, [f for f in avail if f not in q]

    def toggle_ignore(self, field: str):
        if field == self.locked_field:
            return
        c = self.shown_card()
        (c.ignored.discard if field in c.ignored else c.ignored.add)(field)

    def set_export(self, idx: int, value: bool) -> bool:
        if not value and sum(1 for c in self.cards if c.export) <= 1:
            return False
        self.cards[idx].export = value
        return True

    def reset_card(self):
        self.shown_card().reset()

    def apply_to_all(self, what: str) -> int:
        """Copy the shown card's ignored fields ('fields') or order + question ('question')
        to every other exported card. Returns how many cards changed."""
        src = self.shown_card()
        n = 0
        for c in self.cards:
            if c is src or not c.export:
                continue
            if what == "fields":
                c.ignored = set(src.ignored)
            else:
                c.order = list(src.order)
                c.qset = set(src.qset)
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
            if c.qset != c.default_set():
                d["question"] = [f for f in c.order if f in c.qset]
            out[c.name] = d
        return out

    def apply_saved(self, saved: dict):
        by_name = {c.name: c for c in self.cards}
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
            if "question" in d:
                c.qset = {f for f in d["question"] if f in self.fields}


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


def _plain(s: str, n: int = 60) -> str:
    t = html.unescape(re.sub(r"<[^>]+>", " ", s or ""))
    t = " ".join(t.split())
    return t[:n] + "…" if len(t) > n else t


class FieldList(QListWidget):
    """Checkable, drag-to-reorder list of fields."""
    reordered = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove)
        self.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

    def dropEvent(self, event):
        super().dropEvent(event)
        self.reordered.emit()


class NTPanel(QWidget):
    """One note type. mode 'fields' = collapsible ignore-list;
    mode 'question' = tick question fields, drag to reorder, live preview."""

    def __init__(self, state: NTState, mode: str, count: int, sample: dict, parent=None):
        super().__init__(parent)
        self.s = state
        self.mode = mode
        self.sample = sample
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 8)
        title = f"{state.name}  ({count} note{'s' if count != 1 else ''}" + (", cloze)" if state.is_cloze else ")")

        if mode == "fields":
            self.header = QToolButton()
            self.header.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
            self.header.setText(" " + title)
            self.header.setCursor(Qt.CursorShape.PointingHandCursor)
            self.header.setStyleSheet("QToolButton { border: none; font-weight: bold; }")
            qconnect(self.header.clicked, self._toggle)
            outer.addWidget(self.header)
        else:
            lbl = QLabel(title)
            lbl.setStyleSheet("font-weight: bold;")
            outer.addWidget(lbl)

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
        apply_btn.setToolTip(
            "Copy this card's ignored fields to every other exported card." if mode == "fields" else
            "Copy this card's question fields and field order to every other exported card.")
        qconnect(apply_btn.clicked, self._on_apply)
        row.addWidget(reset_btn)
        row.addWidget(apply_btn)
        row.addStretch()
        body.addWidget(self.sel_row)

        if mode == "fields":
            self.chip_host = QWidget()
            self.flow = FlowLayout()
            self.flow.setContentsMargins(0, 4, 0, 0)
            self.chip_host.setLayout(self.flow)
            body.addWidget(self.chip_host)
        else:
            body.addWidget(_hint("Tick the field(s) that make up the question; unticked fields become the answer. "
                                 "Drag fields to change their order."))
            self.list = FieldList()
            qconnect(self.list.itemChanged, self._on_item_changed)
            qconnect(self.list.reordered, self._on_reordered)
            body.addWidget(self.list)
            self.preview = QFrame()
            self.preview.setStyleSheet("QFrame { border: 1px solid gray; border-radius: 4px; }"
                                       "QLabel { border: none; }")
            pv = QVBoxLayout(self.preview)
            pv.setContentsMargins(10, 8, 10, 8)
            cap = _hint("Preview (first selected note of this type; the Format page's delimiter joins multiple fields)")
            pv.addWidget(cap)
            self.prev_q = QLabel()
            self.prev_a = QLabel()
            for l in (self.prev_q, self.prev_a):
                l.setWordWrap(True)
                l.setTextFormat(Qt.TextFormat.RichText)
                pv.addWidget(l)
            body.addWidget(self.preview)

        # save row
        srow = QHBoxLayout()
        self.save_btn = QPushButton("Save for this note type")
        self.save_btn.setToolTip("Remember these settings (all cards) in the add-on config, so they load "
                                 "automatically next time. Only changes from the defaults are stored.")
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
        self.sel_row.setVisible(s.multi_card)
        if s.multi_card:
            self.card_combo.blockSignals(True)
            self.card_combo.clear()
            self.card_combo.addItems([c.name for c in s.cards])
            self.card_combo.setCurrentIndex(s.current)
            self.card_combo.blockSignals(False)
            self.export_cb.blockSignals(True)
            self.export_cb.setChecked(s.shown_card().export)
            self.export_cb.blockSignals(False)
        self.forget_btn.setVisible(has_saved(s))
        card = s.shown_card()

        if self.mode == "fields":
            self.header.setArrowType(Qt.ArrowType.DownArrow if s.expanded else Qt.ArrowType.RightArrow)
            self.body.setVisible(s.expanded)
            _clear_flow(self.flow)
            for f in s.fields:
                locked = f == s.locked_field
                chip = Chip(f, tip="Contains the cloze text; always exported." if locked else
                            "Click to leave this field out of the export.", locked=locked)
                chip.set_struck(f in card.ignored)
                chip.clicked.connect(lambda name=f: self._on_chip(name))
                self.flow.addWidget(chip)
        else:
            q, _a = s.split(card)
            self.list.blockSignals(True)
            self.list.clear()
            for f in card.order:
                if f in card.ignored:
                    continue
                it = QListWidgetItem(f)
                it.setCheckState(Qt.CheckState.Checked if f in q else Qt.CheckState.Unchecked)
                self.list.addItem(it)
            self.list.blockSignals(False)
            rows = self.list.count()
            self.list.setFixedHeight(max(self.list.sizeHintForRow(0), 24) * rows + 8 if rows else 0)
            self._update_preview()

    def _update_preview(self):
        q, a = self.s.split(self.s.shown_card())

        def join(fields):
            return "  ▪  ".join(html.escape(_plain(self.sample.get(f, "")) or f"[{f} is empty]") for f in fields)

        qt = join(q) or "<i>QUESTION</i>"
        at = join(a) or "<i>ANSWER</i>"
        self.prev_q.setText(f"<b style='color:#4a9eff'>QUESTION</b>&nbsp;&nbsp;{qt}")
        self.prev_a.setText(f"<b style='color:#2ea043'>ANSWER</b>&nbsp;&nbsp;&nbsp;&nbsp;{at}")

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

    def _on_chip(self, field: str):
        self.s.toggle_ignore(field)
        self.refresh()

    def _on_item_changed(self, item):
        card = self.s.shown_card()
        checked = [self.list.item(i).text() for i in range(self.list.count())
                   if self.list.item(i).checkState() == Qt.CheckState.Checked]
        if not checked:
            self.list.blockSignals(True)
            item.setCheckState(Qt.CheckState.Checked)
            self.list.blockSignals(False)
            tooltip("At least one question field is required.")
            return
        card.qset = set(checked)
        self._update_preview()

    def _on_reordered(self):
        card = self.s.shown_card()
        visible = iter(self.list.item(i).text() for i in range(self.list.count()))
        card.order = [f if f in card.ignored else next(visible) for f in card.order]
        self._update_preview()

    def _on_reset(self):
        self.s.reset_card()
        self.refresh()

    def _on_apply(self):
        n = self.s.apply_to_all("fields" if self.mode == "fields" else "question")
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


# --- MAIN DIALOG ---

PAGE_ORG, PAGE_FIELDS, PAGE_QUESTION, PAGE_FORMAT = range(4)
PAGE_TITLES = {
    PAGE_ORG: "Organisation",
    PAGE_FIELDS: "Fields to export",
    PAGE_QUESTION: "Question field",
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
        if self.has_basic:
            self.page_widgets[PAGE_QUESTION] = self._build_question_page()
        for pid in sorted(self.page_widgets):
            self.stack.addWidget(self.page_widgets[pid])
        lay.addWidget(self.stack, 1)

        self.order = [p for p in (PAGE_ORG, PAGE_FIELDS, PAGE_QUESTION, PAGE_FORMAT) if p in self.page_widgets]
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
        tip = ("The tag hierarchy decides the heading hierarchy.\n"
               "Example: for Biology::Cells::Mitochondria, \"Biology\" becomes Heading 1,\n"
               "\"Cells\" Heading 2 and \"Mitochondria\" Heading 3. Each note is written as a paragraph\n"
               "under the heading of its matching tag. Only tags found in the selected notes are used.")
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
        lay.addWidget(_hint(
            "The largest heading (Heading 1) is the highest-level tag written here, i.e. the part "
            "with no :: to its left. You can trim parent tags: typing Cells::Mitochondria starts "
            "the headings at \"Cells\"."))
        self.tag_status = QLabel()
        self.tag_status.setWordWrap(True)
        lay.addWidget(self.tag_status)

        lay.addSpacing(10)
        drow = QHBoxLayout()
        drow.addWidget(QLabel("Heading depth:"))
        self.depth_spin = QSpinBox()
        self.depth_spin.setRange(1, 9)
        self.depth_spin.setValue(max(1, min(9, int(self.conf["heading_depth"]))))
        drow.addWidget(self.depth_spin)
        drow.addStretch()
        lay.addLayout(drow)
        lay.addWidget(_hint("Up to Heading 9. Tags further down the hierarchy than this depth are ignored "
                            "when creating headings; their notes sit under the deepest heading."))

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
        lay.addWidget(_hint("Sub-headings follow browser ordering (alphabetical / numerical)."))

        self.skip_other_cb = QCheckBox("Skip notes with no matching tag (no \"Other\" section)")
        self.skip_other_cb.setChecked(bool(self.conf["skip_other_section"]))
        lay.addWidget(self.skip_other_cb)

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
        lay.addWidget(_hint("Click a field to leave it out of the export (it is greyed out and struck through). "
                            "Click the arrow to show or hide a note type's fields."))
        self.field_panels: List[NTPanel] = []
        for ntid in sorted(self.states, key=lambda i: -self.counts[i]):
            p = NTPanel(self.states[ntid], "fields", self.counts[ntid], self.samples[ntid])
            self.field_panels.append(p)
            lay.addWidget(p)
        lay.addStretch()
        return _scrolled(w)

    def _build_question_page(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(_hint("Tick the field(s) that make up the question; every other field you kept becomes the answer. "
                            "Drag fields to reorder them. Fields ignored on the previous page are hidden. "
                            "Cloze notes need no choice here."))
        self.question_panels: List[NTPanel] = []
        for ntid in sorted(self.states, key=lambda i: -self.counts[i]):
            st = self.states[ntid]
            if st.is_cloze:
                continue
            p = NTPanel(st, "question", self.counts[ntid], self.samples[ntid])
            self.question_panels.append(p)
            lay.addWidget(p)
        lay.addStretch()
        return _scrolled(w)

    def _build_format_page(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        merged = bool(self.conf["merged_default"])

        if self.has_cloze:
            box = QGroupBox("Cloze notes")
            v = QVBoxLayout(box)
            self.cloze_merged = QRadioButton("Merged: one paragraph per note, full text with {{c1::…}} wrappers")
            self.cloze_split = QRadioButton("Split: a question paragraph (cloze hidden as [...] or [hint]), "
                                            "then an answer paragraph with the wrappers")
            (self.cloze_merged if merged else self.cloze_split).setChecked(True)
            v.addWidget(self.cloze_merged)
            v.addWidget(self.cloze_split)
            lay.addWidget(box)

        if self.has_basic:
            box = QGroupBox("Basic-type notes")
            v = QVBoxLayout(box)
            self.basic_merged = QRadioButton("Merged: Question<delimiter>Answer in one paragraph")
            self.basic_split = QRadioButton("Split: question and answer on separate paragraphs")
            (self.basic_merged if merged else self.basic_split).setChecked(True)
            v.addWidget(self.basic_merged)
            v.addWidget(self.basic_split)
            wrow = QHBoxLayout()
            self.wrap_cb = QCheckBox("Wrap the answer in:")
            self.wrap_cb.setChecked(bool(self.conf["wrap_answer"]))
            self.wrap_edit = QLineEdit()
            self.wrap_edit.setPlaceholderText(self.conf["answer_wrapper"])
            self.wrap_edit.setMaximumWidth(90)
            self.wrap_edit.setToolTip("First character opens, last character closes (e.g. () or “”). "
                                      "A single character is used on both sides. Leave blank for the default.")
            wrow.addWidget(self.wrap_cb)
            wrow.addWidget(self.wrap_edit)
            wrow.addWidget(_hint("(merged mode only)"))
            wrow.addStretch()
            v.addLayout(wrow)
            qconnect(self.basic_merged.toggled, self._sync_wrap_enabled)
            self._sync_wrap_enabled()
            lay.addWidget(box)

        box = QGroupBox("All notes")
        v = QVBoxLayout(box)
        drow = QHBoxLayout()
        drow.addWidget(QLabel("Field delimiter:"))
        self.delim_edit = QLineEdit()
        self.delim_edit.setPlaceholderText(_show_escaped(self.conf["field_delimiter"]))
        self.delim_edit.setMaximumWidth(90)
        self.delim_edit.setToolTip("Placed between the question and answer and between multiple answer fields. "
                                   "Type \\t for a tab. Leave blank for the default.")
        drow.addWidget(self.delim_edit)
        drow.addStretch()
        v.addLayout(drow)
        self.nobreak_cb = QCheckBox("Remove line breaks inside fields (keeps each note on one line)")
        self.nobreak_cb.setChecked(bool(self.conf["remove_line_breaks"]))
        v.addWidget(self.nobreak_cb)
        lay.addWidget(box)
        lay.addStretch()
        return _scrolled(w)

    def _sync_wrap_enabled(self, *_):
        on = self.basic_merged.isChecked()
        self.wrap_cb.setEnabled(on)
        self.wrap_edit.setEnabled(on)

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
        self.step_label.setText(f"Step {self.pos + 1} of {len(self.order)}: {PAGE_TITLES[pid]}")
        last = self.pos == len(self.order) - 1
        self.back_btn.setEnabled(self.pos > 0)
        self.next_btn.setVisible(not last)
        self.export_btn.setVisible(last)
        for p in getattr(self, "field_panels", []) + getattr(self, "question_panels", []):
            p.refresh()

    def _go(self, delta: int):
        if delta > 0 and self.order[self.pos] == PAGE_ORG and self._match_count() == 0:
            showWarning("Enter a tag that exists in the selected notes (use \"Select tag\" to pick one).")
            return
        self.pos = max(0, min(len(self.order) - 1, self.pos + delta))
        self._show_page()

    # -- export
    def _build_settings(self) -> dict:
        wrap = None
        mode_cloze = "merged"
        mode_basic = "merged"
        if self.has_cloze and self.cloze_split.isChecked():
            mode_cloze = "split"
        if self.has_basic:
            if self.basic_split.isChecked():
                mode_basic = "split"
            if self.wrap_cb.isChecked():
                text = _unescape(self.wrap_edit.text() or self.conf["answer_wrapper"])
                if text:
                    wrap = (text[0], text[-1])
        delimiter = _unescape(self.delim_edit.text() or self.conf["field_delimiter"])
        notetypes = {}
        for ntid, st in self.states.items():
            notetypes[ntid] = {
                "name": st.name,
                "is_cloze": st.is_cloze,
                "fields": list(st.fields),
                "cards": [dict(zip(("question", "answer"), st.split(c)),
                               ord=c.ord, name=c.name, export=c.export,
                               ignored=sorted(c.ignored)) for c in st.cards],
            }
        return {
            "tag_path": _split_path(self.tag_edit.text()),
            "heading_depth": self.depth_spin.value(),
            "ordering": self.order_combo.currentData(),
            "skip_other": self.skip_other_cb.isChecked(),
            "cloze_mode": mode_cloze,
            "basic_mode": mode_basic,
            "delimiter": delimiter,
            "wrapper": wrap,  # (open, close) or None
            "remove_line_breaks": self.nobreak_cb.isChecked(),
            "notetypes": notetypes,
        }

    def _do_export(self):
        path, _ = QFileDialog.getSaveFileName(self, "Save export", "anki_export.docx", "Word document (*.docx)")
        if not path:
            return
        if not path.lower().endswith(".docx"):
            path += ".docx"
        try:
            from . import core, docx_writer
        except ImportError as e:
            showWarning(f"The export engine isn't installed yet (core.py / docx_writer.py): {e}")
            return
        try:
            blocks, stats = core.build_document(self.notes, self._build_settings())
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
            "Merged mode re-imports best; split mode puts questions and answers on separate lines."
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