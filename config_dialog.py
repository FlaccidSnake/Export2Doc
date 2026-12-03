"""Settings dialog for the add-on's default options (opened from Tools > Add-ons > Config)."""
from aqt import mw
from aqt.qt import *
from aqt.utils import qconnect, tooltip


def _addon() -> str:
    return mw.addonManager.addonFromModule(__name__)


class ConfigDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent or mw)
        self.setWindowTitle("Export to .docx: default options")
        self.resize(480, 520)
        defaults = mw.addonManager.addonConfigDefaults(_addon()) or {}
        self.raw = mw.addonManager.getConfig(_addon()) or {}
        conf = dict(defaults)
        conf.update(self.raw)
        self.saved = dict(conf.get("saved_notetypes") or {})

        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.depth = QSpinBox()
        self.depth.setRange(1, 9)
        self.depth.setValue(max(1, min(9, int(conf.get("heading_depth", 4)))))
        form.addRow("Heading depth", self.depth)

        self.order = QComboBox()
        self.order.addItem("Creation date", "creation")
        self.order.addItem("Alphabetical", "alpha")
        self.order.setCurrentIndex(1 if conf.get("card_ordering") == "alpha" else 0)
        form.addRow("Card ordering", self.order)

        self.skip_other = QCheckBox("Skip notes with no matching tag")
        self.skip_other.setChecked(bool(conf.get("skip_other_section")))
        form.addRow("\"Other\" section", self.skip_other)

        self.merged = QCheckBox("Merged question and answer (otherwise split)")
        self.merged.setChecked(bool(conf.get("merged_default", True)))
        form.addRow("Output format", self.merged)

        self.delim = QLineEdit(str(conf.get("field_delimiter", "—")))
        self.delim.setToolTip("Type \\t for a tab.")
        self.delim.setMaximumWidth(100)
        form.addRow("Field delimiter", self.delim)

        self.wrap = QCheckBox("Wrap the answer")
        self.wrap.setChecked(bool(conf.get("wrap_answer", True)))
        form.addRow("Answer wrapper", self.wrap)
        self.wrapper = QLineEdit(str(conf.get("answer_wrapper", "“”")))
        self.wrapper.setToolTip("First character opens, last character closes (e.g. () or “”).")
        self.wrapper.setMaximumWidth(100)
        form.addRow("Wrapper characters", self.wrapper)

        self.nobreak = QCheckBox("Remove line breaks inside fields")
        self.nobreak.setChecked(bool(conf.get("remove_line_breaks")))
        form.addRow("Line breaks", self.nobreak)
        lay.addLayout(form)

        lay.addWidget(QLabel("Saved note type settings:"))
        self.saved_list = QListWidget()
        self.saved_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        lay.addWidget(self.saved_list, 1)
        row = QHBoxLayout()
        rm = QPushButton("Remove selected")
        qconnect(rm.clicked, self._remove_selected)
        clr = QPushButton("Remove all")
        qconnect(clr.clicked, self._remove_all)
        row.addWidget(rm)
        row.addWidget(clr)
        row.addStretch()
        lay.addLayout(row)
        self._fill_saved()

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        qconnect(buttons.accepted, self._save)
        qconnect(buttons.rejected, self.reject)
        lay.addWidget(buttons)

    def _fill_saved(self):
        self.saved_list.clear()
        for name in sorted(self.saved, key=str.lower):
            self.saved_list.addItem(name)

    def _remove_selected(self):
        for item in self.saved_list.selectedItems():
            self.saved.pop(item.text(), None)
        self._fill_saved()

    def _remove_all(self):
        self.saved.clear()
        self._fill_saved()

    def _save(self):
        conf = dict(self.raw)
        conf.update({
            "heading_depth": self.depth.value(),
            "card_ordering": self.order.currentData(),
            "skip_other_section": self.skip_other.isChecked(),
            "merged_default": self.merged.isChecked(),
            "field_delimiter": self.delim.text() or "—",
            "wrap_answer": self.wrap.isChecked(),
            "answer_wrapper": self.wrapper.text() or "“”",
            "remove_line_breaks": self.nobreak.isChecked(),
            "saved_notetypes": self.saved,
        })
        mw.addonManager.writeConfig(_addon(), conf)
        tooltip("Settings saved.")
        self.accept()


def show_config_dialog(*_args):
    ConfigDialog(mw.app.activeWindow()).exec()
