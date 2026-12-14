"""Shared preview and Excel column selection."""
from PySide6.QtCore import QSettings
from PySide6.QtWidgets import (
    QCheckBox, QDialog, QDialogButtonBox, QGridLayout, QHBoxLayout, QLabel,
    QPushButton, QVBoxLayout,
)

from .models import HEADERS, MANUAL_FIELDS, TRACKING_FIELDS, valid_fields


def saved_fields():
    fields = QSettings("CommentExtractor", "Desktop").value("review/fields", type=list)
    return tuple(fields) if valid_fields(fields) else tuple(HEADERS)


class FieldDialog(QDialog):
    def __init__(self, fields, parent=None):
        super().__init__(parent)
        self.setWindowTitle("字段设置")
        self.setMinimumWidth(510)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 20, 24, 20)
        layout.setSpacing(14)
        layout.addWidget(QLabel("勾选的列同时用于表格预览、分别导出和汇总导出。"))
        buttons = QHBoxLayout()
        for title, preset in [("默认字段", HEADERS), ("评审跟踪表", TRACKING_FIELDS),
                              ("仅评审人和问题", ("评审人", "问题描述"))]:
            button = QPushButton(title)
            button.clicked.connect(lambda checked=False, names=preset: self.select(names))
            buttons.addWidget(button)
        layout.addLayout(buttons)
        self.boxes = {}
        for label, names in [("提取或生成", ("序号", *HEADERS)), ("导出后在 Excel 中填写", MANUAL_FIELDS)]:
            heading = QLabel(label)
            heading.setObjectName("sectionTitle")
            layout.addWidget(heading)
            grid = QGridLayout()
            for i, name in enumerate(names):
                box = QCheckBox(name)
                self.boxes[name] = box
                grid.addWidget(box, i // 3, i % 3)
                box.toggled.connect(self.refresh)
            layout.addLayout(grid)
        self.rename = QCheckBox("将“评审意见”列命名为“问题描述”")
        self.rename.toggled.connect(self.refresh)
        layout.addWidget(self.rename)
        self.preview = QLabel()
        self.preview.setWordWrap(True)
        self.preview.setMinimumHeight(60)
        layout.addWidget(self.preview)
        actions = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.apply_button = actions.button(QDialogButtonBox.Ok)
        self.apply_button.setText("应用")
        actions.button(QDialogButtonBox.Cancel).setText("取消")
        actions.accepted.connect(self.accept)
        actions.rejected.connect(self.reject)
        layout.addWidget(actions)
        self.select(fields)

    def select(self, names):
        self.rename.setChecked("问题描述" in names)
        for name, box in self.boxes.items():
            box.setChecked(name in names or (name == "评审意见" and "问题描述" in names))
        self.refresh()

    def refresh(self):
        self.rename.setEnabled(self.boxes["评审意见"].isChecked())
        chosen = {name for name, box in self.boxes.items() if box.isChecked()}
        order = ("序号", *HEADERS, *MANUAL_FIELDS)
        if self.rename.isChecked() and "评审意见" in chosen:
            chosen.remove("评审意见")
            chosen.add("问题描述")
            order = (*TRACKING_FIELDS, *(f for f in HEADERS if f != "评审人"))
        self.fields = tuple(name for name in order if name in chosen)
        ok = bool(chosen.difference(MANUAL_FIELDS))
        self.apply_button.setEnabled(ok)
        self.preview.setText(" → ".join(self.fields) if ok else "请至少勾选一个提取或生成的字段。")

    def accept(self):
        QSettings("CommentExtractor", "Desktop").setValue("review/fields", list(self.fields))
        super().accept()
