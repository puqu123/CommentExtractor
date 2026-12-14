import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import load_workbook
from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication

from commentextract.app import MainWindow, Worker
from commentextract.export import export_result
from commentextract.field_dialog import FieldDialog
from commentextract.inputs import is_export
from commentextract.models import HEADERS, TRACKING_FIELDS, Comment, Extraction, Issue, Screenshot
from commentextract.word_locations import display_path
from .test_developer_word import picture


def sample(tmp_path):
    root = Comment("1", "陈工", "=请核对型号", screenshots=[Screenshot("a.png", picture().getvalue())])
    return Extraction(tmp_path / "test.docx", [Issue("R0001", root)])


def test_simple_hierarchy_keeps_real_numbers():
    assert display_path("第1章 A > 1.1B > 1.1.1 C") == "第1章 A > B > C"
    assert display_path("第1章 A > 2D 图形 > 图 1-2 说明") == "第1章 A > 2D 图形 > 图 1-2 说明"


def test_tracking_preview_and_export(tmp_path, monkeypatch):
    app = QApplication.instance() or QApplication([])
    store = QSettings(str(tmp_path / "fields.ini"), QSettings.IniFormat)
    monkeypatch.setattr("commentextract.field_dialog.QSettings", lambda *args: store)
    window = MainWindow()
    result = sample(tmp_path)
    window.add_result(result)
    window.table.item(0, 7).setText("是")
    dialog = FieldDialog(window.fields)
    dialog.select(TRACKING_FIELDS)
    dialog.accept()
    window.apply_fields(dialog.fields)
    assert window.table.columnCount() == 8
    assert window.table.item(0, 2).text() == "=请核对型号"
    assert window.table.item(0, 3).text() == ""
    assert window.table.itemDelegateForColumn(7) is None
    worker = Worker([result], str(tmp_path), parent=window)
    worker.run()
    assert not worker.exported_issue_ids
    output = next(tmp_path.glob("*.xlsx"))
    assert not list(tmp_path.glob("*_附件"))
    wb = load_workbook(output)
    assert tuple(c.value for c in wb.active[1]) == TRACKING_FIELDS
    assert [c.value for c in wb.active[2]] == [1, "陈工", "=请核对型号", None, None, None, None, None]
    assert wb.active["C2"].data_type == "s"
    assert "!E:E" in wb["提取报告"]["B4"].value
    assert str(wb.active.data_validations.dataValidation[0].sqref) == "E2"
    wb.close()
    assert is_export(output)
    another = MainWindow()
    assert another.fields == TRACKING_FIELDS
    another.close()
    window.apply_fields(HEADERS)
    assert window.table.item(0, 7).text() == "是"
    window.dirty = False
    window.close()


def test_projected_columns_relocate_attachments_and_validation(tmp_path):
    result = sample(tmp_path)
    output = export_result(result, tmp_path, "custom.xlsx", fields=("上下文截图", "是否接受", "评审意见"))
    wb = load_workbook(output)
    assert wb.active._images[0].anchor._from.col == 0
    assert (tmp_path / wb.active["A2"].hyperlink.target).exists()
    assert "!B:B" in wb["提取报告"]["B4"].value
    wb.close()
    assert is_export(output)
    path = export_result(result, tmp_path, fields=("评审人", "问题描述"))
    wb = load_workbook(path)
    assert wb.active.max_column == 2 and wb.active["B2"].value == result.issues[0].root.text
    assert not wb.active._images
    wb.close()
