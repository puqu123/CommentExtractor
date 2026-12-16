from unittest.mock import Mock
import pytest

from commentextract import file_access, ooxml, word_layout
from commentextract.extract import extract_file
from .samples import make_word, make_excel, make_powerpoint


@pytest.mark.parametrize("make,suffix", [(make_word, ".docx"), (make_excel, ".xlsx"),
                                         (make_powerpoint, ".pptx")])
def test_transient_denial_preserves_comments(tmp_path, monkeypatch, make, suffix):
    path = make(tmp_path / ("review" + suffix))
    expected = extract_file(path, word_pages=False)
    assert expected.issues
    real = ooxml.ZipFile
    attempts = []

    def locked(name):
        attempts.append(name)
        if len(attempts) < 3:
            raise PermissionError(13, "denied", str(name))
        return real(name)

    monkeypatch.setattr(ooxml, "ZipFile", locked)
    monkeypatch.setattr(file_access.time, "sleep", Mock())
    result = extract_file(path, word_pages=False)
    assert not result.error and result.issues == expected.issues


def test_denied_source_remains_an_error(tmp_path, monkeypatch):
    path = make_excel(tmp_path / "input.xlsx")
    locked = Mock(side_effect=PermissionError(13, "denied", str(path)))
    monkeypatch.setattr(ooxml, "ZipFile", locked)
    monkeypatch.setattr(file_access.time, "sleep", Mock())
    result = extract_file(path)
    assert locked.call_count == 4
    assert "CE-E102" in result.error and "原文件" in result.error


def test_denied_doc_copy_retries_readonly_original(tmp_path, monkeypatch):
    source = tmp_path / "input.doc"
    source.write_bytes(b"fixture")
    data = make_word(tmp_path / "converted.docx").read_bytes()
    layout = Mock(side_effect=[PermissionError(13, "denied", "input.doc"), ([], data, [])])
    monkeypatch.setattr(word_layout, "read_layout", layout)
    result = extract_file(source)
    assert not result.error and result.issues
    assert layout.call_args.kwargs["copy_input"] is False
    assert source.read_bytes() == b"fixture"
