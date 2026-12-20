from unittest.mock import Mock
import pytest

from commentextract import file_access, ooxml, word_layout
from commentextract.extract import extract_file
from .samples import make_word, make_excel, make_powerpoint


@pytest.mark.skipif(file_access.os.name != "nt", reason="Windows file sharing")
@pytest.mark.parametrize("make,suffix", [(make_word, ".docx"), (make_excel, ".xlsx"),
                                         (make_powerpoint, ".pptx")])
def test_source_allows_read_while_another_process_can_rename(tmp_path, make, suffix):
    import _winapi
    path = make(tmp_path / ("中文评审" + suffix))
    before = path.read_bytes()
    expected = extract_file(path, word_pages=False)
    # A sync tool may hold DELETE access while sharing read, write and delete.
    import ctypes
    create = ctypes.WinDLL("kernel32", use_last_error=True).CreateFileW
    create.restype = ctypes.c_void_p
    handle = create(str(path), 0x10000, 7, None, 3, 0, None)
    assert handle != ctypes.c_void_p(-1).value
    try:
        result = extract_file(path, word_pages=False)
        assert not result.error and result.issues == expected.issues and result.issues
        word_layout._copy_input(path, tmp_path / "copy")
        assert (tmp_path / "copy").read_bytes() == before
    finally:
        _winapi.CloseHandle(handle)
    assert path.read_bytes() == before


@pytest.mark.skipif(file_access.os.name != "nt", reason="Windows file sharing")
def test_exclusive_lock_reports_windows_reason_without_source_name(tmp_path, monkeypatch):
    import _winapi
    from commentextract.support import support_report
    path = make_excel(tmp_path / "private_source.xlsx")
    handle = _winapi.CreateFile(str(path), _winapi.GENERIC_READ, 0, 0, 3, 0, 0)
    try:
        monkeypatch.setattr(file_access.time, "sleep", Mock())
        result = extract_file(path)
        assert "CE-E102" in result.error and "原文件被其他进程占用" in result.error
        report = support_report([result])
        assert "Windows 错误码：32" in report and path.name not in report
    finally:
        _winapi.CloseHandle(handle)
    assert extract_file(path).issues


def test_doc_can_parse_converted_package_without_another_temp_copy(tmp_path, monkeypatch):
    source = tmp_path / "review.doc"
    source.write_bytes(b"legacy placeholder")
    data = make_word(tmp_path / "converted.docx").read_bytes()
    monkeypatch.setattr(word_layout, "read_layout", lambda *a, **kw: ([], data, []))
    monkeypatch.setattr("commentextract.extract.tempfile.TemporaryDirectory",
                        Mock(side_effect=PermissionError("no further temp files")))
    result = extract_file(source)
    assert not result.error and result.comment_count == 2
    assert result.diagnostics["packages"][0]["role"] == "source"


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
