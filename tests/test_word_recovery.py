import json
from types import SimpleNamespace
from subprocess import TimeoutExpired

from docx import Document
from openpyxl import load_workbook

from commentextract import word_layout
from commentextract.extract import extract_file
from commentextract.export import export_result
from commentextract.models import Comment
from .samples import make_word


def test_manual_resume_does_not_repeat_pages(tmp_path, monkeypatch):
    manual = tmp_path / "manual.docx"
    Document().save(manual)
    starts = []

    def read(command, env, path, output, include_comments):
        first = int(env["CE_WORD_RESUME"])
        starts.append(first)
        if first == 2:
            assert env["CE_WORD_OFFSET"] == "50" and env["CE_WORD_TOTAL"] == "2"
        row = dict(page=first + 9, total=2, stop=first * 50,
                   body="首段\r跨页" if first == 1 else "说明\r末段\r")
        output.with_suffix(f".json.page.{first}").write_text(json.dumps(row), encoding="utf8")
        if first == 1:
            raise RuntimeError("分页超时")

    monkeypatch.setattr(word_layout, "_run_word", read)
    rows, _ = word_layout.read_layout(manual)
    assert starts == [1, 2]
    assert rows == [dict(text="首段", page=10, end_page=10), dict(text="跨页说明", page=10, end_page=11),
                    dict(text="末段", page=11, end_page=11)]


def test_failed_retry_keeps_finished_pages_and_ignores_torn_paragraph(tmp_path, monkeypatch):
    manual = tmp_path / "manual.docx"
    Document().save(manual)
    starts = []

    def read(command, env, path, output, include_comments):
        starts.append(env["CE_WORD_RESUME"])
        row = dict(page=5, total=3, stop=40, body="已完成\r未完成")
        output.with_suffix(".json.page.1").write_text(json.dumps(row), encoding="utf8")
        output.with_suffix(".json.page.2.tmp").write_bytes(b'{"body":')
        raise RuntimeError("分页超时")

    monkeypatch.setattr(word_layout, "_run_word", read)
    records = [("已完成", "位置一", None), ("未完成", "位置二", None)]
    warnings = []
    assert word_layout.reference_page_labels(manual, records, warnings) == {id(records[0]): "（第 5 页）"}
    assert starts == ["1", "2"] and "1/3" in warnings[0]


def test_timeout_keeps_completed_rows_and_all_comments(tmp_path, monkeypatch):
    source = tmp_path / "sample.docx"
    doc = Document()
    for label in ("甲", "乙", "丙"):
        run = doc.add_paragraph().add_run("相同选区")
        doc.add_comment(run, "核对" + label, "评审")
    doc.save(source)

    def interrupted(command, env, path, output, include_comments):
        row = dict(scope="相同选区", text="核对乙", author="评审", start_page=9, end_page=9)
        output.with_suffix(".json.rows").write_bytes(json.dumps(row).encode() + b'\n{"text":"\xe4')
        raise RuntimeError("读取批注选区页码超时")

    monkeypatch.setattr(word_layout, "_run_word", interrupted)
    result = extract_file(source)
    assert not result.error and "1/3" in result.page_report
    assert any("超时" in w for w in result.warnings)
    wb = load_workbook(export_result(result, tmp_path / "out"))
    rows = list(wb.active.values)[1:]
    assert [r[6] for r in rows] == ["核对甲", "核对乙", "核对丙"]
    assert [r[2].split("（")[-1] for r in rows] == ["页码未获取）", "第 9 页）", "页码未获取）"]
    assert ("页码统计", result.page_report) in list(wb.worksheets[1].values)
    wb.close()


def test_word_start_failure_keeps_thread(tmp_path, monkeypatch):
    def fail(*args):
        raise RuntimeError("启动 Microsoft Word 失败")
    monkeypatch.setattr(word_layout, "_run_word", fail)
    result = extract_file(make_word(tmp_path / "review.docx"))
    assert not result.error and "0/1" in result.page_report
    assert result.issues[0].replies[0].text == "接受，将补充测试环境和并发数量。"
    assert any("启动 Microsoft Word 失败" in w for w in result.warnings)


def test_identical_comments_use_anchor_order_only_when_complete():
    comments = [Comment(str(i), "甲", "核对", context="重复", anchor_order=i) for i in (2, 1)]
    rows = [dict(author="甲", text="核对", scope="重复", start=p*20, start_page=p, end_page=p)
            for p in (4, 7)]
    word_layout.apply_word_comment_positions(comments, rows[:1])
    assert not any(c.location for c in comments)
    word_layout.apply_word_comment_positions(comments, rows)
    assert [c.location[-6:] for c in comments] == ["第 7 页）", "第 4 页）"]


def test_only_stalled_word_times_out(tmp_path, monkeypatch):
    output = tmp_path / "layout.json"
    source = tmp_path / "input.doc"
    source.write_bytes(b"fixture")
    output.with_suffix(".json.stage").write_text("COMMENTS")
    clock = SimpleNamespace(now=0)

    class Worker:
        def wait(self, timeout):
            clock.now += 80
            if clock.now <= 240:
                with output.with_suffix(".json.rows").open("ab") as stream:
                    stream.write(b"{}\n")
            raise TimeoutExpired("test", timeout)

        def poll(self):
            return None

        def kill(self):
            clock.stopped = clock.now

        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

    import pytest
    monkeypatch.setattr(word_layout, "time", SimpleNamespace(monotonic=lambda: clock.now))
    monkeypatch.setattr(word_layout, "subprocess", SimpleNamespace(
        Popen=lambda *a, **kw: Worker(), DEVNULL=-3, TimeoutExpired=TimeoutExpired))
    with pytest.raises(RuntimeError, match="读取批注选区页码超时"):
        word_layout._run_word([], {}, source, output, True)
    assert clock.stopped == 400


def test_page_failure_does_not_exclude_readable_file_from_export(tmp_path, monkeypatch):
    source = make_word(tmp_path / "review.docx")
    baseline = extract_file(source, word_pages=False)

    def broken_page(*args):
        raise ValueError("invalid page")

    monkeypatch.setattr(word_layout, "read_layout", lambda *a, **kw: ([], None, []))
    monkeypatch.setattr(word_layout, "add_pages", broken_page)
    result = extract_file(source, word_pages=True)
    assert not result.error
    assert result.issues[0].root.location == baseline.issues[0].root.location
    assert "0/1" in result.page_report
    workbook = load_workbook(export_result(result, tmp_path / "out"))
    try:
        assert workbook.active["G2"].value == baseline.issues[0].root.text
        assert baseline.issues[0].replies[0].text in workbook.active["J2"].value
    finally:
        workbook.close()
