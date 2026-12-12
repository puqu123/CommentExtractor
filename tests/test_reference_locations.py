from docx import Document

from commentextract.extract import extract_file
from .test_developer_word import picture


def locate(tmp_path, monkeypatch, manual, screenshots, layout=None, *, ocr=True):
    reference = tmp_path / "manual.docx"
    manual.save(reference)
    review = Document()
    for index in range(len(screenshots)):
        review.add_paragraph(f"{index + 1}、请核对")
        review.add_picture(picture())
    path = tmp_path / "review.docx"
    review.save(path)

    def recognize(images, warnings):
        for image, value in zip(images, screenshots):
            image.ocr_text = value

    calls = []

    def paginate(source):
        calls.append(source)
        if isinstance(layout, Exception):
            raise layout
        return layout, None

    monkeypatch.setattr("commentextract.ocr.recognize_images", recognize)
    monkeypatch.setattr("commentextract.word_layout.read_layout", paginate)
    result = extract_file(path, developer=True, reference=reference, reference_pages=layout is not None, ocr=ocr)
    assert not result.error
    assert calls == ([reference] if layout is not None else [])
    return [issue.root.location for issue in result.issues]


def test_actual_body_page_wins_over_heading_and_ocr_page(tmp_path, monkeypatch):
    doc = Document()
    body = "测量完成后请及时保存结果。"
    for title in ["安装说明", "使用说明"]:
        doc.add_heading(title, 1)
        doc.add_paragraph(body)
    locations = locate(tmp_path, monkeypatch, doc, ["Page 12\n使用说明\n" + body, body], [
        dict(text="安装说明", page=1), dict(text=body, page=2),
        dict(text="使用说明", page=3), dict(text="\x0c", page=3),
        dict(text=body, page=4, end_page=5),
    ])
    assert locations == ["使用说明（第 4–5 页）", "安装说明（第 2 页）\n使用说明（第 4–5 页）"]


def test_short_cells_match_one_table_and_use_row_page(tmp_path, monkeypatch):
    doc = Document()
    doc.add_heading("3.2 参数配置", 1)
    doc.add_paragraph("表 3-1 测量参数")
    table = doc.add_table(rows=1, cols=3)
    for index, value in enumerate(["100 ms", "测量单位", "采样周期"]):
        table.cell(0, index).text = value
    doc.add_paragraph("表 3-2 其他参数")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "测量单位"
    doc.add_paragraph("图 3-3 数据统计")
    locations = locate(tmp_path, monkeypatch, doc,
                       ["测量单位\n采样周期", "表 3-1\n测量单位 采样周期", "测量单位", "图 3-3"], [
        dict(text="表 3-1 测量参数", page=2), dict(text="测量单位", page=3),
        dict(text="采样周期", page=3), dict(text="测量单位", page=4),
        dict(text="图 3-3 数据统计", page=5),
    ])
    table_location = "3.2 参数配置 · 表 3-1 测量参数（第 3 页）"
    assert locations == [table_location, table_location, "位置未确定（见截图）", "3.2 参数配置 · 图 3-3 数据统计（第 5 页）"]


def test_repeated_number_uses_caption_text_and_skips_cross_reference(tmp_path, monkeypatch):
    doc = Document()
    doc.add_paragraph("图 3-2 所示为数据统计界面。")
    doc.add_paragraph("图 3-2 安装向导")
    doc.add_paragraph("图 3-2 数据统计")
    doc.add_paragraph("图 3-21 保存记录")
    locations = locate(tmp_path, monkeypatch, doc, ["图\n３ — ２ 数 据 统 计", "Fig. 3-2", "图 3-2\n安装向导"])
    assert locations == ["图 3-2 数据统计", "图 3-2 安装向导\n图 3-2 数据统计", "图 3-2 安装向导"]


def test_shared_headers_are_weaker_than_specific_values(tmp_path, monkeypatch):
    doc = Document()
    for number, value in enumerate(["采样延时", "采样精度"], 1):
        doc.add_paragraph(f"表 {number} 参数")
        table = doc.add_table(rows=1, cols=3)
        for column, name in enumerate(["参数名称", "参数范围", value]):
            table.cell(0, column).text = name
    assert locate(tmp_path, monkeypatch, doc, ["参数名称 参数范围\n采样精度", "请检查参数名称及参数范围。"]) == [
        "表 2 参数", "位置未确定（见截图）"]


def test_toc_style_with_numeric_identifier_does_not_match(tmp_path, monkeypatch):
    from docx.enum.style import WD_STYLE_TYPE
    doc = Document()
    style = doc.styles.add_style("Table of Figures", WD_STYLE_TYPE.PARAGRAPH)
    style.style_id = "87"
    doc.add_paragraph("图 1 开始   5", style=style)
    doc.add_paragraph("图 1 开始")
    assert locate(tmp_path, monkeypatch, doc, ["图 1"]) == ["图 1 开始"]


def test_identical_embedded_image_without_ocr_preserves_multiple_uses(tmp_path, monkeypatch):
    doc = Document()
    doc.add_picture(picture())
    doc.add_paragraph("图 1 开始")
    doc.add_picture(picture())
    doc.add_paragraph("图 2 完成")
    assert locate(tmp_path, monkeypatch, doc, [""], ocr=False) == ["图 1 开始\n图 2 完成"]


def test_layout_failure_or_unpaired_repeats_never_guess_page(tmp_path, monkeypatch):
    doc = Document()
    doc.add_paragraph("图 1 启动")
    doc.add_paragraph("图 1 启动")
    for layout in (RuntimeError("Word 不可用"), [dict(text="图 1 启动", page=5)]):
        assert locate(tmp_path, monkeypatch, doc, ["图 1\n第 42 页"], layout) == ["图 1 启动（页码未获取）"]


def test_legacy_review_conversion_returns_pair(tmp_path, monkeypatch):
    doc = Document()
    doc.add_paragraph("1、转换后仍需保留意见")
    converted = tmp_path / "converted.docx"
    doc.save(converted)
    legacy = tmp_path / "review.doc"
    legacy.write_bytes(b"legacy")
    monkeypatch.setattr("commentextract.word_layout.read_layout", lambda *a, **kw: ([], converted.read_bytes()))
    result = extract_file(legacy, developer=True, ocr=False)
    assert not result.error
    assert result.issues[0].root.text == "1、转换后仍需保留意见"


def test_cross_reference_in_sentence_does_not_override_exact_body(tmp_path, monkeypatch):
    doc = Document()
    doc.add_heading("登录说明", 1)
    body = "登录前请在浏览器中安装安全证书并刷新页面。"
    doc.add_paragraph(body)
    doc.add_heading("安装安全证书", 1)
    assert locate(tmp_path, monkeypatch, doc, [body]) == ["登录说明"]


def test_page_body_preserves_split_paragraph_and_table_cells():
    from commentextract.word_layout import _page_paragraphs
    rows = _page_paragraphs([
        {"page": 3, "body": "标题\r正文跨"},
        {"page": 4, "body": "页\r参数\r\x07说明\r\x07\r\x07\x0c"},
        {"page": 5, "body": "尾段"},
    ])
    assert [(r["text"], r["page"], r["end_page"]) for r in rows] == [
        ("标题", 3, 3), ("正文跨页", 3, 4), ("参数", 4, 4), ("说明", 4, 4), ("尾段", 5, 5)]


def test_missing_page_does_not_duplicate_resolved_section(tmp_path, monkeypatch):
    doc = Document()
    doc.add_heading("产品声明", 1)
    body = "产品名称和商标归各自的所有者所有。"
    extra = "其他内容请阅读相关条款。"
    doc.add_paragraph(body)
    doc.add_paragraph(extra)
    assert locate(tmp_path, monkeypatch, doc, [body + "\n" + extra], [
        dict(text=body, page=7)]) == ["产品声明（第 7 页）"]


def test_multiple_page_candidates_expand_export_row(tmp_path):
    from openpyxl import load_workbook
    from commentextract.export import export_result
    from commentextract.models import Comment, Extraction, Issue

    locations = "\n".join(f"配置参数 / 导入参数 / 操作步骤（第 {page} 页）" for page in range(1, 7))
    issue = Issue("R0001", Comment("1", "", "意见", location=locations))
    result = Extraction(tmp_path / "review.docx", [issue])
    workbook = load_workbook(export_result(result, tmp_path))
    assert workbook.active["C2"].value == locations
    assert 60 < workbook.active.row_dimensions[2].height <= 409
    workbook.close()
