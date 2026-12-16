from docx import Document

from commentextract.extract import extract_file
from .test_developer_word import picture


def test_explicit_locations_beat_repeated_text_and_table_cells(tmp_path, monkeypatch):
    manual = Document()
    sections = ["6.5.2 FastCheck 支持范围", "6.6.2 查看校准校验历史结果",
                "6.6.3 查看 FastCheck 历史结果", "7.12.3.1 查看诊断结果"]
    for title in sections:
        manual.add_heading(title, 3)
    captions = ["表 7-27 PrbsDiagnosis 界面说明", "图 7-32 校准前诊断（示意）"]
    manual.add_heading("7.13 诊断操作", 2)
    for caption in captions:
        manual.add_paragraph(caption)
    manual.add_heading("第10章 板卡手动维护保养", 1)
    noise = "配置诊断运行时间，默认是240s。"
    manual.add_paragraph(noise)
    shots = ["6.5.2FastCheck支持范围\n表6-16FastCheck支持范围", "6.6.2查看校准校验历史结果",
             "6.6.3查看FastCheck历史结果", "7. 12. 3. 1 查看诊断结果\n表7-80输出内容介绍",
             "表7-27PrbsDiagnosis界面说明", "图7-32校准前诊断\n（示意）", "表7-28 未知表格", "8.4.2 未知章节"]
    locations = locate(tmp_path, monkeypatch, manual, [s + "\n" + noise for s in shots],
                       [dict(text=t, page=i) for i, t in enumerate(sections + captions, 20)])
    assert locations[:4] == [f"{title}（第 {i} 页）" for i, title in enumerate(sections, 20)]
    assert locations[4:6] == [f"7.13 诊断操作 > {t}（第 {i} 页）" for i, t in enumerate(captions, 24)]
    assert "表7-28" in locations[6] and "8.4.2" in locations[7]
    assert all("第10章" not in loc for loc in locations)


def test_single_location_omits_chapter_prefix(tmp_path, monkeypatch):
    manual = Document()
    manual.add_heading("第2章 关于本文档", 1)
    manual.add_heading("产品版本", 2)
    body = "本手册适用于以下产品版本。"
    manual.add_paragraph(body)
    assert locate(tmp_path, monkeypatch, manual, [body], [dict(text=body, page=3)]) == [
        "关于本文档 > 产品版本（第 3 页）"]


def test_compact_paths_keep_page_and_last_real_heading(tmp_path, monkeypatch):
    manual = Document()
    text = "创建资产前请核对应用系统名称。"
    manual.add_heading("第5章 账号管理", 1)
    manual.add_heading("配置资产", 2)
    manual.add_heading("配置资产（手工创建）", 3)
    for leaf in ["配置应用系统资产", "配置网络资产"]:
        manual.add_heading(leaf, 4)
        manual.add_heading("操作步骤", 5)
        manual.add_paragraph(text)
    assert locate(tmp_path, monkeypatch, manual, [text], [dict(text=text, page=p) for p in (30, 31)]) == [
        "1、账号管理 > 配置资产 > 配置资产（手工创建） > 配置应用系统资产（第 30 页）\n"
        "2、账号管理 > 配置资产 > 配置资产（手工创建） > 配置网络资产（第 31 页）"]


def test_numbered_chapter_uses_opener_and_ignores_other_sections(tmp_path, monkeypatch):
    manual = Document()
    manual.add_heading("5 准备工作", 1)
    manual.add_heading("设备维护", 2)
    manual.add_heading("6 设备维护", 1)
    manual.add_heading("6.1 版本要求", 2)
    body = "维护前请检查设备运行状态。"
    manual.add_paragraph(body)
    manual.add_heading("7 手工操作", 1)
    manual.add_paragraph(body)
    locations = locate(tmp_path, monkeypatch, manual,
                       [f"6\n设备维护\n6.1 版本要求\n{body}\n详细介绍请参见\n7 手工操作", f"设备维护\n{body}\n6.1 版本要求"],
                       [dict(text="6 设备维护", page=15), dict(text="6.1 版本要求", page=16),
                        dict(text=body, page=17), dict(text=body, page=21)])
    assert locations == ["设备维护（第 15 页）"] * 2


def test_auto_numbering_and_split_heading_boxes(tmp_path, monkeypatch):
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    from commentextract.ocr import rapid_text

    doc = Document()
    numbering = doc.part.numbering_part.element
    numbering.append(parse_xml(f'''<w:abstractNum {nsdecls("w")} w:abstractNumId="91">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>
        <w:lvlText w:val="%1"/></w:lvl>
        <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>
        <w:lvlText w:val="%1.%2"/></w:lvl>
        <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="none"/>
        <w:lvlText w:val=""/></w:lvl></w:abstractNum>'''))
    numbering.append(parse_xml(f'''<w:num {nsdecls("w")} w:numId="91">
        <w:abstractNumId w:val="91"/><w:lvlOverride w:ilvl="0">
        <w:startOverride w:val="5"/></w:lvlOverride></w:num>'''))
    for title, depth in [("软件安装", 0), ("设备维护", 0), ("版本要求", 1), ("手动维护", 0),
                         ("前提条件", 2), ("维护步骤", 1)]:
        p = doc.add_heading(title, depth + 1)
        num = p._p.get_or_add_pPr().get_or_add_numPr()
        num.get_or_add_numId().val = 91
        num.get_or_add_ilvl().val = depth
    ocr = rapid_text([([[20, 10], [70, 80]], "6", 1),
                      ([[25, 170], [350, 200]], "6.1 版本要求", 1),
                      ([[95, 31], [310, 74]], "设备维护", 1)])
    assert ocr.splitlines()[0] == "6 设备维护"
    assert locate(tmp_path, monkeypatch, doc, [ocr, "6.1 版本要求", "7 手动维护", "维护步骤"]) == [
        "设备维护", "6.1 版本要求", "手动维护", "手动维护 > 维护步骤"]


def test_two_screenshots_share_chapter_and_only_export_source(tmp_path, monkeypatch):
    from docx.shared import Pt
    from .test_developer_word import make_review
    from commentextract.export import export_result
    from openpyxl import load_workbook
    doc = Document()
    doc.add_paragraph().add_run("6").font.size = Pt(36)
    doc.add_paragraph().add_run("设备维护").font.size = Pt(24)
    doc.add_paragraph("6.1 环境要求")
    body = "系统应自动记录每次维护的结果。"
    doc.add_paragraph(body)
    reference = tmp_path / "source.docx"
    doc.save(reference)

    def recognize(images, warnings):
        images[0].ocr_text = "6.1 环境要求\n" + body
        images[1].ocr_text = "6 设备维护\n" + body + "\n额外的批改标记"
        images[2].ocr_text = "无关图片"

    monkeypatch.setattr("commentextract.ocr.recognize_images", recognize)
    result = extract_file(make_review(tmp_path / "review.docx"), developer=True, reference=reference)
    assert result.issues[0].root.location == "1、6.1 环境要求\n2、设备维护"
    wb = load_workbook(export_result(result, tmp_path / "out"))
    assert wb.active["D2"].value == body
    assert wb.active["D3"].value is None
    wb.close()


def test_continuous_text_outweighs_an_isolated_repeat(tmp_path, monkeypatch):
    doc = Document()
    first = "请检查配置是否已经保存。"
    second = "注意查看设备的运行状态。"
    doc.add_heading("系统配置", 1)
    doc.add_paragraph(first)
    doc.add_paragraph(second)
    doc.add_heading("重复片段", 1)
    doc.add_paragraph(first)
    assert locate(tmp_path, monkeypatch, doc, [first + "\n" + second]) == ["系统配置"]


def test_chapter_disambiguates_reused_text_but_keeps_other_screenshot(tmp_path, monkeypatch):
    doc = Document()
    body = "请核对所有配置参数是否正确。"
    for title in ("5 手动配置", "6 自动配置"):
        doc.add_heading(title, 1)
        doc.add_paragraph(body)
    reference = tmp_path / "manual.docx"
    doc.save(reference)
    review = Document()
    review.add_paragraph("1、核对")
    for _ in range(3):
        review.add_picture(picture())
    path = tmp_path / "review.docx"
    review.save(path)

    def recognize(images, warnings):
        images[0].ocr_text = body
        images[1].ocr_text = "6 自动配置"
        if len(images) == 3:
            images[2].ocr_text = "5 手动配置"

    monkeypatch.setattr("commentextract.ocr.recognize_images", recognize)
    result = extract_file(path, developer=True, reference=reference)
    assert result.issues[0].root.location == "1、手动配置\n2、自动配置"
    review.paragraphs[-1].clear()
    review.save(path)
    result = extract_file(path, developer=True, reference=reference)
    assert result.issues[0].root.location == "自动配置"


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


def test_unrelated_and_broken_images_do_not_discard_other_locations(tmp_path, monkeypatch):
    from commentextract import developer_word
    doc = Document()
    doc.add_heading("第2章 关于本文档", 1)
    doc.add_heading("产品版本", 2)
    body = "以下是当前产品的版本信息。"
    doc.add_paragraph(body)
    original = developer_word.match_review_image

    def match(image, *args):
        if image.ocr_text == "异常截图":
            raise ValueError("bad image")
        return original(image, *args)

    monkeypatch.setattr(developer_word, "match_review_image", match)
    shots = [body] * 108
    shots[10:12] = ["其他软件的无关界面", "异常截图"]
    locations = locate(tmp_path, monkeypatch, doc, shots, [dict(text=body, page=3)])
    assert locations.count("关于本文档 > 产品版本（第 3 页）") == 106
    assert locations[10:12] == ["位置未确定（见截图）"] * 2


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
    assert locations == ["使用说明（第 4–5 页）", "1、安装说明（第 2 页）\n2、使用说明（第 4–5 页）"]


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
    table_location = "3.2 参数配置 > 表 3-1 测量参数（第 3 页）"
    assert locations == [table_location, table_location, "位置未确定（见截图）", "3.2 参数配置 > 图 3-3 数据统计（第 5 页）"]


def test_repeated_number_uses_caption_text_and_skips_cross_reference(tmp_path, monkeypatch):
    doc = Document()
    doc.add_paragraph("图 3-2 所示为数据统计界面。")
    doc.add_paragraph("图 3-2 安装向导")
    doc.add_paragraph("图 3-2 数据统计")
    doc.add_paragraph("图 3-21 保存记录")
    locations = locate(tmp_path, monkeypatch, doc, ["图\n３ — ２ 数 据 统 计", "Fig. 3-2", "图 3-2\n安装向导"])
    assert locations == ["图 3-2 数据统计", "1、图 3-2 安装向导\n2、图 3-2 数据统计", "图 3-2 安装向导"]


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
    assert locate(tmp_path, monkeypatch, doc, [""], ocr=False) == ["1、图 1 开始\n2、图 2 完成"]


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
