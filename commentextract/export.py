from __future__ import annotations

import os
import re
import tempfile
import unicodedata
from io import BytesIO
from pathlib import Path
from urllib.parse import quote

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

from .models import HEADERS, ACCEPTANCE, IMAGE_EXTENSIONS, field_values, valid_fields

INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def export_result(result, output_dir, filename=None, content_mode="both", *, fields=None):
    """One workbook per source; atomically reserve names and never overwrite."""
    fields = HEADERS if fields is None else fields
    if not valid_fields(fields):
        raise ValueError("请选择有效的导出字段。")
    columns = {name: i for i, name in enumerate(fields, 1)}
    screenshot = columns.get("上下文截图")
    if content_mode not in {"both", "text", "images"}:
        raise ValueError("未知的内容导出方式。")
    if result.error:
        raise ValueError("提取失败的文件不能导出为空意见表：" + result.error)
    from .progress import stage
    stage(5, "准备 Excel 和截图附件")
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    if filename is not None:
        if Path(filename).name != filename or not filename.lower().endswith(".xlsx") or re.search(r'[<>:"/\\|?*\x00-\x1f]', filename):
            raise ValueError("请指定有效的 Excel 文件名（.xlsx），不要包含路径或文件名特殊字符。")
        base = Path(filename).stem
    else:
        base = result.source.stem + "_评审意见提取"
    counter = 1
    while True:
        suffix = "" if counter == 1 else f"_{counter}"
        target = output_dir / f"{base}{suffix}.xlsx"
        try:
            with target.open("xb"):
                pass
            break
        except FileExistsError:
            counter += 1
    assets = output_dir / (target.stem + "_附件")
    # Existing adjacent assets may belong to an earlier moved/deleted workbook.
    if assets.exists():
        import uuid
        assets = output_dir / (target.stem + "_附件_" + uuid.uuid4().hex[:8])
    warnings = list(result.warnings)
    created_assets = []
    tempfile_path = None
    workbook = Workbook()
    summary = workbook.active
    summary.title = "评审汇总"
    workbook.properties.identifier = "CommentExtractor.review.v1"
    summary.append(list(fields))

    def set_text(cell, value):
        value = "" if value is None else str(value)
        clean = INVALID_XML.sub("\ufffd", value)
        if len(clean) > 32767 or clean != value:
            assets.mkdir(exist_ok=True)
            attachment = assets / f"文本_{cell.parent.title}_{cell.coordinate}.txt"
            attachment.write_text(value, encoding="utf-8")
            created_assets.append(attachment)
            relative = attachment.relative_to(output_dir).as_posix()
            clean = clean[:1500] + "\n〔完整原文见此单元格链接的 TXT 附件〕"
            cell.hyperlink = quote(relative, safe="/")
            warnings.append("有超长文字或特殊控制字符，完整原文已保存到 TXT 附件，请与 Excel 一同保留。")
        cell.value = clean
        # Treat all document-origin strings as literal text, including '=...', '+...'.
        cell.data_type = "s"

    try:
        for row, issue in enumerate(result.issues, 2):
            issue_mode = issue.root.export_mode if content_mode == "both" else content_mode
            stage(10 + int(70 * (row - 1) / max(1, len(result.issues))), f"整理 Excel 意见 {row-1}/{len(result.issues)}")
            if issue.acceptance not in ACCEPTANCE:
                raise ValueError("是否接受只能填写：是、否、重复，或留空。")
            for column, value in enumerate(field_values(issue, result.source.name, fields, row-1), 1):
                if column == columns.get("序号"):
                    summary.cell(row, column, value)
                    continue
                if column == columns.get("对应原文／内容") and issue_mode == "images" and issue.screenshots:
                    value = ""
                set_text(summary.cell(row, column), value)
            if screenshot and issue.screenshots and issue_mode != "text":
                from PIL import Image as PILImage, ImageOps
                from openpyxl.drawing.image import Image as ExcelImage
                assets.mkdir(exist_ok=True)
                image_names = []
                originals = []
                for index, image in enumerate(issue.screenshots, 1):
                    extension = Path(image.name).suffix.lower()
                    if extension not in IMAGE_EXTENSIONS:
                        extension = ".bin"
                    attachment = assets / f"截图_{row - 1:04d}_{index:02d}{extension}"
                    attachment.write_bytes(image.data)
                    created_assets.append(attachment)
                    image_names.append(attachment.name)
                    try:
                        with PILImage.open(BytesIO(image.data)) as source:
                            originals.append(source.convert("RGB"))
                    except Exception:
                        warnings.append("有截图不能生成缩略图，已保留原始附件。")
                cell = summary.cell(row, screenshot)
                preview = assets / f"截图_{row - 1:04d}_预览.png"
                if originals:
                    # Preserve readable resolution in the linked preview; only
                    # the separate image embedded in Excel is a tiny thumbnail.
                    width = max(image.width for image in originals)
                    height = sum(image.height + 10 for image in originals)
                    scale = min(1, 16000 / max(width, height), (32_000_000 / (width * height)) ** .5)
                    gallery = PILImage.new("RGB", (max(1, int(width * scale)), max(1, int(height * scale))), "white")
                    offset = 0
                    for image in originals:
                        tile = ImageOps.contain(image, (max(1, int(image.width * scale)), max(1, int(image.height * scale))))
                        gallery.paste(tile, (0, offset))
                        offset += tile.height + max(1, int(10 * scale))
                    gallery.save(preview)
                    created_assets.append(preview)
                    thumbnail_data = BytesIO()
                    ImageOps.contain(gallery, (170, 52)).save(thumbnail_data, format="PNG")
                    thumbnail_data.seek(0)
                    thumbnail = ExcelImage(thumbnail_data)
                    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
                    from openpyxl.drawing.xdr import XDRPositiveSize2D
                    thumbnail.anchor = OneCellAnchor(_from=AnchorMarker(col=screenshot-1, row=row-1, rowOff=20*9525),
                                                    ext=XDRPositiveSize2D(int(thumbnail.width*9525), int(thumbnail.height*9525)))
                    summary.add_image(thumbnail)
                set_text(cell, f"查看截图（{len(image_names)}张）")
                gallery_page = assets / f"截图_{row - 1:04d}_列表.html"
                links = "".join(f'<li><a href="{quote(name)}">查看截图 {i}</a></li>'
                                for i, name in enumerate(image_names, 1))
                gallery_page.write_text('<!doctype html><html lang="zh-CN"><meta charset="utf-8">'
                    '<title>截图列表</title><style>body{font-family:system-ui,sans-serif;margin:32px;'
                    'color:#193652}li{margin:18px 0}a{color:#087c70;font-size:18px}</style>'
                    '<h1>截图列表</h1><p>点击查看原图</p><ol>' + links + '</ol></html>', encoding="utf-8")
                created_assets.append(gallery_page)
                link = gallery_page
                cell.hyperlink = link.relative_to(output_dir).as_posix()
                for image in originals:
                    image.close()
            elif screenshot and issue_mode == "text":
                set_text(summary.cell(row, screenshot), "")
        for name, options in [("是否接受", ACCEPTANCE[1:]), ("修改情况", ("已修改", "未修改", "重复"))]:
            if name not in columns:
                continue
            letter = get_column_letter(columns[name])
            validation = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
            validation.errorTitle = "请选择" + name
            validation.error = "请选择：" + "、".join(options) + "；也可以留空。"
            validation.showErrorMessage = name == "是否接受"
            validation.errorStyle = "stop"
            summary.add_data_validation(validation)
            validation.add(f"{letter}2:{letter}{max(2, summary.max_row)}")
        report = workbook.create_sheet("提取报告")
        report.append(["项目", "结果"])
        partial = any(w.startswith("部分提取：") for w in warnings)
        status = "部分提取（存在未读取部件，请核对）" if partial else ("提取完成（有提示，请核对完整性）" if warnings else "提取完成")
        report.append(["处理结果", status if result.issues else "未发现可读取批注"])
        report.append(["主意见数量", len(result.issues)])
        count_field = next((name for name in ("是否接受", "修改情况") if name in columns), None)
        duplicate_count = sum(issue.acceptance == "重复" for issue in result.issues)
        if count_field:
            letter = get_column_letter(columns[count_field])
            duplicate_count = f'=COUNTIF(\'评审汇总\'!{letter}:{letter},"重复")'
        report.append(["重复意见数量", duplicate_count])
        report.append(["去除已标记重复的意见数量", "=B3-B4"])
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.calculation.calcMode = "auto"
        report.append(["回复数量", result.comment_count - len(result.issues)])
        report.append(["使用说明", "修改人、修改情况、分类、细分和备注如有选用，请在 Excel 中填写。回复人仅表示回复作者。"])
        report.append(["统计说明", f"重复数按“{count_field}”列中的“重复”自动计算。" if count_field
                       else "重复数采用导出时已标记为重复的意见数量。"])
        report.append(["附件说明", "如有 TXT 或截图，请将 Excel 和同名附件目录一起移动。点击截图列的文字链接打开本地截图列表，再逐张查看原图。普通 .xlsx 不含双击放大宏。"])
        if result.page_report:
            report.append(["页码统计", ""])
            set_text(report.cell(report.max_row, 2), result.page_report)
        for warning in dict.fromkeys(warnings):
            report.append(["提示", ""])
            set_text(report.cell(report.max_row, 2), warning)
        if result.sources:
            report.append(["汇总源文件数", len(result.sources)])
            for source in result.sources:
                report.append(["汇总来源文件", ""])
                set_text(report.cell(report.max_row, 2), str(source))
            report.append(["意见来源", "原始评审返回文件"])
            for number, issue in enumerate(result.issues, 1):
                row = report.max_row + 1
                set_text(report.cell(row, 1), issue.id if "意见编号" in columns else str(number))
                set_text(report.cell(row, 2), str(issue.source or result.source))
        source_types = {Path(p).suffix.lower() for p in (result.sources or [result.source])}
        location_width = 16 if source_types == {".xlsx"} else 32
        sizes = dict(zip(HEADERS, [14, 38, location_width, 48, 18, 16, 52, 16, 22, 60]))
        sizes.update({"序号": 10, "问题描述": 52, "备注": 40})
        widths = {"评审汇总": [sizes.get(name, 16) for name in fields], "提取报告": [22, 100]}
        for sheet in workbook:
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            sheet.sheet_view.zoomScale = 90
            sheet.row_dimensions[1].height = 30
            for cell in sheet[1]:
                cell.font = Font(name="微软雅黑", color="FFFFFF", bold=True, size=11)
                cell.fill = PatternFill("solid", fgColor="193652")
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            for row in sheet.iter_rows(min_row=2):
                for cell in row:
                    cell.font = Font(name="微软雅黑", size=11, color="176B8A" if cell.hyperlink else "243447")
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    cell.fill = PatternFill("solid", fgColor="F0F6FA" if cell.row % 2 == 0 else "FFFFFF")
                height = 60 if sheet != report else 42
                location = row[columns["位置"]-1].value if sheet != report and "位置" in columns else ""
                if "\n" in (location or ""):
                    # Don't hide alternative locations below the first few lines.
                    lines = 0
                    for line in location.splitlines():
                        width = sum(2 if unicodedata.east_asian_width(c) in "FW" else 1 for c in line)
                        lines += 1 + max(0, width - 1) // (location_width - 3)
                    height = min(409, max(height, 18 * lines + 6))
                sheet.row_dimensions[row[0].row].height = height
            for index, width in enumerate(widths[sheet.title], 1):
                sheet.column_dimensions[get_column_letter(index)].width = width
        fd, name = tempfile.mkstemp(suffix=".xlsx", dir=str(output_dir))
        os.close(fd)
        tempfile_path = Path(name)
        stage(90, "写入 Excel 文件")
        workbook.save(tempfile_path)
        os.replace(tempfile_path, target)
        stage(100, "Excel 导出完成")
        return target
    except Exception:
        target.unlink(missing_ok=True)
        for asset in created_assets:
            asset.unlink(missing_ok=True)
        if assets.exists() and not any(assets.iterdir()):
            assets.rmdir()
        raise
    finally:
        workbook.close()
        if tempfile_path:
            tempfile_path.unlink(missing_ok=True)
