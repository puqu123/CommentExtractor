from pathlib import Path
from contextlib import ExitStack
import tempfile

from .file_access import access_hint, retry_access
from .models import Extraction, group_comments
from .support import Collector, absolute_path, exception_details

SUPPORTED = {".doc", ".docx", ".xlsx", ".pptx"}


def extract_file(path, *, developer=False, reviewer="", reference=None, ocr=True, progress=None, word_pages=True,
                 reference_pages=False, ocr_backend="windows", ai=False) -> Extraction:
    source = absolute_path(path)
    result = Extraction(source)
    diagnostic = Collector(source, "developer_word" if developer else "standard")
    from .progress import callback, stage
    token = callback.set(progress)
    temporary = ExitStack()
    try:
        stage(5, "打开文件")
        suffix = source.suffix.lower()
        read_path = source
        converted = None
        layout = []
        word_comments = []
        if suffix == ".doc":
            from .word_layout import read_layout
            stage(10, "通过 Microsoft Word 转换旧格式副本")
            try:
                conversion = read_layout(source, convert=True, include_comments=not developer, convert_only=developer)
            except (RuntimeError, PermissionError) as exc:
                if isinstance(exc, PermissionError) and exc.filename and Path(exc.filename) == source:
                    raise
                # Some Word installations reject a temporary copy of legacy
                # documents; retry opening the original read-only, still saving
                # the converted output only inside the temporary workspace.
                conversion = read_layout(source, convert=True, include_comments=not developer,
                                         convert_only=developer, copy_input=False)
            layout, converted = conversion[:2]
            if not developer:
                word_comments = conversion[2]
            if developer:
                folder = Path(temporary.enter_context(tempfile.TemporaryDirectory(prefix="CommentExtractor-doc-")))
                read_path = folder / "converted.docx"
                retry_access(read_path.write_bytes, converted)
                diagnostic.source = absolute_path(read_path)
            suffix = ".docx"
        if suffix not in SUPPORTED:
            raise ValueError("支持 .doc、.docx、.xlsx、.pptx；.doc 依赖 Microsoft Word，.xls/.ppt 请先另存为新格式。PDF 已移出需求范围。")
        if developer and suffix != ".docx":
            raise ValueError("开发评审正文模式仅支持 .docx 文件。")
        if suffix == ".docx":
            if developer:
                from .developer_word import read_developer_word
                reference_read = reference
                if reference and Path(reference).suffix.lower() == ".doc":
                    from .word_layout import read_layout
                    stage(20, "通过 Microsoft Word 转换原手册副本")
                    try:
                        _, converted_reference = read_layout(reference, convert=True, convert_only=True)
                        folder = Path(temporary.enter_context(tempfile.TemporaryDirectory(prefix="CommentExtractor-manual-")))
                        reference_read = folder / "manual.docx"
                        retry_access(reference_read.write_bytes, converted_reference)
                    except (RuntimeError, OSError) as exc:
                        result.warnings.append("原手册未能读取：" + str(exc) + " 已保留评审意见及截图。")
                        reference_read = None
                comments = read_developer_word(read_path, result.warnings, reviewer, reference_read, ocr, ocr_backend,
                                               ai, reference_pages=reference_pages)
            else:
                from .word import read_word
                if converted is None:
                    comments = read_word(read_path, result.warnings)
                else:
                    # The conversion already returned a complete package. Do not
                    # require a second writable temp directory to parse it.
                    comments = read_word(source, result.warnings, data=converted)
        elif suffix == ".xlsx":
            from .excel import read_excel
            comments = read_excel(source, result.warnings)
        else:
            from .powerpoint import read_powerpoint
            comments = read_powerpoint(source, result.warnings)
        stage(87, "整理意见与回复")
        result.issues = group_comments(comments, result.warnings)
        for issue in result.issues:
            issue.source = source
        if word_pages and result.issues and suffix == ".docx" and not developer:
            from .word_layout import read_layout, add_pages
            stage(90, "通过 Microsoft Word 读取排版页码")
            try:
                if source.suffix.lower() != ".doc":
                    layout, _, read_comments = read_layout(source, include_comments=True)
                    word_comments = read_comments
                if getattr(word_comments, "reason", ""):
                    result.warnings.append(word_comments.reason + " 已保留提取内容及已读取的页码。")
                if word_comments:
                    from .word_layout import apply_word_comment_positions
                    ordinary_comments = [issue.root for issue in result.issues]
                    apply_word_comment_positions(ordinary_comments, word_comments)
            except Exception as exc:
                result.warnings.append(str(exc) + " 已保留提取内容及标题定位。")
                layout = []
            # A malformed page cannot invalidate extracted comments or replies.
            for issue in result.issues:
                try:
                    issue.root.location = add_pages(issue.root.location, issue.root.context, layout)
                except Exception as exc:
                    result.warnings.append(f"意见 {issue.id} 页码处理失败（{type(exc).__name__}），保留原位置和批注。")
            from .word_layout import PAGE_SUFFIX
            total = len(result.issues)
            success = sum(bool(PAGE_SUFFIX.search(issue.root.location)) for issue in result.issues)
            diagnostic.word_layout.update(status="comments", total=total, with_page=success)
            result.page_report = f"Word 批注页码获取成功 {success}/{total} 条"
            if success < total:
                result.warnings.append(f"有 {total - success} 条主批注未能确认页码，已保留批注及回复。")
        result.warnings = list(dict.fromkeys(result.warnings))
    except Exception as exc:
        diagnostic.error = exception_details(exc)
        result.error = f"[{diagnostic.error['code']}] {type(exc).__name__}：{exc}"
        if isinstance(exc, PermissionError):
            result.error += " " + access_hint(exc, source)
    finally:
        result.diagnostics = diagnostic.finish(result)
        stage(100, "处理完成" if not result.error else "处理结束，有异常")
        callback.reset(token)
        try:
            temporary.close()
        except PermissionError:
            result.warnings.append("转换临时文件仍被占用，清理未完成。已保留提取结果。")
    return result
