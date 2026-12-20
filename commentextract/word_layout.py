"""Optional read-only Word automation, using only a private temporary copy."""
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import time
from zipfile import ZipFile, BadZipFile
import re
from collections import defaultdict
import unicodedata

from .file_access import open_source, retry_access


def _page_paragraphs(pages, *, complete=True):
    """Reassemble paragraphs split across Word pages, preserving table cells."""
    rows = []
    pending = []
    start = end = None

    def finish():
        if pending:
            rows.append(dict(text="".join(pending), page=start, end_page=end))
            pending.clear()

    for page in pages:
        for index, fragment in enumerate(re.split(r"[\r\x07\x0c]", page["body"])):
            if index:
                finish()
            if fragment.strip():
                if not pending:
                    start = page["page"]
                end = page["page"]
                pending.append(fragment)
    if complete:
        finish()
    return rows


STAGES = {"WORD_START": "启动 Microsoft Word", "OPEN": "打开 Word 文件",
          "CONVERT": "转换旧版 Word 文件", "LAYOUT": "重新分页",
          "COMMENTS": "读取批注选区页码", "PAGES": "读取正文分页", "CLOSE": "关闭 Word 副本"}


class SavedRows(list):
    """Complete checkpoint rows returned after an interrupted Word session."""
    def __init__(self, path, reason):
        super().__init__()
        self.reason = reason
        if path.is_file():
            with path.open("rb") as stream:
                for line in stream:
                    try:
                        item = json.loads(line)
                    except (ValueError, UnicodeError):
                        continue  # A timeout may split the last UTF-8 character.
                    if isinstance(item, dict) and isinstance(item.get("start_page"), int):
                        self.append(item)


def _layout_budget(source):
    # Uncompressed XML is a better estimate of pagination work than embedded images.
    try:
        size = source.stat().st_size
        if source.suffix.lower() == ".doc":
            return min(600, 150 + size // 32768)
        with open_source(source) as stream, ZipFile(stream) as doc:
            size = sum(part.file_size for part in doc.infolist()
                       if part.filename in {"word/document.xml", "word/comments.xml"})
    except OSError:
        # Optional timeout estimation must not block Word from opening the copy.
        return 150
    except BadZipFile:
        pass  # Binary .doc
    return min(600, 150 + size // 32768)


def _run_word(command, environment, source, output, include_comments):
    from .progress import stage
    budget = _layout_budget(source)
    marker = output.with_suffix(".json.stage")
    rows = output.with_suffix(".json.rows")
    previous = None
    last_progress = time.monotonic()
    with subprocess.Popen(command, env=environment, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)) as process:
        try:
            while True:
                try:
                    code = process.wait(timeout=3)
                except subprocess.TimeoutExpired:
                    code = None
                try:
                    phase, _, hresult = marker.read_text(encoding="utf-8-sig").strip().partition("|")
                except OSError:
                    phase = hresult = ""
                label = STAGES.get(phase, "运行 Word")
                if code == 0:
                    return
                if code is not None:
                    detail = f"（HRESULT 0x{hresult}）" if re.fullmatch("[0-9A-F]{8}", hresult) else ""
                    raise RuntimeError(f"Microsoft Word 转换或页码读取未完成。{label}失败{detail}。")
                current = (phase, marker.stat().st_mtime_ns if marker.exists() else 0,
                           rows.stat().st_size if rows.exists() else 0)
                if current != previous:
                    previous = current
                    last_progress = time.monotonic()
                    if include_comments:
                        stage(92, label)
                limit = budget if phase in {"LAYOUT", "PAGES", "COMMENTS"} else 120
                if time.monotonic() - last_progress >= limit:
                    raise RuntimeError(f"Microsoft Word 转换或页码读取未完成。{label}超时，连续 {limit} 秒没有进展。")
        finally:
            if process.poll() is None:
                process.kill()


class ManualLayout(list):
    def __init__(self, pages, warning):
        super().__init__(_page_paragraphs(pages, complete=not warning))
        self.warning = warning


def _manual_layout(command, environment, source, output):
    """Resume from the first missing physical page of this private copy."""
    from .progress import stage
    pages = []
    environment.update(CE_WORD_RESUME="1", CE_WORD_TOTAL="", CE_WORD_OFFSET="")
    for attempt in range(2):
        try:
            _run_word(command, environment, source, output, False)
            problem = "Word 未返回完整的分页结果。"
        except (RuntimeError, OSError, subprocess.SubprocessError) as exc:
            problem = str(exc)
        while True:
            path = output.parent / f"{output.name}.page.{len(pages)+1}"
            if not path.exists():
                break
            try:
                row = json.loads(path.read_text(encoding="utf-8-sig"))
                if (not isinstance(row, dict) or not isinstance(row.get("body"), str)
                        or not all(isinstance(row.get(k), int) for k in ("total", "page", "stop"))
                        or row["total"] <= len(pages) or (pages and row["total"] != pages[0]["total"])):
                    break
            except (ValueError, OSError):
                break
            pages.append(row)
            if len(pages) == row["total"]:
                return ManualLayout(pages, "")
        if not attempt:
            stage(86, f"重试原手册分页，从第 {len(pages)+1} 页继续")
            if pages:
                environment.update(CE_WORD_RESUME=str(len(pages)+1), CE_WORD_TOTAL=str(pages[-1]["total"]),
                                   CE_WORD_OFFSET=str(pages[-1]["stop"]))
    if not pages:
        raise RuntimeError(problem)
    return ManualLayout(pages, f"原手册重试后已读取 {len(pages)}/{pages[0]['total']} 页。{problem} 已保留可确认的页码和路径。")


def _copy_input(source, target):
    with open_source(source) as stream, target.open("wb") as output:
        shutil.copyfileobj(stream, output)


def _converted_bytes(path):
    with open_source(path) as stream:
        return stream.read()


def read_layout(source, convert=False, include_comments=False, copy_input=True, *, convert_only=False):
    # Keep the legacy Word reader for the read-only .doc compatibility retry.
    script_name = "standard_word.ps1" if convert and include_comments and not copy_input else "word_layout.ps1"
    script = Path(__file__).with_name("assets") / script_name
    temporary = tempfile.TemporaryDirectory(prefix="CommentExtractor-word-")
    folder = Path(temporary.name)
    try:
        copy = folder / ("input" + Path(source).suffix)
        input_path = copy if copy_input else Path(source).resolve()
        if copy_input:
            retry_access(_copy_input, source, copy)
        result = folder / "layout.json"
        converted = folder / "converted.docx"
        environment = os.environ.copy()
        environment.update(CE_WORD_INPUT=str(input_path), CE_WORD_OUTPUT=str(result), CE_WORD_CONVERT=str(converted) if convert else "")
        environment["CE_WORD_COMMENTS"] = "1" if include_comments else "0"
        environment["CE_WORD_CONVERT_ONLY"] = "1" if convert_only else "0"
        command = ("& {\n" + script.read_text(encoding="utf-8")
                   + "\n} -InputFile $env:CE_WORD_INPUT -OutputFile $env:CE_WORD_OUTPUT"
                   " -ConvertedFile $env:CE_WORD_CONVERT -IncludeComments:($env:CE_WORD_COMMENTS -eq '1')"
                   " -ConvertOnly:($env:CE_WORD_CONVERT_ONLY -eq '1')")
        shell = Path(os.environ.get("SystemRoot", "C:/Windows")) / "System32/WindowsPowerShell/v1.0/powershell.exe"
        args = [str(shell), "-NoProfile", "-NonInteractive", "-Command", command]
        if not include_comments and not convert:
            return _manual_layout(args, environment, input_path, result), None
        problem = ""
        try:
            _run_word(args, environment, input_path, result, include_comments)
        except (OSError, RuntimeError, subprocess.SubprocessError) as exc:
            problem = str(exc) if isinstance(exc, RuntimeError) else "Microsoft Word 转换或页码读取未完成。无法执行排版脚本。"
            if not result.is_file() and (not include_comments or (convert and not converted.is_file())):
                raise RuntimeError(problem) from exc
        try:
            payload = json.loads(result.read_text(encoding="utf-8-sig"))
            if isinstance(payload, dict):
                paragraphs = _page_paragraphs(payload["pages"]) if "pages" in payload else payload.get("paragraphs", [])
                comments = payload.get("comments", [])
            else:  # Older script output, retained for compatibility with cached environments.
                paragraphs, comments = payload, []
            if not isinstance(paragraphs, list):
                raise ValueError("排版结果格式无效")
        except (OSError, ValueError, TypeError, KeyError, AttributeError) as exc:
            problem = problem or "Microsoft Word 未返回有效的页码结果。"
            if include_comments and (not convert or converted.is_file()):
                return [], retry_access(_converted_bytes, converted) if convert else None, SavedRows(folder / "layout.json.rows", problem)
            if convert and converted.is_file():
                return [], retry_access(_converted_bytes, converted)
            raise RuntimeError(problem) from exc
        result = (paragraphs, retry_access(_converted_bytes, converted) if convert else None)
        return result + (comments if isinstance(comments, list) else [],) if include_comments else result
    finally:
        # After a timeout Word may briefly retain a lock on its input copy.
        # A cleanup error must never replace the recovered comment rows.
        try:
            temporary.cleanup()
        except PermissionError:
            pass


def reference_page_labels(source, records, warnings):
    """Pair equal paragraphs in document order, never by XML offset alone."""
    from .progress import stage
    stage(86, "通过 Microsoft Word 读取原手册页码")
    try:
        layout, _ = read_layout(source)
        if getattr(layout, "warning", ""):
            warnings.append(layout.warning)
    except Exception as exc:
        warnings.append(f"原手册页码未获取：{exc} 已保留章节和题注。")
        return {}

    def key(value):
        # Keep punctuation, especially the separators in figure/table numbers.
        return re.sub(r"[\s\x00-\x1f]+", "", unicodedata.normalize("NFKC", value))

    original = defaultdict(list)
    rendered = defaultdict(list)
    for record in records:
        original[key(record[0])].append(record)
    for row in layout:
        if isinstance(row, dict) and isinstance(row.get("text"), str):
            rendered[key(row["text"])].append(row)
    labels = {}
    for value, group in original.items():
        rows = rendered.get(value, ())
        # A missing or extra occurrence (TOC, text box, revision) invalidates
        # occurrence order for this text. Leave it unresolved.
        if not value or len(rows) != len(group):
            continue
        for record, row in zip(group, rows):
            try:
                start = int(row.get("page") or 0)
                end = int(row.get("end_page") or start)
            except (ValueError, TypeError):
                continue
            if start > 0:
                pages = f"{start}–{end}" if end > start else str(start)
                labels[id(record)] = f"（第 {pages} 页）"
    return labels


PAGE_SUFFIX = re.compile(r"（第 [\d、–]+ 页）$")


def add_pages(location, context, paragraphs):
    # Never infer pages by counting XML paragraphs or page breaks.
    from .developer_word import normalized
    needles = [normalized(line) for line in context.splitlines() if len(normalized(line)) >= 8]
    lines = []
    for line in location.splitlines():
        if PAGE_SUFFIX.search(line) or line.endswith("（页码未获取）"):
            lines.append(line)
            continue
        if "位置未确定" in line or "位置未记录" in line:
            lines.append(line)
            continue
        if "截图 OCR" in line and "页" in line:
            lines.append(line)
            continue
        quote = re.search('搜索“([^”]+)”', line)
        terms = [normalized(quote.group(1))] if quote else needles
        candidates = [p for p in paragraphs if normalized(p["text"]) and any(
            n and (n in normalized(p["text"]) or normalized(p["text"]) in n) for n in terms)]
        same_heading = [p for p in candidates if p.get("heading") and normalized(p["heading"]) in normalized(line)]
        resolved = same_heading or candidates
        pages = sorted({page for p in resolved if len(resolved) == 1
                        for page in range(int(p["page"]), int(p.get("end_page", p["page"])) + 1) if page > 0})
        lines.append(line + ("（第 " + "、".join(map(str, pages)) + " 页）" if pages else "（页码未获取）"))
    return "\n".join(lines)


def apply_word_comment_positions(comments, word_comments):
    """Use Word's actual comment scope/page when it can be paired unambiguously."""
    def clean(value):
        return re.sub(r"[\s\x00-\x1f]+", "", unicodedata.normalize("NFKC", value or ""))

    # Index both sides before pairing. A single recovered row may belong to a
    # later occurrence of the same passage when a previous COM call failed.
    roots = [(clean(c.context), clean(c.text), clean(c.author)) for c in comments]
    rows = [(clean(r.get("scope")), clean(r.get("text")), clean(r.get("author"))) for r in word_comments]
    pairs = {}
    used = set()
    for fields in ((0, 1, 2), (0, 1), (0,), (1, 2), (1,)):
        groups = []
        for keys in (roots, rows):
            index = defaultdict(list)
            for i, values in enumerate(keys):
                key = tuple(values[f] for f in fields)
                if all(key):
                    index[key].append(i)
            groups.append(index)
        for key, left in groups[0].items():
            right = groups[1].get(key, [])
            if len(left) != len(right):
                continue
            if len(left) > 1:
                if (fields != (0, 1, 2) or any(comments[i].anchor_order is None for i in left)
                        or any(not isinstance(word_comments[j].get("start"), int) for j in right)):
                    continue
                left.sort(key=lambda i: comments[i].anchor_order)
                right.sort(key=lambda j: word_comments[j]["start"])
            for i, j in zip(left, right):
                if i not in pairs and j not in used:
                    pairs[i] = j
                    used.add(j)

    for i, j in pairs.items():
        comment, item = comments[i], word_comments[j]
        scope_text = item.get("scope", "").strip()
        heading = (item.get("heading", "") or "").strip()
        parts = (comment.location or "正文").split(" · 搜索“", 1)[0].split(" · ")
        if heading and len(parts) == 1 and heading not in parts:
            parts.append(heading)
        excerpt = re.search(r'搜索“([^”]+)”', comment.location)
        if scope_text:
            quote = re.sub(r"\s+", " ", scope_text).strip()[:48]
            if len(re.sub(r"\s+", " ", scope_text).strip()) > 48:
                quote += "…"
        else:
            quote = excerpt.group(1) if excerpt else ""
        if quote:
            parts.append(f'搜索“{quote}”')
        start_page, end_page = item.get("start_page"), item.get("end_page")
        try:
            start_page, end_page = int(start_page), int(end_page)
        except (TypeError, ValueError):
            start_page = end_page = 0
        if start_page > 0:
            page = f"第 {start_page} 页" if end_page <= start_page else f"第 {start_page}–{end_page} 页"
            comment.location = " · ".join(parts) + f"（{page}）"
        else:
            comment.location = " · ".join(parts)
    return comments
