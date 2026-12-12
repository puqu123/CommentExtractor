"""Explicit opt-in extraction of numbered review prose and its screenshots."""
from pathlib import Path
from collections import defaultdict
from hashlib import sha256
import re
import unicodedata
from difflib import SequenceMatcher

from .models import Comment, Screenshot, IMAGE_EXTENSIONS
from .ooxml import Package, attr, elements, local, text
from .word_locations import excerpt, paragraph_records

NUMBER = re.compile(r"^\s*(?:\d{1,3}[、．.](?!\d)|[（(]\d{1,3}[）)]|\d{1,3}[）)])\s*(.*)", re.S)
PAGE = re.compile(r"(?:第\s*(\d(?:[ \t]*\d){0,4})\s*页|\b(?:page|p\.)[ \t]*[:：]?[ \t]*(\d(?:[ \t]*\d){0,4})(?!\d)|(?:页码|页号)[ \t]*[:：]?[ \t]*(\d(?:[ \t]*\d){0,4})(?!\d))", re.I)
CAPTION = re.compile(
    r"^(图|表|figure|fig\.?|table)\s*(\d+(?:[-.]\d+)*)(?![\d.-])"
    r"(?=$|[\s:、\u3400-\u9fff])[\s:、]*(.*)", re.I
)
HEADING = re.compile(
    r"^(?:第[一二三四五六七八九十百\d]+[章节]|\d+(?:\.\d+){0,5}[、.]?)"
    r"\s*[^\W\d_][^。；;]{0,119}$"
)


def normalize_ocr_line(value):
    value = unicodedata.normalize("NFKC", value).strip()
    value = re.sub(r"(?<=\d)\s*\.\s*(?=\d)", ".", value)
    value = re.sub(r"(?<=\d)\s*[一－–—−‑-]\s*(?=\d)", "-", value)
    return re.sub(r"(?<=[\u3400-\u9fff])\s+(?=[\u3400-\u9fff])", "", value)


def normalized(value):
    return re.sub(r"[\W_]+", "", normalize_ocr_line(value).casefold())


def unique_records(records):
    result = []
    seen = set()
    for record in records:
        if id(record) not in seen:
            result.append(record)
            seen.add(id(record))
    return result


def caption_parts(value):
    match = CAPTION.fullmatch(normalize_ocr_line(value))
    if match:
        kind, number, title = match.groups()
        # Body references like "图 2-1 所示为…" are not captions.
        if re.match(r"^(?:所示|所列|显示了|给出了|描述了|列出了|shows?\b|lists?\b)", title, re.I):
            return None
        return ("图" if kind == "图" or kind.lower().startswith("fig") else "表", number), normalized(title)


def caption_key(value):
    parts = caption_parts(value)
    return parts[0] if parts else None


def explicit_location(value):
    lines = [normalize_ocr_line(line) for line in value.splitlines()]
    found = [line for line in lines if caption_key(line)]
    if not found:
        found = [line for line in lines if HEADING.fullmatch(line) and not PAGE.fullmatch(line)]
    return "\n".join(f"截图识别：{line}（待核对）" for line in dict.fromkeys(found))


def reference_objects(package, document, records, warnings):
    """Map table cells and embedded image bytes to adjacent caption records."""
    tables = {}
    figures = defaultdict(list)
    digests = {}
    relationships = package.rels("word/document.xml")
    pictures = {}
    for paragraph in elements(document, "p"):
        for node in paragraph.iter():
            if local(node.tag) in {"blip", "imagedata"}:
                relation = relationships.get(attr(node, "embed") or attr(node, "id"))
                if relation and relation[0] == "image":
                    pictures.setdefault(id(paragraph), []).append(relation[1])

    for parent in document.iter():
        blocks = [node for node in parent if local(node.tag) in {"p", "tbl"}
                  and (local(node.tag) == "tbl" or id(node) in records or id(node) in pictures)]
        for index, node in enumerate(blocks):
            table = local(node.tag) == "tbl"
            if not table and id(node) not in pictures:
                continue
            # Between consecutive objects prefer a table label above, a figure label below.
            previous = blocks[index - 2] if index >= 2 else None
            following = blocks[index + 2] if index + 2 < len(blocks) else None
            neighbors = []
            if index and (table or id(previous) not in pictures):
                neighbors.append(blocks[index - 1])
            if index + 1 < len(blocks) and (not table or following is None or local(following.tag) != "tbl"):
                neighbors.append(blocks[index + 1])
            candidates = []
            for neighbor in neighbors:
                record = records.get(id(neighbor))
                key = caption_key(record[0]) if record else None
                if key and key[0] == ("表" if table else "图"):
                    candidates.append(record)
            if len(candidates) != 1:
                continue
            if table:
                for paragraph in elements(node, "p"):
                    record = records.get(id(paragraph))
                    if record:
                        tables[id(record)] = candidates[0]
            else:
                for target in pictures[id(node)]:
                    if target not in digests:
                        try:
                            digests[target] = sha256(package.zip.read(target)).digest()
                        except Exception:
                            warnings.append("原手册中有图片无法读取，已保留文字匹配。")
                            digests[target] = None
                    if digests[target]:
                        figures[digests[target]].append(candidates[0])
    return tables, figures


def reference_matches(value, reference):
    """Keep all substantial matches; resolve each image independently."""
    lines = [line.strip() for line in value.splitlines() if line.strip()]
    needles = [needle for line in lines if not PAGE.fullmatch(line) and not caption_key(line)
               if len(needle := normalized(line)) >= 8]
    if not needles:
        return [], False
    matches = []
    for record in reference:
        candidate = normalized(record[0])
        if len(candidate) >= 8 and any(n in candidate or candidate in n for n in needles):
            matches.append(record)
    if matches:
        # Prefer the body match when the same section has both kinds of evidence.
        matches = [record for record in matches if record[2] is None or not any(
            other[1] == record[1] and other[2] is None for other in matches)]
        return matches, False
    scored = []
    for record in reference:
        candidate = normalized(record[0])
        scores = [SequenceMatcher(None, needle, candidate, autojunk=False).ratio()
                  for needle in needles if min(len(needle), len(candidate)) >= 12
                  and min(len(needle), len(candidate)) / max(len(needle), len(candidate)) >= 0.6]
        if scores:
            scored.append((max(scores), record))
    scored.sort(key=lambda item: item[0], reverse=True)
    if scored and scored[0][0] >= 0.88:
        return [record for score, record in scored if score >= max(0.88, scored[0][0] - 0.03)], True
    return [], False


def reference_title_matches(value, reference):
    """Prioritize screenshot headings and figure/table captions over body text."""
    keys = defaultdict(set)
    lines = value.splitlines()
    for index, line in enumerate(lines):
        parts = caption_parts(line)
        if parts:
            keys[parts[0]].add(parts[1])
            if not parts[1] and index + 1 < len(lines):
                keys[parts[0]].add(normalized(lines[index + 1]))
    by_number = defaultdict(list)
    if keys:
        for record in reference:
            parts = caption_parts(record[0])
            if parts and parts[0] in keys:
                by_number[parts[0]].append((record, parts[1]))
    captions = []
    uncertain = False
    for key, candidates in by_number.items():
        exact = [record for record, title in candidates if title and title in keys[key]]
        if not exact and "" not in keys[key]:
            uncertain = True
        captions.extend(exact or [record for record, _ in candidates])
    if captions:
        return captions, uncertain
    lines = [normalized(line) for line in value.splitlines()
             if not PAGE.fullmatch(line.strip()) and not caption_key(line) and line.strip()]
    titled = [record for record in reference if record[2] is not None and record[2] < 9
              and not caption_key(record[0])]
    exact = []
    for record in titled:
        candidate = normalized(record[0])
        if candidate and any(line == candidate or (
                len(line) >= 6 and line in candidate)
                for line in lines if line):
            exact.append(record)
    if exact:
        return [record for record in exact if not any(
            other[1].startswith(record[1] + " / ") for other in exact)], False
    scored = []
    for record in titled:
        paragraph, title, _ = record
        anchors = [normalized(paragraph), normalized(title)]
        for line in lines:
            for anchor in anchors:
                if len(anchor) < 6 or min(len(line), len(anchor)) / max(len(line), len(anchor)) < 0.55:
                    continue
                score = SequenceMatcher(None, line, anchor, autojunk=False).ratio()
                if score >= 0.78:
                    scored.append((score, record))
    if not scored:
        return [], False
    best = max(score for score, _ in scored)
    matches = unique_records(record for score, record in scored
                             if score >= max(0.78, best - 0.025))
    return matches, True


def anchor_title(paragraph, title):
    caption = paragraph.strip() if caption_key(paragraph) else ""
    if title or caption:
        return " · ".join(part for part in (title, caption) if part)
    return f'原文：“{excerpt(paragraph).rstrip("…")}”'


def match_reference(value, reference):
    matches, approximate = reference_matches(value, reference)
    if not matches:
        return "", ""
    lines = [anchor_title(paragraph, title) + ("（待核对）" if approximate else "")
             for paragraph, title, _ in matches]
    return "\n".join(dict.fromkeys(lines)), matches[0][0] if len(matches) == 1 else ""


def table_matches(value, reference, table_notes):
    """Combine short cell values within one table, never across tables."""
    lines = [normalized(line) for line in value.splitlines()
             if not PAGE.fullmatch(line.strip()) and not caption_key(line)]
    groups = defaultdict(list)
    for record in reference:
        caption = table_notes.get(id(record))
        if not caption:
            continue
        cell = normalized(record[0])
        if len(cell) < 2 or cell.isdigit():
            continue
        if any(cell in line or (len(line) >= 8 and line in cell) for line in lines):
            groups[id(caption)].append((cell, record))
    qualified = []
    for group in groups.values():
        cells = sorted({cell for cell, _ in group}, key=lambda cell: (-len(cell), cell))
        # Short terms embedded in a prose sentence are not sufficient. They
        # must occur separately or together as an OCR row of table values.
        evidence = set()
        for line in lines:
            if not line:
                continue
            covered = set()
            remaining = line
            for cell in cells:
                if len(cell) >= 8 and (cell in line or (len(line) >= 8 and line in cell)):
                    evidence.add(cell)
                if cell in remaining:
                    covered.add(cell)
                    remaining = remaining.replace(cell, " ")
            if not remaining.strip():
                evidence.update(covered)
        if sum(map(len, evidence)) >= 8:
            qualified.append((evidence, group))
    # A second table matching only the shared headers is weaker evidence.
    return [record for evidence, group in qualified
            if not any(evidence < other for other, _ in qualified)
            for cell, record in group if cell in evidence]


def match_screenshot(value, reference, table_notes):
    # Some OCR engines put the label and the number in separate text boxes.
    value = re.sub(r"(?im)^(图|表|figure|fig\.?|table)[ \t]*\r?\n(?=\s*\d)", r"\1 ", value)
    titles, title_approximate = reference_title_matches(value, reference)
    cells = table_matches(value, reference, table_notes) if table_notes else []
    if any(caption_key(record[0]) for record in titles):
        # Use the matched row's page for a table spanning multiple pages.
        matches = []
        for title in titles:
            matches.extend([cell for cell in cells if table_notes[id(cell)] is title] or [title])
        return matches, title_approximate, True
    if cells:
        scoped = [cell for cell in cells if any(cell[1] == title[1] for title in titles)]
        return scoped or cells, False, True
    body, body_approximate = reference_matches(value, reference)
    if not titles:
        return body, body_approximate, False
    if not body_approximate:
        scoped = [record for record in body if record[2] is None and
                  any(record[1] == title[1] for title in titles)]
        if scoped:
            return scoped, False, not title_approximate
    if body and not body_approximate and (title_approximate or any(id(record) in table_notes for record in body)):
        return body, False, not title_approximate
    return titles, title_approximate, not title_approximate


def _numbered_paragraphs(package, document):
    """Identify top-level automatic decimal lists, including list styles."""
    styles = {}
    if "word/styles.xml" in package.names:
        styles = {attr(s, "styleId"): s for s in elements(package.xml("word/styles.xml"), "style")}
    numbering = package.xml("word/numbering.xml") if "word/numbering.xml" in package.names else None
    abstract = {attr(n, "abstractNumId"): n for n in elements(numbering, "abstractNum")} if numbering is not None else {}
    nums = {attr(n, "numId"): n for n in elements(numbering, "num")} if numbering is not None else {}

    def properties(paragraph):
        direct = elements(paragraph, "numPr")
        if direct:
            return direct[0]
        style = elements(paragraph, "pStyle")
        sid = attr(style[0], "val") if style else ""
        seen = set()
        while sid in styles and sid not in seen:
            seen.add(sid)
            direct = elements(styles[sid], "numPr")
            if direct:
                return direct[0]
            based = elements(styles[sid], "basedOn")
            sid = attr(based[0], "val") if based else ""
        return None

    result = set()
    for p in elements(document, "p"):
        props = properties(p)
        if props is None:
            continue
        ids, levels = elements(props, "numId"), elements(props, "ilvl")
        if not ids or (levels and attr(levels[0], "val") != "0"):
            continue
        num = nums.get(attr(ids[0], "val"))
        if num is None:
            continue
        aids = elements(num, "abstractNumId")
        definition = abstract.get(attr(aids[0], "val")) if aids else None
        if definition is None:
            continue
        level = next((n for n in elements(definition, "lvl") if attr(n, "ilvl") == "0"), None)
        formats = elements(level, "numFmt") if level is not None else []
        if formats and attr(formats[0], "val") != "bullet":
            result.add(id(p))
    return result


def read_developer_word(path, warnings, reviewer="", reference=None, ocr=True, ocr_backend="windows", ai=False,
                        *, reference_pages=False):
    comments = []
    reference_records = []
    reference_captions = {}
    reference_figures = {}
    page_labels = None
    if reference:
        try:
            with Package(reference, warnings) as original:
                document = original.xml("word/document.xml")
                records = {}
                for paragraph, value, title, level in paragraph_records(
                        original, document, warnings, skip_toc=True):
                    if value:
                        record = (value, title, level)
                        reference_records.append(record)
                        records[id(paragraph)] = record
                reference_captions, reference_figures = reference_objects(original, document, records, warnings)
        except Exception as exc:
            warnings.append(f"原始文档无法读取：{type(exc).__name__}：{exc}；继续保留意见和截图。")
    with Package(path, warnings) as package:
        document = package.xml("word/document.xml")
        auto = _numbered_paragraphs(package, document)
        relationships = package.rels("word/document.xml")
        current = None
        before = []
        image_number = 0
        for paragraph in elements(document, "p"):
            value = text(paragraph)
            marker = NUMBER.match(unicodedata.normalize("NFKC", value))
            # Nested automatic lists stay inside the current review item.
            if marker or id(paragraph) in auto:
                current = Comment("developer#" + str(len(comments) + 1), reviewer, "")
                comments.append(current)
            if current is None:
                if value:
                    before.append(value)
            elif value:
                current.text += ("\n" if current.text else "") + value
            for node in paragraph.iter():
                if local(node.tag) not in {"blip", "imagedata"}:
                    continue
                rid = attr(node, "embed") or attr(node, "id")
                relation = relationships.get(rid)
                if not relation or relation[0] != "image":
                    warnings.append("发现外部或无法解析的图片引用，未联网读取；请对照源评审文档核对。")
                    continue
                if current is None:
                    # An image before any numbered item must not be silently
                    # assigned to item 1. Export a clearly flagged separate row.
                    current = Comment("developer#preface", reviewer, "未编号内容（需核对）\n" + "\n".join(before))
                    before = []
                    comments.append(current)
                try:
                    target = relation[1]
                    image_number += 1
                    extension = Path(target).suffix.lower()
                    if extension not in IMAGE_EXTENSIONS:
                        extension = ".bin"
                        warnings.append(f"图片部件 {target} 格式不支持预览，按原始字节保存为 .bin 附件。")
                    image = Screenshot(f"截图_{image_number:03d}" + extension, package.zip.read(target))
                    current.screenshots.append(image)
                except Exception as exc:
                    warnings.append(f"图片无法读取 {relation[1]}：{type(exc).__name__}：{exc}；意见文字仍保留。")
        if before:
            warnings.append("首条编号前的说明（未计为意见）：\n" + "\n".join(before))
        if not comments:
            raise ValueError("未找到编号意见。请使用 1、/1./1）或 Word 顶层自动编号，每条意见从新段落开始。")
    images = [image for comment in comments for image in comment.screenshots]
    if ocr:
        from .ocr import recognize_images, recognize_images_rapid
        try:
            (recognize_images_rapid if ocr_backend == "rapidocr" else recognize_images)(images, warnings)
        except Exception as exc:
            warnings.append(f"截图识别失败：{type(exc).__name__}：{exc}；意见和原图仍保留。")
    ai_settings = {}
    if ai:
        from .model_settings import load_settings
        ai_settings = load_settings(include_key=True)
        if not ai_settings.get("key"):
            warnings.append("AI 辅助定位不可用：无法读取模型配置或密钥，已保留本地定位结果。")
        elif not reference_records:
            warnings.append("AI 辅助定位需要可读取的原手册；已保留意见和截图。")
    for comment in comments:
        matched_contexts = []
        locations = {}
        for image in comment.screenshots:
            figures = reference_figures.get(sha256(image.data).digest()) if reference_figures else None
            if figures:
                matches, approximate, matched_title = unique_records(figures), False, True
            else:
                matches, approximate, matched_title = match_screenshot(
                    image.ocr_text, reference_records, reference_captions)
            if ai_settings.get("key") and reference_records and not matched_title:
                from .model_api import select_candidates, recognize_image
                from .progress import stage
                stage(75, "AI 辅助定位截图")
                try:
                    query = image.ocr_text
                    if not query and ai_settings.get("vision", True):
                        query = recognize_image(ai_settings, image)
                        image.ocr_text = query
                        matches, approximate, matched_title = match_screenshot(
                            query, reference_records, reference_captions)
                    selected = select_candidates(ai_settings, image, query or comment.text, reference_records)
                    if selected and not matched_title:
                        # Reused identical text can appear in other sections. Never
                        # silently discard those locations even if the model picks one.
                        selected_texts = {normalized(record[0]) for record in selected}
                        matches = [record for record in reference_records if normalized(record[0]) in selected_texts]
                        approximate = True
                    elif not matched_title and selected == []:
                        warnings.append("AI 未确认截图位置，保留本地匹配结果，请核对。")
                    elif not matched_title:
                        warnings.append("AI 定位没有足够的原文候选，保留本地匹配结果，请核对。")
                except Exception as exc:
                    reason = str(exc) if isinstance(exc, RuntimeError) else "模型服务调用失败"
                    warnings.append("AI 辅助定位失败：" + reason + "；已保留本地定位结果。")
            if reference_pages and matches and page_labels is None:
                from .word_layout import reference_page_labels
                page_labels = reference_page_labels(reference, reference_records, warnings)
            image_locations = defaultdict(list)
            for record in matches:
                paragraph, title, _ = record
                caption = reference_captions.get(id(record))
                location = anchor_title(caption[0] if caption else paragraph, title)
                image_locations[location].append(page_labels.get(id(record)) if page_labels is not None else "")
                matched_contexts.append(paragraph)
            for location, pages in image_locations.items():
                # One screenshot can match several paragraphs of the same
                # section. Only mark it missing if none supplied a page.
                for page in [p for p in pages if p is not None] or ["（页码未获取）"]:
                    line = location + page
                    locations[line] = locations.get(line, True) and approximate
            if not matches:
                hint = explicit_location(image.ocr_text)
                if hint:
                    for line in hint.splitlines():
                        locations[line] = False
                else:
                    locations["位置未确定（见截图）"] = False
        ocr_text = "\n".join(image.ocr_text for image in comment.screenshots if image.ocr_text)
        comment.location = "\n".join(location + ("（待核对）" if approximate else "")
                                     for location, approximate in locations.items())
        if not comment.location:
            comment.location = "位置未确定"
        matched_context = "\n".join(dict.fromkeys(matched_contexts))
        sections = []
        if matched_context:
            sections.append("匹配到的原文：\n" + matched_context)
        if ocr_text:
            sections.append("截图文字识别（请核对原图）：\n" + ocr_text)
        comment.context = "\n\n".join(sections)
    warnings.append("开发评审按顶层编号归组，文字和截图均保留；未自动区分正文中的回复，请核对分条及位置。")
    if not reviewer:
        warnings.append("开发评审未指定评审人，姓名留空；不使用文档作者或最后修改人推断评审人。")
    return comments
