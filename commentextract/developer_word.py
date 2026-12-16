"""Explicit opt-in extraction of numbered review prose and its screenshots."""
from pathlib import Path
from collections import defaultdict
from hashlib import sha256
import re
import unicodedata
from difflib import SequenceMatcher

from .models import Comment, Screenshot, IMAGE_EXTENSIONS
from .ooxml import Package, attr, elements, local, text
from .word_locations import chapter_title, display_path, excerpt, paragraph_records

NUMBER = re.compile(r"^\s*(?:\d{1,3}[、．.](?!\d)|[（(]\d{1,3}[）)]|\d{1,3}[）)])\s*(.*)", re.S)
PAGE = re.compile(r"(?:第\s*(\d(?:[ \t]*\d){0,4})\s*页|\b(?:page|p\.)[ \t]*[:：]?[ \t]*(\d(?:[ \t]*\d){0,4})(?!\d)|(?:页码|页号)[ \t]*[:：]?[ \t]*(\d(?:[ \t]*\d){0,4})(?!\d))", re.I)
CAPTION = re.compile(
    r"^(图|表|figure|fig\.?|table)\s*(\d+(?:[-.]\d+)*)(?![\d.-])"
    r"(?=$|[\s:、a-z\u3400-\u9fff])[\s:、]*(.*)", re.I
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
    evidence = defaultdict(set)
    for index, record in enumerate(reference):
        if record[2] is not None and record[2] < 9 or caption_key(record[0]):
            continue
        candidate = normalized(record[0])
        if len(candidate) < 8:
            continue
        hits = {n for n in needles if n in candidate or candidate in n}
        if hits:
            matches.append((index, record))
            evidence[index] = hits
    if matches:
        # Prefer a contiguous passage over isolated repetitions of its lines.
        local_hits = {i: set().union(*(evidence[j] for j in range(i-3, i+4)
                                       if j in evidence and reference[j][1] == record[1]))
                      for i, record in matches}
        best = max(map(len, local_hits.values()))
        supported = set().union(*(hits for hits in local_hits.values() if len(hits) == best))
        return [r for i, r in matches if len(local_hits[i]) == best or not evidence[i] <= supported], False
    scored = []
    for record in reference:
        if record[2] is not None and record[2] < 9 or caption_key(record[0]):
            continue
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
    if keys:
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
            other[1].startswith(record[1] + " > ") for other in exact)], False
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
        return " > ".join(part for part in (display_path(title), caption) if part)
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


SECTION = re.compile(r"^(?:第\s*)?(\d{1,3}(?:\.\d+)*)(?:[章节、.]?)\s*([^\W\d_][^。；，,;]{0,60})$")
SEE_ALSO = re.compile(r"(?:详见|参见|参阅|参考(?=[“「《第图表\d])|见第|请查看|请阅读|see\s+(?:chapter|section|figure|table))", re.I)


def numbered_scope(lines, reference):
    """Require the displayed number and title to agree. Never use the number alone."""
    clues = []
    for i, line in enumerate(lines):
        if re.fullmatch(r"(?:第\s*)?\d{1,3}(?:\.\d+)*章?", line) and i + 1 < len(lines):
            line += " " + lines[i + 1]
        match = SECTION.fullmatch(line)
        if match and not PAGE.fullmatch(line):
            clues.append((match[1], normalized(match[2])))
    opening = {normalized(line) for line in lines[:3] if len(normalized(line)) >= 4}
    if not clues and not opening:
        return None
    candidates = []
    for i, (paragraph, path, level) in enumerate(reference):
        if level is None or level >= 9:
            continue
        label = path.rsplit(" > ", 1)[-1]
        match = SECTION.fullmatch(normalize_ocr_line(label))
        # OCR sometimes omits an oversized chapter numeral. A matching
        # standalone title plus the visible subsection can recover the parent.
        if match and "." not in match[1] and normalized(match[2]) in opening:
            if not clues or any(n.startswith(match[1] + ".") for n, _ in clues):
                candidates.append((0, i, match[1]))
        elif not match and level == 0 and normalized(paragraph) in opening:
            for n, _ in clues:
                if "." in n:
                    candidates.append((0, i, n.split(".")[0]))
        for number, title in clues:
            if match:
                if number != match[1] or title != normalized(match[2]):
                    continue
            elif title != normalized(paragraph) or level != number.count("."):
                continue
            candidates.append((number.count("."), i, number))
    for depth, i, number in sorted(candidates):
        heading = reference[i]
        if sum(1 for _, j, n in candidates if n == number and j != i):
            continue
        end = next((j for j in range(i+1, len(reference))
                    if reference[j][2] is not None and reference[j][2] <= heading[2]), len(reference))
        return heading, reference[i:end], number


def screenshot_lines(value):
    # Some OCR engines put the label and the number in separate text boxes.
    value = re.sub(r"(?im)^(图|表|figure|fig\.?|table)[ \t]*\r?\n(?=\s*\d)", r"\1 ", value)
    lines = [normalize_ocr_line(line) for line in value.splitlines() if line.strip()]
    for i in range(len(lines) - 1, 0, -1):
        if caption_key(lines[i-1]) and re.fullmatch(r"\([^()]{1,20}\)", lines[i]):
            lines[i-1] += lines.pop(i)
    # Ignore references even when OCR wrapped the referenced title to the next line.
    lines = [line for i, line in enumerate(lines) if not SEE_ALSO.search(line)
             and not (i and SEE_ALSO.search(lines[i-1]) and
                      (SECTION.fullmatch(line) or caption_key(line)))]
    return lines


def section_clues(lines):
    """Keep decimal section numbers even when OCR split the title into another box."""
    for i, line in enumerate(lines):
        if re.fullmatch(r"\d{1,3}(?:\.\d+)+", line) and i + 1 < len(lines):
            line += " " + lines[i + 1]
        match = SECTION.fullmatch(line)
        if (match and "." in match[1] and not re.search(r"(?:详见|参见|所示|所列)", line)
                and not re.fullmatch(r"(?:[munpμkMGT]?(?:V|A|Hz|s|W|F|Ω|m)|dB|版本|秒|毫秒)", match[2])):
            yield match[1], match[2].strip()


def section_record(number, title, reference):
    numbered, plain = [], []
    for record in reference:
        if record[2] is None or record[2] >= 9:
            continue
        label = normalize_ocr_line(record[1].rsplit(" > ", 1)[-1])
        match = SECTION.fullmatch(label)
        if match and match[1] == number:
            numbered.append((record, normalized(match[2])))
        elif not match and normalized(label) == normalized(title):
            plain.append(record)
    exact = [r for r, key in numbered if key == normalized(title)]
    if len(exact) == 1:
        return exact[0]
    if len(numbered) == 1:
        record, key = numbered[0]
        if key and (normalized(title).startswith(key) or key.startswith(normalized(title))):
            return record
    if not numbered and len(plain) == 1:
        return plain[0]


def compact_location(line):
    return re.sub(r" > (?:操作步骤|前提条件|注意事项|操作说明|相关操作|后续操作)(?=（第 |（页码未获取）|（待核对）|$)", "", line)


def match_screenshot(lines, reference, table_notes, chapters):
    value = "\n".join(lines)
    has_caption = any(caption_key(line) for line in lines)
    scope = None if has_caption else numbered_scope(lines, reference)
    if scope:
        heading, reference, number = scope
        if "." not in number:
            body, approximate = reference_matches(value, reference)
            label = heading[1].rsplit(" > ", 1)[-1]
            chapters[heading[1]] = (heading, chapter_title(label))
            return [heading], False, body or [heading]
    titles, title_approximate = reference_title_matches(value, reference)
    if has_caption and not titles:
        return [], False, []
    cells = table_matches(value, reference, table_notes) if table_notes else []
    if any(caption_key(record[0]) for record in titles):
        # Use the matched row's page for a table spanning multiple pages.
        matches = []
        for title in titles:
            matches.extend([cell for cell in cells if table_notes[id(cell)] is title] or [title])
        return matches, title_approximate, matches
    if cells:
        scoped = [cell for cell in cells if any(cell[1] == title[1] for title in titles)]
        return scoped or cells, False, scoped or cells
    body, body_approximate = reference_matches(value, reference)
    if scope:
        return [heading], False, body or [heading]
    if not titles:
        return body, body_approximate, body
    if not body_approximate:
        scoped = [record for record in body if record[2] is None and
                  any(record[1] == title[1] for title in titles)]
        if scoped:
            return scoped, False, scoped
    if body and not body_approximate and (title_approximate or any(id(record) in table_notes for record in body)):
        return body, False, body
    return titles, title_approximate, titles


def match_review_image(image, lines, reference, table_notes, chapters):
    """Use a highlighted outline item as a scope, never as evidence by itself."""
    selected = screenshot_lines(image.navigation_title)
    scope = numbered_scope(selected, reference) if selected else None
    focus = screenshot_lines(image.focus_text)
    if focus:
        # An explicit marked caption takes precedence over other visible
        # figures/tables. A marked body line still needs a manual match.
        captions = [line for line in focus if caption_key(line)]
        if captions:
            found, approx = reference_title_matches("\n".join(captions), reference)
            if found:
                if scope:
                    ids = {id(r) for r in scope[1]}
                    found = [r for r in found if id(r) in ids] or found
                return found, approx, found

    if any(caption_key(line) for line in lines):
        return match_screenshot(lines, reference, table_notes, chapters)

    if scope:
        heading, section, _ = scope
        for query in (focus, lines):
            if not query:
                continue
            body, approx = reference_matches("\n".join(query), section)
            if body and (not approx or query is focus):
                return body, approx, body
        if not lines:
            return [heading], True, [heading]

    matches, approximate, contexts = match_screenshot(lines, reference, table_notes, chapters)
    if focus:
        focused, fuzzy = reference_matches("\n".join(focus), reference)
        if focused and not fuzzy:
            ids = {id(r) for r in focused}
            relevant = [r for r in contexts if id(r) in ids]
            if relevant:
                # Preserve chapter-opening page and table/figure associations.
                return [r for r in matches if id(r) in ids] or matches, approximate, relevant
            if not matches or approximate:
                return focused, False, focused
    return matches, approximate, contexts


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
    # Accept the legacy ai argument without accessing stored settings or the network.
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
    from .progress import stage
    located = 0
    for number_in_file, comment in enumerate(comments, 1):
        stage(86 if page_labels is not None else 80 + 5 * number_in_file // len(comments),
              f"定位意见 {number_in_file}/{len(comments)}")
        matched_contexts = []
        locations = {}
        chapters = {}
        results = []
        for image in comment.screenshots:
            try:
                lines = screenshot_lines(image.ocr_text)
                clues = list(dict.fromkeys(section_clues(lines)))
                # A chapter opener covers its own list of subsections.
                opener = numbered_scope(lines, reference_records) if clues else None
                if clues and not (opener and "." not in opener[2]):
                    for number, title in clues:
                        record = section_record(number, title, reference_records)
                        label = f"{number} {title}"
                        if record:
                            leaf = record[1].rsplit(" > ", 1)[-1]
                            if SECTION.fullmatch(normalize_ocr_line(leaf)):
                                label = leaf
                            body, _ = reference_matches("\n".join(lines), [
                                r for r in reference_records if r[1] == record[1]])
                            results.append(([record], False, lines, body or [record], label))
                        else:
                            results.append(([], False, [label], [], label))
                    continue
                figures = reference_figures.get(sha256(image.data).digest()) if reference_figures else None
                if figures and not any(caption_key(line) for line in lines):
                    matches, approximate = unique_records(figures), False
                    contexts = matches
                else:
                    matches, approximate, contexts = match_review_image(
                        image, lines, reference_records, reference_captions, chapters)
                results.append((matches, approximate, lines, contexts, ""))
            except Exception as exc:
                warnings.append(f"{image.name} 定位失败（{type(exc).__name__}），已保留意见和原图。")
                results.append(([], False, [], [], ""))
        if any(item[0] for item in results):
            located += 1
        # Resolve every image first so a chapter opener can also cover a
        # preceding detail screenshot. Keep distinct figures and tables.
        for matches, approximate, lines, contexts, section in results:
            # A repeated excerpt can be disambiguated by a chapter opener in
            # the same review. Do not discard distinct text or named objects.
            if chapters and len(matches) > 1 and all(
                    r[2] is None and id(r) not in reference_captions and not caption_key(r[0])
                    for r in matches):
                inside = [r for r in matches if any(
                    r[1] == path or r[1].startswith(path + " > ") for path in chapters)]
                duplicates = {r[0] for r in inside}
                matches = [r for r in matches if r in inside or r[0] not in duplicates]
            matched_contexts.extend(r[0] for r in contexts)
            if reference_pages and matches and page_labels is None:
                from .word_layout import reference_page_labels
                try:
                    page_labels = reference_page_labels(reference, reference_records, warnings)
                except Exception as exc:
                    page_labels = {}
                    warnings.append(f"页码读取失败（{type(exc).__name__}），保留已匹配的原文。")
            image_locations = defaultdict(list)
            for record in matches:
                paragraph, title, _ = record
                caption = reference_captions.get(id(record))
                location = section or anchor_title(caption[0] if caption else paragraph, title)
                if not section and not caption and not caption_key(paragraph):
                    for path, (heading, label) in chapters.items():
                        if title == path or title.startswith(path + " > "):
                            record, location = heading, label
                            break
                image_locations[location].append(page_labels.get(id(record)) if page_labels is not None else "")
            for location, pages in image_locations.items():
                # One screenshot can match several paragraphs of the same
                # section. Only mark it missing if none supplied a page.
                for page in [p for p in pages if p is not None] or ["（页码未获取）"]:
                    line = location + page
                    locations[line] = locations.get(line, True) and approximate
            if not matches:
                hint = explicit_location("\n".join(lines))
                if hint:
                    for line in hint.splitlines():
                        locations[line] = False
                else:
                    locations["位置未确定（见截图）"] = False
        lines = [location + ("（待核对）" if approximate else "")
                 for location, approximate in locations.items()]
        if len(lines) > 1:
            lines = list(dict.fromkeys(compact_location(line) for line in lines))
        if len(lines) > 1:
            lines = [f"{index}、{line}" for index, line in enumerate(lines, 1)]
        comment.location = "\n".join(lines) or "位置未确定"
        comment.context = "\n".join(dict.fromkeys(matched_contexts))
    if images:
        summary = f"共 {len(comments)} 条意见"
        if reference:
            summary += f"，匹配原手册 {located} 条，未匹配 {len(comments)-located} 条"
        if ocr:
            missing = sum(not image.ocr_text.strip() for image in images)
            summary += f"，共 {len(images)} 张截图，其中 {missing} 张未获取正文文字"
        warnings.append(summary + "。")
    warnings.append("开发评审按顶层编号归组，文字和截图均保留；未自动区分正文中的回复，请核对分条及位置。")
    if not reviewer:
        warnings.append("开发评审未指定评审人，姓名留空；不使用文档作者或最后修改人推断评审人。")
    return comments
