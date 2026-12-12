"""Find searchable Word anchors without pretending to paginate a DOCX."""
import re

from .ooxml import attr, elements, local, text

NUMBERED_HEADING = re.compile(
    r"^\s*(\d+(?:\.\d+){0,5})[、．.]?\s*\S[^。；;]{0,119}$"
)
CHINESE_HEADING = re.compile(r"^\s*第[一二三四五六七八九十百\d]+[章节]\s*\S[^。；;]{0,119}$")


def excerpt(value, length=48):
    value = re.sub(r"\s+", " ", value).strip()
    return value[:length] + ("…" if len(value) > length else "")


def is_toc_paragraph(paragraph, style_names=None):
    """Exclude Word-generated directory entries, not ordinary cross-references."""
    styles = elements(paragraph, "pStyle")
    style = attr(styles[0], "val") if styles else ""
    names = (style, style_names.get(style, "")) if style_names else (style,)
    return any(re.fullmatch(r"(?:toc|目录)\s*[1-9]|table\s*of\s*figures|图表目录", name, re.I)
               for name in names)


def paragraph_records(package, document, warnings=None, *, skip_toc=False):
    styles = {}
    if "word/styles.xml" in package.names:
        try:
            styles = {attr(s, "styleId"): s for s in elements(package.xml("word/styles.xml"), "style")}
        except Exception as exc:
            if warnings is not None:
                warnings.append(f"样式信息无法读取：{type(exc).__name__}：{exc}；批注保留，标题定位可能缺失。")

    def style_level(style_id, seen=None):
        seen = set() if seen is None else seen
        if style_id in seen or style_id not in styles:
            return None
        seen.add(style_id)
        node = styles[style_id]
        outlines = elements(node, "outlineLvl")
        if outlines and attr(outlines[0], "val").isdigit():
            return int(attr(outlines[0], "val"))
        names = elements(node, "name")
        name = attr(names[0], "val") if names else style_id
        match = re.fullmatch(r"(?:heading|标题)\s*([1-9])", name, re.I)
        if match:
            return int(match[1]) - 1
        if name.lower() in {"title", "标题"}:
            return 0
        based = elements(node, "basedOn")
        return style_level(attr(based[0], "val"), seen) if based else None

    headings = []
    records = []
    style_names = {sid: attr(name, "val") for sid, node in styles.items() for name in elements(node, "name")}
    # Table values such as "100 ms" must not replace the enclosing chapter
    # for the rest of the manual.
    table_paragraphs = {id(p) for cell in elements(document, "tc") for p in elements(cell, "p")}
    for paragraph in elements(document, "p"):
        if skip_toc and is_toc_paragraph(paragraph, style_names):
            continue
        value = text(paragraph)
        props = next((p for p in paragraph if local(p.tag) == "pPr"), None)
        level = None
        if props is not None:
            outline = elements(props, "outlineLvl")
            style = elements(props, "pStyle")
            if outline and attr(outline[0], "val").isdigit():
                level = int(attr(outline[0], "val"))
            elif style:
                level = style_level(attr(style[0], "val"))
        numbered = NUMBERED_HEADING.fullmatch(value)
        chinese = CHINESE_HEADING.fullmatch(value)
        if level is None and id(paragraph) not in table_paragraphs and value and (numbered or chinese):
            level = numbered.group(1).count(".") if numbered else 0
        if level is not None and level < 9 and value:
            headings = [(n, title) for n, title in headings if n < level]
            headings.append((level, value))
        title = " / ".join(title for _, title in headings)
        records.append((paragraph, value, title, level))
    return records


def word_location(title, paragraph, selected="", label="正文"):
    search_value = next((line for line in (selected or paragraph).splitlines() if line.strip()), "")
    anchor = excerpt(search_value).rstrip("…")
    parts = [label]
    if title:
        parts.append(title)
    if anchor and anchor != excerpt(title):
        parts.append(f'搜索“{anchor}”')
    return " · ".join(parts) if len(parts) > 1 else label + " · 位置未确定"
