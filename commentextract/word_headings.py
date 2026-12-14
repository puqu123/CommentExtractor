"""Read displayed heading numbers without changing the text used for Word pagination."""
import re
import unicodedata

from .ooxml import attr, elements, local


def child(node, name):
    if node is not None:
        return next((n for n in node if local(n.tag) == name), None)


def val(node, name, default=""):
    item = child(node, name)
    return attr(item, "val", default) if item is not None else default


def style_chain(styles, sid):
    seen = set()
    while sid in styles and sid not in seen:
        seen.add(sid)
        yield styles[sid]
        sid = val(styles[sid], "basedOn")


class HeadingNumbers:
    """Track decimal lists, including inherited numPr and level start overrides."""

    def __init__(self, package, styles):
        self.styles = styles
        self.lists = {}
        self.counts = {}
        if "word/numbering.xml" not in package.names:
            return
        root = package.xml("word/numbering.xml")
        definitions = {attr(n, "abstractNumId"): n for n in elements(root, "abstractNum")}
        for num in elements(root, "num"):
            definition = definitions.get(val(num, "abstractNumId"))
            if definition is None:
                continue
            levels = {attr(n, "ilvl"): n for n in elements(definition, "lvl")}
            starts = {}
            for override in elements(num, "lvlOverride"):
                depth = attr(override, "ilvl")
                if child(override, "lvl") is not None:
                    levels[depth] = child(override, "lvl")
                if val(override, "startOverride").isdigit():
                    starts[depth] = int(val(override, "startOverride"))
            self.lists[attr(num, "numId")] = levels, starts

    def advance(self, props, sid):
        num_id = depth = ""
        for node in [props] + [child(s, "pPr") for s in style_chain(self.styles, sid)]:
            numbering = child(node, "numPr")
            num_id = num_id or val(numbering, "numId")
            depth = depth or val(numbering, "ilvl")
        if num_id == "0" or num_id not in self.lists:
            return "", None
        levels, starts = self.lists[num_id]
        depth = depth or next((i for i, n in levels.items() if sid and val(n, "pStyle") == sid), "0")
        if depth not in levels or depth not in "012345678" or len(depth) != 1:
            return "", None
        level = levels[depth]
        index = int(depth)
        counts = self.counts.setdefault(num_id, {})
        # Word initializes skipped parent counters even when the current
        # level has no visible number (e.g. a level-5 prerequisites heading).
        for i in range(index):
            key = str(i)
            if key in levels and i not in counts:
                start = val(levels[key], "start", "1")
                counts[i] = starts.get(key, int(start) if start.isdigit() else 1)
        for i in list(counts):
            if i > index and val(levels.get(str(i)), "lvlRestart") != "0":
                del counts[i]
        start = val(level, "start", "1")
        initial = starts.get(depth, int(start) if start.isdigit() else 1)
        counts[index] = counts.get(index, initial - 1) + 1
        if val(level, "numFmt") != "decimal":
            return "", None
        pattern = val(level, "lvlText")
        digits = [int(i) - 1 for i in re.findall(r"%([1-9])", pattern)]
        if not digits or any(i not in counts for i in digits):
            return "", None
        return ".".join(str(counts[i]) for i in digits), index


def visual_heading(paragraph, styles, sid, value):
    """Use conservative formatting hints only for short standalone lines."""
    if not value or len(value) > 55 or re.search(r"[。；，！？：,;!?\n]", value):
        return None
    runs = [r for r in elements(paragraph, "r") if elements(r, "t")]
    if not runs:
        return None
    inherited = [child(s, "rPr") for s in style_chain(styles, sid)]
    sizes = []
    for run in runs:
        props = [child(run, "rPr")] + inherited
        size = next((val(p, "sz") for p in props if val(p, "sz")), "")
        bold = next((child(p, "b") for p in props if child(p, "b") is not None), None)
        if not size.isdigit() or int(size) < 32:
            return None
        if int(size) < 40 and (bold is None or attr(bold, "val") in {"0", "false", "off"}):
            return None
        sizes.append(int(size))
    return 0 if min(sizes) >= 40 else 1


def heading_label(value, number="", level=None):
    line = unicodedata.normalize("NFKC", value).strip()
    match = re.fullmatch(r"(?:第\s*(\d+)\s*章|(\d+)[.、]?)\s*([^\W\d_].*)", line)
    if match:
        return f"第{match[1] or match[2]}章 {match[3].strip()}"
    if number and not re.match(r"^(?:第|\d)", line):
        return f"第{number}章 {value}" if level == 0 else f"{number} {value}"
    return value
