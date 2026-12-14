"""Local layout hints for RapidOCR. Keep the original screenshot untouched."""
import re
from statistics import median

import cv2
import numpy as np


ENTRY = re.compile(r"^[^\w]*((?:第)?\d{1,3}(?:[.．]\d+)*章?\s*[^\W\d_].{0,45})$")


def _navigation(boxes, blue, height):
    """Require a column of outline entries and separate content alongside it."""
    width = blue.shape[1]
    entries = []
    for i, (x, y, w, h, text) in enumerate(boxes):
        match = ENTRY.fullmatch(text.strip())
        if match and x < width * .27 and x + w < width * .46:
            entries.append((i, match[1]))
    if len(entries) < 4 or sum(bool(re.search(r"\d[.．]\d", s)) for _, s in entries) < 2:
        return set(), ""
    edge = max(boxes[i][0] + boxes[i][2] for i, _ in entries)
    top = min(boxes[i][1] for i, _ in entries)
    bottom = max(boxes[i][1] + boxes[i][3] for i, _ in entries)
    right = [x for x, y, w, h, s in boxes if x > edge + height and top-h <= y <= bottom
             and len(s) >= 4]
    if len(right) < 2:
        return set(), ""
    selected = []
    for i, title in entries:
        x, y, w, h, _ = boxes[i]
        # Sample the background beyond the glyphs too, to exclude blue text.
        band = blue[y+h//4:y+3*h//4, x:x+w+h]
        if band.size and np.mean(band > 12) > .45:
            selected.append(title)
    sidebar = {i for i, (x, y, w, h, _) in enumerate(boxes)
               if x+w <= edge + height and top-height <= y <= bottom+height}
    return sidebar, selected[0] if len(selected) == 1 else ""


def _arrow_tip(contour):
    """A thin shaft and a wider head occupy opposite ends of an arrow."""
    points = contour.reshape(-1, 2).astype(float)
    if len(points) < 5:
        return None
    axis = np.linalg.eigh(np.cov(points.T))[1][:, -1]
    along = points @ axis
    across = points @ np.array([-axis[1], axis[0]])
    length = np.ptp(along)
    if length < 1.45 * np.ptp(across):
        return None
    ends = [along < along.min() + .45*length, along > along.max() - .45*length]
    spans = [np.ptp(across[side]) for side in ends]
    if max(spans) < 1.6 * max(1, min(spans)):
        return None
    return points[along.argmax() if spans[1] > spans[0] else along.argmin()]


def _marked(boxes, red, height):
    frames, pointers = set(), set()
    contours, _ = cv2.findContours(red, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        if max(w, h) < .85 * height:
            continue
        # A gap in one side (compression, glare) makes contourArea nearly
        # zero. Check the hull and perimeter to include open rectangles.
        if (w > 2*height and h > height and cv2.arcLength(contour, True) > 1.7*(w+h)
                and cv2.contourArea(cv2.convexHull(contour)) > .78*w*h):
            # A filled red block is not an outline.
            if red[y:y+h, x:x+w].mean() < .35:
                frames.update(i for i, (a, b, c, d, _) in enumerate(boxes)
                              if x <= a+c/2 <= x+w and y <= b+d/2 <= y+h)
            continue
        if w >= 5*h and h < .4*height:
            pointers.update(i for i, (a, b, c, d, _) in enumerate(boxes)
                            if a <= x+w/2 <= a+c and -.25*d <= y-b-d <= .6*d)
            continue
        tip = _arrow_tip(contour)
        if tip is None:
            continue
        tx, ty = tip
        distances = [(max(a-tx, tx-a-c, 0)**2 + max(b-ty, ty-b-d, 0)**2, i)
                     for i, (a, b, c, d, _) in enumerate(boxes)]
        distance, i = min(distances, default=(float("inf"), None))
        if distance < (1.3*height)**2:
            pointers.add(i)
    return frames or pointers


def review_regions(data, result):
    if not result:
        return [], "", []
    pixels = cv2.imdecode(np.frombuffer(data, np.uint8), cv2.IMREAD_COLOR)
    if pixels is None:
        return result, "", []
    boxes = [(*cv2.boundingRect(np.asarray(points, dtype=np.float32)), text)
             for points, text, *_ in result]
    height = median(b[3] for b in boxes)
    b, g, r = cv2.split(pixels)
    sidebar, selected = _navigation(boxes, cv2.subtract(b, r), height)
    red = ((r > 110) & (cv2.subtract(r, g) > 42) & (cv2.subtract(r, b) > 35)).astype(np.uint8)
    keep = []
    for i, (x, y, w, h, _) in enumerate(boxes):
        if i in sidebar:
            continue
        region = red[y:y+h, x:x+w]
        if region.size and region.mean() > .16:
            continue
        keep.append(i)
    marked = _marked([boxes[i] for i in keep], red, height)
    return [result[i] for i in keep], selected, [result[i] for j, i in enumerate(keep) if j in marked]
