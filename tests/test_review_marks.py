import pytest

cv2 = pytest.importorskip("cv2")
import numpy as np

from commentextract.review_marks import review_regions
from commentextract.developer_word import match_review_image, screenshot_lines
from commentextract.models import Screenshot


def line(x, y, value, width=130):
    return [[x, y], [x+width, y], [x+width, y+18], [x, y+18]], value, .99


def regions(pixels, rows):
    body, title, focus = review_regions(cv2.imencode(".png", pixels)[1].tobytes(), rows)
    return Screenshot("sample.png", b"", "\n".join(r[1] for r in body), title,
                      "\n".join(r[1] for r in focus))


def test_blue_sidebar_is_verified_against_body():
    page = np.full((300, 900, 3), 255, np.uint8)
    page[125:155, :200] = (247, 225, 197)
    rows = [line(20, 10+30*i, t) for i, t in enumerate(
        ["5 安装说明", "6 设备管理", "6.1 新建", "6.2 删除", "6.3 设备列表"])]
    body = "查看当前设备的运行状态。"
    rows += [line(380, 60, body), line(380, 110, "上次更新时间")]
    image = regions(page, rows)
    assert image.navigation_title == "6.3 设备列表"
    assert "安装说明" not in image.ocr_text
    a, b = "第5章 安装说明", "第6章 设备管理 > 6.3 设备列表"
    records = [(a, a, 0), (body, a, None), ("设备列表", b, 1), (body, b, None)]
    assert match_review_image(image, screenshot_lines(image.ocr_text), records, {}, {})[0] == [records[-1]]
    page[:] = 255
    assert regions(page, rows).navigation_title == ""
    assert "安装说明" in regions(page, rows[:5]).ocr_text


def test_open_rectangle_selects_only_enclosed_caption():
    page = np.full((300, 650, 3), 255, np.uint8)
    cv2.rectangle(page, (40, 130), (600, 270), (0, 0, 255), 3)
    page[180:187, :60] = 255
    table, figure = "表 6-17 结果说明", "图 6-40 历史数据"
    rows = [line(220, 20, table), line(220, 155, figure)]
    records = [(table, "", None), (figure, "", None)]
    image = regions(page, rows)
    assert image.focus_text == figure
    assert match_review_image(image, screenshot_lines(image.ocr_text), records, {}, {})[0] == records[1:]
    image.focus_text = "图 6-41 未找到"
    assert match_review_image(image, screenshot_lines(image.ocr_text), records, {}, {})[0] == records


@pytest.mark.parametrize("arrow", [False, True])
def test_pointer_picks_adjacent_text(arrow):
    page = np.full((300, 650, 3), 255, np.uint8)
    if arrow:
        cv2.arrowedLine(page, (310, 90), (240, 150), (0, 0, 255), 3, tipLength=.28)
    else:
        cv2.line(page, (120, 172), (210, 172), (0, 0, 255), 2)
    target = "请先核对所有参数。"
    image = regions(page, [line(100, 60, "其他说明"), line(100, 150, target)])
    assert image.focus_text == target
