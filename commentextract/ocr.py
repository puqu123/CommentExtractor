"""Optional offline Windows OCR; failure never discards review text/images."""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import re

_rapid_engine = None


def rapid_text(result):
    """Join a detached chapter number to its title on the same visual line."""
    boxes = []
    for points, value, *_ in result:
        xs, ys = zip(*points)
        boxes.append((min(xs), min(ys), max(xs), max(ys), value))
    joined = {}
    consumed = set()
    for index, (left, top, right, bottom, value) in enumerate(boxes):
        if not re.fullmatch(r"\s*(?:第\s*)?\d{1,3}(?:\.\d+)*(?:章)?\s*", value):
            continue
        candidates = []
        for j, (x, y, _, end, title) in enumerate(boxes):
            height = end - y
            if (j in consumed or height <= 0 or not 0 <= x - right <= 4 * height
                    or min(bottom, end) - max(top, y) < .6 * height
                    or bottom - top < .8 * height or not re.match(r"[^\W\d_]", title.strip())):
                continue
            candidates.append((x, j, title))
        if candidates:
            _, j, title = min(candidates)
            joined[index] = value.strip() + " " + title.strip()
            consumed.add(j)
    return "\n".join(joined.get(i, row[4]) for i, row in enumerate(boxes) if i not in consumed)


def _rapid_batch(images, warnings):
    global _rapid_engine
    if not images:
        return
    from .ocr_addon import rapidocr_status
    ready, message = rapidocr_status()
    if not ready:
        raise RuntimeError(message)
    from .progress import stage
    from rapidocr_onnxruntime import RapidOCR
    from onnxruntime import disable_telemetry_events
    # This pinned package includes local ONNX weights; no network model loader.
    if _rapid_engine is None:
        stage(35, "加载离线增强 OCR 模型")
        disable_telemetry_events()
        _rapid_engine = RapidOCR()
    for index, image in enumerate(images, 1):
        stage(40 + int(45 * (index - 1) / len(images)), f"增强 OCR 识别截图 {index}/{len(images)}")
        try:
            result, _ = _rapid_engine(image.data)
            result = result or []
            try:
                from .review_marks import review_regions
                body, selected, focus = review_regions(image.data, result)
                image.navigation_title = selected
                image.focus_text = rapid_text(focus)
                image.ocr_text = rapid_text(body)
            except Exception:
                image.ocr_text = rapid_text(result)
                warnings.append("截图区域分析失败，已使用整图文字匹配。")
            if not image.ocr_text:
                warnings.append("增强 OCR 未识别出文字，原图保留。")
        except Exception as exc:
            warnings.append(f"增强 OCR 截图识别失败（{type(exc).__name__}），原图保留。")
    warnings.append("已执行 RapidOCR 离线增强识别，请对照原图核对。")


IMAGE_TIMEOUT = 45


def _rapid_worker(channel):
    with channel:
        while True:
            image = channel.recv()
            if image is None:
                return
            notes = []
            try:
                _rapid_batch([image], notes)
            except Exception as exc:
                channel.send(str(exc))
                return
            channel.send((image.ocr_text, image.navigation_title, image.focus_text, notes))


def recognize_images_rapid(images, warnings):
    from multiprocessing import get_context
    from .progress import stage
    ctx = get_context("spawn")
    worker = None
    try:
        for index, image in enumerate(images):
            stage(40 + 40 * index // len(images), f"增强 OCR 识别截图 {index+1}/{len(images)}")
            if worker is None:
                channel, child = ctx.Pipe()
                worker = ctx.Process(target=_rapid_worker, args=(child,), daemon=True)
                worker.start()
                child.close()
            try:
                channel.send(image)
                if not channel.poll(IMAGE_TIMEOUT):
                    raise TimeoutError
                result = channel.recv()
            except (EOFError, OSError) as exc:
                reason = "超时" if isinstance(exc, TimeoutError) else "进程中断"
                warnings.append(f"{image.name} 增强识别{reason}，已保留原图并跳过。")
                channel.close()
                worker.kill()
                worker.join()
                worker = None
                continue
            if isinstance(result, str):
                warnings.append("增强 OCR 无法启动，保留意见和原图：" + result)
                break
            image.ocr_text, image.navigation_title, image.focus_text, notes = result
            warnings.extend(notes)
    finally:
        if worker is not None and worker.pid is not None:
            try:
                channel.send(None)
            except OSError:
                pass
            channel.close()
            worker.join(2)
            if worker.is_alive():
                worker.kill()
                worker.join()


def recognize_images(images, warnings):
    if not images:
        return
    if sys.platform != "win32":
        warnings.append("截图 OCR 仅支持 Windows；已保留截图，请人工核对位置。")
        return
    script = Path(__file__).with_name("assets") / "windows_ocr.ps1"
    powershell = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    with tempfile.TemporaryDirectory(prefix="CommentExtractor-ocr-") as folder:
        folder = Path(folder)
        paths = []
        for index, image in enumerate(images):
            path = folder / (str(index) + Path(image.name).suffix)
            path.write_bytes(image.data)
            paths.append(str(path))
        manifest, output = folder / "input.json", folder / "result.json"
        try:
            # Supply data through environment variables, never interpolate a
            # document path into PowerShell source or change execution policy.
            environment = os.environ.copy()
            environment["COMMENTEXTRACT_OCR_MANIFEST"] = str(manifest)
            environment["COMMENTEXTRACT_OCR_OUTPUT"] = str(output)
            command = "& {\n" + script.read_text(encoding="utf-8-sig") + "\n} -Manifest $env:COMMENTEXTRACT_OCR_MANIFEST -OutputFile $env:COMMENTEXTRACT_OCR_OUTPUT"
            from .progress import stage
            stage(40, "识别截图文字")
            offset = 0
            while offset < len(images):
                output.unlink(missing_ok=True)
                manifest.write_text(json.dumps(paths[offset:]), encoding="utf-8")
                with subprocess.Popen([str(powershell), "-NoProfile", "-NonInteractive", "-Command", command],
                                      stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                      creationflags=subprocess.CREATE_NO_WINDOW, env=environment) as process:
                    try:
                        offset = _read_windows_results(process, output, images, offset, warnings)
                    finally:
                        if process.poll() is None:
                            process.kill()
        except (OSError, subprocess.SubprocessError, ValueError) as exc:
            warnings.append(f"Windows 离线 OCR 不可用（{type(exc).__name__}）；意见和截图已保留。")


def _read_windows_results(process, output, images, start, warnings):
    from .progress import stage
    index = start
    deadline = time.monotonic() + IMAGE_TIMEOUT
    while index < len(images):
        done = process.poll() is not None
        try:
            results = json.loads(output.read_text(encoding="utf-8-sig"))
        except (ValueError, OSError):
            results = []  # PowerShell may still be writing the snapshot.
        for result in results[index-start:]:
            image = images[index]
            image.ocr_text = result.get("text", "")
            if not image.ocr_text.strip():
                warnings.append(f"{image.name} 未识别出文字，原图已保留。")
            index += 1
            deadline = time.monotonic() + IMAGE_TIMEOUT
        if index == len(images):
            break
        if done:
            raise subprocess.CalledProcessError(process.returncode, "Windows OCR")
        if time.monotonic() >= deadline:
            warnings.append(f"{images[index].name} Windows OCR 超时，已保留原图并跳过。")
            return index + 1
        stage(40 + 40 * index // len(images), f"识别截图 {index+1}/{len(images)}")
        time.sleep(0.1)
    return index
