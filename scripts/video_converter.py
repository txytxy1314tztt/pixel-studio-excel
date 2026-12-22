"""Convert GIF or video files to Pixel Studio frame CSV data."""

from __future__ import annotations

import sys
from pathlib import Path
from tkinter import Tk, filedialog, messagebox

import cv2
from PIL import Image, ImageSequence

from conversion_status import clear_conversion_status, mark_conversion_success
from media_utils import export_frames
from project_paths import ASSETS_DIR
from settings import load_settings

MAX_EXPORTED_PIXELS = 3_000_000


def choose_file() -> str:
    root = Tk(); root.withdraw()
    try:
        return filedialog.askopenfilename(
            title="Pixel Studio - Select video or GIF",
            initialdir=ASSETS_DIR,
            filetypes=[("Video and GIF", "*.mp4 *.avi *.mov *.mkv *.gif"), ("All files", "*.*")],
        )
    finally:
        root.destroy()


def gif_frames(path: Path, target_fps: int, max_duration: float):
    with Image.open(path) as image:
        duration_ms = image.info.get("duration", 100)
        source_fps = 1000.0 / max(duration_ms, 1)
        step = max(source_fps / target_fps, 1.0)
        limit = int(max_duration * target_fps)
        selected = []
        next_index = 0.0
        for index, frame in enumerate(ImageSequence.Iterator(image)):
            if index + 1e-9 >= next_index:
                selected.append(frame.convert("RGB").copy())
                next_index += step
                if len(selected) >= limit:
                    break
    return selected, source_fps


def video_frames(path: Path, target_fps: int, max_duration: float):
    capture = cv2.VideoCapture(str(path))
    if not capture.isOpened():
        raise ValueError("The selected video could not be opened.")
    source_fps = capture.get(cv2.CAP_PROP_FPS) or target_fps
    interval = max(source_fps / target_fps, 1.0)
    limit = int(max_duration * target_fps)
    selected, index, next_index = [], 0, 0.0
    try:
        while len(selected) < limit:
            ok, bgr = capture.read()
            if not ok:
                break
            if index + 1e-9 >= next_index:
                rgb = cv2.cvtColor(bgr, cv2.COLOR_BGR2RGB)
                selected.append(Image.fromarray(rgb))
                next_index += interval
            index += 1
    finally:
        capture.release()
    return selected, source_fps


def convert(path_text: str) -> int:
    settings = load_settings()
    source = Path(path_text)
    maximum = min(int(settings.max_duration * settings.fps), MAX_EXPORTED_PIXELS // (settings.width * settings.height))
    if maximum < 1:
        raise ValueError("The selected resolution exceeds the conversion safety limit.")
    duration = maximum / settings.fps
    if source.suffix.lower() == ".gif":
        frames, source_fps = gif_frames(source, settings.fps, duration)
    else:
        frames, source_fps = video_frames(source, settings.fps, duration)
    count = export_frames(frames, settings, source, "VIDEO", source_fps)
    print(f"Exported {count} frames at {settings.width}x{settings.height}.")
    mark_conversion_success()
    return 0


def main() -> int:
    clear_conversion_status()
    path = sys.argv[1] if len(sys.argv) > 1 else choose_file()
    if not path:
        return 2
    try:
        return convert(path)
    except Exception as exc:
        try:
            root = Tk(); root.withdraw(); messagebox.showerror("Pixel Studio", str(exc)); root.destroy()
        except Exception:
            pass
        print(f"Conversion failed: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
