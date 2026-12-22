"""Common image processing and CSV export helpers."""

from __future__ import annotations

import csv
from collections.abc import Iterable
from pathlib import Path

from PIL import Image, ImageOps

from project_paths import OUTPUT_DIR
from settings import Settings

METADATA_PATH = OUTPUT_DIR / "metadata.csv"
FRAMES_PATH = OUTPUT_DIR / "frames.csv"


def prepare_image(image: Image.Image, settings: Settings) -> Image.Image:
    rgb = image.convert("RGB")
    fitted = ImageOps.pad(
        rgb,
        (settings.width, settings.height),
        method=Image.Resampling.LANCZOS,
        color=(0, 0, 0),
        centering=(0.5, 0.5),
    )
    if settings.color_mode == "GRAYSCALE":
        return fitted.convert("L").convert("RGB")
    if settings.color_mode == "MONOCHROME":
        return fitted.convert("L").point(lambda value: 255 if value >= 128 else 0).convert("RGB")
    return fitted


def row_hex(image: Image.Image, y: int) -> str:
    return "".join(f"{r:02X}{g:02X}{b:02X}" for r, g, b in (image.getpixel((x, y)) for x in range(image.width)))


def export_frames(
    frames: Iterable[Image.Image],
    settings: Settings,
    source: Path,
    source_type: str,
    source_fps: float,
) -> int:
    temp_path = FRAMES_PATH.with_suffix(".tmp")
    frame_count = 0
    with temp_path.open("w", newline="", encoding="ascii") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(["Frame", "Row", "PixelsHex"])
        for frame_index, frame in enumerate(frames):
            prepared = prepare_image(frame, settings)
            for y in range(settings.height):
                writer.writerow([frame_index, y, row_hex(prepared, y)])
            frame_count += 1
    if frame_count == 0:
        temp_path.unlink(missing_ok=True)
        raise ValueError("No frames were produced.")
    temp_path.replace(FRAMES_PATH)

    metadata = {
        "Width": settings.width,
        "Height": settings.height,
        "FrameCount": frame_count,
        "FPS": settings.fps if frame_count > 1 else 1,
        "Speed": settings.speed,
        "ColorMode": settings.color_mode,
        "RenderMode": settings.render_mode,
        "SourceType": source_type,
        "SourceFPS": f"{source_fps:.3f}",
        "SourceName": source.name,
    }
    with METADATA_PATH.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Parameter", "Value"])
        writer.writerows(metadata.items())
    return frame_count
