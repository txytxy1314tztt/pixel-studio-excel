"""Read and validate Pixel Studio settings."""

from __future__ import annotations

import csv
from dataclasses import dataclass

from project_paths import OUTPUT_DIR

SETTINGS_PATH = OUTPUT_DIR / "settings.csv"
VALID_SIZES = {(32, 18), (64, 36), (128, 72), (256, 144)}
VALID_MODES = {"RGB", "GRAYSCALE", "MONOCHROME"}


@dataclass(frozen=True)
class Settings:
    width: int = 64
    height: int = 36
    fps: int = 10
    color_mode: str = "RGB"
    speed: float = 1.0
    max_duration: float = 10.0
    render_mode: str = "OPTIMIZED"


def _defaults() -> dict[str, str]:
    return {
        "Width": "64",
        "Height": "36",
        "FPS": "10",
        "ColorMode": "RGB",
        "Speed": "1",
        "MaxDuration": "10",
        "RenderMode": "OPTIMIZED",
    }


def ensure_settings_file() -> None:
    if SETTINGS_PATH.exists():
        return
    write_settings(_defaults())


def write_settings(values: dict[str, str]) -> None:
    with SETTINGS_PATH.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Parameter", "Value"])
        writer.writerows(values.items())


def load_settings() -> Settings:
    ensure_settings_file()
    values = _defaults()
    with SETTINGS_PATH.open("r", newline="", encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            key = (row.get("Parameter") or "").strip()
            if key:
                values[key] = (row.get("Value") or "").strip()

    width, height = int(values["Width"]), int(values["Height"])
    if (width, height) not in VALID_SIZES:
        raise ValueError("Resolution must be 32x18, 64x36, 128x72, or 256x144.")
    fps = int(values["FPS"])
    if not 1 <= fps <= 20:
        raise ValueError("FPS must be between 1 and 20.")
    mode = values["ColorMode"].upper()
    if mode not in VALID_MODES:
        raise ValueError("ColorMode must be RGB, GRAYSCALE, or MONOCHROME.")
    speed = float(values["Speed"])
    if not 0.5 <= speed <= 2.0:
        raise ValueError("Speed must be between 0.5 and 2.0.")
    duration = float(values["MaxDuration"])
    if not 1 <= duration <= 30:
        raise ValueError("MaxDuration must be between 1 and 30 seconds.")
    render_mode = values["RenderMode"].upper()
    if render_mode not in {"OPTIMIZED", "FULL"}:
        raise ValueError("RenderMode must be OPTIMIZED or FULL.")
    return Settings(width, height, fps, mode, speed, duration, render_mode)
