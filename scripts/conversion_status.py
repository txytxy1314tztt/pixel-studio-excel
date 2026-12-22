"""Conversion completion marker used by the Excel launcher."""

from project_paths import OUTPUT_DIR

MARKER_PATH = OUTPUT_DIR / "conversion_success.flag"


def clear_conversion_status() -> None:
    MARKER_PATH.unlink(missing_ok=True)


def mark_conversion_success() -> None:
    MARKER_PATH.write_text("SUCCESS", encoding="utf-8")
