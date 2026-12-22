"""Convert an image to Pixel Studio frame CSV data."""

from __future__ import annotations

import sys
from pathlib import Path
from tkinter import Tk, filedialog, messagebox

from PIL import Image

from conversion_status import clear_conversion_status, mark_conversion_success
from media_utils import export_frames
from project_paths import ASSETS_DIR
from settings import load_settings


def choose_file() -> str:
    root = Tk()
    root.withdraw()
    try:
        return filedialog.askopenfilename(
            title="Pixel Studio - Select image",
            initialdir=ASSETS_DIR,
            filetypes=[("Images", "*.jpg *.jpeg *.png *.bmp *.webp"), ("All files", "*.*")],
        )
    finally:
        root.destroy()


def convert(path: str) -> int:
    settings = load_settings()
    source = Path(path)
    with Image.open(source) as image:
        export_frames([image.copy()], settings, source, "IMAGE", 1.0)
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
