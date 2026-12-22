"""Simple image inspection utility from development step 7."""

from pathlib import Path
from tkinter import Tk, filedialog

from PIL import Image

from project_paths import ASSETS_DIR


def select_image() -> str:
    root = Tk()
    root.withdraw()
    try:
        return filedialog.askopenfilename(
            title="Select an image",
            initialdir=ASSETS_DIR,
            filetypes=[("Images", "*.jpg *.jpeg *.png *.bmp *.webp"), ("All files", "*.*")],
        )
    finally:
        root.destroy()


def main() -> int:
    path = select_image()
    if not path:
        return 1
    with Image.open(path) as image:
        print(f"File: {Path(path).name}")
        print(f"Format: {image.format}")
        print(f"Size: {image.width} x {image.height}")
        print(f"Mode: {image.mode}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
