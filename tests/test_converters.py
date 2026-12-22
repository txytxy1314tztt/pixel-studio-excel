from pathlib import Path
import csv

from PIL import Image

from image_converter import convert
from project_paths import OUTPUT_DIR


def main() -> None:
    sample = OUTPUT_DIR / "test_sample.png"
    image = Image.new("RGB", (160, 90))
    pixels = image.load()
    for y in range(image.height):
        for x in range(image.width):
            pixels[x, y] = (x * 255 // image.width, y * 255 // image.height, 180)
    image.save(sample)
    try:
        assert convert(str(sample)) == 0
        with (OUTPUT_DIR / "metadata.csv").open(encoding="utf-8") as handle:
            metadata = {row[0]: row[1] for row in list(csv.reader(handle))[1:]}
        assert metadata["Width"] == "64"
        assert metadata["Height"] == "36"
        assert metadata["FrameCount"] == "1"
        rows = (OUTPUT_DIR / "frames.csv").read_text(encoding="ascii").splitlines()
        assert len(rows) == 37
        assert len(rows[1].split(",", 2)[2]) == 64 * 6
        print("Converter smoke test passed")
    finally:
        sample.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
