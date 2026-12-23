#!/usr/bin/env python3
"""Build a labelled contact sheet from exported slide images.

Usage:
    python make_contact_sheet.py OUT_DIR CONTACT.png [--cols 4] [--width 520]

The script only needs Pillow; it is a review helper, not part of the deck
pipeline. Slide images exported by PowerPoint COM are named like
``幻灯片1.PNG`` or ``slide01.png``; the first number in the file name is used
as the label so the sheet stays readable without a CJK font.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

try:
    from PIL import Image, ImageDraw
except ImportError as exc:  # pragma: no cover - optional dependency
    raise SystemExit(
        "Pillow is required: python -m pip install pillow"
    ) from exc

IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".webp"}


def slide_label(path: Path, fallback: int) -> str:
    match = re.search(r"(\d+)", path.stem)
    return f"{int(match.group(1)):02d}" if match else f"{fallback:02d}"


def collect(directory: Path) -> list[Path]:
    files = [
        path
        for path in directory.iterdir()
        if path.is_file() and path.suffix.lower() in IMAGE_SUFFIXES
    ]

    def sort_key(path: Path) -> tuple[int, int, str]:
        match = re.search(r"(\d+)", path.stem)
        return (0 if match else 1, int(match.group(1)) if match else 0, path.name)

    return sorted(files, key=sort_key)


def build_sheet(
    directory: Path,
    output: Path,
    *,
    cols: int = 4,
    width: int = 520,
    padding: int = 16,
    label_h: int = 26,
    background: tuple[int, int, int] = (24, 26, 30),
    files: list[Path] | None = None,
) -> Path:
    selected = files if files is not None else collect(directory)
    if not selected:
        raise SystemExit(f"no images found in {directory}")
    thumbs: list[tuple[Image.Image, str]] = []
    for index, path in enumerate(selected, start=1):
        with Image.open(path) as image:
            image = image.convert("RGB")
            height = max(1, round(image.height * width / image.width))
            thumbs.append((image.resize((width, height)), slide_label(path, index)))
    thumb_h = max(image.height for image, _ in thumbs)
    rows = (len(thumbs) + cols - 1) // cols
    sheet_w = padding + cols * (width + padding)
    sheet_h = padding + rows * (thumb_h + label_h + padding)
    sheet = Image.new("RGB", (sheet_w, sheet_h), background)
    draw = ImageDraw.Draw(sheet)
    for index, (image, label) in enumerate(thumbs):
        row, col = divmod(index, cols)
        x = padding + col * (width + padding)
        y = padding + row * (thumb_h + label_h + padding)
        sheet.paste(image, (x, y))
        draw.rectangle(
            [x, y + thumb_h, x + width - 1, y + thumb_h + label_h - 1],
            fill=(38, 41, 48),
        )
        draw.text((x + 8, y + thumb_h + 6), label, fill=(232, 236, 242))
    output.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(output)
    return output


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, help="folder with exported slide images")
    parser.add_argument("output", type=Path, help="contact sheet PNG to write")
    parser.add_argument("--cols", type=int, default=4)
    parser.add_argument("--width", type=int, default=520)
    parser.add_argument(
        "--max-per-sheet",
        type=int,
        default=0,
        help="split the directory into numbered sheets; 0 keeps one sheet",
    )
    args = parser.parse_args(argv)
    directory = args.directory.expanduser().resolve()
    output = args.output.expanduser().resolve()
    files = collect(directory)
    if args.max_per_sheet <= 0:
        paths = [
            build_sheet(
                directory,
                output,
                cols=max(1, args.cols),
                width=max(120, args.width),
                files=files,
            )
        ]
    else:
        paths = []
        for index, start in enumerate(range(0, len(files), args.max_per_sheet), start=1):
            chunk = files[start : start + args.max_per_sheet]
            chunk_output = output.with_name(
                f"{output.stem}-{index:03d}{output.suffix}"
            )
            paths.append(
                build_sheet(
                    directory,
                    chunk_output,
                    cols=max(1, args.cols),
                    width=max(120, args.width),
                    files=chunk,
                )
            )
    for path in paths:
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
