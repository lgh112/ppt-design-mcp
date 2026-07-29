#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pywin32>=306",
# ]
# ///

# --- How to run ---
# 1. From the repository root with uv:
#      uv run scripts/build_demo.py
# 2. Or with an existing Python 3.11+ environment that has pywin32:
#      py -3.12 scripts/build_demo.py
# ------------------

from __future__ import annotations

import sys
import struct
import zlib
from pathlib import Path

TEMPLATE_SLIDE_INDEX = 1
TITLE_SHAPE_NAME = "Title 1"
IMAGE_SHAPE_NAME = "Subtitle 2"
DEMO_TITLE = "Template Duplicate + Named Shape Replacement"
DEMO_TITLE_MAX_CHARS = 80
DEMO_FILENAME = "build-demo.pptx"
DEMO_IMAGE_FILENAME = "demo-fill.png"
DEMO_PREVIEW_FILENAME = "build-demo-slide-1.png"


def project_root() -> Path:
    return Path(__file__).resolve().parents[1]


def png_chunk(kind: bytes, data: bytes) -> bytes:
    payload = kind + data
    return (
        struct.pack(">I", len(data))
        + payload
        + struct.pack(">I", zlib.crc32(payload) & 0xFFFFFFFF)
    )


def demo_png_bytes() -> bytes:
    width = 160
    height = 90
    rows = []
    for y in range(height):
        row = bytearray([0])
        for x in range(width):
            row.extend((24 + x, 80 + y, 190))
        rows.append(bytes(row))
    image_data = b"".join(rows)
    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + png_chunk(b"IHDR", header)
        + png_chunk(b"IDAT", zlib.compress(image_data))
        + png_chunk(b"IEND", b"")
    )


def write_demo_image(root: Path) -> Path:
    image_path = root / "output" / "assets" / DEMO_IMAGE_FILENAME
    image_path.parent.mkdir(parents=True, exist_ok=True)
    image_path.write_bytes(demo_png_bytes())
    return image_path


def main() -> int:
    root = project_root()
    src_root = root / "src"
    src_root_text = str(src_root)
    if src_root_text not in sys.path:
        sys.path.insert(0, src_root_text)

    from ppt_design_mcp.adapters.base import (
        ImageFillRequest,
        ShapeTextRequest,
        SlideExportRequest,
    )
    from ppt_design_mcp.adapters.powerpoint_com import PowerPointComAdapter
    from ppt_design_mcp.paths import presentation_output_path

    template_path = presentation_output_path(root)
    output_path = presentation_output_path(root, DEMO_FILENAME)
    image_path = write_demo_image(root)
    preview_path = root / "output" / "previews" / DEMO_PREVIEW_FILENAME
    adapter = PowerPointComAdapter()
    opened = False

    adapter.start()
    try:
        adapter.open(template_path)
        opened = True
        updated_shape = adapter.set_shape_text(
            ShapeTextRequest(
                slide_index=TEMPLATE_SLIDE_INDEX,
                shape_name=TITLE_SHAPE_NAME,
                text=DEMO_TITLE,
                max_chars=DEMO_TITLE_MAX_CHARS,
            ),
        )
        filled_shape = adapter.fill_shape_with_image(
            ImageFillRequest(
                slide_index=TEMPLATE_SLIDE_INDEX,
                shape_name=IMAGE_SHAPE_NAME,
                image_path=image_path,
            ),
        )
        duplicated_slide = adapter.duplicate_slide(TEMPLATE_SLIDE_INDEX)
        saved_path = adapter.save_as(output_path)
        exported_path = adapter.export_slide_png(
            SlideExportRequest(
                slide_index=TEMPLATE_SLIDE_INDEX,
                output_path=preview_path,
            ),
        )
        print(
            f"Duplicated slide {duplicated_slide.index}; "
            f"updated shape {updated_shape.name!r}; "
            f"filled shape {filled_shape.name!r}; "
            f"saved={saved_path}; preview={exported_path}",
        )
    finally:
        if opened:
            try:
                adapter.close()
            finally:
                adapter.quit()
        else:
            adapter.quit()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
