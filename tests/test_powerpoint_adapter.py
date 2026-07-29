from __future__ import annotations

from pathlib import Path

from ppt_design_mcp.adapters.base import (
    ImageFillRequest,
    ImagePathError,
    InvalidShapeTextLimitError,
    InvalidSlideExportSizeError,
    SlideExportRequest,
    PresentationFileNotFoundError,
    PresentationNotOpenError,
    PowerPointNotStartedError,
    ShapeNameError,
    ShapeInfo,
    ShapeNotFoundError,
    ShapeTextCapacityError,
    ShapeTextRequest,
)
from ppt_design_mcp.adapters.powerpoint_com import PowerPointComAdapter


def test_open_reports_missing_file_when_path_does_not_exist(tmp_path: Path) -> None:
    # Given
    adapter = PowerPointComAdapter()
    missing_path = tmp_path / "missing-template.pptx"

    # When
    try:
        adapter.open(missing_path)
    except PresentationFileNotFoundError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == (
        f"PowerPoint presentation file does not exist: {missing_path.resolve()}"
    )


def test_open_reports_powerpoint_not_started_when_file_exists(
    tmp_path: Path,
) -> None:
    # Given
    adapter = PowerPointComAdapter()
    template_path = tmp_path / "template.pptx"
    template_path.touch()

    # When
    try:
        adapter.open(template_path)
    except PowerPointNotStartedError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "PowerPoint has not been started. Call start() first."


def test_list_slides_reports_presentation_not_open() -> None:
    # Given
    adapter = PowerPointComAdapter()

    # When
    try:
        adapter.list_slides()
    except PresentationNotOpenError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "No PowerPoint presentation is open for list_slides."


def test_save_as_reports_presentation_not_open(tmp_path: Path) -> None:
    # Given
    adapter = PowerPointComAdapter()
    output_path = tmp_path / "out.pptx"

    # When
    try:
        adapter.save_as(output_path)
    except PresentationNotOpenError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "No PowerPoint presentation is open for save_as."


def test_shape_info_contains_required_fields() -> None:
    # Given
    shape = ShapeInfo(
        name="Title 1",
        type=14,
        left=10.0,
        top=20.0,
        width=300.0,
        height=40.0,
        text="PPT Design MCP Smoke Test",
    )

    # When
    fields = (
        shape.name,
        shape.type,
        shape.left,
        shape.top,
        shape.width,
        shape.height,
        shape.text,
    )

    # Then
    assert fields == (
        "Title 1",
        14,
        10.0,
        20.0,
        300.0,
        40.0,
        "PPT Design MCP Smoke Test",
    )


def test_shape_text_request_rejects_text_over_capacity() -> None:
    # Given
    text = "Too long"

    # When
    try:
        ShapeTextRequest(
            slide_index=1,
            shape_name="Title 1",
            text=text,
            max_chars=3,
        )
    except ShapeTextCapacityError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "Text for shape 'Title 1' is 8 characters; max is 3."


def test_shape_text_request_rejects_empty_shape_name() -> None:
    # Given
    shape_name = " "

    # When
    try:
        ShapeTextRequest(
            slide_index=1,
            shape_name=shape_name,
            text="Valid",
            max_chars=10,
        )
    except ShapeNameError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "PowerPoint shape name must not be empty."


def test_shape_text_request_rejects_negative_limit() -> None:
    # Given
    max_chars = -1

    # When
    try:
        ShapeTextRequest(
            slide_index=1,
            shape_name="Title 1",
            text="Valid",
            max_chars=max_chars,
        )
    except InvalidShapeTextLimitError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "Shape text max_chars must be zero or greater."


def test_shape_not_found_error_lists_available_shape_names() -> None:
    # Given
    error = ShapeNotFoundError(
        shape_name="Missing",
        available_shape_names=("Title 1", "Subtitle 2"),
    )

    # When
    message = str(error)

    # Then
    assert message == (
        "PowerPoint shape named 'Missing' was not found. "
        "Available shapes: Title 1, Subtitle 2."
    )


def test_image_fill_request_rejects_missing_image(tmp_path: Path) -> None:
    # Given
    image_path = tmp_path / "missing.png"

    # When
    try:
        ImageFillRequest(
            slide_index=1,
            shape_name="Picture 1",
            image_path=image_path,
        )
    except ImagePathError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == f"Image file does not exist: {image_path.resolve()}"


def test_image_fill_request_rejects_unsupported_extension(tmp_path: Path) -> None:
    # Given
    image_path = tmp_path / "image.txt"
    image_path.write_text("not an image", encoding="utf-8")

    # When
    try:
        ImageFillRequest(
            slide_index=1,
            shape_name="Picture 1",
            image_path=image_path,
        )
    except ImagePathError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == (
        f"Unsupported image extension for {image_path.resolve()}: .txt. "
        "Supported extensions: .bmp, .gif, .jpeg, .jpg, .png."
    )


def test_image_fill_request_keeps_absolute_image_path(tmp_path: Path) -> None:
    # Given
    image_path = tmp_path / "image.png"
    image_path.write_bytes(b"png")

    # When
    request = ImageFillRequest(
        slide_index=1,
        shape_name="Picture 1",
        image_path=image_path,
    )

    # Then
    assert request.image_path == image_path.resolve()


def test_slide_export_request_rejects_non_png_output(tmp_path: Path) -> None:
    # Given
    output_path = tmp_path / "preview.jpg"

    # When
    try:
        SlideExportRequest(slide_index=1, output_path=output_path)
    except ImagePathError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == f"Slide preview output path must use a .png suffix: {output_path.resolve()}"


def test_slide_export_request_rejects_zero_width(tmp_path: Path) -> None:
    # Given
    output_path = tmp_path / "preview.png"

    # When
    try:
        SlideExportRequest(slide_index=1, output_path=output_path, width_px=0)
    except InvalidSlideExportSizeError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "Slide export width and height must be positive pixels."


def test_slide_export_request_defaults_to_1920_by_1080(tmp_path: Path) -> None:
    # Given
    output_path = tmp_path / "preview.png"

    # When
    request = SlideExportRequest(slide_index=1, output_path=output_path)

    # Then
    assert request.output_path == output_path.resolve()
    assert request.width_px == 1920
    assert request.height_px == 1080
