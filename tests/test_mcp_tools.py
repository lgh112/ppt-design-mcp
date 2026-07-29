from __future__ import annotations

from pathlib import Path

from ppt_design_mcp.adapters.base import (
    ImageFillRequest,
    ShapeInfo,
    ShapeTextRequest,
    SlideExportRequest,
    SlideInfo,
)
from ppt_design_mcp.server.mcp_server import TOOL_NAMES
from ppt_design_mcp.server.tools import PowerPointToolState


class FakePowerPointAdapter:
    def __init__(self) -> None:
        self.started = False
        self.open_path: Path | None = None
        self.saved_path: Path | None = None
        self.closed = False
        self.quit_called = False
        self.text_request: ShapeTextRequest | None = None
        self.image_request: ImageFillRequest | None = None
        self.export_request: SlideExportRequest | None = None

    def start(self) -> None:
        self.started = True

    def open(self, path: Path) -> None:
        self.open_path = path.resolve()

    def save_as(self, path: Path) -> Path:
        self.saved_path = path.resolve()
        return self.saved_path

    def close(self) -> None:
        self.closed = True

    def quit(self) -> None:
        self.quit_called = True

    def list_slides(self) -> tuple[SlideInfo, ...]:
        return (SlideInfo(index=1, name="Slide 1"),)

    def list_shapes(self, slide_index: int) -> tuple[ShapeInfo, ...]:
        return (
            ShapeInfo(
                name="Title 1",
                type=14,
                left=10.0,
                top=20.0,
                width=300.0,
                height=40.0,
                text=f"slide {slide_index}",
            ),
        )

    def duplicate_slide(self, slide_index: int) -> SlideInfo:
        return SlideInfo(index=slide_index + 1, name="Slide 2")

    def find_shape_by_name(self, slide_index: int, shape_name: str) -> ShapeInfo:
        return ShapeInfo(
            name=shape_name,
            type=14,
            left=10.0,
            top=20.0,
            width=300.0,
            height=40.0,
            text=f"slide {slide_index}",
        )

    def set_shape_text(self, request: ShapeTextRequest) -> ShapeInfo:
        self.text_request = request
        return ShapeInfo(
            name=request.shape_name,
            type=14,
            left=10.0,
            top=20.0,
            width=300.0,
            height=40.0,
            text=request.text,
        )

    def fill_shape_with_image(self, request: ImageFillRequest) -> ShapeInfo:
        self.image_request = request
        return self.find_shape_by_name(request.slide_index, request.shape_name)

    def export_slide_png(self, request: SlideExportRequest) -> Path:
        self.export_request = request
        return request.output_path


def test_open_template_as_new_when_template_exists(tmp_path: Path) -> None:
    # Given
    template_path = tmp_path / "template.pptx"
    template_path.touch()
    adapter = FakePowerPointAdapter()
    state = PowerPointToolState(adapter=adapter)

    # When
    result = state.open_template_as_new(str(template_path))

    # Then
    assert result["ok"] is True
    assert result["data"]["template_path"] == str(template_path.resolve())
    assert adapter.started is True
    assert adapter.open_path == template_path.resolve()


def test_set_named_shape_text_when_text_exceeds_capacity() -> None:
    # Given
    adapter = FakePowerPointAdapter()
    state = PowerPointToolState(adapter=adapter)

    # When
    result = state.set_named_shape_text(1, "Title 1", "too long", 3)

    # Then
    assert result["ok"] is False
    assert result["error_code"] == "ShapeTextCapacityError"
    assert adapter.text_request is None


def test_fill_named_shape_with_image_when_image_is_missing(tmp_path: Path) -> None:
    # Given
    adapter = FakePowerPointAdapter()
    state = PowerPointToolState(adapter=adapter)
    image_path = tmp_path / "missing.png"

    # When
    result = state.fill_named_shape_with_image(1, "Picture 1", str(image_path))

    # Then
    assert result["ok"] is False
    assert result["error_code"] == "ImagePathError"
    assert adapter.image_request is None


def test_export_slide_png_when_output_suffix_is_wrong(tmp_path: Path) -> None:
    # Given
    adapter = FakePowerPointAdapter()
    state = PowerPointToolState(adapter=adapter)
    output_path = tmp_path / "preview.jpg"

    # When
    result = state.export_slide_png(1, str(output_path))

    # Then
    assert result["ok"] is False
    assert result["error_code"] == "ImagePathError"
    assert adapter.export_request is None


def test_inspect_slides_returns_slides_and_shapes() -> None:
    # Given
    adapter = FakePowerPointAdapter()
    state = PowerPointToolState(adapter=adapter)

    # When
    result = state.inspect_slides()

    # Then
    assert result["ok"] is True
    assert result["data"]["slide_count"] == 1
    assert result["data"]["slides"][0]["shapes"][0]["name"] == "Title 1"


def test_save_and_close_rejects_overwriting_source_template(tmp_path: Path) -> None:
    # Given
    template_path = tmp_path / "template.pptx"
    template_path.touch()
    adapter = FakePowerPointAdapter()
    state = PowerPointToolState(adapter=adapter)
    state.open_template_as_new(str(template_path))

    # When
    result = state.save_and_close(str(template_path))

    # Then
    assert result["ok"] is False
    assert result["error_code"] == "ToolParameterError"
    assert adapter.saved_path is None


def test_save_and_close_saves_closes_and_quits(tmp_path: Path) -> None:
    # Given
    template_path = tmp_path / "template.pptx"
    output_path = tmp_path / "out.pptx"
    template_path.touch()
    adapter = FakePowerPointAdapter()
    state = PowerPointToolState(adapter=adapter)
    state.open_template_as_new(str(template_path))

    # When
    result = state.save_and_close(str(output_path))

    # Then
    assert result["ok"] is True
    assert result["data"]["output_path"] == str(output_path.resolve())
    assert adapter.saved_path == output_path.resolve()
    assert adapter.closed is True
    assert adapter.quit_called is True


def test_mcp_server_exposes_only_requested_tools() -> None:
    # Given
    expected_names = (
        "powerpoint_status",
        "open_template_as_new",
        "inspect_slides",
        "duplicate_slide",
        "set_named_shape_text",
        "fill_named_shape_with_image",
        "export_slide_png",
        "save_and_close",
    )

    # When
    tool_names = TOOL_NAMES

    # Then
    assert tool_names == expected_names
