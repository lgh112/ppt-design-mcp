from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import TypeAlias

from ppt_design_mcp.adapters.base import (
    ImageFillRequest,
    ImagePathError,
    InvalidShapeTextLimitError,
    InvalidSlideExportSizeError,
    PowerPointAdapter,
    PowerPointAdapterError,
    ShapeNameError,
    ShapeNotFoundError,
    ShapeTextCapacityError,
    ShapeTextRequest,
    SlideExportRequest,
)
from ppt_design_mcp.adapters.powerpoint_com import PowerPointComAdapter
from ppt_design_mcp.paths import PowerPointPathError, ensure_presentation_output_path
from ppt_design_mcp.server.results import (
    InspectPayload,
    ToolResult,
    error_result,
    ok_result,
    shape_payload,
    slide_payload,
)


@dataclass(frozen=True, slots=True)
class ToolParameterError(Exception):
    message: str

    def __str__(self) -> str:
        return self.message


KnownToolError: TypeAlias = (
    PowerPointAdapterError
    | PowerPointPathError
    | ShapeNameError
    | InvalidShapeTextLimitError
    | ShapeTextCapacityError
    | ShapeNotFoundError
    | ImagePathError
    | InvalidSlideExportSizeError
    | ToolParameterError
)


KNOWN_TOOL_ERROR_TYPES = (
    PowerPointAdapterError,
    PowerPointPathError,
    ShapeNameError,
    InvalidShapeTextLimitError,
    ShapeTextCapacityError,
    ShapeNotFoundError,
    ImagePathError,
    InvalidSlideExportSizeError,
    ToolParameterError,
)


class PowerPointToolState:
    def __init__(self, adapter: PowerPointAdapter | None = None) -> None:
        self._adapter = adapter or PowerPointComAdapter()
        self._started = False
        self._open = False
        self._template_path: Path | None = None

    def powerpoint_status(self) -> ToolResult:
        return ok_result(
            "powerpoint_status",
            "PowerPoint adapter status.",
            {
                "started": self._started,
                "open": self._open,
                "template_path": self._path_text(self._template_path),
            },
        )

    def open_template_as_new(self, template_path: str) -> ToolResult:
        tool = "open_template_as_new"
        try:
            if self._open:
                raise ToolParameterError(
                    message="A PowerPoint template is already open. Call save_and_close first.",
                )
            path = self._validate_template_path(template_path)
            self._adapter.start()
            self._started = True
            self._adapter.open(path)
            self._open = True
            self._template_path = path
            return ok_result(tool, "Template opened as a new working deck.", {"template_path": str(path)})
        except KNOWN_TOOL_ERROR_TYPES as error:
            return error_result(tool, error)

    def inspect_slides(self) -> ToolResult:
        tool = "inspect_slides"
        try:
            slides = self._adapter.list_slides()
            slide_results = []
            for slide in slides:
                slide_result = slide_payload(slide)
                slide_result["shapes"] = [
                    shape_payload(shape)
                    for shape in self._adapter.list_shapes(slide.index)
                ]
                slide_results.append(slide_result)
            data: InspectPayload = {"slide_count": len(slide_results), "slides": slide_results}
            return ok_result(tool, "Slides inspected.", data)
        except KNOWN_TOOL_ERROR_TYPES as error:
            return error_result(tool, error)

    def duplicate_slide(self, slide_index: int) -> ToolResult:
        tool = "duplicate_slide"
        try:
            slide = self._adapter.duplicate_slide(slide_index)
            return ok_result(tool, "Slide duplicated.", slide_payload(slide))
        except KNOWN_TOOL_ERROR_TYPES as error:
            return error_result(tool, error)

    def set_named_shape_text(
        self,
        slide_index: int,
        shape_name: str,
        text: str,
        max_chars: int,
    ) -> ToolResult:
        tool = "set_named_shape_text"
        try:
            shape = self._adapter.set_shape_text(
                ShapeTextRequest(
                    slide_index=slide_index,
                    shape_name=shape_name,
                    text=text,
                    max_chars=max_chars,
                ),
            )
            return ok_result(tool, "Named shape text updated.", shape_payload(shape))
        except KNOWN_TOOL_ERROR_TYPES as error:
            return error_result(tool, error)

    def fill_named_shape_with_image(
        self,
        slide_index: int,
        shape_name: str,
        image_path: str,
    ) -> ToolResult:
        tool = "fill_named_shape_with_image"
        try:
            shape = self._adapter.fill_shape_with_image(
                ImageFillRequest(
                    slide_index=slide_index,
                    shape_name=shape_name,
                    image_path=Path(image_path),
                ),
            )
            return ok_result(tool, "Named shape filled with image.", shape_payload(shape))
        except KNOWN_TOOL_ERROR_TYPES as error:
            return error_result(tool, error)

    def export_slide_png(
        self,
        slide_index: int,
        output_path: str,
        width_px: int = 1920,
        height_px: int = 1080,
    ) -> ToolResult:
        tool = "export_slide_png"
        try:
            path = self._adapter.export_slide_png(
                SlideExportRequest(
                    slide_index=slide_index,
                    output_path=Path(output_path),
                    width_px=width_px,
                    height_px=height_px,
                ),
            )
            return ok_result(tool, "Slide PNG exported.", {"output_path": str(path)})
        except KNOWN_TOOL_ERROR_TYPES as error:
            return error_result(tool, error)

    def save_and_close(self, output_path: str) -> ToolResult:
        tool = "save_and_close"
        try:
            path = ensure_presentation_output_path(Path(output_path))
            if path == self._template_path:
                raise ToolParameterError(message="Refusing to overwrite the source template.")
            saved_path = self._adapter.save_as(path)
            self._adapter.close()
            self._adapter.quit()
            self._started = False
            self._open = False
            self._template_path = None
            return ok_result(tool, "Presentation saved and closed.", {"output_path": str(saved_path)})
        except KNOWN_TOOL_ERROR_TYPES as error:
            return error_result(tool, error)

    def _validate_template_path(self, template_path: str) -> Path:
        path = Path(template_path).resolve()
        if path.suffix.lower() != ".pptx":
            raise ToolParameterError(message=f"Template path must use a .pptx suffix: {path}")
        if not path.is_file():
            raise ToolParameterError(message=f"Template file does not exist: {path}")
        return path

    def _path_text(self, path: Path | None) -> str | None:
        if path is None:
            return None
        return str(path)
