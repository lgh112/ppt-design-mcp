from __future__ import annotations

from typing import NotRequired, TypeAlias, TypedDict

from ppt_design_mcp.adapters.base import ShapeInfo, SlideInfo


class EmptyPayload(TypedDict):
    pass


class StatusPayload(TypedDict):
    started: bool
    open: bool
    template_path: str | None


class TemplatePayload(TypedDict):
    template_path: str


class SlidePayload(TypedDict):
    index: int
    name: str
    shapes: NotRequired[list[ShapePayload]]


class ShapePayload(TypedDict):
    name: str
    type: int
    left: float
    top: float
    width: float
    height: float
    text: str


class InspectPayload(TypedDict):
    slide_count: int
    slides: list[SlidePayload]


class PathPayload(TypedDict):
    output_path: str


ToolData: TypeAlias = (
    EmptyPayload
    | StatusPayload
    | TemplatePayload
    | SlidePayload
    | ShapePayload
    | InspectPayload
    | PathPayload
)


class ToolResult(TypedDict):
    ok: bool
    tool: str
    message: str
    data: ToolData
    error_code: str | None


def shape_payload(shape: ShapeInfo) -> ShapePayload:
    return {
        "name": shape.name,
        "type": shape.type,
        "left": shape.left,
        "top": shape.top,
        "width": shape.width,
        "height": shape.height,
        "text": shape.text,
    }


def slide_payload(slide: SlideInfo) -> SlidePayload:
    return {"index": slide.index, "name": slide.name}


def ok_result(tool: str, message: str, data: ToolData) -> ToolResult:
    return {
        "ok": True,
        "tool": tool,
        "message": message,
        "data": data,
        "error_code": None,
    }


def error_result(tool: str, error: Exception) -> ToolResult:
    return {
        "ok": False,
        "tool": tool,
        "message": str(error),
        "data": {},
        "error_code": type(error).__name__,
    }
