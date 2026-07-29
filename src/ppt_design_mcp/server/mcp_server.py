from __future__ import annotations

from collections.abc import Callable
from typing import Final, ParamSpec, Protocol, TypeVar

from ppt_design_mcp.server.results import ToolResult
from ppt_design_mcp.server.tools import PowerPointToolState

TOOL_NAMES: Final = (
    "powerpoint_status",
    "open_template_as_new",
    "inspect_slides",
    "duplicate_slide",
    "set_named_shape_text",
    "fill_named_shape_with_image",
    "export_slide_png",
    "save_and_close",
)

P = ParamSpec("P")
R = TypeVar("R")


class McpServer(Protocol):
    def tool(self) -> Callable[[Callable[P, R]], Callable[P, R]]: ...

    def run(self) -> None: ...


def create_server(state: PowerPointToolState | None = None) -> McpServer:
    from mcp.server.fastmcp import FastMCP

    tool_state = state or PowerPointToolState()
    server = FastMCP("ppt-design-mcp")

    @server.tool()
    def powerpoint_status() -> ToolResult:
        return tool_state.powerpoint_status()

    @server.tool()
    def open_template_as_new(template_path: str) -> ToolResult:
        return tool_state.open_template_as_new(template_path)

    @server.tool()
    def inspect_slides() -> ToolResult:
        return tool_state.inspect_slides()

    @server.tool()
    def duplicate_slide(slide_index: int) -> ToolResult:
        return tool_state.duplicate_slide(slide_index)

    @server.tool()
    def set_named_shape_text(
        slide_index: int,
        shape_name: str,
        text: str,
        max_chars: int,
    ) -> ToolResult:
        return tool_state.set_named_shape_text(
            slide_index,
            shape_name,
            text,
            max_chars,
        )

    @server.tool()
    def fill_named_shape_with_image(
        slide_index: int,
        shape_name: str,
        image_path: str,
    ) -> ToolResult:
        return tool_state.fill_named_shape_with_image(
            slide_index,
            shape_name,
            image_path,
        )

    @server.tool()
    def export_slide_png(
        slide_index: int,
        output_path: str,
        width_px: int = 1920,
        height_px: int = 1080,
    ) -> ToolResult:
        return tool_state.export_slide_png(
            slide_index,
            output_path,
            width_px,
            height_px,
        )

    @server.tool()
    def save_and_close(output_path: str) -> ToolResult:
        return tool_state.save_and_close(output_path)

    return server


def main() -> None:
    create_server().run()
