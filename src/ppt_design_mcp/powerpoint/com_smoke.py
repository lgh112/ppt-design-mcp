from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Final

from ppt_design_mcp.adapters.powerpoint_com import PowerPointComAdapter
from ppt_design_mcp.paths import presentation_output_path

OPENED_SMOKE_TEST_FILENAME: Final = "com-smoke-test-opened.pptx"


@dataclass(frozen=True, slots=True)
class SmokeTestResult:
    template_path: Path
    output_path: Path
    slide_count: int
    shape_count: int


@dataclass(frozen=True, slots=True)
class PowerPointSmokeError(Exception):
    message: str

    def __str__(self) -> str:
        return self.message


def run_smoke_test(project_root: Path) -> SmokeTestResult:
    template_path = presentation_output_path(project_root)
    output_path = presentation_output_path(
        project_root,
        OPENED_SMOKE_TEST_FILENAME,
    )
    adapter = PowerPointComAdapter()
    opened = False

    adapter.start()
    try:
        adapter.open(template_path)
        opened = True
        slides = adapter.list_slides()
        shape_count = 0
        for slide in slides:
            shape_count += len(adapter.list_shapes(slide.index))
        saved_path = adapter.save_as(output_path)
        return SmokeTestResult(
            template_path=template_path,
            output_path=saved_path,
            slide_count=len(slides),
            shape_count=shape_count,
        )
    finally:
        if opened:
            try:
                adapter.close()
            finally:
                adapter.quit()
        else:
            adapter.quit()


def assert_smoke_result_has_content(result: SmokeTestResult) -> None:
    if result.slide_count == 0:
        raise PowerPointSmokeError(message="Smoke template has no slides.")
    if result.shape_count == 0:
        raise PowerPointSmokeError(message="Smoke template has no shapes.")
