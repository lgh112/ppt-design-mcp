from __future__ import annotations

from pathlib import Path

from ppt_design_mcp.powerpoint.com_smoke import (
    PowerPointSmokeError,
    SmokeTestResult,
    assert_smoke_result_has_content,
)


def test_assert_smoke_result_has_content_when_shape_count_is_zero() -> None:
    # Given
    result = SmokeTestResult(
        template_path=Path("template.pptx"),
        output_path=Path("output.pptx"),
        slide_count=1,
        shape_count=0,
    )

    # When
    try:
        assert_smoke_result_has_content(result)
    except PowerPointSmokeError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "Smoke template has no shapes."


def test_assert_smoke_result_has_content_when_slides_and_shapes_exist() -> None:
    # Given
    result = SmokeTestResult(
        template_path=Path("template.pptx"),
        output_path=Path("output.pptx"),
        slide_count=1,
        shape_count=2,
    )

    # When
    assert_smoke_result_has_content(result)

    # Then
    assert result.shape_count == 2
