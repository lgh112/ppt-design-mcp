from __future__ import annotations

from pathlib import Path

from ppt_design_mcp.paths import (
    PowerPointPathError,
    SMOKE_TEST_FILENAME,
    ensure_presentation_output_path,
    presentation_output_path,
)


def test_presentation_output_path_when_root_is_relative() -> None:
    # Given
    project_root = Path(".")

    # When
    output_path = presentation_output_path(project_root, SMOKE_TEST_FILENAME)

    # Then
    assert output_path == (
        project_root.resolve() / "output" / "presentations" / SMOKE_TEST_FILENAME
    )
    assert output_path.is_absolute()


def test_ensure_presentation_output_path_when_parent_is_missing(
    tmp_path: Path,
) -> None:
    # Given
    output_path = tmp_path / "output" / "presentations" / SMOKE_TEST_FILENAME

    # When
    ensured_path = ensure_presentation_output_path(output_path)

    # Then
    assert ensured_path == output_path.resolve()
    assert ensured_path.parent.is_dir()


def test_ensure_presentation_output_path_rejects_non_pptx(
    tmp_path: Path,
) -> None:
    # Given
    output_path = tmp_path / "output" / "presentations" / "smoke.txt"

    # When
    try:
        ensure_presentation_output_path(output_path)
    except PowerPointPathError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "PowerPoint output path must use a .pptx suffix."
