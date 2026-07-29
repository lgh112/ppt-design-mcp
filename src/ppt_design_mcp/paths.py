from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Final

OUTPUT_DIRNAME: Final = "output"
PRESENTATIONS_DIRNAME: Final = "presentations"
SMOKE_TEST_FILENAME: Final = "com-smoke-test.pptx"


@dataclass(frozen=True, slots=True)
class PowerPointPathError(Exception):
    message: str

    def __str__(self) -> str:
        return self.message


def presentation_output_path(
    project_root: Path,
    filename: str = SMOKE_TEST_FILENAME,
) -> Path:
    return (
        project_root.resolve()
        / OUTPUT_DIRNAME
        / PRESENTATIONS_DIRNAME
        / filename
    )


def ensure_presentation_output_path(output_path: Path) -> Path:
    absolute_path = output_path.resolve()
    if absolute_path.suffix.lower() != ".pptx":
        raise PowerPointPathError(
            "PowerPoint output path must use a .pptx suffix.",
        )
    absolute_path.parent.mkdir(parents=True, exist_ok=True)
    return absolute_path
