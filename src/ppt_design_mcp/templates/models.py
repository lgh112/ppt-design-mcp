from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True, slots=True)
class SlotConstraint:
    shape_name: str
    type: str
    max_chars: int


@dataclass(frozen=True, slots=True)
class TemplatePageMetadata:
    template_id: str
    source_slide: int
    purpose: str
    style: str
    slots: tuple[SlotConstraint, ...]


@dataclass(frozen=True, slots=True)
class TemplateManifest:
    manifest_path: Path
    template_file: Path
    templates: tuple[TemplatePageMetadata, ...]


@dataclass(frozen=True, slots=True)
class MissingShape:
    template_id: str
    source_slide: int
    shape_name: str
    available_shape_names: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class IllegalSourceSlide:
    template_id: str
    source_slide: int
    available_slide_indices: tuple[int, ...]


@dataclass(frozen=True, slots=True)
class TemplateConsistencyReport:
    manifest_path: Path
    template_file: Path
    missing_template_file: Path | None
    missing_shapes: tuple[MissingShape, ...]
    duplicate_template_ids: tuple[str, ...]
    illegal_source_slides: tuple[IllegalSourceSlide, ...]

    @property
    def is_valid(self) -> bool:
        return (
            self.missing_template_file is None
            and self.missing_shapes == ()
            and self.duplicate_template_ids == ()
            and self.illegal_source_slides == ()
        )
