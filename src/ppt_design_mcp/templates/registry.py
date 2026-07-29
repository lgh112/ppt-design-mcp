from __future__ import annotations

from collections.abc import Mapping
from pathlib import Path
from typing import Protocol

from ppt_design_mcp.adapters.base import ShapeInfo, SlideInfo
from ppt_design_mcp.templates.errors import TemplateNotFoundError
from ppt_design_mcp.templates.loader import load_template_manifest
from ppt_design_mcp.templates.models import (
    IllegalSourceSlide,
    MissingShape,
    TemplateConsistencyReport,
    TemplateManifest,
    TemplatePageMetadata,
)


class TemplateShapeInspector(Protocol):
    def list_slides(self) -> tuple[SlideInfo, ...]: ...

    def list_shapes(self, slide_index: int) -> tuple[ShapeInfo, ...]: ...


class TemplateRegistry:
    def __init__(self, manifest: TemplateManifest) -> None:
        self._manifest = manifest

    @property
    def manifest_path(self) -> Path:
        return self._manifest.manifest_path

    @property
    def template_file(self) -> Path:
        return self._manifest.template_file

    def list_templates(self) -> tuple[TemplatePageMetadata, ...]:
        return self._manifest.templates

    def get_template(self, template_id: str) -> TemplatePageMetadata:
        for template in self._manifest.templates:
            if template.template_id == template_id:
                return template
        raise TemplateNotFoundError(
            template_id=template_id,
            available_template_ids=tuple(
                template.template_id for template in self._manifest.templates
            ),
        )

    def check_consistency(
        self,
        inspector: TemplateShapeInspector,
    ) -> TemplateConsistencyReport:
        slides = inspector.list_slides()
        slide_indices = tuple(slide.index for slide in slides)
        shape_names_by_slide = _shape_names_by_slide(inspector, slide_indices)
        return TemplateConsistencyReport(
            manifest_path=self._manifest.manifest_path,
            template_file=self._manifest.template_file,
            missing_template_file=_missing_template_file(self._manifest.template_file),
            missing_shapes=_missing_shapes(
                self._manifest.templates,
                slide_indices,
                shape_names_by_slide,
            ),
            duplicate_template_ids=_duplicate_template_ids(self._manifest.templates),
            illegal_source_slides=_illegal_source_slides(
                self._manifest.templates,
                slide_indices,
            ),
        )


def load_template_registry(manifest_path: Path) -> TemplateRegistry:
    return TemplateRegistry(load_template_manifest(manifest_path))


def _missing_template_file(template_file: Path) -> Path | None:
    if template_file.is_file():
        return None
    return template_file


def _shape_names_by_slide(
    inspector: TemplateShapeInspector,
    slide_indices: tuple[int, ...],
) -> Mapping[int, tuple[str, ...]]:
    shape_names_by_slide: dict[int, tuple[str, ...]] = {}
    for slide_index in slide_indices:
        shape_names_by_slide[slide_index] = tuple(
            shape.name for shape in inspector.list_shapes(slide_index)
        )
    return shape_names_by_slide


def _missing_shapes(
    templates: tuple[TemplatePageMetadata, ...],
    slide_indices: tuple[int, ...],
    shape_names_by_slide: Mapping[int, tuple[str, ...]],
) -> tuple[MissingShape, ...]:
    missing_shapes: list[MissingShape] = []
    for template in templates:
        if template.source_slide not in slide_indices:
            continue
        available_shape_names = shape_names_by_slide[template.source_slide]
        for slot in template.slots:
            if slot.shape_name not in available_shape_names:
                missing_shapes.append(
                    MissingShape(
                        template_id=template.template_id,
                        source_slide=template.source_slide,
                        shape_name=slot.shape_name,
                        available_shape_names=available_shape_names,
                    ),
                )
    return tuple(missing_shapes)


def _duplicate_template_ids(
    templates: tuple[TemplatePageMetadata, ...],
) -> tuple[str, ...]:
    seen_template_ids: set[str] = set()
    duplicate_template_ids: list[str] = []
    recorded_duplicate_ids: set[str] = set()
    for template in templates:
        template_id = template.template_id
        if template_id in seen_template_ids and template_id not in recorded_duplicate_ids:
            duplicate_template_ids.append(template_id)
            recorded_duplicate_ids.add(template_id)
        seen_template_ids.add(template_id)
    return tuple(duplicate_template_ids)


def _illegal_source_slides(
    templates: tuple[TemplatePageMetadata, ...],
    slide_indices: tuple[int, ...],
) -> tuple[IllegalSourceSlide, ...]:
    illegal_source_slides: list[IllegalSourceSlide] = []
    for template in templates:
        if template.source_slide not in slide_indices:
            illegal_source_slides.append(
                IllegalSourceSlide(
                    template_id=template.template_id,
                    source_slide=template.source_slide,
                    available_slide_indices=slide_indices,
                ),
            )
    return tuple(illegal_source_slides)
