from __future__ import annotations

from collections.abc import Mapping
from pathlib import Path

from ppt_design_mcp.adapters.base import ShapeInfo, SlideInfo
from ppt_design_mcp.templates.registry import (
    MissingShape,
    TemplateNotFoundError,
    load_template_registry,
)


class FakeTemplateInspector:
    def __init__(self, shapes_by_slide: Mapping[int, tuple[ShapeInfo, ...]]) -> None:
        self._shapes_by_slide = shapes_by_slide

    def list_slides(self) -> tuple[SlideInfo, ...]:
        return tuple(
            SlideInfo(index=slide_index, name=f"Slide {slide_index}")
            for slide_index in sorted(self._shapes_by_slide)
        )

    def list_shapes(self, slide_index: int) -> tuple[ShapeInfo, ...]:
        return self._shapes_by_slide.get(slide_index, ())


def make_shape(name: str) -> ShapeInfo:
    return ShapeInfo(
        name=name,
        type=14,
        left=0.0,
        top=0.0,
        width=100.0,
        height=30.0,
        text="",
    )


def write_manifest(tmp_path: Path, manifest_json: str) -> Path:
    manifest_path = tmp_path / "manifest.json"
    manifest_path.write_text(manifest_json, encoding="utf-8")
    return manifest_path


def test_list_templates_when_manifest_is_loaded(tmp_path: Path) -> None:
    # Given
    template_file = tmp_path / "template.pptx"
    template_file.touch()
    manifest_path = write_manifest(
        tmp_path,
        "{"
        '"template_file":"template.pptx",'
        '"templates":[{'
        '"template_id":"title",'
        '"source_slide":1,'
        '"purpose":"Title page",'
        '"style":"Clean",'
        '"slots":[{"shape_name":"Title","type":"text","max_chars":80}]'
        "}]}",
    )

    # When
    registry = load_template_registry(manifest_path)
    templates = registry.list_templates()

    # Then
    assert registry.template_file == template_file.resolve()
    assert templates[0].template_id == "title"
    assert templates[0].slots[0].shape_name == "Title"


def test_get_template_when_template_id_exists(tmp_path: Path) -> None:
    # Given
    (tmp_path / "template.pptx").touch()
    manifest_path = write_manifest(
        tmp_path,
        "{"
        '"template_file":"template.pptx",'
        '"templates":[{'
        '"template_id":"quote",'
        '"source_slide":2,'
        '"purpose":"Quote page",'
        '"style":"Editorial",'
        '"slots":[{"shape_name":"Quote","type":"text","max_chars":160}]'
        "}]}",
    )
    registry = load_template_registry(manifest_path)

    # When
    template = registry.get_template("quote")

    # Then
    assert template.purpose == "Quote page"
    assert template.source_slide == 2


def test_get_template_when_template_id_is_missing(tmp_path: Path) -> None:
    # Given
    (tmp_path / "template.pptx").touch()
    manifest_path = write_manifest(
        tmp_path,
        "{"
        '"template_file":"template.pptx",'
        '"templates":[{'
        '"template_id":"title",'
        '"source_slide":1,'
        '"purpose":"Title page",'
        '"style":"Clean",'
        '"slots":[{"shape_name":"Title","type":"text","max_chars":80}]'
        "}]}",
    )
    registry = load_template_registry(manifest_path)

    # When
    try:
        registry.get_template("missing")
    except TemplateNotFoundError as error:
        message = str(error)
    else:
        message = ""

    # Then
    assert message == "Template 'missing' was not found. Available templates: title."


def test_check_consistency_reports_manifest_problems(tmp_path: Path) -> None:
    # Given
    template_file = tmp_path / "template.pptx"
    template_file.touch()
    manifest_path = write_manifest(
        tmp_path,
        "{"
        '"template_file":"template.pptx",'
        '"templates":['
        "{"
        '"template_id":"title",'
        '"source_slide":1,'
        '"purpose":"Title page",'
        '"style":"Clean",'
        '"slots":['
        '{"shape_name":"Title","type":"text","max_chars":80},'
        '{"shape_name":"Subtitle","type":"text","max_chars":120}'
        "]"
        "},"
        "{"
        '"template_id":"title",'
        '"source_slide":3,'
        '"purpose":"Duplicate id page",'
        '"style":"Clean",'
        '"slots":[{"shape_name":"Hero","type":"image","max_chars":0}]'
        "}"
        "]}",
    )
    registry = load_template_registry(manifest_path)
    inspector = FakeTemplateInspector({1: (make_shape("Title"),)})

    # When
    report = registry.check_consistency(inspector)

    # Then
    assert report.is_valid is False
    assert report.missing_template_file is None
    assert report.duplicate_template_ids == ("title",)
    assert report.illegal_source_slides[0].template_id == "title"
    assert report.illegal_source_slides[0].source_slide == 3
    assert report.missing_shapes == (
        MissingShape(
            template_id="title",
            source_slide=1,
            shape_name="Subtitle",
            available_shape_names=("Title",),
        ),
    )


def test_check_consistency_when_manifest_matches_template(tmp_path: Path) -> None:
    # Given
    template_file = tmp_path / "template.pptx"
    template_file.touch()
    manifest_path = write_manifest(
        tmp_path,
        "{"
        '"template_file":"template.pptx",'
        '"templates":[{'
        '"template_id":"title",'
        '"source_slide":1,'
        '"purpose":"Title page",'
        '"style":"Clean",'
        '"slots":[{"shape_name":"Title","type":"text","max_chars":80}]'
        "}]}",
    )
    registry = load_template_registry(manifest_path)
    inspector = FakeTemplateInspector({1: (make_shape("Title"),)})

    # When
    report = registry.check_consistency(inspector)

    # Then
    assert report.is_valid is True
    assert report.missing_shapes == ()
    assert report.duplicate_template_ids == ()
    assert report.illegal_source_slides == ()


def test_check_consistency_reports_missing_template_file(tmp_path: Path) -> None:
    # Given
    manifest_path = write_manifest(
        tmp_path,
        "{"
        '"template_file":"missing-template.pptx",'
        '"templates":[{'
        '"template_id":"title",'
        '"source_slide":1,'
        '"purpose":"Title page",'
        '"style":"Clean",'
        '"slots":[{"shape_name":"Title","type":"text","max_chars":80}]'
        "}]}",
    )
    registry = load_template_registry(manifest_path)
    inspector = FakeTemplateInspector({1: (make_shape("Title"),)})

    # When
    report = registry.check_consistency(inspector)

    # Then
    assert report.is_valid is False
    assert report.missing_template_file == (tmp_path / "missing-template.pptx").resolve()


def test_sample_manifest_loads() -> None:
    # Given
    manifest_path = Path("templates/demo-template.manifest.json")

    # When
    registry = load_template_registry(manifest_path)

    # Then
    assert registry.list_templates()[0].template_id == "com-smoke-title"
