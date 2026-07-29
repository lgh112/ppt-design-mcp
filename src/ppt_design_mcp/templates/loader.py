from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import TypeAlias

from ppt_design_mcp.templates.errors import (
    TemplateManifestParseError,
    TemplateManifestReadError,
)
from ppt_design_mcp.templates.models import (
    SlotConstraint,
    TemplateManifest,
    TemplatePageMetadata,
)

JsonValue: TypeAlias = (
    str | int | bool | None | list["JsonValue"] | dict[str, "JsonValue"]
)
JsonObject: TypeAlias = dict[str, JsonValue]


@dataclass(frozen=True, slots=True)
class ParseContext:
    manifest_path: Path
    label: str

    def child(self, label: str) -> ParseContext:
        return ParseContext(
            manifest_path=self.manifest_path,
            label=f"{self.label}.{label}",
        )


def load_template_manifest(manifest_path: Path) -> TemplateManifest:
    absolute_path = manifest_path.resolve()
    context = ParseContext(manifest_path=absolute_path, label="manifest")
    try:
        raw_text = absolute_path.read_text(encoding="utf-8")
    except OSError as error:
        raise TemplateManifestReadError(
            path=absolute_path,
            detail=str(error),
        ) from error
    try:
        raw_json: JsonValue = json.loads(raw_text)
    except json.JSONDecodeError as error:
        raise TemplateManifestParseError(
            path=absolute_path,
            message=f"invalid JSON at line {error.lineno}, column {error.colno}",
        ) from error
    return _parse_manifest(raw_json, context)


def _parse_manifest(raw_json: JsonValue, context: ParseContext) -> TemplateManifest:
    raw_manifest = _expect_object(raw_json, context)
    template_file = _template_file_path(
        _required_string(raw_manifest, "template_file", context),
        context.manifest_path,
    )
    raw_templates = _required_objects(raw_manifest, "templates", context)
    return TemplateManifest(
        manifest_path=context.manifest_path,
        template_file=template_file,
        templates=tuple(
            _parse_template(raw_template, context.child(f"templates[{index}]"))
            for index, raw_template in enumerate(raw_templates)
        ),
    )


def _parse_template(
    raw_template: JsonObject,
    context: ParseContext,
) -> TemplatePageMetadata:
    raw_slots = _required_objects(raw_template, "slots", context)
    return TemplatePageMetadata(
        template_id=_required_string(raw_template, "template_id", context),
        source_slide=_required_int(raw_template, "source_slide", context),
        purpose=_required_string(raw_template, "purpose", context),
        style=_required_string(raw_template, "style", context),
        slots=tuple(
            _parse_slot(raw_slot, context.child(f"slots[{index}]"))
            for index, raw_slot in enumerate(raw_slots)
        ),
    )


def _parse_slot(raw_slot: JsonObject, context: ParseContext) -> SlotConstraint:
    max_chars = _required_int(raw_slot, "max_chars", context)
    if max_chars < 0:
        raise _parse_error(context, "slot max_chars must be zero or greater")
    return SlotConstraint(
        shape_name=_required_string(raw_slot, "shape_name", context),
        type=_required_string(raw_slot, "type", context),
        max_chars=max_chars,
    )


def _template_file_path(raw_path: str, manifest_path: Path) -> Path:
    path = Path(raw_path)
    if not path.is_absolute():
        path = manifest_path.parent / path
    absolute_path = path.resolve()
    if absolute_path.suffix.lower() != ".pptx":
        raise TemplateManifestParseError(
            path=manifest_path,
            message=f"template_file must point to a .pptx file: {absolute_path}",
        )
    return absolute_path


def _required_objects(
    raw_object: JsonObject,
    key: str,
    context: ParseContext,
) -> tuple[JsonObject, ...]:
    value = _required_value(raw_object, key, context)
    if not isinstance(value, list):
        raise _parse_error(context, f"{key} must be an array")
    return tuple(
        _expect_object(item, context.child(f"{key}[{index}]"))
        for index, item in enumerate(value)
    )


def _required_string(raw_object: JsonObject, key: str, context: ParseContext) -> str:
    value = _required_value(raw_object, key, context)
    if not isinstance(value, str) or value.strip() == "":
        raise _parse_error(context, f"{key} must be a non-empty string")
    return value


def _required_int(raw_object: JsonObject, key: str, context: ParseContext) -> int:
    value = _required_value(raw_object, key, context)
    if not isinstance(value, int) or isinstance(value, bool):
        raise _parse_error(context, f"{key} must be an integer")
    return value


def _required_value(
    raw_object: JsonObject,
    key: str,
    context: ParseContext,
) -> JsonValue:
    try:
        return raw_object[key]
    except KeyError as error:
        raise _parse_error(context, f"{key} is required") from error


def _expect_object(raw_json: JsonValue, context: ParseContext) -> JsonObject:
    if not isinstance(raw_json, dict):
        raise _parse_error(context, f"{context.label} must be an object")
    return raw_json


def _parse_error(context: ParseContext, message: str) -> TemplateManifestParseError:
    return TemplateManifestParseError(
        path=context.manifest_path,
        message=f"{context.label}: {message}",
    )
