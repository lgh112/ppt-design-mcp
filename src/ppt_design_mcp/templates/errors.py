from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


class TemplateManifestError(Exception):
    pass


@dataclass(frozen=True, slots=True)
class TemplateManifestReadError(TemplateManifestError):
    path: Path
    detail: str

    def __str__(self) -> str:
        return f"Template manifest could not be read at {self.path}: {self.detail}"


@dataclass(frozen=True, slots=True)
class TemplateManifestParseError(TemplateManifestError):
    path: Path
    message: str

    def __str__(self) -> str:
        return f"Template manifest is invalid at {self.path}: {self.message}"


@dataclass(frozen=True, slots=True)
class TemplateNotFoundError(TemplateManifestError):
    template_id: str
    available_template_ids: tuple[str, ...]

    def __str__(self) -> str:
        available_ids = ", ".join(self.available_template_ids)
        if available_ids == "":
            available_ids = "<none>"
        return (
            f"Template {self.template_id!r} was not found. "
            f"Available templates: {available_ids}."
        )
