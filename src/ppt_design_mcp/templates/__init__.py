from __future__ import annotations

from ppt_design_mcp.templates.errors import (
    TemplateManifestError,
    TemplateManifestParseError,
    TemplateManifestReadError,
    TemplateNotFoundError,
)
from ppt_design_mcp.templates.models import (
    IllegalSourceSlide,
    MissingShape,
    SlotConstraint,
    TemplateConsistencyReport,
    TemplateManifest,
    TemplatePageMetadata,
)
from ppt_design_mcp.templates.registry import (
    TemplateRegistry,
    load_template_registry,
)

__all__ = [
    "IllegalSourceSlide",
    "MissingShape",
    "SlotConstraint",
    "TemplateConsistencyReport",
    "TemplateManifest",
    "TemplateManifestError",
    "TemplateManifestParseError",
    "TemplateManifestReadError",
    "TemplateNotFoundError",
    "TemplatePageMetadata",
    "TemplateRegistry",
    "load_template_registry",
]
