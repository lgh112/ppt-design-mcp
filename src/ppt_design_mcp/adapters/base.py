from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Final, Protocol

DEFAULT_PREVIEW_WIDTH_PX: Final = 1920
DEFAULT_PREVIEW_HEIGHT_PX: Final = 1080
SUPPORTED_IMAGE_SUFFIXES: Final = (".bmp", ".gif", ".jpeg", ".jpg", ".png")


@dataclass(frozen=True, slots=True)
class SlideInfo:
    index: int
    name: str


@dataclass(frozen=True, slots=True)
class ShapeInfo:
    name: str
    type: int
    left: float
    top: float
    width: float
    height: float
    text: str


@dataclass(frozen=True, slots=True)
class ShapeNameError(Exception):
    def __str__(self) -> str:
        return "PowerPoint shape name must not be empty."


@dataclass(frozen=True, slots=True)
class InvalidShapeTextLimitError(Exception):
    def __str__(self) -> str:
        return "Shape text max_chars must be zero or greater."


@dataclass(frozen=True, slots=True)
class ShapeTextCapacityError(Exception):
    shape_name: str
    text_length: int
    max_chars: int

    def __str__(self) -> str:
        return (
            f"Text for shape {self.shape_name!r} is {self.text_length} "
            f"characters; max is {self.max_chars}."
        )


@dataclass(frozen=True, slots=True)
class ShapeNotFoundError(Exception):
    shape_name: str
    available_shape_names: tuple[str, ...]

    def __str__(self) -> str:
        available_names = ", ".join(self.available_shape_names)
        if available_names == "":
            available_names = "<none>"
        return (
            f"PowerPoint shape named {self.shape_name!r} was not found. "
            f"Available shapes: {available_names}."
        )


@dataclass(frozen=True, slots=True)
class ShapeTextRequest:
    slide_index: int
    shape_name: str
    text: str
    max_chars: int

    def __post_init__(self) -> None:
        if self.shape_name.strip() == "":
            raise ShapeNameError
        if self.max_chars < 0:
            raise InvalidShapeTextLimitError
        text_length = len(self.text)
        if text_length > self.max_chars:
            raise ShapeTextCapacityError(
                shape_name=self.shape_name,
                text_length=text_length,
                max_chars=self.max_chars,
            )


@dataclass(frozen=True, slots=True)
class ImagePathError(Exception):
    message: str

    def __str__(self) -> str:
        return self.message


@dataclass(frozen=True, slots=True)
class InvalidSlideExportSizeError(Exception):
    def __str__(self) -> str:
        return "Slide export width and height must be positive pixels."


@dataclass(frozen=True, slots=True)
class ImageFillRequest:
    slide_index: int
    shape_name: str
    image_path: Path

    def __post_init__(self) -> None:
        if self.shape_name.strip() == "":
            raise ShapeNameError
        absolute_path = self.image_path.resolve()
        if not absolute_path.is_file():
            raise ImagePathError(message=f"Image file does not exist: {absolute_path}")
        suffix = absolute_path.suffix.lower()
        if suffix not in SUPPORTED_IMAGE_SUFFIXES:
            supported = ", ".join(SUPPORTED_IMAGE_SUFFIXES)
            raise ImagePathError(
                message=(
                    f"Unsupported image extension for {absolute_path}: {suffix}. "
                    f"Supported extensions: {supported}."
                ),
            )
        object.__setattr__(self, "image_path", absolute_path)


@dataclass(frozen=True, slots=True)
class SlideExportRequest:
    slide_index: int
    output_path: Path
    width_px: int = DEFAULT_PREVIEW_WIDTH_PX
    height_px: int = DEFAULT_PREVIEW_HEIGHT_PX

    def __post_init__(self) -> None:
        absolute_path = self.output_path.resolve()
        if absolute_path.suffix.lower() != ".png":
            raise ImagePathError(
                message=f"Slide preview output path must use a .png suffix: {absolute_path}",
            )
        if self.width_px <= 0 or self.height_px <= 0:
            raise InvalidSlideExportSizeError
        object.__setattr__(self, "output_path", absolute_path)


class PowerPointAdapterError(Exception):
    pass


@dataclass(frozen=True, slots=True)
class PowerPointUnavailableError(PowerPointAdapterError):
    detail: str

    def __str__(self) -> str:
        return f"Microsoft PowerPoint is not installed or cannot be started: {self.detail}"


class PowerPointNotStartedError(PowerPointAdapterError):
    def __str__(self) -> str:
        return "PowerPoint has not been started. Call start() first."


@dataclass(frozen=True, slots=True)
class PresentationFileNotFoundError(PowerPointAdapterError):
    path: Path

    def __str__(self) -> str:
        return f"PowerPoint presentation file does not exist: {self.path}"


@dataclass(frozen=True, slots=True)
class PresentationNotOpenError(PowerPointAdapterError):
    operation: str

    def __str__(self) -> str:
        return f"No PowerPoint presentation is open for {self.operation}."


@dataclass(frozen=True, slots=True)
class PowerPointOperationError(PowerPointAdapterError):
    operation: str
    detail: str

    def __str__(self) -> str:
        return f"PowerPoint COM operation failed during {self.operation}: {self.detail}"


class PowerPointAdapter(Protocol):
    def start(self) -> None: ...

    def open(self, path: Path) -> None: ...

    def save_as(self, path: Path) -> Path: ...

    def close(self) -> None: ...

    def quit(self) -> None: ...

    def list_slides(self) -> tuple[SlideInfo, ...]: ...

    def list_shapes(self, slide_index: int) -> tuple[ShapeInfo, ...]: ...

    def duplicate_slide(self, slide_index: int) -> SlideInfo: ...

    def find_shape_by_name(self, slide_index: int, shape_name: str) -> ShapeInfo: ...

    def set_shape_text(self, request: ShapeTextRequest) -> ShapeInfo: ...

    def fill_shape_with_image(self, request: ImageFillRequest) -> ShapeInfo: ...

    def export_slide_png(self, request: SlideExportRequest) -> Path: ...
