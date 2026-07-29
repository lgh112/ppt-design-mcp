from __future__ import annotations

from typing import Final, Protocol

POWERPOINT_PROG_ID: Final = "PowerPoint.Application"
PP_ALERTS_NONE: Final = 0
COM_TRUE: Final = -1
COM_FALSE: Final = 0


class ComTextRange(Protocol):
    Text: str


class ComTextFrame(Protocol):
    TextRange: ComTextRange


class ComFillFormat(Protocol):
    def UserPicture(self, picture_file: str) -> None: ...


class ComShape(Protocol):
    Name: str
    Type: int
    Left: float
    Top: float
    Width: float
    Height: float
    HasTextFrame: int
    TextFrame: ComTextFrame
    Fill: ComFillFormat


class ComShapes(Protocol):
    Count: int

    def Item(self, index: int) -> ComShape: ...


class ComSlideRange(Protocol):
    def Item(self, index: int) -> ComSlide: ...


class ComSlide(Protocol):
    Name: str
    SlideIndex: int
    Shapes: ComShapes

    def Duplicate(self) -> ComSlideRange: ...

    def Export(
        self,
        filename: str,
        filter_name: str,
        scale_width: int,
        scale_height: int,
    ) -> None: ...


class ComSlides(Protocol):
    Count: int

    def Item(self, index: int) -> ComSlide: ...


class ComPresentation(Protocol):
    Slides: ComSlides

    def SaveAs(self, filename: str) -> None: ...

    def Close(self) -> None: ...


class ComPresentations(Protocol):
    def Open(
        self,
        filename: str,
        read_only: int,
        untitled: int,
        with_window: int,
    ) -> ComPresentation: ...


class ComPowerPointApplication(Protocol):
    Visible: bool
    DisplayAlerts: int
    Presentations: ComPresentations

    def Quit(self) -> None: ...
