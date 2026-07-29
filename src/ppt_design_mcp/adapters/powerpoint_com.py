from __future__ import annotations

from pathlib import Path

from ppt_design_mcp.adapters.base import (
    ImageFillRequest,
    PresentationFileNotFoundError,
    PresentationNotOpenError,
    PowerPointNotStartedError,
    PowerPointOperationError,
    PowerPointUnavailableError,
    ShapeNameError,
    ShapeInfo,
    ShapeNotFoundError,
    ShapeTextRequest,
    SlideExportRequest,
    SlideInfo,
)
from ppt_design_mcp.adapters.powerpoint_com_types import (
    COM_FALSE,
    COM_TRUE,
    POWERPOINT_PROG_ID,
    PP_ALERTS_NONE,
    ComPowerPointApplication,
    ComPresentation,
    ComShape,
    ComSlide,
)


class PowerPointComAdapter:
    def __init__(self) -> None:
        self._application: ComPowerPointApplication | None = None
        self._presentation: ComPresentation | None = None

    def start(self) -> None:
        if self._application is not None:
            return

        try:
            import pywintypes
            import win32com.client
        except ModuleNotFoundError as error:
            raise PowerPointUnavailableError(
                detail="pywin32 is required for PowerPoint COM automation.",
            ) from error

        try:
            application = win32com.client.DispatchEx(POWERPOINT_PROG_ID)
            application.Visible = True
            application.DisplayAlerts = PP_ALERTS_NONE
        except pywintypes.com_error as error:
            raise PowerPointUnavailableError(detail=str(error)) from error

        self._application = application

    def open(self, path: Path) -> None:
        absolute_path = path.resolve()
        if not absolute_path.is_file():
            raise PresentationFileNotFoundError(path=absolute_path)

        application = self._require_application()

        try:
            import pywintypes

            self._presentation = application.Presentations.Open(
                str(absolute_path),
                COM_TRUE,
                COM_FALSE,
                COM_TRUE,
            )
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="open",
                detail=str(error),
            ) from error

    def save_as(self, path: Path) -> Path:
        presentation = self._require_presentation("save_as")
        absolute_path = path.resolve()
        absolute_path.parent.mkdir(parents=True, exist_ok=True)

        try:
            import pywintypes

            presentation.SaveAs(str(absolute_path))
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="save_as",
                detail=str(error),
            ) from error

        return absolute_path

    def close(self) -> None:
        presentation = self._require_presentation("close")

        try:
            import pywintypes

            presentation.Close()
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="close",
                detail=str(error),
            ) from error
        finally:
            self._presentation = None

    def quit(self) -> None:
        application = self._application
        if application is None:
            return

        try:
            import pywintypes

            application.Quit()
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="quit",
                detail=str(error),
            ) from error
        finally:
            self._application = None
            self._presentation = None

    def list_slides(self) -> tuple[SlideInfo, ...]:
        presentation = self._require_presentation("list_slides")
        slides = presentation.Slides
        return tuple(
            SlideInfo(index=index, name=str(slides.Item(index).Name))
            for index in range(1, slides.Count + 1)
        )

    def list_shapes(self, slide_index: int) -> tuple[ShapeInfo, ...]:
        presentation = self._require_presentation("list_shapes")

        try:
            import pywintypes

            shapes = presentation.Slides.Item(slide_index).Shapes
            return tuple(
                self._shape_info(shapes.Item(index))
                for index in range(1, shapes.Count + 1)
            )
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="list_shapes",
                detail=str(error),
            ) from error

    def duplicate_slide(self, slide_index: int) -> SlideInfo:
        presentation = self._require_presentation("duplicate_slide")

        try:
            import pywintypes

            slide = presentation.Slides.Item(slide_index)
            duplicated_slide = slide.Duplicate().Item(1)
            return self._slide_info(duplicated_slide)
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="duplicate_slide",
                detail=str(error),
            ) from error

    def find_shape_by_name(self, slide_index: int, shape_name: str) -> ShapeInfo:
        if shape_name.strip() == "":
            raise ShapeNameError
        return self._shape_info(self._find_shape(slide_index, shape_name))

    def set_shape_text(self, request: ShapeTextRequest) -> ShapeInfo:
        shape = self._find_shape(request.slide_index, request.shape_name)

        try:
            import pywintypes

            shape.TextFrame.TextRange.Text = request.text
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="set_shape_text",
                detail=str(error),
            ) from error

        return self._shape_info(shape)

    def fill_shape_with_image(self, request: ImageFillRequest) -> ShapeInfo:
        shape = self._find_shape(request.slide_index, request.shape_name)

        try:
            import pywintypes

            shape.Fill.UserPicture(str(request.image_path))
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="fill_shape_with_image",
                detail=str(error),
            ) from error

        return self._shape_info(shape)

    def export_slide_png(self, request: SlideExportRequest) -> Path:
        presentation = self._require_presentation("export_slide_png")
        request.output_path.parent.mkdir(parents=True, exist_ok=True)

        try:
            import pywintypes

            presentation.Slides.Item(request.slide_index).Export(
                str(request.output_path),
                "PNG",
                request.width_px,
                request.height_px,
            )
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="export_slide_png",
                detail=str(error),
            ) from error

        return request.output_path

    def _require_application(self) -> ComPowerPointApplication:
        application = self._application
        if application is None:
            raise PowerPointNotStartedError
        return application

    def _require_presentation(self, operation: str) -> ComPresentation:
        presentation = self._presentation
        if presentation is None:
            raise PresentationNotOpenError(operation=operation)
        return presentation

    def _slide_info(self, slide: ComSlide) -> SlideInfo:
        return SlideInfo(index=int(slide.SlideIndex), name=str(slide.Name))

    def _shape_info(self, shape: ComShape) -> ShapeInfo:
        return ShapeInfo(
            name=str(shape.Name),
            type=int(shape.Type),
            left=float(shape.Left),
            top=float(shape.Top),
            width=float(shape.Width),
            height=float(shape.Height),
            text=self._shape_text(shape),
        )

    def _shape_text(self, shape: ComShape) -> str:
        if int(shape.HasTextFrame) != COM_TRUE:
            return ""

        try:
            import pywintypes

            return str(shape.TextFrame.TextRange.Text)
        except pywintypes.com_error:
            return ""

    def _find_shape(self, slide_index: int, shape_name: str) -> ComShape:
        presentation = self._require_presentation("find_shape_by_name")

        try:
            import pywintypes

            shapes = presentation.Slides.Item(slide_index).Shapes
            available_shape_names = tuple(
                str(shapes.Item(index).Name)
                for index in range(1, shapes.Count + 1)
            )
            for index, available_shape_name in enumerate(
                available_shape_names,
                start=1,
            ):
                if available_shape_name == shape_name:
                    return shapes.Item(index)
        except pywintypes.com_error as error:
            raise PowerPointOperationError(
                operation="find_shape_by_name",
                detail=str(error),
            ) from error

        raise ShapeNotFoundError(
            shape_name=shape_name,
            available_shape_names=available_shape_names,
        )
