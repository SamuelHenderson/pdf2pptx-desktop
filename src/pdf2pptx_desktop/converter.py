from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Callable

import fitz  # PyMuPDF
from pptx import Presentation
from pptx.util import Inches


ProgressCallback = Callable[[int, int, str], None]
CancelCallback = Callable[[], bool]


class ConversionError(Exception):
    """Base error for PDF to PPTX conversion failures."""


class ConversionCancelled(ConversionError):
    """Raised when the conversion is cancelled by the caller."""


@dataclass(frozen=True)
class ConversionOptions:
    """
    Options for converting a PDF into a PPTX.

    dpi:
        Rendering quality. Higher values look sharper but create larger PPTX files.
        Good defaults are usually 150-200.

    password:
        Optional PDF password for encrypted PDFs.

    overwrite:
        Whether to overwrite the destination PPTX if it already exists.
    """

    dpi: int = 180
    password: str | None = None
    overwrite: bool = True


@dataclass(frozen=True)
class ConversionResult:
    """Information about a completed conversion."""

    pdf_path: Path
    pptx_path: Path
    page_count: int


def convert_pdf_to_pptx(
    pdf_path: str | Path,
    pptx_path: str | Path,
    options: ConversionOptions | None = None,
    progress_callback: ProgressCallback | None = None,
    cancel_callback: CancelCallback | None = None,
) -> ConversionResult:
    """
    Convert a PDF file into a PowerPoint presentation.

    Each PDF page is rendered as a PNG image and placed onto its own slide.
    This preserves the appearance of the PDF, but the text inside the PPTX
    will not be editable.

    Args:
        pdf_path:
            Source PDF file path.

        pptx_path:
            Destination PPTX file path.

        options:
            Optional conversion settings.

        progress_callback:
            Optional callback called as:
                progress_callback(current_page, total_pages, message)

        cancel_callback:
            Optional callback that returns True when conversion should stop.

    Returns:
        ConversionResult with source path, destination path, and page count.

    Raises:
        FileNotFoundError:
            If the input PDF does not exist.

        FileExistsError:
            If the output file already exists and overwrite is False.

        ConversionError:
            If the PDF cannot be converted.

        ConversionCancelled:
            If cancel_callback returns True.
    """

    options = options or ConversionOptions()

    source = Path(pdf_path).expanduser().resolve()
    destination = Path(pptx_path).expanduser().resolve()

    _validate_paths(source, destination, options)
    _validate_options(options)

    destination.parent.mkdir(parents=True, exist_ok=True)

    document = None

    try:
        document = fitz.open(source)

        if document.needs_pass:
            if not options.password:
                raise ConversionError("This PDF is password protected.")

            authenticated = document.authenticate(options.password)
            if not authenticated:
                raise ConversionError("The PDF password is incorrect.")

        total_pages = document.page_count

        if total_pages == 0:
            raise ConversionError("The PDF does not contain any pages.")

        _emit_progress(progress_callback, 0, total_pages, "Starting conversion")

        first_page = document[0]
        presentation = Presentation()
        presentation.slide_width = Inches(first_page.rect.width / 72)
        presentation.slide_height = Inches(first_page.rect.height / 72)

        blank_layout = presentation.slide_layouts[6]

        zoom = options.dpi / 72
        matrix = fitz.Matrix(zoom, zoom)

        with TemporaryDirectory(prefix="pdf2pptx_") as temp_dir:
            temp_path = Path(temp_dir)

            for page_index in range(total_pages):
                _raise_if_cancelled(cancel_callback)

                page = document[page_index]
                page_number = page_index + 1

                _emit_progress(
                    progress_callback,
                    page_number - 1,
                    total_pages,
                    f"Rendering page {page_number} of {total_pages}",
                )

                image_path = temp_path / f"page_{page_number}.png"
                _render_page_to_png(page, image_path, matrix)

                slide = presentation.slides.add_slide(blank_layout)
                _add_page_image_to_slide(
                    slide=slide,
                    image_path=image_path,
                    page_width=page.rect.width,
                    page_height=page.rect.height,
                    slide_width=presentation.slide_width,
                    slide_height=presentation.slide_height,
                )

                _emit_progress(
                    progress_callback,
                    page_number,
                    total_pages,
                    f"Added page {page_number} of {total_pages}",
                )

            _raise_if_cancelled(cancel_callback)

            presentation.save(destination)

        _emit_progress(progress_callback, total_pages, total_pages, "Conversion complete")

        return ConversionResult(
            pdf_path=source,
            pptx_path=destination,
            page_count=total_pages,
        )

    except ConversionCancelled:
        raise

    except Exception as exc:
        if isinstance(exc, ConversionError):
            raise

        raise ConversionError(f"Failed to convert PDF: {exc}") from exc

    finally:
        if document is not None:
            document.close()


def _validate_paths(
    source: Path,
    destination: Path,
    options: ConversionOptions,
) -> None:
    if not source.exists():
        raise FileNotFoundError(f"PDF file not found: {source}")

    if not source.is_file():
        raise ConversionError(f"PDF path is not a file: {source}")

    if source.suffix.lower() != ".pdf":
        raise ConversionError("Input file must be a PDF.")

    if destination.suffix.lower() != ".pptx":
        raise ConversionError("Output file must use the .pptx extension.")

    if destination.exists() and not options.overwrite:
        raise FileExistsError(f"Output file already exists: {destination}")


def _validate_options(options: ConversionOptions) -> None:
    if options.dpi < 72:
        raise ConversionError("DPI must be at least 72.")

    if options.dpi > 600:
        raise ConversionError("DPI must be 600 or lower.")


def _render_page_to_png(
    page: fitz.Page,
    image_path: Path,
    matrix: fitz.Matrix,
) -> None:
    pixmap = page.get_pixmap(matrix=matrix, alpha=False)
    pixmap.save(image_path)


def _add_page_image_to_slide(
    slide,
    image_path: Path,
    page_width: float,
    page_height: float,
    slide_width: int,
    slide_height: int,
) -> None:
    """
    Add a rendered PDF page image to a slide while preserving aspect ratio.

    The image is fitted inside the slide, centered, without cropping.
    """

    page_ratio = page_width / page_height
    slide_ratio = slide_width / slide_height

    if page_ratio > slide_ratio:
        image_width = slide_width
        image_height = int(slide_width / page_ratio)
        left = 0
        top = int((slide_height - image_height) / 2)
    else:
        image_height = slide_height
        image_width = int(slide_height * page_ratio)
        left = int((slide_width - image_width) / 2)
        top = 0

    slide.shapes.add_picture(
        str(image_path),
        left,
        top,
        width=image_width,
        height=image_height,
    )


def _emit_progress(
    progress_callback: ProgressCallback | None,
    current: int,
    total: int,
    message: str,
) -> None:
    if progress_callback is not None:
        progress_callback(current, total, message)


def _raise_if_cancelled(cancel_callback: CancelCallback | None) -> None:
    if cancel_callback is not None and cancel_callback():
        raise ConversionCancelled("Conversion cancelled.")