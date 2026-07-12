from pathlib import Path

import fitz
import pytest
from pptx import Presentation

from pdf2pptx_desktop.converter import (
    ConversionCancelled,
    ConversionError,
    convert_pdf_to_pptx,
)


def create_sample_pdf(path: Path, page_count: int = 2) -> None:
    """Create a small test PDF so we do not need to commit sample PDFs."""
    document = fitz.open()

    for page_number in range(1, page_count + 1):
        page = document.new_page(width=612, height=792)  # US Letter size
        page.insert_text(
            point=(72, 72),
            text=f"Test page {page_number}",
            fontsize=24,
        )

    document.save(path)
    document.close()


def test_convert_pdf_to_pptx_creates_presentation(tmp_path):
    pdf_path = tmp_path / "sample.pdf"
    pptx_path = tmp_path / "sample.pptx"

    create_sample_pdf(pdf_path, page_count=2)

    result = convert_pdf_to_pptx(pdf_path, pptx_path)

    assert pptx_path.exists()
    assert result.pdf_path == pdf_path.resolve()
    assert result.pptx_path == pptx_path.resolve()
    assert result.page_count == 2

    presentation = Presentation(pptx_path)

    assert len(presentation.slides) == 2


def test_convert_pdf_to_pptx_reports_progress(tmp_path):
    pdf_path = tmp_path / "sample.pdf"
    pptx_path = tmp_path / "sample.pptx"
    progress_events = []

    create_sample_pdf(pdf_path, page_count=3)

    def progress_callback(current: int, total: int, message: str) -> None:
        progress_events.append((current, total, message))

    convert_pdf_to_pptx(
        pdf_path,
        pptx_path,
        progress_callback=progress_callback,
    )

    assert progress_events
    assert progress_events[0][0] == 0
    assert progress_events[0][1] == 3
    assert progress_events[-1] == (3, 3, "Conversion complete")


def test_convert_pdf_to_pptx_rejects_non_pdf_input(tmp_path):
    input_path = tmp_path / "not-a-pdf.txt"
    output_path = tmp_path / "output.pptx"

    input_path.write_text("This is not a PDF.", encoding="utf-8")

    with pytest.raises(ConversionError, match="Input file must be a PDF"):
        convert_pdf_to_pptx(input_path, output_path)


def test_convert_pdf_to_pptx_rejects_non_pptx_output(tmp_path):
    pdf_path = tmp_path / "sample.pdf"
    output_path = tmp_path / "output.txt"

    create_sample_pdf(pdf_path)

    with pytest.raises(ConversionError, match="Output file must use the .pptx extension"):
        convert_pdf_to_pptx(pdf_path, output_path)


def test_convert_pdf_to_pptx_can_be_cancelled(tmp_path):
    pdf_path = tmp_path / "sample.pdf"
    pptx_path = tmp_path / "sample.pptx"

    create_sample_pdf(pdf_path, page_count=3)

    def cancel_callback() -> bool:
        return True

    with pytest.raises(ConversionCancelled):
        convert_pdf_to_pptx(
            pdf_path,
            pptx_path,
            cancel_callback=cancel_callback,
        )