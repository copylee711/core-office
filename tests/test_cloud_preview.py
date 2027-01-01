from io import BytesIO

import pytest
from openpyxl import Workbook
from pptx import Presentation

from office.cloud_files import PreviewLimit, ReadOnlyPreview, import_file


def test_sparse_preview_bound():
    book = Workbook()
    book.active["IW100001"] = "outside"
    stream = BytesIO()
    book.save(stream)
    with pytest.raises(PreviewLimit):
        import_file(stream.getvalue(), "xlsx")


def test_long_presentation():
    deck = Presentation()
    for i in range(101):
        slide = deck.slides.add_slide(deck.slide_layouts[1])
        slide.shapes.title.text = str(i)
    stream = BytesIO()
    deck.save(stream)
    with pytest.raises(ReadOnlyPreview) as result:
        import_file(stream.getvalue(), "pptx")
    assert result.value.sheets[0]["rows"][-1] == [101, {1: "100", 2: "", 3: ""}]
