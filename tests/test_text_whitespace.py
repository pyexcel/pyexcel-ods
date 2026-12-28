from io import BytesIO

from odf.text import P, S, Tab
from pyexcel_ods import save_data
from odf.teletype import extractText
from odf.opendocument import load


def test_writer_preserves_significant_whitespace():
    stream = BytesIO()
    lines = ["  Invoice\tNo.  7 ", " ", "One ordinary space"]
    save_data(stream, {"Sheet1": [["\n".join(lines)]]}, library="pyexcel-ods")

    stream.seek(0)
    paragraphs = load(stream).spreadsheet.getElementsByType(P)
    assert [extractText(p) for p in paragraphs] == lines
    # Literal whitespace collapses in ODF consumers even when extractText()
    # returns it unchanged. Check that the writer used whitespace elements.
    assert paragraphs[0].getElementsByType(Tab)
    assert paragraphs[0].getElementsByType(S)
    assert paragraphs[1].getElementsByType(S)
