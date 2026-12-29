import os
from io import BytesIO
from zipfile import ZipFile
from xml.etree import ElementTree

import pytest
import pyexcel
from pyexcel_ods import get_data, save_data
from odf.namespaces import TEXTNS


def test_reading_multiline_ods():
    testfile = os.path.join("tests", "fixtures", "multilineods.ods")
    sheet = pyexcel.get_sheet(file_name=testfile)
    assert sheet[0, 0] == "1\n2\n3\n4"
    assert sheet[1, 0] == "Line 1\n\nLine 2"


def test_writing_multiline_ods():
    content = "2\n3\n4\n993939\n\na"
    testfile = "writemultiline.ods"
    array = [[content, "test"]]
    pyexcel.save_as(array=array, dest_file_name=testfile)
    sheet = pyexcel.get_sheet(file_name=testfile)
    assert sheet[0, 0] == content
    os.unlink(testfile)


@pytest.mark.parametrize("separator", ["\n", "\r\n", "\r"])
def test_writing_line_endings(separator):
    lines = ["", "one", "", "two", ""]
    stream = BytesIO()
    data = {"Sheet1": [[separator.join(lines)]]}
    save_data(stream, data, library="pyexcel-ods")

    with ZipFile(stream) as archive:
        root = ElementTree.fromstring(archive.read("content.xml"))
    paragraphs = root.iter("{%s}p" % TEXTNS)
    assert [p.text or "" for p in paragraphs] == lines

    stream.seek(0)
    sheet = get_data(stream, library="pyexcel-ods")["Sheet1"]
    assert sheet == [["\n".join(lines)]]


def test_mixed_line_endings_with_significant_whitespace():
    stream = BytesIO()
    value = "  Head\tA  \r\n\r\n  Body  B\r\tEnd\n"
    save_data(stream, {"Sheet1": [[value]]}, library="pyexcel-ods")

    stream.seek(0)
    sheet = get_data(stream, library="pyexcel-ods")["Sheet1"]
    assert sheet == [["  Head\tA  \n\n  Body  B\n\tEnd\n"]]
