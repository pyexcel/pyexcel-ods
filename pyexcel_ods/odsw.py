"""
    pyexcel_ods.odsw
    ~~~~~~~~~~~~~~~~~~~~~

    ods writer

    :copyright: (c) 2014-2020 by Onni Software Ltd.
    :license: New BSD License, see LICENSE for more details
"""

import re
import datetime

import pyexcel_io.service as converter
from odf import number
from odf.text import P, S, Tab
from odf.style import Style
from odf.table import Table, TableRow, TableCell
from odf.namespaces import OFFICENS
from odf.opendocument import OpenDocumentSpreadsheet
from pyexcel_io.plugin_api import IWriter, ISheetWriter

# Only encode whitespace which an ODF consumer would otherwise collapse.
_SIGNIFICANT_WHITESPACE = re.compile(r"(\t|^ +| +$| {2,})")


def _text_paragraph(line):
    paragraph = P()
    for part in _SIGNIFICANT_WHITESPACE.split(line):
        if part == "\t":
            paragraph.addElement(Tab())
        elif part and not part.strip(" "):
            paragraph.addElement(S(c=len(part)))
        elif part:
            paragraph.addText(part)
    return paragraph


class ODSSheetWriter(ISheetWriter):
    """
    ODS sheet writer
    """

    def __init__(self, ods_book, sheet_name):
        self._native_book = ods_book
        self._native_sheet = Table(name=sheet_name)
        self._date_styles = {}

    def _get_date_style(self, name, with_time=False):
        """find or create the display style of date cells in this book"""
        if name not in self._date_styles:
            styles = self._native_book.automaticstyles.getElementsByType(Style)
            self._date_styles[name] = next(
                (
                    style
                    for style in styles
                    if style.getAttribute("name") == name
                ),
                None,
            ) or self._add_date_style(name, with_time)
        return self._date_styles[name]

    def _add_date_style(self, name, with_time):
        date_format = number.DateStyle(name=name + "-format")
        date_format.addElement(number.Year(style="long"))
        date_format.addElement(number.Text(text="-"))
        date_format.addElement(number.Month(style="long"))
        date_format.addElement(number.Text(text="-"))
        date_format.addElement(number.Day(style="long"))
        if with_time:
            date_format.addElement(number.Text(text=" "))
            date_format.addElement(number.Hours(style="long"))
            date_format.addElement(number.Text(text=":"))
            date_format.addElement(number.Minutes(style="long"))
            date_format.addElement(number.Text(text=":"))
            date_format.addElement(number.Seconds(style="long"))
        self._native_book.automaticstyles.addElement(date_format)
        style = Style(
            name=name, family="table-cell", datastylename=date_format
        )
        self._native_book.automaticstyles.addElement(style)
        return style

    def write_cell(self, row, cell):
        """write a native cell"""
        cell_to_be_written = TableCell()
        if cell is None:
            row.addElement(cell_to_be_written)
            return

        if type(cell) is datetime.date:
            cell_to_be_written.setAttribute(
                "stylename", self._get_date_style("pyexcel-date")
            )
        cell_type = type(cell)
        cell_odf_type = converter.ODS_WRITE_FORMAT_COVERSION.get(
            cell_type, "string"
        )
        converter_func = converter.ODS_VALUE_CONVERTERS.get(
            cell_odf_type, None
        )
        if converter_func:
            cell = converter_func(cell)
        if cell_odf_type == "datetime":
            # ODF uses the date value type for a date with a time as well.
            cell_odf_type = "date"
            cell_to_be_written.setAttribute(
                "stylename",
                self._get_date_style("pyexcel-datetime", with_time=True),
            )
            cell = cell.replace(tzinfo=None).isoformat()
        if cell_odf_type == "timedelta":
            # ODF uses the time value type for durations as well.
            cell_odf_type = "time"
        cell_to_be_written.setAttrNS(OFFICENS, "value-type", cell_odf_type)
        cell_odf_value_token = converter.VALUE_TOKEN.get(
            cell_odf_type, "value"
        )
        if cell_odf_type != "string":
            cell_to_be_written.setAttrNS(OFFICENS, cell_odf_value_token, cell)
            cell_to_be_written.addElement(P(text=cell))
        else:
            # A CR left in a paragraph becomes an extra LF on XML import.
            lines = cell.replace("\r\n", "\n").replace("\r", "\n").split("\n")
            for line in lines:
                cell_to_be_written.addElement(_text_paragraph(line))
        row.addElement(cell_to_be_written)

    def write_row(self, array):
        """
        write a row into the file
        """
        row = TableRow()
        self._native_sheet.addElement(row)
        blanks = 0
        for cell in array:
            if cell is None:
                blanks += 1
                continue
            if blanks:
                self._write_blanks(row, blanks)
                blanks = 0
            self.write_cell(row, cell)
        if blanks:
            self._write_blanks(row, blanks)

    def _write_blanks(self, row, count):
        if count == 1:
            self.write_cell(row, None)
        else:
            row.addElement(TableCell(numbercolumnsrepeated=count))

    def close(self):
        """
        This call writes file

        """
        self._native_book.spreadsheet.addElement(self._native_sheet)


class ODSWriter(IWriter):
    """
    open document spreadsheet writer

    """

    def __init__(self, file_alike_object, file_type, **_):
        self.file_alike_object = file_alike_object
        self._native_book = OpenDocumentSpreadsheet()

    def create_sheet(self, name):
        """
        write a row into the file
        """
        return ODSSheetWriter(self._native_book, name)

    def close(self):
        """
        This call writes file

        """
        self._native_book.write(self.file_alike_object)
        self._native_book = None
