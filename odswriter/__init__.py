from __future__ import unicode_literals
from zipfile import ZipFile, ZIP_STORED, ZIP_DEFLATED
import decimal
import datetime
import re
from xml.dom.minidom import parseString

from . import ods_components
from .formula import Formula

# Prefer DEFLATE when zlib is available; fall back to STORED on the rare
# Python build that lacks it (zipfile would otherwise raise at write time).
try:
    import zlib  # noqa: F401
    _DEFAULT_COMPRESSION = ZIP_DEFLATED
except ImportError:
    _DEFAULT_COMPRESSION = ZIP_STORED

# Basic compatibility setup for Python 2 and Python 3.

try:
    long
except NameError:
    long = int

try:
    unicode
except NameError:
    unicode = str

# End compatibility setup.


class ODSWriter(object):
    """
    Utility for writing OpenDocument Spreadsheets. Can be used in simple 1 sheet mode (use writerow/writerows) or with
    multiple sheets (use new_sheet). It is suggested that you use with object like a context manager.
    """
    def __init__(self, odsfile, compression=_DEFAULT_COMPRESSION):
        # BZIP2/LZMA write valid ZIPs but fail to open in LibreOffice 24.2.7
        # and Gnumeric 1.12.56 (tested 2026-06-12).
        if compression not in (ZIP_STORED, ZIP_DEFLATED):
            raise ValueError("compression must be ZIP_STORED or ZIP_DEFLATED")
        self.zipf = ZipFile(odsfile, "w", compression)
        # Make the skeleton of an ODS.
        self.dom = parseString(ods_components.content_xml)
        # ODF requires the mimetype entry to be stored uncompressed, regardless
        # of the compression used for the rest of the package.
        self.zipf.writestr("mimetype",
                           ods_components.mimetype.encode("utf-8"),
                           compress_type=ZIP_STORED)
        self.zipf.writestr("META-INF/manifest.xml",
                           ods_components.manifest_xml.encode("utf-8"))
        self.zipf.writestr("styles.xml",
                           ods_components.styles_xml.encode("utf-8"))
        self.default_sheet = None
        self.sheets = []

    def __enter__(self):
        return self

    def __exit__(self, *args, **kwargs):
        self.close()

    def close(self):
        """
        Finalises the compressed version of the spreadsheet. If you aren't using the context manager ('with' statement,
        you must call this manually, it is not triggered automatically like on a file object.
        :return: Nothing.
        """
        self.zipf.writestr("content.xml", self.dom.toxml().encode("utf-8"))
        self.zipf.close()

    def writerow(self, cells):
        """
        Write a row of cells into the default sheet of the spreadsheet.
        :param cells: A list of cells (most basic Python types supported).
        :return: Nothing.
        """
        if self.default_sheet is None:
            self.default_sheet = self.new_sheet()
        self.default_sheet.writerow(cells)

    def writerows(self, rows):
        """
        Write rows into the default sheet of the spreadsheet.
        :param rows: A list of rows, rows are lists of cells - see writerow.
        :return: Nothing.
        """
        for row in rows:
            self.writerow(row)

    def new_sheet(self, name=None, cols=None):
        """
        Create a new sheet in the spreadsheet and return it so content can be added.
        :param name: Optional name for the sheet.
        :param cols: Specify the number of columns, needed for compatibility in some cases
        :return: Sheet object
        """
        sheet = Sheet(self.dom, name, cols)
        self.sheets.append(sheet)
        return sheet


def _append_cell_text(dom, paragraph, text):
    """Serialize cell text without ODF collapsing meaningful whitespace."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    offset = 0
    for match in re.finditer(r" +|[\t\n]", text):
        start, end = match.span()
        value = match.group()
        if (value == " " and start > 0 and end < len(text)
                and text[start - 1] not in "\t\n"
                and text[end] not in "\t\n"):
            continue
        if offset < start:
            paragraph.appendChild(dom.createTextNode(text[offset:start]))
        if value == "\t":
            paragraph.appendChild(dom.createElement("text:tab"))
        elif value == "\n":
            paragraph.appendChild(dom.createElement("text:line-break"))
        else:
            space = dom.createElement("text:s")
            if len(value) > 1:
                space.setAttribute("text:c", str(len(value)))
            paragraph.appendChild(space)
        offset = end
    if offset < len(text):
        paragraph.appendChild(dom.createTextNode(text[offset:]))


class Sheet(object):
    def __init__(self, dom, name="Sheet 1", cols=None):
        self.dom = dom
        self.cols = cols
        spreadsheet = self.dom.getElementsByTagName("office:spreadsheet")[0]
        self.table = self.dom.createElement("table:table")
        if name:
            self.table.setAttribute("table:name", name)
        self.table.setAttribute("table:style-name", "ta1")

        if self.cols is not None:
            col = self.dom.createElement("table:table-column")
            col.setAttribute("table:number-columns-repeated", unicode(self.cols))
            self.table.appendChild(col)

        spreadsheet.appendChild(self.table)

    def writerow(self, cells):
        row = self.dom.createElement("table:table-row")
        content_cells = 0

        for cell_data in cells:
            cell = self.dom.createElement("table:table-cell")
            text = None

            if isinstance(cell_data, (datetime.date, datetime.datetime)):
                cell.setAttribute("office:value-type", "date")
                date_str = cell_data.isoformat()
                cell.setAttribute("office:date-value", date_str)
                cell.setAttribute("table:style-name", "cDateISO")
                text = date_str

            elif isinstance(cell_data, datetime.time):
                fraction = ".%f" if cell_data.microsecond else ""
                cell.setAttribute("office:value-type", "time")
                cell.setAttribute("office:time-value",
                                  cell_data.strftime("PT%HH%MM%S" + fraction + "S"))
                cell.setAttribute("table:style-name", "cTime")
                text = cell_data.strftime("%H:%M:%S" + fraction)

            elif isinstance(cell_data, bool):
                # Bool condition must be checked before numeric because:
                # isinstance(True, int): True
                # isinstance(True, bool): True
                cell.setAttribute("office:value-type", "boolean")
                cell.setAttribute("office:boolean-value",
                                  "true" if cell_data else "false")
                cell.setAttribute("table:style-name", "cBool")
                text = "TRUE" if cell_data else "FALSE"

            elif isinstance(cell_data, (float, int, decimal.Decimal, long)):
                cell.setAttribute("office:value-type", "float")
                float_str = unicode(cell_data)
                cell.setAttribute("office:value", float_str)
                text = float_str

            elif isinstance(cell_data, Formula):
                cell.setAttribute("table:formula", str(cell_data))

            elif cell_data is None:
                pass  # Empty element

            else:
                # String and unknown types become string cells
                cell.setAttribute("office:value-type", "string")
                text = unicode(cell_data)

            if text:
                p = self.dom.createElement("text:p")
                _append_cell_text(self.dom, p, text)
                cell.appendChild(p)

            row.appendChild(cell)

            content_cells += 1

        if self.cols is not None:
            if content_cells > self.cols:
                raise Exception("More cells than cols.")

            for _ in range(content_cells, self.cols):
                cell = self.dom.createElement("table:table-cell")
                row.appendChild(cell)

        self.table.appendChild(row)

    def writerows(self, rows):
        for row in rows:
            self.writerow(row)


def writer(odsfile, *args, **kwargs):
    """
        Returns an ODSWriter object.

        Python 3: Make sure that the file you pass is mode b:
        f = open("spreadsheet.ods", "wb")
        odswriter.writer(f)
        ...
        Otherwise you will get "TypeError: must be str, not bytes"
    """
    return ODSWriter(odsfile, *args, **kwargs)
