"""Check spreadsheet cell text using ODF's explicit whitespace elements."""
import io
import unittest
import zipfile
from xml.etree import ElementTree as ET

import odswriter as ods


NS = {"text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
      "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0"}
TEXT = "{" + NS["text"] + "}"


def _iter_tokens(paragraph):
    if paragraph.text:
        yield ("raw", paragraph.text)
    for element in paragraph:
        assert element.text is None and len(element) == 0, element.tag
        if element.tag == TEXT + "s":
            yield ("explicit", " " * int(element.get(TEXT + "c", "1")))
        elif element.tag == TEXT + "tab":
            yield ("explicit", "\t")
        elif element.tag == TEXT + "line-break":
            yield ("explicit", "\n")
        else:
            raise AssertionError(element.tag)
        if element.tail:
            yield ("raw", element.tail)


def _collapse_tokens(tokens):
    # ODF 1.2 Part 1, section 6.1.2: collapse XML whitespace across the
    # concatenated character data of <text:p> (empty elements <text:s>,
    # <text:tab>, and <text:line-break> do not contribute character data).
    seen_non_space = False
    pending_space = False
    deferred = []
    for kind, value in tokens:
        if kind == "explicit":
            if pending_space:
                # Hold explicit elements until we know whether the preceding
                # raw space is trailing (dropped) or internal (kept before them).
                deferred.append(value)
            else:
                yield value
        else:
            for ch in value:
                if ch in " \t\r\n":
                    if seen_non_space:
                        pending_space = True
                else:
                    if pending_space:
                        yield " "
                        pending_space = False
                    yield from deferred
                    deferred.clear()
                    seen_non_space = True
                    yield ch
    yield from deferred


def read_paragraph(paragraph):
    if paragraph is None:
        return ""
    return "".join(_collapse_tokens(_iter_tokens(paragraph)))


def paragraph_tokens(paragraph):
    """Return a list of text segments and (local_tag, attrib) tuples."""
    tokens = []
    if paragraph.text:
        tokens.append(paragraph.text)
    for element in paragraph:
        assert element.tag.startswith(TEXT), element.tag
        assert element.text is None and len(element) == 0, element.tag
        local = element.tag.removeprefix(TEXT)
        attrib = {}
        for k, v in element.attrib.items():
            assert k.startswith(TEXT), k
            attrib[k.removeprefix(TEXT)] = v
        tokens.append((local, attrib))
        if element.tail:
            tokens.append(element.tail)
    return tokens


class TestWhitespace(unittest.TestCase):
    def test_round_trip(self):
        values = [
            "", " ", "  ", "x", " x ", " leading", "trailing ",
            "Hello world", "one two three", "A  B", "A   B",
            "Name\tValue", "first\nsecond", "a\n\nb", "\nleading",
            "trailing\n", "\n", "\t\n",
            "a \nb", "a\n b", "a \tb", "a\t b", "\t b", "a \t", "a \t b",
            "  α & <B>\t\n世界   ",
            "Hello\r\nworld", "a\r\n\r\nb", "x\ry", "a\u00a0b",
        ]
        output = io.BytesIO()
        with ods.writer(output) as spreadsheet:
            spreadsheet.writerow(values + [42, True, None])
            spreadsheet.new_sheet("second").writerow([" leading"])
        with zipfile.ZipFile(io.BytesIO(output.getvalue())) as archive:
            self.assertIsNone(archive.testzip())
            root = ET.fromstring(archive.read("content.xml"))
        cells = root.findall(".//table:table-cell", NS)
        for cell in cells:
            self.assertLessEqual(len(cell.findall("text:p", NS)), 1)
        recovered = [read_paragraph(cell.find("text:p", NS))
                     for cell in cells]
        expected = [value.replace("\r\n", "\n").replace("\r", "\n")
                    for value in values] + ["42", "TRUE", "", " leading"]
        for i, (actual, wanted) in enumerate(zip(recovered, expected)):
            with self.subTest(index=i, value=wanted):
                self.assertEqual(actual, wanted)
        self.assertEqual(len(recovered), len(expected))

    def test_plain_single_spaces_remain_plain_text(self):
        output = io.BytesIO()
        with ods.writer(output) as spreadsheet:
            spreadsheet.writerow(["one two three"])
            p_dom = spreadsheet.dom.getElementsByTagName("text:p")[0]
            self.assertEqual(len(p_dom.childNodes), 1)
        with zipfile.ZipFile(io.BytesIO(output.getvalue())) as archive:
            root = ET.fromstring(archive.read("content.xml"))
        p = root.find(".//table:table-cell/text:p", NS)
        self.assertEqual(p.text, "one two three")
        self.assertEqual(len(p), 0)

    def test_xml_elements(self):
        cases = [
            (" ", [("s", {})]),
            ("  ", [("s", {"c": "2"})]),
            (" a b ", [("s", {}), "a b", ("s", {})]),
            ("A  B", ["A", ("s", {"c": "2"}), "B"]),
            ("a b  c", ["a b", ("s", {"c": "2"}), "c"]),
            ("Name\tValue", ["Name", ("tab", {}), "Value"]),
            ("first\nsecond", ["first", ("line-break", {}), "second"]),
            ("a \nb", ["a", ("s", {}), ("line-break", {}), "b"]),
            ("a\n b", ["a", ("line-break", {}), ("s", {}), "b"]),
            ("a \n b", ["a", ("s", {}), ("line-break", {}), ("s", {}), "b"]),
            ("\n b", [("line-break", {}), ("s", {}), "b"]),
            ("a \n", ["a", ("s", {}), ("line-break", {})]),
            ("a \tb", ["a", ("s", {}), ("tab", {}), "b"]),
            ("a\t b", ["a", ("tab", {}), ("s", {}), "b"]),
            ("a \t b", ["a", ("s", {}), ("tab", {}), ("s", {}), "b"]),
            ("\t b", [("tab", {}), ("s", {}), "b"]),
            ("a \t", ["a", ("s", {}), ("tab", {})]),
            ("a\u00a0b", ["a\u00a0b"]),
        ]
        output = io.BytesIO()
        with ods.writer(output) as spreadsheet:
            spreadsheet.writerow([value for value, _ in cases])
        with zipfile.ZipFile(io.BytesIO(output.getvalue())) as archive:
            root = ET.fromstring(archive.read("content.xml"))
        paragraphs = root.findall(".//table:table-cell/text:p", NS)
        self.assertEqual(len(paragraphs), len(cases))
        for p, (value, expected_tokens) in zip(paragraphs, cases):
            with self.subTest(value=value):
                self.assertEqual(paragraph_tokens(p), expected_tokens)
