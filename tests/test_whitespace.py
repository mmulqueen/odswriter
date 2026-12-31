"""Check spreadsheet cell text using ODF's explicit whitespace elements."""
import io
import re
import unittest
import zipfile
from xml.etree import ElementTree as ET

import odswriter


NS = {'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
      'table': 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'}
TEXT = '{' + NS['text'] + '}'


def read_paragraph(paragraph):
    # ODF 1.2, section 6.1: ordinary XML whitespace is collapsed;
    # explicit whitespace elements are interpreted after normalization.
    if paragraph is None:
        return ''
    parts = [paragraph.text or '']
    explicit = {}
    for i, element in enumerate(paragraph):
        marker = chr(0xE000 + i)
        if element.tag == TEXT + 's':
            explicit[marker] = ' ' * int(element.get(TEXT + 'c', '1'))
        elif element.tag == TEXT + 'tab':
            explicit[marker] = '\t'
        elif element.tag == TEXT + 'line-break':
            explicit[marker] = '\n'
        else:
            raise AssertionError(element.tag)
        parts.extend([marker, element.tail or ''])
    content = re.sub(r'[ \t\r\n]+', ' ', ''.join(parts)).strip(' ')
    return ''.join(explicit.get(char, char) for char in content)


class WhitespaceTest(unittest.TestCase):
    def test_round_trip(self):
        values = ['', '  ', 'x', ' x ', 'Hello world', 'A  B',
                  'Name\tValue', 'first\nsecond', '\t\n',
                  '  α & <B>\t\n世界   ', 'Hello\r\nworld', 'x\ry',
                  'a\u00a0b']
        output = io.BytesIO()
        with odswriter.writer(output) as spreadsheet:
            spreadsheet.writerow(values + [42, True, None])
            spreadsheet.new_sheet('second').writerow([' leading'])
        with zipfile.ZipFile(io.BytesIO(output.getvalue())) as archive:
            self.assertIsNone(archive.testzip())
            root = ET.fromstring(archive.read('content.xml'))
        cells = root.findall('.//table:table-cell', NS)
        recovered = [read_paragraph(cell.find('text:p', NS))
                     for cell in cells]
        expected = [value.replace('\r\n', '\n').replace('\r', '\n')
                    for value in values] + ['42', 'TRUE', '', ' leading']
        for i, (actual, wanted) in enumerate(zip(recovered, expected)):
            with self.subTest(index=i):
                self.assertEqual(actual, wanted)
        self.assertEqual(len(recovered), len(expected))

    def test_plain_single_spaces_remain_plain_text(self):
        output = io.BytesIO()
        with odswriter.writer(output) as spreadsheet:
            spreadsheet.writerow(['one two'])
        with zipfile.ZipFile(io.BytesIO(output.getvalue())) as archive:
            root = ET.fromstring(archive.read('content.xml'))
        p = root.find('.//table:table-cell/text:p', NS)
        self.assertEqual(p.text, 'one two')
        self.assertEqual(len(p), 0)
