import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree
from zipfile import ZipFile

from scripts.xlsx_utils import prepare_sheets, read_first_sheet, write_workbook


class ExportTest(unittest.TestCase):
    def test_roundtrip(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "sample.xlsx"
            write_workbook(path, [dict(name='A"B & C', headers=['院系'], rows=[['A&B']])])
            with ZipFile(path) as archive:
                ElementTree.fromstring(archive.read("xl/workbook.xml"))
            self.assertEqual(read_first_sheet(path), (['院系'], [['A&B']]))

    def test_name_collisions(self):
        tables = prepare_sheets([{'name': 'a' * 31}, *[{'name': 'A' * 31}] * 105])
        names = {item['name'].casefold() for item in tables}
        self.assertEqual(len(names), 106)
        self.assertTrue(all(len(name) <= 31 for name in names))
