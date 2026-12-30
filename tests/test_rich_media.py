import base64
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.xml.functions import SubElement, fromstring, tostring

from openpyxl365 import Excel365Workbook
from openpyxl365.ooxml_rich_data import restore_rich_data_media

REL = "http://schemas.openxmlformats.org/package/2006/relationships"
IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
PART = "xl/richData/richValueRel.xml"
RELS = "xl/richData/_rels/richValueRel.xml.rels"
MEDIA = "xl/media/image1.png"
UNLINKED = "xl/media/unlinked.png"
# A 1x1 red PNG generated locally, never copied from a workbook fixture.
BYTES = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC"
)
XML = (
    f'<Relationships xmlns="{REL}">'
    f'<Relationship Id="rId1" Type="{IMAGE}" Target="../media/image1.png"/>'
    f'<Relationship Id="rId2" Type="{IMAGE}" Target="/xl/media/image1.png"/>'
    f'<Relationship Id="rId3" Type="{IMAGE}" Target="https://example.invalid/image.png" TargetMode="External"/>'
    '</Relationships>'
).encode()
PART_XML = b'<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel"/>'


class RichMediaTests(unittest.TestCase):
    def test_roundtrip_preserves_only_referenced_image_and_content_type(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            initial, fixture, output = [path / n for n in ("start.xlsx", "input.xlsx", "output.xlsx")]
            wb = Workbook()
            wb.active["A1"] = 1
            wb.save(initial)
            with ZipFile(initial) as src, ZipFile(fixture, "w") as dst:
                ct = fromstring(src.read("[Content_Types].xml"))
                SubElement(ct, f"{{{CT}}}Default", {"Extension":"png","ContentType":"image/png"})
                for n in src.namelist():
                    dst.writestr(n, tostring(ct) if n == "[Content_Types].xml" else src.read(n))
                dst.writestr(PART, PART_XML)
                dst.writestr(RELS, XML)
                dst.writestr(MEDIA, BYTES)
                dst.writestr(UNLINKED, b"unlinked")
            doc = Excel365Workbook.open(fixture)
            doc.wb.active["B1"] = 2
            doc.save(output)
            self.assertEqual(load_workbook(output).active["B1"].value, 2)
            with ZipFile(output) as result:
                self.assertEqual(result.read(MEDIA), BYTES)
                self.assertEqual(result.read(RELS), XML)
                self.assertNotIn(UNLINKED, result.namelist())
                ct = fromstring(result.read("[Content_Types].xml"))
                self.assertTrue(any(x.get("Extension") == "png" and x.get("ContentType") == "image/png" for x in ct))

    def test_collision_relocates_only_internal_rich_relationships(self):
        with tempfile.TemporaryDirectory() as tmp:
            initial = Path(tmp) / "source.zip"
            with ZipFile(initial, "w") as src:
                src.writestr(MEDIA, b"different drawing bytes")
                src.writestr("xl/media/image1-rich-1.png", b"reserved filename")
            with ZipFile(initial) as src:
                replacements = {PART: PART_XML, RELS: XML}
                ct = {"defaults": {}, "overrides": {"/" + MEDIA: "image/png"}}
                restore_rich_data_media(src, replacements, {MEDIA: BYTES}, ct)
                target = "xl/media/image1-rich-2.png"
                self.assertNotIn(MEDIA, replacements)
                self.assertEqual(src.read(MEDIA), b"different drawing bytes")
                self.assertEqual(replacements[target], BYTES)
                self.assertEqual(ct["overrides"], {"/" + target: "image/png"})
                links = list(fromstring(replacements[RELS]))
                self.assertEqual([(x.get("Id"),x.get("Type"),x.get("Target")) for x in links], [
                    ("rId1", IMAGE, "../media/image1-rich-2.png"),
                    ("rId2", IMAGE, "/xl/media/image1-rich-2.png"),
                    ("rId3", IMAGE, "https://example.invalid/image.png"),
                ])
                self.assertEqual(links[2].get("TargetMode"),"External")
