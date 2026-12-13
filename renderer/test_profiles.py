"""Unit + real engine smoke tests. Run from project: python3 -m unittest discover -s renderer -v"""
from pathlib import Path
import contextlib
import hashlib
import io
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile,ZIP_DEFLATED
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import render_profiles as r
FIX = ROOT/"fixtures"/"font-switch.pptx"

def clone(src,dst,over=None,new=None):
    over=over or {}
    with ZipFile(src) as zin, ZipFile(dst,"w",compression=ZIP_DEFLATED) as zout:
        for name in zin.namelist():
            data=zin.read(name)
            zout.writestr(name,over[name](data) if name in over else data)
        for name,data in (new or {}).items(): zout.writestr(name,data)

def add_link(raw):
    doc=ET.fromstring(raw)
    ET.SubElement(doc,doc.tag.replace("Relationships","Relationship"),{
        "Id":"rIdTest","Type":"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        "Target":"https://example.invalid/reference","TargetMode":"External"})
    return ET.tostring(doc,encoding="utf-8")

class InputGuard(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup)
        self.out=Path(self.temp.name)/"input.pptx"

    def test_normal_printer_settings(self):
        n,fonts=r.profile_source(FIX); self.assertEqual(n,4); self.assertIn("Barlow Condensed",fonts)
    def test_external_relationship_rejected_without_render(self):
        clone(FIX,self.out,{"ppt/_rels/presentation.xml.rels":add_link})
        with self.assertRaisesRegex(r.Problem,"外部链接"): r.profile_source(self.out)
    def test_mislabeled_printer_binary_rejected(self):
        clone(FIX,self.out,{"[Content_Types].xml":lambda b:b.replace(b"presentationml.printerSettings",b"presentationml.notPrinter")})
        with self.assertRaisesRegex(r.Problem,"二进制"): r.profile_source(self.out)
    def test_unsupported_attachment(self):
        clone(FIX,self.out,new={"ppt/embeddings/extra.bin":b"inactive test data"})
        with self.assertRaisesRegex(r.Problem,"嵌入"): r.profile_source(self.out)
    def test_refuses_embedded_font(self):
        def embed(raw):
            root=ET.fromstring(raw); ET.SubElement(root,root.tag.split("}")[0]+"}embeddedFont"); return ET.tostring(root)
        clone(FIX,self.out,{"ppt/presentation.xml":embed})
        with self.assertRaisesRegex(r.Problem,"内嵌字体"): r.profile_source(self.out)
    def test_existing_report_untouched(self):
        (Path(self.temp.name)/"render.json").write_text("keep")
        with self.assertRaises(r.Problem): r.render(FIX,Path(self.temp.name),["Barlow Condensed"],[])
        self.assertEqual((Path(self.temp.name)/"render.json").read_text(),"keep")

class RealRender(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if sys.platform!="linux" or not (shutil.which("soffice") or shutil.which("libreoffice")) or not shutil.which("pdffonts"):
            raise unittest.SkipTest("needs Linux, LibreOffice, poppler-utils and fontconfig")
        cls.temp=tempfile.TemporaryDirectory(); cls.d=Path(cls.temp.name)
        _,cls.env=r.build_profile(cls.d,"test",[],[])
        cls.visible=r.inventory({"fc-list":shutil.which("fc-list")},cls.env)
    @classmethod
    def tearDownClass(cls): cls.temp.cleanup()
    def test_block_network_socket_without_connecting(self):
        cmd=[sys.executable,"-c",
            "import errno,socket,sys\ntry:socket.socket(socket.AF_INET,socket.SOCK_STREAM)\nexcept OSError as e:sys.exit(0 if e.errno==errno.EPERM else 2)\nsys.exit(1)"]
        r.run(cmd,self.env,guard=True)
    def test_missing_font_fails_without_partial_output(self):
        dst=self.d/"absent"
        with self.assertRaisesRegex(r.Problem,"本来就没有"): r.render(FIX,dst,["Deliberately Absent Demo Font XYZ"],[])
        self.assertFalse(dst.exists())
    def test_real_substitution_and_hidden_slide(self):
        if "barlow condensed" not in self.visible: self.skipTest("provide licensed Barlow Condensed for the bundled fixture")
        def hide(raw):
            root=ET.fromstring(raw); root.set("show","0"); return ET.tostring(root)
        source=self.d/"hidden.pptx"; clone(FIX,source,{"ppt/slides/slide4.xml":hide})
        before=r.sha(source); dst=self.d/"changed"
        data=r.render(source,dst,["Barlow Condensed"],[])
        self.assertEqual(data["source_sha256"],before); self.assertEqual(r.sha(source),before)
        self.assertEqual(data["pages"],4); self.assertTrue((dst/"render.json").is_file())
        self.assertTrue(any("barlow" in a.lower() for a in data["font_diff"]["embedded_removed"]),data["font_diff"])
        self.assertTrue(data["target"]["pdf_fonts"])
        for k in ("base","target"):
            self.assertTrue((dst/(k+".pdf")).read_bytes().startswith(b"%PDF-"))
    def test_hiding_unused_font_not_reported_as_visual_failure(self):
        # Choose a real family not used by the input and unlikely to be an automatic fallback.
        f=next((self.visible[k] for k in ("cormorant garamond","stix two math","dejavu math tex gyre") if k in self.visible),None)
        if f is None: self.skipTest("no unused demonstration font available")
        data=r.render(FIX,self.d/"unchanged",[f],[])
        self.assertFalse(data["pdf_font_inventory_changed"])
        self.assertTrue(any("未观察到" in w for w in data["warnings"]))

if __name__=="__main__": unittest.main()
