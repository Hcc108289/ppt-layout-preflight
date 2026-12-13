"""Offline regression tests; uses built-in PDF primitives, not PowerPoint or Office.

Run: python -m unittest discover -s compare -p 'test_*.py' -v
"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import compare_render as compare


def line(x,y,s,size=18):
    s=s.replace("\\","\\\\").replace("(","\\(").replace(")","\\)")
    return f"BT /F1 {size} Tf {x} {y} Td ({s}) Tj ET\n".encode('ascii')


def pdf(path, specs):
    # Valid minimal PDF with standard Helvetica. Coordinate origin is bottom left.
    objs=[b"<< /Type /Catalog /Pages 2 0 R >>",None,b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    pages=[]
    for w,h,commands in specs:
        n=len(objs)+1;pages.append(n)
        objs.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {w} {h}] /Resources << /Font << /F1 3 0 R >> >> /Contents {n+1} 0 R >>".encode())
        objs.append(f"<< /Length {len(commands)} >>\nstream\n".encode()+commands+b"\nendstream")
    objs[1]=(f"<< /Type /Pages /Count {len(pages)} /Kids ["+" ".join(str(i)+" 0 R" for i in pages)+"] >>").encode()
    parts=[b'%PDF-1.4\n%\xff\xff\xff\xff\n'];offsets=[]
    for k,o in enumerate(objs,1):
        offsets.append(sum(map(len,parts)));parts.append(str(k).encode()+b' 0 obj\n'+o+b'\nendobj\n')
    off=sum(map(len,parts));parts.append(f"xref\n0 {len(objs)+1}\n0000000000 65535 f \n".encode())
    parts.extend(f"{n:010d} 00000 n \n".encode() for n in offsets)
    parts.append(f"trailer\n<< /Size {len(objs)+1} /Root 1 0 R >>\nstartxref\n{off}\n%%EOF\n".encode())
    path.write_bytes(b''.join(parts))


class ComparatorTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp=tempfile.TemporaryDirectory()
        cls.d=Path(cls.temp.name); cls.base=cls.d/'base.pdf';cls.target=cls.d/'other.pdf'; cls.out=cls.d/'result.html';cls.js=cls.d/'result.json'
        fixed=line(38,205,"Fixed label"); wrapped=fixed+line(38,140,"Quarterly delivery report")
        ctl=line(20,150,"Same page <script> & harmless")
        img=b"0.22 0.46 0.72 rg 44 65 190 75 re f\n"
        extra=line(12,45,"Only in target")
        pdf(cls.base,[(400,225,wrapped),(400,225,ctl),(400,225,img),(400,225,img),(400,225,line(68,100,"Moved")),
                      (400,225,line(20,100,"At edge")),(400,225,line(38,150,"A normal PDF line")),(400,225,line(20,160,"Nine tokens here"))])
        pdf(cls.target,[(400,225,fixed+line(38,140,"Quarterly delivery")+line(38,115,"report")),(400,225,ctl),(400,225,img),
                       (400,225,b"0.82 0.22 0.34 rg 44 65 190 75 re f\n"),(400,225,line(104,88,"Moved")),
                       (400,225,line(1,100,"At edge")),(400,225,img),(420,225,line(20,160,"Nine tokens")),(400,225,extra)])
        res=subprocess.run([sys.executable,str(ROOT/'compare_render.py'),str(cls.base),str(cls.target),str(cls.out),'--json',str(cls.js),'--thumb-size','580'],
                           stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,timeout=100,check=False)
        assert res.returncode==0,res.stdout
        cls.data=json.loads(cls.js.read_text(encoding='utf-8'));cls.rows=cls.data['pages']; cls.html=cls.out.read_text(encoding='utf-8')
    @classmethod
    def tearDownClass(cls): cls.temp.cleanup()
    def test_reflow(self):
        p=self.rows[0]; self.assertEqual(p['level'],2); self.assertEqual(p['metrics']['newBreaks'],1)
        self.assertIn('line_break',{i['kind'] for i in p['findings']})
    def test_identical_text(self):
        p=self.rows[1]; self.assertEqual(p['level'],0);self.assertEqual(p['metrics']['pixelChangedPercent'],0.0)
    def test_absent_text(self):
        p=self.rows[2];self.assertEqual(p['level'],0);self.assertEqual(p['metrics']['textStatus'],'absent_both')
        p=self.rows[3];self.assertEqual(p['level'],1);self.assertEqual(p['metrics']['textStatus'],'absent_both')
        p=self.rows[6];self.assertEqual(p['level'],1);self.assertEqual(p['metrics']['textStatus'],'absent_one')
    def test_positions_and_edges(self):
        self.assertEqual(self.rows[4]['level'],2);self.assertEqual(self.rows[4]['metrics']['movedLines'],1)
        self.assertEqual(self.rows[5]['metrics']['nearEdgeLines'],1)
    def test_size_and_missing_chars(self):
        p=self.rows[7];self.assertEqual(p['level'],3);self.assertEqual(p['metrics']['unmatchedBaseCharCount'],4)
        self.assertEqual(p['metrics']['newBreaks'],0)
    def test_page_count_and_rank(self):
        self.assertEqual((self.data['basePages'],self.data['targetPages']),(8,9));self.assertEqual(self.rows[-1]['metrics']['textStatus'],'page_unmatched')
        self.assertEqual(self.rows[-1]['level'],3); r=self.data['rankedPages'];self.assertLess(r.index(1),r.index(2))
    def test_self_contained_html(self):
        self.assertIn("data:image/png;base64,",self.html);self.assertNotIn("https://",self.html);self.assertIn('id="report-data"',self.html)
        self.assertNotIn('Same page <script>',self.html)
    def test_protected_input(self):
        with self.assertRaises(ValueError):compare.difference(self.base,self.target,self.base)
    def test_limit_explicit(self):
        with self.assertRaisesRegex(ValueError,'没有生成部分报告'):compare.read_pages(self.base,2)
    def test_antialias_noise(self):
        a=compare.Image.new("RGB",(40,60),(245,245,245));b=compare.Image.new("RGB",a.size,(238,239,241))
        self.assertEqual(compare.diff_image(a,b)[0],0)


if __name__=='__main__':unittest.main()
