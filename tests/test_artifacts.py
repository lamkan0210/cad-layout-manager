from pathlib import Path
import re
import sys
import ezdxf
from openpyxl import load_workbook
import tempfile
import unittest
from pypdf import PdfReader, PdfWriter
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"tools"))
from merge_pdf import merge

def test_workbook():
    w=load_workbook(ROOT/"CAD图纸台账.xlsx")
    assert w.sheetnames==["Help","Sheets","Config","Log"]
    s=w["Sheets"]
    assert s["A5"].value==s["A6"].value=="N"
    assert s["C5"].value=="A-01" and s["C6"].value=="A-02"
    assert s["E5"].value=="1:100"
    assert s["Q4"].value=="状态"
    assert s["S4"].value=="更新时间"
    assert s.freeze_panes=="E5"
    assert len(s.data_validations.dataValidation)==2
    assert w["Config"]["A4"].value=="PDF_DIR"
    assert w["Log"]["E3"].value=="详细信息"

def test_sample_matches_viewport():
    w=load_workbook(ROOT/"CAD图纸台账.xlsx")
    s=w["Sheets"]
    doc=ezdxf.readfile(ROOT/"samples/demo.dxf")
    assert doc.units==4
    polys=list(doc.modelspace().query("LWPOLYLINE"))
    assert len(polys)==2
    for row,poly in zip((5,6),polys):
        coords=list(poly.get_points("xy"))
        expected=[s.cell(row,c).value for c in range(13,17)]
        assert [min(x for x,y in coords),min(y for x,y in coords),max(x for x,y in coords),max(y for x,y in coords)]==expected
        den=int(s.cell(row,5).value.split(":")[1])
        paper={"A3":(420,297),"A4":(297,210)}[s.cell(row,6).value]
        assert (expected[2]-expected[0])/den <= paper[0]-24
        assert (expected[3]-expected[1])/den <= paper[1]-64

def test_vba_source_invariants():
    src=(ROOT/"src/CadLayoutManager.bas").read_text()
    starts=re.findall(r"^(?:Public|Private) (Sub|Function) (\w+)",src,re.M)
    ends=re.findall(r"^End (Sub|Function)\s*$",src,re.M)
    assert len(starts)==len(ends), "Unbalanced procedure declarations"
    assert len({n.lower() for _,n in starts})==len(starts)
    for macro in ("PreviewSelection","CreateLayouts","UpdateAttributes","ExportPDF","ImportLayouts","InstallButtons"):
        assert re.search(r"Public Sub "+macro+r"\(\)",src)
    for bad in ("Workbook_Open","Auto_Open","Shell(","XMLHTTP","WinHttp"):
        assert bad.lower() not in src.lower()
    assert not re.search(r"(?i)\bdoc\.Save(?:As)?\b",src)
    assert "f.CopyFile p, dest, False" in src
    assert "If bad > 0 Then" in src
    assert "If Not backed.Exists(p) Then" in src
    assert "doc.StartUndoMark" in src
    assert "doc.EndUndoMark" in src
    assert max(map(len,src.splitlines()))<1023

def blank_pdf(path,width,height):
    w=PdfWriter(); w.add_blank_page(width=width,height=height)
    with path.open("wb") as f:w.write(f)
    w.close()

def test_merge_mixed_paper_and_order(tmp_path):
    a,b,out=[tmp_path/x for x in ("a.pdf","b.pdf","out.pdf")]
    blank_pdf(a,420,297); blank_pdf(b,297,210)
    merge([b,a],out)
    pages=PdfReader(out).pages
    assert len(pages)==2
    assert float(pages[0].mediabox.width)==297
    assert float(pages[1].mediabox.width)==420
    before=out.read_bytes()
    with unittest.TestCase().assertRaises(FileExistsError): merge([a,b],out)
    assert out.read_bytes()==before

def test_merge_rejects_duplicate_and_missing(tmp_path):
    a=tmp_path/"a.pdf";out=tmp_path/"out.pdf"
    blank_pdf(a,420,297)
    with unittest.TestCase().assertRaises(ValueError): merge([a,a],out)
    with unittest.TestCase().assertRaises(FileNotFoundError): merge([a,tmp_path/"missing.pdf"],out)
    assert not out.exists()

class ArtifactTests(unittest.TestCase):
    def test_workbook(self): test_workbook()
    def test_sample_matches_viewport(self): test_sample_matches_viewport()
    def test_vba_source_invariants(self): test_vba_source_invariants()
    def test_merge_mixed_paper_and_order(self):
        with tempfile.TemporaryDirectory() as d: test_merge_mixed_paper_and_order(Path(d))
    def test_merge_rejects_duplicate_and_missing(self):
        with tempfile.TemporaryDirectory() as d: test_merge_rejects_duplicate_and_missing(Path(d))
if __name__ == "__main__": unittest.main()
