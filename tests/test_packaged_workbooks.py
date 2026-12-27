from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import re
import unittest
from openpyxl import load_workbook
from oletools.olevba import VBA_Parser
from pyopenvba import ExcelFile

ROOT=Path(__file__).resolve().parents[1]
FILES={"实务版":ROOT/"workbooks"/"CAD-Layout-Manager-实务版.xlsm",
       "演示版":ROOT/"workbooks"/"CAD-Layout-Manager-演示版.xlsm"}
SOURCE=(ROOT/"src"/"CadLayoutManager.bas").read_text(encoding="utf-8")
ACTIONS=["ChooseDefaultDWG","OpenSelectedDWGs","ImportLayouts","SelectAllRows","ClearAllRows",
         "PreviewSelection","CreateLayouts","UpdateAttributes","ExportPDF","PublishPDF","ApplyPages","PickModelRect","CreateViewports",
         "SortTabs","RenameLayouts","ReloadFrames","DeleteLayouts","GenerateLayoutNames","SortRegister","ResetRegister",
         "ImportProjectInfo","AddAttributeTag","DeleteAttributeTag","GenerateAttdefKit","CreateDemoDWGs","SelfTest","RenumberRegister","SyncSelectedLayouts","AdoptViewport","VerifyPublish","RunDemoAcceptance"]
CAPTIONS=["选择图纸","打开图纸","读取 CAD","全选","取消全选","执行预检","创建布局","更新图框","分张 PDF",
          "合并 PDF","批量页面设置","选取模型区域","创建视口","布局排序","布局改名","重载图框","删除布局","生成布局名",
          "台账排序","清空台账","导入项目资料","添加属性标签","移除属性标签","生成属性 DXF","生成演示 DWG","VBA 自检","顺序编号","同步图纸","接管视口","核验 PDF","原生自动验收"]
VML_NS={"x":"urn:schemas-microsoft-com:office:excel"}
def normalized(s):return s.replace("\r\n","\n").strip()
def config(wb):return {r[0].value:r[1].value for r in wb["Config"].iter_rows(min_row=4,max_col=2) if r[0].value}

class PackagedWorkbookTests(unittest.TestCase):
    def test_ooxml_and_vba(self):
        for label,path in FILES.items():
            with self.subTest(label=label):
                with ZipFile(path) as z:
                    self.assertIsNone(z.testzip())
                    self.assertIn("xl/vbaProject.bin",z.namelist())
                    self.assertTrue(z.read("xl/vbaProject.bin").startswith(bytes.fromhex("D0CF11E0A1B11AE1")))
                    self.assertIn(b"application/vnd.ms-excel.sheet.macroEnabled.main+xml",z.read("[Content_Types].xml"))
                    self.assertIn(b"relationships/vbaProject",z.read("xl/_rels/workbook.xml.rels"))
                    self.assertNotIn("xl/vbaProjectSignature.bin",z.namelist())
                    self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                with ExcelFile(path) as f:
                    self.assertFalse(f.validate())
                    self.assertEqual(f.module_names(),["ThisWorkbook","Sheet1","Sheet2","Sheet3","Sheet4","Sheet5","CadLayoutManager"])
                    self.assertEqual(normalized(f.get_module("CadLayoutManager")),normalized(SOURCE))
                    for name in ("ThisWorkbook","Sheet1","Sheet2","Sheet3","Sheet4","Sheet5"):
                        self.assertTrue(all(l.startswith("Attribute") for l in f.get_module(name).splitlines() if l.strip()))
    def test_independent_extraction(self):
        for label,path in FILES.items():
            with self.subTest(label=label):
                p=VBA_Parser(str(path))
                try:
                    macros={f:code for _,_,f,code in p.extract_macros()}
                    self.assertEqual(normalized(macros["CadLayoutManager.bas"]),normalized(SOURCE))
                    self.assertEqual(set(macros),{"ThisWorkbook.cls","Sheet1.cls","Sheet2.cls","Sheet3.cls","Sheet4.cls","Sheet5.cls","CadLayoutManager.bas"})
                    self.assertNotRegex(SOURCE,r"(?im)^\s*(?:Public |Private )?Sub\s+(Workbook_Open|Auto_Open)\b")
                finally:p.close()
    def test_button_bindings(self):
        for label,path in FILES.items():
            with self.subTest(label=label), ZipFile(path) as z:
                data=z.read("xl/drawings/vmlDrawing1.vml").decode("utf-8")
                root=ET.fromstring(data)
                self.assertEqual([x.text for x in root.findall(".//x:FmlaMacro",VML_NS)],["[0]!"+a for a in ACTIONS])
                for caption in CAPTIONS:self.assertIn(caption,data)
                for action in ACTIONS:self.assertRegex(SOURCE,r"(?m)^Public Sub "+action+r"\(\)")
    def test_blank_and_demo_configuration(self):
        for label,p in FILES.items():
            with self.subTest(label=label):
                wb=load_workbook(p,keep_vba=True)
                self.assertEqual(wb.sheetnames,["Sheets","Config","Log","Help","Publish"])
                self.assertEqual(wb.active.title,"Sheets")
                self.assertEqual(wb["Sheets"].freeze_panes,"C5")
                self.assertEqual(config(wb)["PREBUILT_BUTTONS"],"Y")
                self.assertEqual(len(wb["Sheets"].data_validations.dataValidation),6)
                if label=="实务版":
                    self.assertIsNone(config(wb)["DEFAULT_DWG"])
                    self.assertIsNone(config(wb)["PROJECT_DEFAULT"])
                    self.assertTrue(all(wb["Sheets"].cell(r,c).value is None for r in range(5,205) for c in range(1,33)))
                else:
                    self.assertEqual(config(wb)["DEFAULT_DWG"],"../samples/demo.dwg")
                    self.assertEqual(config(wb)["PROJECT_DEFAULT"],"虚构示例项目")
                    self.assertEqual(wb["Sheets"]["A5"].value,"N")
                    self.assertEqual(wb["Sheets"]["A6"].value,"N")
                    self.assertEqual(wb["Sheets"]["C5"].value,"A-01")
                    self.assertEqual(wb["Sheets"]["C6"].value,"A-02")
                wb.close()
    def test_vba_guards(self):
        self.assertIn('If Len(raw) = 0 Then raw = Config("DEFAULT_DWG")',SOURCE)
        self.assertIn('CommonValue(s.Cells(r, 9).Value2, "PROJECT_DEFAULT", RowCommonMode(s, r))',SOURCE)
        self.assertIn('ElseIf Not updating Or Len(value) > 0 Then',SOURCE)
        self.assertIn('targets.Exists(doc.FullName)',SOURCE)
        self.assertIn('If IsCadWrite(action) Then',SOURCE)
        self.assertIn('f.CopyFile p, dest, False',SOURCE)
        self.assertNotRegex(SOURCE,r"(?i)\bdoc\.Save(?:As)?\b")
        self.assertNotIn('http://',SOURCE)
        self.assertNotIn('https://',SOURCE)
        self.assertNotIn('Shell(',SOURCE)
