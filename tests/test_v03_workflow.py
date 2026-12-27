"""Portable structural and independent format checks, not COM execution."""
from pathlib import Path
import io, re, unittest
import ezdxf
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parents[1]
SOURCE=(ROOT/"src/CadLayoutManager.bas").read_text()
def proc(name):
    match=re.search(r"(?ms)^(?:Public|Private) (?:Sub|Function) "+name+r"\b.*?^End (?:Sub|Function)\s*$",SOURCE)
    if not match: raise AssertionError(f"Missing {name}")
    return match.group(0)

class V03Checks(unittest.TestCase):
    def test_native_publish_no_python(self):
        body=proc("PublishSelected")
        for marker in ('"Type=6"','"PromptForDwfName=FALSE"','"OriginalSheetPath="','"Layout="','"DWG="',
                       'host.SendCommand','_.-PUBLISH','"SUBMITTED"','If Not doc.Saved','JobFolder(OutputFolder()'):
            self.assertIn(marker,body)
        self.assertIn('For r = FIRST_ROW To LastRow(s)',body)
        self.assertIn('WriteAnsiChecked dsd, content',body)
        self.assertIn("vl-catch-all-apply",body)
        self.assertIn('setvar ""FILEDIA"" fd',body)
        self.assertNotIn('RowStatus s, r, "PUBLISH", "OK"',body)
    def test_staged_replacement(self):
        body=proc("ReplaceFrame")
        self.assertLess(body.index('Set newBlock = l.Block.InsertBlock'),body.index('CopyMatchingAttributes'))
        self.assertLess(body.index('CopyMatchingAttributes'),body.rindex('oldBlock.Delete'))
        self.assertIn('If Not newBlock Is Nothing And Not oldRemoved Then newBlock.Delete',body)
        self.assertIn('f.CopyFile source, dest, False',proc("StagedFrameSource"))
        self.assertIn('Set RowFrame = MarkBlock(l, name)',proc("RowFrame"))
    def test_selected_tab_and_modify_guards(self):
        runner=proc("RunSelected")
        self.assertIn('If Not d.Saved Or d.ReadOnly Then',runner)
        self.assertIn('BackupDoc d, path',runner)
        self.assertIn('Deletion must leave at least one paper layout',runner)
        self.assertIn('Old layout selected twice',runner)
        sorter=proc("SortSelectedTabs")
        self.assertIn('names(i) = orig(i)',sorter)
        self.assertIn('If l.TabOrder <> i Then Err.Raise',sorter)
        picker=proc("CaptureRectangle")
        self.assertLess(picker.index('b = doc.Utility.GetPoint'),picker.index('s.Cells(r, 13).Value2 = Application.Min'))
        self.assertIn('Select exactly one row',proc("AdoptViewport"))
        self.assertIn('For r = FIRST_ROW To LastRow(s)',proc("PickModelRect"))
        self.assertIn('vp.StandardScale = acVpCustomScale',proc("AddViewport"))
        self.assertIn('vp.CustomScale = factor / den',proc("AddViewport"))
        self.assertIn('l.CopyFrom pc',proc("ConfigurePdfPage"))
    def test_demo_only_saveas(self):
        self.assertTrue(SOURCE.isascii())
        writes=re.findall(r"(?im)^.*?\b(\w+)\.SaveAs\b.*$",SOURCE)
        self.assertEqual(writes,["demoDoc","demoDoc","demoDoc"])
        d=proc("CreateDemoDWGs")
        self.assertLess(d.index('Config("DEMO_MODE") <> "Y"'),d.index('demoDoc.SaveAs file'))
        self.assertIn('Set demoDoc = app.Documents.Add',d)
        self.assertIn('JobFolder(OutputFolder()',d)
        self.assertIn('If ExistsFile(file) Then Err.Raise',d)
        qa=proc("RunDemoAcceptance")
        self.assertLess(qa.index('Config("DEMO_MODE") <> "Y"'),qa.index('demoDoc.SaveAs path'))
        self.assertIn('Set demoDoc = app.Documents.Add',qa)
    def test_dxf_samples_and_r12_attdef_format(self):
        for paper,(w,h) in {"A1":(841,594),"A2":(594,420),"A3":(420,297),"A4":(297,210)}.items():
            doc=ezdxf.readfile(ROOT/"samples"/"titleblocks"/f"CLM_TITLE_{paper}.dxf")
            self.assertEqual(doc.units,4)
            self.assertFalse(doc.audit().errors)
            ms=doc.modelspace()
            self.assertEqual({a.dxf.tag for a in ms.query("ATTDEF")},{"PROJECT","NUMBER","TITLE","SCALE","PAPER","REV","DATE","DESIGNER"})
            self.assertEqual(tuple(list(ms.query("LWPOLYLINE"))[0].get_points("xy")[2]),(w-10,h-10))
        pair=lambda c,v:f"{c}\r\n{v}\r\n"
        parts=[(0,"SECTION"),(2,"HEADER"),(9,"$ACADVER"),(1,"AC1009"),(0,"ENDSEC"),(0,"SECTION"),(2,"ENTITIES")]
        for i,tag in enumerate(("CHECKER","CUSTOM_1")):
            parts.extend([(0,"ATTDEF"),(8,"0"),(10,"0"),(20,str(-8*i)),(30,"0"),(40,"3.5"),(1,tag),(2,tag),(3,tag),(70,"0")])
        parts.extend([(0,"ENDSEC"),(0,"EOF")])
        doc=ezdxf.read(io.StringIO("".join(pair(c,v) for c,v in parts),newline=None))
        self.assertEqual([a.dxf.tag for a in doc.modelspace().query("ATTDEF")],["CHECKER","CUSTOM_1"])
        self.assertIn('DxfPair(0, "ATTDEF")',proc("GenerateAttdefKit"))
    def test_advanced_config_fields_and_controls(self):
        for file in (ROOT/"workbooks").glob("*.xlsm"):
            wb=load_workbook(file,keep_vba=True)
            cfg={r[0].value:r[1].value for r in wb["Config"].iter_rows(min_row=4,max_col=2) if r[0].value}
            for paper in ("A1","A2","A3","A4"):
                self.assertIn("TEMPLATE_"+paper,cfg);self.assertIn("PAGE_"+paper,cfg)
            self.assertEqual(cfg["PUBLISH_NAME"],"DrawingSet")
            self.assertEqual(cfg["PDF_PATTERN"],"{NUMBER}")
            self.assertEqual(cfg["DEMO_MODE"],"Y" if "演示" in file.name else "N")
            self.assertEqual(wb["Sheets"]["AF4"].value,"受管视口句柄")
            self.assertEqual(wb["Sheets"]["AD4"].value,"图框模式")
            self.assertEqual(wb["Config"]["A40"].value,"审核人")
            self.assertTrue(any(row[1].value=="COL:AA" for row in wb["Config"].iter_rows(min_col=4,max_col=5,min_row=4)))
            wb.close()
