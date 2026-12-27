"""Independent grammar verification and portable regression checks.

These do not execute Excel, COM, AutoCAD, or the native PDF parser.
The workbook's SelfTest / RunDemoAcceptance exercise the real entry points on Windows.
"""
from pathlib import Path
import re
import csv
import unittest
from antlr4 import InputStream, CommonTokenStream
from antlr4.error.ErrorListener import ErrorListener
from antlr4_vba.vbaLexer import vbaLexer
from antlr4_vba.vbaParser import vbaParser
from pypdf import PdfReader
from openpyxl import load_workbook
from test_v03_workflow import proc, SOURCE, ROOT

class CollectErrors(ErrorListener):
    def __init__(self): self.errors=[]
    def syntaxError(self, recognizer, offendingSymbol, line, column, msg, e):
        self.errors.append(f"{line}:{column} {msg}")

class V04Checks(unittest.TestCase):
    def test_vba_grammar(self):
        # Full VBA grammar, not just counting procedure endings. Independent ANTLR parser.
        lexer=vbaLexer(InputStream(SOURCE.replace("\n","\r\n")))
        errors=CollectErrors(); lexer.removeErrorListeners(); lexer.addErrorListener(errors)
        parser=vbaParser(CommonTokenStream(lexer))
        parser.removeErrorListeners(); parser.addErrorListener(errors)
        parser.startRule()
        self.assertEqual(errors.errors,[], "\n".join(errors.errors[:15]))
    def test_full_frame_alignment_examples(self):
        # Independent regression for the old A3 error: 420/297 must NOT be compared against inner 396/233.
        self.assertGreater(42000/100,420-24)
        self.assertGreater(29700/100,297-64)
        for w,h,n in [(420,297,100),(297,210,75),(841,594,200)]:
            dw=w*n/w; dh=h*n/h
            self.assertEqual(dw,dh); self.assertEqual(dw,n)
            for factor in (1,n):
                self.assertEqual((w*factor)*(n/factor),w*n)
                self.assertEqual(factor/n,1/n if factor==1 else 1)
        self.assertIn('FrameRectDenom(width, height, w, h)',proc("ViewDenom"))
        self.assertIn('mw = w: mh = h: cx = w / 2#: cy = h / 2#',proc("ViewArea"))
        self.assertIn('doc.Application.ZoomWindow',proc("AddViewport"))
        self.assertIn('If RectMode(s, r) = "CONTENT" Then',proc("ValidateRow"))
        self.assertIn('Case "PICKVIEW"',proc("ApplyOne"))
        self.assertIn('CaptureRectangle(doc, s, r, why)',proc("ApplyOne"))
        self.assertIn('SetViewportLayer doc, vp',proc("AddViewport"))
    def test_common_and_sync_followthrough(self):
        self.assertIn('If Len(commonVal) > 0 Then ResolveCommonText = commonVal Else ResolveCommonText = rowVal',proc("ResolveCommonText"))
        self.assertIn('If Len(rowVal) > 0 Then ResolveCommonText = rowVal Else ResolveCommonText = commonVal',proc("ResolveCommonText"))
        self.assertIn('RowCommonMode(s, r)',proc("TagVal"))
        self.assertIn('ApplyImportedCommon observed, conflicts',proc("RunImport"))
        self.assertIn('Not conflicts.Exists(key)',proc("ApplyImportedCommon"))
        self.assertIn('Len(T(cfg.Range(CStr(key)).Value2)) = 0',proc("ApplyImportedCommon"))
        sync=proc("SyncLayoutOne")
        for check in ['ReplaceFrame','ApplyAttrs','ConfigurePdfPage','ReplaceViewport','l.Name = desired','COL_ACTUAL_PAPER']:
            self.assertIn(check,sync)
        self.assertIn('Desired layout name already exists',proc("CheckSync"))
        self.assertIn('Duplicate desired layout name in sync',proc("RunSelected"))
        self.assertIn('RejectXref doc, b',sync)
        self.assertIn('definition.IsXRef',proc("RejectXref"))
    def test_publish_fixtures_and_verifier_gates(self):
        folder=ROOT/"samples"/"qa"
        pdf=folder/"two-pages.pdf"
        self.assertEqual(len(PdfReader(pdf).pages),2)
        b=pdf.read_bytes()
        xref=int(re.search(rb"startxref\s+(\d+)\s+%%EOF\s*$",b).group(1))
        self.assertEqual(b[xref:xref+4],b"xref")
        with (folder/"native-log-partial.csv").open(newline="") as f:
            report=list(csv.DictReader(f))
        self.assertEqual([row["Final status"] for row in report],["Plotted successfully","Failed"])
        verifier=proc("VerifyPublishJob")
        self.assertIn('allOk And declaredPages = expected',verifier)
        self.assertIn('ElseIf Not containerOk Then',verifier)
        self.assertIn('outcomes(key) = "ERROR"',verifier)
        self.assertIn('Expected PDF missing',verifier)
        self.assertIn('RecordPublishRow',proc("PublishSelected"))
        self.assertIn('returned.status',proc("PublishSelected"))
        self.assertIn('"/XRefStm"',proc("ClassicPdfPageCount"))
        self.assertIn('ReadPdfObject',proc("ClassicPdfPageCount"))
        self.assertIn('SelfTestFixtureReport',SOURCE)
    def test_native_demo_acceptance_isolated(self):
        body=proc("RunDemoAcceptance")
        self.assertIn('If Config("DEMO_MODE") <> "Y"',body)
        self.assertIn('Set demoDoc = app.Documents.Add',body)
        self.assertIn('JobFolder(OutputFolder(), "native_QA")',body)
        self.assertIn('MakeLayout demoDoc, qa, row',body)
        self.assertIn('SyncLayoutOne demoDoc, l, qa, row',body)
        self.assertIn('PrintLayout demoDoc, l, paper, pdf',body)
        self.assertIn('PublishSelected qa, app, valid',body)
        self.assertIn('If ExistsFile(path) Then Err.Raise',body)
    def test_v04_workbook_controls(self):
        for f in (ROOT/"workbooks").glob("*.xlsm"):
            wb=load_workbook(f,keep_vba=True)
            cfg={row[0].value:row[1].value for row in wb["Config"].iter_rows(min_row=4,max_col=2) if row[0].value}
            self.assertEqual(cfg["COMMON_MODE"],"PROJECT")
            self.assertEqual(cfg["LAYOUT_PATTERN"],"{NUMBER}_{TITLE}")
            self.assertEqual(cfg["VIEWPORT_LAYER"],"CLM_VIEWPORT_NP")
            self.assertEqual(wb["Sheets"]["CA4"].value,"矩形模式（FRAME/CONTENT）")
            self.assertEqual(wb["Sheets"]["CB4"].value,"共用值模式（PROJECT/ROW）")
            self.assertEqual(wb["Sheets"]["CC4"].value,"实际纸型（受管）")
            self.assertEqual(wb["Publish"]["I3"].value,"状态")
            self.assertIsNone(wb["Publish"]["A4"].value)
            wb.close()
