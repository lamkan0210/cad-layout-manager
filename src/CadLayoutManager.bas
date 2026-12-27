Attribute VB_Name = "CadLayoutManager"
Option Explicit

' Original implementation. Late binding: no AutoCAD type library reference required.
' Entry points operate only on explicitly selected rows. No auto-run or network calls.
Private Const SHEETS_NAME As String = "Sheets"
Private Const CONFIG_NAME As String = "Config"
Private Const LOG_NAME As String = "Log"
Private Const FIRST_ROW As Long = 5
Private Const MAX_ROWS As Long = 10000
Private Const B_MARK As String = "CLM_TITLE"
Private Const acLayout As Long = 5
Private Const acMillimeters As Long = 1
Private Const ac0degrees As Long = 0

Public Sub PreviewSelection()
    RunSelected "PREVIEW"
End Sub

Public Sub CreateLayouts()
    RunSelected "CREATE"
End Sub

Public Sub UpdateAttributes()
    RunSelected "UPDATE"
End Sub

Public Sub ExportPDF()
    RunSelected "PDF"
End Sub

Public Sub ImportLayouts()
    RunImport
End Sub

Private Function WS(ByVal n As String) As Worksheet
    Set WS = ThisWorkbook.Worksheets(n)
End Function

Private Function T(ByVal value As Variant) As String
    If IsError(value) Then Err.Raise 5, , "Invalid cell value"
    If IsNull(value) Or IsEmpty(value) Then Exit Function
    T = Trim$(CStr(value))
End Function

Private Function Config(ByVal key As String, Optional ByVal def As String = "") As String
    Dim sh As Worksheet, r As Long
    Set sh = WS(CONFIG_NAME)
    For r = 4 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
        If StrComp(T(sh.Cells(r, 1).Value2), key, vbTextCompare) = 0 Then
            Config = T(sh.Cells(r, 2).Value2)
            If Len(Config) = 0 Then Config = def
            Exit Function
        End If
    Next
    Config = def
End Function

Private Function Selected(ByVal v As Variant) As Boolean
    Dim s As String
    s = UCase$(T(v))
    Selected = (s = "Y" Or s = "1" Or s = "TRUE" Or s = "X")
End Function

Private Function FS() As Object
    Set FS = CreateObject("Scripting.FileSystemObject")
End Function

Private Function ExistsFile(ByVal path As String) As Boolean
    Dim f As Object
    Set f = FS()
    ExistsFile = f.FileExists(path)
End Function

Private Function JoinPath(ByVal folder As String, ByVal name As String) As String
    Dim f As Object
    Set f = FS()
    JoinPath = f.BuildPath(folder, name)
End Function

Private Function RowDwg(ByVal s As Worksheet, ByVal r As Long) As String
    Dim raw As String
    raw = T(s.Cells(r, 2).Value2)
    If Len(raw) = 0 Then raw = Config("DEFAULT_DWG")
    RowDwg = ResolvePath(raw)
End Function

Private Function CommonValue(ByVal v As Variant, ByVal key As String) As String
    Dim value As String
    value = T(v)
    If Len(value) = 0 Then value = Config(key)
    CommonValue = value
End Function

Private Function ResolvePath(ByVal p As String) As String
    If Len(p) = 0 Then Exit Function
    If Len(ThisWorkbook.Path) = 0 Then Err.Raise 5, , "Save the workbook first"
    If InStr(1, ThisWorkbook.Path, "://", vbTextCompare) > 0 Then Err.Raise 5, , "Use a locally synced workbook folder, not a web URL"
    Dim f As Object
    Set f = FS()
    If Mid$(p, 2, 1) <> ":" And Left$(p, 2) <> "\\" Then p = f.BuildPath(ThisWorkbook.Path, p)
    ResolvePath = f.GetAbsolutePathName(p)
End Function

Private Function SafeName(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    If Len(s) = 0 Or Len(s) > 128 Or s = "." Or s = ".." Then Exit Function
    If Right$(s, 1) = "." Or Right$(s, 1) = " " Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(1, "<>:""/\|?*;=,", ch, vbBinaryCompare) > 0 Or AscW(ch) >= 0 And AscW(ch) < 32 Then Exit Function
    Next
    Dim stem As String, pieces As Variant
    pieces = Split(s, ".")
    stem = UCase$(pieces(0))
    If stem = "CON" Or stem = "PRN" Or stem = "AUX" Or stem = "NUL" Then Exit Function
    If Len(stem) = 4 Then
        If (Left$(stem, 3) = "COM" Or Left$(stem, 3) = "LPT") And IsNumeric(Right$(stem, 1)) Then Exit Function
    End If
    SafeName = True
End Function

Private Function CadApp() As Object
    On Error Resume Next
    Set CadApp = GetObject(, "AutoCAD.Application")
    On Error GoTo 0
    If CadApp Is Nothing Then Err.Raise 5, , "Start Windows AutoCAD first"
End Function

Private Function GetOpenDoc(ByVal app As Object, ByVal path As String) As Object
    Dim d As Object
    For Each d In app.Documents
        If StrComp(d.FullName, path, vbTextCompare) = 0 Then
            Set GetOpenDoc = d
            Exit Function
        End If
    Next
    Err.Raise 5, , "DWG must already be open in AutoCAD: " & path
End Function

Private Function FindLayout(ByVal d As Object, ByVal name As String) As Object
    Dim l As Object
    For Each l In d.Layouts
        If StrComp(l.Name, name, vbTextCompare) = 0 Then
            Set FindLayout = l
            Exit Function
        End If
    Next
End Function

Private Function MarkBlock(ByVal l As Object, ByVal name As String) As Object
    Dim e As Object, nm As String
    For Each e In l.Block
        If e.ObjectName = "AcDbBlockReference" Then
            nm = e.Name
            On Error Resume Next
            nm = e.EffectiveName
            On Error GoTo 0
            If StrComp(nm, name, vbTextCompare) = 0 Then
                If Not MarkBlock Is Nothing Then Err.Raise 5, , "More than one matching title block: " & l.Name
                Set MarkBlock = e
            End If
        End If
    Next
End Function

Private Function NumberVal(ByVal v As Variant, ByVal field As String) As Double
    If Len(T(v)) = 0 Or Not IsNumeric(v) Then Err.Raise 5, , "Invalid numeric field: " & field
    NumberVal = CDbl(v)
End Function

Private Function ScaleDenom(ByVal s As String) As Double
    Dim a As Variant
    a = Split(s, ":")
    If UBound(a) <> 1 Then Err.Raise 5, , "Scale must use 1:N"
    If Not IsNumeric(a(0)) Or Not IsNumeric(a(1)) Then Err.Raise 5, , "Invalid scale"
    If CDbl(a(0)) <> 1 Or CDbl(a(1)) <= 0 Then Err.Raise 5, , "Scale must use 1:N"
    ScaleDenom = CDbl(a(1))
End Function

Private Sub PaperSize(ByVal paper As String, ByRef w As Double, ByRef h As Double)
    Select Case UCase$(paper)
    Case "A1": w = 841: h = 594
    Case "A2": w = 594: h = 420
    Case "A3": w = 420: h = 297
    Case "A4": w = 297: h = 210
    Case Else: Err.Raise 5, , "Paper must be A1, A2, A3 or A4"
    End Select
End Sub

Private Function Pt(ByVal x As Double, ByVal y As Double, Optional ByVal z As Double = 0) As Variant
    Dim a(0 To 2) As Double
    a(0) = x: a(1) = y: a(2) = z
    Pt = a
End Function

Private Function TagVal(ByVal s As Worksheet, ByVal r As Long, ByVal tag As String) As String
    Select Case UCase$(tag)
    Case "PROJECT": TagVal = CommonValue(s.Cells(r, 9).Value2, "PROJECT_DEFAULT")
    Case "NUMBER": TagVal = T(s.Cells(r, 3).Value2)
    Case "TITLE": TagVal = T(s.Cells(r, 4).Value2)
    Case "SCALE": TagVal = T(s.Cells(r, 5).Value2)
    Case "PAPER": TagVal = T(s.Cells(r, 6).Value2)
    Case "REV": TagVal = CommonValue(s.Cells(r, 10).Value2, "REV_DEFAULT")
    Case "DATE": TagVal = CommonValue(s.Cells(r, 11).Value2, "DATE_DEFAULT")
    Case "DESIGNER": TagVal = CommonValue(s.Cells(r, 12).Value2, "DESIGNER_DEFAULT")
    End Select
End Function

Private Function KnownTag(ByVal tag As String) As Boolean
    Select Case UCase$(tag)
    Case "PROJECT", "NUMBER", "TITLE", "SCALE", "PAPER", "REV", "DATE", "DESIGNER": KnownTag = True
    End Select
End Function

Private Function TagMap(ByVal actual As String) As String
    ' Map user's own block tags to semantic fields using Config!D:E.
    Dim sh As Worksheet, r As Long, a As String, b As String
    Set sh = WS(CONFIG_NAME)
    For r = 4 To sh.Cells(sh.Rows.Count, 4).End(xlUp).Row
        a = T(sh.Cells(r, 4).Value2): b = UCase$(T(sh.Cells(r, 5).Value2))
        If Len(a) > 0 And StrComp(a, actual, vbTextCompare) = 0 Then
            If Not KnownTag(b) Then Err.Raise 5, , "Invalid mapped field: " & b
            TagMap = b
            Exit Function
        End If
    Next
    If KnownTag(actual) Then TagMap = UCase$(actual)
End Function

Private Function AttrDict(ByVal b As Object) As Object
    Dim d As Object, a As Variant, x As Variant, key As String
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    If Not b.HasAttributes Then Err.Raise 5, , "Title block contains no editable attributes"
    a = b.GetAttributes
    For Each x In a
        key = TagMap(x.TagString)
        If Len(key) > 0 Then
            If d.Exists(key) Then Err.Raise 5, , "Duplicate mapped attribute: " & key
            d.Add key, x
        End If
    Next
    If Not d.Exists("NUMBER") Or Not d.Exists("TITLE") Then Err.Raise 5, , "NUMBER and TITLE required (check Config tag map)"
    Set AttrDict = d
End Function

Private Sub ApplyAttrs(ByVal b As Object, ByVal s As Worksheet, ByVal r As Long, Optional ByVal updating As Boolean = False)
    Dim d As Object, k As Variant, a As Object, value As String
    Set d = AttrDict(b)
    For Each k In d.Keys
        Set a = d(k)
        value = TagVal(s, r, CStr(k))
        If value = "!CLEAR" Then
            If CStr(k) = "NUMBER" Or CStr(k) = "TITLE" Or CStr(k) = "PAPER" Or CStr(k) = "SCALE" Then Err.Raise 5, , "Required field cannot be cleared"
            a.TextString = ""
            a.Update
        ElseIf Not updating Or Len(value) > 0 Then
            a.TextString = value
            a.Update
        End If
    Next
    b.Update
End Sub

Private Sub AddLine(ByVal b As Object, ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double)
    Dim e As Object
    Set e = b.AddLine(Pt(x1, y1), Pt(x2, y2))
End Sub

Private Sub AddLabel(ByVal b As Object, ByVal key As String, ByVal x As Double, ByVal y As Double)
    Dim a As Object
    ' Editable attributes, supplied with ASCII tags; Chinese values accepted through Excel/COM.
    Set a = b.AddAttribute(3.5, 0, key, Pt(x, y), key, key)
End Sub

Private Function BuiltinBlock(ByVal doc As Object, ByVal paper As String) As String
    Dim name As String, b As Object, w As Double, h As Double, x As Double
    PaperSize paper, w, h
    name = B_MARK & "_" & UCase$(paper)
    On Error Resume Next
    Set b = doc.Blocks.Item(name)
    On Error GoTo 0
    If Not b Is Nothing Then
        BuiltinBlock = name
        Exit Function
    End If
    Set b = doc.Blocks.Add(Pt(0, 0), name)
    AddLine b, 10, 10, w - 10, 10
    AddLine b, w - 10, 10, w - 10, h - 10
    AddLine b, w - 10, h - 10, 10, h - 10
    AddLine b, 10, h - 10, 10, 10
    x = w - 180
    AddLine b, x, 10, x, 45
    AddLine b, x, 45, w - 10, 45
    AddLine b, x, 32, w - 10, 32
    AddLine b, x, 21, w - 10, 21
    AddLabel b, "PROJECT", x + 3, 37
    AddLabel b, "TITLE", x + 3, 26
    AddLabel b, "NUMBER", x + 3, 14
    AddLabel b, "SCALE", x + 58, 14
    AddLabel b, "PAPER", x + 90, 14
    AddLabel b, "REV", x + 110, 14
    AddLabel b, "DATE", x + 100, 37
    AddLabel b, "DESIGNER", x + 100, 26
    BuiltinBlock = name
End Function

Private Function BlockForPaper(ByVal paper As String) As String
    BlockForPaper = Config("BLOCK_" & UCase$(paper), B_MARK & "_" & UCase$(paper))
End Function

Private Sub AddViewport(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long, ByVal w As Double, ByVal h As Double)
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, den As Double
    Dim vp As Object, mx As Double, my As Double, mw As Double, mh As Double
    ' Optional rectangle in model-space millimetres, supplied in columns M:P.
    If Len(T(s.Cells(r, 13).Value2)) = 0 And Len(T(s.Cells(r, 14).Value2)) = 0 And Len(T(s.Cells(r, 15).Value2)) = 0 And Len(T(s.Cells(r, 16).Value2)) = 0 Then Exit Sub
    x1 = NumberVal(s.Cells(r, 13).Value2, "X1")
    y1 = NumberVal(s.Cells(r, 14).Value2, "Y1")
    x2 = NumberVal(s.Cells(r, 15).Value2, "X2")
    y2 = NumberVal(s.Cells(r, 16).Value2, "Y2")
    den = ScaleDenom(T(s.Cells(r, 5).Value2))
    mw = w - 24: mh = h - 64
    If x2 <= x1 Or y2 <= y1 Then Err.Raise 5, , "Rectangle must have X2>X1, Y2>Y1"
    If (x2 - x1) / den > mw Or (y2 - y1) / den > mh Then Err.Raise 5, , "Model rectangle does not fit selected paper/scale"
    mx = (x1 + x2) / 2: my = (y1 + y2) / 2
    Set doc.ActiveLayout = l
    doc.ActiveSpace = 0
    doc.MSpace = False
    Set vp = doc.PaperSpace.AddPViewport(Pt(w / 2, (h + 40) / 2), mw, mh)
    vp.Display True
    ' ZoomCenter operates through active model-space viewport; height in model units.
    doc.MSpace = True
    Set doc.ActivePViewport = vp
    doc.Application.ZoomCenter Pt(mx, my), mh * den
    doc.MSpace = False
    vp.CustomScale = 1# / den
    vp.DisplayLocked = True
End Sub

Private Sub ConfigurePdfPage(ByVal l As Object, ByVal paper As String)
    Dim media As String, devices As Variant, i As Long, w As Double, h As Double, targetW As Double, targetH As Double
    Dim candidate As String, actual As String, prefer As String
    PaperSize paper, targetW, targetH
    prefer = Config("MEDIA_" & UCase$(paper))
    l.ConfigName = Config("PC3", "AutoCAD PDF (General Documentation).pc3")
    l.RefreshPlotDeviceInfo
    l.PaperUnits = acMillimeters
    If Len(prefer) > 0 Then
        l.CanonicalMediaName = prefer
        l.GetPaperSize w, h
        If Abs(w - targetW) > 1 Or Abs(h - targetH) > 1 Then Err.Raise 5, , "Configured media dimension/orientation mismatch"
    Else
        devices = l.GetCanonicalMediaNames
        For i = LBound(devices) To UBound(devices)
            candidate = CStr(devices(i))
            l.CanonicalMediaName = candidate
            l.GetPaperSize w, h
            If Abs(w - targetW) <= 1 And Abs(h - targetH) <= 1 Then
                actual = candidate
                Exit For
            End If
        Next
        If Len(actual) = 0 Then Err.Raise 5, , "Matching landscape PDF media not found; configure MEDIA_" & paper
        l.CanonicalMediaName = actual
    End If
    l.PlotRotation = ac0degrees
    l.PlotType = acLayout
    l.UseStandardScale = False
    l.SetCustomScale 1#, 1#
    If Len(Config("CTB")) > 0 Then l.StyleSheet = Config("CTB")
End Sub

Private Sub MakeLayout(ByVal doc As Object, ByVal s As Worksheet, ByVal r As Long)
    Dim l As Object, block As Object, bp As Object, ent As Object
    Dim name As String, paper As String, blockName As String, w As Double, h As Double, oldLayout As Object
    Dim errNo As Long, errText As String
    name = T(s.Cells(r, 7).Value2): paper = UCase$(T(s.Cells(r, 6).Value2))
    Set l = FindLayout(doc, name)
    If Not l Is Nothing Then Err.Raise 5, , "Layout already exists; use Update, not Create"
    PaperSize paper, w, h
    blockName = BlockForPaper(paper)
    If StrComp(blockName, B_MARK & "_" & paper, vbTextCompare) = 0 Then blockName = BuiltinBlock(doc, paper)
    ' Custom title block must already exist in the drawing as a block definition.
    Set bp = doc.Blocks.Item(blockName)
    Set oldLayout = doc.ActiveLayout
    On Error GoTo rollback
    Set l = doc.Layouts.Add(name)
    Set doc.ActiveLayout = l
    doc.ActiveSpace = 0
    doc.MSpace = False
    ' A newly created layout may contain a default viewport. Remove only those in this newly-created layout.
    Dim i As Long
    For i = l.Block.Count - 1 To 0 Step -1
        Set ent = l.Block.Item(i)
        If ent.ObjectName = "AcDbViewport" Then
            On Error Resume Next
            ent.Delete
            On Error GoTo rollback
        End If
    Next
    Set block = l.Block.InsertBlock(Pt(0, 0), blockName, 1#, 1#, 1#, 0#)
    ApplyAttrs block, s, r
    ConfigurePdfPage l, paper
    AddViewport doc, l, s, r, w, h
    doc.Regen 1
    Exit Sub
rollback:
    errNo = Err.Number: errText = Err.Description
    On Error Resume Next
    doc.MSpace = False
    Set doc.ActiveLayout = oldLayout
    If Not l Is Nothing Then l.Delete
    On Error GoTo 0
    Err.Raise errNo, , errText
End Sub

Private Function OutputFolder() As String
    Dim f As Object, p As String
    Set f = FS(): p = ResolvePath(Config("PDF_DIR", "output"))
    If Not f.FolderExists(p) Then f.CreateFolder p
    OutputFolder = p
End Function

Private Function UniqueFile(ByVal p As String) As String
    Dim f As Object, i As Long, base As String, ext As String, folder As String, q As String
    Set f = FS(): q = p
    base = f.GetBaseName(p): ext = f.GetExtensionName(p): folder = f.GetParentFolderName(p)
    Do While f.FileExists(q)
        i = i + 1
        q = f.BuildPath(folder, base & "-" & Format$(i, "000") & "." & ext)
    Loop
    UniqueFile = q
End Function

Private Sub PrintLayout(ByVal doc As Object, ByVal l As Object, ByVal paper As String, ByVal file As String)
    Dim bg As Variant, was As Object, n As Long, msg As String, ok As Boolean
    Set was = doc.ActiveLayout
    bg = doc.GetVariable("BACKGROUNDPLOT")
    On Error GoTo cleanup
    Set doc.ActiveLayout = l
    ' Use checked, preconfigured layout. Export does not change paper settings or save.
    If l.ConfigName <> Config("PC3", "AutoCAD PDF (General Documentation).pc3") Then Err.Raise 5, , "Layout does not use configured PDF device; configure it before export"
    doc.SetVariable "BACKGROUNDPLOT", 0
    ok = doc.Plot.PlotToFile(file)
    If Not ok Or Not ExistsFile(file) Then Err.Raise 5, , "Plot did not produce a PDF"
cleanup:
    n = Err.Number: msg = Err.Description
    On Error Resume Next
    doc.SetVariable "BACKGROUNDPLOT", bg
    Set doc.ActiveLayout = was
    On Error GoTo 0
    If n <> 0 Then Err.Raise n, , msg
End Sub

Private Sub LogLine(ByVal action As String, ByVal row As Long, ByVal status As String, ByVal detail As String)
    Dim s As Worksheet, r As Long
    Set s = WS(LOG_NAME)
    r = s.Cells(s.Rows.Count, 1).End(xlUp).Row + 1
    If r < 4 Then r = 4
    s.Cells(r, 1).Value = Now
    s.Cells(r, 2).Value = action
    s.Cells(r, 3).Value = row
    s.Cells(r, 4).Value = status
    s.Cells(r, 5).NumberFormat = "@"
    s.Cells(r, 5).Value2 = detail
End Sub

Private Sub RowStatus(ByVal s As Worksheet, ByVal r As Long, ByVal action As String, ByVal status As String, ByVal detail As String)
    s.Cells(r, 17).Value2 = status
    s.Cells(r, 18).NumberFormat = "@"
    s.Cells(r, 18).Value2 = detail
    s.Cells(r, 19).Value = Now
    LogLine action, r, status, detail
End Sub

Private Function LastRow(ByVal s As Worksheet) As Long
    LastRow = s.Cells(s.Rows.Count, 3).End(xlUp).Row
    If s.Cells(s.Rows.Count, 1).End(xlUp).Row > LastRow Then LastRow = s.Cells(s.Rows.Count, 1).End(xlUp).Row
    If LastRow > MAX_ROWS Then Err.Raise 5, , "Too many rows (limit 10000)"
End Function

Private Function ValidateRow(ByVal s As Worksheet, ByVal r As Long) As String
    Dim p As String, n As String, w As Double, h As Double, den As Double
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double
    p = RowDwg(s, r)
    If Len(p) = 0 Or LCase$(Right$(p, 4)) <> ".dwg" Then Err.Raise 5, , "Provide a DWG path"
    If Not ExistsFile(p) Then Err.Raise 5, , "DWG not found: " & p
    If Not SafeName(T(s.Cells(r, 3).Value2)) Or T(s.Cells(r, 3).Value2) = "!CLEAR" Then Err.Raise 5, , "Invalid sheet number"
    If Len(T(s.Cells(r, 4).Value2)) = 0 Or T(s.Cells(r, 4).Value2) = "!CLEAR" Then Err.Raise 5, , "Title required"
    den = ScaleDenom(T(s.Cells(r, 5).Value2))
    PaperSize T(s.Cells(r, 6).Value2), w, h
    n = T(s.Cells(r, 7).Value2)
    If Not SafeName(n) Or UCase$(n) = "MODEL" Then Err.Raise 5, , "Invalid layout name"
    If Len(T(s.Cells(r, 13).Value2) & T(s.Cells(r, 14).Value2) & T(s.Cells(r, 15).Value2) & T(s.Cells(r, 16).Value2)) > 0 Then
        x1 = NumberVal(s.Cells(r, 13).Value2, "X1"): y1 = NumberVal(s.Cells(r, 14).Value2, "Y1")
        x2 = NumberVal(s.Cells(r, 15).Value2, "X2"): y2 = NumberVal(s.Cells(r, 16).Value2, "Y2")
        If x2 <= x1 Or y2 <= y1 Then Err.Raise 5, , "Invalid model rectangle"
        If (x2 - x1) / den > w - 24 Or (y2 - y1) / den > h - 64 Then Err.Raise 5, , "Model rectangle exceeds view area"
    End If
    ValidateRow = p & "|" & n
End Function

Private Function CheckRow(ByVal s As Worksheet, ByVal r As Long, ByRef key As String, ByRef detail As String) As Boolean
    On Error GoTo bad
    key = ValidateRow(s, r): CheckRow = True
    Exit Function
bad:
    detail = Err.Description
End Function

Private Sub BackupDoc(ByVal d As Object, ByVal p As String)
    Dim f As Object, folder As String, dest As String
    Set f = FS()
    If Not d.Saved Then Err.Raise 5, , "Save or discard unsaved DWG changes yourself before running"
    folder = ResolvePath(Config("BACKUP_DIR", "backup"))
    If Not f.FolderExists(folder) Then f.CreateFolder folder
    dest = UniqueFile(f.BuildPath(folder, f.GetBaseName(p) & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".dwg"))
    f.CopyFile p, dest, False
    LogLine "BACKUP", 0, "OK", dest
End Sub

Private Sub ApplyOne(ByVal s As Worksheet, ByVal r As Long, ByVal action As String, ByVal app As Object, ByVal backed As Object)
    Dim doc As Object, l As Object, b As Object, p As String, name As String, file As String, blockName As String
    Dim undoStarted As Boolean, n As Long, msg As String
    On Error GoTo failed
    p = RowDwg(s, r): name = T(s.Cells(r, 7).Value2)
    Set doc = GetOpenDoc(app, p)
    doc.Activate
    Set l = FindLayout(doc, name)
    If action = "CREATE" Or action = "UPDATE" Then
        If doc.ReadOnly Then Err.Raise 5, , "DWG is read-only"
        If Not backed.Exists(p) Then
            BackupDoc doc, p
            backed.Add p, True
        End If
        doc.StartUndoMark: undoStarted = True
    End If
    Select Case action
    Case "CREATE"
        MakeLayout doc, s, r
    Case "UPDATE"
        If l Is Nothing Then Err.Raise 5, , "Layout does not exist; use Create"
        blockName = BlockForPaper(T(s.Cells(r, 6).Value2))
        Set b = MarkBlock(l, blockName)
        If b Is Nothing Then Err.Raise 5, , "Matching title block not found"
        ApplyAttrs b, s, r, True
        doc.Regen 1
    Case "PDF"
        If l Is Nothing Then Err.Raise 5, , "Layout not found"
        file = UniqueFile(JoinPath(OutputFolder(), T(s.Cells(r, 3).Value2) & ".pdf"))
        PrintLayout doc, l, T(s.Cells(r, 6).Value2), file
    End Select
    If undoStarted Then doc.EndUndoMark
    RowStatus s, r, action, "OK", IIf(action = "PDF", file, "CAD changed in memory; review before Save")
    Exit Sub
failed:
    n = Err.Number: msg = Err.Description
    On Error Resume Next
    If undoStarted Then doc.EndUndoMark
    On Error GoTo 0
    ' Partial UPDATE errors may leave changes in the drawing; no autosave. User can Undo or reopen backup.
    RowStatus s, r, action, "ERROR", msg
End Sub

Private Sub RunSelected(ByVal action As String)
    On Error GoTo fatal
    Dim s As Worksheet, r As Long, last As Long, key As String, detail As String
    Dim count As Long, ok As Long, bad As Long, keys As Object, nums As Object, valid As Object, backed As Object, app As Object
    Dim k As Variant, marker As String
    Set s = WS(SHEETS_NAME)
    Set keys = CreateObject("Scripting.Dictionary"): keys.CompareMode = vbTextCompare
    Set nums = CreateObject("Scripting.Dictionary"): nums.CompareMode = vbTextCompare
    Set valid = CreateObject("Scripting.Dictionary")
    Set backed = CreateObject("Scripting.Dictionary"): backed.CompareMode = vbTextCompare
    last = LastRow(s)
    For r = FIRST_ROW To last
        If Selected(s.Cells(r, 1).Value2) Then
            count = count + 1: key = "": detail = ""
            If CheckRow(s, r, key, detail) Then
                marker = T(s.Cells(r, 3).Value2)
                If keys.Exists(key) Or nums.Exists(marker) Then
                    detail = "Duplicate selected drawing number or DWG/layout"
                    bad = bad + 1
                    RowStatus s, r, action, "BLOCKED", detail
                Else
                    keys.Add key, r: nums.Add marker, r: valid.Add CStr(r), True
                    RowStatus s, r, action, "READY", key
                End If
            Else
                bad = bad + 1
                RowStatus s, r, action, "BLOCKED", detail
            End If
        End If
    Next
    If count = 0 Then MsgBox "Select rows using Y in column A.", vbInformation: Exit Sub
    If bad > 0 Then
        MsgBox "Preflight failed: " & bad & " row(s). No CAD writes or plots performed. See status/log.", vbExclamation
        Exit Sub
    End If
    If action = "PREVIEW" Then MsgBox "Preflight passed: " & count & " row(s). No CAD writes.", vbInformation: Exit Sub
    If MsgBox(action & " " & count & " selected row(s)? Existing DWGs are not automatically saved.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    Set app = CadApp()
    ' Resolve every selected document before performing writes.
    Dim d As Object
    For Each k In valid.Keys
        Set d = GetOpenDoc(app, RowDwg(s, CLng(k)))
        If action = "CREATE" Or action = "UPDATE" Then
            If Not d.Saved Or d.ReadOnly Then Err.Raise 5, , "Save all target DWGs and ensure writable before running."
        End If
    Next
    For Each k In valid.Keys
        ApplyOne s, CLng(k), action, app, backed
        If s.Cells(CLng(k), 17).Value2 = "OK" Then
            ok = ok + 1
        Else
            bad = bad + 1
        End If
    Next
    MsgBox action & ": " & ok & " OK, " & bad & " failed. Review output and log.", vbInformation
    Exit Sub
fatal:
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub RunImport()
    ' Read-only CAD import. Append rows to an existing register; never overwrite rows.
    On Error GoTo failed
    Dim app As Object, doc As Object, l As Object, s As Worksheet, r As Long
    Dim seen As Object, key As String, x As Long, paper As Variant, b As Object, attrs As Object, k As Variant, a As Object
    Dim targets As Object
    Set app = CadApp()
    Set s = WS(SHEETS_NAME)
    Set targets = SelectedDwgPaths(s)
    If targets.Count = 0 Then Err.Raise 5, , "Choose a default DWG or select rows with DWG paths first"
    For Each k In targets.Keys
        Set doc = GetOpenDoc(app, CStr(k))
    Next
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    For x = FIRST_ROW To LastRow(s)
        If Len(RowDwg(s, x)) > 0 And Len(T(s.Cells(x, 7).Value2)) > 0 Then
            key = RowDwg(s, x) & "|" & T(s.Cells(x, 7).Value2)
            If Not seen.Exists(key) Then seen.Add key, True
        End If
    Next
    r = LastRow(s) + 1: If r < FIRST_ROW Then r = FIRST_ROW
    For Each doc In app.Documents
        If Len(doc.Path) > 0 And targets.Exists(doc.FullName) Then
            For Each l In doc.Layouts
                key = doc.FullName & "|" & l.Name
                If Not l.ModelType And Not seen.Exists(key) Then
                    If r > MAX_ROWS Then Err.Raise 5, , "Import limit reached"
                    s.Cells(r, 1).Value2 = "N"
                    s.Cells(r, 2).NumberFormat = "@"
                    s.Cells(r, 2).Value2 = doc.FullName
                    s.Cells(r, 7).NumberFormat = "@"
                    s.Cells(r, 7).Value2 = l.Name
                    s.Cells(r, 17).Value2 = "REVIEW"
                    s.Cells(r, 18).Value2 = "Imported layout; confirm missing values"
                    For Each paper In Array("A1", "A2", "A3", "A4")
                        Set b = Nothing
                        Set b = MarkBlock(l, BlockForPaper(CStr(paper)))
                        If Not b Is Nothing Then
                            Set attrs = AttrDict(b)
                            s.Cells(r, 6).Value2 = CStr(paper)
                            For Each k In attrs.Keys
                                Set a = attrs(k)
                                PutTag s, r, CStr(k), a.TextString
                            Next
                            Exit For
                        End If
                    Next
                    seen.Add key, True
                    r = r + 1
                End If
            Next
        End If
    Next
    MsgBox "Import complete. New rows are unselected; check values.", vbInformation
    Exit Sub
failed:
    MsgBox "Import stopped: " & Err.Description, vbExclamation
End Sub

Private Sub PutTag(ByVal s As Worksheet, ByVal r As Long, ByVal tag As String, ByVal value As String)
    Dim c As Long
    Select Case tag
    Case "PROJECT": c = 9
    Case "NUMBER": c = 3
    Case "TITLE": c = 4
    Case "SCALE": c = 5
    Case "PAPER": c = 6
    Case "REV": c = 10
    Case "DATE": c = 11
    Case "DESIGNER": c = 12
    End Select
    If c > 0 Then s.Cells(r, c).NumberFormat = "@": s.Cells(r, c).Value2 = value
End Sub

Public Sub InstallButtons()
    ' Run explicitly once after importing the module. No Trust Center changes.
    Dim sh As Worksheet, labels As Variant, actions As Variant, i As Long, bt As Shape
    Set sh = WS(SHEETS_NAME)
    If Config("PREBUILT_BUTTONS") = "Y" Then
        MsgBox "The workbook already includes action buttons.", vbInformation
        Exit Sub
    End If
    labels = Array("Preview", "Create", "Update", "Import CAD", "Export PDF")
    actions = Array("PreviewSelection", "CreateLayouts", "UpdateAttributes", "ImportLayouts", "ExportPDF")
    sh.Rows(3).RowHeight = 30
    For i = 0 To 4
        On Error Resume Next
        sh.Shapes("CLM_Action_" & CStr(i)).Delete
        On Error GoTo 0
        Set bt = sh.Shapes.AddShape(msoShapeRoundedRectangle, sh.Cells(3, 1).Left + i * 110, sh.Cells(3, 1).Top + 2, 104, 25)
        bt.Name = "CLM_Action_" & CStr(i)
        bt.TextFrame.Characters.Text = labels(i)
        bt.Fill.ForeColor.RGB = RGB(22, 140, 130)
        bt.Line.Visible = msoFalse
        bt.TextFrame.Characters.Font.Color = RGB(255, 255, 255)
        bt.TextFrame.Characters.Font.Bold = True
        bt.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & actions(i)
    Next
End Sub

Public Sub ChooseDefaultDWG()
    ' Choose one local DWG explicitly; this changes the register only.
    On Error GoTo failed
    Dim result As Variant, sh As Worksheet, r As Long
    result = Application.GetOpenFilename("AutoCAD DWG (*.dwg),*.dwg", , "Select target DWG")
    If VarType(result) = vbBoolean Then Exit Sub
    Set sh = WS(CONFIG_NAME)
    For r = 4 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
        If UCase$(T(sh.Cells(r, 1).Value2)) = "DEFAULT_DWG" Then
            sh.Cells(r, 2).NumberFormat = "@"
            sh.Cells(r, 2).Value2 = CStr(result)
            MsgBox "Default DWG selected. Open it in AutoCAD before using the tool.", vbInformation
            Exit Sub
        End If
    Next
    Err.Raise 5, , "DEFAULT_DWG is missing from Config"
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Private Function SelectedDwgPaths(ByVal s As Worksheet) As Object
    Dim paths As Object, r As Long, p As String, selectedCount As Long
    Set paths = CreateObject("Scripting.Dictionary")
    paths.CompareMode = vbTextCompare
    For r = FIRST_ROW To LastRow(s)
        If Selected(s.Cells(r, 1).Value2) Then
            selectedCount = selectedCount + 1
            p = RowDwg(s, r)
            If Len(p) = 0 Or LCase$(Right$(p, 4)) <> ".dwg" Then Err.Raise 5, , "Selected row has no valid DWG path"
            If Not ExistsFile(p) Then Err.Raise 5, , "DWG not found: " & p
            If Not paths.Exists(p) Then paths.Add p, True
        End If
    Next
    If selectedCount = 0 Then
        p = ResolvePath(Config("DEFAULT_DWG"))
        If Len(p) > 0 Then
            If LCase$(Right$(p, 4)) <> ".dwg" Or Not ExistsFile(p) Then Err.Raise 5, , "Default DWG not found: " & p
            paths.Add p, True
        End If
    End If
    Set SelectedDwgPaths = paths
End Function

Public Sub OpenSelectedDWGs()
    ' Open only explicitly selected local DWGs, or the configured default.
    On Error GoTo failed
    Dim s As Worksheet, paths As Object, app As Object, d As Object, k As Variant, found As Boolean
    Set s = WS(SHEETS_NAME)
    Set paths = SelectedDwgPaths(s)
    If paths.Count = 0 Then Err.Raise 5, , "Choose a default DWG or select rows with DWG paths first"
    If MsgBox("Open " & paths.Count & " DWG file(s) in AutoCAD?", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    Set app = CadApp()
    For Each k In paths.Keys
        found = False
        For Each d In app.Documents
            If StrComp(d.FullName, CStr(k), vbTextCompare) = 0 Then found = True: Exit For
        Next
        If Not found Then Set d = app.Documents.Open(CStr(k))
    Next
    MsgBox "Selected DWGs are open. No drawing was automatically saved.", vbInformation
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub SelectAllRows()
    Dim s As Worksheet, r As Long
    Set s = WS(SHEETS_NAME)
    For r = FIRST_ROW To LastRow(s)
        If Len(T(s.Cells(r, 3).Value2)) > 0 And Len(T(s.Cells(r, 4).Value2)) > 0 Then s.Cells(r, 1).Value2 = "Y"
    Next
End Sub

Public Sub ClearAllRows()
    Dim s As Worksheet, r As Long
    Set s = WS(SHEETS_NAME)
    For r = FIRST_ROW To LastRow(s)
        If Len(T(s.Cells(r, 1).Value2)) > 0 Then s.Cells(r, 1).Value2 = "N"
    Next
End Sub
