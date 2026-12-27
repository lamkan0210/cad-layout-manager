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
Private Const acWindow As Long = 4
Private Const acVpCustomScale As Long = 1
Private Const COL_MODE As Long = 20
Private Const COL_SETUP As Long = 21
Private Const COL_OLD As Long = 28
Private Const COL_FRAME As Long = 29
Private Const COL_FRAME_MODE As Long = 30
Private Const COL_ORDER As Long = 31
Private Const COL_VIEWPORT As Long = 32
Private Const MAX_COLUMNS As Long = 78
Private reloadDir As String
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

Private Function PaperRow(ByVal paper As String) As Long
    Dim cfg As Worksheet, r As Long, last As Long
    Set cfg = WS(CONFIG_NAME)
    last = cfg.Cells(cfg.Rows.Count, 7).End(xlUp).Row
    If last > 103 Then Err.Raise 5, , "Paper table limited to rows 4-103"
    For r = 4 To last
        If StrComp(T(cfg.Cells(r, 7).Value2), paper, vbTextCompare) = 0 Then
            If PaperRow > 0 Then Err.Raise 5, , "Duplicate paper code"
            PaperRow = r
        End If
    Next
End Function

Private Function PaperSetting(ByVal key As String, ByVal paper As String, Optional ByVal fallback As String = "") As String
    Dim r As Long, c As Long, value As String
    r = PaperRow(paper)
    Select Case key
    Case "BLOCK": c = 10
    Case "TEMPLATE": c = 11
    Case "MEDIA": c = 12
    Case "PAGE": c = 13
    End Select
    If r > 0 And c > 0 Then value = T(WS(CONFIG_NAME).Cells(r, c).Value2)
    If Len(value) = 0 Then value = Config(key & "_" & UCase$(paper), fallback)
    PaperSetting = value
End Function

Private Function PaperCodes() As Collection
    Dim cfg As Worksheet, r As Long, code As String, result As New Collection, seen As Object
    Set cfg = WS(CONFIG_NAME)
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    For r = 4 To 103
        code = UCase$(T(cfg.Cells(r, 7).Value2))
        If Len(code) > 0 Then
            If seen.Exists(code) Then Err.Raise 5, , "Duplicate paper code"
            seen.Add code, True
            result.Add code
        End If
    Next
    If result.Count = 0 Then
        result.Add "A1": result.Add "A2": result.Add "A3": result.Add "A4"
    End If
    Set PaperCodes = result
End Function

Private Sub PaperSize(ByVal paper As String, ByRef w As Double, ByRef h As Double)
    Dim r As Long, cfg As Worksheet, i As Long, ch As String
    paper = UCase$(paper)
    If Len(paper) = 0 Or Len(paper) > 20 Then Err.Raise 5, , "Invalid paper code"
    For i = 1 To Len(paper)
        ch = Mid$(paper, i, 1)
        If Not (ch >= "A" And ch <= "Z") And Not (ch >= "0" And ch <= "9") And ch <> "_" And ch <> "-" Then Err.Raise 5, , "Use ASCII paper codes"
    Next
    r = PaperRow(paper)
    If r > 0 Then
        Set cfg = WS(CONFIG_NAME)
        w = NumberVal(cfg.Cells(r, 8).Value2, "paper width")
        h = NumberVal(cfg.Cells(r, 9).Value2, "paper height")
    Else
        Select Case paper
        Case "A1": w = 841: h = 594
        Case "A2": w = 594: h = 420
        Case "A3": w = 420: h = 297
        Case "A4": w = 297: h = 210
        Case Else: Err.Raise 5, , "Paper must be A1-A4 or configured in Config G:M"
        End Select
    End If
    If w < 210 Or h < 100 Or w < h Or w > 10000 Or h > 10000 Then Err.Raise 5, , "Use valid landscape millimetre dimensions"
End Sub

Private Function Pt(ByVal x As Double, ByVal y As Double, Optional ByVal z As Double = 0) As Variant
    Dim a(0 To 2) As Double
    a(0) = x: a(1) = y: a(2) = z
    Pt = a
End Function

Private Function TagVal(ByVal s As Worksheet, ByVal r As Long, ByVal tag As String) As String
    Dim c As Long, address As String
    If Left$(tag, 4) = "COL:" Then
        c = ExtraColumn(tag)
        TagVal = T(s.Cells(r, c).Value2)
        Exit Function
    ElseIf Left$(tag, 5) = "CELL:" Then
        address = CommonAddress(tag)
        TagVal = T(WS(CONFIG_NAME).Range(address).Value2)
        Exit Function
    End If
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
    If Left$(tag, 4) = "COL:" Then
        KnownTag = (ExtraColumn(tag) > 0)
        Exit Function
    ElseIf Left$(tag, 5) = "CELL:" Then
        KnownTag = (Len(CommonAddress(tag)) > 0)
        Exit Function
    End If
    Select Case UCase$(tag)
    Case "PROJECT", "NUMBER", "TITLE", "SCALE", "PAPER", "REV", "DATE", "DESIGNER": KnownTag = True
    End Select
End Function

Private Function ExtraColumn(ByVal field As String) As Long
    Dim letters As String, i As Long, ch As String, col As Long
    letters = Mid$(field, 5)
    If Len(letters) < 1 Or Len(letters) > 2 Then Err.Raise 5, , "Invalid custom column"
    For i = 1 To Len(letters)
        ch = Mid$(letters, i, 1)
        If ch < "A" Or ch > "Z" Then Err.Raise 5, , "Invalid custom column"
        col = col * 26 + Asc(ch) - Asc("A") + 1
    Next
    If (col < 22 Or col > 27) And (col < 33 Or col > MAX_COLUMNS) Then Err.Raise 5, , "Custom columns: V-AA or AG-BZ"
    ExtraColumn = col
End Function

Private Function CommonAddress(ByVal field As String) As String
    Dim a As String, tail As String, i As Long
    a = Mid$(field, 6)
    tail = Mid$(a, 2)
    If Left$(a, 1) <> "B" Or Len(tail) = 0 Or Len(tail) > 5 Then Err.Raise 5, , "Common attribute must use CELL:B40 through CELL:B10000"
    For i = 1 To Len(tail)
        If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Err.Raise 5, , "Invalid common cell"
    Next
    If CLng(tail) < 40 Or CLng(tail) > MAX_ROWS Then Err.Raise 5, , "Common attribute must use CELL:B40 through CELL:B10000"
    CommonAddress = "B" & CStr(CLng(tail))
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
    If Not b.HasAttributes Then
        Set AttrDict = d
        Exit Function
    End If
    a = b.GetAttributes
    For Each x In a
        key = TagMap(x.TagString)
        If Len(key) > 0 Then
            If d.Exists(key) Then Err.Raise 5, , "Duplicate mapped attribute: " & key
            d.Add key, x
        End If
    Next
    Set AttrDict = d
End Function

Private Sub ApplyAttrs(ByVal b As Object, ByVal s As Worksheet, ByVal r As Long, Optional ByVal updating As Boolean = False)
    Dim d As Object, k As Variant, a As Object, value As String
    Set d = AttrDict(b)
    If updating And d.Count = 0 Then Err.Raise 5, , "No mapped editable attributes; check Config"
    For Each k In d.Keys
        Set a = d(k)
        value = TagVal(s, r, CStr(k))
        If value = "!CLEAR" Then
            If CStr(k) = "NUMBER" Or CStr(k) = "TITLE" Or CStr(k) = "PAPER" Or CStr(k) = "SCALE" Then Err.Raise 5, , "Required field cannot be cleared"
            a.TextString = ""
            a.Update
        ElseIf Not updating Or Len(value) > 0 Then
            If Len(value) > 0 Or KnownBuiltin(CStr(k)) Then a.TextString = value
            a.Update
        End If
    Next
    b.Update
End Sub

Private Function KnownBuiltin(ByVal tag As String) As Boolean
    Select Case tag
    Case "PROJECT", "NUMBER", "TITLE", "SCALE", "PAPER", "REV", "DATE", "DESIGNER": KnownBuiltin = True
    End Select
End Function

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
    BlockForPaper = PaperSetting("BLOCK", paper, B_MARK & "_" & UCase$(paper))
End Function

Private Function FrameFactor(ByVal s As Worksheet, ByVal r As Long) As Double
    Dim mode As String
    mode = UCase$(T(s.Cells(r, COL_MODE).Value2))
    If Len(mode) = 0 Then mode = UCase$(Config("PRINT_MODE", "PAPER"))
    Select Case mode
    Case "", "PAPER": FrameFactor = 1#
    Case "SCALED"
        If UCase$(T(s.Cells(r, 5).Value2)) = "N.S." Then
            FrameFactor = 1#
        Else
            FrameFactor = ScaleDenom(T(s.Cells(r, 5).Value2))
        End If
    Case Else: Err.Raise 5, , "Mode must be PAPER or SCALED"
    End Select
End Function

Private Function ViewDenom(ByVal s As Worksheet, ByVal r As Long, ByVal w As Double, ByVal h As Double) As Double
    Dim width As Double, height As Double
    If UCase$(T(s.Cells(r, 5).Value2)) <> "N.S." Then
        ViewDenom = ScaleDenom(T(s.Cells(r, 5).Value2))
        Exit Function
    End If
    width = NumberVal(s.Cells(r, 15).Value2, "X2") - NumberVal(s.Cells(r, 13).Value2, "X1")
    height = NumberVal(s.Cells(r, 16).Value2, "Y2") - NumberVal(s.Cells(r, 14).Value2, "Y1")
    If width <= 0 Or height <= 0 Then Err.Raise 5, , "Invalid rectangle"
    ViewDenom = Application.Max(width / (w - 24), height / (h - 64)) * 1.05
End Function

Private Function AddViewport(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long, ByVal w As Double, ByVal h As Double) As Object
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, den As Double
    Dim vp As Object, mx As Double, my As Double, mw As Double, mh As Double, factor As Double, n As Long, msg As String
    ' Optional rectangle in model-space millimetres, supplied in columns M:P.
    If Len(T(s.Cells(r, 13).Value2)) = 0 And Len(T(s.Cells(r, 14).Value2)) = 0 And Len(T(s.Cells(r, 15).Value2)) = 0 And Len(T(s.Cells(r, 16).Value2)) = 0 Then Exit Function
    x1 = NumberVal(s.Cells(r, 13).Value2, "X1")
    y1 = NumberVal(s.Cells(r, 14).Value2, "Y1")
    x2 = NumberVal(s.Cells(r, 15).Value2, "X2")
    y2 = NumberVal(s.Cells(r, 16).Value2, "Y2")
    den = ViewDenom(s, r, w, h)
    factor = FrameFactor(s, r)
    mw = w - 24: mh = h - 64
    If x2 <= x1 Or y2 <= y1 Then Err.Raise 5, , "Rectangle must have X2>X1, Y2>Y1"
    If (x2 - x1) / den > mw Or (y2 - y1) / den > mh Then Err.Raise 5, , "Model rectangle does not fit selected paper/scale"
    mx = (x1 + x2) / 2: my = (y1 + y2) / 2
    Set doc.ActiveLayout = l
    doc.ActiveSpace = 0
    doc.MSpace = False
    On Error GoTo vpFailed
    Set vp = doc.PaperSpace.AddPViewport(Pt(w * factor / 2, (h + 40) * factor / 2), mw * factor, mh * factor)
    vp.Display True
    ' ZoomCenter operates through active model-space viewport; height in model units.
    doc.MSpace = True
    Set doc.ActivePViewport = vp
    doc.Application.ZoomCenter Pt(mx, my), mh * den
    doc.MSpace = False
    vp.StandardScale = acVpCustomScale
    vp.CustomScale = factor / den
    vp.DisplayLocked = True
    Set AddViewport = vp
    Exit Function
vpFailed:
    n = Err.Number: msg = Err.Description
    On Error Resume Next
    doc.MSpace = False
    If Not vp Is Nothing Then vp.Delete
    On Error GoTo 0
    Err.Raise n, , msg
End Function

Private Sub ConfigurePdfPage(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long, ByVal paper As String)
    Dim media As String, devices As Variant, i As Long, w As Double, h As Double, targetW As Double, targetH As Double
    Dim candidate As String, actual As String, prefer As String, setup As String, pc As Object, factor As Double, lo(0 To 1) As Double, hi(0 To 1) As Double
    PaperSize paper, targetW, targetH
    setup = T(s.Cells(r, COL_SETUP).Value2)
    If Len(setup) = 0 Then setup = PaperSetting("PAGE", paper)
    factor = FrameFactor(s, r)
    If Len(setup) > 0 Then
        Set pc = doc.PlotConfigurations.Item(setup)
        If pc.ModelType Then Err.Raise 5, , "Named setup must be paper space"
        If pc.PaperUnits <> acMillimeters Or pc.PlotRotation <> ac0degrees Then Err.Raise 5, , "Named setup must use millimetres and unrotated landscape media"
        pc.GetPaperSize w, h
        If Abs(w - targetW) > 1 Or Abs(h - targetH) > 1 Then Err.Raise 5, , "Named setup paper size mismatch"
        l.CopyFrom pc
        l.RefreshPlotDeviceInfo
        Exit Sub
    End If
    prefer = PaperSetting("MEDIA", paper)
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
    If Len(Config("CTB")) > 0 Then l.StyleSheet = Config("CTB")
    l.UseStandardScale = False
    If factor = 1# Then
        l.PlotType = acLayout
        l.CenterPlot = False
        l.SetCustomScale 1#, 1#
    Else
        hi(0) = targetW * factor: hi(1) = targetH * factor
        l.SetWindowToPlot lo, hi
        l.PlotType = acWindow
        l.CenterPlot = True
        l.SetCustomScale 1#, factor
    End If
End Sub

Private Function FrameSource(ByVal doc As Object, ByVal s As Worksheet, ByVal r As Long, ByVal paper As String) As String
    Dim nm As String, path As String, b As Object
    nm = RequestedFrame(s, r)
    If UCase$(nm) = "NONE" Then Exit Function
    path = PaperSetting("TEMPLATE", paper)
    If Len(path) > 0 Then
        FrameSource = StagedFrameSource(doc, paper)
        Exit Function
    End If
    If StrComp(nm, B_MARK & "_" & paper, vbTextCompare) = 0 Then
        FrameSource = BuiltinBlock(doc, paper)
        Exit Function
    End If
    On Error Resume Next
    Set b = doc.Blocks.Item(nm)
    On Error GoTo 0
    If b Is Nothing Then Err.Raise 5, , "Missing title block: " & nm
    FrameSource = nm
End Function

Private Function StagedFrameSource(ByVal doc As Object, ByVal paper As String) As String
    Dim f As Object, base As String, dest As String, source As String, existing As Object
    If Len(reloadDir) = 0 Then Err.Raise 5, , "Missing frame staging directory"
    Set f = FS()
    source = ResolvePath(PaperSetting("TEMPLATE", paper))
    base = "CLM_R_" & paper & "_" & f.GetFileName(reloadDir)
    dest = JoinPath(reloadDir, base & ".dwg")
    If Not f.FileExists(dest) Then f.CopyFile source, dest, False
    On Error Resume Next
    Set existing = doc.Blocks.Item(base)
    On Error GoTo 0
    If existing Is Nothing Then StagedFrameSource = dest Else StagedFrameSource = base
End Function

Private Sub MakeLayout(ByVal doc As Object, ByVal s As Worksheet, ByVal r As Long)
    Dim l As Object, block As Object, ent As Object, factor As Double, viewport As Object
    Dim name As String, paper As String, blockName As String, w As Double, h As Double, oldLayout As Object
    Dim errNo As Long, errText As String
    name = T(s.Cells(r, 7).Value2): paper = UCase$(T(s.Cells(r, 6).Value2))
    Set l = FindLayout(doc, name)
    If Not l Is Nothing Then Err.Raise 5, , "Layout already exists; use Update, not Create"
    PaperSize paper, w, h
    blockName = FrameSource(doc, s, r, paper)
    factor = FrameFactor(s, r)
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
    If Len(blockName) > 0 Then
        Set block = l.Block.InsertBlock(Pt(0, 0), blockName, factor, factor, factor, 0#)
        ApplyAttrs block, s, r
        SetFrameLayer doc, block
    End If
    ConfigurePdfPage doc, l, s, r, paper
    Set viewport = AddViewport(doc, l, s, r, w, h)
    doc.Regen 1
    If Not block Is Nothing Then s.Cells(r, COL_FRAME).Value2 = block.Name
    If Not viewport Is Nothing Then s.Cells(r, COL_VIEWPORT).Value2 = viewport.Handle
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

Private Function PdfStem(ByVal s As Worksheet, ByVal r As Long) As String
    Dim pattern As String
    pattern = Config("PDF_PATTERN", "{NUMBER}")
    pattern = Replace(pattern, "{NUMBER}", T(s.Cells(r, 3).Value2))
    pattern = Replace(pattern, "{TITLE}", T(s.Cells(r, 4).Value2))
    pattern = Replace(pattern, "{LAYOUT}", T(s.Cells(r, 7).Value2))
    If InStr(pattern, "{") > 0 Or InStr(pattern, "}") > 0 Or Not SafeName(pattern) Then Err.Raise 5, , "Invalid PDF_PATTERN result"
    PdfStem = pattern
End Function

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
    If StrComp(l.ConfigName, Config("PC3", "AutoCAD PDF (General Documentation).pc3"), vbTextCompare) <> 0 Then Err.Raise 5, , "Layout does not use configured PDF device; configure it before export"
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
    Dim c As Long, n As Long
    LastRow = FIRST_ROW - 1
    For c = 1 To MAX_COLUMNS
        n = s.Cells(s.Rows.Count, c).End(xlUp).Row
        If n > LastRow Then LastRow = n
    Next
    If LastRow > MAX_ROWS Then Err.Raise 5, , "Too many rows (limit 10000)"
End Function

Private Function ValidateRow(ByVal s As Worksheet, ByVal r As Long, ByVal action As String) As String
    Dim p As String, n As String, w As Double, h As Double, den As Double, factor As Double, frame As String
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, number As String, title As String, scale As String
    p = RowDwg(s, r)
    If Len(p) = 0 Or LCase$(Right$(p, 4)) <> ".dwg" Then Err.Raise 5, , "Provide a DWG path"
    If Not ExistsFile(p) Then Err.Raise 5, , "DWG not found: " & p
    n = T(s.Cells(r, 7).Value2)
    If Not SafeName(n) Or UCase$(n) = "MODEL" Then Err.Raise 5, , "Invalid layout name"
    ValidateRow = p & "|" & n
    Select Case action
    Case "DELETE", "SORT", "RENAME", "PUBLISH": Exit Function
    Case "PDF"
        n = PdfStem(s, r)
        Exit Function
    End Select
    number = T(s.Cells(r, 3).Value2)
    title = T(s.Cells(r, 4).Value2)
    scale = T(s.Cells(r, 5).Value2)
    If action = "CREATE" Or action = "PREVIEW" Then
        If Not SafeName(number) Or number = "!CLEAR" Then Err.Raise 5, , "Invalid sheet number"
        If Len(title) = 0 Or title = "!CLEAR" Then Err.Raise 5, , "Title required"
        If Len(scale) = 0 Then Err.Raise 5, , "Scale required (N.S. permitted)"
    End If
    If Len(number) > 0 And (Not SafeName(number) Or number = "!CLEAR") Then Err.Raise 5, , "Invalid sheet number"
    If title = "!CLEAR" Then Err.Raise 5, , "Title cannot be cleared"
    If Len(scale) > 0 And UCase$(scale) <> "N.S." Then den = ScaleDenom(scale)
    factor = FrameFactor(s, r)
    frame = RequestedFrame(s, r)
    PaperSize T(s.Cells(r, 6).Value2), w, h
    If action <> "CREATE" And action <> "PREVIEW" And action <> "VIEWPORT" Then Exit Function
    If Len(T(s.Cells(r, 13).Value2) & T(s.Cells(r, 14).Value2) & T(s.Cells(r, 15).Value2) & T(s.Cells(r, 16).Value2)) > 0 Then
        x1 = NumberVal(s.Cells(r, 13).Value2, "X1"): y1 = NumberVal(s.Cells(r, 14).Value2, "Y1")
        x2 = NumberVal(s.Cells(r, 15).Value2, "X2"): y2 = NumberVal(s.Cells(r, 16).Value2, "Y2")
        If x2 <= x1 Or y2 <= y1 Then Err.Raise 5, , "Invalid model rectangle"
        den = ViewDenom(s, r, w, h)
        If (x2 - x1) / den > w - 24 Or (y2 - y1) / den > h - 64 Then Err.Raise 5, , "Model rectangle exceeds view area"
    End If
End Function

Private Function CheckRow(ByVal s As Worksheet, ByVal r As Long, ByVal action As String, ByRef key As String, ByRef detail As String) As Boolean
    On Error GoTo bad
    key = ValidateRow(s, r, action): CheckRow = True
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
    If IsCadWrite(action) Then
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
        Set b = RowFrame(l, s, r)
        If b Is Nothing Then
            If UCase$(RequestedFrame(s, r)) <> "NONE" Then Err.Raise 5, , "Matching title block not found"
        Else
            ApplyAttrs b, s, r, True
            SetFrameLayer doc, b
            doc.Regen 1
        End If
    Case "DELETE"
        If l Is Nothing Then Err.Raise 5, , "Layout not found"
        If doc.Layouts.Count < 3 Then Err.Raise 5, , "At least one paper tab must remain"
        Dim other As Object
        If StrComp(doc.ActiveLayout.Name, l.Name, vbTextCompare) = 0 Then
            For Each other In doc.Layouts
                If StrComp(other.Name, l.Name, vbTextCompare) <> 0 Then
                    Set doc.ActiveLayout = other
                    Exit For
                End If
            Next
        End If
        l.Delete
        s.Cells(r, COL_FRAME).ClearContents
        s.Cells(r, COL_VIEWPORT).ClearContents
        s.Cells(r, 1).Value2 = "N"
    Case "RELOAD"
        ReplaceFrame doc, l, s, r
    Case "VIEWPORT"
        ReplaceViewport doc, l, s, r
    Case "PAGE"
        If l Is Nothing Then Err.Raise 5, , "Layout not found"
        ConfigurePdfPage doc, l, s, r, UCase$(T(s.Cells(r, 6).Value2))
        doc.Regen 1
    Case "RENAME"
        Dim old As String
        old = T(s.Cells(r, COL_OLD).Value2)
        If Not SafeName(old) Or UCase$(old) = "MODEL" Then Err.Raise 5, , "Provide old layout name in AB"
        If StrComp(old, name, vbTextCompare) = 0 Then Err.Raise 5, , "New name must differ"
        If Not l Is Nothing Then Err.Raise 5, , "Target layout name already exists"
        Set l = FindLayout(doc, old)
        If l Is Nothing Then Err.Raise 5, , "Old layout not found"
        l.Name = name
        s.Cells(r, COL_OLD).ClearContents
    Case "PDF"
        If l Is Nothing Then Err.Raise 5, , "Layout not found"
        file = UniqueFile(JoinPath(OutputFolder(), PdfStem(s, r) & ".pdf"))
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
            If CheckRow(s, r, action, key, detail) Then
                marker = T(s.Cells(r, 3).Value2)
                If keys.Exists(key) Or (Len(marker) > 0 And nums.Exists(marker) And (action = "CREATE" Or action = "PREVIEW")) Then
                    detail = "Duplicate selected drawing number or DWG/layout"
                    bad = bad + 1
                    RowStatus s, r, action, "BLOCKED", detail
                Else
                    keys.Add key, r: valid.Add CStr(r), True
                    If Len(marker) > 0 And Not nums.Exists(marker) Then nums.Add marker, r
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
    Dim warning As String
    warning = action & " " & count & " selected row(s)? Existing DWGs are not automatically saved."
    If action = "DELETE" Then warning = "DELETE " & count & " selected layout(s), including their contents? Use drawing copies only. This cannot be undone in Excel."
    If action = "RELOAD" Then warning = "Replace selected title-block references with staged new DWG definitions? Old definitions and unrelated references remain."
    If action = "VIEWPORT" Then warning = "Create/replace tool-managed viewports? Other viewports are retained. Review before saving."
    If MsgBox(warning, vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    Set app = CadApp()
    ' Resolve every selected document before performing writes.
    Dim d As Object, counts As Object, olds As Object, path As String, oldKey As String, f As Object
    Set counts = CreateObject("Scripting.Dictionary"): counts.CompareMode = vbTextCompare
    Set olds = CreateObject("Scripting.Dictionary"): olds.CompareMode = vbTextCompare
    For Each k In valid.Keys
        r = CLng(k)
        Set d = GetOpenDoc(app, RowDwg(s, r))
        If IsCadWrite(action) Then
            If Not d.Saved Or d.ReadOnly Then Err.Raise 5, , "Save all target DWGs and ensure writable before running."
        End If
        CheckCadAction d, s, CLng(k), action
        path = RowDwg(s, CLng(k))
        If action = "DELETE" Then
            If Not counts.Exists(path) Then counts.Add path, 0
            counts(path) = CLng(counts(path)) + 1
            If CLng(counts(path)) >= d.Layouts.Count - 1 Then Err.Raise 5, , "Deletion must leave at least one paper layout per DWG"
        ElseIf action = "RENAME" Then
            oldKey = path & "|" & T(s.Cells(CLng(k), COL_OLD).Value2)
            If olds.Exists(oldKey) Then Err.Raise 5, , "Old layout selected twice"
            olds.Add oldKey, True
        End If
    Next
    If action = "RELOAD" Or action = "CREATE" Then
        Set f = FS()
        path = ResolvePath(Config("BACKUP_DIR", "backup"))
        If Not f.FolderExists(path) Then f.CreateFolder path
        reloadDir = JobFolder(path, "frames")
    End If
    If action = "PUBLISH" Then
        PublishSelected s, app, valid
        Exit Sub
    End If
    If IsCadWrite(action) Then
        For Each k In valid.Keys
            path = RowDwg(s, CLng(k))
            If Not backed.Exists(path) Then
                Set d = GetOpenDoc(app, path)
                BackupDoc d, path
                backed.Add path, True
            End If
        Next
    End If
    If action = "SORT" Then
        SortSelectedTabs s, app, valid, backed
        Exit Sub
    End If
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
    detail = Err.Description
    On Error Resume Next
    If r >= FIRST_ROW And r <= MAX_ROWS Then RowStatus s, r, action, "BLOCKED", detail
    On Error GoTo 0
    MsgBox detail, vbExclamation
End Sub

Private Sub RunImport()
    ' Read-only CAD import. Append rows to an existing register; never overwrite rows.
    On Error GoTo failed
    Dim app As Object, doc As Object, l As Object, s As Worksheet, r As Long
    Dim seen As Object, key As String, x As Long, paper As Variant, b As Object, attrs As Object, k As Variant, a As Object
    Dim targets As Object, tabIndex As Long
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
            For tabIndex = 1 To doc.Layouts.Count - 1
                Set l = LayoutAtTab(doc, tabIndex)
                key = doc.FullName & "|" & l.Name
                If Not l.ModelType And Not seen.Exists(key) Then
                    If r > MAX_ROWS Then Err.Raise 5, , "Import limit reached"
                    s.Cells(r, 1).Value2 = "N"
                    s.Cells(r, 2).NumberFormat = "@"
                    s.Cells(r, 2).Value2 = doc.FullName
                    s.Cells(r, 7).NumberFormat = "@"
                    s.Cells(r, 7).Value2 = l.Name
                    s.Cells(r, COL_ORDER).Value2 = r - FIRST_ROW + 1
                    s.Cells(r, 17).Value2 = "REVIEW"
                    s.Cells(r, 18).Value2 = "Imported layout; confirm missing values"
                    For Each paper In PaperCodes()
                        Set b = Nothing
                        Set b = ImportedFrame(l, CStr(paper))
                        If Not b Is Nothing Then
                            Set attrs = AttrDict(b)
                            s.Cells(r, 6).Value2 = CStr(paper)
                            s.Cells(r, COL_FRAME).Value2 = b.Name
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
    If Left$(tag, 4) = "COL:" Then
        c = ExtraColumn(tag)
    Else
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
    End If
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
        If Len(T(s.Cells(r, 7).Value2)) > 0 Or (Len(T(s.Cells(r, 3).Value2)) > 0 And Len(T(s.Cells(r, 4).Value2)) > 0) Then s.Cells(r, 1).Value2 = "Y"
    Next
End Sub

Public Sub ClearAllRows()
    Dim s As Worksheet, r As Long
    Set s = WS(SHEETS_NAME)
    For r = FIRST_ROW To LastRow(s)
        If Len(T(s.Cells(r, 1).Value2)) > 0 Then s.Cells(r, 1).Value2 = "N"
    Next
End Sub

Public Sub PublishPDF()
    RunSelected "PUBLISH"
End Sub

Public Sub ApplyPages()
    RunSelected "PAGE"
End Sub

Public Sub RenameLayouts()
    RunSelected "RENAME"
End Sub

Public Sub SortTabs()
    RunSelected "SORT"
End Sub

Public Sub DeleteLayouts()
    RunSelected "DELETE"
End Sub

Public Sub ReloadFrames()
    RunSelected "RELOAD"
End Sub

Public Sub CreateViewports()
    RunSelected "VIEWPORT"
End Sub

Private Function IsCadWrite(ByVal action As String) As Boolean
    Select Case action
    Case "CREATE", "UPDATE", "PAGE", "RENAME", "SORT", "DELETE", "RELOAD", "VIEWPORT": IsCadWrite = True
    End Select
End Function

Private Sub CheckCadAction(ByVal doc As Object, ByVal s As Worksheet, ByVal r As Long, ByVal action As String)
    Dim l As Object, b As Object, d As Object, k As Variant, v As String, paper As String, old As String, setup As String, pc As Object
    If CLng(doc.GetVariable("CMDACTIVE")) <> 0 Then Err.Raise 5, , "Finish the current AutoCAD command first"
    Set l = FindLayout(doc, T(s.Cells(r, 7).Value2))
    paper = UCase$(T(s.Cells(r, 6).Value2))
    If action = "PAGE" Or action = "CREATE" Then
        setup = T(s.Cells(r, COL_SETUP).Value2)
        If Len(setup) = 0 Then setup = PaperSetting("PAGE", paper)
        If Len(setup) > 0 Then
            Set pc = doc.PlotConfigurations.Item(setup)
            If pc.ModelType Then Err.Raise 5, , "Named setup must be paper space"
        End If
    End If
    Select Case action
    Case "CREATE"
        If Not l Is Nothing Then Err.Raise 5, , "Layout already exists: " & l.Name
        CheckTemplate doc, s, r, False
    Case "RENAME"
        old = T(s.Cells(r, COL_OLD).Value2)
        If Not SafeName(old) Or UCase$(old) = "MODEL" Then Err.Raise 5, , "Provide old layout name in AB"
        If Not l Is Nothing Then Err.Raise 5, , "New layout name already exists"
        Set l = FindLayout(doc, old)
        If l Is Nothing Then Err.Raise 5, , "Old layout not found: " & old
    Case Else
        If l Is Nothing Then Err.Raise 5, , "Layout not found: " & T(s.Cells(r, 7).Value2)
        If l.ModelType Then Err.Raise 5, , "Model cannot be changed"
        Select Case action
        Case "UPDATE"
            Set b = RowFrame(l, s, r)
            If b Is Nothing Then
                If UCase$(RequestedFrame(s, r)) = "NONE" Then Exit Sub
                Err.Raise 5, , "Matching title block not found"
            End If
            If UCase$(RequestedFrame(s, r)) = "NONE" Then Err.Raise 5, , "Use Reload frame to remove existing frame explicitly"
            Set d = AttrDict(b)
            If d.Count = 0 Then Err.Raise 5, , "No mapped editable attributes; check Config"
            For Each k In d.Keys
                v = TagVal(s, r, CStr(k))
                If v = "!CLEAR" And (k = "NUMBER" Or k = "TITLE" Or k = "SCALE" Or k = "PAPER") Then Err.Raise 5, , "Required field cannot be cleared"
            Next
        Case "RELOAD"
            CheckTemplate doc, s, r, True
        Case "VIEWPORT"
            If Len(T(s.Cells(r, 13).Value2)) = 0 Then Err.Raise 5, , "Pick rectangle or fill M:P first"
        Case "PDF"
            v = PdfStem(s, r)
            If StrComp(l.ConfigName, Config("PC3", "AutoCAD PDF (General Documentation).pc3"), vbTextCompare) <> 0 Then Err.Raise 5, , "Layout is not using the configured PDF device"
        Case "PUBLISH"
            If Not doc.Saved Then Err.Raise 5, , "Save reviewed DWG changes yourself before multi-sheet publish"
            If StrComp(l.ConfigName, Config("PC3", "AutoCAD PDF (General Documentation).pc3"), vbTextCompare) <> 0 Then Err.Raise 5, , "Layout is not using the configured PDF device"
        End Select
    End Select
End Sub

Public Sub PickModelRect()
    ' Exactly one selected row. GetPoint returns WCS; write Excel only after both picks.
    On Error GoTo failed
    Dim s As Worksheet, app As Object, doc As Object, was As Object, model As Object
    Dim a As Variant, b As Variant, r As Long, selectedRow As Long, previousSpace As Long, previousMSpace As Boolean
    Dim n As Long, msg As String
    Set s = WS(SHEETS_NAME)
    For r = FIRST_ROW To LastRow(s)
        If Selected(s.Cells(r, 1).Value2) Then
            If selectedRow > 0 Then Err.Raise 5, , "Select exactly one row for picking a rectangle"
            selectedRow = r
        End If
    Next
    If selectedRow = 0 Then Err.Raise 5, , "Select one row first"
    Set app = CadApp()
    Set doc = GetOpenDoc(app, RowDwg(s, selectedRow))
    If CLng(doc.GetVariable("CMDACTIVE")) <> 0 Then Err.Raise 5, , "Finish the current command first"
    doc.Activate
    Set was = doc.ActiveLayout
    previousSpace = doc.ActiveSpace
    If previousSpace = 0 Then previousMSpace = doc.MSpace
    For Each model In doc.Layouts
        If model.ModelType Then Exit For
    Next
    Set doc.ActiveLayout = model
    doc.ActiveSpace = 1
    MsgBox "Switch to AutoCAD and pick two opposite corners in model space. Esc cancels without writing.", vbInformation
    a = doc.Utility.GetPoint(, vbCrLf & "Pick first corner: ")
    b = doc.Utility.GetPoint(a, vbCrLf & "Pick opposite corner: ")
    If Abs(CDbl(a(0)) - CDbl(b(0))) < 0.000001 Or Abs(CDbl(a(1)) - CDbl(b(1))) < 0.000001 Then Err.Raise 5, , "Rectangle has zero area"
    If Abs(CDbl(a(2)) - CDbl(b(2))) > 0.000001 Then Err.Raise 5, , "Use a planar XY rectangle"
    s.Cells(selectedRow, 13).Value2 = Application.Min(a(0), b(0))
    s.Cells(selectedRow, 14).Value2 = Application.Min(a(1), b(1))
    s.Cells(selectedRow, 15).Value2 = Application.Max(a(0), b(0))
    s.Cells(selectedRow, 16).Value2 = Application.Max(a(1), b(1))
    RowStatus s, selectedRow, "PICK", "OK", "WCS rectangle recorded; no drawing geometry changed"
    GoTo restore
failed:
    n = Err.Number: msg = Err.Description
restore:
    On Error Resume Next
    If Not was Is Nothing Then
        Set doc.ActiveLayout = was
        doc.ActiveSpace = previousSpace
        If previousSpace = 0 Then doc.MSpace = previousMSpace
    End If
    On Error GoTo 0
    If n <> 0 Then MsgBox "Pick cancelled/stopped: " & msg, vbExclamation
End Sub

Private Sub SortSelectedTabs(ByVal s As Worksheet, ByVal app As Object, ByVal valid As Object, ByVal backed As Object)
    Dim paths As Object, p As Variant, pRow As Variant, r As Long, n As Long, i As Long, j As Long
    Dim doc As Object, l As Object, chosen As Collection, names() As String, orig() As String, selectedNames As Object
    Set paths = CreateObject("Scripting.Dictionary"): paths.CompareMode = vbTextCompare
    For r = FIRST_ROW To LastRow(s)
        If valid.Exists(CStr(r)) Then
            If Not paths.Exists(RowDwg(s, r)) Then paths.Add RowDwg(s, r), True
        End If
    Next
    For Each p In paths.Keys
        Set doc = GetOpenDoc(app, CStr(p))
        Set chosen = New Collection
        Set selectedNames = CreateObject("Scripting.Dictionary"): selectedNames.CompareMode = vbTextCompare
        For r = FIRST_ROW To LastRow(s)
            If valid.Exists(CStr(r)) Then
                If StrComp(RowDwg(s, r), CStr(p), vbTextCompare) = 0 Then
                    chosen.Add T(s.Cells(r, 7).Value2)
                    selectedNames.Add T(s.Cells(r, 7).Value2), r
                End If
            End If
        Next
        n = doc.Layouts.Count - 1
        ReDim names(1 To n): ReDim orig(1 To n)
        For Each l In doc.Layouts
            If Not l.ModelType Then
                i = l.TabOrder
                If i < 1 Or i > n Then Err.Raise 5, , "Invalid CAD tab order"
                If Len(orig(i)) > 0 Then Err.Raise 5, , "Duplicate CAD tab order"
                orig(i) = l.Name
            End If
        Next
        j = 1
        For i = 1 To n
            If selectedNames.Exists(orig(i)) Then
                names(i) = chosen(j): j = j + 1
            Else
                names(i) = orig(i)
            End If
        Next
        If Not backed.Exists(CStr(p)) Then Err.Raise 5, , "Backup missing for selected drawing"
        doc.Activate
        doc.StartUndoMark
        On Error GoTo sortFailed
        For i = 1 To n
            Set l = doc.Layouts.Item(names(i))
            If l.TabOrder <> i Then l.TabOrder = i
        Next
        For i = 1 To n
            Set l = doc.Layouts.Item(names(i))
            If l.TabOrder <> i Then Err.Raise 5, , "Tab order verification failed"
        Next
        doc.EndUndoMark
        On Error GoTo 0
        For Each pRow In selectedNames.Keys
            RowStatus s, CLng(selectedNames(pRow)), "SORT", "OK", "Tab order updated; review and save manually"
        Next
    Next
    MsgBox "Selected tabs sorted in worksheet order. Unselected final positions preserved.", vbInformation
    Exit Sub
sortFailed:
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    For i = 1 To n
        Set l = doc.Layouts.Item(orig(i))
        l.TabOrder = i
    Next
    doc.EndUndoMark
    On Error GoTo 0
    Err.Raise 5, , "Sort stopped; check open drawing and backup: " & msg
End Sub

Private Function DsdValue(ByVal value As String) As String
    If InStr(value, vbCr) > 0 Or InStr(value, vbLf) > 0 Or InStr(value, Chr$(0)) > 0 Or InStr(value, """") > 0 Or InStr(value, "[") > 0 Or InStr(value, "]") > 0 Then Err.Raise 5, , "Unsupported DSD character in path or layout"
    DsdValue = value
End Function

Private Function LispString(ByVal value As String) As String
    LispString = """" & Replace(DsdValue(value), "\", "/") & """"
End Function

Private Function JobFolder(ByVal parent As String, ByVal prefix As String) As String
    Dim f As Object, dir As String
    Set f = FS()
    Do
        dir = f.BuildPath(parent, prefix & "_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & f.GetBaseName(f.GetTempName))
    Loop While f.FolderExists(dir) Or f.FileExists(dir)
    f.CreateFolder dir
    JobFolder = dir
End Function

Private Sub WriteAnsiChecked(ByVal path As String, ByVal contents As String)
    ' Round trip using current Windows code page; never silently corrupt Chinese paths.
    Dim f As Object, stream As Object, got As String
    Set f = FS()
    Set stream = f.CreateTextFile(path, False, False)
    stream.Write contents
    stream.Close
    Set stream = f.OpenTextFile(path, 1, False, 0)
    got = stream.ReadAll
    stream.Close
    If StrComp(got, contents, vbBinaryCompare) <> 0 Then Err.Raise 5, , "Text cannot be represented in current Windows code page; use ASCII paths or matching system locale"
End Sub

Private Sub PublishSelected(ByVal s As Worksheet, ByVal app As Object, ByVal valid As Object)
    ' Native AutoCAD multi-PDF DSD. Unique job directory avoids existing PDF/CSV overwrites.
    ' SendCommand may return before completion; never report OK merely because it returned.
    Dim job As String, dsd As String, pdf As String, report As String, content As String, stem As String
    Dim r As Long, count As Long, doc As Object, host As Object, command As String, p As String
    Dim nl As String
    nl = vbCrLf
    stem = Config("PUBLISH_NAME", "DrawingSet")
    If Not SafeName(stem) Then Err.Raise 5, , "Invalid PUBLISH_NAME"
    job = JobFolder(OutputFolder(), "publish")
    dsd = JoinPath(job, "selected.dsd")
    report = JoinPath(job, "selected.csv")
    pdf = JoinPath(job, stem & ".pdf")
    content = "[DWF6Version]" & nl & "Ver=1" & nl & "[DWF6MinorVersion]" & nl & "MinorVer=1" & nl
    For r = FIRST_ROW To LastRow(s)
        If valid.Exists(CStr(r)) Then
            p = RowDwg(s, r)
            Set doc = GetOpenDoc(app, p)
            If Not doc.Saved Then Err.Raise 5, , "Save the reviewed DWG first"
            If host Is Nothing Then Set host = doc
            count = count + 1
            content = content & "[DWF6Sheet:" & Format$(count, "0000") & "-" & DsdValue(T(s.Cells(r, 3).Value2)) & "]" & nl
            content = content & "DWG=" & DsdValue(p) & nl & "Layout=" & DsdValue(T(s.Cells(r, 7).Value2)) & nl
            content = content & "Setup=" & nl & "OriginalSheetPath=" & DsdValue(p) & nl & "Has Plot Port=0" & nl & "Has3DDWF=0" & nl
        End If
    Next
    content = content & "[Target]" & nl & "Type=6" & nl & "DWF=" & DsdValue(pdf) & nl & "OUT=" & DsdValue(job & "\") & nl & "PWD=" & nl
    content = content & "[AutoCAD Block Data]" & nl & "IncludeBlockInfo=0" & nl & "BlockTmplFilePath=" & nl
    content = content & "[SheetSet Properties]" & nl & "IsSheetSet=FALSE" & nl & "IsHomogeneous=FALSE" & nl & "SheetSet Name=" & nl
    content = content & "NoOfCopies=1" & nl & "PlotStampOn=FALSE" & nl & "ViewFile=FALSE" & nl & "JobID=0" & nl & "SelectionSetName=" & nl
    content = content & "AcadProfile=" & nl & "CategoryName=" & nl & "LogFilePath=" & DsdValue(report) & nl & "IncludeLayer=TRUE" & nl
    content = content & "LineMerge=FALSE" & nl & "PromptForDwfName=FALSE" & nl & "PwdProtectPublishedDWF=FALSE" & nl & "PromptForPwd=FALSE" & nl
    WriteAnsiChecked dsd, content
    host.Activate
    ' Restore variables inside the command, not in Excel before an asynchronous command finishes.
    command = "((lambda (fd bg / result) (setvar ""FILEDIA"" 0) (setvar ""BACKGROUNDPLOT"" 0) "
    command = command & "(setq result (vl-catch-all-apply 'command-s (list ""_.-PUBLISH"" " & LispString(dsd) & "))) "
    command = command & "(setvar ""FILEDIA"" fd) (setvar ""BACKGROUNDPLOT"" bg) (if (vl-catch-all-error-p result) (princ (vl-catch-all-error-message result))) (princ)) "
    command = command & "(getvar ""FILEDIA"") (getvar ""BACKGROUNDPLOT""))"
    LogLine "PUBLISH", 0, "DSD", dsd
    LogLine "PUBLISH", 0, "EXPECTED", pdf & " | " & count & " sheet(s); inspect CSV: " & report
    host.SendCommand command & vbCr
    For r = FIRST_ROW To LastRow(s)
        If valid.Exists(CStr(r)) Then RowStatus s, r, "PUBLISH", "SUBMITTED", pdf
    Next
    MsgBox "Native publish submitted. Check AutoCAD's publish report, PDF page count and order. Output: " & job, vbInformation
End Sub


Private Function RequestedFrame(ByVal s As Worksheet, ByVal r As Long) As String
    Dim mode As String
    mode = UCase$(T(s.Cells(r, COL_FRAME_MODE).Value2))
    Select Case mode
    Case "", "FRAME": RequestedFrame = BlockForPaper(T(s.Cells(r, 6).Value2))
    Case "NONE": RequestedFrame = "NONE"
    Case Else: Err.Raise 5, , "Frame mode must be FRAME or NONE"
    End Select
End Function

Private Function ImportedFrame(ByVal l As Object, ByVal paper As String) As Object
    Dim e As Object, nm As String, configured As String
    configured = BlockForPaper(paper)
    For Each e In l.Block
        If e.ObjectName = "AcDbBlockReference" Then
            nm = e.Name
            On Error Resume Next
            nm = e.EffectiveName
            On Error GoTo 0
            If (UCase$(configured) <> "NONE" And StrComp(nm, configured, vbTextCompare) = 0) Or Left$(UCase$(nm), Len("CLM_R_" & paper & "_")) = "CLM_R_" & paper & "_" Then
                If Not ImportedFrame Is Nothing Then Err.Raise 5, , "Multiple matching frames; identify the intended frame first"
                Set ImportedFrame = e
            End If
        End If
    Next
End Function

Private Function RowFrame(ByVal l As Object, ByVal s As Worksheet, ByVal r As Long) As Object
    Dim name As String
    name = T(s.Cells(r, COL_FRAME).Value2)
    If Len(name) > 0 Then
        Set RowFrame = MarkBlock(l, name)
        If RowFrame Is Nothing Then Err.Raise 5, , "Recorded title block not found; inspect AC"
    Else
        Set RowFrame = ImportedFrame(l, UCase$(T(s.Cells(r, 6).Value2)))
    End If
End Function

Private Sub SetFrameLayer(ByVal doc As Object, ByVal block As Object)
    Dim name As String, layer As Object
    name = Config("FRAME_LAYER")
    If Len(name) = 0 Then Exit Sub
    If Not SafeName(name) Then Err.Raise 5, , "Invalid frame layer"
    On Error Resume Next
    Set layer = doc.Layers.Item(name)
    On Error GoTo 0
    If layer Is Nothing Then Set layer = doc.Layers.Add(name)
    If layer.Lock Then Err.Raise 5, , "Frame layer is locked"
    block.Layer = name
End Sub

Private Sub CheckTemplate(ByVal doc As Object, ByVal s As Worksheet, ByVal r As Long, ByVal replacing As Boolean)
    Dim name As String, paper As String, path As String, b As Object
    paper = UCase$(T(s.Cells(r, 6).Value2))
    name = RequestedFrame(s, r)
    If UCase$(name) = "NONE" Then Exit Sub
    If Not SafeName(name) Then Err.Raise 5, , "Invalid configured block name"
    path = ResolvePath(PaperSetting("TEMPLATE", paper))
    If Len(path) > 0 Then
        If LCase$(Right$(path, 4)) <> ".dwg" Or Not ExistsFile(path) Then Err.Raise 5, , "Invalid title-block DWG: " & path
        If StrComp(path, doc.FullName, vbTextCompare) = 0 Then Err.Raise 5, , "Use a separate self-contained title-block DWG"
        Exit Sub
    End If
    If replacing Then Err.Raise 5, , "Provide template DWG for " & paper
    If StrComp(name, B_MARK & "_" & paper, vbTextCompare) = 0 Then Exit Sub
    On Error Resume Next
    Set b = doc.Blocks.Item(name)
    On Error GoTo 0
    If b Is Nothing Then Err.Raise 5, , "Missing title-block definition: " & name
End Sub

Private Sub CopyMatchingAttributes(ByVal oldBlock As Object, ByVal newBlock As Object)
    Dim values As Object, a As Variant, x As Variant
    If oldBlock Is Nothing Then Exit Sub
    If Not oldBlock.HasAttributes Or Not newBlock.HasAttributes Then Exit Sub
    Set values = CreateObject("Scripting.Dictionary"): values.CompareMode = vbTextCompare
    a = oldBlock.GetAttributes
    For Each x In a
        If values.Exists(x.TagString) Then Err.Raise 5, , "Duplicate old attribute tag"
        values.Add x.TagString, x.TextString
    Next
    a = newBlock.GetAttributes
    For Each x In a
        If values.Exists(x.TagString) Then
            x.TextString = values(x.TagString)
            x.Update
        End If
    Next
End Sub

Private Sub ReplaceFrame(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long)
    ' Versioned, staged replacement of only the selected block reference.
    ' Old definition is never overwritten or globally ATTSYNC'ed; unrelated references are unchanged.
    Dim oldBlock As Object, newBlock As Object, existing As Object, f As Object
    Dim paper As String, name As String, dest As String, source As String, base As String
    Dim factor As Double, pos As Variant, rotation As Double, oldLayer As String
    Dim n As Long, msg As String, oldRemoved As Boolean
    Set oldBlock = RowFrame(l, s, r)
    paper = UCase$(T(s.Cells(r, 6).Value2))
    If UCase$(RequestedFrame(s, r)) = "NONE" Then
        If oldBlock Is Nothing Then Err.Raise 5, , "No identified old title block to remove"
        oldBlock.Delete
        s.Cells(r, COL_FRAME).ClearContents
        Exit Sub
    End If
    name = StagedFrameSource(doc, paper)
    factor = FrameFactor(s, r)
    pos = Pt(0, 0)
    If Not oldBlock Is Nothing Then
        pos = oldBlock.InsertionPoint
        rotation = oldBlock.Rotation
        oldLayer = oldBlock.Layer
    End If
    On Error GoTo failed
    Set newBlock = l.Block.InsertBlock(pos, name, factor, factor, factor, rotation)
    CopyMatchingAttributes oldBlock, newBlock
    Dim mapped As Object
    Set mapped = AttrDict(newBlock)
    If mapped.Count > 0 Then ApplyAttrs newBlock, s, r, True
    If Len(oldLayer) > 0 Then newBlock.Layer = oldLayer
    SetFrameLayer doc, newBlock
    If Not oldBlock Is Nothing Then
        oldBlock.Delete
        oldRemoved = True
    End If
    s.Cells(r, COL_FRAME).Value2 = newBlock.Name
    doc.Regen 1
    Exit Sub
failed:
    n = Err.Number: msg = Err.Description
    On Error Resume Next
    If Not newBlock Is Nothing And Not oldRemoved Then newBlock.Delete
    On Error GoTo 0
    Err.Raise n, , "Frame replacement stopped: " & msg
End Sub

Private Sub ReplaceViewport(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long)
    Dim old As Object, fresh As Object, e As Object, handle As String, w As Double, h As Double
    Dim n As Long, msg As String, oldRemoved As Boolean
    handle = T(s.Cells(r, COL_VIEWPORT).Value2)
    If Len(handle) > 0 Then
        For Each e In l.Block
            If e.ObjectName = "AcDbViewport" And StrComp(e.Handle, handle, vbTextCompare) = 0 Then Set old = e
        Next
        If old Is Nothing Then Err.Raise 5, , "Managed viewport handle is stale; inspect layout and clear AF if appropriate"
    End If
    PaperSize T(s.Cells(r, 6).Value2), w, h
    On Error GoTo failed
    Set fresh = AddViewport(doc, l, s, r, w, h)
    If fresh Is Nothing Then Err.Raise 5, , "No rectangle"
    If Not old Is Nothing Then
        old.Delete
        oldRemoved = True
    End If
    s.Cells(r, COL_VIEWPORT).Value2 = fresh.Handle
    doc.Regen 1
    Exit Sub
failed:
    n = Err.Number: msg = Err.Description
    On Error Resume Next
    doc.MSpace = False
    If Not fresh Is Nothing And Not oldRemoved Then fresh.Delete
    On Error GoTo 0
    Err.Raise n, , "Viewport replacement stopped: " & msg
End Sub

Public Sub SortRegister()
    On Error GoTo failed
    Dim s As Worksheet, last As Long, r As Long, k As String, seen As Object
    Set s = WS(SHEETS_NAME)
    last = LastRow(s)
    If last < FIRST_ROW Then Exit Sub
    Set seen = CreateObject("Scripting.Dictionary")
    For r = FIRST_ROW To last
        If Len(T(s.Cells(r, 3).Value2)) > 0 Or Len(T(s.Cells(r, 7).Value2)) > 0 Then
            k = T(s.Cells(r, COL_ORDER).Value2)
            If Not IsNumeric(k) Then Err.Raise 5, , "Fill numeric sequence in AE for every populated row"
            If seen.Exists(CStr(CDbl(k))) Then Err.Raise 5, , "Duplicate sequence in AE"
            seen.Add CStr(CDbl(k)), True
        End If
    Next
    If MsgBox("Sort entire worksheet rows by AE? CAD is not changed.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    s.Range("A4:BZ" & last).Sort Key1:=s.Range("AE5"), Order1:=xlAscending, Header:=xlYes
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub ResetRegister()
    Dim s As Worksheet, last As Long
    Set s = WS(SHEETS_NAME)
    last = LastRow(s)
    If last < FIRST_ROW Then Exit Sub
    If MsgBox("Clear all register inputs and statuses? Save a workbook copy first. CAD files, Config and Log will not be changed.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    s.Range("A" & FIRST_ROW & ":BZ" & last).ClearContents
    LogLine "RESET", 0, "OK", "Register cleared; DWGs untouched"
End Sub

Public Sub GenerateLayoutNames()
    Dim s As Worksheet, r As Long, name As String
    Set s = WS(SHEETS_NAME)
    For r = FIRST_ROW To LastRow(s)
        If Selected(s.Cells(r, 1).Value2) And Len(T(s.Cells(r, 7).Value2)) = 0 Then
            If Len(T(s.Cells(r, 3).Value2)) = 0 Or Len(T(s.Cells(r, 4).Value2)) = 0 Then GoTo nextName
            name = T(s.Cells(r, 3).Value2) & "_" & T(s.Cells(r, 4).Value2)
            If SafeName(name) Then
                s.Cells(r, 7).Value2 = name
            Else
                RowStatus s, r, "NAME", "BLOCKED", "Invalid generated layout name; fill G manually"
            End If
        End If
nextName:
    Next
End Sub

Private Function ValidAttTag(ByVal tag As String) As Boolean
    Dim i As Long, a As String
    If Len(tag) < 1 Or Len(tag) > 64 Then Exit Function
    For i = 1 To Len(tag)
        a = Mid$(tag, i, 1)
        If i = 1 Then
            If a < "A" Or a > "Z" Then Exit Function
        Else
            If Not (a >= "A" And a <= "Z") And Not (a >= "0" And a <= "9") And a <> "_" Then Exit Function
        End If
    Next
    ValidAttTag = True
End Function

Private Function MapLast(ByVal sh As Worksheet) As Long
    MapLast = sh.Cells(sh.Rows.Count, 4).End(xlUp).Row
    If MapLast > MAX_ROWS Then Err.Raise 5, , "Mapping table exceeds limit"
End Function

Private Function MapRow(ByVal sh As Worksheet, ByVal tag As String) As Long
    Dim r As Long
    For r = 4 To MapLast(sh)
        If StrComp(T(sh.Cells(r, 4).Value2), tag, vbTextCompare) = 0 Then
            MapRow = r
            Exit Function
        End If
    Next
End Function

Public Sub AddAttributeTag()
    On Error GoTo failed
    Dim tag As Variant, displayLabel As Variant, value As Variant, sh As Worksheet, r As Long, m As Long
    tag = Application.InputBox("Attribute tag (ASCII A-Z, digits, underscore; starts with a letter)", "New tag", Type:=2)
    If VarType(tag) = vbBoolean Then Exit Sub
    tag = UCase$(T(tag))
    If Not ValidAttTag(CStr(tag)) Then Err.Raise 5, , "Invalid attribute tag"
    Set sh = WS(CONFIG_NAME)
    If MapRow(sh, CStr(tag)) > 0 Or KnownBuiltin(CStr(tag)) Then Err.Raise 5, , "Tag already registered"
    displayLabel = Application.InputBox("Display label, e.g. Reviewer", "New tag", Type:=2)
    If VarType(displayLabel) = vbBoolean Then Exit Sub
    If Len(T(displayLabel)) = 0 Then Err.Raise 5, , "Label required"
    value = Application.InputBox("Initial common value (optional)", "New tag", Type:=2)
    If VarType(value) = vbBoolean Then Exit Sub
    r = 40
    Do While Len(T(sh.Cells(r, 1).Value2)) > 0 Or Len(T(sh.Cells(r, 2).Value2)) > 0
        r = r + 1
        If r > MAX_ROWS Then Err.Raise 5, , "No free common field slot"
    Loop
    m = MapLast(sh) + 1
    sh.Range("A" & r & ":B" & r).NumberFormat = "@"
    sh.Cells(r, 1).Value2 = T(displayLabel)
    sh.Cells(r, 2).Value2 = T(value)
    sh.Range("D" & m & ":F" & m).NumberFormat = "@"
    sh.Cells(m, 4).Value2 = CStr(tag)
    sh.Cells(m, 5).Value2 = "CELL:B" & r
    sh.Cells(m, 6).Value2 = T(displayLabel)
    MsgBox "Tag registered. Generate ATTDEF kit and add it to your frame DWG, then reload frames.", vbInformation
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub DeleteAttributeTag()
    On Error GoTo failed
    Dim tag As Variant, sh As Worksheet, r As Long, m As Long, source As String, a As String, used As Boolean
    Set sh = WS(CONFIG_NAME)
    tag = Application.InputBox("Enter an actual custom tag shown in Config column D", "Delete mapping", Type:=2)
    If VarType(tag) = vbBoolean Then Exit Sub
    r = MapRow(sh, UCase$(T(tag)))
    If r = 0 Then Err.Raise 5, , "Tag not found"
    source = UCase$(T(sh.Cells(r, 5).Value2))
    If KnownBuiltin(source) Then Err.Raise 5, , "Standard field mapping cannot be removed here"
    If MsgBox("Remove this custom mapping? CAD attributes will NOT be deleted.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    If Left$(source, 5) = "CELL:" Then
        a = CommonAddress(source)
        For m = 4 To MapLast(sh)
            If m <> r And StrComp(T(sh.Cells(m, 5).Value2), source, vbTextCompare) = 0 Then used = True
        Next
        If Not used Then
            sh.Range(a).Offset(0, -1).ClearContents
            sh.Range(a).ClearContents
        End If
    End If
    sh.Range("D" & r & ":F" & r).ClearContents
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Private Function DxfPair(ByVal code As Long, ByVal value As String) As String
    DxfPair = CStr(code) & vbCrLf & value & vbCrLf
End Function

Public Sub GenerateAttdefKit()
    On Error GoTo failed
    Dim sh As Worksheet, r As Long, tag As String, d As Object, contents As String, y As Long, file As String
    Set sh = WS(CONFIG_NAME)
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    contents = DxfPair(0, "SECTION") & DxfPair(2, "HEADER") & DxfPair(9, "$ACADVER") & DxfPair(1, "AC1009") & DxfPair(0, "ENDSEC")
    contents = contents & DxfPair(0, "SECTION") & DxfPair(2, "ENTITIES")
    For r = 4 To MapLast(sh)
        tag = UCase$(T(sh.Cells(r, 4).Value2))
        If Len(tag) > 0 Then
            If Not ValidAttTag(tag) Or d.Exists(tag) Then Err.Raise 5, , "Invalid or duplicate tag in Config"
            If Not KnownTag(UCase$(T(sh.Cells(r, 5).Value2))) Then Err.Raise 5, , "Invalid mapping for tag " & tag
            d.Add tag, True
            contents = contents & DxfPair(0, "ATTDEF") & DxfPair(8, "0") & DxfPair(10, "0") & DxfPair(20, CStr(y)) & DxfPair(30, "0")
            contents = contents & DxfPair(40, "3.5") & DxfPair(1, tag) & DxfPair(2, tag) & DxfPair(3, tag) & DxfPair(70, "0")
            y = y - 8
        End If
    Next
    contents = contents & DxfPair(0, "ENDSEC") & DxfPair(0, "EOF")
    file = UniqueFile(JoinPath(OutputFolder(), "ATTDEF_KIT.dxf"))
    WriteAnsiChecked file, contents
    LogLine "ATTDEF", 0, "OK", file
    MsgBox "Open the DXF in AutoCAD; copy the required ATTDEF entities into your own title-block DWG.", vbInformation
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub ImportProjectInfo()
    ' Explicit local UTF-8 text, KEY=VALUE lines; never import arbitrary executable formulas.
    On Error GoTo failed
    Dim filename As Variant, stream As Object, content As String, lines As Variant, line As Variant, at As Long
    Dim k As String, v As String, sh As Worksheet, rows As Object, values As Object, r As Long, key As Variant, preview As String
    filename = Application.GetOpenFilename("UTF-8 text (*.txt),*.txt", , "Select project information")
    If VarType(filename) = vbBoolean Then Exit Sub
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2: stream.Charset = "utf-8": stream.Open: stream.LoadFromFile CStr(filename)
    If stream.Size > 1048576 Then stream.Close: Err.Raise 5, , "Project info file exceeds 1 MB"
    content = stream.ReadText: stream.Close
    Set sh = WS(CONFIG_NAME)
    Set rows = CreateObject("Scripting.Dictionary"): rows.CompareMode = vbTextCompare
    Set values = CreateObject("Scripting.Dictionary"): values.CompareMode = vbTextCompare
    For r = 4 To 38
        k = T(sh.Cells(r, 1).Value2)
        If k = "PROJECT_DEFAULT" Or k = "REV_DEFAULT" Or k = "DATE_DEFAULT" Or k = "DESIGNER_DEFAULT" Then rows.Add k, r
    Next
    Dim m As Long, field As String, cellAddress As String
    For m = 4 To MapLast(sh)
        field = UCase$(T(sh.Cells(m, 5).Value2))
        If Left$(field, 5) = "CELL:" Then
            cellAddress = CommonAddress(field)
            r = sh.Range(cellAddress).Row
            k = T(sh.Cells(r, 1).Value2)
            If Len(k) > 0 Then
                If rows.Exists(k) Then
                    If CLng(rows(k)) <> r Then Err.Raise 5, , "Duplicate project field label"
                Else
                    rows.Add k, r
                End If
            End If
        End If
    Next
    lines = Split(Replace(content, vbCrLf, vbLf), vbLf)
    For Each line In lines
        at = InStr(CStr(line), "=")
        If at > 0 Then
            k = Trim$(Left$(CStr(line), at - 1)): v = Trim$(Mid$(CStr(line), at + 1))
            Select Case k
            Case "PROJECT", ChrW(&H5DE5&) & ChrW(&H4E8B&) & ChrW(&H540D&) & ChrW(&H79F0&), ChrW(&H9879&) & ChrW(&H76EE&) & ChrW(&H540D&) & ChrW(&H79F0&): k = "PROJECT_DEFAULT"
            Case "REV": k = "REV_DEFAULT"
            Case "DATE": k = "DATE_DEFAULT"
            Case "DESIGNER": k = "DESIGNER_DEFAULT"
            End Select
            If rows.Exists(k) And Len(v) > 0 Then
                If v = "!CLEAR" Then Err.Raise 5, , "Imported clear token is not permitted"
                If values.Exists(k) Then Err.Raise 5, , "Duplicate imported key"
                values.Add k, v
                If Len(preview) < 800 Then preview = preview & k & "=" & Left$(v, 80) & vbCrLf
            End If
        End If
    Next
    If values.Count = 0 Then Err.Raise 5, , "No matching nonempty fields"
    If MsgBox("Import " & values.Count & " project fields into Config only?" & vbCrLf & preview, vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    For Each key In values.Keys
        r = CLng(rows(key))
        sh.Cells(r, 2).NumberFormat = "@"
        sh.Cells(r, 2).Value2 = CStr(values(key))
    Next
    LogLine "PROJECT_IMPORT", 0, "OK", CStr(values.Count) & " project fields updated; CAD untouched"
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub CreateDemoDWGs()
    ' Create new synthetic DWGs through AutoCAD itself. Never Save/SaveAs an existing project.
    On Error GoTo failed
    Dim app As Object, demoDoc As Object, e As Object, dir As String, file As String
    Dim s As Worksheet, sh As Worksheet, r As Long, i As Long, row As Long, paper As String, w As Double, h As Double
    Dim b As Object, entity As Object, data(0 To 7) As Double, dx As Double, dy As Double, p As Variant
    If Config("DEMO_MODE") <> "Y" Then Err.Raise 5, , "Demo generation is available only in the demo workbook"
    Set s = WS(SHEETS_NAME)
    If T(s.Cells(FIRST_ROW, 3).Value2) <> "A-01" Or T(s.Cells(FIRST_ROW + 1, 3).Value2) <> "A-02" Then Err.Raise 5, , "Use a fresh demo workbook"
    If MsgBox("Generate two new synthetic DWGs and four blank frame-template DWGs in a unique output folder? Demo rows will point to those new files.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    Set app = CadApp()
    dir = JobFolder(OutputFolder(), "demo")
    For i = 1 To 2
        Set demoDoc = app.Documents.Add
        demoDoc.SetVariable "INSUNITS", 4
        If i = 1 Then dx = 16000: dy = 10000 Else dx = 12000: dy = 7000
        AddLine demoDoc.ModelSpace, 0, 0, dx, 0
        AddLine demoDoc.ModelSpace, dx, 0, dx, dy
        AddLine demoDoc.ModelSpace, dx, dy, 0, dy
        AddLine demoDoc.ModelSpace, 0, dy, 0, 0
        AddLine demoDoc.ModelSpace, dx / 2, 0, dx / 2, dy
        AddLine demoDoc.ModelSpace, 0, dy / 2, dx, dy / 2
        file = JoinPath(dir, "demo_" & Format$(i, "00") & ".dwg")
        If ExistsFile(file) Then Err.Raise 5, , "Demo filename unexpectedly exists"
        demoDoc.SaveAs file
        row = FIRST_ROW + i - 1
        s.Cells(row, 2).NumberFormat = "@"
        s.Cells(row, 2).Value2 = file
        s.Cells(row, 13).Value2 = 0
        s.Cells(row, 14).Value2 = 0
        s.Cells(row, 15).Value2 = dx
        s.Cells(row, 16).Value2 = dy
        s.Cells(row, 1).Value2 = "N"
        s.Cells(row, COL_FRAME).ClearContents
        s.Cells(row, COL_VIEWPORT).ClearContents
        s.Cells(row, COL_ORDER).Value2 = i
        Set demoDoc = Nothing
    Next
    For Each p In Array("A1", "A2", "A3", "A4")
        paper = CStr(p)
        Set demoDoc = app.Documents.Add
        demoDoc.SetVariable "INSUNITS", 4
        Set b = demoDoc.Blocks.Item(BuiltinBlock(demoDoc, paper))
        ' Copy the source definition's entities into model space as direct geometry/ATTDEF.
        Dim objects() As Object, copied As Variant
        ReDim objects(0 To b.Count - 1)
        For i = 0 To b.Count - 1
            Set objects(i) = b.Item(i)
        Next
        copied = demoDoc.CopyObjects(objects, demoDoc.ModelSpace)
        file = JoinPath(dir, "TITLE_" & paper & ".dwg")
        If ExistsFile(file) Then Err.Raise 5, , "Demo filename unexpectedly exists"
        demoDoc.SaveAs file
        demoDoc.Close False
        Set demoDoc = Nothing
    Next
    LogLine "DEMO", 0, "OK", dir
    MsgBox "New demo DWGs opened. Four frame DWGs in " & dir & ". Select demo rows and create layouts.", vbInformation
    Exit Sub
failed:
    MsgBox "Demo generation stopped: " & Err.Description & ". Review generated files / unsaved new drawing.", vbExclamation
End Sub

Private Function LayoutAtTab(ByVal doc As Object, ByVal tabIndex As Long) As Object
    Dim l As Object
    For Each l In doc.Layouts
        If Not l.ModelType And l.TabOrder = tabIndex Then
            Set LayoutAtTab = l
            Exit Function
        End If
    Next
    Err.Raise 5, , "Invalid layout tab order"
End Function

Public Sub SelfTest()
    ' A small native Excel smoke test with no CAD, file I/O or worksheet edits.
    On Error GoTo failed
    If Abs(ScaleDenom("1:75") - 75#) > 0.000001 Then Err.Raise 5, , "Scale parser"
    If SafeName("bad/name") Or SafeName("CON") Or Not SafeName("A-01") Then Err.Raise 5, , "Safe filename"
    If ExtraColumn("COL:AA") <> 27 Or ExtraColumn("COL:BZ") <> 78 Or CommonAddress("CELL:B40") <> "B40" Then Err.Raise 5, , "Mapping"
    If DxfPair(2, "CHECKER") <> ("2" & vbCrLf & "CHECKER" & vbCrLf) Then Err.Raise 5, , "DXF writer"
    If DsdValue("Sheet A-01") <> "Sheet A-01" Then Err.Raise 5, , "DSD field"
    If Not ValidAttTag("CHECKER_2") Or ValidAttTag("2CHECKER") Then Err.Raise 5, , "Attribute tag"
    MsgBox "VBA smoke test passed (no CAD connection). Continue with Windows acceptance checklist.", vbInformation
    Exit Sub
failed:
    MsgBox "VBA self-test failed: " & Err.Description, vbCritical
End Sub

Public Sub RenumberRegister()
    Dim s As Worksheet, r As Long, seq As Long
    Set s = WS(SHEETS_NAME)
    If MsgBox("Assign sequential numbers in AE in current row order? CAD is not changed.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    For r = FIRST_ROW To LastRow(s)
        If Len(T(s.Cells(r, 3).Value2)) > 0 Or Len(T(s.Cells(r, 7).Value2)) > 0 Then
            seq = seq + 1
            s.Cells(r, COL_ORDER).Value2 = seq
        End If
    Next
End Sub
