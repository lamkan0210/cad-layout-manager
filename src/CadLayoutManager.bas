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
Private Const MAX_CUSTOM_COLUMNS As Long = 78
Private Const COL_ALIGN As Long = 79
Private Const COL_COMMON_MODE As Long = 80
Private Const COL_ACTUAL_PAPER As Long = 81
Private Const MAX_COLUMNS As Long = 81
Private Const PUBLISH_NAME As String = "Publish"
Private reloadDir As String
Private Const acMillimeters As Long = 1
Private Const ac0degrees As Long = 0
Private Const ac90degrees As Long = 1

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

Private Function CommonValue(ByVal v As Variant, ByVal key As String, Optional ByVal mode As String = "PROJECT") As String
    Dim rowVal As String, commonVal As String
    rowVal = T(v): commonVal = Config(key)
    CommonValue = ResolveCommonText(rowVal, commonVal, mode)
End Function

Private Function ResolveCommonText(ByVal rowVal As String, ByVal commonVal As String, ByVal mode As String) As String
    If UCase$(mode) = "ROW" Then
        If Len(rowVal) > 0 Then ResolveCommonText = rowVal Else ResolveCommonText = commonVal
    ElseIf UCase$(mode) = "PROJECT" Then
        If Len(commonVal) > 0 Then ResolveCommonText = commonVal Else ResolveCommonText = rowVal
    Else
        Err.Raise 5, , "Common mode must be PROJECT or ROW"
    End If
End Function

Private Function RowCommonMode(ByVal s As Worksheet, ByVal r As Long) As String
    RowCommonMode = UCase$(T(s.Cells(r, COL_COMMON_MODE).Value2))
    If Len(RowCommonMode) = 0 Then RowCommonMode = UCase$(Config("COMMON_MODE", "PROJECT"))
    If RowCommonMode <> "PROJECT" And RowCommonMode <> "ROW" Then Err.Raise 5, , "Invalid common mode"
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
    Case "PROJECT": TagVal = CommonValue(s.Cells(r, 9).Value2, "PROJECT_DEFAULT", RowCommonMode(s, r))
    Case "NUMBER": TagVal = T(s.Cells(r, 3).Value2)
    Case "TITLE": TagVal = T(s.Cells(r, 4).Value2)
    Case "SCALE": TagVal = T(s.Cells(r, 5).Value2)
    Case "PAPER": TagVal = T(s.Cells(r, 6).Value2)
    Case "REV": TagVal = CommonValue(s.Cells(r, 10).Value2, "REV_DEFAULT", RowCommonMode(s, r))
    Case "DATE": TagVal = CommonValue(s.Cells(r, 11).Value2, "DATE_DEFAULT", RowCommonMode(s, r))
    Case "DESIGNER": TagVal = CommonValue(s.Cells(r, 12).Value2, "DESIGNER_DEFAULT", RowCommonMode(s, r))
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
    If (col < 22 Or col > 27) And (col < 33 Or col > MAX_CUSTOM_COLUMNS) Then Err.Raise 5, , "Custom columns: V-AA or AG-BZ"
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

Private Function FrameRectDenom(ByVal width As Double, ByVal height As Double, ByVal w As Double, ByVal h As Double) As Double
    Dim dw As Double, dh As Double
    If width <= 0 Or height <= 0 Or w <= 0 Or h <= 0 Then Err.Raise 5, , "Invalid rectangle or sheet"
    dw = width / w: dh = height / h
    If Abs(dw - dh) / Application.Max(dw, dh) > 0.005 Then Err.Raise 5, , "Full-frame rectangle aspect differs from paper by more than 0.5%; choose matching paper or CONTENT mode"
    FrameRectDenom = dw
End Function

Private Function RectMode(ByVal s As Worksheet, ByVal r As Long) As String
    RectMode = UCase$(T(s.Cells(r, COL_ALIGN).Value2))
    If Len(RectMode) = 0 Then RectMode = "CONTENT"
    If RectMode <> "CONTENT" And RectMode <> "FRAME" Then Err.Raise 5, , "Rectangle mode must be FRAME or CONTENT"
End Function

Private Sub ViewArea(ByVal s As Worksheet, ByVal r As Long, ByVal w As Double, ByVal h As Double, ByRef mw As Double, ByRef mh As Double, ByRef cx As Double, ByRef cy As Double)
    If RectMode(s, r) = "FRAME" Then
        mw = w: mh = h: cx = w / 2#: cy = h / 2#
    Else
        mw = w - 24#: mh = h - 64#: cx = w / 2#: cy = (h + 40#) / 2#
    End If
End Sub

Private Function ViewDenom(ByVal s As Worksheet, ByVal r As Long, ByVal w As Double, ByVal h As Double) As Double
    Dim width As Double, height As Double, den As Double, declared As Double
    width = NumberVal(s.Cells(r, 15).Value2, "X2") - NumberVal(s.Cells(r, 13).Value2, "X1")
    height = NumberVal(s.Cells(r, 16).Value2, "Y2") - NumberVal(s.Cells(r, 14).Value2, "Y1")
    If width <= 0 Or height <= 0 Then Err.Raise 5, , "Invalid rectangle"
    If RectMode(s, r) = "FRAME" Then
        den = FrameRectDenom(width, height, w, h)
        If UCase$(T(s.Cells(r, 5).Value2)) <> "N.S." Then
            declared = ScaleDenom(T(s.Cells(r, 5).Value2))
            If Abs(declared - den) / den > 0.000001 Then Err.Raise 5, , "Pick rectangle again or set the derived scale before creating viewport"
        End If
        ViewDenom = den
    ElseIf UCase$(T(s.Cells(r, 5).Value2)) = "N.S." Then
        ViewDenom = Application.Max(width / (w - 24), height / (h - 64)) * 1.05
    Else
        ViewDenom = ScaleDenom(T(s.Cells(r, 5).Value2))
    End If
End Function

Private Function AddViewport(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long, ByVal w As Double, ByVal h As Double) As Object
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, den As Double
    Dim vp As Object, mx As Double, my As Double, mw As Double, mh As Double, cx As Double, cy As Double, factor As Double, n As Long, msg As String
    ' Optional rectangle in model-space millimetres, supplied in columns M:P.
    If Len(T(s.Cells(r, 13).Value2)) = 0 And Len(T(s.Cells(r, 14).Value2)) = 0 And Len(T(s.Cells(r, 15).Value2)) = 0 And Len(T(s.Cells(r, 16).Value2)) = 0 Then Exit Function
    x1 = NumberVal(s.Cells(r, 13).Value2, "X1")
    y1 = NumberVal(s.Cells(r, 14).Value2, "Y1")
    x2 = NumberVal(s.Cells(r, 15).Value2, "X2")
    y2 = NumberVal(s.Cells(r, 16).Value2, "Y2")
    den = ViewDenom(s, r, w, h)
    factor = FrameFactor(s, r)
    ViewArea s, r, w, h, mw, mh, cx, cy
    If x2 <= x1 Or y2 <= y1 Then Err.Raise 5, , "Rectangle must have X2>X1, Y2>Y1"
    If RectMode(s, r) = "CONTENT" Then
        If (x2 - x1) / den > mw Or (y2 - y1) / den > mh Then Err.Raise 5, , "Model rectangle does not fit selected paper/scale"
    End If
    mx = (x1 + x2) / 2: my = (y1 + y2) / 2
    Set doc.ActiveLayout = l
    doc.ActiveSpace = 0
    doc.MSpace = False
    On Error GoTo vpFailed
    Set vp = doc.PaperSpace.AddPViewport(Pt(cx * factor, cy * factor), mw * factor, mh * factor)
    vp.Direction = Pt(0, 0, 1)
    vp.Target = Pt(0, 0, 0)
    vp.TwistAngle = 0#
    SetViewportLayer doc, vp
    vp.Display True
    doc.MSpace = True
    Set doc.ActivePViewport = vp
    ' Exact WCS window and viewport scale: avoid treating ZoomCenter magnification as model height.
    doc.Application.ZoomWindow Pt(mx - mw * den / 2#, my - mh * den / 2#), Pt(mx + mw * den / 2#, my + mh * den / 2#)
    doc.MSpace = False
    vp.StandardScale = acVpCustomScale
    vp.CustomScale = factor / den
    vp.DisplayLocked = True
    If Abs(vp.CustomScale - factor / den) > (factor / den) * 0.000001 Then Err.Raise 5, , "Viewport scale readback mismatch"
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
    Dim candidate As String, actual As String, prefer As String, setup As String, pc As Object, factor As Double, lo(0 To 1) As Double, hi(0 To 1) As Double, orientation As Long, chosenRotation As Long
    PaperSize paper, targetW, targetH
    setup = T(s.Cells(r, COL_SETUP).Value2)
    If Len(setup) = 0 Then setup = PaperSetting("PAGE", paper)
    factor = FrameFactor(s, r)
    If Len(setup) > 0 Then
        Set pc = doc.PlotConfigurations.Item(setup)
        If pc.ModelType Then Err.Raise 5, , "Named setup must be paper space"
        If pc.PaperUnits <> acMillimeters Then Err.Raise 5, , "Named setup must use millimetres"
        pc.GetPaperSize w, h
        orientation = MediaOrientation(w, h, targetW, targetH)
        If orientation < 0 Or (CLng(pc.PlotRotation) Mod 2) <> orientation Then Err.Raise 5, , "Named setup paper size/orientation mismatch"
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
        chosenRotation = MediaOrientation(w, h, targetW, targetH)
        If chosenRotation < 0 Then Err.Raise 5, , "Configured media dimension mismatch"
    Else
        devices = l.GetCanonicalMediaNames
        For i = LBound(devices) To UBound(devices)
            candidate = CStr(devices(i))
            l.CanonicalMediaName = candidate
            l.GetPaperSize w, h
            orientation = MediaOrientation(w, h, targetW, targetH)
            If orientation >= 0 Then
                actual = candidate
                chosenRotation = orientation
                If orientation = ac0degrees Then Exit For
            End If
        Next
        If Len(actual) = 0 Then Err.Raise 5, , "Matching landscape PDF media not found; configure MEDIA_" & paper
        l.CanonicalMediaName = actual
    End If
    l.PlotRotation = chosenRotation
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
    If b.IsXRef Then Err.Raise 5, , "External reference: use Xref workflow, not frame insertion"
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
    s.Cells(r, COL_ACTUAL_PAPER).Value2 = paper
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
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, number As String, title As String, scaleText As String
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
    scaleText = T(s.Cells(r, 5).Value2)
    If action = "CREATE" Or action = "PREVIEW" Or action = "SYNC" Then
        If Not SafeName(number) Or number = "!CLEAR" Then Err.Raise 5, , "Invalid sheet number"
        If Len(title) = 0 Or title = "!CLEAR" Then Err.Raise 5, , "Title required"
        If Len(scaleText) = 0 Then Err.Raise 5, , "Scale required (N.S. permitted)"
    End If
    If Len(number) > 0 And (Not SafeName(number) Or number = "!CLEAR") Then Err.Raise 5, , "Invalid sheet number"
    If title = "!CLEAR" Then Err.Raise 5, , "Title cannot be cleared"
    If Len(scaleText) > 0 And UCase$(scaleText) <> "N.S." Then den = ScaleDenom(scaleText)
    If action <> "PICKVIEW" Then factor = FrameFactor(s, r)
    frame = RequestedFrame(s, r)
    PaperSize T(s.Cells(r, 6).Value2), w, h
    If action = "PICKVIEW" Then Exit Function
    If action = "SYNC" Then n = DesiredLayoutName(s, r)
    If action <> "CREATE" And action <> "PREVIEW" And action <> "VIEWPORT" And action <> "SYNC" Then Exit Function
    If Len(T(s.Cells(r, 13).Value2) & T(s.Cells(r, 14).Value2) & T(s.Cells(r, 15).Value2) & T(s.Cells(r, 16).Value2)) > 0 Then
        x1 = NumberVal(s.Cells(r, 13).Value2, "X1"): y1 = NumberVal(s.Cells(r, 14).Value2, "Y1")
        x2 = NumberVal(s.Cells(r, 15).Value2, "X2"): y2 = NumberVal(s.Cells(r, 16).Value2, "Y2")
        If x2 <= x1 Or y2 <= y1 Then Err.Raise 5, , "Invalid model rectangle"
        den = ViewDenom(s, r, w, h)
        If RectMode(s, r) = "CONTENT" Then
            If (x2 - x1) / den > w - 24 Or (y2 - y1) / den > h - 64 Then Err.Raise 5, , "Model rectangle exceeds view area"
        End If
    End If
End Function

Private Function CheckRow(ByVal s As Worksheet, ByVal r As Long, ByVal action As String, ByRef key As String, ByRef detail As String) As Boolean
    On Error GoTo bad
    If (action = "CREATE" Or action = "PREVIEW") And Len(T(s.Cells(r, 7).Value2)) = 0 Then
        s.Cells(r, 7).NumberFormat = "@"
        s.Cells(r, 7).Value2 = DesiredLayoutName(s, r)
    End If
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
    Case "PICKVIEW"
        Dim why As String
        If Not CaptureRectangle(doc, s, r, why) Then
            If undoStarted Then doc.EndUndoMark
            RowStatus s, r, action, "SKIPPED", why
            Exit Sub
        End If
        AlignPickedLayout doc, l, s, r
    Case "SYNC"
        SyncLayoutOne doc, l, s, r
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
        If Not PdfContainerPresent(file) Then Err.Raise 5, , "Plot returned without a valid PDF header/EOF"
        Dim declared As Long
        declared = ClassicPdfPageCount(file)
        If declared > 0 And declared <> 1 Then Err.Raise 5, , "Single-sheet PDF page count mismatch"
        If declared = 0 Then
            RowStatus s, r, action, "REVIEW", "PDF exists; page count requires viewer review | " & file
            Exit Sub
        End If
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
    If action = "PICKVIEW" Then warning = "Pick two full-frame corners for every selected layout, in row order. Esc skips a row. Scale and viewport will be aligned; existing DWGs are backed up."
    If action = "SYNC" Then warning = "Synchronize selected layouts: name from number/title, attributes, frame, page settings and managed viewport? Review before saving. Other layouts are not touched."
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
        ElseIf action = "SYNC" Then
            oldKey = path & "|" & DesiredLayoutName(s, CLng(k))
            If olds.Exists(oldKey) Then Err.Raise 5, , "Duplicate desired layout name in sync"
            olds.Add oldKey, True
        ElseIf action = "RENAME" Then
            oldKey = path & "|" & T(s.Cells(CLng(k), COL_OLD).Value2)
            If olds.Exists(oldKey) Then Err.Raise 5, , "Old layout selected twice"
            olds.Add oldKey, True
        End If
    Next
    If action = "RELOAD" Or action = "CREATE" Or action = "SYNC" Then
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
    For r = FIRST_ROW To last
        If valid.Exists(CStr(r)) Then
            ApplyOne s, r, action, app, backed
            If s.Cells(r, 17).Value2 = "OK" Then
                ok = ok + 1
            Else
                bad = bad + 1
            End If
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
    Dim targets As Object, tabIndex As Long, observed As Object, conflicts As Object, addr As String
    Set observed = CreateObject("Scripting.Dictionary"): observed.CompareMode = vbTextCompare
    Set conflicts = CreateObject("Scripting.Dictionary"): conflicts.CompareMode = vbTextCompare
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
                    Dim inferred As String
                    inferred = InferLayoutPaper(l)
                    If Len(inferred) > 0 Then
                        s.Cells(r, 6).Value2 = inferred
                        s.Cells(r, COL_ACTUAL_PAPER).Value2 = inferred
                    End If
                    Set b = Nothing
                    If Len(inferred) > 0 Then Set b = ImportedFrame(l, inferred)
                    If Not b Is Nothing Then
                        ImportFrameValues s, r, b, inferred, observed, conflicts
                    Else
                    For Each paper In PaperCodes()
                        Set b = Nothing
                        Set b = ImportedFrame(l, CStr(paper))
                        If Not b Is Nothing Then
                            ImportFrameValues s, r, b, CStr(paper), observed, conflicts
                            Exit For
                        End If
                    Next
                    End If
                    seen.Add key, True
                    r = r + 1
                End If
            Next
        End If
    Next
    ApplyImportedCommon observed, conflicts
    MsgBox "Import complete. New rows are unselected; check values and common fields.", vbInformation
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
    Dim answer As VbMsgBoxResult
    answer = MsgBox("Yes: sequentially pick full sheet rectangles and align each selected layout." & vbCrLf & "No: create viewports from stored M:P rectangles." & vbCrLf & "Cancel: no changes.", vbQuestion + vbYesNoCancel + vbDefaultButton1)
    If answer = vbYes Then RunSelected "PICKVIEW"
    If answer = vbNo Then RunSelected "VIEWPORT"
End Sub

Private Function IsCadWrite(ByVal action As String) As Boolean
    Select Case action
    Case "CREATE", "UPDATE", "PAGE", "RENAME", "SORT", "DELETE", "RELOAD", "VIEWPORT", "PICKVIEW", "SYNC": IsCadWrite = True
    End Select
End Function

Private Sub CheckCadAction(ByVal doc As Object, ByVal s As Worksheet, ByVal r As Long, ByVal action As String)
    Dim l As Object, b As Object, d As Object, k As Variant, v As String, paper As String, old As String, setup As String, pc As Object
    If CLng(doc.GetVariable("CMDACTIVE")) <> 0 Then Err.Raise 5, , "Finish the current AutoCAD command first"
    Set l = FindLayout(doc, T(s.Cells(r, 7).Value2))
    paper = UCase$(T(s.Cells(r, 6).Value2))
    If action = "PAGE" Or action = "CREATE" Or action = "SYNC" Or action = "PICKVIEW" Then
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
            RejectXref doc, b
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
        Case "SYNC"
            CheckSync doc, l, s, r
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
    ' Multi-row capture, with no engineering geometry edits.
    On Error GoTo failed
    Dim s As Worksheet, app As Object, doc As Object, r As Long, count As Long, why As String
    Set s = WS(SHEETS_NAME)
    Set app = CadApp()
    For r = FIRST_ROW To LastRow(s)
        If Selected(s.Cells(r, 1).Value2) Then
            Set doc = GetOpenDoc(app, RowDwg(s, r))
            count = count + 1
            If CaptureRectangle(doc, s, r, why) Then
                RowStatus s, r, "PICK", "OK", "Full frame WCS rectangle and derived scale recorded"
            Else
                RowStatus s, r, "PICK", "SKIPPED", why
            End If
        End If
    Next
    MsgBox count & " selected row(s) processed. Review the register.", vbInformation
    Exit Sub
failed:
    MsgBox "Pick stopped: " & Err.Description, vbExclamation
End Sub

Private Function CaptureRectangle(ByVal doc As Object, ByVal s As Worksheet, ByVal r As Long, ByRef why As String) As Boolean
    Dim was As Object, model As Object, a As Variant, b As Variant
    Dim previousSpace As Long, previousMSpace As Boolean, w As Double, h As Double, den As Double, prompt As String
    Dim previous(1 To 6) As Variant, i As Long, writeStarted As Boolean
    why = ""
    On Error GoTo failed
    PaperSize T(s.Cells(r, 6).Value2), w, h
    If CLng(doc.GetVariable("CMDACTIVE")) <> 0 Then Err.Raise 5, , "Finish current AutoCAD command first"
    doc.Activate
    Set was = doc.ActiveLayout
    previousSpace = doc.ActiveSpace
    If previousSpace = 0 Then previousMSpace = doc.MSpace
    For Each model In doc.Layouts
        If model.ModelType Then Exit For
    Next
    Set doc.ActiveLayout = model
    doc.ActiveSpace = 1
    On Error Resume Next
    AppActivate doc.Application.Caption
    On Error GoTo failed
    prompt = T(s.Cells(r, 3).Value2) & " " & T(s.Cells(r, 4).Value2)
    ' GetPoint returns WCS, so do not translate it a second time.
    a = doc.Utility.GetPoint(, vbCrLf & prompt & " - full sheet first corner (Esc to skip): ")
    b = doc.Utility.GetPoint(a, vbCrLf & prompt & " - opposite corner: ")
    If Abs(CDbl(a(2)) - CDbl(b(2))) > 0.000001 Then Err.Raise 5, , "Choose a planar XY rectangle"
    den = FrameRectDenom(Abs(CDbl(a(0)) - CDbl(b(0))), Abs(CDbl(a(1)) - CDbl(b(1))), w, h)
    For i = 1 To 4
        previous(i) = s.Cells(r, 12 + i).Value2
    Next
    previous(5) = s.Cells(r, 5).Value2
    previous(6) = s.Cells(r, COL_ALIGN).Value2
    writeStarted = True
    s.Cells(r, 13).Value2 = Application.Min(a(0), b(0))
    s.Cells(r, 14).Value2 = Application.Min(a(1), b(1))
    s.Cells(r, 15).Value2 = Application.Max(a(0), b(0))
    s.Cells(r, 16).Value2 = Application.Max(a(1), b(1))
    s.Cells(r, COL_ALIGN).Value2 = "FRAME"
    If UCase$(T(s.Cells(r, 5).Value2)) <> "N.S." Then
        s.Cells(r, 5).NumberFormat = "@"
        s.Cells(r, 5).Value2 = "1:" & CStr(Round(den, 8))
    End If
    CaptureRectangle = True
    GoTo restore
failed:
    why = Err.Description
    If writeStarted Then
        On Error Resume Next
        For i = 1 To 4
            s.Cells(r, 12 + i).Value2 = previous(i)
        Next
        s.Cells(r, 5).Value2 = previous(5)
        s.Cells(r, COL_ALIGN).Value2 = previous(6)
        On Error GoTo 0
    End If
restore:
    On Error Resume Next
    If Not was Is Nothing Then
        Set doc.ActiveLayout = was
        doc.ActiveSpace = previousSpace
        If previousSpace = 0 Then doc.MSpace = previousMSpace
    End If
    On Error GoTo 0
End Function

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
    ' AutoCAD DSD publish, persistent per-sheet manifest and explicit command-return witness.
    Dim job As String, dsd As String, pdf As String, report As String, marker As String, content As String, stem As String, sheetId As String
    Dim r As Long, count As Long, doc As Object, host As Object, command As String, p As String, nl As String
    nl = vbCrLf
    stem = Config("PUBLISH_NAME", "DrawingSet")
    If Not SafeName(stem) Then Err.Raise 5, , "Invalid PUBLISH_NAME"
    job = JobFolder(OutputFolder(), "publish")
    dsd = JoinPath(job, "selected.dsd")
    report = JoinPath(job, "selected.csv")
    marker = JoinPath(job, "returned.status")
    pdf = JoinPath(job, stem & ".pdf")
    content = "[DWF6Version]" & nl & "Ver=1" & nl & "[DWF6MinorVersion]" & nl & "MinorVer=1" & nl
    For r = FIRST_ROW To LastRow(s)
        If valid.Exists(CStr(r)) Then
            p = RowDwg(s, r)
            Set doc = GetOpenDoc(app, p)
            If Not doc.Saved Then Err.Raise 5, , "Save the reviewed DWG first"
            If host Is Nothing Then Set host = doc
            count = count + 1
            sheetId = "CLM" & Format$(count, "000000") & "-" & DsdValue(T(s.Cells(r, 3).Value2))
            content = content & "[DWF6Sheet:" & sheetId & "]" & nl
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
    count = 0
    For r = FIRST_ROW To LastRow(s)
        If valid.Exists(CStr(r)) Then
            count = count + 1
            sheetId = "CLM" & Format$(count, "000000") & "-" & DsdValue(T(s.Cells(r, 3).Value2))
            RecordPublishRow job, sheetId, RowDwg(s, r), T(s.Cells(r, 7).Value2), pdf, report, marker
            RowStatus s, r, "PUBLISH", "SUBMITTED", pdf
        End If
    Next
    host.Activate
    ' Native command returns witness only; result still requires actual PDF and per-sheet log.
    command = "((lambda (fd bg / result out) (setvar ""FILEDIA"" 0) (setvar ""BACKGROUNDPLOT"" 0) "
    command = command & "(setq result (vl-catch-all-apply 'command-s (list ""_.-PUBLISH"" " & LispString(dsd) & "))) "
    command = command & "(setvar ""FILEDIA"" fd) (setvar ""BACKGROUNDPLOT"" bg) "
    command = command & "(setq out (open " & LispString(marker) & " ""w"")) "
    command = command & "(if out (progn (write-line (if (vl-catch-all-error-p result) ""ERROR"" ""RETURNED"") out) "
    command = command & "(if (vl-catch-all-error-p result) (write-line (vl-catch-all-error-message result) out)) (close out))) (princ)) "
    command = command & "(getvar ""FILEDIA"") (getvar ""BACKGROUNDPLOT""))"
    LogLine "PUBLISH", 0, "DSD", dsd
    LogLine "PUBLISH", 0, "EXPECTED", pdf & " | " & count & " sheet(s); inspect CSV: " & report
    On Error GoTo dispatchFailed
    host.SendCommand command & vbCr
    VerifyPublishJob job
    MsgBox "Check Publish worksheet for per-sheet status. If still SUBMITTED, use VerifyPublish after AutoCAD finishes.", vbInformation
    Exit Sub
dispatchFailed:
    LogLine "PUBLISH", 0, "REVIEW", "Dispatch/verification interrupted: " & Err.Description
    MsgBox "Publish not verified. Check AutoCAD and the Publish sheet before retrying.", vbExclamation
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
        Dim actualPaper As String
        actualPaper = CurrentLayoutPaper(l, s, r)
        If Len(actualPaper) = 0 Then actualPaper = UCase$(T(s.Cells(r, 6).Value2))
        Set RowFrame = ImportedFrame(l, actualPaper)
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
    If b.IsXRef Then Err.Raise 5, , "Configured title block is an external reference; preserve the Xref workflow"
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

Private Sub ReplaceFrame(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long, Optional ByVal forceTemplate As Boolean = True)
    ' Versioned, staged replacement of only the selected block reference.
    ' Old definition is never overwritten or globally ATTSYNC'ed; unrelated references are unchanged.
    Dim oldBlock As Object, newBlock As Object, existing As Object, f As Object
    Dim paper As String, name As String, dest As String, source As String, base As String
    Dim factor As Double, pos As Variant, rotation As Double, oldLayer As String
    Dim n As Long, msg As String, oldRemoved As Boolean
    Set oldBlock = RowFrame(l, s, r)
    RejectXref doc, oldBlock
    paper = UCase$(T(s.Cells(r, 6).Value2))
    If UCase$(RequestedFrame(s, r)) = "NONE" Then
        If oldBlock Is Nothing Then Err.Raise 5, , "No identified old title block to remove"
        oldBlock.Delete
        s.Cells(r, COL_FRAME).ClearContents
        s.Cells(r, COL_ACTUAL_PAPER).Value2 = paper
        Exit Sub
    End If
    If forceTemplate Then name = StagedFrameSource(doc, paper) Else name = FrameSource(doc, s, r, paper)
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
    s.Cells(r, COL_ACTUAL_PAPER).Value2 = paper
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
    Dim old As Object, fresh As Object, e As Object, handle As String, w As Double, h As Double, found As Long
    Dim n As Long, msg As String, oldRemoved As Boolean
    handle = T(s.Cells(r, COL_VIEWPORT).Value2)
    If Len(handle) > 0 Then
        For Each e In l.Block
            If e.ObjectName = "AcDbViewport" And StrComp(e.Handle, handle, vbTextCompare) = 0 Then Set old = e
        Next
        If old Is Nothing Then Err.Raise 5, , "Managed viewport handle is stale; inspect layout and use AdoptViewport"
    Else
        For Each e In l.Block
            If e.ObjectName = "AcDbViewport" Then found = found + 1
        Next
        If found > 0 Then
            If MsgBox("No managed viewport was identified on " & l.Name & ". Existing viewports will not be deleted; continue adding a new one? Choose No and use AdoptViewport to replace a selected existing viewport.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Err.Raise 5, , "Viewport addition cancelled to avoid duplicate views"
        End If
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
    s.Range("A4:CC" & last).Sort Key1:=s.Range("AE5"), Order1:=xlAscending, Header:=xlYes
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
    s.Range("A" & FIRST_ROW & ":CC" & last).ClearContents
    LogLine "RESET", 0, "OK", "Register cleared; DWGs untouched"
End Sub

Public Sub GenerateLayoutNames()
    Dim s As Worksheet, r As Long, name As String
    Set s = WS(SHEETS_NAME)
    For r = FIRST_ROW To LastRow(s)
        If Selected(s.Cells(r, 1).Value2) And Len(T(s.Cells(r, 7).Value2)) = 0 Then
            If Len(T(s.Cells(r, 3).Value2)) = 0 Or Len(T(s.Cells(r, 4).Value2)) = 0 Then GoTo nextName
            name = DesiredLayoutName(s, r)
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
        If i = 1 Then dx = 42000: dy = 29700 Else dx = 29700: dy = 21000
        DrawFullFrameDemo demoDoc, dx, dy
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
        s.Cells(row, COL_ALIGN).Value2 = "FRAME"
        s.Cells(row, 5).NumberFormat = "@"
        s.Cells(row, 5).Value2 = "1:100"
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
    Dim result As String
    result = SelfTestReport()
    If Left$(result, 4) = "PASS" Then
        If ExistsFile(ResolvePath("../samples/qa/two-pages.pdf")) Then result = result & vbCrLf & SelfTestFixtureReport()
    End If
    If Left$(result, 4) = "PASS" And InStr(result, "FAIL:") = 0 Then MsgBox result, vbInformation Else MsgBox result, vbCritical
End Sub

Public Function SelfTestReport() As String
    On Error GoTo failed
    Dim csv As Collection
    If Abs(ScaleDenom("1:75") - 75#) > 0.000001 Then Err.Raise 5, , "Scale parser"
    If Abs(FrameRectDenom(42000#, 29700#, 420#, 297#) - 100#) > 0.000001 Then Err.Raise 5, , "A3 full frame scale"
    If Abs(FrameRectDenom(29700#, 21000#, 297#, 210#) - 100#) > 0.000001 Then Err.Raise 5, , "A4 full frame scale"
    If SafeName("bad/name") Or SafeName("CON") Or Not SafeName("A-01") Then Err.Raise 5, , "Safe filename"
    If ExtraColumn("COL:AA") <> 27 Or ExtraColumn("COL:BZ") <> 78 Or CommonAddress("CELL:B40") <> "B40" Then Err.Raise 5, , "Mapping"
    If DxfPair(2, "CHECKER") <> ("2" & vbCrLf & "CHECKER" & vbCrLf) Then Err.Raise 5, , "DXF writer"
    If DsdValue("Sheet A-01") <> "Sheet A-01" Then Err.Raise 5, , "DSD field"
    If Not ValidAttTag("CHECKER_2") Or ValidAttTag("2CHECKER") Then Err.Raise 5, , "Attribute tag"
    If ResolveCommonText("old", "new", "PROJECT") <> "new" Or ResolveCommonText("exception", "new", "ROW") <> "exception" Then Err.Raise 5, , "Common precedence"
    Set csv = CsvRow("""A,B"",""Plotted successfully""")
    If csv.Count <> 2 Or CStr(csv(1)) <> "A,B" Or CsvOutcome(CStr(csv(2))) <> "SUCCESS" Then Err.Raise 5, , "CSV parsing"
    If CsvOutcome("Unknown status") <> "UNKNOWN" Then Err.Raise 5, , "Unknown publish status"
    SelfTestReport = "PASS: VBA pure functions (no CAD). Continue with native acceptance."
    Exit Function
failed:
    SelfTestReport = "FAIL: " & Err.Description
End Function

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

Private Sub SetViewportLayer(ByVal doc As Object, ByVal vp As Object)
    Dim nm As String, layer As Object
    nm = Config("VIEWPORT_LAYER", "CLM_VIEWPORT_NP")
    If Not SafeName(nm) Then Err.Raise 5, , "Invalid viewport layer"
    On Error Resume Next
    Set layer = doc.Layers.Item(nm)
    On Error GoTo 0
    If layer Is Nothing Then
        Set layer = doc.Layers.Add(nm)
        layer.Plottable = False
    End If
    If layer.Plottable Or layer.Lock Then Err.Raise 5, , "Viewport layer must be nonplot and unlocked"
    vp.Layer = nm
End Sub

Public Sub SyncSelectedLayouts()
    RunSelected "SYNC"
End Sub

Private Function DesiredLayoutName(ByVal s As Worksheet, ByVal r As Long) As String
    Dim pattern As String
    pattern = Config("LAYOUT_PATTERN", "{NUMBER}_{TITLE}")
    pattern = Replace(pattern, "{NUMBER}", T(s.Cells(r, 3).Value2))
    pattern = Replace(pattern, "{TITLE}", T(s.Cells(r, 4).Value2))
    If InStr(pattern, "{") > 0 Or InStr(pattern, "}") > 0 Or Not SafeName(pattern) Or UCase$(pattern) = "MODEL" Then Err.Raise 5, , "Invalid derived layout name; check LAYOUT_PATTERN or use Rename"
    DesiredLayoutName = pattern
End Function

Private Function InferLayoutPaper(ByVal l As Object) As String
    Dim w As Double, h As Double, cw As Double, ch As Double, paper As Variant
    If l.PaperUnits <> acMillimeters Then Exit Function
    l.GetPaperSize w, h
    For Each paper In PaperCodes()
        PaperSize CStr(paper), cw, ch
        If (Abs(w - cw) <= 1# And Abs(h - ch) <= 1#) Or (Abs(w - ch) <= 1# And Abs(h - cw) <= 1#) Then
            If Len(InferLayoutPaper) > 0 Then
                InferLayoutPaper = ""
                Exit Function
            End If
            InferLayoutPaper = UCase$(CStr(paper))
        End If
    Next
End Function

Private Function CurrentLayoutPaper(ByVal l As Object, ByVal s As Worksheet, ByVal r As Long) As String
    CurrentLayoutPaper = UCase$(T(s.Cells(r, COL_ACTUAL_PAPER).Value2))
    If Len(CurrentLayoutPaper) = 0 Then CurrentLayoutPaper = InferLayoutPaper(l)
End Function

Private Function FrameNeedsReplacement(ByVal l As Object, ByVal s As Worksheet, ByVal r As Long, ByVal oldBlock As Object) As Boolean
    Dim wanted As String, actualPaper As String, factor As Double
    wanted = UCase$(RequestedFrame(s, r))
    If wanted = "NONE" Then
        FrameNeedsReplacement = Not oldBlock Is Nothing
        Exit Function
    End If
    If oldBlock Is Nothing Then
        FrameNeedsReplacement = True
        Exit Function
    End If
    actualPaper = CurrentLayoutPaper(l, s, r)
    If Len(actualPaper) = 0 Then Err.Raise 5, , "Existing frame paper is unknown; import/inspect CC before synchronizing"
    If oldBlock.XScaleFactor <= 0 Or oldBlock.YScaleFactor <= 0 Or oldBlock.ZScaleFactor <= 0 Then Err.Raise 5, , "Mirrored frame: use an explicitly reviewed frame replacement"
    If Abs(oldBlock.XScaleFactor - oldBlock.YScaleFactor) > Abs(oldBlock.XScaleFactor) * 0.000001 Then Err.Raise 5, , "Nonuniform frame scale: inspect manually"
    factor = FrameFactor(s, r)
    FrameNeedsReplacement = (StrComp(actualPaper, T(s.Cells(r, 6).Value2), vbTextCompare) <> 0 Or Abs(oldBlock.XScaleFactor - factor) > factor * 0.000001)
End Function

Private Sub CheckSync(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long)
    Dim desired As String, target As Object, oldBlock As Object, changed As Boolean, ent As Object
    desired = DesiredLayoutName(s, r)
    If StrComp(l.Name, desired, vbTextCompare) <> 0 Then
        Set target = FindLayout(doc, desired)
        If Not target Is Nothing Then Err.Raise 5, , "Desired layout name already exists: " & desired
    End If
    Set oldBlock = RowFrame(l, s, r)
    RejectXref doc, oldBlock
    changed = FrameNeedsReplacement(l, s, r, oldBlock)
    If changed Then
        CheckTemplate doc, s, r, False
        If Len(T(s.Cells(r, COL_VIEWPORT).Value2)) > 0 And Len(T(s.Cells(r, 13).Value2)) = 0 Then Err.Raise 5, , "Paper/scale change needs recorded rectangle for the managed viewport"
    End If
    If oldBlock Is Nothing Then
        If Len(T(s.Cells(r, COL_FRAME).Value2)) > 0 Then Err.Raise 5, , "Inspect missing recorded frame first"
        If UCase$(RequestedFrame(s, r)) <> "NONE" Then
            For Each ent In l.Block
                If ent.ObjectName = "AcDbBlockReference" Then Err.Raise 5, , "Unidentified existing block: configure its title-block name or record AC before adding a frame"
            Next
        End If
    End If
End Sub

Private Sub SyncLayoutOne(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long)
    Dim desired As String, b As Object, changed As Boolean, paper As String
    desired = DesiredLayoutName(s, r)
    paper = UCase$(T(s.Cells(r, 6).Value2))
    Set b = RowFrame(l, s, r)
    RejectXref doc, b
    changed = FrameNeedsReplacement(l, s, r, b)
    If changed Then
        ReplaceFrame doc, l, s, r, False
    ElseIf Not b Is Nothing Then
        ApplyAttrs b, s, r, True
        SetFrameLayer doc, b
    End If
    ConfigurePdfPage doc, l, s, r, paper
    If Len(T(s.Cells(r, COL_VIEWPORT).Value2)) > 0 And Len(T(s.Cells(r, 13).Value2)) > 0 Then
        ReplaceViewport doc, l, s, r
    End If
    If StrComp(l.Name, desired, vbTextCompare) <> 0 Then l.Name = desired
    s.Cells(r, 7).NumberFormat = "@"
    s.Cells(r, 7).Value2 = l.Name
    s.Cells(r, COL_OLD).ClearContents
    s.Cells(r, COL_ACTUAL_PAPER).Value2 = paper
    doc.Regen 1
End Sub

Private Sub AlignPickedLayout(ByVal doc As Object, ByVal l As Object, ByVal s As Worksheet, ByVal r As Long)
    Dim b As Object, factor As Double, paper As String, actualPaper As String, attrs As Object, a As Object
    paper = UCase$(T(s.Cells(r, 6).Value2))
    actualPaper = CurrentLayoutPaper(l, s, r)
    If Len(actualPaper) > 0 And StrComp(actualPaper, paper, vbTextCompare) <> 0 Then Err.Raise 5, , "Paper changed: synchronize frame/page first"
    Set b = RowFrame(l, s, r)
    RejectXref doc, b
    factor = FrameFactor(s, r)
    If Not b Is Nothing Then
        If b.XScaleFactor <= 0 Or b.YScaleFactor <= 0 Or b.ZScaleFactor <= 0 Then Err.Raise 5, , "Mirrored frame: inspect first"
        If Abs(b.XScaleFactor - b.YScaleFactor) > b.XScaleFactor * 0.000001 Then Err.Raise 5, , "Nonuniform frame: inspect first"
        If Abs(b.XScaleFactor - factor) > factor * 0.000001 Then
            If Len(T(s.Cells(r, COL_FRAME).Value2)) = 0 Then Err.Raise 5, , "Confirm actual frame identity by importing before scaling"
            b.XScaleFactor = factor
            b.YScaleFactor = factor
            b.ZScaleFactor = factor
            If Abs(b.XScaleFactor - factor) > factor * 0.000001 Then Err.Raise 5, , "Frame scale readback mismatch"
        End If
        Set attrs = AttrDict(b)
        If attrs.Exists("SCALE") Then
            Set a = attrs("SCALE")
            a.TextString = T(s.Cells(r, 5).Value2)
            a.Update
        End If
    End If
    ConfigurePdfPage doc, l, s, r, paper
    ReplaceViewport doc, l, s, r
    s.Cells(r, COL_ACTUAL_PAPER).Value2 = paper
End Sub

Public Sub AdoptViewport()
    ' User picks an exact existing viewport to make it the managed target.
    On Error GoTo failed
    Dim s As Worksheet, app As Object, doc As Object, l As Object, ent As Object, e As Object, pick As Variant, hit As Boolean
    Dim r As Long, targetRow As Long
    Set s = WS(SHEETS_NAME)
    For r = FIRST_ROW To LastRow(s)
        If Selected(s.Cells(r, 1).Value2) Then
            If targetRow > 0 Then Err.Raise 5, , "Select exactly one row"
            targetRow = r
        End If
    Next
    If targetRow = 0 Then Err.Raise 5, , "Select one row first"
    Set app = CadApp()
    Set doc = GetOpenDoc(app, RowDwg(s, targetRow))
    Set l = FindLayout(doc, T(s.Cells(targetRow, 7).Value2))
    If l Is Nothing Then Err.Raise 5, , "Layout not found"
    If l.ModelType Then Err.Raise 5, , "Only paper space viewports"
    doc.Activate
    Set doc.ActiveLayout = l
    doc.ActiveSpace = 0
    doc.MSpace = False
    doc.Utility.GetEntity ent, pick, vbCrLf & "Pick the existing floating viewport border to adopt: "
    If ent.ObjectName <> "AcDbViewport" Then Err.Raise 5, , "Selected object is not a viewport"
    For Each e In l.Block
        If StrComp(e.Handle, ent.Handle, vbTextCompare) = 0 Then hit = True: Exit For
    Next
    If Not hit Then Err.Raise 5, , "Viewport is not in selected layout"
    If MsgBox("Manage this exact viewport " & ent.Handle & " for future replacements?", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    s.Cells(targetRow, COL_VIEWPORT).NumberFormat = "@"
    s.Cells(targetRow, COL_VIEWPORT).Value2 = ent.Handle
    RowStatus s, targetRow, "ADOPT", "OK", "Existing viewport handle recorded; no geometry changed"
    Exit Sub
failed:
    MsgBox "Adoption stopped: " & Err.Description, vbExclamation
End Sub

Private Function CommonConfigAddress(ByVal tag As String) As String
    Dim key As String, cfg As Worksheet, r As Long
    If Left$(tag, 5) = "CELL:" Then
        CommonConfigAddress = CommonAddress(tag)
        Exit Function
    End If
    Select Case tag
    Case "PROJECT": key = "PROJECT_DEFAULT"
    Case "REV": key = "REV_DEFAULT"
    Case "DATE": key = "DATE_DEFAULT"
    Case "DESIGNER": key = "DESIGNER_DEFAULT"
    End Select
    If Len(key) = 0 Then Exit Function
    Set cfg = WS(CONFIG_NAME)
    For r = 4 To 38
        If StrComp(T(cfg.Cells(r, 1).Value2), key, vbTextCompare) = 0 Then CommonConfigAddress = "B" & r: Exit Function
    Next
End Function

Private Sub ObserveCommon(ByVal observed As Object, ByVal conflicts As Object, ByVal tag As String, ByVal value As String, ByVal r As Long)
    Dim address As String
    address = CommonConfigAddress(tag)
    If Len(address) = 0 Or Len(T(value)) = 0 Then Exit Sub
    If observed.Exists(address) Then
        If StrComp(CStr(observed(address)), value, vbBinaryCompare) <> 0 Then
            If Not conflicts.Exists(address) Then conflicts.Add address, True
            LogLine "IMPORT", r, "REVIEW", "Conflicting shared field " & address & ": " & Left$(CStr(observed(address)), 120) & " vs " & Left$(value, 120) & "; Config preserved"
        End If
    Else
        observed.Add address, value
    End If
End Sub

Private Sub ImportFrameValues(ByVal s As Worksheet, ByVal r As Long, ByVal b As Object, ByVal paper As String, ByVal observed As Object, ByVal conflicts As Object)
    Dim attrs As Object, k As Variant, a As Object, value As String
    Set attrs = AttrDict(b)
    s.Cells(r, 6).Value2 = paper
    s.Cells(r, COL_ACTUAL_PAPER).Value2 = paper
    s.Cells(r, COL_FRAME).Value2 = b.Name
    For Each k In attrs.Keys
        Set a = attrs(k)
        value = a.TextString
        PutTag s, r, CStr(k), value
        ObserveCommon observed, conflicts, CStr(k), value, r
    Next
End Sub

Private Sub ApplyImportedCommon(ByVal observed As Object, ByVal conflicts As Object)
    Dim cfg As Worksheet, key As Variant, changes As Object, preview As String
    Set cfg = WS(CONFIG_NAME)
    Set changes = CreateObject("Scripting.Dictionary")
    For Each key In observed.Keys
        If Not conflicts.Exists(key) Then
            If Len(T(cfg.Range(CStr(key)).Value2)) = 0 Then
                If CStr(observed(key)) <> "!CLEAR" Then
                    changes.Add key, observed(key)
                    If Len(preview) < 750 Then preview = preview & CStr(key) & ": " & Left$(CStr(observed(key)), 60) & vbCrLf
                End If
            ElseIf StrComp(T(cfg.Range(CStr(key)).Value2), CStr(observed(key)), vbBinaryCompare) <> 0 Then
                LogLine "IMPORT", 0, "REVIEW", "Existing common field " & CStr(key) & " differs; Config preserved"
            End If
        End If
    Next
    If changes.Count = 0 Then Exit Sub
    If MsgBox("Fill " & changes.Count & " blank common Config field(s) using unanimous nonempty imported values? Existing or conflicting settings are not overwritten." & vbCrLf & preview, vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    For Each key In changes.Keys
        If Len(T(cfg.Range(CStr(key)).Value2)) = 0 Then
            cfg.Range(CStr(key)).NumberFormat = "@"
            cfg.Range(CStr(key)).Value2 = CStr(changes(key))
        End If
    Next
End Sub

Private Sub RecordPublishRow(ByVal job As String, ByVal sheetId As String, ByVal dwg As String, ByVal layout As String, ByVal pdf As String, ByVal report As String, ByVal marker As String)
    Dim sh As Worksheet, r As Long
    Set sh = WS(PUBLISH_NAME)
    r = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row + 1
    If r < 4 Then r = 4
    sh.Range("A" & r & ":K" & r).NumberFormat = "@"
    sh.Cells(r, 1).Value2 = job
    sh.Cells(r, 2).Value2 = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    sh.Cells(r, 3).Value2 = sheetId
    sh.Cells(r, 4).Value2 = dwg
    sh.Cells(r, 5).Value2 = layout
    sh.Cells(r, 6).Value2 = pdf
    sh.Cells(r, 7).Value2 = report
    sh.Cells(r, 8).Value2 = marker
    sh.Cells(r, 9).Value2 = "SUBMITTED"
End Sub

Public Sub VerifyPublish()
    On Error GoTo failed
    Dim sh As Worksheet, r As Long, job As String
    Set sh = WS(PUBLISH_NAME)
    If ActiveSheet.Name = PUBLISH_NAME And ActiveCell.Row >= 4 Then
        job = T(sh.Cells(ActiveCell.Row, 1).Value2)
    End If
    If Len(job) = 0 Then
        r = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
        If r < 4 Then Err.Raise 5, , "No publish job"
        job = T(sh.Cells(r, 1).Value2)
    End If
    VerifyPublishJob job
    sh.Activate
    MsgBox "Publish result updated. REVIEW means inspect the PDF and native CSV; ERROR names the affected sheet.", vbInformation
    Exit Sub
failed:
    MsgBox "Verification stopped: " & Err.Description, vbExclamation
End Sub

Private Function ReadLocalText(ByVal path As String) As String
    Dim f As Object, stream As Object, b As String, charset As String
    Set f = FS()
    If Not f.FileExists(path) Then Exit Function
    If f.GetFile(path).Size > 8388608 Then Err.Raise 5, , "Report exceeds 8 MB"
    If f.GetFile(path).Size = 0 Then Exit Function
    b = ReadBinarySlice(path, 0, 3)
    If Left$(b, 2) = ChrW(255) & ChrW(254) Then
        charset = "unicode"
    ElseIf Left$(b, 2) = ChrW(254) & ChrW(255) Then
        charset = "unicodeFFFE"
    ElseIf b = ChrW(239) & ChrW(187) & ChrW(191) Then
        charset = "utf-8"
    End If
    If Len(charset) > 0 Then
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 2: stream.Charset = charset: stream.Open: stream.LoadFromFile path
        ReadLocalText = stream.ReadText
        stream.Close
    Else
        Set stream = f.OpenTextFile(path, 1, False, -2)
        ReadLocalText = stream.ReadAll
        stream.Close
    End If
End Function

Private Function CsvRow(ByVal line As String) As Collection
    Dim result As New Collection, value As String, inside As Boolean, i As Long, ch As String
    For i = 1 To Len(line)
        ch = Mid$(line, i, 1)
        If ch = """" Then
            If inside And Mid$(line, i + 1, 1) = """" Then
                value = value & """"
                i = i + 1
            Else
                inside = Not inside
            End If
        ElseIf ch = "," And Not inside Then
            result.Add value
            value = ""
        Else
            value = value & ch
        End If
    Next
    If inside Then Err.Raise 5, , "Incomplete CSV quoting; inspect native report"
    result.Add value
    Set CsvRow = result
End Function

Private Function HeaderKey(ByVal value As String) As String
    HeaderKey = LCase$(Trim$(Replace(value, ChrW(&HFEFF&), "")))
End Function

Private Function CsvOutcome(ByVal raw As String) As String
    Dim v As String
    v = HeaderKey(raw)
    Select Case v
    Case "success", "succeeded", "plotted successfully", "published successfully", "completed successfully", "no errors", "0 errors", (ChrW(&H6210&) & ChrW(&H529F&)), (ChrW(&H6253&) & ChrW(&H5370&) & ChrW(&H6210&) & ChrW(&H529F&)), (ChrW(&H53D1&) & ChrW(&H5E03&) & ChrW(&H6210&) & ChrW(&H529F&)), (ChrW(&H5DF2&) & ChrW(&H6210&) & ChrW(&H529F&) & ChrW(&H6253&) & ChrW(&H5370&)), (ChrW(&H6B63&) & ChrW(&H5E38&) & ChrW(&H306B&) & ChrW(&H5370&) & ChrW(&H5237&) & ChrW(&H3055&) & ChrW(&H308C&) & ChrW(&H307E&) & ChrW(&H3057&) & ChrW(&H305F&))
        CsvOutcome = "SUCCESS"
    Case "error", "failed", "cancelled", "canceled", "plot failed", "publish failed", "not plotted", (ChrW(&H5931&) & ChrW(&H8D25&)), (ChrW(&H9519&) & ChrW(&H8BEF&)), (ChrW(&H5DF2&) & ChrW(&H53D6&) & ChrW(&H6D88&)), (ChrW(&H6253&) & ChrW(&H5370&) & ChrW(&H5931&) & ChrW(&H8D25&)), (ChrW(&H53D1&) & ChrW(&H5E03&) & ChrW(&H5931&) & ChrW(&H8D25&)), (ChrW(&H30A8&) & ChrW(&H30E9&) & ChrW(&H30FC&)), (ChrW(&H5931&) & ChrW(&H6557&)), (ChrW(&H30AD&) & ChrW(&H30E3&) & ChrW(&H30F3&) & ChrW(&H30BB&) & ChrW(&H30EB&))
        CsvOutcome = "ERROR"
    Case Else
        If InStr(v, "failed") > 0 Or InStr(v, "cancelled") > 0 Or InStr(v, "canceled") > 0 Or InStr(v, "not plotted") > 0 Then
            CsvOutcome = "ERROR"
        Else
            CsvOutcome = "UNKNOWN"
        End If
    End Select
End Function

Private Sub ParsePublishCsv(ByVal filename As String, ByVal ids As Object, ByVal aliases As Object, ByVal outcomes As Object, ByVal details As Object)
    Dim content As String, lines As Variant, line As Variant, fields As Collection, r As Long, i As Long, sheetCol As Long, statusCol As Long
    Dim heading As String, label As String, raw As String, outcome As String, key As String
    If Not ExistsFile(filename) Then Exit Sub
    content = ReadLocalText(filename)
    lines = Split(Replace(Replace(content, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    For Each line In lines
        If Len(T(line)) > 0 Then
            Set fields = CsvRow(CStr(line))
            If sheetCol = 0 Or statusCol = 0 Then
                sheetCol = 0: statusCol = 0
                For i = 1 To fields.Count
                    heading = HeaderKey(CStr(fields(i)))
                    If heading = "sheet name" Or heading = "sheet" Or heading = (ChrW(&H56FE&) & ChrW(&H7EB8&) & ChrW(&H540D&) & ChrW(&H79F0&)) Or heading = (ChrW(&H56FE&) & ChrW(&H540D&)) Or heading = (ChrW(&H56FE&) & ChrW(&H7EB8&) & ChrW(&H540D&)) Or heading = (ChrW(&H56FE&) & ChrW(&H7EB8&)) Or heading = (ChrW(&H30B7&) & ChrW(&H30FC&) & ChrW(&H30C8&) & ChrW(&H540D&)) Then sheetCol = i
                    If heading = "final status" Or heading = "status" Or heading = (ChrW(&H6700&) & ChrW(&H7EC8&) & ChrW(&H72B6&) & ChrW(&H6001&)) Or heading = (ChrW(&H72B6&) & ChrW(&H6001&)) Or heading = (ChrW(&H6700&) & ChrW(&H7D42&) & ChrW(&H30B9&) & ChrW(&H30C6&) & ChrW(&H30FC&) & ChrW(&H30BF&) & ChrW(&H30B9&)) Or heading = (ChrW(&H30B9&) & ChrW(&H30C6&) & ChrW(&H30FC&) & ChrW(&H30BF&) & ChrW(&H30B9&)) Then statusCol = i
                Next
            ElseIf fields.Count >= Application.Max(sheetCol, statusCol) Then
                label = T(fields(sheetCol))
                raw = T(fields(statusCol))
                key = ""
                If ids.Exists(label) Then
                    key = label
                ElseIf aliases.Exists(label) Then
                    key = CStr(aliases(label))
                End If
                If Len(key) > 0 Then
                    outcome = CsvOutcome(raw)
                    If outcomes.Exists(key) Then
                        outcomes(key) = "UNKNOWN"
                        details(key) = "Duplicate native report entries; inspect CSV"
                    Else
                        outcomes.Add key, outcome
                        details.Add key, raw
                    End If
                End If
            End If
        End If
    Next
End Sub

Private Sub VerifyPublishJob(ByVal job As String)
    On Error GoTo failed
    Dim sh As Worksheet, s As Worksheet, rows As Object, aliases As Object, outcomes As Object, details As Object, fsObj As Object, register As Object
    Dim r As Long, last As Long, key As Variant, id As String, aliasName As String, pdf As String, report As String, marker As String
    Dim witness As String, containerOk As Boolean, declaredPages As Long, expected As Long, allOk As Boolean, status As String, why As String, raw As String
    Set sh = WS(PUBLISH_NAME)
    Set s = WS(SHEETS_NAME)
    Set fsObj = FS()
    Set rows = CreateObject("Scripting.Dictionary"): rows.CompareMode = vbTextCompare
    Set aliases = CreateObject("Scripting.Dictionary"): aliases.CompareMode = vbTextCompare
    Set outcomes = CreateObject("Scripting.Dictionary"): outcomes.CompareMode = vbTextCompare
    Set details = CreateObject("Scripting.Dictionary"): details.CompareMode = vbTextCompare
    last = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
    For r = 4 To last
        If StrComp(T(sh.Cells(r, 1).Value2), job, vbTextCompare) = 0 Then
            id = T(sh.Cells(r, 3).Value2)
            If rows.Exists(id) Then Err.Raise 5, , "Duplicate manifest sheet ID"
            rows.Add id, r
            aliasName = fsObj.GetBaseName(T(sh.Cells(r, 4).Value2)) & "-" & T(sh.Cells(r, 5).Value2)
            If aliases.Exists(aliasName) Then aliases(aliasName) = "" Else aliases.Add aliasName, id
            If rows.Count = 1 Then
                pdf = T(sh.Cells(r, 6).Value2): report = T(sh.Cells(r, 7).Value2): marker = T(sh.Cells(r, 8).Value2)
            ElseIf StrComp(pdf, T(sh.Cells(r, 6).Value2), vbTextCompare) <> 0 Or StrComp(report, T(sh.Cells(r, 7).Value2), vbTextCompare) <> 0 Or StrComp(marker, T(sh.Cells(r, 8).Value2), vbTextCompare) <> 0 Then
                Err.Raise 5, , "Inconsistent manifest"
            End If
        End If
    Next
    expected = rows.Count
    If expected = 0 Then Err.Raise 5, , "Unknown publish job"
    Set register = CreateObject("Scripting.Dictionary"): register.CompareMode = vbTextCompare
    On Error Resume Next
    Dim rr As Long, registerKey As String
    For rr = FIRST_ROW To LastRow(s)
        If IsPublishRegisterRow(s, rr, pdf) Then
            registerKey = RowDwg(s, rr) & "|" & T(s.Cells(rr, 7).Value2)
            If register.Exists(registerKey) Then register(registerKey) = 0 Else register.Add registerKey, rr
        End If
    Next
    On Error GoTo failed
    If ExistsFile(marker) Then witness = Trim$(Split(Replace(ReadLocalText(marker), vbCrLf, vbLf), vbLf)(0))
    If witness = "RETURNED" Or witness = "ERROR" Then
        containerOk = PdfContainerPresent(pdf)
        If containerOk Then declaredPages = ClassicPdfPageCount(pdf)
        ParsePublishCsv report, rows, aliases, outcomes, details
    End If
    allOk = (expected = outcomes.Count)
    For Each key In rows.Keys
        If Not outcomes.Exists(key) Then
            allOk = False
        ElseIf outcomes(key) <> "SUCCESS" Then
            allOk = False
        End If
    Next
    For Each key In rows.Keys
        r = CLng(rows(key))
        raw = ""
        If details.Exists(key) Then raw = CStr(details(key))
        status = "REVIEW": why = "Native report unrecognized/missing sheet or PDF page tree not verified"
        If witness = "" Then
            status = "SUBMITTED": why = "Awaiting native command return marker"
        ElseIf witness = "ERROR" Then
            status = "ERROR": why = "Native command returned an error"
        ElseIf witness <> "RETURNED" Then
            status = "REVIEW": why = "Unknown native command return marker"
        ElseIf Not containerOk Then
            status = "ERROR": why = "Expected PDF missing or PDF header/EOF invalid"
        ElseIf outcomes.Exists(key) Then
            If outcomes(key) = "ERROR" Then
                status = "ERROR": why = "Native sheet failed: " & raw
            ElseIf allOk And declaredPages = expected Then
                status = "VERIFIED": why = "Native CSV success for all sheets; PDF root page count " & declaredPages
            ElseIf declaredPages > 0 And declaredPages <> expected Then
                status = "REVIEW": why = "PDF declared " & declaredPages & " pages; expected " & expected & "; native status " & raw
            Else
                why = "PDF exists; native status " & raw & "; full job/page tree needs review"
            End If
        End If
        sh.Cells(r, 9).Value2 = status
        sh.Cells(r, 10).Value2 = why
        sh.Cells(r, 11).Value2 = Format$(Now, "yyyy-mm-dd hh:nn:ss")
        ' Check exact job snapshot; never update unrelated or renamed register rows.
        registerKey = T(sh.Cells(r, 4).Value2) & "|" & T(sh.Cells(r, 5).Value2)
        If register.Exists(registerKey) Then
            rr = CLng(register(registerKey))
            If rr > 0 And status <> "SUBMITTED" Then RowStatus s, rr, "PUBLISH", status, why & " | " & pdf
        End If
    Next
    Exit Sub
failed:
    why = Err.Description
    On Error Resume Next
    If Not rows Is Nothing Then
        For Each key In rows.Keys
            r = CLng(rows(key))
            sh.Cells(r, 9).Value2 = "REVIEW"
            sh.Cells(r, 10).Value2 = "Verification interrupted: " & why
        Next
    End If
    LogLine "PUBLISH_VERIFY", 0, "REVIEW", why
    On Error GoTo 0
    MsgBox "Verification could not parse the native report/PDF: " & why, vbExclamation
End Sub

Private Function ReadBinarySlice(ByVal path As String, ByVal offset As Long, ByVal requested As Long) As String
    Dim ff As Integer, openFlag As Boolean, total As Long, count As Long, data() As Byte, i As Long, tmp As String, n As Long, msg As String
    On Error GoTo failed
    ff = FreeFile
    Open path For Binary Access Read As #ff
    openFlag = True
    total = LOF(ff)
    If offset < 0 Or offset > total Or requested < 0 Then Err.Raise 5, , "Invalid file offset"
    count = Application.Min(requested, total - offset)
    If count > 0 Then
        ReDim data(0 To count - 1)
        Get #ff, offset + 1, data
        tmp = String$(count, Chr$(0))
        For i = 0 To count - 1
            Mid$(tmp, i + 1, 1) = ChrW(data(i))
        Next
    End If
    Close #ff
    ReadBinarySlice = tmp
    Exit Function
failed:
    n = Err.Number: msg = Err.Description
    On Error Resume Next
    If openFlag Then Close #ff
    On Error GoTo 0
    Err.Raise n, , msg
End Function

Private Function PdfContainerPresent(ByVal path As String) As Boolean
    Dim size As Double, tail As String
    On Error GoTo unknown
    If Not ExistsFile(path) Then Exit Function
    size = FS().GetFile(path).Size
    If size < 20# Or size > 2147483647# Then Exit Function
    If ReadBinarySlice(path, 0, 5) <> "%PDF-" Then Exit Function
    tail = ReadBinarySlice(path, CLng(Application.Max(0#, size - 4096#)), 4096)
    PdfContainerPresent = Not RxFirst(tail, "%%EOF\s*$") Is Nothing
unknown:
End Function

Private Function RxFirst(ByVal value As String, ByVal pattern As String) As Object
    Dim re As Object, matches As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = pattern: re.Global = False: re.IgnoreCase = False
    Set matches = re.Execute(value)
    If matches.Count > 0 Then Set RxFirst = matches(0)
End Function

Private Function ClassicPdfPageCount(ByVal path As String) As Long
    ' Read ONLY a simple classic xref and the exact catalog/pages-object offsets.
    ' Compressed xref/object streams, incremental files and encrypted files remain UNKNOWN (0).
    On Error GoTo unknown
    Dim f As Object, size As Long, tail As String, xref As String, lines As Variant, line As String, offsets As Object, m As Object, rootRef As Object
    Dim pos As Long, i As Long, j As Long, firstObj As Long, count As Long, k As String, trailer As String
    Dim catalog As String, pages As String, pagesRef As Object, objNo As Long, gen As Long, offset As Long
    Set f = FS()
    If Not PdfContainerPresent(path) Then Exit Function
    size = CLng(f.GetFile(path).Size)
    tail = ReadBinarySlice(path, Application.Max(0, size - 4096), 4096)
    Set m = RxFirst(tail, "startxref\s+([0-9]+)\s+%%EOF\s*$")
    If m Is Nothing Then Exit Function
    pos = CLng(m.SubMatches(0))
    If pos < 0 Or pos >= size Then Exit Function
    xref = ReadBinarySlice(path, pos, Application.Min(1048576, size - pos))
    If Left$(xref, 4) <> "xref" Then Exit Function
    lines = Split(Replace(Replace(xref, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    Set offsets = CreateObject("Scripting.Dictionary")
    i = 1
    Do While i <= UBound(lines)
        line = Trim$(CStr(lines(i)))
        If line = "trailer" Or Left$(line, 9) = "trailer<<" Then
            trailer = Mid$(xref, InStr(1, xref, "trailer", vbBinaryCompare))
            Exit Do
        End If
        If Len(line) = 0 Then
            i = i + 1
        Else
            Set m = RxFirst(line, "^([0-9]+)\s+([0-9]+)$")
            If m Is Nothing Then Exit Function
            firstObj = CLng(m.SubMatches(0)): count = CLng(m.SubMatches(1))
            If count < 1 Or count > 100000 Or i + count > UBound(lines) Then Exit Function
            For j = 0 To count - 1
                Set m = RxFirst(Trim$(CStr(lines(i + 1 + j))), "^([0-9]{10})\s+([0-9]{5})\s+([nf])$")
                If m Is Nothing Then Exit Function
                If m.SubMatches(2) = "n" Then
                    k = CStr(firstObj + j) & "|" & CStr(CLng(m.SubMatches(1)))
                    If offsets.Exists(k) Then Exit Function
                    offsets.Add k, CLng(m.SubMatches(0))
                End If
            Next
            i = i + count + 1
        End If
    Loop
    If Len(trailer) = 0 Then Exit Function
    If InStr(trailer, "/Encrypt") > 0 Or InStr(trailer, "/Prev") > 0 Or InStr(trailer, "/XRefStm") > 0 Then Exit Function
    Set rootRef = RxFirst(trailer, "/Root\s+([0-9]+)\s+([0-9]+)\s+R")
    If rootRef Is Nothing Then Exit Function
    k = CStr(CLng(rootRef.SubMatches(0))) & "|" & CStr(CLng(rootRef.SubMatches(1)))
    If Not offsets.Exists(k) Then Exit Function
    objNo = CLng(rootRef.SubMatches(0)): gen = CLng(rootRef.SubMatches(1))
    catalog = ReadPdfObject(path, CLng(offsets(k)), objNo, gen)
    If RxFirst(catalog, "/Type\s*/Catalog\b") Is Nothing Then Exit Function
    Set pagesRef = RxFirst(catalog, "/Pages\s+([0-9]+)\s+([0-9]+)\s+R")
    If pagesRef Is Nothing Then Exit Function
    k = CStr(CLng(pagesRef.SubMatches(0))) & "|" & CStr(CLng(pagesRef.SubMatches(1)))
    If Not offsets.Exists(k) Then Exit Function
    pages = ReadPdfObject(path, CLng(offsets(k)), CLng(pagesRef.SubMatches(0)), CLng(pagesRef.SubMatches(1)))
    If RxFirst(pages, "/Type\s*/Pages\b") Is Nothing Then Exit Function
    Set m = RxFirst(pages, "/Count\s+([0-9]+)\b(?!\s+[0-9]+\s+R)")
    If m Is Nothing Then Exit Function
    count = CLng(m.SubMatches(0))
    If count > 0 Then ClassicPdfPageCount = count
unknown:
End Function

Private Function ReadPdfObject(ByVal path As String, ByVal offset As Long, ByVal objNo As Long, ByVal gen As Long) As String
    Dim raw As String, closeAt As Long
    raw = ReadBinarySlice(path, offset, 32768)
    If RxFirst(raw, "^" & CStr(objNo) & "\s+" & CStr(gen) & "\s+obj\b") Is Nothing Then Exit Function
    closeAt = InStr(1, raw, "endobj", vbBinaryCompare)
    If closeAt = 0 Then Exit Function
    raw = Left$(raw, closeAt - 1)
    If InStr(raw, "stream") > 0 Then Exit Function
    ReadPdfObject = raw
End Function

Private Sub RejectXref(ByVal doc As Object, ByVal block As Object)
    Dim definition As Object
    If block Is Nothing Then Exit Sub
    Set definition = doc.Blocks.Item(block.Name)
    If definition.IsXRef Then Err.Raise 5, , "This frame is an Xref. Continue to edit the shared referenced DWG; do not replace it with a local frame."
End Sub

Private Function IsPublishRegisterRow(ByVal s As Worksheet, ByVal r As Long, ByVal pdf As String) As Boolean
    Dim state As String, detail As String
    state = T(s.Cells(r, 17).Value2)
    detail = T(s.Cells(r, 18).Value2)
    Select Case state
    Case "SUBMITTED", "REVIEW", "ERROR", "VERIFIED"
        If StrComp(detail, pdf, vbTextCompare) = 0 Then
            IsPublishRegisterRow = True
        ElseIf Len(detail) > Len(pdf) + 3 Then
            IsPublishRegisterRow = (StrComp(Right$(detail, Len(pdf) + 3), " | " & pdf, vbTextCompare) = 0)
        End If
    End Select
End Function

Public Sub RunDemoAcceptance()
    ' Actual Windows integration harness. Only NEW synthetic documents, with uniquely named files/pages.
    ' No production DWG can enter this test because references come only from Documents.Add.
    On Error GoTo failed
    Dim app As Object, demoDoc As Object, qa As Worksheet, l As Object, b As Object, v As Object, e As Object, attrs As Object
    Dim row As Long, i As Long, paper As String, w As Double, h As Double, path As String, dir As String, factor As Double
    Dim valid As Object, result As String, p As Variant, found As Boolean, pdf As String, f As Object
    If Config("DEMO_MODE") <> "Y" Then Err.Raise 5, , "Use a fresh demo workbook for integration acceptance"
    For Each p In Array("A3", "A4")
        If Len(PaperSetting("TEMPLATE", CStr(p))) > 0 Or Len(PaperSetting("PAGE", CStr(p))) > 0 Then Err.Raise 5, , "Use demo defaults: no custom template or named page setup"
        If BlockForPaper(CStr(p)) <> B_MARK & "_" & CStr(p) Then Err.Raise 5, , "Use built-in demo frames"
    Next
    result = SelfTestReport()
    If Left$(result, 4) <> "PASS" Then Err.Raise 5, , result
    If MsgBox("Run native Windows Excel/AutoCAD integration acceptance on two new synthetic drawings? Existing drawings are not modified or saved. Outputs go into unique output folders.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    Set app = CadApp()
    Set f = FS()
    dir = JobFolder(OutputFolder(), "native_QA")
    Set qa = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    qa.Name = "QA_" & Format$(Now, "yymmdd_hhnnss") & "_" & Left$(f.GetBaseName(f.GetTempName), 5)
    qa.Cells(1, 1).Value2 = "Native CAD acceptance - generated drawings only"
    qa.Cells(2, 1).Value2 = dir
    Dim headers As Variant
    headers = Array("Selected", "DWG", "Number", "Title", "Scale", "Paper", "Layout")
    For i = 0 To UBound(headers)
        qa.Cells(4, i + 1).Value2 = headers(i)
    Next
    Set valid = CreateObject("Scripting.Dictionary")
    For i = 1 To 2
        row = FIRST_ROW + i - 1
        If i = 1 Then paper = "A3" Else paper = "A4"
        PaperSize paper, w, h
        Set demoDoc = app.Documents.Add
        demoDoc.SetVariable "INSUNITS", 4
        DrawFullFrameDemo demoDoc, w * 100#, h * 100#
        qa.Cells(row, 1).Value2 = "Y"
        qa.Cells(row, 3).Value2 = "QA-0" & i
        qa.Cells(row, 4).Value2 = "Acceptance_" & i
        qa.Cells(row, 5).NumberFormat = "@"
        qa.Cells(row, 5).Value2 = "1:100"
        qa.Cells(row, 6).Value2 = paper
        qa.Cells(row, 7).Value2 = DesiredLayoutName(qa, row)
        qa.Cells(row, 9).Value2 = "Old imported value"
        qa.Cells(row, 13).Value2 = 0: qa.Cells(row, 14).Value2 = 0
        qa.Cells(row, 15).Value2 = w * 100#: qa.Cells(row, 16).Value2 = h * 100#
        If i = 1 Then qa.Cells(row, COL_MODE).Value2 = "PAPER" Else qa.Cells(row, COL_MODE).Value2 = "SCALED"
        qa.Cells(row, COL_ALIGN).Value2 = "FRAME"
        qa.Cells(row, COL_COMMON_MODE).Value2 = "PROJECT"
        MakeLayout demoDoc, qa, row
        Set l = FindLayout(demoDoc, T(qa.Cells(row, 7).Value2))
        If l Is Nothing Then Err.Raise 5, , "QA: created layout missing"
        Set b = RowFrame(l, qa, row)
        Set attrs = AttrDict(b)
        If Not attrs.Exists("PROJECT") Then Err.Raise 5, , "QA: PROJECT attribute missing"
        Set e = attrs("PROJECT")
        If e.TextString <> ResolveCommonText("Old imported value", Config("PROJECT_DEFAULT"), "PROJECT") Then Err.Raise 5, , "QA: common precedence"
        qa.Cells(row, 4).Value2 = "Revised_" & i
        CheckSync demoDoc, l, qa, row
        SyncLayoutOne demoDoc, l, qa, row
        Set l = FindLayout(demoDoc, DesiredLayoutName(qa, row))
        If l Is Nothing Then Err.Raise 5, , "QA: synchronized layout missing"
        Set b = RowFrame(l, qa, row)
        Set attrs = AttrDict(b)
        Set e = attrs("TITLE")
        If e.TextString <> "Revised_" & i Then Err.Raise 5, , "QA: title sync mismatch"
        factor = FrameFactor(qa, row)
        found = False
        For Each e In l.Block
            If StrComp(e.Handle, T(qa.Cells(row, COL_VIEWPORT).Value2), vbTextCompare) = 0 Then
                If e.ObjectName <> "AcDbViewport" Then Err.Raise 5, , "QA: wrong handle type"
                If Abs(e.CustomScale - factor / 100#) > factor / 100# * 0.000001 Or Not e.DisplayLocked Then Err.Raise 5, , "QA: scale/lock check failed"
                found = True
            End If
        Next
        If Not found Then Err.Raise 5, , "QA: managed viewport missing"
        path = JoinPath(dir, "qa_" & paper & ".dwg")
        If ExistsFile(path) Then Err.Raise 5, , "QA output unexpectedly exists"
        demoDoc.SaveAs path
        qa.Cells(row, 2).NumberFormat = "@"
        qa.Cells(row, 2).Value2 = path
        pdf = JoinPath(dir, "qa_" & paper & ".pdf")
        PrintLayout demoDoc, l, paper, pdf
        If Not PdfContainerPresent(pdf) Then Err.Raise 5, , "QA: single PDF missing/invalid"
        If ClassicPdfPageCount(pdf) > 0 And ClassicPdfPageCount(pdf) <> 1 Then Err.Raise 5, , "QA: single PDF count differs"
        RowStatus qa, row, "QA", "REVIEW", "Create/name/attribute/viewport readback passed; inspect single PDF: " & pdf
        valid.Add CStr(row), True
    Next
    LogLine "QA", 0, "REVIEW", "Both synthetic layout/sync/viewport and single PDF readback passed. Native multi-PDF below; visual acceptance required."
    PublishSelected qa, app, valid
    qa.Activate
    MsgBox "Native QA steps finished. Review QA sheet, Publish report, actual two-page PDF and visual scale. Test drawings remain open in " & dir, vbInformation
    Exit Sub
failed:
    result = Err.Description
    On Error Resume Next
    LogLine "QA", row, "ERROR", result
    On Error GoTo 0
    MsgBox "Native QA stopped: " & result & ". Existing engineering drawings were not saved; preserve synthetic output and log.", vbExclamation
End Sub

Private Sub DrawFullFrameDemo(ByVal doc As Object, ByVal w As Double, ByVal h As Double)
    Dim layer As Object, ent As Object
    Set layer = doc.Layers.Add("CLM_DEMO_RECT_NP")
    layer.Plottable = False
    Set ent = doc.ModelSpace.AddLine(Pt(0, 0), Pt(w, 0)): ent.Layer = layer.Name
    Set ent = doc.ModelSpace.AddLine(Pt(w, 0), Pt(w, h)): ent.Layer = layer.Name
    Set ent = doc.ModelSpace.AddLine(Pt(w, h), Pt(0, h)): ent.Layer = layer.Name
    Set ent = doc.ModelSpace.AddLine(Pt(0, h), Pt(0, 0)): ent.Layer = layer.Name
    AddLine doc.ModelSpace, w * 0.1, h * 0.25, w * 0.9, h * 0.25
    AddLine doc.ModelSpace, w * 0.9, h * 0.25, w * 0.9, h * 0.85
    AddLine doc.ModelSpace, w * 0.9, h * 0.85, w * 0.1, h * 0.85
    AddLine doc.ModelSpace, w * 0.1, h * 0.85, w * 0.1, h * 0.25
    AddLine doc.ModelSpace, w / 2#, h * 0.25, w / 2#, h * 0.85
    AddLine doc.ModelSpace, w * 0.1, h * 0.55, w * 0.9, h * 0.55
End Sub

Public Function SelfTestFixtureReport() As String
    ' Optional packaged fixtures, no AutoCAD and no register writes.
    On Error GoTo failed
    Dim folder As String, ids As Object, aliases As Object, outcomes As Object, details As Object
    folder = ResolvePath("../samples/qa")
    If Not ExistsFile(JoinPath(folder, "two-pages.pdf")) Then Err.Raise 5, , "Download the full ZIP and keep the workbook in workbooks/"
    If Not PdfContainerPresent(JoinPath(folder, "two-pages.pdf")) Then Err.Raise 5, , "PDF fixture header/EOF"
    If ClassicPdfPageCount(JoinPath(folder, "two-pages.pdf")) <> 2 Then Err.Raise 5, , "Classic PDF fixture page count"
    Set ids = CreateObject("Scripting.Dictionary")
    ids.Add "CLM000001-QA-01", 1: ids.Add "CLM000002-QA-02", 2
    Set aliases = CreateObject("Scripting.Dictionary")
    Set outcomes = CreateObject("Scripting.Dictionary")
    Set details = CreateObject("Scripting.Dictionary")
    ParsePublishCsv JoinPath(folder, "native-log-success.csv"), ids, aliases, outcomes, details
    If outcomes.Count <> 2 Then Err.Raise 5, , "Expected 2 report entries"
    If outcomes("CLM000001-QA-01") <> "SUCCESS" Or outcomes("CLM000002-QA-02") <> "SUCCESS" Then Err.Raise 5, , "Positive report fixture"
    Set outcomes = CreateObject("Scripting.Dictionary")
    Set details = CreateObject("Scripting.Dictionary")
    ParsePublishCsv JoinPath(folder, "native-log-partial.csv"), ids, aliases, outcomes, details
    If outcomes.Count <> 2 Then Err.Raise 5, , "Expected 2 partial report entries"
    If outcomes("CLM000001-QA-01") <> "SUCCESS" Or outcomes("CLM000002-QA-02") <> "ERROR" Then Err.Raise 5, , "Partial failure report fixture"
    SelfTestFixtureReport = "PASS: classic PDF count + successful and partial CSV reports."
    Exit Function
failed:
    SelfTestFixtureReport = "FAIL: " & Err.Description
End Function

Private Function MediaOrientation(ByVal rawW As Double, ByVal rawH As Double, ByVal w As Double, ByVal h As Double) As Long
    MediaOrientation = -1
    If Abs(rawW - w) <= 1# And Abs(rawH - h) <= 1# Then
        MediaOrientation = ac0degrees
    ElseIf Abs(rawW - h) <= 1# And Abs(rawH - w) <= 1# Then
        MediaOrientation = ac90degrees
    End If
End Function
