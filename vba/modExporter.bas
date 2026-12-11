Attribute VB_Name = "modExporter"
'==============================================================================
' DGN -> ArcGIS Layer Exporter  (VBA edition)
' Created by Robert Ratliff  -  Build 2026-12-11
'
' Exports the selected MicroStation elements to shapefiles plus ArcGIS Pro
' layer files (.lyrx), the same way DGN-ArcGIS_Layer_Exporter.py does.
'
' Run:  vba run [DGN_ArcGIS_Layer_Exporter]modExporter.Main
'==============================================================================
Option Explicit

Public Const BUILD_ID As String = "2026-12-11"
Public Const APP_CAPTION As String = "DGN-ArcGIS Layer Exporter (VDOT)"

Public Const KIND_POINT As String = "POINT"
Public Const KIND_TEXT As String = "TEXT"
Public Const KIND_LINE As String = "LINE"
Public Const KIND_POLYGON As String = "POLYGON"

Private Const LINE_SEP As String = " | "
Private Const CAP_TO_EM As Double = 1.4
Private Const STYLE_BYLEVEL As Long = &H7FFFFFFF
Private Const STYLE_BYCELL As Long = &H7FFFFFFE

' ---- read options -----------------------------------------------------------
Public optTolerance As Double
Public optGlobalOrigin As Boolean
Public optExplodeCells As Boolean
Public optClosedAsPolygons As Boolean
Public optIncludeText As Boolean
Public optUnsupportedAsPoints As Boolean
Public optUseGcs As Boolean

' ---- export options ---------------------------------------------------------
Public optOutDir As String
Public optBaseName As String
Public optOrganize As String          ' geometry | level
Public optOutputFiles As String       ' group | separate | both
Public optSymbology As String         ' microstation | level | single
Public optSingleR As Long, optSingleG As Long, optSingleB As Long
Public optFillOpacity As Long
Public optLabelSize As Double
Public optShowAnchors As Boolean
Public optWithZ As Boolean
Public optWhiteToBlack As Boolean
Public optTextSizeMode As String      ' refscale | view | fixed
Public optRefScale As Double
Public optMetersPerUnit As Double     ' 0 = unknown
Public optRelativePaths As Boolean
Public optPrjWkt As String

' ---- UI hooks ---------------------------------------------------------------
Public gLogSink As Object             ' frmLayerExporter (AddLog / SetProgress)

' ---- reader state -----------------------------------------------------------
Private mGcs As Object
Private mGcsMode As Long              ' 0 = none, 1 = affine fit, 2 = per point
Private mAff(0 To 7) As Double        ' x' = a*x + b*y + c ; y' = d*x + e*y + f ; z' = g*z + h
Private mGoX As Double, mGoY As Double, mGoZ As Double
Private mLenScale As Double
Private mMetersPerUnit As Double
Private mColorCache As Object
Private mFailed As Long

' ---- string builder ---------------------------------------------------------
Private sbBuf As String
Private sbLen As Long

Private mSwapWhite As Boolean

'==============================================================================
'  Entry points
'==============================================================================
Public Sub Main()
    ResetOptions
    frmLayerExporter.Show vbModeless
End Sub

Public Sub ResetOptions()
    optTolerance = 0.01
    optGlobalOrigin = True
    optExplodeCells = True
    optClosedAsPolygons = True
    optIncludeText = True
    optUnsupportedAsPoints = True
    optUseGcs = False
    optOutDir = ""
    optBaseName = "MicroStation"
    optOrganize = "geometry"
    optOutputFiles = "group"
    optSymbology = "microstation"
    optSingleR = 0: optSingleG = 112: optSingleB = 255
    optFillOpacity = 40
    optLabelSize = 9
    optShowAnchors = False
    optWithZ = False
    optWhiteToBlack = True
    optTextSizeMode = "refscale"
    optRefScale = 600
    optMetersPerUnit = 0
    optRelativePaths = True
    optPrjWkt = ""
End Sub

Public Function AppTitle() As String
    AppTitle = "DGN " & ChrW$(&H2192) & " ArcGIS Layer Exporter"
End Function

' Read the selection and write everything.  Returns the .lyrx paths written.
Public Function RunExport() As Collection
    Dim feats As Collection, counts As Object, f As clsFeature, k As Variant, s As String
    LogMsg "Reading selection..."
    Set feats = ReadSelection()
    Set counts = NewDict()
    For Each f In feats
        counts(f.Kind) = counts(f.Kind) + 1
    Next
    For Each k In counts.Keys
        If Len(s) Then s = s & ", "
        s = s & counts(k) & " " & LCase$(KindLabel(CStr(k)))
    Next
    If Len(s) = 0 Then s = "no features"
    LogMsg "  " & s
    LogMsg "Writing GIS files..."
    optMetersPerUnit = mMetersPerUnit
    Set RunExport = ExportFeatures(feats)
End Function

'==============================================================================
'  Logging / progress
'==============================================================================
Public Sub LogMsg(ByVal s As String)
    Debug.Print s
    If Not gLogSink Is Nothing Then
        On Error Resume Next
        gLogSink.AddLog s
    End If
End Sub

Private Sub ReportProgress(ByVal i As Long, ByVal n As Long, ByVal phase As String)
    If Not gLogSink Is Nothing Then
        On Error Resume Next
        gLogSink.SetProgress i, n, phase
    End If
    DoEvents
End Sub

'==============================================================================
'  Small helpers
'==============================================================================
Public Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

' Dictionary from key, value, key, value ...  (keeps insertion order)
Private Function JD(ParamArray kv() As Variant) As Object
    Dim d As Object, i As Long
    Set d = NewDict()
    For i = LBound(kv) To UBound(kv) - 1 Step 2
        d.Add kv(i), kv(i + 1)
    Next
    Set JD = d
End Function

Private Function JA(ParamArray items() As Variant) As Collection
    Dim c As New Collection, i As Long
    For i = LBound(items) To UBound(items)
        c.Add items(i)
    Next
    Set JA = c
End Function

Private Function JArr(ByVal arr As Variant) As Collection
    Dim c As New Collection, i As Long
    For i = LBound(arr) To UBound(arr)
        c.Add arr(i)
    Next
    Set JArr = c
End Function

Public Function KindLabel(ByVal kind As String) As String
    Select Case kind
    Case KIND_POINT: KindLabel = "Points"
    Case KIND_TEXT: KindLabel = "Text"
    Case KIND_LINE: KindLabel = "Lines"
    Case KIND_POLYGON: KindLabel = "Polygons"
    End Select
End Function

Private Function KindOrder(ByVal kind As String) As Long
    Select Case kind
    Case KIND_TEXT: KindOrder = 0
    Case KIND_POINT: KindOrder = 1
    Case KIND_LINE: KindOrder = 2
    Case Else: KindOrder = 3
    End Select
End Function

Public Function SafeName(ByVal text As String, Optional ByVal maxLen As Long = 60) As String
    Dim i As Long, ch As String, s As String, lastUs As Boolean
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Or ch = "_" Then
            s = s & ch
            lastUs = False
        ElseIf Not lastUs Then
            s = s & "_"
            lastUs = True
        End If
    Next
    Do While Left$(s, 1) = "_"
        s = Mid$(s, 2)
    Loop
    Do While Right$(s, 1) = "_"
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) = 0 Then s = "layer"
    If Left$(s, 1) >= "0" And Left$(s, 1) <= "9" Then s = "L_" & s
    SafeName = Left$(s, maxLen)
End Function

Private Function Clamp255(ByVal v As Long) As Long
    If v < 0 Then v = 0
    If v > 255 Then v = 255
    Clamp255 = v
End Function

Public Function RgbHex(ByVal r As Long, ByVal g As Long, ByVal b As Long) As String
    RgbHex = "#" & Right$("0" & Hex$(Clamp255(r)), 2) & Right$("0" & Hex$(Clamp255(g)), 2) & Right$("0" & Hex$(Clamp255(b)), 2)
End Function

' Locale-independent number text (JSON style).
Public Function NumStr(ByVal v As Double) As String
    Dim s As String
    s = Trim$(Str$(v))
    If Left$(s, 1) = "." Then
        s = "0" & s
    ElseIf Left$(s, 2) = "-." Then
        s = "-0" & Mid$(s, 2)
    End If
    NumStr = s
End Function

' Fixed decimals with "." as separator.
Public Function FixedStr(ByVal v As Double, ByVal decimals As Long) As String
    Dim s As String, dp As String
    If decimals > 0 Then
        s = Format$(v, "0." & String$(decimals, "0"))
    Else
        s = Format$(v, "0")
    End If
    dp = Mid$(Format$(1.5, "0.0"), 2, 1)
    If dp <> "." Then s = Replace(s, dp, ".")
    FixedStr = s
End Function

Private Function Atan2(ByVal y As Double, ByVal x As Double) As Double
    Const PI As Double = 3.14159265358979
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 Then
        If y >= 0 Then Atan2 = Atn(y / x) + PI Else Atan2 = Atn(y / x) - PI
    Else
        If y > 0 Then
            Atan2 = PI / 2
        ElseIf y < 0 Then
            Atan2 = -PI / 2
        Else
            Atan2 = 0
        End If
    End If
End Function

Private Function PtPerMeter() As Double
    PtPerMeter = 72# / 0.0254
End Function

' Collapse whitespace runs inside each line, drop empty lines, join with " | ".
Private Function CleanText(ByVal s As String) As String
    Dim lines() As String, i As Long, ln As String, out As String
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    s = Replace(s, ChrW$(&H2028), vbLf)
    s = Replace(s, ChrW$(&H2029), vbLf)
    s = Replace(s, vbVerticalTab, vbLf)
    lines = Split(s, vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = CollapseWs(lines(i))
        If Len(ln) Then
            If Len(out) Then out = out & LINE_SEP
            out = out & ln
        End If
    Next
    CleanText = out
End Function

Private Function CollapseWs(ByVal s As String) As String
    Dim i As Long, ch As String, out As String, inWs As Boolean
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = " " Or ch = vbTab Or ch = vbFormFeed Or ch = ChrW$(160) Or AscW(ch) = &H1C Or AscW(ch) = &H1D Or AscW(ch) = &H1E Or AscW(ch) = &H1F Then
            inWs = True
        Else
            If inWs And Len(out) > 0 Then out = out & " "
            inWs = False
            out = out & ch
        End If
    Next
    CollapseWs = out
End Function

' Python-style UTF-8 encoding of a VBA (UTF-16) string.
Public Function Utf8Bytes(ByVal s As String) As Byte()
    Dim b() As Byte, n As Long, i As Long, c As Long, c2 As Long
    If Len(s) = 0 Then
        Utf8Bytes = b
        Exit Function
    End If
    ReDim b(0 To Len(s) * 4)
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c >= &HD800& And c <= &HDBFF& And i < Len(s) Then
            c2 = AscW(Mid$(s, i + 1, 1)) And &HFFFF&
            If c2 >= &HDC00& And c2 <= &HDFFF& Then
                c = &H10000 + (c - &HD800&) * &H400& + (c2 - &HDC00&)
                i = i + 1
            End If
        End If
        If c < &H80& Then
            b(n) = c: n = n + 1
        ElseIf c < &H800& Then
            b(n) = &HC0 Or (c \ &H40&): b(n + 1) = &H80 Or (c And &H3F&): n = n + 2
        ElseIf c < &H10000 Then
            b(n) = &HE0 Or (c \ &H1000&): b(n + 1) = &H80 Or ((c \ &H40&) And &H3F&)
            b(n + 2) = &H80 Or (c And &H3F&): n = n + 3
        Else
            b(n) = &HF0 Or (c \ &H40000): b(n + 1) = &H80 Or ((c \ &H1000&) And &H3F&)
            b(n + 2) = &H80 Or ((c \ &H40&) And &H3F&): b(n + 3) = &H80 Or (c And &H3F&): n = n + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve b(0 To n - 1)
    Utf8Bytes = b
End Function

Private Sub WriteBytesFile(ByVal path As String, b() As Byte)
    Dim fh As Integer
    If Len(Dir$(path)) > 0 Then Kill path
    fh = FreeFile
    Open path For Binary Access Write As #fh
    If (Not Not b) <> 0 Then
        Put #fh, , b
    End If
    Close #fh
End Sub

Private Sub WriteUtf8File(ByVal path As String, ByVal text As String)
    Dim b() As Byte, st As Object
    On Error GoTo manual
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.Position = 0
    st.Type = 1
    st.Position = 3                       ' skip the BOM
    b = st.Read
    st.Close
    WriteBytesFile path, b
    Exit Sub
manual:
    On Error GoTo 0
    b = Utf8Bytes(text)
    WriteBytesFile path, b
End Sub

Private Function ReadTextFile(ByVal path As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    ReadTextFile = st.ReadText
    st.Close
End Function

Private Sub EnsureFolder(ByVal path As String)
    Dim parent As String, p As Long
    If Len(path) = 0 Then Exit Sub
    If Right$(path, 1) = "\" Then path = Left$(path, Len(path) - 1)
    If Len(Dir$(path, vbDirectory)) > 0 Then Exit Sub
    p = InStrRev(path, "\")
    If p > 3 Then
        parent = Left$(path, p - 1)
        EnsureFolder parent
    End If
    MkDir path
End Sub

Private Function JoinPath(ByVal a As String, ByVal b As String) As String
    If Right$(a, 1) = "\" Then JoinPath = a & b Else JoinPath = a & "\" & b
End Function

Private Function FullPath(ByVal p As String) As String
    On Error GoTo plain
    FullPath = CreateObject("Scripting.FileSystemObject").GetAbsolutePathName(p)
    Exit Function
plain:
    FullPath = p
End Function

'==============================================================================
'  Geometry helpers
'==============================================================================
' Close a ring and orient it (shapefile: outer = clockwise, holes = CCW).  Returns Empty if degenerate.
Private Function OrientRing(pts As Variant, ByVal clockwise As Boolean) As Variant
    Dim n As Long, m As Long, i As Long, a As Double, r() As Double, closeIt As Boolean
    OrientRing = Empty
    If IsEmpty(pts) Then Exit Function
    n = UBound(pts, 1) + 1
    If n < 3 Then Exit Function
    closeIt = (pts(0, 0) <> pts(n - 1, 0) Or pts(0, 1) <> pts(n - 1, 1))
    m = n
    If closeIt Then m = n + 1
    If m < 4 Then Exit Function
    ReDim r(0 To m - 1, 0 To 2)
    For i = 0 To n - 1
        r(i, 0) = pts(i, 0): r(i, 1) = pts(i, 1): r(i, 2) = pts(i, 2)
    Next
    If closeIt Then
        r(n, 0) = pts(0, 0): r(n, 1) = pts(0, 1): r(n, 2) = pts(0, 2)
    End If
    For i = 0 To m - 2
        a = a + r(i, 0) * r(i + 1, 1) - r(i + 1, 0) * r(i, 1)
    Next
    a = a / 2
    If a = 0 Then Exit Function
    If (a > 0) = clockwise Then
        Dim rr() As Double
        ReDim rr(0 To m - 1, 0 To 2)
        For i = 0 To m - 1
            rr(i, 0) = r(m - 1 - i, 0): rr(i, 1) = r(m - 1 - i, 1): rr(i, 2) = r(m - 1 - i, 2)
        Next
        OrientRing = rr
    Else
        OrientRing = r
    End If
End Function

Private Function PointCount(pts As Variant) As Long
    If IsEmpty(pts) Then
        PointCount = 0
    Else
        PointCount = UBound(pts, 1) + 1
    End If
End Function

Private Function OnePoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim p(0 To 0, 0 To 2) As Double
    p(0, 0) = x: p(0, 1) = y: p(0, 2) = z
    OnePoint = p
End Function

'==============================================================================
'  Coordinates
'==============================================================================
Private Sub ToXYZ(ByVal x As Double, ByVal y As Double, ByVal z As Double, ox As Double, oy As Double, oz As Double)
    Select Case mGcsMode
    Case 1
        ox = mAff(0) * x + mAff(1) * y + mAff(2)
        oy = mAff(3) * x + mAff(4) * y + mAff(5)
        oz = mAff(6) * z + mAff(7)
    Case 2
        GcsPoint x, y, z, ox, oy, oz
    Case Else
        ox = x + mGoX: oy = y + mGoY: oz = z + mGoZ
    End Select
End Sub

Private Sub GcsPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ox As Double, oy As Double, oz As Double)
    Dim p As Point3d, ll As GeoPoint3d, c As Point3d
    p = Point3dFromXYZ(x, y, z)
    ll = mGcs.LatLongFromMasterUnits(p)
    c = mGcs.CartesianFromLatLong(ll)
    ox = c.X: oy = c.Y: oz = c.Z
End Sub

' Convert a MicroStation Point3d array into the output Double(n, 3) array (duplicates removed).
Private Function PointsFromArray(v As Variant) As Variant
    Dim i As Long, n As Long, k As Long, out() As Double, x As Double, y As Double, z As Double
    PointsFromArray = Empty
    On Error GoTo done
    n = UBound(v) - LBound(v) + 1
    On Error GoTo 0
    If n <= 0 Then Exit Function
    ReDim out(0 To n - 1, 0 To 2)
    For i = LBound(v) To UBound(v)
        ToXYZ v(i).X, v(i).Y, v(i).Z, x, y, z
        If k = 0 Then
            out(k, 0) = x: out(k, 1) = y: out(k, 2) = z: k = k + 1
        ElseIf Abs(x - out(k - 1, 0)) > 0.000000001 Or Abs(y - out(k - 1, 1)) > 0.000000001 Or Abs(z - out(k - 1, 2)) > 0.000000001 Then
            out(k, 0) = x: out(k, 1) = y: out(k, 2) = z: k = k + 1
        End If
    Next
    If k = 0 Then Exit Function
    If k < n Then
        Dim t() As Double
        ReDim t(0 To k - 1, 0 To 2)
        For i = 0 To k - 1
            t(i, 0) = out(i, 0): t(i, 1) = out(i, 1): t(i, 2) = out(i, 2)
        Next
        PointsFromArray = t
    Else
        PointsFromArray = out
    End If
done:
End Function

' Units per meter of a CS-MAP unit name (0 = unknown).
Private Function MetersPerGcsUnit(ByVal u As String) As Double
    Select Case UCase$(Replace(Replace(Trim$(u), " ", ""), "-", ""))
    Case "METER", "METRE", "M": MetersPerGcsUnit = 1
    Case "FOOT", "USFOOT", "USSURVEYFOOT", "FT", "SURVEYFOOT": MetersPerGcsUnit = 1200# / 3937#
    Case "IFOOT", "INTERNATIONALFOOT", "IFT": MetersPerGcsUnit = 0.3048
    Case "KILOMETER", "KM": MetersPerGcsUnit = 1000
    Case Else: MetersPerGcsUnit = 0
    End Select
End Function

Private Sub SetupCoordinates(elems As Variant)
    Dim mr As ModelReference, mu As MeasurementUnit
    Set mr = ActiveModelReference
    mGcsMode = 0
    mGoX = 0: mGoY = 0: mGoZ = 0
    mLenScale = 1
    mMetersPerUnit = 0
    On Error Resume Next
    mu = mr.MasterUnit
    If Err.Number = 0 Then
        If mu.Base = msdMeasurementBaseMeter And mu.UnitsPerBaseNumerator > 0 Then
            mMetersPerUnit = mu.UnitsPerBaseDenominator / mu.UnitsPerBaseNumerator
        End If
    End If
    If mMetersPerUnit = 0 Then LogMsg "  ! could not read the master unit size; text will use a fixed label size"
    Err.Clear
    If Not optGlobalOrigin Then
        Dim go As Point3d
        go = mr.GlobalOrigin
        If Err.Number = 0 Then
            mGoX = go.X: mGoY = go.Y: mGoZ = go.Z
        Else
            LogMsg "  ! could not read the global origin"
        End If
        Err.Clear
    End If
    On Error GoTo 0
    If optUseGcs Then SetupGcs elems
End Sub

Private Sub SetupGcs(elems As Variant)
    Dim g As Object, i As Long, rg As Range3d, lo As Point3d, hi As Point3d, first As Boolean
    Dim px(0 To 4) As Double, py(0 To 4) As Double, qx(0 To 4) As Double, qy(0 To 4) As Double, qz(0 To 4) As Double
    Dim det As Double, ext As Double, er As Double, z0 As Double, z1 As Double, mpg As Double, dummy As Double
    On Error Resume Next
    Set g = ActiveModelReference.GetGCS(True)
    If g Is Nothing Then Set g = ActiveModelReference.GetGCS(False)
    On Error GoTo fail
    If g Is Nothing Then Exit Sub
    Set mGcs = g
    first = True
    For i = LBound(elems) To UBound(elems)
        rg = elems(i).Range
        If first Then
            lo = rg.Low: hi = rg.High: first = False
        Else
            If rg.Low.X < lo.X Then lo.X = rg.Low.X
            If rg.Low.Y < lo.Y Then lo.Y = rg.Low.Y
            If rg.High.X > hi.X Then hi.X = rg.High.X
            If rg.High.Y > hi.Y Then hi.Y = rg.High.Y
        End If
    Next
    If first Then Exit Sub
    If hi.X - lo.X < 100 Then hi.X = lo.X + 100
    If hi.Y - lo.Y < 100 Then hi.Y = lo.Y + 100
    px(0) = lo.X: py(0) = lo.Y
    px(1) = hi.X: py(1) = lo.Y
    px(2) = lo.X: py(2) = hi.Y
    px(3) = hi.X: py(3) = hi.Y
    px(4) = (lo.X + hi.X) / 2: py(4) = (lo.Y + hi.Y) / 2
    For i = 0 To 4
        GcsPoint px(i), py(i), 0, qx(i), qy(i), qz(i)
    Next
    GcsPoint px(0), py(0), 100, dummy, dummy, z1
    z0 = qz(0)
    ' affine from points 0, 1, 2
    mAff(0) = (qx(1) - qx(0)) / (px(1) - px(0)): mAff(1) = (qx(2) - qx(0)) / (py(2) - py(0))
    mAff(2) = qx(0) - mAff(0) * px(0) - mAff(1) * py(0)
    mAff(3) = (qy(1) - qy(0)) / (px(1) - px(0)): mAff(4) = (qy(2) - qy(0)) / (py(2) - py(0))
    mAff(5) = qy(0) - mAff(3) * px(0) - mAff(4) * py(0)
    mAff(6) = (z1 - z0) / 100: mAff(7) = z0
    ext = Abs(hi.X - lo.X) + Abs(hi.Y - lo.Y)
    For i = 3 To 4
        er = Abs(mAff(0) * px(i) + mAff(1) * py(i) + mAff(2) - qx(i)) + Abs(mAff(3) * px(i) + mAff(4) * py(i) + mAff(5) - qy(i))
        If er > 0.0000001 * (1 + ext) Then Exit For
    Next
    If i > 4 Then mGcsMode = 1 Else mGcsMode = 2
    mpg = MetersPerGcsUnit(g.Units)
    If mpg > 0 And mMetersPerUnit > 0 Then
        mLenScale = mMetersPerUnit / mpg
        mMetersPerUnit = mpg
    Else
        det = Abs(mAff(0) * mAff(4) - mAff(1) * mAff(3))
        If det > 0 Then mLenScale = Sqr(det)
        If mMetersPerUnit > 0 Then mMetersPerUnit = mMetersPerUnit / mLenScale
    End If
    LogMsg "  Coordinates converted to the DGN coordinate system (" & g.Name & ")"
    Exit Sub
fail:
    mGcsMode = 0
    mLenScale = 1
    LogMsg "  ! could not convert to the DGN coordinate system: " & Err.Description
End Sub

'==============================================================================
'  Coordinate system (.prj)
'==============================================================================
' Returns a dictionary: name, epsg, wkt, units, error
Public Function GcsInfo() As Object
    Dim d As Object, g As Object, code As Long
    Set d = JD("name", "", "epsg", 0, "wkt", "", "units", "", "error", "")
    On Error Resume Next
    Set g = ActiveModelReference.GetGCS(True)
    If g Is Nothing Then Set g = ActiveModelReference.GetGCS(False)
    If g Is Nothing Then
        Set GcsInfo = d
        Exit Function
    End If
    d("name") = g.Name
    If Len(d("name")) = 0 Then d("name") = "(unnamed)"
    d("units") = g.Units
    If Err.Number <> 0 Then d("error") = Err.Description
    On Error GoTo 0
    code = EpsgFromCsName(d("name"))
    d("epsg") = code
    If code > 0 Then d("wkt") = WktForEpsg(code)
    Set GcsInfo = d
End Function

Public Function GcsDescription() As String
    Dim g As Object, s As String
    Set g = GcsInfo()
    s = "DGN coordinate system: "
    If Len(g("name")) = 0 Then
        s = s & "none assigned"
    Else
        s = s & g("name")
    End If
    If g("epsg") > 0 Then s = s & "  (EPSG " & g("epsg") & ")"
    If Len(g("error")) > 0 And Len(g("wkt")) = 0 Then
        s = s & vbLf & ChrW$(&H26A0) & " " & g("error")
    ElseIf Len(g("name")) > 0 And Len(g("wkt")) = 0 Then
        s = s & "  (WKT unavailable)"
    End If
    GcsDescription = s
End Function

'==============================================================================
'  MicroStation reader
'==============================================================================
Private Function SelectedElements() As Variant
    Dim ee As ElementEnumerator, arr() As Element
    Set ee = ActiveModelReference.GetSelectedElements
    arr = ee.BuildArrayFromContents
    SelectedElements = arr
End Function

Public Function SelectionCount() As Long
    Dim ee As ElementEnumerator, n As Long
    On Error GoTo done
    Set ee = ActiveModelReference.GetSelectedElements
    Do While ee.MoveNext
        n = n + 1
    Loop
done:
    SelectionCount = n
End Function

' Rows of (type name, level, count) sorted by type then level.
Public Function SelectionSummary() As Collection
    Dim ee As ElementEnumerator, el As Element, counts As Object, k As String, keys() As String, i As Long
    Dim out As New Collection, parts() As String
    Set counts = NewDict()
    On Error GoTo done
    Set ee = ActiveModelReference.GetSelectedElements
    Do While ee.MoveNext
        Set el = ee.Current
        k = TypeName2(el.Type) & vbTab & LevelName(el)
        counts(k) = counts(k) + 1
    Loop
    If counts.Count = 0 Then GoTo done
    ReDim keys(0 To counts.Count - 1)
    i = 0
    Dim kk As Variant
    For Each kk In counts.Keys
        keys(i) = kk: i = i + 1
    Next
    SortStrings keys
    For i = 0 To UBound(keys)
        parts = Split(keys(i), vbTab)
        out.Add Array(parts(0), parts(1), counts(keys(i)))
    Next
done:
    Set SelectionSummary = out
End Function

Public Function TypeName2(ByVal t As Long) As String
    Select Case t
    Case 2: TypeName2 = "Cell"
    Case 3: TypeName2 = "Line"
    Case 4: TypeName2 = "Line String"
    Case 6: TypeName2 = "Shape"
    Case 7: TypeName2 = "Text Node"
    Case 11: TypeName2 = "Curve"
    Case 12: TypeName2 = "Complex Chain"
    Case 14: TypeName2 = "Complex Shape"
    Case 15: TypeName2 = "Ellipse"
    Case 16: TypeName2 = "Arc"
    Case 17: TypeName2 = "Text"
    Case 18: TypeName2 = "Surface"
    Case 19: TypeName2 = "Solid"
    Case 22: TypeName2 = "Point String"
    Case 23: TypeName2 = "Cone"
    Case 24: TypeName2 = "B-spline Surface"
    Case 27: TypeName2 = "B-spline Curve"
    Case 33: TypeName2 = "Dimension"
    Case 35: TypeName2 = "Shared Cell"
    Case 36: TypeName2 = "Multi-line"
    Case 37: TypeName2 = "Tag"
    Case 105: TypeName2 = "Mesh"
    Case 106: TypeName2 = "Extended"
    Case Else: TypeName2 = "Type " & t
    End Select
End Function

Private Function LevelName(el As Element) As String
    Dim lv As Level
    On Error Resume Next
    Set lv = el.Level
    If lv Is Nothing Then
        LevelName = "Level 0"
    Else
        LevelName = lv.Name
    End If
End Function

Private Sub ColorToRgb(el As Element, ByVal color As Long, r As Long, g As Long, b As Long)
    Dim v As Long, key As String
    key = CStr(color)
    If mColorCache Is Nothing Then Set mColorCache = NewDict()
    If mColorCache.Exists(key) Then
        v = mColorCache(key)
    Else
        v = -1
        On Error Resume Next
        v = el.ModelReference.InternalColorToRGBColor(color)
        If Err.Number <> 0 Then
            Err.Clear
            v = ActiveModelReference.InternalColorToRGBColor(color)
        End If
        If Err.Number <> 0 Then
            Err.Clear
            v = ActiveDesignFile.ExtractColorTable.GetColorAtIndex(color And &HFF&)
        End If
        If Err.Number <> 0 Then v = RGB(128, 128, 128)
        On Error GoTo 0
        mColorCache(key) = v
    End If
    r = v And &HFF&
    g = (v \ &H100&) And &HFF&
    b = (v \ &H10000) And &HFF&
End Sub

Private Function Attributes(el As Element, parent As Object) As Object
    Dim a As Object, lv As Level, color As Long, weight As Long, styleNum As Long, styleName As String
    Dim byCell As Boolean, r As Long, g As Long, b As Long, ls As LineStyle
    Set a = NewDict()
    On Error Resume Next
    Set lv = el.Level
    color = el.Color
    weight = el.LineWeight
    Set ls = el.LineStyle
    styleNum = 0
    If Not ls Is Nothing Then styleNum = ls.Number: styleName = ls.Name
    byCell = (color = ByCellColor)
    If Not lv Is Nothing Then
        If color = ByLevelColor Then color = lv.ElementColor
        If weight = ByLevelLineWeight Then weight = lv.ElementLineWeight
        If styleNum = STYLE_BYLEVEL Then
            Set ls = lv.ElementLineStyle
            If Not ls Is Nothing Then styleNum = ls.Number: styleName = ls.Name
        End If
    End If
    Err.Clear
    On Error GoTo 0
    ColorToRgb el, color, r, g, b
    If byCell And Not parent Is Nothing Then
        r = parent("_R"): g = parent("_G"): b = parent("_B")
    End If

    a("ELEM_ID") = IdString(el)
    If parent Is Nothing Then a("PARENT_ID") = 0 Else a("PARENT_ID") = parent("ELEM_ID")
    a("ELEM_TYPE") = el.Type
    a("TYPE_NAME") = TypeName2(el.Type)
    a("LEVEL") = LevelName(el)
    a("COLOR") = color
    a("RGB_HEX") = RgbHex(r, g, b)
    If weight = ByLevelLineWeight Then a("WEIGHT") = 0 Else a("WEIGHT") = weight
    If styleNum = STYLE_BYCELL And Not parent Is Nothing Then
        a("STYLE") = parent("STYLE")
        a("STYLE_NAME") = parent("STYLE_NAME")
    Else
        a("STYLE") = styleNum
        If styleNum >= 0 And styleNum <= 7 Then
            a("STYLE_NAME") = CStr(styleNum)
        ElseIf styleNum = STYLE_BYLEVEL Or styleNum = STYLE_BYCELL Then
            a("STYLE_NAME") = "0"
        Else
            a("STYLE_NAME") = styleName
        End If
    End If
    If parent Is Nothing Then a("CELL_NAME") = "" Else a("CELL_NAME") = parent("CELL_NAME")
    a("TEXT") = ""
    On Error Resume Next
    a("MODEL") = ""
    a("MODEL") = el.ModelReference.Name
    On Error GoTo 0
    a("_R") = r: a("_G") = g: a("_B") = b
    Set Attributes = a
End Function

Private Function IdString(el As Element) As String
    On Error GoTo fallback
    IdString = CStr(el.ID64)
    Exit Function
fallback:
    IdString = DLongToString(el.ID)
End Function

Private Function CopyDict(src As Object) As Object
    Dim d As Object, k As Variant
    Set d = NewDict()
    For Each k In src.Keys
        d(k) = src(k)
    Next
    Set CopyDict = d
End Function

Private Function NewFeature(ByVal kind As String, attrs As Object) As clsFeature
    Dim f As New clsFeature
    f.Kind = kind
    Set f.Attrs = CopyDict(attrs)
    f.R = attrs("_R"): f.G = attrs("_G"): f.B = attrs("_B")
    Set NewFeature = f
End Function

Private Function ElementOrigin(el As Element, ok As Boolean) As Variant
    Dim p As Point3d, rg As Range3d, x As Double, y As Double, z As Double
    ok = True
    On Error GoTo useRange
    Select Case el.Type
    Case 2: p = el.AsCellElement.Origin
    Case 35: p = el.AsSharedCellElement.Origin
    Case 17: p = el.AsTextElement.Origin
    Case 7: p = el.AsTextNodeElement.Origin
    Case 15, 16: p = el.AsArcElement.CenterPoint
    Case Else: GoTo useRange
    End Select
    GoTo haveIt
useRange:
    On Error GoTo none
    rg = el.Range
    p.X = (rg.Low.X + rg.High.X) / 2: p.Y = (rg.Low.Y + rg.High.Y) / 2: p.Z = (rg.Low.Z + rg.High.Z) / 2
haveIt:
    ToXYZ p.X, p.Y, p.Z, x, y, z
    ElementOrigin = OnePoint(x, y, z)
    Exit Function
none:
    ok = False
End Function

Private Function RangeCenter(el As Element, ok As Boolean) As Variant
    Dim rg As Range3d, x As Double, y As Double, z As Double
    ok = False
    On Error GoTo none
    rg = el.Range
    ToXYZ (rg.Low.X + rg.High.X) / 2, (rg.Low.Y + rg.High.Y) / 2, (rg.Low.Z + rg.High.Z) / 2, x, y, z
    RangeCenter = OnePoint(x, y, z)
    ok = True
none:
End Function

Private Function IsLinearType(ByVal t As Long) As Boolean
    Select Case t
    Case 3, 4, 6, 11, 12, 14, 15, 16, 22, 27: IsLinearType = True
    End Select
End Function

Private Sub AddGeom(el As Element, attrs As Object, out As Collection)
    Dim t As Long, v As Variant, pts As Variant, ring As Variant, closed As Boolean, n As Long, f As clsFeature
    t = el.Type
    On Error GoTo bad
    v = el.ConstructVertexList(optTolerance)
    On Error GoTo 0
    pts = PointsFromArray(v)
    n = PointCount(pts)
    If n = 0 Then Exit Sub
    closed = (t = 6 Or t = 14 Or t = 15)
    If t = 27 Then
        On Error Resume Next
        closed = el.IsClosedElement
        On Error GoTo 0
    End If
    If closed And optClosedAsPolygons Then
        ring = OrientRing(pts, True)
        If Not IsEmpty(ring) Then
            Set f = NewFeature(KIND_POLYGON, attrs)
            f.Parts.Add ring
            out.Add f
            Exit Sub
        End If
    End If
    If n >= 2 Then
        Set f = NewFeature(KIND_LINE, attrs)
        f.Parts.Add pts
        out.Add f
    Else                                 ' zero-length lines are MicroStation "points"
        Set f = NewFeature(KIND_POINT, attrs)
        f.Parts.Add pts
        out.Add f
    End If
    Exit Sub
bad:
End Sub

Private Sub TextInfo(te As Object, a As Object)
    Dim m As Matrix3d, j As Long
    On Error Resume Next
    a("ANGLE") = 0#
    m = te.Rotation
    If Err.Number = 0 Then a("ANGLE") = Round(Atan2(m.RowY.X, m.RowX.X) * 180# / 3.14159265358979, 4)
    Err.Clear
    a("TXT_HT") = Round(Abs(te.TextStyle.Height) * mLenScale, 6)
    If Err.Number <> 0 Then a("TXT_HT") = 0#
    Err.Clear
    j = te.TextStyle.Justification
    If Err.Number <> 0 Then j = 0
    Select Case j
    Case 6, 7, 8: a("JUST") = "Center"
    Case 12, 13, 14: a("JUST") = "Right"
    Case Else: a("JUST") = "Left"
    End Select
End Sub

Private Sub AddText(el As Element, attrs As Object, out As Collection)
    Dim te As Object, s As String, i As Long, n As Long, a As Object, f As clsFeature, ok As Boolean, pos As Variant
    On Error GoTo fallback
    If el.Type = 17 Then
        Set te = el.AsTextElement
        s = CleanText(te.Text)
    Else
        Set te = el.AsTextNodeElement
        n = te.TextLinesCount
        For i = 1 To n
            Dim ln As String
            ln = CleanText(te.TextLine(i).Text)
            If Len(ln) Then
                If Len(s) Then s = s & LINE_SEP
                s = s & ln
            End If
        Next
        If n > 0 Then Set te = te.TextLine(1)
    End If
    If Len(s) = 0 Then GoTo fallback
    Set a = CopyDict(attrs)
    a("TEXT") = s
    TextInfo te, a
    If el.Type = 7 Then                  ' node rotation/justification
        Dim nm As Matrix3d
        On Error Resume Next
        nm = el.AsTextNodeElement.Rotation
        If Err.Number = 0 Then a("ANGLE") = Round(Atan2(nm.RowY.X, nm.RowX.X) * 180# / 3.14159265358979, 4)
        Err.Clear
        On Error GoTo fallback
    End If
    pos = RangeCenter(el, ok)
    If Not ok Then pos = ElementOrigin(el, ok)
    If Not ok Then GoTo fallback
    Set f = NewFeature(KIND_TEXT, a)
    f.Parts.Add pos
    out.Add f
    Exit Sub
fallback:
    On Error GoTo 0
    pos = ElementOrigin(el, ok)
    If ok Then
        Set f = NewFeature(KIND_TEXT, attrs)
        f.Parts.Add pos
        out.Add f
    End If
End Sub

Private Sub ProcessElement(el As Element, out As Collection, parent As Object, ByVal depth As Long)
    Dim t As Long, attrs As Object, before As Long, ee As ElementEnumerator, ok As Boolean, pos As Variant, f As clsFeature
    t = el.Type
    Set attrs = Attributes(el, parent)

    If t = 17 Or t = 7 Then
        If optIncludeText Then AddText el, attrs, out
        Exit Sub
    End If

    If t = 2 Or t = 35 Then
        On Error Resume Next
        If t = 2 Then attrs("CELL_NAME") = el.AsCellElement.Name Else attrs("CELL_NAME") = el.AsSharedCellElement.Name
        On Error GoTo 0
    Else
        If IsLinearType(t) Then
            before = out.Count
            AddGeom el, attrs, out
            If out.Count > before Then Exit Sub
        End If
    End If

    If (t = 2 Or t = 35) And optExplodeCells And depth < 32 Then
        before = out.Count
        On Error Resume Next
        If t = 2 Then
            Set ee = el.AsCellElement.GetSubElements
        Else
            Set ee = el.AsSharedCellElement.GetAsNormalCell(True).GetSubElements
        End If
        On Error GoTo 0
        If Not ee Is Nothing Then
            Do While ee.MoveNext
                ProcessElement ee.Current, out, attrs, depth + 1
            Loop
        End If
        If out.Count > before Then Exit Sub
    End If

    If optUnsupportedAsPoints Or t = 2 Or t = 35 Then
        pos = ElementOrigin(el, ok)
        If ok Then
            Set f = NewFeature(KIND_POINT, attrs)
            f.Parts.Add pos
            out.Add f
        End If
    End If
End Sub

Public Function ReadSelection() As Collection
    Dim elems As Variant, out As New Collection, i As Long, n As Long, curEl As Element
    Set mColorCache = Nothing
    Set mGcs = Nothing
    mFailed = 0
    elems = SelectedElements()
    n = 0
    On Error Resume Next
    n = UBound(elems) - LBound(elems) + 1
    On Error GoTo 0
    SetupCoordinates elems
    For i = 0 To n - 1
        On Error GoTo skip
        Set curEl = elems(LBound(elems) + i)
        ProcessElement curEl, out, Nothing, 0
        GoTo nxt
skip:
        mFailed = mFailed + 1
        LogMsg "  ! element skipped: " & Err.Description
        Resume nxt
nxt:
        On Error GoTo 0
        If ((i + 1) Mod 25 = 0) Or i = n - 1 Then ReportProgress i + 1, n, "Reading"
    Next
    If mFailed Then LogMsg "  " & mFailed & " element(s) could not be converted"
    Set ReadSelection = out
End Function

Public Property Get MetersPerUnit() As Double
    MetersPerUnit = mMetersPerUnit
End Property

'==============================================================================
'  Shapefile / dBase writer
'==============================================================================
Private Function FieldDefs() As Variant
    FieldDefs = Array( _
        Array("ELEM_ID", "N", 20, 0), Array("PARENT_ID", "N", 20, 0), Array("ELEM_TYPE", "N", 4, 0), _
        Array("TYPE_NAME", "C", 40, 0), Array("LEVEL", "C", 100, 0), Array("COLOR", "N", 11, 0), _
        Array("RGB_HEX", "C", 7, 0), Array("WEIGHT", "N", 4, 0), Array("STYLE", "N", 11, 0), _
        Array("STYLE_NAME", "C", 64, 0), Array("CELL_NAME", "C", 64, 0), Array("TEXT", "C", 254, 0), _
        Array("ANGLE", "N", 12, 4), Array("TXT_HT", "N", 18, 6), Array("JUST", "C", 6, 0), _
        Array("MODEL", "C", 100, 0))
End Function

Private Sub PutL(ByVal fh As Integer, ByVal v As Long)
    Put #fh, , v
End Sub

Private Sub PutD(ByVal fh As Integer, ByVal v As Double)
    Put #fh, , v
End Sub

Private Sub PutBE(ByVal fh As Integer, ByVal v As Long)
    Dim b(0 To 3) As Byte
    b(0) = (v \ &H1000000) And &HFF
    b(1) = (v \ &H10000) And &HFF
    b(2) = (v \ &H100) And &HFF
    b(3) = v And &HFF
    Put #fh, , b
End Sub

Private Sub PutByte(ByVal fh As Integer, ByVal v As Long)
    Dim b As Byte
    b = v
    Put #fh, , b
End Sub

Private Sub PutZeros(ByVal fh As Integer, ByVal n As Long)
    Dim b() As Byte
    If n <= 0 Then Exit Sub
    ReDim b(0 To n - 1)
    Put #fh, , b
End Sub

Private Sub PutText(ByVal fh As Integer, ByVal s As String)
    Dim b() As Byte
    If Len(s) = 0 Then Exit Sub
    b = Utf8Bytes(s)
    Put #fh, , b
End Sub

Private Sub ShpHeader(ByVal fh As Integer, ByVal stype As Long, ByVal lenBytes As Long, bbox() As Double)
    Dim i As Long
    PutBE fh, 9994
    For i = 1 To 5
        PutBE fh, 0
    Next
    PutBE fh, lenBytes \ 2
    PutL fh, 1000
    PutL fh, stype
    For i = 0 To 5
        PutD fh, bbox(i)
    Next
    PutD fh, 0
    PutD fh, 0
End Sub

Private Function ContentLen(f As clsFeature, ByVal isPoint As Boolean, ByVal withZ As Boolean) As Long
    Dim np As Long, part As Variant
    If isPoint Then
        If withZ Then ContentLen = 36 Else ContentLen = 20
        Exit Function
    End If
    For Each part In f.Parts
        np = np + PointCount(part)
    Next
    ContentLen = 44 + 4 * f.Parts.Count + 16 * np
    If withZ Then ContentLen = ContentLen + 32 + 16 * np
End Function

Private Sub FeatureBox(f As clsFeature, b() As Double)
    Dim part As Variant, i As Long, first As Boolean
    first = True
    For Each part In f.Parts
        For i = 0 To PointCount(part) - 1
            If first Then
                b(0) = part(i, 0): b(1) = part(i, 1): b(2) = part(i, 0): b(3) = part(i, 1): b(4) = part(i, 2): b(5) = part(i, 2)
                first = False
            Else
                If part(i, 0) < b(0) Then b(0) = part(i, 0)
                If part(i, 1) < b(1) Then b(1) = part(i, 1)
                If part(i, 0) > b(2) Then b(2) = part(i, 0)
                If part(i, 1) > b(3) Then b(3) = part(i, 1)
                If part(i, 2) < b(4) Then b(4) = part(i, 2)
                If part(i, 2) > b(5) Then b(5) = part(i, 2)
            End If
        Next
    Next
End Sub

Private Sub WriteRecord(ByVal fh As Integer, f As clsFeature, ByVal stype As Long, ByVal isPoint As Boolean, ByVal withZ As Boolean)
    Dim part As Variant, i As Long, np As Long, idx As Long, b(0 To 5) As Double
    If isPoint Then
        part = f.Parts(1)
        PutL fh, stype
        PutD fh, part(0, 0)
        PutD fh, part(0, 1)
        If withZ Then
            PutD fh, part(0, 2)
            PutD fh, 0
        End If
        Exit Sub
    End If
    FeatureBox f, b
    For Each part In f.Parts
        np = np + PointCount(part)
    Next
    PutL fh, stype
    PutD fh, b(0): PutD fh, b(1): PutD fh, b(2): PutD fh, b(3)
    PutL fh, f.Parts.Count
    PutL fh, np
    For Each part In f.Parts
        PutL fh, idx
        idx = idx + PointCount(part)
    Next
    For Each part In f.Parts
        For i = 0 To PointCount(part) - 1
            PutD fh, part(i, 0)
            PutD fh, part(i, 1)
        Next
    Next
    If withZ Then
        PutD fh, b(4): PutD fh, b(5)
        For Each part In f.Parts
            For i = 0 To PointCount(part) - 1
                PutD fh, part(i, 2)
            Next
        Next
        PutD fh, 0: PutD fh, 0
        For i = 1 To np
            PutD fh, 0
        Next
    End If
End Sub

Private Function WriteShapefile(ByVal basePath As String, ByVal kind As String, feats As Collection, ByVal withZ As Boolean, ByVal prjWkt As String) As Long
    Dim isPoint As Boolean, stype As Long, f As clsFeature, bbox(0 To 5) As Double, b(0 To 5) As Double
    Dim first As Boolean, shpLen As Long, shxLen As Long, fs As Integer, fx As Integer, offset As Long, i As Long, cl As Long
    isPoint = (kind = KIND_POINT Or kind = KIND_TEXT)
    If isPoint Then
        stype = 1
    ElseIf kind = KIND_LINE Then
        stype = 3
    Else
        stype = 5
    End If
    If withZ Then stype = stype + 10
    first = True
    shpLen = 100
    For Each f In feats
        FeatureBox f, b
        If first Then
            For i = 0 To 5
                bbox(i) = b(i)
            Next
            first = False
        Else
            If b(0) < bbox(0) Then bbox(0) = b(0)
            If b(1) < bbox(1) Then bbox(1) = b(1)
            If b(2) > bbox(2) Then bbox(2) = b(2)
            If b(3) > bbox(3) Then bbox(3) = b(3)
            If b(4) < bbox(4) Then bbox(4) = b(4)
            If b(5) > bbox(5) Then bbox(5) = b(5)
        End If
        shpLen = shpLen + 8 + ContentLen(f, isPoint, withZ)
    Next
    shxLen = 100 + 8 * feats.Count

    If Len(Dir$(basePath & ".shp")) Then Kill basePath & ".shp"
    If Len(Dir$(basePath & ".shx")) Then Kill basePath & ".shx"
    fs = FreeFile
    Open basePath & ".shp" For Binary Access Write As #fs
    fx = FreeFile
    Open basePath & ".shx" For Binary Access Write As #fx
    ShpHeader fs, stype, shpLen, bbox
    ShpHeader fx, stype, shxLen, bbox
    offset = 100
    i = 0
    For Each f In feats
        i = i + 1
        cl = ContentLen(f, isPoint, withZ)
        PutBE fs, i
        PutBE fs, cl \ 2
        WriteRecord fs, f, stype, isPoint, withZ
        PutBE fx, offset \ 2
        PutBE fx, cl \ 2
        offset = offset + 8 + cl
    Next
    Close #fx
    Close #fs

    WriteDbf basePath & ".dbf", feats
    Dim fc As Integer
    If Len(Dir$(basePath & ".cpg")) Then Kill basePath & ".cpg"
    fc = FreeFile
    Open basePath & ".cpg" For Binary Access Write As #fc
    PutText fc, "UTF-8"
    Close #fc
    If Len(Trim$(prjWkt)) Then
        WriteUtf8File basePath & ".prj", Trim$(prjWkt)
    ElseIf Len(Dir$(basePath & ".prj")) Then
        Kill basePath & ".prj"
    End If
    WriteShapefile = feats.Count
End Function

Private Function DbfValue(ByVal v As Variant, ByVal ftype As String, ByVal size As Long, ByVal dec As Long) As String
    Dim s As String, d As Double, i As Long, ok As Boolean
    If ftype = "N" Then
        s = ""
        If Not IsEmpty(v) And Not IsNull(v) Then
            ok = False
            If VarType(v) = vbString Then
                ok = Len(v) > 0
                For i = 1 To Len(v)
                    If InStr("0123456789", Mid$(v, i, 1)) = 0 And Not (i = 1 And Mid$(v, i, 1) = "-") Then ok = False
                Next
                If ok And dec = 0 Then
                    s = v                     ' 64-bit element IDs stay exact
                    ok = False
                ElseIf IsNumeric(v) Then
                    d = Val(v): ok = True
                Else
                    ok = False
                End If
            ElseIf IsNumeric(v) Then
                d = CDbl(v): ok = True
            End If
            If ok Then
                If dec = 0 Then s = Format$(Fix(d), "0") Else s = FixedStr(d, dec)
            End If
        End If
        If Len(s) > size Then s = Left$(s, size)
        DbfValue = Space$(size - Len(s)) & s
    Else
        If IsNull(v) Or IsEmpty(v) Then s = "" Else s = CStr(v)
        DbfValue = s
    End If
End Function

' Text field bytes: control characters -> space, UTF-8, truncated on a character boundary, space padded.
Private Function DbfTextBytes(ByVal s As String, ByVal size As Long) As Byte()
    Dim i As Long, out As String, inCtl As Boolean, b() As Byte, n As Long, r() As Byte
    For i = 1 To Len(s)
        If AscW(Mid$(s, i, 1)) >= 0 And AscW(Mid$(s, i, 1)) < 32 Then
            If Not inCtl Then out = out & " "
            inCtl = True
        Else
            out = out & Mid$(s, i, 1)
            inCtl = False
        End If
    Next
    ReDim r(0 To size - 1)
    For i = 0 To size - 1
        r(i) = 32
    Next
    If Len(out) > 0 Then
        b = Utf8Bytes(out)
        n = UBound(b) + 1
        If n > size Then
            n = size
            Do While n > 0
                If (b(n) And &HC0) <> &H80 Then Exit Do   ' b(n) is the first byte that was cut
                n = n - 1
            Loop
        End If
        For i = 0 To n - 1
            r(i) = b(i)
        Next
    End If
    DbfTextBytes = r
End Function

Private Sub WriteDbf(ByVal path As String, feats As Collection)
    Dim defs As Variant, fd As Variant, fh As Integer, recLen As Long, i As Long, f As clsFeature, s As String
    Dim nb() As Byte, tb() As Byte, v As Variant
    defs = FieldDefs()
    recLen = 1
    For Each fd In defs
        recLen = recLen + fd(2)
    Next
    If Len(Dir$(path)) Then Kill path
    fh = FreeFile
    Open path For Binary Access Write As #fh
    PutByte fh, 3
    PutByte fh, Year(Date) - 1900
    PutByte fh, Month(Date)
    PutByte fh, Day(Date)
    PutL fh, feats.Count
    Dim hl As Integer, rl As Integer
    hl = 32 + 32 * (UBound(defs) + 1) + 1
    rl = recLen
    Put #fh, , hl
    Put #fh, , rl
    PutZeros fh, 20
    For Each fd In defs
        nb = StrConv(Left$(fd(0) & String$(11, vbNullChar), 11), vbFromUnicode)
        Put #fh, , nb
        PutByte fh, Asc(fd(1))
        PutZeros fh, 4
        PutByte fh, fd(2)
        PutByte fh, fd(3)
        PutZeros fh, 14
    Next
    PutByte fh, 13
    For Each f In feats
        PutByte fh, 32
        For Each fd In defs
            If f.Attrs.Exists(fd(0)) Then v = f.Attrs(fd(0)) Else v = Empty
            If fd(1) = "N" Then
                s = DbfValue(v, "N", fd(2), fd(3))
                nb = StrConv(s, vbFromUnicode)
                Put #fh, , nb
            Else
                If IsEmpty(v) Or IsNull(v) Then s = "" Else s = CStr(v)
                tb = DbfTextBytes(s, fd(2))
                Put #fh, , tb
            End If
        Next
    Next
    PutByte fh, &H1A
    Close #fh
End Sub

'==============================================================================
'  JSON writer (Python json.dump(indent=2) layout)
'==============================================================================
Private Sub SbReset()
    sbBuf = Space$(65536)
    sbLen = 0
End Sub

Private Sub SbAdd(ByVal s As String)
    Dim n As Long
    n = Len(s)
    If n = 0 Then Exit Sub
    If sbLen + n > Len(sbBuf) Then sbBuf = sbBuf & Space$(Len(sbBuf) + n)
    Mid$(sbBuf, sbLen + 1, n) = s
    sbLen = sbLen + n
End Sub

Private Function SbText() As String
    SbText = Left$(sbBuf, sbLen)
End Function

Private Function JQuote(ByVal s As String) As String
    Dim i As Long, c As Long, ch As String, out As String
    out = """"
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch) And &HFFFF&
        Select Case c
        Case 34: out = out & "\"""
        Case 92: out = out & "\\"
        Case 10: out = out & "\n"
        Case 13: out = out & "\r"
        Case 9: out = out & "\t"
        Case 8: out = out & "\b"
        Case 12: out = out & "\f"
        Case Is < 32: out = out & "\u" & LCase$(Right$("000" & Hex$(c), 4))
        Case Else: out = out & ch
        End Select
    Next
    JQuote = out & """"
End Function

Private Sub JWrite(v As Variant, ByVal ind As Long)
    Dim k As Variant, first As Boolean, item As Variant
    If IsObject(v) Then
        If v Is Nothing Then
            SbAdd "null"
        ElseIf TypeName(v) = "Collection" Then
            If v.Count = 0 Then
                SbAdd "[]"
            Else
                SbAdd "[" & vbLf
                first = True
                For Each item In v
                    If Not first Then SbAdd "," & vbLf
                    first = False
                    SbAdd Space$(ind + 2)
                    JWrite item, ind + 2
                Next
                SbAdd vbLf & Space$(ind) & "]"
            End If
        Else
            If v.Count = 0 Then
                SbAdd "{}"
            Else
                SbAdd "{" & vbLf
                first = True
                For Each k In v.Keys
                    If Not first Then SbAdd "," & vbLf
                    first = False
                    SbAdd Space$(ind + 2) & JQuote(CStr(k)) & ": "
                    If IsObject(v(k)) Then
                        JWrite v(k), ind + 2
                    Else
                        JWriteScalar v(k)
                    End If
                Next
                SbAdd vbLf & Space$(ind) & "}"
            End If
        End If
    Else
        JWriteScalar v
    End If
End Sub

Private Sub JWriteScalar(ByVal v As Variant)
    Select Case VarType(v)
    Case vbBoolean
        If v Then SbAdd "true" Else SbAdd "false"
    Case vbString
        SbAdd JQuote(v)
    Case vbEmpty, vbNull
        SbAdd "null"
    Case Else
        SbAdd NumStr(CDbl(v))
    End Select
End Sub

'==============================================================================
'  CIM (lyrx) builders
'==============================================================================
Private Function DashFor(ByVal styleNum As Long) As Variant
    Select Case styleNum
    Case 1: DashFor = Array(1.5, 3)
    Case 2: DashFor = Array(6, 4)
    Case 3: DashFor = Array(12, 4)
    Case 4: DashFor = Array(12, 4, 1.5, 4)
    Case 5: DashFor = Array(3, 3)
    Case 6: DashFor = Array(12, 4, 1.5, 4, 1.5, 4)
    Case 7: DashFor = Array(18, 4, 6, 4)
    Case 0, STYLE_BYLEVEL, STYLE_BYCELL: DashFor = Empty
    Case Else: DashFor = Array(8, 4)       ' custom line style (definition not readable from VBA)
    End Select
End Function

Private Function ColorJ(ByVal r As Long, ByVal g As Long, ByVal b As Long, Optional ByVal alpha As Long = 100) As Object
    If mSwapWhite And r >= 235 And g >= 235 And b >= 235 Then
        r = 0: g = 0: b = 0
    End If
    Set ColorJ = JD("type", "CIMRGBColor", "values", JA(CLng(r), CLng(g), CLng(b), CLng(alpha)))
End Function

Private Function StrokeJ(ByVal r As Long, ByVal g As Long, ByVal b As Long, ByVal width As Double, dash As Variant, Optional ByVal alpha As Long = 100) As Object
    Dim s As Object, cap As String, d As Collection, i As Long
    If IsEmpty(dash) Then cap = "Round" Else cap = "Butt"
    Set s = JD("type", "CIMSolidStroke", "enable", True, "capStyle", cap, "joinStyle", "Round", _
               "lineStyle3D", "Strip", "miterLimit", 10, "width", Round(width, 2), "color", ColorJ(r, g, b, alpha))
    If Not IsEmpty(dash) Then
        Set d = New Collection
        For i = LBound(dash) To UBound(dash)
            d.Add Round(CDbl(dash(i)), 3)
        Next
        s.Add "effects", JA(JD("type", "CIMGeometricEffectDashes", "dashTemplate", d, _
                                "lineDashEnding", "NoConstraint", "controlPointEnding", "NoConstraint"))
    End If
    Set StrokeJ = s
End Function

Private Function FillJ(ByVal r As Long, ByVal g As Long, ByVal b As Long, Optional ByVal alpha As Long = 100) As Object
    Set FillJ = JD("type", "CIMSolidFill", "enable", True, "color", ColorJ(r, g, b, alpha))
End Function

Private Function WeightToPoints(ByVal w As Variant) As Double
    Dim n As Long
    On Error Resume Next
    n = CLng(w)
    On Error GoTo 0
    If n < 0 Then n = 0
    If n > 31 Then n = 31
    WeightToPoints = 0.6 + 0.6 * n
End Function

Private Function MakeSymbol(ByVal kind As String, ByVal r As Long, ByVal g As Long, ByVal b As Long, ByVal weight As Variant, ByVal styleNum As Variant) As Object
    Dim sym As Object, layers As Collection, alpha As Long, size As Long, ring As New Collection, t As Long, sn As Long, op As Long
    On Error Resume Next
    sn = CLng(styleNum)
    On Error GoTo 0
    If kind = KIND_LINE Then
        Set sym = JD("type", "CIMLineSymbol", "symbolLayers", JA(StrokeJ(r, g, b, WeightToPoints(weight), DashFor(sn))))
    ElseIf kind = KIND_POLYGON Then
        op = optFillOpacity
        If op < 0 Then op = 0
        If op > 100 Then op = 100
        Set sym = JD("type", "CIMPolygonSymbol", "symbolLayers", JA(StrokeJ(r, g, b, WeightToPoints(weight), DashFor(sn)), FillJ(r, g, b, op)))
    Else
        If kind = KIND_POINT Or optShowAnchors Then alpha = 100 Else alpha = 0
        If kind = KIND_POINT Then size = 6 Else size = 3
        For t = 0 To 24
            ring.Add JA(Round(5 * Cos(t * 3.14159265358979 / 12), 4), Round(5 * Sin(t * 3.14159265358979 / 12), 4))
        Next
        Set sym = JD("type", "CIMPointSymbol", "haloSize", 1, "scaleX", 1, "angleAlignment", "Display", _
            "symbolLayers", JA(JD("type", "CIMVectorMarker", "enable", True, "anchorPointUnits", "Relative", _
                "dominantSizeAxis3D", "Y", "size", size, "billboardMode3D", "FaceNearPlane", _
                "frame", JD("xmin", -5, "ymin", -5, "xmax", 5, "ymax", 5), _
                "markerGraphics", JA(JD("type", "CIMMarkerGraphic", "geometry", JD("rings", JA(ring)), _
                    "symbol", JD("type", "CIMPolygonSymbol", "symbolLayers", JA(StrokeJ(40, 40, 40, 0.7, Empty, alpha), FillJ(r, g, b, alpha))))), _
                "scaleSymbolsProportionally", True, "respectFrame", True)))
    End If
    Set MakeSymbol = JD("type", "CIMSymbolReference", "symbol", sym)
End Function

Private Sub SortStrings(a() As String)
    Dim i As Long, j As Long, t As String
    For i = LBound(a) + 1 To UBound(a)
        t = a(i)
        j = i - 1
        Do While j >= LBound(a)
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next
End Sub

Private Function BuildRenderer(ByVal kind As String, feats As Collection) As Object
    Dim fields As Variant, classes As Object, f As clsFeature, key As String, i As Long, k As Variant
    Dim keys() As String, cim As New Collection, parts() As String, label As String, fv As Collection, a As Object, sn As String
    If optSymbology = "single" Then
        Set BuildRenderer = JD("type", "CIMSimpleRenderer", "patch", "Default", _
                               "symbol", MakeSymbol(kind, optSingleR, optSingleG, optSingleB, 1, 0))
        Exit Function
    End If
    If optSymbology = "level" Then fields = Array("LEVEL") Else fields = Array("LEVEL", "COLOR", "WEIGHT", "STYLE")
    Set classes = NewDict()
    For Each f In feats
        key = ""
        For i = 0 To UBound(fields)
            If i > 0 Then key = key & Chr$(1)
            If f.Attrs.Exists(fields(i)) Then key = key & CStr(f.Attrs(fields(i)))
        Next
        If Not classes.Exists(key) Then classes.Add key, f
    Next
    ReDim keys(0 To classes.Count - 1)
    i = 0
    For Each k In classes.Keys
        keys(i) = k: i = i + 1
    Next
    SortStrings keys
    For i = 0 To UBound(keys)
        Set f = classes(keys(i))
        Set a = f.Attrs
        parts = Split(keys(i), Chr$(1))
        If UBound(parts) = 0 Then
            label = parts(0)
        Else
            sn = ""
            If a.Exists("STYLE_NAME") Then sn = CStr(a("STYLE_NAME"))
            If Len(sn) = 0 Then sn = parts(3)
            label = parts(0) & " | color " & parts(1) & " | wt " & parts(2) & " | style " & sn
        End If
        Set fv = New Collection
        For Each k In parts
            fv.Add CStr(k)
        Next
        cim.Add JD("type", "CIMUniqueValueClass", "label", label, "patch", "Default", "visible", True, _
                   "symbol", MakeSymbol(kind, f.R, f.G, f.B, a("WEIGHT"), a("STYLE")), _
                   "values", JA(JD("type", "CIMUniqueValue", "fieldValues", fv)))
    Next
    Set BuildRenderer = JD("type", "CIMUniqueValueRenderer", "fields", JArr(fields), "fieldDelimiter", ",", _
        "defaultLabel", "<all other values>", "useDefaultSymbol", True, _
        "defaultSymbol", MakeSymbol(kind, 130, 130, 130, 0, 0), _
        "defaultSymbolPatch", "Default", "polygonSymbolColorTarget", "Fill", _
        "groups", JA(JD("type", "CIMUniqueValueGroup", "heading", Join(fields, ", "), "classes", cim)))
End Function

Private Function TextSymbolJ(ByVal r As Long, ByVal g As Long, ByVal b As Long, ByVal size As Double, ByVal halign As String) As Object
    Set TextSymbolJ = JD("type", "CIMSymbolReference", "symbol", JD( _
        "type", "CIMTextSymbol", "blockProgression", "TTB", "depth3D", 1, "extrapolateBaselines", True, _
        "fontEffects", "Normal", "fontEncoding", "Unicode", "fontFamilyName", "Arial", _
        "fontStyleName", "Regular", "fontType", "Unspecified", "haloSize", 1, "height", size, _
        "hinting", "Default", "horizontalAlignment", halign, "kerning", True, "letterWidth", 100, _
        "ligatures", True, "lineGapType", "ExtraLeading", "textCase", "Normal", "textDirection", "LTR", _
        "verticalAlignment", "Center", "verticalGlyphOrientation", "Right", "wordSpacing", 100, _
        "billboardMode3D", "FaceNearPlane", _
        "symbol", JD("type", "CIMPolygonSymbol", "symbolLayers", JA(FillJ(r, g, b, 100)))))
End Function

' Arcade label expression: restores line breaks and sizes text like MicroStation.
Public Function LabelExpression() As String
    Dim k As Double, s As String, rs As Double
    s = "var t = IIf(IsEmpty($feature.TEXT), '', $feature.TEXT);"
    k = optMetersPerUnit * PtPerMeter() * CAP_TO_EM
    If (optTextSizeMode = "view" Or optTextSizeMode = "refscale") And k > 0 Then
        s = s & vbLf & "t = Replace(Replace(t, '&', '&amp;'), '<', '&lt;');"
        s = s & vbLf & "t = Replace(t, '" & LINE_SEP & "', TextFormatting.NewLine);"
        s = s & vbLf & "var h = IIf(IsEmpty($feature.TXT_HT), 0, $feature.TXT_HT);"
        If optTextSizeMode = "view" Then
            s = s & vbLf & "var s = $view.scale;"
            s = s & vbLf & "if (h <= 0 || IsEmpty(s) || s <= 0) { return t; }"
            s = s & vbLf & "var pt = h * " & FixedStr(k, 6) & " / s;"
            s = s & vbLf & "if (pt < 0.5) { return ''; }"
        Else
            rs = optRefScale
            If rs < 1 Then rs = 1
            s = s & vbLf & "if (h <= 0) { return t; }"
            s = s & vbLf & "var pt = Max(h * " & FixedStr(k / rs, 6) & ", 0.5);"
        End If
        s = s & vbLf & "return ""<FNT size='"" + Text(Min(pt, 1000), '0.##') + ""'>"" + t + '</FNT>';"
    Else
        s = s & vbLf & "return Replace(t, '" & LINE_SEP & "', TextFormatting.NewLine);"
    End If
    LabelExpression = s
End Function

Private Function BuildLabelClasses(feats As Collection) As Collection
    Dim keys As Object, f As clsFeature, hx As String, just As String, key As Variant, out As New Collection
    Dim expr As String, lc As Object, parts() As String, rgbv As Variant, clauses As String, nm As String
    Set keys = NewDict()
    For Each f In feats
        hx = ""
        If f.Attrs.Exists("RGB_HEX") Then hx = CStr(f.Attrs("RGB_HEX"))
        If Len(hx) = 0 Then hx = RgbHex(f.R, f.G, f.B)
        just = ""
        If f.Attrs.Exists("JUST") Then just = CStr(f.Attrs("JUST"))
        If Len(just) = 0 Then just = "Left"
        If Not keys.Exists(hx & vbTab & just) Then keys.Add hx & vbTab & just, Array(f.R, f.G, f.B)
    Next
    If optSymbology = "single" Or keys.Count > 60 Then
        Set keys = NewDict()
        If optSymbology = "single" Then
            keys.Add vbTab, Array(optSingleR, optSingleG, optSingleB)
        Else
            keys.Add vbTab, Array(0, 0, 0)
        End If
    End If
    expr = LabelExpression()
    For Each key In keys.Keys
        parts = Split(key, vbTab)
        hx = parts(0): just = parts(1)
        rgbv = keys(key)
        If Len(hx) Then nm = hx Else nm = "default"
        nm = Trim$("Text " & nm & " " & just)
        Dim ha As String
        If Len(just) Then ha = just Else ha = "Left"
        Set lc = JD("type", "CIMLabelClass", "name", nm, _
            "expressionTitle", "Custom", "expression", expr, "expressionEngine", "Arcade", _
            "featuresToLabel", "AllVisibleFeatures", "priority", -1, "useCodedValue", True, _
            "visibility", True, "iD", -1, "textSymbol", TextSymbolJ(rgbv(0), rgbv(1), rgbv(2), optLabelSize, ha), _
            "maplexLabelPlacementProperties", JD( _
                "type", "CIMMaplexLabelPlacementProperties", "featureType", "Point", _
                "pointPlacementMethod", "CenteredOnPoint", "neverRemoveLabel", True, _
                "canRemoveOverlappingLabel", False, "canStackLabel", False, _
                "canReduceFontSize", False, "canAbbreviateLabel", False, "canTruncateLabel", False, _
                "rotationProperties", JD( _
                    "type", "CIMMaplexRotationProperties", "enable", True, "rotationField", "ANGLE", _
                    "rotationType", "Arithmetic", "alignLabelToAngle", True, _
                    "alignmentType", "Straight", "perpendicularToAngle", False)), _
            "standardLabelPlacementProperties", JD( _
                "type", "CIMStandardLabelPlacementProperties", "featureType", "Point", _
                "featureWeight", "None", "labelWeight", "High", "numLabelsOption", "OneLabelPerFeature", _
                "pointPlacementMethod", "RotationField", "rotationField", "ANGLE", _
                "rotationType", "Arithmetic", "allowOverlappingLabels", True))
        clauses = ""
        If Len(hx) Then clauses = "RGB_HEX = '" & hx & "'"
        If Len(just) Then
            If Len(clauses) Then clauses = clauses & " AND "
            clauses = clauses & "JUST = '" & just & "'"
        End If
        If Len(clauses) Then lc.Add "whereClause", clauses
        out.Add lc
    Next
    Set BuildLabelClasses = out
End Function

Private Function BaseLayer(ByVal layerType As String, ByVal name As String, ByVal uri As String) As Object
    Set BaseLayer = JD("type", layerType, "name", name, "uRI", uri, "sourceModifiedTime", JD("type", "TimeInstant"), _
        "expanded", True, "layerType", "Operational", "showLegends", True, "visibility", True, _
        "displayCacheType", "Permanent", "maxDisplayCacheAge", 5, "showPopups", True, _
        "serviceLayerID", -1, "refreshRate", -1, "refreshRateUnit", "esriTimeUnitsSeconds", _
        "blendingMode", "Alpha")
End Function

Private Function BuildFeatureLayer(ByVal name As String, ByVal uri As String, ByVal shpDir As String, ByVal shpName As String, ByVal kind As String, feats As Collection) As Object
    Dim layer As Object, db As String, folder As String, displayField As String
    Set layer = BaseLayer("CIMFeatureLayer", name, uri)
    If Right$(shpDir, 1) = "\" Then shpDir = Left$(shpDir, Len(shpDir) - 1)
    If optRelativePaths Then
        folder = Mid$(shpDir, InStrRev(shpDir, "\") + 1)
        db = ".\" & folder
    Else
        db = FullPath(shpDir)
    End If
    If kind = KIND_TEXT Then displayField = "TEXT" Else displayField = "LEVEL"
    layer.Add "useSourceMetadata", True
    layer.Add "description", "Exported from MicroStation (" & feats.Count & " " & LCase$(KindLabel(kind)) & ")"
    layer.Add "autoGenerateFeatureTemplates", True
    layer.Add "featureElevationExpression", "0"
    layer.Add "featureTable", JD("type", "CIMFeatureTable", "displayField", displayField, "editable", True, _
        "dataConnection", JD("type", "CIMStandardDataConnection", _
            "workspaceConnectionString", "DATABASE=" & db, _
            "workspaceFactory", "Shapefile", "dataset", shpName & ".shp", "datasetType", "esriDTFeatureClass"), _
        "studyAreaSpatialRel", "esriSpatialRelUndefined", "searchOrder", "esriSearchOrderSpatial")
    layer.Add "htmlPopupEnabled", True
    layer.Add "selectable", True
    layer.Add "featureCacheType", "Session"
    layer.Add "renderer", BuildRenderer(kind, feats)
    layer.Add "scaleSymbols", True
    layer.Add "snappable", True
    layer.Add "labelVisibility", (kind = KIND_TEXT)
    If kind = KIND_TEXT Then layer.Add "labelClasses", BuildLabelClasses(feats)
    Set BuildFeatureLayer = layer
End Function

Private Function WriteLayerDocument(ByVal path As String, topUris As Collection, defs As Collection) As String
    Dim doc As Object
    Set doc = JD("type", "CIMLayerDocument", "version", "2.9.0", "build", 32739, "layers", topUris, "layerDefinitions", defs)
    SbReset
    JWrite doc, 0
    WriteUtf8File path, SbText()
    SbReset
    sbBuf = ""
    WriteLayerDocument = path
End Function

'==============================================================================
'  Orchestration
'==============================================================================
Public Function ExportFeatures(feats As Collection) As Collection
    Dim dataDir As String, base As String, groups As Object, f As clsFeature, level As String, key As Variant
    Dim gkeys() As String, sortKeys() As String, i As Long, j As Long, parts() As String, kind As String
    Dim display As String, shpName As String, stem As String, n As Long, used As Object, cnt As Long, uri As String
    Dim layers As New Collection, written As New Collection, ordered As New Collection, k As Long, t As Variant
    If feats.Count = 0 Then Err.Raise vbObjectError + 1, , "Nothing to export - no convertible geometry was found."
    mSwapWhite = optWhiteToBlack
    EnsureFolder optOutDir
    base = SafeName(optBaseName)
    dataDir = JoinPath(optOutDir, base & "_data")
    EnsureFolder dataDir

    Set groups = NewDict()
    For Each f In feats
        level = ""
        If optOrganize = "level" Then level = CStr(f.Attrs("LEVEL"))
        key = f.Kind & vbTab & level
        If Not groups.Exists(key) Then groups.Add key, New Collection
        groups(key).Add f
    Next
    ' sort by (level lower-case, kind order)
    ReDim gkeys(0 To groups.Count - 1)
    ReDim sortKeys(0 To groups.Count - 1)
    i = 0
    For Each key In groups.Keys
        parts = Split(key, vbTab)
        sortKeys(i) = LCase$(parts(1)) & Chr$(1) & KindOrder(parts(0)) & Chr$(1) & Format$(i, "000000")
        gkeys(i) = key
        i = i + 1
    Next
    SortStrings sortKeys

    Set used = NewDict()
    For i = 0 To UBound(sortKeys)
        key = gkeys(CLng(Mid$(sortKeys(i), InStrRev(sortKeys(i), Chr$(1)) + 1)))
        parts = Split(key, vbTab)
        kind = parts(0): level = parts(1)
        If Len(level) Then
            display = level & " - " & KindLabel(kind)
            shpName = SafeName(base & "_" & level & "_" & KindLabel(kind))
        Else
            display = optBaseName & " " & KindLabel(kind)
            shpName = SafeName(base & "_" & KindLabel(kind))
        End If
        stem = shpName: n = 2
        Do While used.Exists(LCase$(shpName))
            shpName = stem & "_" & n: n = n + 1
        Loop
        used.Add LCase$(shpName), True
        cnt = WriteShapefile(JoinPath(dataDir, shpName), kind, groups(key), optWithZ, optPrjWkt)
        uri = "CIMPATH=map/" & LCase$(shpName) & ".xml"
        layers.Add Array(uri, BuildFeatureLayer(display, uri, dataDir, shpName, kind, groups(key)), kind, shpName)
        LogMsg "  wrote " & shpName & ".shp  (" & cnt & " " & LCase$(KindLabel(kind)) & ")"
        ReportProgress i + 1, UBound(sortKeys) + 1, "Writing"
    Next

    ' Within each level keep text, points, lines, polygons (top -> bottom) - stable by kind.
    For k = 0 To 3
        For Each t In layers
            If KindOrder(t(2)) = k Then ordered.Add t
        Next
    Next

    Dim uris As Collection, defs As Collection, path As String, gUri As String
    If optOutputFiles = "group" Or optOutputFiles = "both" Then
        gUri = "CIMPATH=map/" & LCase$(base) & "_group.xml"
        Set uris = New Collection
        Set defs = New Collection
        For Each t In ordered
            uris.Add t(0)
        Next
        Dim grp As Object
        Set grp = BaseLayer("CIMGroupLayer", optBaseName, gUri)
        grp.Add "layers", uris
        defs.Add grp
        For Each t In ordered
            defs.Add t(1)
        Next
        path = JoinPath(optOutDir, base & ".lyrx")
        written.Add WriteLayerDocument(path, JA(gUri), defs)
    End If
    If optOutputFiles = "separate" Or optOutputFiles = "both" Then
        For Each t In ordered
            path = JoinPath(optOutDir, t(3) & ".lyrx")
            written.Add WriteLayerDocument(path, JA(t(0)), JA(t(1)))
        Next
    End If
    For Each t In written
        LogMsg "  wrote " & Mid$(t, InStrRev(t, "\") + 1)
    Next
    Set ExportFeatures = written
End Function

'==============================================================================
'  Selection commands
'==============================================================================
Public Sub StartPick()
    On Error Resume Next
    CommandState.StartDefaultCommand
End Sub

Public Sub SelectAllElements()
    On Error Resume Next
    CadInputQueue.SendKeyin "CHOOSE ALL"
End Sub

Public Sub ClearSelection()
    On Error Resume Next
    ActiveModelReference.UnselectAllElements
End Sub

'==============================================================================
'  Headless test entry (writes to %TEMP%\DGN_ArcGIS_VBA_Test)
'==============================================================================
Public Sub RunTestExport()
    Dim res As Collection, fh As Integer, p As String
    ResetOptions
    optOutDir = Environ$("TEMP") & "\DGN_ArcGIS_VBA_Test"
    optBaseName = "MicroStation_Export"
    optOrganize = "geometry"
    optOutputFiles = "both"
    Dim gi As Object
    Set gi = GcsInfo()
    optPrjWkt = gi("wkt")
    optUseGcs = Len(optPrjWkt) > 0
    p = Environ$("TEMP") & "\DGN_ArcGIS_VBA_Test.log"
    fh = FreeFile
    Open p For Output As #fh
    On Error GoTo bad
    Print #fh, "selected: " & SelectionCount() & "  gcs: " & gi("name") & " epsg " & gi("epsg")
    Set res = RunExport()
    Print #fh, "OK " & res.Count & " lyrx; meters/unit=" & NumStr(optMetersPerUnit) & " gcsMode=" & mGcsMode & " lenScale=" & NumStr(mLenScale)
    Close #fh
    Exit Sub
bad:
    Print #fh, "ERROR " & Err.Number & ": " & Err.Description
    Close #fh
End Sub
