VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLayerExporter 
   Caption         =   "UserForm1"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   OleObjectBlob   =   "frmLayerExporter.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmLayerExporter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' frmLayerExporter code module  (the UserForm is created empty; every control is built at run time)
Option Explicit

Private Const C_BLUE As Long = &HAA5D00        ' VDOT blue  #005DAA  (BGR)
Private Const C_ORANGE As Long = &H3577F4      ' VDOT orange #F47735
Private Const C_BG As Long = &HF9F6F4          ' page        #F4F6F9
Private Const C_CARD As Long = &HFFFFFF
Private Const C_BORDER As Long = &HE3DCD6      ' #D6DCE3
Private Const C_TEXT As Long = &H3A2A1F        ' #1F2A3A
Private Const C_MUTED As Long = &H7D6E62       ' #626E7D

Private mSinks As Collection
Private mLastRefresh As Single
Private mBusy As Boolean
Private mLoading As Boolean

' controls
Private lblCount As MSForms.label
Private lstSel As MSForms.ListBox
Private txtFolder As MSForms.TextBox
Private txtBase As MSForms.TextBox
Private cmbOrganize As MSForms.ComboBox
Private cmbFiles As MSForms.ComboBox
Private chkRelative As MSForms.CheckBox
Private cmbSymb As MSForms.ComboBox
Private cmbColor As MSForms.ComboBox
Private lblSwatch As MSForms.label
Private cmbOpacity As MSForms.ComboBox
Private cmbLabel As MSForms.ComboBox
Private cmbTextMode As MSForms.ComboBox
Private txtRefScale As MSForms.TextBox
Private chkWhite As MSForms.CheckBox
Private chkAnchors As MSForms.CheckBox
Private cmbTol As MSForms.ComboBox
Private chkPolygons As MSForms.CheckBox
Private chkText As MSForms.CheckBox
Private chkCells As MSForms.CheckBox
Private chkZ As MSForms.CheckBox
Private chkGo As MSForms.CheckBox
Private chkUnsup As MSForms.CheckBox
Private cmbCrs As MSForms.ComboBox
Private cmbEpsg As MSForms.ComboBox
Private txtPrj As MSForms.TextBox
Private lblGcs As MSForms.label
Private lstLog As MSForms.ListBox
Private lblProgBack As MSForms.label
Private lblProg As MSForms.label
Private lblStatus As MSForms.label
Private btnExport As MSForms.CommandButton

'------------------------------------------------------------------ layout --
Private Sub UserForm_Initialize()
    Dim hdr As MSForms.label, img As MSForms.Image, t As MSForms.label, fr As MSForms.Frame, Y As Single, logo As String
    mLoading = True
    Set mSinks = New Collection
    Set gLogSink = Me
    Me.Caption = APP_CAPTION
    Me.BackColor = C_BG
    Me.width = 760
    Me.Height = 600
    Me.Font.name = "Segoe UI"
    Me.Font.size = 9

    ' header band
    Set hdr = Me.Controls.Add("Forms.Label.1", "hdrBand")
    With hdr
        .Left = 0: .Top = 0: .width = 760: .Height = 44
        .BackColor = C_BLUE: .BackStyle = fmBackStyleOpaque
    End With
    logo = LogoFile()
    If Len(logo) Then
        Set img = Me.Controls.Add("Forms.Image.1", "imgLogo")
        With img
            .Left = 10: .Top = 6: .width = 116: .Height = 32
            .BorderStyle = fmBorderStyleNone
            .BackColor = C_BLUE
            .PictureSizeMode = fmPictureSizeModeZoom
            On Error Resume Next
            .Picture = LoadPicture(logo)
            On Error GoTo 0
        End With
    End If
    Set t = AddLabel(Me, AppTitle(), 136, 8, 400, 20, 14, True, vbWhite)
    t.BackStyle = fmBackStyleTransparent
    Set t = AddLabel(Me, "Selected MicroStation elements " & ChrW$(&H2192) & " shapefiles + ArcGIS Pro layer files", 137, 26, 420, 14, 8, False, &HF0E0D0)
    t.BackStyle = fmBackStyleTransparent
    Set t = AddLabel(Me, "VBA edition", 660, 16, 80, 14, 8, True, C_ORANGE)
    t.BackStyle = fmBackStyleTransparent
    t.TextAlign = fmTextAlignRight

    ' ---- left column
    Set fr = AddCard("Selection", 10, 52, 360, 188)
    AddButton fr, "Select elements", "pick", 8, 6, 86, 22, False
    AddButton fr, "Select all", "all", 98, 6, 66, 22, False
    AddButton fr, "Clear", "clear", 168, 6, 50, 22, False
    AddButton fr, "Refresh", "refresh", 222, 6, 56, 22, False
    Set lblCount = AddLabel(fr, "0 selected", 284, 10, 66, 14, 9, True, C_BLUE)
    lblCount.TextAlign = fmTextAlignRight
    Set lstSel = fr.Controls.Add("Forms.ListBox.1", "lstSel")
    With lstSel
        .Left = 8: .Top = 34: .width = 342: .Height = 130
        .ColumnCount = 3
        .ColumnWidths = "120 pt;160 pt;40 pt"
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = C_BORDER
        .Font.name = "Segoe UI": .Font.size = 8
    End With

    Set fr = AddCard("Output", 10, 246, 360, 138)
    AddLabel fr, "Folder", 8, 10, 60, 14, 9, False, C_MUTED
    Set txtFolder = AddText(fr, "txtFolder", 72, 6, 214)
    AddButton fr, "Browse" & ChrW$(&H2026), "browse", 290, 6, 60, 20, False
    AddLabel fr, "Layer name", 8, 34, 60, 14, 9, False, C_MUTED
    Set txtBase = AddText(fr, "txtBase", 72, 30, 278)
    AddLabel fr, "Organize", 8, 58, 60, 14, 9, False, C_MUTED
    Set cmbOrganize = AddCombo(fr, "organize", 72, 54, 278, Array("One layer per geometry type", "One layer per level and geometry type"))
    AddLabel fr, "Layer files", 8, 82, 60, 14, 9, False, C_MUTED
    Set cmbFiles = AddCombo(fr, "files", 72, 78, 278, Array("One group .lyrx", "Separate .lyrx per layer", "Both"))
    Set chkRelative = AddCheck(fr, "chkRelative", "Relative data paths (portable folder)", 72, 102, 260)

    ' ---- right column
    Set fr = AddCard("Symbology", 380, 52, 360, 162)
    AddLabel fr, "Symbols", 8, 10, 70, 14, 9, False, C_MUTED
    Set cmbSymb = AddCombo(fr, "symb", 82, 6, 268, Array("MicroStation symbology (level, color, weight, style)", "By level", "Single symbol"))
    AddLabel fr, "Color", 8, 34, 70, 14, 9, False, C_MUTED
    Set cmbColor = AddCombo(fr, "color", 82, 30, 244, Array("VDOT blue", "VDOT orange", "Black", "Red", "Green", "Purple", "Brown", "Gray", "Blue"))
    Set lblSwatch = AddLabel(fr, "", 332, 31, 18, 18, 9, False, 0)
    lblSwatch.BackStyle = fmBackStyleOpaque
    lblSwatch.BorderStyle = fmBorderStyleSingle
    lblSwatch.BorderColor = C_BORDER
    AddLabel fr, "Fill opacity", 8, 58, 70, 14, 9, False, C_MUTED
    Set cmbOpacity = AddCombo(fr, "opacity", 82, 54, 90, Array("0 %", "10 %", "20 %", "30 %", "40 %", "50 %", "60 %", "70 %", "80 %", "90 %", "100 %"))
    AddLabel fr, "Label size", 184, 58, 60, 14, 9, False, C_MUTED
    Set cmbLabel = AddCombo(fr, "label", 248, 54, 102, Array("6", "7", "8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48", "72"))
    AddLabel fr, "Text size", 8, 82, 70, 14, 9, False, C_MUTED
    Set cmbTextMode = AddCombo(fr, "textmode", 82, 78, 160, Array("Match DGN at reference scale", "Scale with the map", "Fixed label size"))
    AddLabel fr, "1 :", 248, 82, 16, 14, 9, False, C_MUTED
    Set txtRefScale = AddText(fr, "txtRefScale", 266, 78, 84)
    Set chkWhite = AddCheck(fr, "chkWhite", "White " & ChrW$(&H2192) & " black", 82, 104, 120)
    Set chkAnchors = AddCheck(fr, "chkAnchors", "Show text anchor points", 206, 104, 150)

    Set fr = AddCard("Geometry", 380, 220, 360, 104)
    AddLabel fr, "Curve tolerance", 8, 10, 80, 14, 9, False, C_MUTED
    Set cmbTol = AddCombo(fr, "tol", 92, 6, 258, Array("Very fine  (0.001)", "Fine  (0.005)", "Standard  (0.01)", "Medium  (0.05)", "Coarse  (0.1)", "Very coarse  (0.5)", "Rough  (1.0)"))
    Set chkPolygons = AddCheck(fr, "chkPolygons", "Closed elements " & ChrW$(&H2192) & " polygons", 8, 32, 170)
    Set chkText = AddCheck(fr, "chkText", "Include text as labels", 182, 32, 170)
    Set chkCells = AddCheck(fr, "chkCells", "Explode cells into parts", 8, 48, 170)
    Set chkZ = AddCheck(fr, "chkZ", "Keep Z values (3D)", 182, 48, 170)
    Set chkGo = AddCheck(fr, "chkGo", "Apply global origin", 8, 64, 170)
    Set chkUnsup = AddCheck(fr, "chkUnsup", "Unsupported " & ChrW$(&H2192) & " points", 182, 64, 170)

    Set fr = AddCard("Coordinate system", 380, 330, 360, 120)
    AddLabel fr, "Source", 8, 10, 50, 14, 9, False, C_MUTED
    Set cmbCrs = AddCombo(fr, "crs", 62, 6, 288, Array("From DGN geographic coordinate system", "EPSG code", "Existing .prj file", "None (undefined)"))
    AddLabel fr, "EPSG", 8, 34, 50, 14, 9, False, C_MUTED
    Dim codes As Variant, labels As Variant, i As Long, items() As String
    codes = EpsgPresetCodes(): labels = EpsgPresetLabels()
    ReDim items(0 To UBound(codes))
    For i = 0 To UBound(codes)
        items(i) = codes(i) & "  " & ChrW$(&H2013) & "  " & labels(i)
    Next
    Set cmbEpsg = AddCombo(fr, "epsg", 62, 30, 288, items)
    cmbEpsg.ListRows = 14
    AddLabel fr, ".prj file", 8, 58, 50, 14, 9, False, C_MUTED
    Set txtPrj = AddText(fr, "txtPrj", 62, 54, 224)
    AddButton fr, "Browse" & ChrW$(&H2026), "browseprj", 290, 54, 60, 20, False
    Set lblGcs = AddLabel(fr, "", 8, 78, 342, 24, 8, False, C_MUTED)
    lblGcs.WordWrap = True

    ' ---- log + progress + actions
    Set lstLog = Me.Controls.Add("Forms.ListBox.1", "lstLog")
    With lstLog
        .Left = 10: .Top = 392: .width = 360: .Height = 118
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = C_BORDER
        .Font.name = "Consolas": .Font.size = 8
    End With
    Set lblProgBack = AddLabel(Me, "", 380, 458, 360, 8, 8, False, 0)
    lblProgBack.BackStyle = fmBackStyleOpaque
    lblProgBack.BackColor = C_BORDER
    Set lblProg = AddLabel(Me, "", 380, 458, 0, 8, 8, False, 0)
    lblProg.BackStyle = fmBackStyleOpaque
    lblProg.BackColor = C_ORANGE
    Set lblStatus = AddLabel(Me, "Ready", 380, 470, 360, 14, 8, False, C_MUTED)
    Set btnExport = AddButton(Me, "Export to ArcGIS", "export", 380, 488, 250, 26, True)
    AddButton Me, "Close", "close", 640, 488, 100, 26, False
    Set t = AddLabel(Me, "Created by Robert Ratliff  " & ChrW$(&HB7) & "  Build " & BUILD_ID, 10, 520, 730, 12, 7, False, C_MUTED)
    t.TextAlign = fmTextAlignRight
    Me.Height = 560

    LoadDefaults
    mLoading = False
    SyncEnabled
    RefreshSelection
End Sub

Private Sub LoadDefaults()
    Dim doc As String, p As Long
    If optTolerance = 0 Then ResetOptions
    doc = ""
    On Error Resume Next
    doc = Environ$("USERPROFILE") & "\Documents"
    On Error GoTo 0
    txtFolder.text = doc & "\ArcGIS_Export"
    txtBase.text = optBaseName
    On Error Resume Next
    Dim dn As String
    dn = ActiveDesignFile.name
    p = InStrRev(dn, ".")
    If p > 1 Then dn = Left$(dn, p - 1)
    If Len(dn) Then txtBase.text = dn
    On Error GoTo 0
    cmbOrganize.ListIndex = 0
    cmbFiles.ListIndex = 0
    chkRelative.Value = True
    cmbSymb.ListIndex = 0
    cmbColor.ListIndex = 0
    cmbOpacity.ListIndex = 4
    cmbLabel.ListIndex = 3
    cmbTextMode.ListIndex = 0
    txtRefScale.text = "600"
    chkWhite.Value = True
    chkAnchors.Value = False
    cmbTol.ListIndex = 2
    chkPolygons.Value = True
    chkText.Value = True
    chkCells.Value = True
    chkZ.Value = False
    chkGo.Value = True
    chkUnsup.Value = True
    cmbCrs.ListIndex = 0
    cmbEpsg.ListIndex = -1
    lblGcs.Caption = GcsDescription()
    Dim gi As Object, i As Long, codes As Variant
    Set gi = GcsInfo()
    If gi("epsg") > 0 Then
        codes = EpsgPresetCodes()
        For i = 0 To UBound(codes)
            If codes(i) = gi("epsg") Then cmbEpsg.ListIndex = i
        Next
    ElseIf Len(gi("name")) = 0 Then
        cmbCrs.ListIndex = 3
    End If
End Sub

'------------------------------------------------------- control factory --
Private Function AddCard(ByVal title As String, ByVal X As Single, ByVal Y As Single, ByVal w As Single, ByVal h As Single) As MSForms.Frame
    Dim fr As MSForms.Frame, t As MSForms.label, bar As MSForms.label
    Set bar = Me.Controls.Add("Forms.Label.1")
    With bar
        .Left = X: .Top = Y: .width = 3: .Height = 14
        .BackStyle = fmBackStyleOpaque: .BackColor = C_ORANGE
    End With
    Set t = AddLabel(Me, title, X + 7, Y, w - 7, 14, 9, True, C_BLUE)
    Set fr = Me.Controls.Add("Forms.Frame.1")
    With fr
        .Left = X: .Top = Y + 16: .width = w: .Height = h - 16
        .Caption = ""
        .BackColor = C_CARD
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = C_BORDER
        .SpecialEffect = fmSpecialEffectFlat
        .Font.name = "Segoe UI": .Font.size = 9
    End With
    Set AddCard = fr
End Function

Private Function AddLabel(parent As Object, ByVal cap As String, ByVal X As Single, ByVal Y As Single, ByVal w As Single, ByVal h As Single, ByVal size As Single, ByVal bold As Boolean, ByVal color As Long) As MSForms.label
    Dim l As MSForms.label
    Set l = parent.Controls.Add("Forms.Label.1")
    With l
        .Caption = cap
        .Left = X: .Top = Y: .width = w: .Height = h
        .BackStyle = fmBackStyleTransparent
        .ForeColor = color
        .Font.name = "Segoe UI": .Font.size = size: .Font.bold = bold
    End With
    Set AddLabel = l
End Function

Private Function AddButton(parent As Object, ByVal cap As String, ByVal key As String, ByVal X As Single, ByVal Y As Single, ByVal w As Single, ByVal h As Single, ByVal primary As Boolean) As MSForms.CommandButton
    Dim b As MSForms.CommandButton, s As New clsCtlEvents
    Set b = parent.Controls.Add("Forms.CommandButton.1", "btn_" & key)
    With b
        .Caption = cap
        .Left = X: .Top = Y: .width = w: .Height = h
        .Font.name = "Segoe UI"
        .TakeFocusOnClick = False
        If primary Then
            .BackColor = C_ORANGE: .ForeColor = vbWhite: .Font.size = 10: .Font.bold = True
        Else
            .BackColor = &HF7EFE6: .ForeColor = C_BLUE: .Font.size = 8
        End If
    End With
    Set s.Btn = b
    Set s.Owner = Me
    s.key = key
    mSinks.Add s
    Set AddButton = b
End Function

Private Function AddCombo(parent As Object, ByVal key As String, ByVal X As Single, ByVal Y As Single, ByVal w As Single, items As Variant) As MSForms.ComboBox
    Dim c As MSForms.ComboBox, s As New clsCtlEvents, i As Long
    Set c = parent.Controls.Add("Forms.ComboBox.1", "cmb_" & key)
    With c
        .Left = X: .Top = Y: .width = w: .Height = 18
        .Style = fmStyleDropDownList
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = C_BORDER
        .ShowDropButtonWhen = fmShowDropButtonWhenAlways
        .DropButtonStyle = fmDropButtonStyleArrow
        .ForeColor = C_TEXT
        .Font.name = "Segoe UI": .Font.size = 9
        .ListRows = 12
        For i = LBound(items) To UBound(items)
            .AddItem items(i)
        Next
    End With
    Set s.Cmb = c
    Set s.Owner = Me
    s.key = key
    mSinks.Add s
    Set AddCombo = c
End Function

Private Function AddText(parent As Object, ByVal key As String, ByVal X As Single, ByVal Y As Single, ByVal w As Single) As MSForms.TextBox
    Dim t As MSForms.TextBox, s As New clsCtlEvents
    Set t = parent.Controls.Add("Forms.TextBox.1", key)
    With t
        .Left = X: .Top = Y: .width = w: .Height = 18
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = C_BORDER
        .ForeColor = C_TEXT
        .Font.name = "Segoe UI": .Font.size = 9
    End With
    Set s.Txt = t
    Set s.Owner = Me
    s.key = key
    mSinks.Add s
    Set AddText = t
End Function

Private Function AddCheck(parent As Object, ByVal key As String, ByVal cap As String, ByVal X As Single, ByVal Y As Single, ByVal w As Single) As MSForms.CheckBox
    Dim c As MSForms.CheckBox, s As New clsCtlEvents
    Set c = parent.Controls.Add("Forms.CheckBox.1", key)
    With c
        .Caption = cap
        .Left = X: .Top = Y: .width = w: .Height = 16
        .BackStyle = fmBackStyleTransparent
        .ForeColor = C_TEXT
        .SpecialEffect = fmButtonEffectFlat
        .Font.name = "Segoe UI": .Font.size = 9
    End With
    Set s.Chk = c
    Set s.Owner = Me
    s.key = key
    mSinks.Add s
    Set AddCheck = c
End Function

'---------------------------------------------------------- event routing --
Public Sub OnCommand(ByVal key As String)
    If mBusy Then Exit Sub
    Select Case key
    Case "pick": StartPick: SetStatus "Pick elements in a view, then press Refresh (or move the mouse over this window)."
    Case "all": SelectAllElements: DelayedRefresh
    Case "clear": ClearSelection: RefreshSelection
    Case "refresh": RefreshSelection
    Case "browse": BrowseFolder
    Case "browseprj": BrowsePrj
    Case "export": DoExport
    Case "close": Unload Me
    End Select
End Sub

Public Sub OnChange(ByVal key As String)
    If mLoading Then Exit Sub
    Select Case key
    Case "epsg": If cmbEpsg.ListIndex >= 0 Then cmbCrs.ListIndex = 1
    Case "txtPrj": If Len(txtPrj.text) Then cmbCrs.ListIndex = 2
    End Select
    SyncEnabled
End Sub

Public Sub OnHover(ByVal key As String)
    AutoRefresh
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    AutoRefresh
End Sub

Private Sub AutoRefresh()
    If mBusy Then Exit Sub
    If Abs(Timer - mLastRefresh) < 1.5 Then Exit Sub
    RefreshSelection
End Sub

Private Sub DelayedRefresh()
    Dim t As Single
    t = Timer
    Do While Abs(Timer - t) < 0.4
        DoEvents
    Loop
    RefreshSelection
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Set gLogSink = Nothing
    Set mSinks = Nothing
End Sub

'----------------------------------------------------------------- helpers --
Private Sub SyncEnabled()
    Dim single_ As Boolean, mode As Long, i As Long
    single_ = (cmbSymb.ListIndex = 2)
    cmbColor.Enabled = single_
    lblSwatch.Visible = single_
    If single_ Then
        ColorChoice cmbColor.ListIndex, optSingleR, optSingleG, optSingleB
        lblSwatch.BackColor = RGB(optSingleR, optSingleG, optSingleB)
    End If
    txtRefScale.Enabled = (cmbTextMode.ListIndex = 0)
    mode = cmbCrs.ListIndex
    cmbEpsg.Enabled = (mode = 1)
    txtPrj.Enabled = (mode = 2)
End Sub

Private Sub ColorChoice(ByVal i As Long, r As Long, g As Long, b As Long)
    Select Case i
    Case 1: r = 244: g = 119: b = 53
    Case 2: r = 0: g = 0: b = 0
    Case 3: r = 220: g = 38: b = 38
    Case 4: r = 22: g = 163: b = 74
    Case 5: r = 124: g = 58: b = 237
    Case 6: r = 146: g = 64: b = 14
    Case 7: r = 107: g = 114: b = 128
    Case 8: r = 0: g = 112: b = 255
    Case Else: r = 0: g = 93: b = 170
    End Select
End Sub

Public Sub AddLog(ByVal s As String)
    lstLog.AddItem s
    lstLog.ListIndex = lstLog.ListCount - 1
    lstLog.ListIndex = -1
    lstLog.TopIndex = lstLog.ListCount - 1
    DoEvents
End Sub

Public Sub SetProgress(ByVal i As Long, ByVal n As Long, ByVal phase As String)
    If n <= 0 Then n = 1
    lblProg.width = lblProgBack.width * i / n
    SetStatus phase & "  " & i & " / " & n
End Sub

Private Sub SetStatus(ByVal s As String)
    lblStatus.Caption = s
    DoEvents
End Sub

Private Sub RefreshSelection()
    Dim rows As Collection, r As Variant, n As Long
    mLastRefresh = Timer
    lstSel.Clear
    Set rows = SelectionSummary()
    For Each r In rows
        lstSel.AddItem r(0)
        lstSel.List(lstSel.ListCount - 1, 1) = r(1)
        lstSel.List(lstSel.ListCount - 1, 2) = r(2)
        n = n + r(2)
    Next
    lblCount.Caption = n & " selected"
    btnExport.Enabled = (n > 0)
End Sub

Private Sub BrowseFolder()
    Dim sh As Object, f As Object
    On Error Resume Next
    Set sh = CreateObject("Shell.Application")
    Set f = sh.BrowseForFolder(0, "Choose the export folder", &H41)
    If Not f Is Nothing Then txtFolder.text = f.Self.path
End Sub

Private Sub BrowsePrj()
    Dim sh As Object, f As Object, p As String
    On Error Resume Next
    Set sh = CreateObject("Shell.Application")
    Set f = sh.BrowseForFolder(0, "Choose a .prj file", &H4000 Or &H41)
    If f Is Nothing Then Exit Sub
    p = f.Self.path
    If LCase$(Right$(p, 4)) <> ".prj" Then
        MsgBox "Please choose a .prj file.", vbExclamation, APP_CAPTION
        Exit Sub
    End If
    txtPrj.text = p
    cmbCrs.ListIndex = 2
End Sub

Private Function ResolvePrj() As String
    Dim gi As Object, codes As Variant, wkt As String, side As String, dn As String, fh As Integer
    Select Case cmbCrs.ListIndex
    Case 0
        Set gi = GcsInfo()
        wkt = gi("wkt")
        If Len(wkt) = 0 Then
            On Error Resume Next
            dn = ActiveDesignFile.FullName
            side = Left$(dn, InStrRev(dn, ".")) & "prj"
            If Len(dn) > 0 And Len(Dir$(side)) > 0 Then
                wkt = ReadText(side)
                If Len(wkt) Then LogMsg "  Using sidecar " & Mid$(side, InStrRev(side, "\") + 1)
            End If
            On Error GoTo 0
        End If
        If Len(wkt) = 0 Then
            If Len(gi("name")) = 0 Then
                LogMsg "  ! The DGN has no geographic coordinate system; .prj not written."
            Else
                LogMsg "  ! Could not get WKT for " & gi("name") & "; .prj not written. Choose an EPSG code instead."
            End If
        End If
        optUseGcs = Len(gi("name")) > 0
    Case 1
        If cmbEpsg.ListIndex < 0 Then Err.Raise vbObjectError + 2, , "Choose an EPSG code."
        codes = EpsgPresetCodes()
        wkt = WktForEpsg(codes(cmbEpsg.ListIndex))
    Case 2
        If Len(Dir$(txtPrj.text)) = 0 Or Len(txtPrj.text) = 0 Then Err.Raise vbObjectError + 3, , ".prj file not found: " & txtPrj.text
        wkt = ReadText(txtPrj.text)
    End Select
    ResolvePrj = Trim$(wkt)
End Function

Private Function ReadText(ByVal p As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile p
    ReadText = st.ReadText
    st.Close
End Function

Private Sub Collect()
    Dim tolv As Variant
    tolv = Array(0.001, 0.005, 0.01, 0.05, 0.1, 0.5, 1#)
    optTolerance = tolv(IIf(cmbTol.ListIndex < 0, 2, cmbTol.ListIndex))
    optGlobalOrigin = chkGo.Value
    optExplodeCells = chkCells.Value
    optClosedAsPolygons = chkPolygons.Value
    optIncludeText = chkText.Value
    optUnsupportedAsPoints = chkUnsup.Value
    optOutDir = Trim$(txtFolder.text)
    optBaseName = Trim$(txtBase.text)
    If Len(optBaseName) = 0 Then optBaseName = "MicroStation"
    optOrganize = IIf(cmbOrganize.ListIndex = 1, "level", "geometry")
    optOutputFiles = Choose(cmbFiles.ListIndex + 1, "group", "separate", "both")
    optSymbology = Choose(cmbSymb.ListIndex + 1, "microstation", "level", "single")
    ColorChoice cmbColor.ListIndex, optSingleR, optSingleG, optSingleB
    optFillOpacity = cmbOpacity.ListIndex * 10
    optLabelSize = Val(cmbLabel.text)
    optShowAnchors = chkAnchors.Value
    optWithZ = chkZ.Value
    optWhiteToBlack = chkWhite.Value
    optTextSizeMode = Choose(cmbTextMode.ListIndex + 1, "refscale", "view", "fixed")
    optRefScale = Val(txtRefScale.text)
    If optRefScale < 1 Then optRefScale = 600
    optRelativePaths = chkRelative.Value
    optUseGcs = False
End Sub

Private Sub DoExport()
    Dim res As Collection, t As Single
    If Len(Trim$(txtFolder.text)) = 0 Then
        MsgBox "Choose an output folder.", vbExclamation, APP_CAPTION
        Exit Sub
    End If
    RefreshSelection
    If SelectionCount() = 0 Then
        MsgBox "Select some elements first.", vbExclamation, APP_CAPTION
        Exit Sub
    End If
    mBusy = True
    btnExport.Enabled = False
    lstLog.Clear
    lblProg.width = 0
    t = Timer
    On Error GoTo bad
    Collect
    optPrjWkt = ResolvePrj()
    If cmbCrs.ListIndex <> 0 Then optUseGcs = False
    Set res = RunExport()
    lblProg.width = lblProgBack.width
    SetStatus "Done in " & Format$(Timer - t, "0.0") & " s  " & ChrW$(&H2014) & "  " & res.Count & " layer file(s)"
    LogMsg "Done. Add the .lyrx to ArcGIS Pro (Map " & ChrW$(&H2192) & " Add Data)."
    mBusy = False
    btnExport.Enabled = True
    If MsgBox("Export complete." & vbLf & vbLf & res(1) & vbLf & vbLf & "Open the output folder?", vbQuestion Or vbYesNo, APP_CAPTION) = vbYes Then
        Shell "explorer.exe """ & optOutDir & """", vbNormalFocus
    End If
    Exit Sub
bad:
    mBusy = False
    btnExport.Enabled = True
    LogMsg "ERROR: " & Err.Description
    SetStatus "Export failed"
    MsgBox "Export failed:" & vbLf & vbLf & Err.Description, vbCritical, APP_CAPTION
End Sub
