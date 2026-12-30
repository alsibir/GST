Attribute VB_Name = "frmBwtHeaderFooterDialog"
Attribute VB_Base = "0{1FCFBA9D-892E-49D9-9A4B-5ED606FBB11C}{B39448F5-C672-45A3-8D95-28C464B22389}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Оформление листов документа из диалога колонтитулов.
' Вход — Выбранная команда формы, текущий раздел, параметры рамки и реквизиты.
' Обработка — Вызывает процедуры для настройки колонтитулов, вставки рамок, основных надписей,
'   стандартных блоков и факсимиле.
' Выход — В зависимости от команды меняются параметры раздела или содержимое документа.
Option Explicit
Private WithEvents oApp As Application
Attribute oApp.VB_VarHelpID = -1
Dim nCor1 As Single
Private Sub cbProjectDocNumber_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
  Call CreateDocPropertiesHeaderFooter
  Call ReopenStampDataDialog
  Call ReopenHeaderFooterDialog
End Sub
Private Sub chkDocpropertyESKD_Click()
  Me.chkDocpropertyESKD2.Value = Me.chkDocpropertyESKD.Value
End Sub
Private Sub chkDocpropertyESKD2_Click()
  Me.chkDocpropertyESKD.Value = Me.chkDocpropertyESKD2.Value
End Sub
Private Sub chkDocpropertyESPD_Click()
  Me.chkDpESPD2.Value = Me.chkDocpropertyESPD.Value
End Sub
Private Sub chkDpESPD2_Click()
  Me.chkDocpropertyESPD.Value = Me.chkDpESPD2.Value
End Sub
Private Sub chkInsertDecNo2_Click()
  Me.chkInsertDecNumber.Value = Me.chkInsertDecNo2.Value
End Sub
Private Sub chkInsertDecNumber_Click()
  Me.chkInsertDecNo2.Value = Me.chkInsertDecNumber.Value
End Sub
Private Sub chkThinLineESKD_Click()
  If Me.chkThinLineESKD.Value Then
    nn = "BWTn_"
  Else
    nn = "BWT_"
  End If
  Me.chkThinLineESKD2.Value = Me.chkThinLineESKD.Value
End Sub
Private Sub chkThinLineESKD2_Click()
  Me.chkThinLineESKD.Value = Me.chkThinLineESKD2.Value
End Sub
Private Sub cmdBasicLegendTableEng1_Click()
  On Error Resume Next
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Delete
  On Error GoTo 0
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
Dim nLD As Single, nTD As Single
  Call DetermineBasicLegendCorrection(nLD, nTD)
  If Me.chkThinLineESKD.Value Then
    nn = "BWTn_"
  Else
    nn = "BWT_"
  End If
  With Me
    If nLD = 0 And nTD = 0 Then
      If Me.chkDocpropertyESKD.Value Then
        Call InsertBwtBuildingBlock(nn & "2.901_A4_F2_BL_DP_a1")
      Else
        Call InsertBwtBuildingBlock(nn & "2.901_A4_F2_BL_REF_a1")
      End If
    Else
      If Me.chkDocpropertyESKD.Value Then
        Call InsertBwtBuildingBlock(nn & "2.901_A3_F2_BL_DP_a1")
      Else
        Call InsertBwtBuildingBlock(nn & "2.901_A3_F2_BL_REF_a1")
      End If
    End If
    Call InsertFacsimileIntoBasicLegend
    If nTD = -12.3 Then
      nTD = nTD - 0.003
    End If
    Call BasicLegendTableF2Move(nLD, nTD, False, Me.chkThinLineESKD.Value, 0.1)
  End With
  If Me.chkFacsimileNew Then
    Call InsertBBFromTemplate(Me.txtFacsimileName)
  End If
End Sub
Private Sub cmdBlankRSS_06_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call AddHeaderFooter4("BWT_Blank_1", True, False)
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_07_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call AddHeaderFooter4("BWT_Blank_GD", True, False)
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_08_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call AddHeaderFooter4("BWT_Blank_ID", True, False)
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_09_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call AddHeaderFooter4("BWT_Blank_1", True, False)
  Call AddHeaderFooter4("BWT_Blank_Visa")
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_10_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call AddHeaderFooter4("BWT_Blank_GD", True, False)
  Call AddHeaderFooter4("BWT_Blank_Visa")
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_11_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call AddHeaderFooter4("BWT_Blank_ID", True, False)
  Call AddHeaderFooter4("BWT_Blank_Visa")
  oApp.Activate
End Sub
Private Sub cmdDeleteBookmarksInSelection_Click()
  If KeyPressed(VK_CONTROL) Then
    Call DeleteBookmarksInSelection("", True)
  Else
    Dim k As Integer
    For k = 1 To 12
      Call DeleteBookmarksInSelection("s" & k & "_", True)
    Next k
  End If
  Call ReopenRefDialog
End Sub
Private Sub cmdDifferentFirstPageFalse_Click()
  Call SetHFDifferentFirstPage(False)
End Sub
Private Sub cmdDifferentFirstPageTrue_Click()
  Call SetHFDifferentFirstPage(True)
End Sub
Private Sub cmdFacsimile1_Click()
  Call SaveAllOptionsHF
  Call InsertBBFromTemplate("f1")
End Sub
Private Sub cmdFacsimile2_Click()
  Call SaveAllOptionsHF
  Call InsertBBFromTemplate("f2")
End Sub
Private Sub cmdFacsimile3_Click()
  Call SaveAllOptionsHF
  Call InsertBBFromTemplate("f3")
End Sub
Private Sub cmdFile2_Click()
  Me.txtFileWithF = fncGetFileName
End Sub
Private Sub cmdFile1_Click()
  Me.txtFileWithBB = fncGetFileName
End Sub
Private Sub cmdFileVisio_Click()
  On Error Resume Next
  Me.txtFileVisio = fncGetVisioFileName
  If Err.Number <> 0 Then
    MsgBox "Эта функция вырезана!"
    Exit Sub
  End If
  On Error GoTo 0
End Sub
Private Sub cmdFrameCustom0_Click()
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim blnExitSub As Boolean, sFile As String, sFullPath As String
  Dim nTM As Single, nBM As Single, nLM As Single, nRM As Single, nPW As Single, nPH As Single
  Dim nHD As Single, nFD As Single
  Dim oWordDoc As Word.Document
  Set oWordDoc = ActiveDocument
  Call CheckMainTextStory(2, blnExitSub, sFullPath, sFile, nTM, nBM, nLM, nRM, nPW, nPH, nHD, nFD)
  oWordDoc.Activate
  If blnExitSub Then Exit Sub
  Call SetPageSetup("", nTM, nBM, nLM, nRM, nPW, nPH)
  Call SetHFDistanseVtVbHtHb(nHD, nFD, 0, 0, False)
  Call DoSomeCommonActions1
  Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, "1")
  Call DoSomeCommonActions2
  Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, "0")
  oApp.Activate
  Documents(sFullPath).Close SaveChanges:=wdDoNotSaveChanges
  If Me.chkFacsimileNew Then
    Call InsertBBFromTemplate(Me.txtFacsimileName)
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  oWordDoc.Activate
End Sub
Private Sub cmdFrameCustom1_Click()
  Call FrameCustomV("1", "2")
End Sub
Private Sub cmdFrameCustom3_Click()
  Call FrameCustomV("3", "4")
End Sub
Private Sub FrameCustomV(sBlock1 As String, sBlock2 As String)
  Application.ScreenUpdating = False
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim blnExitSub As Boolean, sFile As String, sFullPath As String
  Dim nTM As Single, nBM As Single, nLM As Single, nRM As Single, nPW As Single, nPH As Single
  Dim nHD As Single, nFD As Single
  Dim oWordDoc As Word.Document
  Set oWordDoc = ActiveDocument
  Call CheckMainTextStory(2, blnExitSub, sFullPath, sFile, nTM, nBM, nLM, nRM, nPW, nPH, nHD, nFD)
  oWordDoc.Activate
  If blnExitSub Then Exit Sub
  If blnCtrlPressed Then
    Dim lng1 As Long
    Dim lng2 As Long
    Do
      If Selection.PageSetup.Orientation = wdOrientPortrait Then
        Call SetPageSetup("", nTM, nBM, nLM, nRM, nPW, nPH)
        Call SetHFDistanseVtVbHtHb(nHD, nFD, 0, 0, False)
        Call DoSomeCommonActions1
        Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, sBlock1)
      Else
        Call SetPageSetup("-", nTM, nBM, nLM, nRM, nPW, nPH)
        Call SetHFDistanseVtVbHtHb(nHD, nFD, 0, 0, False)
        Call DoSomeCommonActions1
        Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, sBlock2)
      End If
      lng1 = Selection.Information(wdActiveEndSectionNumber)
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToNext, Count:=1, Name:=""
      lng2 = Selection.Information(wdActiveEndSectionNumber)
      g_lngSectionNum = g_lngSectionNum + 1
      If lng2 = lng1 Then Exit Do
    Loop
    Beep
  Else
    Call SetPageSetup("", nTM, nBM, nLM, nRM, nPW, nPH)
    Call SetHFDistanseVtVbHtHb(nHD, nFD, 0, 0, False)
    Call DoSomeCommonActions1
    Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, sBlock1)
  End If
  oApp.Activate
  Documents(sFullPath).Close SaveChanges:=wdDoNotSaveChanges
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  oWordDoc.Activate
End Sub
Private Sub cmdFrameCustom2_Click()
  Call FrameCustomH("2")
End Sub
Private Sub cmdFrameCustom4_Click()
  Call FrameCustomH("4")
End Sub
Private Sub FrameCustomH(sBlock As String)
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim blnExitSub As Boolean, sFile As String, sFullPath As String
  Dim nTM As Single, nBM As Single, nLM As Single, nRM As Single, nPW As Single, nPH As Single
  Dim nHD As Single, nFD As Single
  Dim oWordDoc As Word.Document
  Set oWordDoc = ActiveDocument
  Call CheckMainTextStory(2, blnExitSub, sFullPath, sFile, nTM, nBM, nLM, nRM, nPW, nPH, nHD, nFD)
  oWordDoc.Activate
  If blnExitSub Then Exit Sub
  Call SetPageSetup("-", nTM, nBM, nLM, nRM, nPW, nPH)
  Call SetHFDistanseVtVbHtHb(nHD, nFD, 0, 0, False)
  Call DoSomeCommonActions1
  Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, sBlock)
  oApp.Activate
  Documents(sFullPath).Close SaveChanges:=wdDoNotSaveChanges
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  oWordDoc.Activate
End Sub
Public Sub DoSomeCommonActions1()
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  Call DeleteCurrentHeadersFooters
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  If frmBwtHeaderFooterDialog.chkInsertInMainTextStory = False Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
End Sub
Public Sub DoSomeCommonActions2()
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(True)
  Call SetHFOddAndEvenPages(False)
  Call DeleteCurrentHeadersFooters
End Sub
Public Sub CheckMainTextStory( _
  iSectionNo As Integer, _
  ByRef blnExitSub As Boolean, _
  ByRef sFullPath As String, _
  ByRef sFile As String, _
  ByRef nTM As Single, _
  ByRef nBM As Single, _
  ByRef nLM As Single, _
  ByRef nRM As Single, _
  ByRef nPW As Single, _
  ByRef nPH As Single, _
  ByRef nHD As Single, _
  ByRef nFD As Single)
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    blnExitSub = True
    Exit Sub
  End If
  Dim sStartUp As String
  sFile = Me.txtFileWithBB.Text
  sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
  sFullPath = sStartUp & "\BWT\Blocks\" & sFile
  On Error Resume Next
  Documents.Open fileName:=sFullPath, ReadOnly:=True
  If Err.Number <> 0 Then
    MsgBox "Укажите имя существующего файла!"
    blnExitSub = True
    Exit Sub
  End If
  Debug.Print ActiveDocument.Name
  With ActiveDocument.Sections(iSectionNo).PageSetup
    nTM = .TopMargin
    nBM = .BottomMargin
    nLM = .LeftMargin
    nRM = .RightMargin
    nPW = .PageWidth
    nPH = .PageHeight
    nHD = .HeaderDistance
    nFD = .FooterDistance
  End With
End Sub
Private Sub SetPageSetup( _
  sRotated As String, _
  nTM As Single, _
  nBM As Single, _
  nLM As Single, _
  nRM As Single, _
  nPW As Single, _
  nPH As Single)
  Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With ActiveDocument.Sections(lng1).PageSetup
    If sRotated = "" Then
      .Orientation = wdOrientPortrait
      .TopMargin = nTM
      .BottomMargin = nBM
      .LeftMargin = nLM
      .RightMargin = nRM
      .PageWidth = nPW
      .PageHeight = nPH
    ElseIf sRotated = "-" Then
      .Orientation = wdOrientLandscape
      .LeftMargin = nBM
      .RightMargin = nTM
      .TopMargin = nLM
      .BottomMargin = nRM
      .PageWidth = nPH
      .PageHeight = nPW
    End If
  End With
End Sub
Private Sub cmdFrameCustomT_Click()
  Call FrameCustom1("1111")
End Sub
Private Sub cmdFrameCustom5_Click()
  Call FrameCustom1("5")
End Sub
Private Sub FrameCustom1(sBlock As String)
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim blnExitSub As Boolean, sFile As String, sFullPath As String
  Dim nTM As Single, nBM As Single, nLM As Single, nRM As Single, nPW As Single, nPH As Single
  Dim nHD As Single, nFD As Single
  Dim oWordDoc As Word.Document
  Set oWordDoc = ActiveDocument
  Call CheckMainTextStory(1, blnExitSub, sFullPath, sFile, nTM, nBM, nLM, nRM, nPW, nPH, nHD, nFD)
  oWordDoc.Activate
  If blnExitSub Then Exit Sub
  Call SetPageSetup("", nTM, nBM, nLM, nRM, nPW, nPH)
  Call SetHFDistanseVtVbHtHb(nHD, nFD, 0, 0, False)
  Call DoSomeCommonActions1
  Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, sBlock)
  oApp.Activate
  Documents(sFullPath).Close SaveChanges:=wdDoNotSaveChanges
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  oWordDoc.Activate
End Sub
Private Sub cmdGostFrameA3_F2ar_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Dim blnShiftPressed As Boolean
  If KeyPressed(VK_SHIFT) Then
    blnShiftPressed = True
  End If
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddF2("f2a", "", "2.104_F2a_01", "2.104_NoCopy_F2a_01", "2.104_Student_F2a_01", blnShiftPressed)
        Case "A4h"
          Call AddF2("f2a", "-", "2.104_F2a_02", "2.104_NoCopy_F2a_02", "2.104_Student_F2a_02", blnShiftPressed)
        Case "A3h"
          Call AddHeaderFooter3("a3 f2ah", "", "2.104_A3_F2ah", blnShiftPressed)
        Case "A3v"
          Call AddHeaderFooter3("a3 f2ar", "-", "2.104_A3_F2ar", blnShiftPressed)
      End Select
    Next k
    Beep
  Else
    Call AddHeaderFooter3("a3 f2ar", "-", "2.104_A3_F2ar")
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameA3_F2v_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("a3 f2av", "", "2.104_A3_F2av")
  Call AddHeaderFooter3("a3 f2v", "", "2.104_A3_F2v")
  oApp.Activate
End Sub
Private Sub cmdGostFrameA3_F2h_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("a3 f2ah", "", "2.104_A3_F2ah")
  Call AddHeaderFooter3("a3 f2h", "", "2.104_A3_F2h")
  oApp.Activate
End Sub
Private Sub cmdGostFrameA3_F2av_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Dim blnShiftPressed As Boolean
  If KeyPressed(VK_SHIFT) Then
    blnShiftPressed = True
  End If
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddF2("f2a", "", "2.104_F2a_01", "2.104_NoCopy_F2a_01", "2.104_Student_F2a_01", blnShiftPressed)
        Case "A4h"
          Call AddF2("f2a", "-", "2.104_F2a_02", "2.104_NoCopy_F2a_02", "2.104_Student_F2a_02", blnShiftPressed)
        Case "A3h"
          Call AddHeaderFooter3("a3 f2ah", "", "2.104_A3_F2ah", blnShiftPressed)
        Case "A3v"
          Call AddHeaderFooter3("a3 f2av", "", "2.104_A3_F2av", blnShiftPressed)
      End Select
    Next k
    Beep
  Else
    Call AddHeaderFooter3("a3 f2av", "", "2.104_A3_F2av", blnShiftPressed)
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameA3_F2ah_Click()
Application.ScreenUpdating = False
  Dim blnShiftPressed As Boolean
  If KeyPressed(VK_SHIFT) Then
    blnShiftPressed = True
  End If
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("a3 f2ah", "", "2.104_A3_F2ah", blnShiftPressed)
  oApp.Activate
End Sub
Private Sub cmdGostFrameA4_F2h_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF2("f2ah", "", "2.104_F2a_03", "2.104_NoCopy_F2a_03", "2.104_Student_F2a_03")
  Call AddF2("f2h", "", "2.104_EmptyFrame_03", "2.104_EmptyNoCopy03", "2.104_Student_F2_03")
  oApp.Activate
End Sub
Private Sub cmdGostFrameA4_F2ah_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF2("f2ah", "", "2.104_F2a_03", "2.104_NoCopy_F2a_03", "2.104_Student_F2a_03")
  oApp.Activate
End Sub
Private Sub cmdGostFrameEngA3_F2ah_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("a3 f2ah", "", "2.104_Eng_A3_F2ah")
  oApp.Activate
End Sub
Private Sub cmdGostFrameEngA3_F2av_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
    Call AddHeaderFooter3("a3 f2av", "", "2.104_Eng_A3_F2av")
  oApp.Activate
End Sub
Private Sub cmdGostFrameEngA3_F2h_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("a3 f2ah", "", "2.104_Eng_A3_F2ah")
  Call AddHeaderFooter3("a3 f2h", "", "2.104_Eng_A3_F2h")
  oApp.Activate
End Sub
Private Sub cmdGostFrameEngA3_F2v_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("a3 f2av", "", "2.104_Eng_A3_F2av")
  Call AddHeaderFooter3("a3 f2v", "", "2.104_Eng_A3_F2v")
  oApp.Activate
End Sub
Private Sub cmdGostFrameEngF2_01_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("f2a", "", "2.104_Eng_F2a_01")
  Call AddHeaderFooter3("f2", "", "2.104_Eng_F2_01")
  oApp.Activate
End Sub
Private Sub cmdGostFrameEngF2_02_Click()
Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("f2a", "", "2.104_Eng_F2a_01")
  Call AddHeaderFooter3("f2", "", "2.104_Eng_F2_02")
  oApp.Activate
End Sub
Private Sub cmdGostFrameEngF2a_01_Click()
Application.ScreenUpdating = False
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddHeaderFooter3("f2a", "", "2.104_Eng_F2a_01")
        Case "A4h"
          Call AddHeaderFooter3("f2a", "-", "2.104_Eng_F2a_02")
        Case "A3h"
          Call AddHeaderFooter3("a3 f2ah", "", "2.104_Eng_A3_F2ah")
        Case "A3v"
          Call AddHeaderFooter3("a3 f2av", "", "2.104_Eng_A3_F2av")
      End Select
    Next k
    Beep
  Else
    Call AddHeaderFooter3("f2a", "", "2.104_Eng_F2a_01")
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameF2b_01_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddF2("f2b", "", "2.104_F2b_01", "2.104_Student_F2b_01", "2.104_Student_F2b_01")
        Case "A4h"
          Call AddF2("f2b", "-", "2.104_F2b_02", "2.104_Student_F2b_02", "2.104_Student_F2b_02")
        Case "A3h"
          MsgBox "Горизонтальный лист А3, форма 2б. Нет такой формы в ГСТ."
        Case "A3v"
          MsgBox "Вертикальный лист А3, форма 2б. Нет такой формы в ГСТ."
      End Select
    Next k
    Beep
  Else
    Call AddF2("f2b", "", "2.104_F2b_01", "2.104_Student_F2b_01", "2.104_Student_F2b_01")
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameF2b_02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF2("f2b", "-", "2.104_F2b_02", "2.104_Student_F2b_02", "2.104_Student_F2b_02")
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgram_00_Click()
  Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, True, False, True)
End Sub
Private Sub cmdGostFrameProgram_03_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, True)
        Case "A4h"
          Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value, True)
        Case "A3h"
          Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, True, "A3h")
        Case "A3v"
          Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value, True, "A3r")
      End Select
    Next k
    Beep
  Else
    Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, True)
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgram_04_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value, True)
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgramA3_01_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, False, "A3h")
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgramA3_02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value, False, "A3r")
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgramA3_03_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, True, "A3h")
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgramA3_04_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value, True, "A3r")
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgramA3_v01_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, False, "A3v")
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgramA3_v02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, True, "A3v")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportA3_01_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, False, "A3h")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportA3_02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value, False, "A3r")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportA3_03_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, True, "A3h")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportA3_04_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value, True, "A3r")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportA3_v01_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, False, "A3v")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportA3_v02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, True, "A3v")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportRSS_03_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, True)
        Case "A4h"
          Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value, True)
        Case "A3h"
          Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, True, "A3h")
        Case "A3v"
          Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value, True, "A3r")
      End Select
    Next k
    Beep
  Else
    Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, True)
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportRSS_04_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value, True)
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportRSS_00_Click()
  Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, True, False, True)
End Sub
Private Sub cmdAddBookmarkToPar_Click()
  Dim blnError As Boolean
  Call CreateDocPropertiesHeaderFooter(blnError)
  If blnError Then
    Exit Sub
  End If
  Call ReopenStampDataDialog
  Call ReopenHeaderFooterDialog
  Dim k As Integer
  k = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
  Select Case k
    Case 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12
      Call InsertBookmarkOnSelection("s" & k & "_", True)
    Case Else
      MsgBox "Номер проекта документа должен быть от 1 до 12." _
        & vbCrLf & "Отмена вставки закладки."
  End Select
  Call ReopenRefDialog
End Sub
Private Sub cmdInsertBlockFromFileESKD_Click()
  Call InsertBlockFromFile("1")
End Sub
Sub InsertBlockFromFile(sBlock As String)
  Dim sFilePath As String
  Dim sFileName As String
  Call GetFilePathAndName("\BWT\Blocks\User", sFilePath, sFileName)
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Dim oWordDoc As Word.Document
  Set oWordDoc = ActiveDocument
  On Error Resume Next
  Documents.Open fileName:=sFilePath, ReadOnly:=True
  oWordDoc.Activate
  Call InsertBuildingBlockFromAnyTemplate(sFilePath, sFileName, sBlock)
  Documents(sFilePath).Close SaveChanges:=wdDoNotSaveChanges
  oWordDoc.Activate
End Sub
Private Sub cmdInsertBookmarkProjectDocNumber_Click()
  Dim blnError As Boolean
  Call CreateDocPropertiesHeaderFooter(blnError)
  If blnError Then
    Exit Sub
  End If
  Call ReopenStampDataDialog
  Call ReopenHeaderFooterDialog
  Dim k As Integer
  k = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
  Select Case k
    Case 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12
      Call FindSectionInsertBookmark("s" & k)
    Case Else
      MsgBox "Номер проекта документа должен быть от 1 до 12." _
        & vbCrLf & "Отмена вставки закладки."
  End Select
End Sub
Private Sub cmdInsertFacsimile_Click()
  Call SaveAllOptionsHF
  Call InsertBBFromTemplate(Me.txtFacsimileName)
End Sub
Private Sub cmdInsertTextBox_Click()
  Dim LM, RM, PW
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  Dim h, W
  h = 0.7
  W = PW - LM - RM
  Dim shp As Shape
  Set shp = ActiveDocument.Shapes.AddTextbox(1, fcnXCoord, fcnYCoord, 288, 72)
    With shp
      .TextFrame.TextRange.InsertSymbol CharacterNumber:=9679, Unicode:=True
      .Line.visible = msoFalse
      .Fill.visible = msoTrue
    End With
    shp.Select
    Set shp = Nothing
    Selection.ShapeRange.Fill.ForeColor.RGB = RGB(255, 255, 255)
    Selection.ShapeRange.Fill.visible = msoTrue
    Selection.ShapeRange.Fill.Solid
    Selection.ShapeRange.Height = CentimetersToPoints(h)
    Selection.ShapeRange.Width = W
    Selection.ShapeRange.Left = CentimetersToPoints(0)
    Selection.ShapeRange.Top = CentimetersToPoints(-0.7)
    Selection.ShapeRange.TextFrame.MarginLeft = CentimetersToPoints(0.01)
    Selection.ShapeRange.TextFrame.MarginRight = CentimetersToPoints(0.01)
    Selection.ShapeRange.TextFrame.MarginTop = CentimetersToPoints(0.01)
    Selection.ShapeRange.TextFrame.MarginBottom = CentimetersToPoints(0.01)
    Selection.ShapeRange.LockAnchor = True
    Selection.ShapeRange.TextFrame.TextRange.Text = ""
End Sub
Private Sub cmdInvokeStampDataDialog_Click()
  Call InvokeStampDataDialog
End Sub
Private Sub cmdInvokeStampDataDialogProjectDoc_Click()
  Call CreateDocPropertiesHeaderFooter
  Call InvokeStampDataDialog(False, 6)
End Sub
Private Sub cmdMake1_A3h_Click()
  With Selection.PageSetup
    .PageWidth = CentimetersToPoints(42.005)
    .PageHeight = CentimetersToPoints(29.7)
  End With
End Sub
Private Sub cmdMake1_A3v_Click()
  With Selection.PageSetup
    .PageWidth = CentimetersToPoints(29.7)
    .PageHeight = CentimetersToPoints(42.005)
  End With
End Sub
Private Sub cmdMake2_A3h_Click()
  With Selection.PageSetup
    .PageWidth = CentimetersToPoints(42.005)
    .PageHeight = CentimetersToPoints(29.7)
  End With
End Sub
Private Sub cmdMake2_A3v_Click()
  With Selection.PageSetup
    .PageWidth = CentimetersToPoints(29.7)
    .PageHeight = CentimetersToPoints(42.005)
  End With
End Sub
Private Sub cmdPage_Click()
  Call DeleteInsertField("PAGE")
End Sub
Private Sub cmdPageNumbers0_Click()
  If KeyPressed(VK_CONTROL) Then
    Dim lng1 As Long
    Dim lng2 As Long
    Do
      With Selection.Sections(1).Headers(1).PageNumbers
        .NumberStyle = wdPageNumberStyleArabic
        .HeadingLevelForChapter = 0
        .IncludeChapterNumber = False
        .ChapterPageSeparator = wdSeparatorHyphen
        .RestartNumberingAtSection = False
        .StartingNumber = 0
      End With
      lng1 = Selection.Information(wdActiveEndSectionNumber)
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToNext, Count:=1, Name:=""
      lng2 = Selection.Information(wdActiveEndSectionNumber)
      If lng2 = lng1 Then Exit Do
    Loop
    Beep
  Else
    With Selection.Sections(1).Headers(1).PageNumbers
      .NumberStyle = wdPageNumberStyleArabic
      .HeadingLevelForChapter = 0
      .IncludeChapterNumber = False
      .ChapterPageSeparator = wdSeparatorHyphen
      .RestartNumberingAtSection = False
      .StartingNumber = 0
    End With
  End If
End Sub
Private Sub cmdPageNumbers1_Click()
  If KeyPressed(VK_CONTROL) Then
    Dim lng1 As Long
    Dim lng2 As Long
    Do
      With Selection.Sections(1).Headers(1).PageNumbers
        .NumberStyle = wdPageNumberStyleArabic
        .HeadingLevelForChapter = 0
        .IncludeChapterNumber = False
        .ChapterPageSeparator = wdSeparatorHyphen
        .RestartNumberingAtSection = True
        .StartingNumber = 1
      End With
      lng1 = Selection.Information(wdActiveEndSectionNumber)
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToNext, Count:=1, Name:=""
      lng2 = Selection.Information(wdActiveEndSectionNumber)
      If lng2 = lng1 Then Exit Do
    Loop
    Beep
  Else
    With Selection.Sections(1).Headers(1).PageNumbers
      .NumberStyle = wdPageNumberStyleArabic
      .HeadingLevelForChapter = 0
      .IncludeChapterNumber = False
      .ChapterPageSeparator = wdSeparatorHyphen
      .RestartNumberingAtSection = True
      .StartingNumber = 1
    End With
  End If
End Sub
Private Sub cmdPlotFromVisio1_Click()
  Call SaveAllOptionsHF
  Call PlotFromVisio("", Me.txtFileVisio)
  Beep
End Sub
Private Sub cmdPlotFromVisio2_Click()
  Call SaveAllOptionsHF
  Call PlotFromVisio("-", Me.txtFileVisio)
  Beep
End Sub
Private Sub cmdStoTitleText_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call InsertBwtBuildingBlock("BWT_STO_TitleText")
  oApp.Activate
End Sub
Private Sub cmdStoSpecialTableA_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call InsertBwtBuildingBlock("BWT_STO_AuxTableA")
  oApp.Activate
End Sub
Private Sub cmdStoTitleFrameAndText_Click()
  Call StoFrameSingle("", "BWT_STO_TitleFrameAndText")
End Sub
Private Sub cmdStoTitleFrame_Click()
  Call StoFrameSingle("", "BWT_STO_TitleFrame")
End Sub
Private Sub cmdStoFrame01_Click()
  Call StoFrameMultiple("BWT_STO_PageV1", "BWT_STO_PageH1")
End Sub
Private Sub cmdStoFrame02_Click()
  Call StoFrameSingle("-", "BWT_STO_PageH1")
End Sub
Private Sub cmdStoFrame03_Click()
  Call StoFrameMultiple("BWT_STO_PageV2", "BWT_STO_PageH2")
End Sub
Private Sub cmdStoFrame04_Click()
  Call StoFrameSingle("-", "BWT_STO_PageH2")
End Sub
Private Sub cmdStoRevisionPage_Click()
  Call StoFrameSingle("", "BWT_STO_PageRevision")
End Sub
Private Sub StoFrameSingle(sRotated As String, sBlock As String)
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  Call AddHeaderFooter8(sRotated, sBlock)
  oApp.Activate
End Sub
Private Sub StoFrameMultiple(sBlockV As String, sBlockH As String)
  Application.ScreenUpdating = False
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      If Selection.PageSetup.Orientation = wdOrientPortrait Then
        Call AddHeaderFooter8("", sBlockV)
      Else
        Call AddHeaderFooter8("-", sBlockH)
      End If
    Next k
    Beep
  Else
    Call AddHeaderFooter8("", sBlockV)
  End If
  oApp.Activate
End Sub
Private Sub cmdSX_Click()
  If ActiveDocument.Range(Selection.Range.Start, Selection.Range.Start).Information(wdActiveEndSectionNumber) = 1 Then
    Beep
    MsgBox "Невозможно вставить закладку, т.к. выделен первый раздел Word.": Exit Sub
  End If
  Dim sBookmark As String
  sBookmark = InputBox("Введите ""X"" для имени закладки ""sX"", которая будет наложена на ближайший предыдущий разрыв раздела.")
  If sBookmark = "" Then
    Exit Sub
  Else
    Call FindSectionInsertBookmark("s" & sBookmark)
  End If
End Sub
Private Sub CommandButton1_Click()
  Application.ScreenUpdating = False
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("f2a", "-", "2.104_Eng_F2a_02")
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_05_Click()
  Call SaveAllOptionsHF
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter4("BWT_BlankRSS_VizExeDir", True, False)
  oApp.Activate
End Sub
Private Sub optMargin1_Click()
  Me.optMargin01.Value = Me.optMargin1.Value
End Sub
Private Sub optMargin2_Click()
  Me.optMargin02.Value = Me.optMargin2.Value
End Sub
Private Sub optMargin3_Click()
  Me.optMargin03.Value = Me.optMargin3.Value
End Sub
Private Sub optMargin4_Click()
  Me.optMargin04.Value = Me.optMargin4.Value
End Sub
Private Sub optMargin5_Click()
  Me.optMargin05.Value = Me.optMargin5.Value
End Sub
Private Sub optMargin6_Click()
  Me.optMargin06.Value = Me.optMargin6.Value
End Sub
Private Sub optMargin01_Click()
  Me.optMargin1.Value = Me.optMargin01.Value
End Sub
Private Sub optMargin02_Click()
  Me.optMargin2.Value = Me.optMargin02.Value
End Sub
Private Sub optMargin03_Click()
  Me.optMargin3.Value = Me.optMargin03.Value
End Sub
Private Sub optMargin04_Click()
  Me.optMargin4.Value = Me.optMargin04.Value
End Sub
Private Sub optMargin05_Click()
  Me.optMargin5.Value = Me.optMargin05.Value
End Sub
Private Sub optMargin06_Click()
  Me.optMargin6.Value = Me.optMargin06.Value
End Sub
Private Sub sbBasicLegendTable_SpinDown()
    Call ChangeBasicLegendTable(-0.2, KeyPressed(VK_CONTROL))
End Sub
Private Sub sbBasicLegendTable_SpinUp()
  Call ChangeBasicLegendTable(0.2, KeyPressed(VK_CONTROL))
End Sub
Private Sub sbBasicLegendTableSDPS_SpinDown()
  Call ChangeBasicLegendTable(-0.2, KeyPressed(VK_CONTROL))
End Sub
Private Sub sbBasicLegendTableSDPS_SpinUp()
  Call ChangeBasicLegendTable(0.2, KeyPressed(VK_CONTROL))
End Sub
Private Sub sbBasicLegendTable2901_SpinDown()
  Call ChangeBasicLegendTable(-0.2, KeyPressed(VK_CONTROL))
End Sub
Private Sub sbBasicLegendTable2901_SpinUp()
  Call ChangeBasicLegendTable(0.2, KeyPressed(VK_CONTROL))
End Sub
Private Sub UserForm_Activate()
  nCor1 = 0.2
End Sub
Private Sub UserForm_Initialize()
  Set oApp = Application
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
  Call MemoryHeaderFooterDialogXY(False, Me.Left, Me.Top)
End Sub
Private Sub InsertBookmarkS(s As String)
Dim R As Range
Dim x1 As Long
  x1 = Selection.Range.Start
  Set R = ActiveDocument.Range(Start:=x1, End:=x1)
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  If Selection.Text = VBA.Chr(12) Then
    On Error Resume Next
    If ActiveDocument.Bookmarks.Exists(s) Then
      ActiveDocument.Bookmarks(s).Delete
    End If
    ActiveDocument.Bookmarks.Add Range:=Selection.Range, Name:=s
    If Err.Number > 0 Then
      MsgBox "Отмена! Имя закладки должно начинаться с буквы и не должно содержать пробелов."
    End If
    On Error GoTo 0
  Else
    MsgBox "Выделенный текст не является разрывом раздела. Отмена вставки закладки " & s & "."
  End If
  R.Select
End Sub
Private Sub AddF2( _
  sDocType As String, _
  sRotated As String, _
  sBuildingBlock1 As String, _
  sBuildingBlock2 As String, _
  sBuildingBlock3 As String, _
  Optional blnShiftPressed As Boolean)
  Application.ScreenUpdating = False
Dim sBuildingBlock As String
Dim bGF As Byte
  With Me
    If .optGostFrame1.Value Then
      sBuildingBlock = sBuildingBlock1
    ElseIf .optGostFrame2.Value Then
      sBuildingBlock = sBuildingBlock2
    ElseIf .optGostFrame3.Value Then
      sBuildingBlock = sBuildingBlock3
    End If
  End With
  Call AddHeaderFooter3(sDocType, sRotated, sBuildingBlock, blnShiftPressed)
  oApp.Activate
  Application.ScreenUpdating = True
End Sub
Private Sub AddF3( _
  sBuildingBlock1 As String, _
  sBuildingBlock2 As String, _
  sBuildingBlock3 As String, _
  sBuildingBlock4 As String)
  Application.ScreenUpdating = False
Dim sBuildingBlock As String
Dim bGF As Byte
  With Me
    If .optLines1.Value Then
      sBuildingBlock = sBuildingBlock1
    ElseIf .optLines2.Value Then
      sBuildingBlock = sBuildingBlock2
      Call SetPageMarginLRTBG(0.2, "a", "", 2.1, 0.6, 2.1 - 0.2, 3.1 - 0.2, 0)
      Call SetHFDistanseVtVbHtHb(0, 0, 0, 0)
    ElseIf .optLines3.Value Then
      sBuildingBlock = sBuildingBlock3
      Call SetPageMarginLRTBG(0.2, "a", "", 2.1, 0.6, 2.6 - 0.2, 3.1 - 0.2, 0)
      Call SetHFDistanseVtVbHtHb(0, 0, 0, 0)
    ElseIf .optLines4.Value Then
      sBuildingBlock = sBuildingBlock4
      Call SetPageMarginLRTBG(0.2, "a", "", 2.1, 0.6, 2.6 - 0.2, 3.1 - 0.2, 0)
      Call SetHFDistanseVtVbHtHb(0, 0, 0, 0)
    End If
  End With
  Call AddHeaderFooter7(sBuildingBlock)
  oApp.Activate
  Application.ScreenUpdating = True
End Sub
Private Sub AddF4( _
  sDocType As String, _
  sRotated As String, _
  sBuildingBlock1 As String, _
  sBuildingBlock2 As String)
  Application.ScreenUpdating = False
Dim sBuildingBlock As String
    If Me.chkInsertCopySPDS.Value Then
      sBuildingBlock = sBuildingBlock2
    Else
      sBuildingBlock = sBuildingBlock1
    End If
  Call AddHeaderFooter3(sDocType, sRotated, sBuildingBlock)
  oApp.Activate
  Application.ScreenUpdating = True
End Sub
Private Sub chkUseBookmarksSPDS_Click()
  If Me.chkUseBookmarksSPDS.Value = True Then
    Me.frameSPDS.Enabled = True
  Else
    Me.frameSPDS.Enabled = False
  End If
End Sub
Private Sub cmdAllHFUnset_Click()
Dim sec As Section
Dim hf As HeaderFooter
Dim rng As Range
  For Each sec In ActiveDocument.Sections
    For Each hf In sec.Headers
      hf.LinkToPrevious = False
    Next hf
    For Each hf In sec.Footers
      hf.LinkToPrevious = False
    Next hf
  Next sec
End Sub
Private Sub cmdBasicLegendTable1_Click()
  On Error Resume Next
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Delete
  On Error GoTo 0
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
Dim nLD As Single, nTD As Single
  Call DetermineBasicLegendCorrection(nLD, nTD)
  If Me.chkThinLineESKD.Value Then
    nn = "BWTn_"
  Else
    nn = "BWT_"
  End If
  If nLD = 0 And nTD = 0 Then
    If Me.chkDocpropertyESKD.Value Then
      Call InsertBwtBuildingBlock(nn & "2.104_F2_BI_a1")
    Else
      Call InsertBwtBuildingBlock(nn & "2.104_F2_BI_REF_a1")
    End If
    If Me.optGostFrame2.Value _
    Or Me.optGostFrame3.Value Then
      nTD = nTD - 0.3
    End If
  Else
    If Me.chkDocpropertyESKD.Value Then
      Call InsertBwtBuildingBlock(nn & "2.104_A3_F2_BL_DP_a1")
    Else
      Call InsertBwtBuildingBlock(nn & "2.104_A3_F2_BL_REF_a1")
    End If
  End If
  Call InsertFacsimileIntoBasicLegend
  Call BasicLegendTableF2Move(nLD, nTD, False, Me.chkThinLineESKD.Value)
  If Me.chkFacsimileNew Then
    Call InsertBBFromTemplate(Me.txtFacsimileName)
  End If
End Sub
Private Sub cmdBasicLegendTable2_Click()
  On Error Resume Next
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Delete
  On Error GoTo 0
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
Dim nLD As Single, nTD As Single
  Call DetermineBasicLegendCorrection(nLD, nTD)
  If Me.chkThinLineESKD.Value Then
    nn = "BWTn_"
  Else
    nn = "BWT_"
  End If
  If nLD = 0 And nTD = 0 Then
    If Me.chkDocpropertyESKD.Value Then
      Call InsertBwtBuildingBlock(nn & "2.104_F2_BI_b1")
    Else
      Call InsertBwtBuildingBlock(nn & "2.104_F2_BI_REF_b1")
    End If
    If Me.optGostFrame2.Value _
    Or Me.optGostFrame3.Value Then
      nTD = nTD - 0.3
    End If
  Else
    If Me.chkDocpropertyESKD.Value Then
      Call InsertBwtBuildingBlock(nn & "2.104_A3_F2_BL_DP_b1")
    Else
      Call InsertBwtBuildingBlock(nn & "2.104_A3_F2_BL_REF_b1")
    End If
  End If
  Call InsertFacsimileIntoBasicLegend
  Call BasicLegendTableF2Move(nLD, nTD, True, Me.chkThinLineESKD.Value)
  If Me.chkFacsimileNew Then
    Call InsertBBFromTemplate(Me.txtFacsimileName)
  End If
End Sub
Private Sub cmdBasicLegendTable3_Click()
  Call InsertBasicLegendTableF2a
End Sub
Private Sub cmdBasicLegendTable4_Click()
  Call InsertBasicLegendTableF2aRotated
End Sub
Private Sub cmdBasicLegendTableSDPS1_Click()
  On Error Resume Next
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Delete
  On Error GoTo 0
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  If Me.chkUseBookmarksSPDS.Value Then
    If Me.optSPDS1.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_a1")
    ElseIf Me.optSPDS2.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_a2")
    ElseIf Me.optSPDS3.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_a3")
    ElseIf Me.optSPDS4.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_a4")
    ElseIf Me.optSPDS5.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_a5")
    End If
  Else
    Call InsertBwtBuildingBlock("BWT_R21.1101_BI_PZ_a")
  End If
Dim nLD As Single, nTD As Single
  Call InsertFacsimileIntoBasicLegend
  Call DetermineBasicLegendCorrection(nLD, nTD)
  Call BasicLegendTableSPDSMove(nLD, nTD, False)
  If Me.chkFacsimileNew Then
    Call InsertBBFromTemplate(Me.txtFacsimileName)
  End If
End Sub
Private Sub cmdBasicLegendTableSDPS2_Click()
  On Error Resume Next
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Delete
  On Error GoTo 0
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  If Me.chkUseBookmarksSPDS.Value Then
    If Me.optSPDS1.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_b1")
    ElseIf Me.optSPDS2.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_b2")
    ElseIf Me.optSPDS3.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_b3")
    ElseIf Me.optSPDS4.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_b4")
    ElseIf Me.optSPDS5.Value Then
      Call InsertBwtBuildingBlock("BWT_R21.1101_BI_main_b5")
    End If
  Else
    Call InsertBwtBuildingBlock("BWT_R21.1101_BI_PZ_b")
  End If
Dim nLD As Single, nTD As Single
  Call InsertFacsimileIntoBasicLegend
  Call DetermineBasicLegendCorrection(nLD, nTD)
  Call BasicLegendTableSPDSMove(nLD, nTD, True)
  If Me.chkFacsimileNew Then
    Call InsertBBFromTemplate(Me.txtFacsimileName)
  End If
End Sub
Private Sub cmdBlankRSS_01_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter4("BWT_BlankRSS_02", True, False)
  Call AddHeaderFooter4("BWT_BlankRSS_CoverVisa")
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_02_Click()
  Call SaveAllOptionsHF
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter4("BWT_BlankRSS_02", True, False)
  oApp.Activate
End Sub
Private Sub cmdBlankRSS_03_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter4("BWT_BlankRSS_02", True, False)
  Call AddHeaderFooter4("BWT_BlankRSS_CoverVisa")
  Call AddHeaderFooter4("BWT_BlankRSS_CoverRSS")
End Sub
Private Sub cmdBlankRSS_04_Click()
  Call SaveAllOptionsHF
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter4("BWT_BlankRSS_VizGenDir", True, False)
  oApp.Activate
End Sub
Private Sub cmdCancel_Click()
  Unload Me
End Sub
Private Sub cmdCurrentHFUnset_Click()
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  oApp.Activate
End Sub
Private Sub cmdDeleteAllHeadersFooters_Click()
  Call DeleteAllHeadersFooters
  oApp.Activate
End Sub
Private Sub cmdDeleteCurrentHeadersFooters_Click()
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(True)
  Call DeleteCurrentHeadersFooters
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  Call DeleteCurrentHeadersFooters
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  oApp.Activate
End Sub
Private Sub cmdESPDTableRevision_Click()
  Call InsertBwtBuildingBlock("BWT_ESPD_TableRevision")
End Sub
Private Sub cmdGF_SPDS_F5_F6_01_Click()
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF4("spds6", "", "BWT_R21.1101_F6_01", "BWT_R21.1101_CopyF6_01")
  Call AddF4("spds5", "", "BWT_R21.1101_F5_01", "BWT_R21.1101_CopyF5_01")
  oApp.Activate
End Sub
Private Sub cmdGF_SPDS_F5_F6_02_Click()
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF4("spds6", "", "BWT_R21.1101_F6_01", "BWT_R21.1101_CopyF6_01")
  Call AddF4("spds5", "", "BWT_R21.1101_F5_02", "BWT_R21.1101_CopyF5_02")
  oApp.Activate
End Sub
Private Sub cmdGF_SPDS_F6_01_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddF4("spds6", "", "BWT_R21.1101_F6_01", "BWT_R21.1101_CopyF6_01")
        Case "A4h"
          Call AddF4("spds6", "-", "BWT_R21.1101_F6_02", "BWT_R21.1101_CopyF6_02")
        Case "A3h"
          MsgBox "Горизонтальный А3 форма 6. Нет такой формы в ГСТ."
        Case "A3v"
          MsgBox "Вертикальный А3 форма 6. Нет такой формы в ГСТ."
      End Select
    Next k
    Beep
  Else
    Call AddF4("spds6", "", "BWT_R21.1101_F6_01", "BWT_R21.1101_CopyF6_01")
  End If
  oApp.Activate
End Sub
Private Sub cmdGF_SPDS_F6_02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF4("spds6", "-", "BWT_R21.1101_F6_02", "BWT_R21.1101_CopyF6_02")
  oApp.Activate
End Sub
Private Sub cmdGostFrameF2_01_Click()
  Call AddF2("f2", "", "BWT_2.104_F2_01", "BWT_2.104_NoCopy_F2_01", "BWT_2.104_Student_F2_01")
End Sub
Private Sub cmdGostFrameF2_02_Click()
  Call AddF2("f2", "", "BWT_2.104_F2_02", "BWT_2.104_NoCopy_F2_02", "BWT_2.104_Student_F2_01")
End Sub
Private Sub cmdGostFrameF2_03_Click()
  Call AddF2("f2", "", "BWT_2.104_F2_03", "BWT_2.104_NoCopy_F2_03", "BWT_2.104_Student_F2_01")
End Sub
Private Sub cmdGostFrameF2_04_Click()
  Call AddF2("f2", "", "BWT_2.104_F2_04", "BWT_2.104_NoCopy_F2_04", "BWT_2.104_Student_F2_01")
End Sub
Private Sub cmdGostFrameF2a_01_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Dim blnShiftPressed As Boolean
  If KeyPressed(VK_SHIFT) Then
    blnShiftPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddF2("f2a", "", "2.104_F2a_01", "2.104_NoCopy_F2a_01", "2.104_Student_F2a_01", blnShiftPressed)
        Case "A4h"
          Call AddF2("f2a", "-", "2.104_F2a_02", "2.104_NoCopy_F2a_02", "2.104_Student_F2a_02", blnShiftPressed)
        Case "A3h"
          Call AddHeaderFooter3("a3 f2ah", "", "2.104_A3_F2ah", blnShiftPressed)
        Case "A3v"
          Call AddHeaderFooter3("a3 f2ar", "-", "2.104_A3_F2ar", blnShiftPressed)
      End Select
    Next k
    Beep
  Else
    Call AddF2("f2a", "", "2.104_F2a_01", "2.104_NoCopy_F2a_01", "2.104_Student_F2a_01", blnShiftPressed)
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameF2a_02_Click()
  Call SaveAllOptionsHF
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF2("f2a", "-", "2.104_F2a_02", "2.104_NoCopy_F2a_02", "2.104_Student_F2a_02")
  oApp.Activate
End Sub
Private Sub cmdGostFrameG2_01_Click()
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
Dim sDocType As String
  If Me.chk2bESKD = True Then
    sDocType = "f2b"
    Call AddF2(sDocType, "", "2.104_F2b_01", "2.104_Student_F2b_01", "2.104_Student_F2b_01")
    Call AddF2("f2", "", "2.104_EmptyFrame_01", "2.104_EmptyNoCopy01", "2.104_EmptyStudent")
    oApp.Activate
    Exit Sub
  End If
  Call AddF2("f2a", "", "2.104_F2a_01", "2.104_NoCopy_F2a_01", "2.104_Student_F2a_01")
  Call AddF3("", "2.106_F1_31", "2.106_F4_30", "2.106_F8_30")
  Call AddF2("f2", "", "2.104_EmptyFrame_01", "2.104_EmptyNoCopy01", "2.104_EmptyStudent")
  If Me.chkMinusLine = True Then
    Call AddF3("", "2.106_F1_24", "2.106_F4_24", "2.106_F8_24")
  Else
    Call AddF3("", "2.106_F1_27", "2.106_F4_27", "2.106_F8_27")
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameG2_02_Click()
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
Dim sDocType As String
  If Me.chk2bESKD = True Then
    sDocType = "f2b"
    Call AddF2(sDocType, "", "2.104_F2b_01", "2.104_Student_F2b_01", "2.104_Student_F2b_01")
    Call AddF2("f2", "", "2.104_EmptyFrame_02", "2.104_EmptyNoCopy02", "2.104_EmptyStudent")
    oApp.Activate
    Exit Sub
  End If
  Call AddF2("f2a", "", "2.104_F2a_01", "2.104_NoCopy_F2a_01", "2.104_Student_F2a_01")
  Call AddF3("", "2.106_F1_31", "2.106_F4_30", "2.106_F8_30")
  Call AddF2("f2", "", "2.104_EmptyFrame_02", "2.104_EmptyNoCopy02", "2.104_EmptyStudent")
  If Me.chkMinusLine = True Then
    Call AddF3("", "2.106_F1_24", "2.106_F4_24", "2.106_F8_24")
  Else
    Call AddF3("", "2.106_F1_27", "2.106_F4_27", "2.106_F8_27")
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameG2_03_Click()
  Call AddF2("f2a", "-", "BWT_2.104_EmptyFrame_03", "BWT_2.104_NoCopy_EmptyFrame", "BWT_2.104_Student_EmptyFrame")
End Sub
Private Sub cmdGostFrameProgram_01_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value)
        Case "A4h"
          Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value)
        Case "A3h"
          Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value, False, "A3h")
        Case "A3v"
          Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value, False, "A3r")
      End Select
    Next k
    Beep
  Else
    Call AddHeaderFooter6("program", "", Me.chkDocpropertyESPD.Value)
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameProgram_02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter6("program", "-", Me.chkDocpropertyESPD.Value)
  oApp.Activate
End Sub
Private Sub cmdGostFrameReport_01_Click()
  Call AddHeaderFooter3("report", "", "")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReport_02_Click()
  Call AddHeaderFooter3("report", "-", "BWT_Report_20mm")
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportRSS_01_Click()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Call SaveAllOptionsHF
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Call InvokeStampDataDialog(True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  If iFirst = iLast Then
    iLast = ActiveDocument.Sections.Last.Index
  Else
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim sPageSetup As String
    For k = iFirst To iLast
      Selection.GoTo What:=wdGoToSection, Which:=wdGoToAbsolute, Count:=k
      Call DetermineA3(k, sPageSetup)
      Select Case sPageSetup
        Case "A4v"
          Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value)
        Case "A4h"
          Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value)
        Case "A3h"
          Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value, False, "A3h")
        Case "A3v"
          Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value, False, "A3r")
      End Select
    Next k
    Beep
  Else
    Call AddHeaderFooter6("report", "", Me.chkDocpropertyESPD.Value)
  End If
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportRSS_02_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter6("report", "-", Me.chkDocpropertyESPD.Value)
  oApp.Activate
End Sub
Private Sub cmdGostFrameReportRSS_Title_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  If Me.chkThinLineESPD.Value Then
    nn = "BWTn_"
  Else
    nn = "BWT_"
  End If
  If frmBwtHeaderFooterDialog.chkInsertStamp = True Then
    Call AddHeaderFooter4("BWT_Trademark_Title", True, False, nn & "Title_01")
  Else
    Call AddHeaderFooter4("BWT_Trademark_Title", True, False)
  End If
  Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With ActiveDocument.Sections(lng1).PageSetup
    .TopMargin = CentimetersToPoints(2)
    .BottomMargin = CentimetersToPoints(0.7)
  End With
  With Selection.PageSetup
    .HeaderDistance = CentimetersToPoints(0.7)
    .FooterDistance = CentimetersToPoints(0.7)
  End With
  oApp.Activate
End Sub
Private Sub cmdGostFrameSS_F_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("stud", "", "2.104_EmptyStudent")
  oApp.Activate
End Sub
Private Sub cmdGostFrameSS_F2_Click()
  Call AddHeaderFooter3("f2", "", "BWT_2.104_SS_F2")
  oApp.Activate
End Sub
Private Sub cmdGostFrameSS_F2a_Click()
  Call AddHeaderFooter3("f2a", "", "BWT_2.104_SS_F2a")
  oApp.Activate
End Sub
Private Sub cmdGostFrameSS_F2ar_Click()
  Call AddHeaderFooter3("f2a", "-", "BWT_2.104_SS_F2ar")
  oApp.Activate
End Sub
Private Sub cmdGostFrameSS_NoFrame_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("stud", "", "BWT_2.104_SS_NoFrame")
  oApp.Activate
End Sub
Private Sub cmdGostFrameTitle01_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("title_ESPD", "", "Title_01")
  oApp.Activate
End Sub
Private Sub cmdGostFrameTitle02_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("stud", "", "Title_02")
  oApp.Activate
End Sub
Private Sub cmdGostFrameTitle03_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF2("title", "", "Title_03", "2.104_TitleNoCopy01", "Title_02")
  oApp.Activate
End Sub
Private Sub cmdGostFrameTitle04_Click()
  Call SaveAllOptionsHF
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddF2("title", "", "Title_04", "2.104_TitleNoCopy02", "Title_02")
  oApp.Activate
End Sub
Private Sub cmdGoToFirstSection_Click()
  Selection.GoTo What:=wdGoToSection, Which:=wdGoToFirst, Count:=1, Name:=""
  If frmBwtHeaderFooterDialog.chkGoToHF = True Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  oApp.Activate
End Sub
Private Sub cmdGoToLastSection_Click()
  Selection.GoTo What:=wdGoToSection, Which:=wdGoToLast, Count:=1, Name:=""
  If frmBwtHeaderFooterDialog.chkGoToHF = True Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  oApp.Activate
End Sub
Private Sub cmdGoToNextSection_Click()
  Selection.GoTo What:=wdGoToSection, Which:=wdGoToNext, Count:=1, Name:=""
  If frmBwtHeaderFooterDialog.chkGoToHF = True Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  oApp.Activate
End Sub
Private Sub cmdGoToPreviousSection_Click()
  Selection.GoTo What:=wdGoToSection, Which:=wdGoToPrevious, Count:=1, Name:=""
  If frmBwtHeaderFooterDialog.chkGoToHF = True Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  oApp.Activate
End Sub
Private Sub cmdHFLinkToPreviousSet_Click()
  Call SetHFLinkToPrevious(True, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  oApp.Activate
End Sub
Private Sub cmdHFShapesGroup_Click()
  Call GroupHFShapes(True)
  oApp.Activate
End Sub
Private Sub cmdHFShapesUngroup_Click()
  Call GroupHFShapes(False)
  oApp.Activate
End Sub
Private Sub cmdInsertSectionBrake1_Click()
  Call BwtInsertSectionBrake(1)
  oApp.Activate
End Sub
Private Sub cmdInsertSectionBrake2_Click()
  Call BwtInsertSectionBrake(2)
  oApp.Activate
End Sub
Sub BwtInsertSectionBrake(n As Integer)
Dim lngPageNumber
  lngPageNumber = Selection.Information(wdActiveEndPageNumber)
Dim rAnchor As Range
Dim blnMainTextStory
  blnMainTextStory = False
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse
      blnMainTextStory = True
    End If
  End If
  If blnMainTextStory = False Then
    MsgBox "Выделение должно быть в основном теле документа! Переход..."
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
    Exit Sub
  End If
  Selection.InsertBreak Type:=wdSectionBreakNextPage
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  If n = 2 Then
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.InsertBreak Type:=wdSectionBreakNextPage
    Call SetHFLinkToPrevious(False, True, True)
    Call SetHFDifferentFirstPage(False)
    Call SetHFOddAndEvenPages(False)
    Selection.MoveLeft Unit:=wdCharacter, Count:=3
  End If
End Sub
Public Sub SaveAllOptionsHF()
  Call CreateDocPropertiesHeaderFooter
  Call ReopenStampDataDialog
Dim bGF As Byte
  With Me
    If .optGostFrame1.Value Then
      bGF = 1
    ElseIf .optGostFrame2.Value Then
      bGF = 2
    ElseIf .optGostFrame3.Value Then
      bGF = 3
    End If
  End With
  Call DefineWordVariable(False, wv_GostFrame, g_bDefaultGostFrame, bGF)
Dim bM As Byte
  With Me
    If .optMargin1.Value Then
      bM = 1
    ElseIf .optMargin2.Value Then
      bM = 2
    ElseIf .optMargin3.Value Then
      bM = 3
    ElseIf .optMargin4.Value Then
      bM = 4
    ElseIf .optMargin5.Value Then
      bM = 5
    ElseIf .optMargin6.Value Then
      bM = 6
    End If
  End With
  Call DefineWordVariable(False, wv_Margin, g_bDefaultMargin, bM)
Dim bl As Byte
  With Me
    If .optLines1.Value Then
      bl = 1
    ElseIf .optLines2.Value Then
      bl = 2
    ElseIf .optLines3.Value Then
      bl = 3
    ElseIf .optLines4.Value Then
      bl = 4
    End If
  End With
  Call DefineWordVariable(False, wv_GFLines, g_bDefaultGFLines, bl)
Dim bSPDS As Byte
  With Me
    If .optSPDS1.Value Then
      bSPDS = 1
    ElseIf .optSPDS2.Value Then
      bSPDS = 2
    ElseIf .optSPDS3.Value Then
      bSPDS = 3
    ElseIf .optSPDS4.Value Then
      bSPDS = 4
    ElseIf .optSPDS5.Value Then
      bSPDS = 5
    End If
  End With
  Call DefineWordVariable(False, wv_SPDS, g_bDefaultSPDS, bSPDS)
  Call DefineWordVariable(False, wv_InsertDecNumber, g_blnDefaultInsertDecNumber, Me.chkInsertDecNumber)
  Call DefineWordVariable(False, wv_InsertLabelRSS, g_blnDefaultInsertLabelRSS, Me.chkInsertLabelRSS)
  Call DefineWordVariable(False, wv_InsertAccountNumber, g_blnDefaultInsertAccountNumber, Me.chkInsertAccountNumber)
  Call DefineWordVariable(False, wv_StudentForm, g_blnDefaultStudentForm, Me.chkStudentForm)
  Call DefineWordVariable(False, wv_LargeMargins, g_blnDefaultLargeMargins, Me.chkLargeMargins)
  Call DefineWordVariable(False, wv_Frame, g_blnDefaultFrame, Me.chkFrame)
  Call DefineWordVariable(False, wv_MinusLine, g_blnDefaultMinusLine, Me.chkMinusLine)
  Call DefineWordVariable(False, wv_DocpropertyESKD, g_blnDefaultDocpropertyESKD, Me.chkDocpropertyESKD)
  Call DefineWordVariable(False, wv_2bESKD, g_blnDefault2bESKD, Me.chk2bESKD)
  Call DefineWordVariable(False, wv_ThinLineESPD, g_blnDefaultThinLineESPD, Me.chkThinLineESPD)
  Call DefineWordVariable(False, wv_ThinLineESKD, g_blnDefaultThinLineESKD, Me.chkThinLineESKD)
  Call DefineWordVariable(False, wv_DocpropertyESPD, g_blnDefaultDocpropertyESPD, Me.chkDocpropertyESPD)
  Call DefineWordVariable(False, wv_InsertStamp, g_blnDefaultInsertStamp, Me.chkInsertStamp)
  Call DefineWordVariable(False, wv_GoToHF, g_blnDefaultGoToHF, Me.chkGoToHF)
  Call DefineWordVariable(False, wv_MultiPageK, g_blnDefaultMultiPageK, Me.MultiPageK.Value)
  Call DefineWordVariable(False, wv_InsertUpperPage, g_blnDefaultInsertUpperPage, Me.chkInsertUpperPage)
  Call DefineWordVariable(False, wv_InsertCopySPDS, g_blnDefaultInsertCopySPDS, Me.chkInsertCopySPDS)
  Call DefineWordVariable(False, wv_InsertDocproperty, g_blnDefaultInsertDocproperty, Me.chkInsertDocproperty)
  Call DefineWordVariable(False, wv_UseBookmarksSPDS, g_blnDefaultUseBookmarksSPDS, Me.chkUseBookmarksSPDS)
  Call DefineWordVariable(False, wv_Filename, g_blnDefaultFilename, Me.chkFilename)
  Call DefineWordVariable(False, wv_FileWithBB, g_sDefaultFileWithBB, Me.txtFileWithBB.Text)
  Call DefineWordVariable(False, wv_FacsimileName, g_sDefaultFacsimileName, Me.txtFacsimileName.Text)
  Call DefineWordVariable(False, wv_FileWithF, g_sDefaultFileWithF, Me.txtFileWithF.Text)
  Call DefineWordVariable(False, wv_FileVisio, g_sDefaultFileVisio, Me.txtFileVisio.Text)
  Call DefineWordVariable(False, wv_FacsimileNew, g_blnDefaultFacsimileNew, Me.chkFacsimileNew)
  Call DefineWordVariable(False, wv_InsertInMainTextStory, g_blnDefaultInsertInMainTextStory, Me.chkInsertInMainTextStory)
End Sub
Private Sub cmdOK_Click()
  Call SaveAllOptionsHF
  Unload Me
  Call ReopenStampDataDialog
End Sub
Private Sub cmdReset_Click()
  Call DefineOptionVariablesHFDialog
  On Error Resume Next
  ActiveDocument.Variables.Item(wv_GostFrame).Delete
  ActiveDocument.Variables.Item(wv_GFLines).Delete
  ActiveDocument.Variables.Item(wv_Margin).Delete
  ActiveDocument.Variables.Item(wv_InsertDecNumber).Delete
  ActiveDocument.Variables.Item(wv_InsertLabelRSS).Delete
  ActiveDocument.Variables.Item(wv_InsertAccountNumber).Delete
  ActiveDocument.Variables.Item(wv_StudentForm).Delete
  ActiveDocument.Variables.Item(wv_LargeMargins).Delete
  ActiveDocument.Variables.Item(wv_Frame).Delete
  ActiveDocument.Variables.Item(wv_MinusLine).Delete
  ActiveDocument.Variables.Item(wv_DocpropertyESKD).Delete
  ActiveDocument.Variables.Item(wv_2bESKD).Delete
  ActiveDocument.Variables.Item(wv_ThinLineESPD).Delete
  ActiveDocument.Variables.Item(wv_ThinLineESKD).Delete
  ActiveDocument.Variables.Item(wv_DocpropertyESPD).Delete
  ActiveDocument.Variables.Item(wv_InsertStamp).Delete
  ActiveDocument.Variables.Item(wv_GoToHF).Delete
  ActiveDocument.Variables.Item(wv_MultiPageK).Delete
  ActiveDocument.Variables.Item(wv_InsertUpperPage).Delete
  ActiveDocument.Variables.Item(wv_InsertCopySPDS).Delete
  ActiveDocument.Variables.Item(wv_InsertDocproperty).Delete
  ActiveDocument.Variables.Item(wv_UseBookmarksSPDS).Delete
  ActiveDocument.Variables.Item(wv_Filename).Delete
  ActiveDocument.Variables.Item(wv_SPDS).Delete
  ActiveDocument.Variables.Item(wv_FileWithBB).Delete
  ActiveDocument.Variables.Item(wv_FacsimileName).Delete
  ActiveDocument.Variables.Item(wv_FileWithF).Delete
  ActiveDocument.Variables.Item(wv_FileVisio).Delete
  ActiveDocument.Variables.Item(wv_FacsimileNew).Delete
  ActiveDocument.Variables.Item(wv_InsertInMainTextStory).Delete
  On Error GoTo 0
  Unload Me
  Call InvokeHeaderFooterDialog
End Sub
Private Sub cmdGost2106Form_Click()
  With Me
    If .optLines1.Value Then
      MsgBox "Измените положение переключателя!"
    ElseIf .optLines2.Value Then
      Call InsertTableInvGost2106_F1(nCor1)
    ElseIf .optLines3.Value Then
      Call InsertTableInvGost2106_F4(nCor1)
    ElseIf .optLines4.Value Then
      Call InsertTableInvGost2106_F8(nCor1)
    End If
  End With
  oApp.Activate
End Sub
Private Sub cmdRevisionTable01_Click()
  Call InsertBwtBuildingBlock("BWT_2.503-2013_Revision_Table_01")
End Sub
Private Sub cmdRevisionTable02_Click()
  Call InsertBwtBuildingBlock("BWT_2.503-2013_Revision_Table_02")
End Sub
Private Sub cmdS1_Click()
  Call FindSectionInsertBookmark("s1")
End Sub
Private Sub cmdS2_Click()
  Call FindSectionInsertBookmark("s2")
End Sub
Private Sub cmdS3_Click()
  Call FindSectionInsertBookmark("s3")
End Sub
Private Sub cmdS4_Click()
  Call FindSectionInsertBookmark("s4")
End Sub
Private Sub cmdS5_Click()
  Call FindSectionInsertBookmark("s5")
End Sub
Private Sub cmdS6_Click()
  Call FindSectionInsertBookmark("s6")
End Sub
Private Sub cmdS7_Click()
  Call FindSectionInsertBookmark("s7")
End Sub
Private Sub cmdS8_Click()
  Call FindSectionInsertBookmark("s8")
End Sub
Private Sub cmdS9_Click()
  Call FindSectionInsertBookmark("s9")
End Sub
Private Sub cmdInsertBookmarkX_Click()
  If ActiveDocument.Range(Selection.Range.Start, Selection.Range.Start).Information(wdActiveEndSectionNumber) = 1 Then
    Beep
    MsgBox "Невозможно вставить закладку, т.к. выделен первый раздел Word.": Exit Sub
  End If
  Dim sBookmark As String
  sBookmark = InputBox("Введите имя закладки, которая будет наложена на ближайший предыдущий разрыв раздела.")
  If sBookmark = "" Then
    Exit Sub
  Else
    Call FindSectionInsertBookmark(sBookmark)
  End If
End Sub
Private Sub cmdSPDSF11_01_Click()
  Call InsertBwtBuildingBlock("BWT_R21.1101_F11_01")
End Sub
Private Sub cmdSPDSRevisionTable01_Click()
  Call InsertBwtBuildingBlock("BWT_R_21.1101-2013_RevTable_01")
End Sub
Private Sub cmdSPDSTitle01_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  Call InvokeStampDataDialog(True)
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("title_SPDS", "", "BWT_R_21.1101-2013_Title_01")
  oApp.Activate
End Sub
Private Sub cmdSPDSTitle02_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("title_SPDS", "", "BWT_R_21.1101-2013_Title_02")
  oApp.Activate
End Sub
Private Sub cmdSPDSTitle03_Click()
  Call SaveAllOptionsHF
  Application.ScreenUpdating = False
  g_lngSectionNum = Selection.Information(wdActiveEndSectionNumber)
  Call AddHeaderFooter3("title_SPDS", "", "BWT_R_21.1101-2013_Title_03")
  oApp.Activate
End Sub
Private Sub cmdV_Click()
  Call ChangePageOrientation("report", "")
End Sub
Private Sub cmdH_Click()
  Call ChangePageOrientation("report", "-")
End Sub
Private Sub MultiPageK_Click(ByVal Index As Long)
  Call DefineWordVariable(False, wv_MultiPageK, g_blnDefaultMultiPageK, Me.MultiPageK.Value)
End Sub
