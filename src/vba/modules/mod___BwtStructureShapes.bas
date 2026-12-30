Attribute VB_Name = "mod___BwtStructureShapes"
' Назначение — Построение форм листов, рамок и колонтитулов из стандартных блоков.
' Вход — Текущий раздел Word, формат и ориентация листа, вид формы и имя стандартного блока.
' Обработка — Определяет параметры страницы, вставляет блоки, таблицы и рамки, настраивает
'   колонтитулы и обслуживает диалог их выбора.
' Выход — В документе появляются выбранная форма листа, таблица или заполненный колонтитул.
Option Explicit
Option Private Module
Public g_lngSectionNum As Long
Sub ChangeBasicLegendTable(nD As Single, Optional blnMoveOnly As Boolean)
Application.ScreenUpdating = False
Dim nH1 As Single, nH2 As Single, nH3 As Single, nVP As Single
Dim nMove As Single
  If Selection.Information(wdWithInTable) = False Then
    Exit Sub
  End If
  If blnMoveOnly Then
    If nD > 0 Then nMove = 0.2 Else nMove = -0.2
    With Selection.Tables(1)
      nVP = .Rows.VerticalPosition
      .Rows.VerticalPosition = nVP - nMove
    End With
    Exit Sub
  End If
  nD = CentimetersToPoints(nD)
  With Selection.Tables(1)
    nH1 = .Cell(1, 1).Height
    nH2 = .Cell(1, 2).Height
    nH3 = .Cell(1, 3).Height
    If (nD > 0 And nH1 <= CentimetersToPoints(0.8)) _
    Or (nD < 0 And nH1 >= CentimetersToPoints(0.25)) Then
      nVP = .Rows.VerticalPosition
      .Rows.VerticalPosition = nVP - nD
      .Cell(1, 1).Height = nH1 + nD
      .Cell(1, 2).Height = nH2 + nD
      .Cell(1, 3).Height = nH3 + nD
    End If
  End With
End Sub
Public Sub InsertBwtBuildingBlock(sName As String)
Dim sStartUp As String, s As String
  sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
Dim oTmp As Template
    On Error Resume Next
    For Each oTmp In Templates
      s = sStartUp & "\" & oTmp
      Application.Templates(s).BuildingBlockEntries(sName).Insert _
        Where:=Selection.Range, RichText:=True
      If Err.Number = 0 Then
        Exit Sub
      Else
        Err.Number = 0
      End If
    Next oTmp
    On Error GoTo 0
End Sub
Sub TestInsertTableForHF()
  Call DefineStylesP
  Call InsertTableForHF(1, 16.5, 0.5, 3, "PAGE", g_strStyleHF, "")
End Sub
Sub InsertTableForHF( _
  nWidth As Single, _
  nHeigth As Single, _
  nLeft As Single, _
  nTop As Single, _
  sFieldCode As String, _
  sStyleName As String, _
  Optional sAccountNumber, _
  Optional sPage)
Dim B As Boolean
Dim b2 As Boolean
  If Not IsMissing(sAccountNumber) Then
    If sAccountNumber = True Then
      B = True
    Else
      B = False
    End If
  End If
  If Not IsMissing(sPage) Then
    If sPage = True Then
      b2 = True
    Else
      b2 = False
    End If
  End If
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=1, _
    NumColumns:=1, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Select
    Selection.Orientation = wdTextOrientationVertical
    On Error Resume Next
    Call ApplyBwtStyle(g_strStyleHF)
    Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
    On Error GoTo 0
  End With
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(nLeft)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(nTop)
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection.Tables(1)
    .Columns(1).PreferredWidth = CentimetersToPoints(nWidth)
    .Rows(1).Height = CentimetersToPoints(nHeigth)
  End With
  With Selection.Tables(1)
    .Borders(wdBorderTop) = wdLineStyleNone
    .Borders(wdBorderLeft) = wdLineStyleNone
    .Borders(wdBorderBottom) = wdLineStyleNone
    .Borders(wdBorderRight) = wdLineStyleNone
  End With
  With Selection.Tables(1)
    .Cell(1, 1).Select
    If sStyleName <> "" Then
      If sStyleName = g_strStyleBwtHeaderA4v Then
        Call ApplyBwtStyle(g_strStyleHF)
        Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
      Else
        Call ApplyBwtStyle(sStyleName)
      End If
    End If
    If sFieldCode <> "" Then
      If B Then
        Selection.TypeText Text:=vbTab
      End If
      Call InsertField(sFieldCode)
      Call BwtFontReset
      If B Then
        Selection.TypeText Text:=vbTab
        Selection.TypeText Text:="Уч. № "
        Call InsertField("REF " & "BWT_account_number" & " \h  \* MERGEFORMAT")
        Call BwtFontReset
      End If
      If b2 Then
        Selection.TypeParagraph
        Call InsertField("PAGE")
        Call BwtFontReset
      End If
    End If
  End With
End Sub
Sub InvokeHeaderFooterDialog()
  If frmBwtHeaderFooterDialog.visible Then
    Call MemoryHeaderFooterDialogXY(False, frmBwtHeaderFooterDialog.Left, frmBwtHeaderFooterDialog.Top)
    Call frmBwtHeaderFooterDialog.SaveAllOptionsHF
    Unload frmBwtHeaderFooterDialog
  End If
  Call DefineOptionVariablesHFDialog
  Dim bGF As Byte
    Call DefineWordVariable(True, wv_GostFrame, g_bDefaultGostFrame, bGF)
    With frmBwtHeaderFooterDialog
      Select Case bGF
        Case 1
          .optGostFrame1.Value = True
        Case 2
          .optGostFrame2.Value = True
        Case 3
          .optGostFrame3.Value = True
      End Select
    End With
  Dim bM As Byte
    Call DefineWordVariable(True, wv_Margin, g_bDefaultMargin, bM)
    With frmBwtHeaderFooterDialog
      Select Case bM
        Case 1
          .optMargin1.Value = True
        Case 2
          .optMargin2.Value = True
        Case 3
          .optMargin3.Value = True
        Case 4
          .optMargin4.Value = True
        Case 5
          .optMargin5.Value = True
        Case 6
          .optMargin6.Value = True
      End Select
    End With
  Dim bl As Byte
    Call DefineWordVariable(True, wv_GFLines, g_bDefaultGFLines, bl)
    With frmBwtHeaderFooterDialog
      Select Case bl
        Case 1
          .optLines1.Value = True
        Case 2
          .optLines2.Value = True
        Case 3
          .optLines3.Value = True
        Case 4
          .optLines4.Value = True
      End Select
    End With
 Dim bSPDS As Byte
    Call DefineWordVariable(True, wv_SPDS, g_bDefaultSPDS, bSPDS)
    With frmBwtHeaderFooterDialog
      Select Case bSPDS
        Case 1
          .optSPDS1.Value = True
        Case 2
          .optSPDS2.Value = True
        Case 3
          .optSPDS3.Value = True
        Case 4
          .optSPDS4.Value = True
        Case 5
          .optSPDS5.Value = True
      End Select
    End With
  Dim blnIDN As Variant
    Call DefineWordVariable(True, wv_InsertDecNumber, g_blnDefaultInsertDecNumber, blnIDN)
    If blnIDN = "-1" Then blnIDN = True
    frmBwtHeaderFooterDialog.chkInsertDecNumber = blnIDN
  Dim blnLRSS As Variant
    Call DefineWordVariable(True, wv_InsertLabelRSS, g_blnDefaultInsertLabelRSS, blnLRSS)
    If blnLRSS = "-1" Then blnLRSS = True
    frmBwtHeaderFooterDialog.chkInsertLabelRSS = blnLRSS
  Dim blnIAN As Variant
    Call DefineWordVariable(True, wv_InsertAccountNumber, g_blnDefaultInsertAccountNumber, blnIAN)
    If blnIAN = "-1" Then blnIAN = True
    frmBwtHeaderFooterDialog.chkInsertAccountNumber = blnIAN
  Dim blnSF As Variant
    Call DefineWordVariable(True, wv_StudentForm, g_blnDefaultStudentForm, blnSF)
    If blnSF = "-1" Then blnSF = True
    frmBwtHeaderFooterDialog.chkStudentForm = blnSF
  Dim blnLM As Variant
    Call DefineWordVariable(True, wv_LargeMargins, g_blnDefaultLargeMargins, blnLM)
    If blnLM = "-1" Then blnLM = True
    frmBwtHeaderFooterDialog.chkLargeMargins = blnLM
  Dim blnFrame As Variant
    Call DefineWordVariable(True, wv_Frame, g_blnDefaultFrame, blnFrame)
    If blnFrame = "-1" Then blnFrame = True
    frmBwtHeaderFooterDialog.chkFrame = blnFrame
  Dim blnML As Variant
    Call DefineWordVariable(True, wv_MinusLine, g_blnDefaultMinusLine, blnML)
    If blnML = "-1" Then blnML = True
    frmBwtHeaderFooterDialog.chkMinusLine = blnML
  Dim blnDPESKD As Variant
    Call DefineWordVariable(True, wv_DocpropertyESKD, g_blnDefaultDocpropertyESKD, blnDPESKD)
    If blnDPESKD = "-1" Then blnDPESKD = True
    frmBwtHeaderFooterDialog.chkDocpropertyESKD = blnDPESKD
  Dim bln2bESKD As Variant
    Call DefineWordVariable(True, wv_2bESKD, g_blnDefault2bESKD, bln2bESKD)
    If bln2bESKD = "-1" Then bln2bESKD = True
    frmBwtHeaderFooterDialog.chk2bESKD = bln2bESKD
  Dim blnTLESPD As Variant
    Call DefineWordVariable(True, wv_ThinLineESPD, g_blnDefaultThinLineESPD, blnTLESPD)
    If blnTLESPD = "-1" Then blnTLESPD = True
    frmBwtHeaderFooterDialog.chkThinLineESPD = blnTLESPD
  Dim blnTLESKD As Variant
    Call DefineWordVariable(True, wv_ThinLineESKD, g_blnDefaultThinLineESKD, blnTLESKD)
    If blnTLESKD = "-1" Then blnTLESKD = True
    frmBwtHeaderFooterDialog.chkThinLineESKD = blnTLESKD
  Dim blnDPESPD As Variant
    Call DefineWordVariable(True, wv_DocpropertyESPD, g_blnDefaultDocpropertyESPD, blnDPESPD)
    If blnDPESPD = "-1" Then blnDPESPD = True
    frmBwtHeaderFooterDialog.chkDocpropertyESPD = blnDPESPD
  Dim blnCPP As Variant
    Call DefineWordVariable(True, wv_InsertStamp, g_blnDefaultInsertStamp, blnCPP)
    If blnCPP = "-1" Then blnCPP = True
    frmBwtHeaderFooterDialog.chkInsertStamp = blnCPP
  Dim blnGoToHF As Variant
    Call DefineWordVariable(True, wv_GoToHF, g_blnDefaultGoToHF, blnGoToHF)
    If blnGoToHF = "-1" Then blnGoToHF = True
    frmBwtHeaderFooterDialog.chkGoToHF = blnGoToHF
  Dim blnMP As Variant
    Call DefineWordVariable(True, wv_MultiPageK, g_blnDefaultMultiPageK, blnMP)
    frmBwtHeaderFooterDialog.MultiPageK.Value = blnMP
  Dim blnIUP As Variant
    Call DefineWordVariable(True, wv_InsertUpperPage, g_blnDefaultInsertUpperPage, blnIUP)
    If blnIUP = "-1" Then blnIUP = True
    frmBwtHeaderFooterDialog.chkInsertUpperPage = blnIUP
  Dim blnICS As Variant
    Call DefineWordVariable(True, wv_InsertCopySPDS, g_blnDefaultInsertCopySPDS, blnICS)
    If blnICS = "-1" Then blnICS = True
    frmBwtHeaderFooterDialog.chkInsertCopySPDS = blnICS
  Dim blnIDP As Variant
    Call DefineWordVariable(True, wv_InsertDocproperty, g_blnDefaultInsertDocproperty, blnIDP)
    If blnIDP = "-1" Then blnIDP = True
    frmBwtHeaderFooterDialog.chkInsertDocproperty = blnIDP
  Dim blnUBS As Variant
    Call DefineWordVariable(True, wv_UseBookmarksSPDS, g_blnDefaultUseBookmarksSPDS, blnUBS)
    If blnUBS = "-1" Then blnUBS = True
    frmBwtHeaderFooterDialog.chkUseBookmarksSPDS = blnUBS
  Dim blnFN As Variant
    Call DefineWordVariable(True, wv_Filename, g_blnDefaultFilename, blnFN)
    If blnFN = "-1" Then blnFN = True
    frmBwtHeaderFooterDialog.chkFilename = blnFN
  If frmBwtHeaderFooterDialog.chkUseBookmarksSPDS.Value Then
    frmBwtHeaderFooterDialog.frameSPDS.Enabled = True
  Else
    frmBwtHeaderFooterDialog.frameSPDS.Enabled = False
  End If
  Dim sFWBB As Variant
  Call DefineWordVariable(True, wv_FileWithBB, g_sDefaultFileWithBB, sFWBB)
  frmBwtHeaderFooterDialog.txtFileWithBB = sFWBB
  Dim sFacsimileName As Variant
  Call DefineWordVariable(True, wv_FacsimileName, g_sDefaultFacsimileName, sFacsimileName)
  frmBwtHeaderFooterDialog.txtFacsimileName = sFacsimileName
  Dim sFWF As Variant
  Call DefineWordVariable(True, wv_FileWithF, g_sDefaultFileWithF, sFWF)
  frmBwtHeaderFooterDialog.txtFileWithF = sFWF
  Dim sFV As Variant
  Call DefineWordVariable(True, wv_FileVisio, g_sDefaultFileVisio, sFV)
  frmBwtHeaderFooterDialog.txtFileVisio = sFV
  Dim blnIFN As Variant
  Call DefineWordVariable(True, wv_FacsimileNew, g_blnDefaultFacsimileNew, blnIFN)
  If blnIFN = "-1" Then blnIFN = True
  frmBwtHeaderFooterDialog.chkFacsimileNew = blnIFN
  Dim blnIIMTS As Variant
  Call DefineWordVariable(True, wv_InsertInMainTextStory, g_blnDefaultInsertInMainTextStory, blnIIMTS)
  If blnIIMTS = "-1" Then blnIIMTS = True
  frmBwtHeaderFooterDialog.chkInsertInMainTextStory = blnIIMTS
Dim varFormLeftPosition, varFormTopPosition
  If MemoryHeaderFooterDialogXY(True, varFormLeftPosition, varFormTopPosition) Then
    With frmBwtHeaderFooterDialog
      .StartUpPosition = 0
      .Left = varFormLeftPosition
      .Top = varFormTopPosition
    End With
  End If
  If ExistDocumentProperties("Section1") Then _
    frmBwtHeaderFooterDialog.optSPDS1.Caption = "1 - " & CurrentDoc.CustomDocumentProperties("Section1").Value & " *"
  If ExistDocumentProperties("Section2") Then _
    frmBwtHeaderFooterDialog.optSPDS2.Caption = "2 - " & CurrentDoc.CustomDocumentProperties("Section2").Value
  If ExistDocumentProperties("Section3") Then _
    frmBwtHeaderFooterDialog.optSPDS3.Caption = "3 - " & CurrentDoc.CustomDocumentProperties("Section3").Value
  If ExistDocumentProperties("Section4") Then _
    frmBwtHeaderFooterDialog.optSPDS4.Caption = "4 - " & CurrentDoc.CustomDocumentProperties("Section4").Value
  If ExistDocumentProperties("Section5") Then _
    frmBwtHeaderFooterDialog.optSPDS5.Caption = "5 - " & CurrentDoc.CustomDocumentProperties("Section5").Value
  Call GetHeaderFooterPropeties
  With frmBwtHeaderFooterDialog
    .Show vbModeless
  End With
End Sub
Sub InvokeHeaderFooterDialogDeveloper()
End Sub
Sub InsertTableInvGost2106_F1(nCor1 As Single)
Dim nM
Dim nLW
  nM = 0.1
  nLW = 0.052916666
Dim j As Integer
  If Selection.Information(wdWithInTable) = False Then
    ActiveDocument.Tables.Add Range:=Selection.Range, _
      NumRows:=1, _
      NumColumns:=7 + 5, _
      DefaultTableBehavior:=wdWord9TableBehavior, _
      AutoFitBehavior:=wdAutoFitWindow 'автоподбор по ширине окна (по умолчанию wdAutoFitFixed)
  ElseIf Selection.Information(wdWithInTable) = True Then
    If Selection.Tables(1).Columns.Count <> 7 + 5 Then
      MsgBox "Количество столбцов в таблице должно быть равно 12."
      Exit Sub
    End If
  End If
  With Selection.Tables(1)
    On Error Resume Next
    .Style = "bwt_Grid_InvSpec"
    On Error GoTo 0
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    For j = 1 To 3
      .Columns(j).Select
      Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Next j
    .Columns(9).Select
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    .AutoFitBehavior (wdAutoFitWindow)
    .Columns(1).PreferredWidthType = wdPreferredWidthPoints
    .Columns(1).PreferredWidth = CentimetersToPoints(0.6 + nLW / 2)
    .Columns(2).PreferredWidthType = wdPreferredWidthPoints
    .Columns(2).PreferredWidth = CentimetersToPoints(0.6)
    .Columns(3).PreferredWidthType = wdPreferredWidthPoints
    .Columns(3).PreferredWidth = CentimetersToPoints(0.8)
    .Columns(4).PreferredWidthType = wdPreferredWidthPoints
    .Columns(4).PreferredWidth = CentimetersToPoints(nM)
    .Columns(5).PreferredWidthType = wdPreferredWidthPoints
    .Columns(5).PreferredWidth = CentimetersToPoints(7 - 2 * nM)
    .Columns(6).PreferredWidthType = wdPreferredWidthPoints
    .Columns(6).PreferredWidth = CentimetersToPoints(2 * nM)
    .Columns(7).PreferredWidthType = wdPreferredWidthPoints
    .Columns(7).PreferredWidth = CentimetersToPoints(6.3 - nCor1 - 2 * nM)
    .Columns(8).PreferredWidthType = wdPreferredWidthPoints
    .Columns(8).PreferredWidth = CentimetersToPoints(nM)
    .Columns(9).PreferredWidthType = wdPreferredWidthPoints
    .Columns(9).PreferredWidth = CentimetersToPoints(1)
    .Columns(10).PreferredWidthType = wdPreferredWidthPoints
    .Columns(10).PreferredWidth = CentimetersToPoints(nM)
    .Columns(11).PreferredWidthType = wdPreferredWidthPoints
    .Columns(11).PreferredWidth = CentimetersToPoints(2.2 - 2 * nM)
    .Columns(12).PreferredWidthType = wdPreferredWidthPoints
    .Columns(12).PreferredWidth = CentimetersToPoints(nM - nLW / 2)
  End With
  Selection.Tables(1).Range.Select
  With Selection.ParagraphFormat
    .LineSpacingRule = wdLineSpaceExactly
    .LineSpacing = 22
  End With
  Selection.Collapse Direction:=wdCollapseEnd
End Sub
Sub InsertTableInvGost2106_F8(nCor1 As Single)
Dim nM
Dim nLW
  nM = 0.1
  nLW = 0.052916666
Dim j As Integer
  If Selection.Information(wdWithInTable) = False Then
    ActiveDocument.Tables.Add Range:=Selection.Range, _
      NumRows:=1, _
      NumColumns:=7 + 5, _
      DefaultTableBehavior:=wdWord9TableBehavior, _
      AutoFitBehavior:=wdAutoFitWindow 'автоподбор по ширине окна (по умолчанию wdAutoFitFixed)
  ElseIf Selection.Information(wdWithInTable) = True Then
    If Selection.Tables(1).Columns.Count <> 7 + 5 Then
      MsgBox "Количество столбцов в таблице должно быть равно 12."
      Exit Sub
    End If
  End If
  With Selection.Tables(1)
    On Error Resume Next
    .Style = "bwt_Grid_InvSpec"
    On Error GoTo 0
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    For j = 1 To 2
      .Columns(j).Select
      Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Next j
    For j = 8 To 9
      .Columns(j).Select
      Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Next j
    .AutoFitBehavior (wdAutoFitWindow)
    .Columns(1).PreferredWidthType = wdPreferredWidthPoints
    .Columns(1).PreferredWidth = CentimetersToPoints(0.7)
    .Columns(2).PreferredWidthType = wdPreferredWidthPoints
    .Columns(2).PreferredWidth = CentimetersToPoints(0.8 + nLW)
    .Columns(3).PreferredWidthType = wdPreferredWidthPoints
    .Columns(3).PreferredWidth = CentimetersToPoints(nM)
    .Columns(4).PreferredWidthType = wdPreferredWidthPoints
    .Columns(4).PreferredWidth = CentimetersToPoints(7 - 2 * nM + nLW)
    .Columns(5).PreferredWidthType = wdPreferredWidthPoints
    .Columns(5).PreferredWidth = CentimetersToPoints(2 * nM)
    .Columns(6).PreferredWidthType = wdPreferredWidthPoints
    .Columns(6).PreferredWidth = CentimetersToPoints(6.4 - nCor1 - nM - nLW)
    .Columns(7).PreferredWidthType = wdPreferredWidthPoints
    .Columns(7).PreferredWidth = CentimetersToPoints(nM + nLW)
    .Columns(8).PreferredWidthType = wdPreferredWidthPoints
    .Columns(8).PreferredWidth = CentimetersToPoints(0.8 - nLW)
    .Columns(9).PreferredWidthType = wdPreferredWidthPoints
    .Columns(9).PreferredWidth = CentimetersToPoints(0.8 + nLW)
    .Columns(10).PreferredWidthType = wdPreferredWidthPoints
    .Columns(10).PreferredWidth = CentimetersToPoints(nM)
    .Columns(11).PreferredWidthType = wdPreferredWidthPoints
    .Columns(11).PreferredWidth = CentimetersToPoints(2 - 2 * nM)
    .Columns(12).PreferredWidthType = wdPreferredWidthPoints
    .Columns(12).PreferredWidth = CentimetersToPoints(nM)
  End With
  Selection.Tables(1).Range.Select
  With Selection.ParagraphFormat
    .LineSpacingRule = wdLineSpaceExactly
    .LineSpacing = 22
  End With
  Selection.Collapse Direction:=wdCollapseEnd
End Sub
Sub InsertTableInvGost2106_F4(nCor1 As Single)
Dim nM
Dim nLW
  nM = 0.1
  nLW = 0.052916666
Dim j As Integer
  If Selection.Information(wdWithInTable) = False Then
    ActiveDocument.Tables.Add Range:=Selection.Range, _
      NumRows:=1, _
      NumColumns:=6, _
      DefaultTableBehavior:=wdWord9TableBehavior, _
      AutoFitBehavior:=wdAutoFitWindow 'автоподбор по ширине окна (по умолчанию wdAutoFitFixed)
  ElseIf Selection.Information(wdWithInTable) = True Then
    If Selection.Tables(1).Columns.Count <> 6 Then
      MsgBox "Количество столбцов в таблице должно быть равно 6."
      Exit Sub
    End If
  End If
  With Selection.Tables(1)
    On Error Resume Next
    .Style = "bwt_Grid_InvSpec"
    On Error GoTo 0
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    For j = 1 To 1
      .Columns(j).Select
      Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Next j
    .Columns(6).Select
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    .AutoFitBehavior (wdAutoFitWindow)
    .Columns(1).PreferredWidthType = wdPreferredWidthPoints
    .Columns(1).PreferredWidth = CentimetersToPoints(0.7 + nLW)
    .Columns(2).PreferredWidthType = wdPreferredWidthPoints
    .Columns(2).PreferredWidth = CentimetersToPoints(nM)
    .Columns(3).PreferredWidthType = wdPreferredWidthPoints
    .Columns(3).PreferredWidth = CentimetersToPoints(7 - 2 * nM)
    .Columns(4).PreferredWidthType = wdPreferredWidthPoints
    .Columns(4).PreferredWidth = CentimetersToPoints(2 * nM)
    .Columns(5).PreferredWidthType = wdPreferredWidthPoints
    .Columns(5).PreferredWidth = CentimetersToPoints(10.8 - nCor1 - 2 * nM)
    .Columns(6).PreferredWidthType = wdPreferredWidthPoints
    .Columns(6).PreferredWidth = CentimetersToPoints(nM)
  End With
  Selection.Tables(1).Range.Select
  With Selection.ParagraphFormat
    .LineSpacingRule = wdLineSpaceExactly
    .LineSpacing = 22
  End With
  Selection.Collapse Direction:=wdCollapseEnd
End Sub
Sub InsertTableSpecification()
Dim nCor1 As Single
  nCor1 = 0.2
Dim nM
Dim nLW
  nM = 0.1
  nLW = 0.052916666
Dim j As Integer
  If Selection.Information(wdWithInTable) = False Then
    ActiveDocument.Tables.Add Range:=Selection.Range, _
      NumRows:=1, _
      NumColumns:=9, _
      DefaultTableBehavior:=wdWord9TableBehavior, _
      AutoFitBehavior:=wdAutoFitWindow 'надо именно так, чтобы левая граница была точно расположена _
      (вариант по умолчанию wdAutoFitFixed не подходит)
  ElseIf Selection.Information(wdWithInTable) = True Then
    If Selection.Tables(1).Columns.Count <> 9 Then
      MsgBox "Количество столбцов в таблице должно быть равно 9."
      Exit Sub
    End If
  End If
  With Selection.Tables(1)
    On Error Resume Next
    .Style = "bwt_Grid_InvSpec"
    On Error GoTo 0
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    For j = 2 To 4
      .Columns(j).Select
      Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Next j
    .AutoFitBehavior (wdAutoFitWindow)
    .Columns(1).PreferredWidthType = wdPreferredWidthPoints
    .Columns(1).PreferredWidth = CentimetersToPoints(nLW)
    .Columns(2).PreferredWidthType = wdPreferredWidthPoints
    .Columns(2).PreferredWidth = CentimetersToPoints(0.6)
    .Columns(3).PreferredWidthType = wdPreferredWidthPoints
    .Columns(3).PreferredWidth = CentimetersToPoints(0.6 + nLW / 2)
    .Columns(4).PreferredWidthType = wdPreferredWidthPoints
    .Columns(4).PreferredWidth = CentimetersToPoints(0.8)
    .Columns(5).PreferredWidthType = wdPreferredWidthPoints
    .Columns(5).PreferredWidth = CentimetersToPoints(7 - nCor1 / 2)
    .Columns(6).PreferredWidthType = wdPreferredWidthPoints
    .Columns(6).PreferredWidth = CentimetersToPoints(6.3 - nCor1 / 2)
    .Columns(7).PreferredWidthType = wdPreferredWidthPoints
    .Columns(7).PreferredWidth = CentimetersToPoints(1)
  End With
  With Selection.Tables(1)
    For j = 2 To 7
      .Columns(j).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
      .Columns(j).Borders(wdBorderRight).LineWidth = wdLineWidth150pt
    Next j
  End With
  Selection.Tables(1).Range.Select
  With Selection.ParagraphFormat
    .LineSpacingRule = wdLineSpaceExactly
    .LineSpacing = 22
  End With
End Sub
Sub BwtInsertBuildingBlock(sBuildingBlock As String)
Dim sStartUp As String, s As String
Dim oTmp As Template
  sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
  If sBuildingBlock <> "" Then
    On Error Resume Next
    For Each oTmp In Templates
      s = sStartUp & "\" & oTmp
      Application.Templates(s).BuildingBlockEntries(sBuildingBlock).Insert _
        Where:=Selection.Range, RichText:=True
    Next oTmp
    On Error GoTo 0
  End If
End Sub
Sub BwtFontReset()
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Characters(1).Select
  Selection.Font.Reset
  Selection.Range.HighlightColorIndex = wdNoHighlight
  Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub
Sub AddHeaderFooter5( _
  sDocType As String, _
  sRotated As String)
  Application.ScreenUpdating = False
Dim blnAccountNumber As Boolean
  If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
    blnAccountNumber = True
  Else
    blnAccountNumber = False
  End If
  Call DefineStylesP
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory As Boolean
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
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  Call DeleteCurrentHeadersFooters
Dim nLeftMargin As Single
Dim nRightMargin As Single
  With frmBwtHeaderFooterDialog
    If .optMargin1.Value Then
      nLeftMargin = 2
      nRightMargin = 1
    ElseIf .optMargin2.Value Then
      nLeftMargin = 2.5
      nRightMargin = 1
    ElseIf .optMargin3.Value Then
      nLeftMargin = 3
      nRightMargin = 1.5
    ElseIf .optMargin4.Value Then
      nLeftMargin = 3.5
      nRightMargin = 1
    ElseIf .optMargin5.Value Then
      nLeftMargin = 2
      nRightMargin = 2
    ElseIf .optMargin6.Value Then
      nLeftMargin = 3
      nRightMargin = 1
    End If
  End With
  Select Case sDocType
    Case "report"
      Call SetPageMarginLRTBG(0, "a", sRotated, nLeftMargin, nRightMargin, 2, 2, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "program"
      Call SetPageMarginLRTBG(0, "a", sRotated, nLeftMargin, nRightMargin, 2.5, 1.5, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.6, 0.7, 0)
  End Select
  If KeyPressed(VK_CONTROL) Then
    Exit Sub
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Select Case sDocType
    Case "report"
      If sRotated = "" Then
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
        End If
        Call InsertField("PAGE")
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:="Уч. № "
          Call InsertField("REF " & "BWT_account_number" & " \h  \* MERGEFORMAT")
          Call BwtFontReset
        End If
        Call ApplyBwtStyle(g_strStyleHF)
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
          Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
        End If
        Call BwtFontReset
        Call ApplyBwtStyle(g_strStyleHF)
        Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
        If frmBwtHeaderFooterDialog.chkInsertLabelRSS = True Then
          Call BwtInsertBuildingBlock("BWT_Trademark_VP")
        End If
      ElseIf sRotated = "-" Then
        If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
          Call InsertTableForHF(0.6, 21 - nLeftMargin - nRightMargin, 29.7 - 1.3, nLeftMargin, _
            "REF BWT_dec_expanded \h  \* MERGEFORMAT", g_strStyleBwtHeaderA4v)
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        End If
        Call InsertTableForHF(0.6, 21 - nLeftMargin - nRightMargin, 0.7, nLeftMargin, "PAGE", g_strStyleHF, blnAccountNumber)
        If frmBwtHeaderFooterDialog.chkInsertLabelRSS = True Then
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
          Call BwtInsertBuildingBlock("BWT_Trademark_HP")
        End If
      End If
    Case "program"
      If sRotated = "" Then
          Call ApplyBwtStyle(g_strStyleHF)
          Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
          Call InsertField("PAGE")
          Call BwtFontReset
          If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
            Selection.TypeParagraph
            Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
            Call BwtFontReset
          End If
      ElseIf sRotated = "-" Then
        If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
          Call InsertTableForHF(1.2, 21 - nLeftMargin - nRightMargin, 29.7 - 1.9, nLeftMargin, _
            "REF BWT_dec_expanded \h  \* MERGEFORMAT", g_strStyleBwtHeaderA4v, blnAccountNumber, True)
        Else
          Call InsertTableForHF(1.2, 21 - nLeftMargin - nRightMargin, 29.7 - 1.9, nLeftMargin, "PAGE", g_strStyleBwtHeaderA4v)
        End If
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        Call InsertTableForHF(0.6, 21 - nLeftMargin - nRightMargin, 0.6, nLeftMargin, "", g_strStyleHF)
      End If
  End Select
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  Application.ScreenUpdating = True
End Sub
Sub ChangePageOrientation(sDocType As String, sRotated As String)
  Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory As Boolean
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
Dim nLeftMargin As Single
Dim nRightMargin As Single
  With frmBwtHeaderFooterDialog
    If .optMargin1.Value Then
      nLeftMargin = 2
      nRightMargin = 1
    ElseIf .optMargin2.Value Then
      nLeftMargin = 2.5
      nRightMargin = 1
    ElseIf .optMargin3.Value Then
      nLeftMargin = 3
      nRightMargin = 1.5
    ElseIf .optMargin4.Value Then
      nLeftMargin = 3.5
      nRightMargin = 1
    ElseIf .optMargin5.Value Then
      nLeftMargin = 2
      nRightMargin = 2
    ElseIf .optMargin6.Value Then
      nLeftMargin = 3
      nRightMargin = 1
    End If
  End With
  Select Case sDocType
    Case "report"
      Call SetPageMarginLRTBG(0, "a", sRotated, nLeftMargin, nRightMargin, 2, 2, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "program"
      Call SetPageMarginLRTBG(0, "a", sRotated, nLeftMargin, nRightMargin, 2.5, 1.5, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.6, 0.7, 0)
  End Select
End Sub
Sub AddHeaderFooter6( _
  sDocType As String, _
  sRotated As String, _
  blnDocproperty As Boolean, _
  Optional blnFrame As Boolean, _
  Optional sA3 As String, _
  Optional blnZeroProjectDoc As Boolean)
  If frmBwtHeaderFooterDialog.chkThinLineESPD.Value Then
    nn = "BWTn_"
  Else
    nn = "BWTn_"
  End If
  Dim nDefaultT As Single
  Dim nDefaultB As Single
  nDefaultT = 1
  nDefaultB = 1
  Dim nTopDistance As Single
  Dim nFooterDistance As Single
  Select Case sDocType
    Case "report"
      nTopDistance = 1 - 0.3
      nFooterDistance = 1 - 0.2
    Case "program"
      nTopDistance = 1.5 - 0.3
      nFooterDistance = 0.5 - 0.2
  End Select
  Application.ScreenUpdating = False
  Dim blnAccountNumber As Boolean
  If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
    blnAccountNumber = True
  Else
    blnAccountNumber = False
  End If
  Call DefineStylesP
  Dim lngPageNumber
  lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory As Boolean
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
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  Dim nLeftMargin As Single
  Dim nRightMargin As Single
  With frmBwtHeaderFooterDialog
    If .optMargin1.Value Then
      nLeftMargin = 2
      nRightMargin = 1
    ElseIf .optMargin2.Value Then
      nLeftMargin = 2.5
      nRightMargin = 1
    ElseIf .optMargin3.Value Then
      nLeftMargin = 3
      nRightMargin = 1.5
    ElseIf .optMargin4.Value Then
      nLeftMargin = 3.5
      nRightMargin = 1
    ElseIf .optMargin5.Value Then
      nLeftMargin = 2
      nRightMargin = 2
    ElseIf .optMargin6.Value Then
      nLeftMargin = 3
      nRightMargin = 1
    End If
  End With
  Dim nT As Single
  Dim nB As Single
  Dim iProjectDocOption As Integer
  Dim sProjectDocProperty As String
  Dim sProjectDocPage As String
  If blnFrame = True Then
    Dim sTopBottomMargin As String
    Dim sProjectDocName As String
    Dim sSectionBookmark As String
    If blnZeroProjectDoc = True Then
      iProjectDocOption = 0
    Else
      iProjectDocOption = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
    End If
    If iProjectDocOption > 0 Then
      Select Case iProjectDocOption
        Case 1
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin1", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc1", "")
          sProjectDocProperty = "ProjectDoc1"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage1", "ВП")
          sSectionBookmark = "s1"
        Case 2
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin2", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc2", "")
          sProjectDocProperty = "ProjectDoc2"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage2", "ВП")
          sSectionBookmark = "s2"
        Case 3
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin3", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc3", "")
          sProjectDocProperty = "ProjectDoc3"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage3", "ВП")
          sSectionBookmark = "s3"
        Case 4
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin4", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc4", "")
          sProjectDocProperty = "ProjectDoc4"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage4", "ВП")
          sSectionBookmark = "s4"
        Case 5
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin5", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc5", "")
          sProjectDocProperty = "ProjectDoc5"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage5", "ВП")
          sSectionBookmark = "s5"
        Case 6
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin6", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc6", "")
          sProjectDocProperty = "ProjectDoc6"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage6", "ВП")
          sSectionBookmark = "s6"
        Case 7
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin7", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc7", "")
          sProjectDocProperty = "ProjectDoc7"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage7", "ВП")
          sSectionBookmark = "s7"
        Case 8
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin8", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc8", "")
          sProjectDocProperty = "ProjectDoc8"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage8", "ВП")
          sSectionBookmark = "s8"
        Case 9
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin9", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc9", "")
          sProjectDocProperty = "ProjectDoc9"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage9", "ВП")
          sSectionBookmark = "s9"
        Case 10
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin10", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc10", "")
          sProjectDocProperty = "ProjectDoc10"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage10", "ВП")
          sSectionBookmark = "s10"
        Case 11
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin11", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc11", "")
          sProjectDocProperty = "ProjectDoc11"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage11", "ВП")
          sSectionBookmark = "s11"
        Case 12
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin12", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc12", "")
          sProjectDocProperty = "ProjectDoc12"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage12", "ВП")
          sSectionBookmark = "s12"
      End Select
      Dim sPageX As String
      sPageX = "{ = { PAGE }-{ PAGEREF " & sSectionBookmark & " } }"
    End If
    If iProjectDocOption > 0 Then
      Select Case sTopBottomMargin
        Case "авто"
          Select Case sProjectDocPage
            Case "ВЦ", "ВП"
              nT = nDefaultT
              nB = 0
            Case "НЦ", "НП"
              nT = nDefaultT
              nB = nDefaultB
          End Select
        Case "мин"
          Select Case sProjectDocPage
            Case "ВЦ", "ВП"
              nT = nDefaultT
              nB = 0
            Case "НЦ", "НП"
              If sProjectDocName = "" Then
                nT = 0
              Else
                nT = nDefaultT
              End If
              nB = nDefaultB
          End Select
        Case "макс"
          nT = nDefaultT
          nB = nDefaultB
        Case Else
          MsgBox "Что-то не так. Но продолжаем"
      End Select
    Else
      nT = 0
      nB = 0
    End If
  End If
  Select Case sDocType
    Case "report"
      Call SetPageMarginLRTBG(0, "a", sRotated, nLeftMargin, nRightMargin, 2 + nT, 2 + nB, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "program"
      Call SetPageMarginLRTBG(0, "a", sRotated, nLeftMargin, nRightMargin, 2.5 + nT, 1.5 + nB, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.6, 0.7, 0)
  End Select
  Select Case sA3
    Case "A3v", "A3r"
      Call SetPageSetup("a3_NTO", "v")
    Case "A3h"
      Call SetPageSetup("a3_NTO", "h")
    Case Else
      If sRotated = "" Then
        Call SetPageSetup("a4", "v")
      Else
        Call SetPageSetup("a4", "h")
      End If
  End Select
  Call DeleteCurrentHeadersFooters
  Dim shp(40) As Shape
  Dim k As Integer
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Select Case sDocType
    Case "report"
      If Not IsMissing(blnFrame) Then
        If blnFrame = True Then
          Select Case sA3
            Case "A3v"
              If frmBwtHeaderFooterDialog.optMargin1 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_20_10_FrameV")
              ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_25_10_FrameV")
              ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_30_10_FrameV")
              ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_35_10_FrameV")
              Else
                Call BwtInsertBuildingBlock(nn & "ReportA3_FrameV")
              End If
            Case "A3h"
              If frmBwtHeaderFooterDialog.optMargin1 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_20_10_FrameH")
              ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_25_10_FrameH")
              ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_30_10_FrameH")
              ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_35_10_FrameH")
              Else
                Call BwtInsertBuildingBlock(nn & "ReportA3_FrameH")
              End If
            Case "A3r"
              If frmBwtHeaderFooterDialog.optMargin1 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_20_10_FrameR")
              ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_25_10_FrameR")
              ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_30_10_FrameR")
              ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                Call BwtInsertBuildingBlock(nn & "ReportA3_35_10_FrameR")
              Else
                Call BwtInsertBuildingBlock(nn & "ReportA3_FrameR")
              End If
            Case Else
              If sRotated = "" Then
                If frmBwtHeaderFooterDialog.optMargin1 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_20_10_FrameV")
                ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_25_10_FrameV")
                ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_30_10_FrameV")
                ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_35_10_FrameV")
                Else
                  Call BwtInsertBuildingBlock(nn & "Report_FrameV")
                End If
              ElseIf sRotated = "-" Then
                If frmBwtHeaderFooterDialog.optMargin1 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_20_10_FrameH")
                ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_25_10_FrameH")
                ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_30_10_FrameH")
                ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                  Call BwtInsertBuildingBlock(nn & "Report_35_10_FrameH")
                Else
                  Call BwtInsertBuildingBlock(nn & "Report_FrameH")
                End If
              End If
          End Select
        End If
      End If
      If sRotated = "" _
      Or sA3 = "A3v" _
      Or sA3 = "A3h" Then
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
        End If
        Call InsertField("PAGE")
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:="Уч. № "
          If blnDocproperty Then
            Call InsertField("DOCPROPERTY  ""dp_AccountNo""")
          Else
            Call InsertField("REF " & "BWT_account_number" & " \h  \* MERGEFORMAT")
          End If
          Call BwtFontReset
        End If
        Call ApplyIfExistStyle(g_strStyleHF)
        Select Case sA3
          Case "A3v"
            Call ApplyIfExistStyle(g_strStyleBwtFooterA3v)
          Case "A3h"
            Call ApplyIfExistStyle(g_strStyleBwtFooterA3h)
          Case Else
            Call ApplyIfExistStyle(g_strStyleBwtFooterA4v)
        End Select
        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
          If blnDocproperty Then
            Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
          Else
            Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
          End If
        End If
        Call BwtFontReset
        Call ApplyIfExistStyle(g_strStyleHF)
        Select Case sA3
          Case "A3v"
            Call ApplyIfExistStyle(g_strStyleBwtHeaderA3v)
          Case "A3h"
            Call ApplyIfExistStyle(g_strStyleBwtHeaderA3h)
          Case Else
            Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
        End Select
        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
        If frmBwtHeaderFooterDialog.chkInsertLabelRSS = True Then
          Call BwtInsertBuildingBlock("BWT_Trademark_VP")
        End If
        If frmBwtHeaderFooterDialog.chkInsertStamp = True Then
          Call BwtInsertBuildingBlock(nn & "Title_01")
          If frmBwtHeaderFooterDialog.chkDocpropertyESPD.Value Then
            Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box1")
            Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box3")
            Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box4")
          Else
            Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box1")
            Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box3")
            Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box4")
          End If
        End If
      ElseIf sRotated = "-" _
      Or sA3 = "A3r" Then
        k = k + 1
        Select Case sA3
          Case "A3r"
            Call AddTextBoxBWT("", False, nLeftMargin, 0.7, 21 * 2 - nLeftMargin - nRightMargin, 0.6, _
              g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k))
            Call ApplyIfExistStyle(g_strStyleBwtFooterA3h)
          Case Else
            Call AddTextBoxBWT("", False, nLeftMargin, 0.7, 21 - nLeftMargin - nRightMargin, 0.6, _
              g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k))
            Call ApplyIfExistStyle(g_strStyleBwtFooterA4v)
        End Select
        shp(k).TextFrame.TextRange.Select
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
        End If
        Call InsertField("PAGE")
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:="Уч. № "
          If blnDocproperty Then
            Call InsertField("DOCPROPERTY  ""dp_AccountNo""")
          Else
            Call InsertField("REF " & "BWT_account_number" & " \h  \* MERGEFORMAT")
          End If
          Call BwtFontReset
        End If
        If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
          k = k + 1
          Select Case sA3
            Case "A3r"
              Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - 0.7, 21 * 2 - nLeftMargin - nRightMargin, 0.6, _
                g_strStyleHF, 0, wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
              Call ApplyIfExistStyle(g_strStyleBwtFooterA3h)
            Case Else
              Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - 0.7, 21 - nLeftMargin - nRightMargin, 0.6, _
                g_strStyleHF, 0, wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
              Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
          End Select
          shp(k).TextFrame.TextRange.Select
          If blnDocproperty Then
            Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
          Else
            Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
          End If
          Call BwtFontReset
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        End If
        If frmBwtHeaderFooterDialog.chkInsertLabelRSS = True Then
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
          Call BwtInsertBuildingBlock("BWT_Trademark_HP")
        End If
        If frmBwtHeaderFooterDialog.chkInsertStamp = True Then
          Call BwtInsertBuildingBlock(nn & "Title_01r")
          If frmBwtHeaderFooterDialog.chkDocpropertyESPD.Value Then
            Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box1")
            Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box3")
            Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box4")
          Else
            Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box1")
            Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box3")
            Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box4")
          End If
        End If
      End If
    Case "program"
      If Not IsMissing(blnFrame) Then
        If blnFrame = True Then
          Select Case sA3
            Case "A3v"
              If frmBwtHeaderFooterDialog.optMargin1 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_20_10_FrameV")
              ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_25_10_FrameV")
              ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_30_10_FrameV")
              ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_35_10_FrameV")
              Else
                Call BwtInsertBuildingBlock(nn & "ProgramA3_FrameV")
              End If
            Case "A3h"
              If frmBwtHeaderFooterDialog.optMargin1 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_20_10_FrameH")
              ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_25_10_FrameH")
              ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_30_10_FrameH")
              ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_35_10_FrameH")
              Else
                Call BwtInsertBuildingBlock(nn & "ProgramA3_FrameH")
              End If
            Case "A3r"
              If frmBwtHeaderFooterDialog.optMargin1 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_20_10_FrameR")
              ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_25_10_FrameR")
              ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_30_10_FrameR")
              ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                Call BwtInsertBuildingBlock(nn & "ProgramA3_35_10_FrameR")
              Else
                Call BwtInsertBuildingBlock(nn & "ProgramA3_FrameR")
              End If
            Case Else
              If sRotated = "" Then
                If frmBwtHeaderFooterDialog.optMargin1 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_20_10_FrameV")
                ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_25_10_FrameV")
                ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_30_10_FrameV")
                ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_35_10_FrameV")
                Else
                  Call BwtInsertBuildingBlock(nn & "Program_FrameV")
                End If
              ElseIf sRotated = "-" Then
                If frmBwtHeaderFooterDialog.optMargin1 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_20_10_FrameH")
                ElseIf frmBwtHeaderFooterDialog.optMargin2 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_25_10_FrameH")
                ElseIf frmBwtHeaderFooterDialog.optMargin6 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_30_10_FrameH")
                ElseIf frmBwtHeaderFooterDialog.optMargin4 = True Then
                  Call BwtInsertBuildingBlock(nn & "Program_35_10_FrameH")
                Else
                  Call BwtInsertBuildingBlock(nn & "Program_FrameH")
                End If
              End If
          End Select
        End If
      End If
      If sRotated = "" _
      Or sA3 = "A3v" _
      Or sA3 = "A3h" Then
        Call ApplyIfExistStyle(g_strStyleHF)
        Select Case sA3
          Case "A3v"
            Call ApplyIfExistStyle(g_strStyleBwtHeaderA3v)
          Case "A3h"
            Call ApplyIfExistStyle(g_strStyleBwtHeaderA3h)
          Case Else
            Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
        End Select
        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
        Call InsertField("PAGE")
        If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
          Selection.TypeParagraph
          If blnDocproperty Then
            Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
            Selection.TypeText " "
            Call InsertField("DOCPROPERTY  ""dp_DocTypeCode""")
          Else
            Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
          End If
          Call BwtFontReset
        End If
      ElseIf sRotated = "-" _
      Or sA3 = "A3r" Then
        k = k + 1
        Select Case sA3
          Case "A3r"
            Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - 0.7, 21 * 2 - nLeftMargin - nRightMargin, 1.2, _
              g_strStyleHF, 0, wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
            Call ApplyIfExistStyle(g_strStyleBwtFooterA3h)
          Case Else
            Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - 0.7, 21 - nLeftMargin - nRightMargin, 1.2, _
              g_strStyleHF, 0, wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
            Call ApplyIfExistStyle(g_strStyleBwtFooterA4v)
        End Select
        shp(k).TextFrame.TextRange.Select
        Call InsertField("PAGE")
        Call BwtFontReset
        Selection.TypeParagraph
        If frmBwtHeaderFooterDialog.chkInsertDecNumber = True Then
          If blnDocproperty Then
            Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
            Selection.TypeText " "
            Call InsertField("DOCPROPERTY  ""dp_DocTypeCode""")
          Else
            Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
          End If
          Call BwtFontReset
        End If
      End If
  End Select
  If blnFrame = True _
  And iProjectDocOption > 0 Then
    k = k + 1
    Select Case sA3
      Case "A3v"
        Call AddTextBoxBWT("", False, nLeftMargin, 42 - 0.5 - nTopDistance - nT, 29.7 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, wdAlignParagraphCenter, 0, 0, sRotated, shp(k), 0, True) '0, True в конце
        Call ApplyIfExistStyle(g_strStylePDHeaderA3v)
      Case "A3h", "A3r"
        Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - nTopDistance - nT, 21 * 2 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDHeaderA3h)
      Case Else
        Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - nTopDistance - nT, 21 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDHeaderA4v)
    End Select
    shp(k).TextFrame.TextRange.Select
    If nT <> 0 Then
      Select Case sProjectDocPage
        Case "ВЦ"
          Selection.TypeText Text:=vbTab
          Call CreateWordField(sPageX)
          Selection.TypeText Text:=vbTab
          Call InsertField("DOCPROPERTY  """ & sProjectDocProperty & """")
        Case "ВП"
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:=vbTab
          Call CreateWordField(sPageX)
          Selection.Paragraphs(1).Range.Select
          Selection.Collapse
          Selection.MoveRight
          Call InsertField("DOCPROPERTY  """ & sProjectDocProperty & """")
        Case "НЦ", "НП"
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:=vbTab
          Selection.MoveLeft Unit:=wdCharacter, Count:=1
          Call InsertField("DOCPROPERTY  """ & sProjectDocProperty & """")
      End Select
    End If
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  If blnFrame = True _
  And iProjectDocOption > 0 _
  And (sProjectDocPage = "НЦ" Or sProjectDocPage = "НП") Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    k = k + 1
    Select Case sA3
      Case "A3v"
        Call AddTextBoxBWT("", False, nLeftMargin, nFooterDistance + nB, 29.7 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k), 0, True)  '0, True в конце
        Call ApplyIfExistStyle(g_strStylePDFooterA3v)
      Case "A3h", "A3r"
        Call AddTextBoxBWT("", False, nLeftMargin, nFooterDistance + nB, 21 * 2 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDFooterA3h)
      Case Else
        Call AddTextBoxBWT("", False, nLeftMargin, nFooterDistance + nB, 21 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDFooterA4v)
    End Select
    shp(k).TextFrame.TextRange.Select
    Call CreateWordField(sPageX)
    If sProjectDocPage = "НП" Then
      Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
    End If
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  Application.ScreenUpdating = True
End Sub
Sub AddHeaderFooter7(sBuildingBlock As String)
  If frmBwtHeaderFooterDialog.chkThinLineESKD.Value Then
    nn = "BWTn_"
  Else
    nn = "BWT_"
  End If
  sBuildingBlock = nn & sBuildingBlock
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
Dim sStartUp As String, s As String
  sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
Dim oTmp As Template
  If sBuildingBlock <> "" Then
    On Error Resume Next
    For Each oTmp In Templates
      s = sStartUp & "\" & oTmp
      Application.Templates(s).BuildingBlockEntries(sBuildingBlock).Insert _
        Where:=Selection.Range, RichText:=True
    Next oTmp
    On Error GoTo 0
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
End Sub
Sub AddHeaderFooter4( _
  sBuildingBlock1 As String, _
  Optional blnDelete As Boolean, _
  Optional blnDifferentFirstPage As Boolean, _
  Optional sBuildingBlock2 As String)
  Call DefineStylesP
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
  If blnDelete Then
    Call DeleteCurrentHeadersFooters
  End If
  If blnDifferentFirstPage Then
    Call SetHFDifferentFirstPage(True)
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Call BwtInsertBuildingBlock(sBuildingBlock1)
  If sBuildingBlock2 <> "" Then
    Call BwtInsertBuildingBlock(sBuildingBlock2)
    If frmBwtHeaderFooterDialog.chkDocpropertyESPD.Value Then
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box1")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box2")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box3")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box4")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box5")
    Else
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box1")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box2")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box3")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box4")
      Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box5")
    End If
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
End Sub
Sub AddHeaderFooter8(sRotated As String, sBuildingBlock As String)
  Application.ScreenUpdating = False
  Dim lngPageNumber
  lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim rAnchor As Range
  Dim blnMainTextStory As Boolean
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
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  Select Case sBuildingBlock
    Case "BWT_STO_TitleFrame", "BWT_STO_TitleFrameAndText"
      Call SetPageMarginLRTBG(0, "a", sRotated, 2.5, 1, 1.5, 1.5, 0)
    Case "BWT_STO_PageV1", "BWT_STO_PageH1", "BWT_STO_PageV2", "BWT_STO_PageH2", "BWT_STO_PageRevision"
      Call SetPageMarginLRTBG(0, "a", sRotated, 2.5, 1, 2.5, 1.5, 0)
  End Select
  Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
  Call DeleteCurrentHeadersFooters
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Call BwtInsertBuildingBlock(sBuildingBlock)
  Selection.Delete
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  Application.ScreenUpdating = True
End Sub
Sub InsertBuildingBlock(sBuildingBlock As String)
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
Dim sStartUp As String, s As String
  sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
Dim oTmp As Template
  If sBuildingBlock <> "" Then
    On Error Resume Next
    For Each oTmp In Templates
      s = sStartUp & "\" & oTmp
      Application.Templates(s).BuildingBlockEntries(sBuildingBlock).Insert _
        Where:=Selection.Range, RichText:=True
    Next oTmp
    On Error GoTo 0
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
End Sub
Sub AddHeaderFooter3( _
  sDocType As String, _
  sRotated As String, _
  sBuildingBlock As String, _
  Optional blnShiftPressed As Boolean)
  If sDocType = "title_ESPD" Then
    If frmBwtHeaderFooterDialog.chkThinLineESPD.Value Then
      nn = "BWTn_"
    Else
      nn = "BWT_"
    End If
  ElseIf sDocType = "title_SPDS" _
  Or sDocType = "spds5" _
  Or sDocType = "spds6" Then
    nn = ""
  ElseIf sDocType = "stud" And sBuildingBlock = "BWT_2.104_SS_NoFrame" Then
    nn = ""
  Else
    If frmBwtHeaderFooterDialog.chkThinLineESKD.Value Then
      nn = "BWTn_"
    Else
      nn = "BWT_"
    End If
  End If
  sBuildingBlock = nn & sBuildingBlock
  Application.ScreenUpdating = False
  Dim blnFrame As Boolean
  blnFrame = frmBwtHeaderFooterDialog.chkFrame
  Dim nDefaultT As Single
  Dim nDefaultB As Single
  nDefaultT = 0.8
  nDefaultB = 0.8
  Dim nTopDistance As Single
  Dim nFooterDistance As Single
  Select Case sDocType
    Case "f2a", "f2"
      nTopDistance = 0.3
      nFooterDistance = 2.2
    Case "a3 f2av", "a3 f2ah", "a3 f2ar"
      nTopDistance = 0.3
      nFooterDistance = 2.2
    Case Else
  End Select
  Dim nA As Single
  nA = 0.3
  Dim nS2 As Single
  nS2 = 0.053
  If sBuildingBlock = nn & "2.104_NoCopy_F2a_01" _
  Or sBuildingBlock = nn & "2.104_Student_F2a_01" _
  Or sBuildingBlock = nn & "2.104_Student_F2b_01" _
  Or sBuildingBlock = nn & "2.104_NoCopy_F2a_02" _
  Or sBuildingBlock = nn & "2.104_Student_F2a_02" _
  Or sBuildingBlock = nn & "2.104_Student_F2b_02" _
  Or sBuildingBlock = nn & "2.104_NoCopy_F2a_03" _
  Or sBuildingBlock = nn & "2.104_EmptyNoCopy01" _
  Or sBuildingBlock = nn & "2.104_EmptyNoCopy02" _
  Or sBuildingBlock = nn & "2.104_EmptyNoCopy03" Then
    nA = 0
  End If
  If sBuildingBlock = nn & "2.104_EmptyStudent" _
  Or sBuildingBlock = nn & "2.104_Student_F2_03" _
  Or sBuildingBlock = nn & "2.104_Student_F2a_03" _
  Or sBuildingBlock = nn & "2.104_TitleNoCopy01" _
  Or sBuildingBlock = nn & "2.104_TitleNoCopy02" _
  Or sBuildingBlock = nn & "Title_01" _
  Or sBuildingBlock = nn & "Title_02" _
  Or sBuildingBlock = nn & "R_21.1101-2013_Title_02" _
  Or sBuildingBlock = nn & "R_21.1101-2013_Title_03" Then
    nA = 0
  End If
  If sBuildingBlock = "BWT_Report_RSS_HP" _
  And frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
    sBuildingBlock = "BWT_Report_RSS_HP_2"
  End If
  Call DefineStylesP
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
  If sDocType = "f2" _
  Or sDocType = "f2h" _
  Or sDocType = "a3 f2v" _
  Or sDocType = "a3 f2h" _
  Or sDocType = "spds5" Then
    Call SetHFLinkToPrevious(False, True, True)
    Call SetHFDifferentFirstPage(True)
    Call SetHFOddAndEvenPages(False)
  ElseIf sDocType = "f2b" Then
    Call SetHFLinkToPrevious(False, True, True)
    Call SetHFDifferentFirstPage(False)
    Call SetHFOddAndEvenPages(False)
  Else
    Call SetHFLinkToPrevious(False, True, True)
    Call SetHFDifferentFirstPage(False)
    Call SetHFOddAndEvenPages(False)
  End If
  Dim nT As Single
  Dim nB As Single
  Dim iProjectDocOption As Integer
  Dim sProjectDocProperty As String
  Dim sProjectDocPage As String
  If blnFrame = True _
  Or frmBwtHeaderFooterDialog.chkStudentForm Then
    Dim sTopBottomMargin As String
    Dim sProjectDocName As String
    Dim sSectionBookmark As String
    If blnShiftPressed Then
      iProjectDocOption = 0
    Else
      iProjectDocOption = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
    End If
    If iProjectDocOption > 0 Then
      Select Case iProjectDocOption
        Case 1
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin1", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc1", "")
          sProjectDocProperty = "ProjectDoc1"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage1", "ВП")
          sSectionBookmark = "s1"
        Case 2
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin2", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc2", "")
          sProjectDocProperty = "ProjectDoc2"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage2", "ВП")
          sSectionBookmark = "s2"
        Case 3
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin3", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc3", "")
          sProjectDocProperty = "ProjectDoc3"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage3", "ВП")
          sSectionBookmark = "s3"
        Case 4
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin4", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc4", "")
          sProjectDocProperty = "ProjectDoc4"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage4", "ВП")
          sSectionBookmark = "s4"
        Case 5
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin5", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc5", "")
          sProjectDocProperty = "ProjectDoc5"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage5", "ВП")
          sSectionBookmark = "s5"
        Case 6
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin6", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc6", "")
          sProjectDocProperty = "ProjectDoc6"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage6", "ВП")
          sSectionBookmark = "s6"
        Case 7
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin7", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc7", "")
          sProjectDocProperty = "ProjectDoc7"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage7", "ВП")
          sSectionBookmark = "s7"
        Case 8
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin8", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc8", "")
          sProjectDocProperty = "ProjectDoc8"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage8", "ВП")
          sSectionBookmark = "s8"
        Case 9
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin9", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc9", "")
          sProjectDocProperty = "ProjectDoc9"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage9", "ВП")
          sSectionBookmark = "s9"
        Case 10
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin10", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc10", "")
          sProjectDocProperty = "ProjectDoc10"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage10", "ВП")
          sSectionBookmark = "s10"
        Case 11
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin11", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc11", "")
          sProjectDocProperty = "ProjectDoc11"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage11", "ВП")
          sSectionBookmark = "s11"
        Case 12
          sTopBottomMargin = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin12", "авто")
          sProjectDocName = fncGetProperty(ActiveDocument, "ProjectDoc12", "")
          sProjectDocProperty = "ProjectDoc12"
          sProjectDocPage = fncGetProperty(ActiveDocument, "ProjectDocPage12", "ВП")
          sSectionBookmark = "s12"
      End Select
      Dim sPageX As String
      sPageX = "{ = { PAGE }-{ PAGEREF " & sSectionBookmark & " } }"
    End If
    If iProjectDocOption > 0 Then
      Select Case sTopBottomMargin
        Case "авто"
          Select Case sProjectDocPage
            Case "ВЦ", "ВП"
              nT = nDefaultT
              nB = 0
            Case "НЦ", "НП"
              nT = nDefaultT
              nB = nDefaultB
          End Select
        Case "мин"
          Select Case sProjectDocPage
            Case "ВЦ", "ВП"
              nT = nDefaultT
              nB = 0
            Case "НЦ", "НП"
              If sProjectDocName = "" Then
                nT = 0
              Else
                nT = nDefaultT
              End If
              nB = nDefaultB
          End Select
        Case "макс"
          nT = nDefaultT
          nB = nDefaultB
        Case Else
          MsgBox "Что-то не так. Но продолжаем"
      End Select
    Else
      nT = 0
      nB = 0
    End If
  End If
  Dim shp(40) As Shape
  Dim k As Integer
  Dim blnA3 As Boolean
  Select Case sDocType
    Case "a3 f2av", "a3 f2ah", "a3 f2ar"
      blnA3 = True
    Case Else
      blnA3 = False
  End Select
  Dim nLeftMargin As Single
  Dim nRightMargin As Single
  Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With ActiveDocument.Sections(lng1).PageSetup
    If sRotated = "-" Then
      nLeftMargin = Round(PointsToCentimeters(.TopMargin), 1)
      nRightMargin = Round(PointsToCentimeters(.BottomMargin), 1)
    Else
      nLeftMargin = Round(PointsToCentimeters(.LeftMargin), 1)
      nRightMargin = Round(PointsToCentimeters(.RightMargin), 1)
    End If
  End With
  Select Case sDocType
    Case "none"
    Case "title"
      Call SetPageSetup("a4", "v")
      Call SetPageMarginLRTBG2021(2.4, 1.1, 1.7, 1.7 + nA, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "title_ESPD"
      Call SetPageSetup("a4", "v")
      Call SetPageMarginLRTBG2021(2.4, 1.1, 1.7, 1.7, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "stud"
      Call SetPageSetup("a4", "v")
      If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
        Call SetPageMarginLRTBG2021(2.9, 1.6, 1.7, 1.7, 0)
      Else
        Call SetPageMarginLRTBG2021(2.4, 1.1, 1.7, 1.7, 0)
      End If
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "f2"
    Case "f2a"
      If sRotated = "" Then
        Call SetPageSetup("a4", "v")
        If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
          Call SetPageMarginLRTBG2021(2.9, 1.6, 1.7 + nT, 2.7 + nA + nB, 0)
        Else
          Call SetPageMarginLRTBG2021(2.4, 1.1, 1.7 + nT, 2.7 + nA + nB, 0)
        End If
      Else
        Call SetPageSetup("a4", "h")
        If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
          Call SetPageMarginLRTBG2021(2.7 + nA + nB, 1.7 + nT, 2.9, 1.6, 0)
        Else
          Call SetPageMarginLRTBG2021(2.7 + nA + nB, 1.7 + nT, 2.4, 1.1, 0)
        End If
      End If
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
    Case "f2ah"
      Call SetPageSetup("a4", "h")
      Call SetPageMarginLRTBG2021(2 + 0.3, 1, 1.5, 2.5 - 0.3 + nA, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
    Case "f2h"
    Case "f2b"
      If sRotated = "" Then
        Call SetPageSetup("a4", "v")
        If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
          Call SetPageMarginLRTBG2021(1.6, 2.9, 1.7, 2.7 + nA, 0)
        Else
          Call SetPageMarginLRTBG2021(1.1, 2.4, 1.7, 2.7 + nA, 0)
        End If
      Else
        Call SetPageSetup("a4", "h")
        If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
          Call SetPageMarginLRTBG2021(2.7 + nA, 1.7, 1.6, 2.9, 0)
        Else
          Call SetPageMarginLRTBG2021(2.7 + nA, 1.7, 1.1, 2.4, 0)
        End If
      End If
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
    Case "a3 f2v"
    Case "a3 f2h"
    Case "a3 f2av"
      Call SetPageSetup("a3", "v")
      If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
        Call SetPageMarginLRTBG2021(2 + 0.4 + 0.5, 1.1 + 0.5, 1.7 + nT, 2.7 + nA + nB, 0)
      Else
        Call SetPageMarginLRTBG2021(2 + 0.4, 1.1, 1.7 + nT, 2.7 + nA + nB, 0)
      End If
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
    Case "a3 f2ah"
      Call SetPageSetup("a3", "h")
      If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
        Call SetPageMarginLRTBG2021(2 + 0.4 + 0.5, 1.1 + 0.5, 1.7 + nT, 2.7 + nA + nB, 0)
      Else
        Call SetPageMarginLRTBG2021(2 + 0.4, 1.1, 1.7 + nT, 2.7 + nA + nB, 0)
      End If
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
    Case "a3 f2ar"
      Call SetPageSetup("a3", "r")
      If frmBwtHeaderFooterDialog.chkLargeMargins = True Then
        Call SetPageMarginLRTBG2021(2.7 + nA + nB, 1.7 + nT, 2 + 0.4 + 0.5, 1.1 + 0.5, 0)
      Else
        Call SetPageMarginLRTBG2021(2.7 + nA + nB, 1.7 + nT, 2 + 0.4, 1.1, 0)
      End If
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
    Case "spds6"
      If sRotated = "" Then
        Call SetPageSetup("a4", "v")
        Call SetPageMarginLRTBG2021(2.5, 1, 1.7, 2.7 + nA, 0)
      Else
        Call SetPageSetup("a4", "h")
        Call SetPageMarginLRTBG2021(2.7 + nA, 1.7, 2.5, 1, 0)
      End If
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0)
    Case "title_SPDS"
      Call SetPageSetup("a4", "v")
      Call SetPageMarginLRTBG2021(2.5, 1, 1.7, 1.7, 0)
      Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
  End Select
  Call DeleteCurrentHeadersFooters
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  If frmBwtHeaderFooterDialog.chkInsertInMainTextStory = False Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
Dim sStartUp As String, s As String
  sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
Dim oTmp As Template
  If sBuildingBlock <> "" Then
    On Error Resume Next
    For Each oTmp In Templates
      s = sStartUp & "\" & oTmp
      Application.Templates(s).BuildingBlockEntries(sBuildingBlock).Insert _
        Where:=Selection.Range, RichText:=True
    Next oTmp
    On Error GoTo 0
  End If
  If sBuildingBlock = "" _
  Or sBuildingBlock = "BWT_Trademark_VP" Then
    Select Case sDocType
      Case "report", "reportRSS"
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
        End If
        Call InsertField("PAGE")
        If frmBwtHeaderFooterDialog.chkInsertAccountNumber = True Then
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:="Уч. № "
          Call InsertField("REF " & "BWT_account_number" & " \h  \* MERGEFORMAT")
        End If
        Call ApplyIfExistStyle(g_strStyleHF)
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        Call InsertField("REF BWT_dec_number \h  \* MERGEFORMAT")
        Selection.MoveLeft Unit:=wdCharacter, Count:=1
        Selection.Fields.Update
        Selection.Characters(1).Select
        Selection.Font.Reset
        Selection.Range.HighlightColorIndex = wdNoHighlight
        Selection.MoveRight Unit:=wdCharacter, Count:=1
        Call ApplyBwtStyle(g_strGostType2)
        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
      Case "program"
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
        Call ApplyBwtStyle(g_strGostType2)
        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        Call InsertField("PAGE")
        Call ApplyBwtStyle(g_strGostType2)
        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
        Selection.TypeParagraph
        Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
        Selection.MoveLeft Unit:=wdCharacter, Count:=1
        Selection.Fields.Update
        Selection.Characters(1).Select
        Selection.Font.Reset
        Selection.Range.HighlightColorIndex = wdNoHighlight
        Selection.MoveRight Unit:=wdCharacter, Count:=1
    End Select
  End If
  If sDocType = "title_ESPD" Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    Selection.TypeText Text:="Литера"
    Call ApplyBwtStyle(g_strGostType2)
    Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
    If frmBwtHeaderFooterDialog.chkInsertInMainTextStory = True Then
      ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    End If
  End If
Dim nCor1 As Single
Dim nCor2 As Single
Dim nLeft2 As Single
  nCor1 = 0.2
  nCor2 = 0.2
  If sDocType = "f2b" Then
    nLeft2 = nCor1 + 0.5 + 1
  Else
    nLeft2 = 8.5
  End If
Dim sBuildingBlock2 As String
  If sBuildingBlock = "BWT_R21.1101_F5_01" _
  Or sBuildingBlock = "BWT_R21.1101_F5_02" _
  Or sBuildingBlock = "BWT_R21.1101_CopyF5_01" _
  Or sBuildingBlock = "BWT_R21.1101_CopyF5_02" _
  Or sBuildingBlock = "BWT_R21.1101_F6_01" _
  Or sBuildingBlock = "BWT_R21.1101_F6_02" _
  Or sBuildingBlock = "BWT_R21.1101_CopyF6_01" _
  Or sBuildingBlock = "BWT_R21.1101_CopyF6_02" Then
    If frmBwtHeaderFooterDialog.chkInsertUpperPage = True Then
      If frmBwtHeaderFooterDialog.chkUseBookmarksSPDS = True Then
        If frmBwtHeaderFooterDialog.optSPDS1.Value Then
          If sRotated = "" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxV_1"
          ElseIf sRotated = "-" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxH_1"
          End If
        ElseIf frmBwtHeaderFooterDialog.optSPDS2.Value Then
          If sRotated = "" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxV_2"
          ElseIf sRotated = "-" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxH_2"
          End If
        ElseIf frmBwtHeaderFooterDialog.optSPDS3.Value Then
          If sRotated = "" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxV_3"
          ElseIf sRotated = "-" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxH_3"
          End If
        ElseIf frmBwtHeaderFooterDialog.optSPDS4.Value Then
          If sRotated = "" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxV_4"
          ElseIf sRotated = "-" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxH_4"
          End If
        ElseIf frmBwtHeaderFooterDialog.optSPDS5.Value Then
          If sRotated = "" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxV_5"
          ElseIf sRotated = "-" Then
            sBuildingBlock2 = "BWT_R21.1101_UpperBoxH_5"
          End If
        End If
      Else
        If sRotated = "" Then
          sBuildingBlock2 = "BWT_R21.1101_Upper_Box_01"
        ElseIf sRotated = "-" Then
          sBuildingBlock2 = "BWT_R21.1101_Upper_Box_02"
        End If
      End If
    End If
    If frmBwtHeaderFooterDialog.chkInsertUpperPage = True Then
      If frmBwtHeaderFooterDialog.chkInsertInMainTextStory = False Then
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
        ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
      End If
      On Error Resume Next
      For Each oTmp In Templates
        s = sStartUp & "\" & oTmp
        Application.Templates(s).BuildingBlockEntries(sBuildingBlock2).Insert _
          Where:=Selection.Range, RichText:=True
      Next oTmp
      On Error GoTo 0
    End If
  Else
    If frmBwtHeaderFooterDialog.chkStudentForm = True Then
      If sDocType = "f2b" Then
      Else
        If sRotated = "" Then
          sBuildingBlock2 = nn & "2.104_Student_Box_01"
        ElseIf sRotated = "-" Then
          sBuildingBlock2 = nn & "2.104_Student_Box_02"
        End If
      End If
    End If
    If sBuildingBlock = nn & "2.104_EmptyFrame_01" _
    Or sBuildingBlock = nn & "2.104_EmptyFrame_02" _
    Or sBuildingBlock = nn & "2.104_EmptyNoCopy01" _
    Or sBuildingBlock = nn & "2.104_EmptyNoCopy02" _
    Or sBuildingBlock = nn & "2.104_F2a_01" _
    Or sBuildingBlock = nn & "2.104_F2a_02" _
    Or sBuildingBlock = nn & "2.104_NoCopy_F2a_01" _
    Or sBuildingBlock = nn & "2.104_NoCopy_F2a_02" _
    Or sBuildingBlock = nn & "2.104_Student_F2a_01" _
    Or sBuildingBlock = nn & "2.104_Student_F2a_02" _
    Or sBuildingBlock = nn & "2.104_EmptyStudent" Then
      If frmBwtHeaderFooterDialog.chkStudentForm = True _
      Or sDocType = "stud" Then
        If sBuildingBlock = nn & "2.104_EmptyStudent" Then
          sBuildingBlock2 = nn & "2.104_Student_Box_01"
        End If
        If frmBwtHeaderFooterDialog.chkInsertInMainTextStory = False Then
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
        End If
        On Error Resume Next
        For Each oTmp In Templates
          s = sStartUp & "\" & oTmp
          Application.Templates(s).BuildingBlockEntries(sBuildingBlock2).Insert _
            Where:=Selection.Range, RichText:=True
        Next oTmp
        On Error GoTo 0
      End If
    End If
    If sBuildingBlock = nn & "2.104_F2a_01" _
    Or sBuildingBlock = nn & "2.104_F2a_02" _
    Or sBuildingBlock = nn & "2.104_NoCopy_F2a_01" _
    Or sBuildingBlock = nn & "2.104_NoCopy_F2a_02" _
    Or sBuildingBlock = nn & "2.104_Student_F2a_01" _
    Or sBuildingBlock = nn & "2.104_Student_F2a_02" Then
      If frmBwtHeaderFooterDialog.chkStudentForm = True _
      And iProjectDocOption > 0 Then
          Dim n0001 As Single
          n0001 = 0.001
          Dim n0 As Single
          If sRotated = "" Then n0 = 0 Else n0 = n0001
          Dim nLeft3 As Single
          nLeft3 = 19.5 - nCor1
          Dim nLcor As Single, nTcor As Single
          nLcor = 0.04
          nTcor = 0.04
          Call AddTextBoxBWT("", False, nLeft3 + nLcor, 0.8 - nTcor, 1 - 2 * nLcor, 0.8 - n0 - 2 * nTcor, _
            g_strGostType2, 0, wdAlignParagraphCenter, 0, nCor1, sRotated, shp(k), nA)
          shp(k).TextFrame.TextRange.Select
          Call CreateWordField(sPageX)
          Selection.ShapeRange.Fill.ForeColor.RGB = RGB(255, 255, 255)
          Selection.ShapeRange.Fill.visible = msoTrue
          Selection.ShapeRange.Fill.Solid
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
          ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
      End If
    End If
  End If
  If blnFrame _
  And sDocType <> "title_ESPD" Then
    Select Case sDocType
      Case "a3 f2av"
        s = "BWTn_ESKD_A3_FrameV"
      Case "a3 f2ah"
        s = "BWTn_ESKD_A3_FrameH"
      Case "a3 f2ar"
        s = "BWTn_ESKD_A3_FrameR"
      Case Else
        If sRotated = "" Then
          If nA = 0 Then
            s = "BWTn_ESKD_A4_NoCopy_FrameV"
          Else
            s = "BWTn_ESKD_A4_CopyFrameV"
          End If
        Else
          If nA = 0 Then
            s = "BWTn_ESKD_A4_NoCopy_FrameH"
          Else
            s = "BWTn_ESKD_A4_CopyFrameH"
          End If
        End If
      End Select
    Call BwtInsertBuildingBlock(s)
  End If
  If blnFrame = True _
  And iProjectDocOption > 0 Then
    k = k + 1
    Select Case sDocType
      Case "a3 f2av"
        Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - nTopDistance - nT, 29.7 - nLeftMargin - nRightMargin, 0.6, g_strStyleBwtHeaderA4v, 0, _
          wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDHeaderA3v)
      Case "a3 f2ah", "a3 f2ar"
        Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - nTopDistance - nT, 21 * 2 - nLeftMargin - nRightMargin, 0.6, g_strStyleBwtHeaderA4v, 0, _
          wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDHeaderA3h)
      Case Else
        Call AddTextBoxBWT("", False, nLeftMargin, 29.7 - 0.5 - nTopDistance - nT, 21 - nLeftMargin - nRightMargin, 0.6, g_strStyleBwtHeaderA4v, 0, _
          wdAlignParagraphCenter, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDHeaderA4v)
    End Select
    shp(k).TextFrame.TextRange.Select
    If nT <> 0 Then
      Select Case sProjectDocPage
        Case "ВЦ"
          Selection.TypeText Text:=vbTab
          Call CreateWordField(sPageX)
          Selection.TypeText Text:=vbTab
          Call InsertField("DOCPROPERTY  """ & sProjectDocProperty & """")
        Case "ВП"
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:=vbTab
          Call CreateWordField(sPageX)
          Selection.Paragraphs(1).Range.Select
          Selection.Collapse
          Selection.MoveRight
          Call InsertField("DOCPROPERTY  """ & sProjectDocProperty & """")
        Case "НЦ", "НП"
          Selection.TypeText Text:=vbTab
          Selection.TypeText Text:=vbTab
          Selection.MoveLeft Unit:=wdCharacter, Count:=1
          Call InsertField("DOCPROPERTY  """ & sProjectDocProperty & """")
      End Select
    End If
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  If blnFrame = True _
  And iProjectDocOption > 0 _
  And (sProjectDocPage = "НЦ" Or sProjectDocPage = "НП") Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    k = k + 1
    Select Case sDocType
      Case "a3 f2av"
        Call AddTextBoxBWT("", False, nLeftMargin, nFooterDistance + nB, 29.7 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k), 0, True)
        Call ApplyIfExistStyle(g_strStylePDFooterA3v)
      Case "a3 f2ah", "a3 f2ar"
        Call AddTextBoxBWT("", False, nLeftMargin, nFooterDistance + nB, 21 * 2 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDFooterA3h)
      Case Else
        Call AddTextBoxBWT("", False, nLeftMargin, nFooterDistance + nB, 21 - nLeftMargin - nRightMargin, 0.6, _
          g_strStyleHF, 0, 0, 0, 0, sRotated, shp(k))
        Call ApplyIfExistStyle(g_strStylePDFooterA4v)
    End Select
    shp(k).TextFrame.TextRange.Select
    Call CreateWordField(sPageX)
    If sProjectDocPage = "НП" Then
      Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
    End If
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  Dim nTD As Single, nLD As Single
  If sBuildingBlock = nn & "2.104_F2a_03" _
  Or sBuildingBlock = nn & "2.104_EmptyFrame_03" Then
    nTD = 29.7 - 21
    nLD = 29.7 - 21
  ElseIf sBuildingBlock = nn & "2.104_A3_F2v" _
  Or sBuildingBlock = nn & "2.104_A3_F2av" Then
    nTD = 29.7 - 42
    nLD = 29.7 - 21
  ElseIf sBuildingBlock = nn & "2.104_A3_F2h" _
  Or sBuildingBlock = nn & "2.104_A3_F2ah" Then
    nTD = 0
    nLD = 42 - 21
  End If
  Select Case sBuildingBlock
    Case nn & "2.104_F2b_01"
      If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
        Call BwtInsertBuildingBlock("BWT_2.104_a4vb_copy_DP_box0")
      Else
        Call BwtInsertBuildingBlock("BWT_2.104_a4vb_copy_REF_box0")
      End If
    Case nn & "2.104_F2b_02"
      If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
        Call BwtInsertBuildingBlock("BWT_2.104_a4rb_copy_DP_box0")
      Else
        Call BwtInsertBuildingBlock("BWT_2.104_a4rb_copy_REF_box0")
      End If
    Case nn & "2.104_Student_F2b_01"
      If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
        Call BwtInsertBuildingBlock("BWT_2.104_a4vb_nocopy_DP_box0")
      Else
        Call BwtInsertBuildingBlock("BWT_2.104_a4vb_nocopy_REF_box0")
      End If
    Case nn & "2.104_Student_F2b_02"
      If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
        Call BwtInsertBuildingBlock("BWT_2.104_a4rb_nocopy_DP_box0")
      Else
        Call BwtInsertBuildingBlock("BWT_2.104_a4rb_nocopy_REF_box0")
      End If
  End Select
    Select Case sBuildingBlock
      Case nn & "2.104_EmptyFrame_02", nn & "2.104_EmptyNoCopy02", nn & "2.104_TitleNoCopy02", nn & "Title_04", nn & "2.104_Eng_F2_02"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_F2_DP_Perv")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_F2_DP_Sprav")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_F2_blank_Perv")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_F2_blank_Sprav")
        End If
    End Select
    Select Case sBuildingBlock
      Case nn & "Title_01"
        If frmBwtHeaderFooterDialog.chkDocpropertyESPD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box5")
        End If
    End Select
    Select Case sBuildingBlock
      Case nn & "2.104_F2a_01", nn & "2.104_EmptyFrame_01", nn & "2.104_EmptyFrame_02", nn & "Title_03", nn & "Title_04", _
      nn & "2.104_Eng_F2_01", nn & "2.104_Eng_F2_02", nn & "2.104_Eng_F2a_01"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_blank_box5")
        End If
      Case nn & "2.104_F2a_02", nn & "2.104_Eng_F2a_02"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_blank_box5")
        End If
      Case nn & "2.104_F2a_03", nn & "2.104_EmptyFrame_03"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_blank_box5")
        End If
      Case nn & "2.104_NoCopy_F2a_03", nn & "2.104_EmptyNoCopy03"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_blank_box5")
        End If
      Case nn & "2.104_F2b_01"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4vb_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4vb_copy_REF_box0")
        End If
      Case nn & "2.104_F2b_02"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4rb_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4rb_copy_REF_box0")
        End If
      Case nn & "2.104_NoCopy_F2a_01", nn & "2.104_EmptyNoCopy01", nn & "2.104_EmptyNoCopy02", nn & "2.104_TitleNoCopy01", nn & "2.104_TitleNoCopy02"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_blank_box5")
        End If
      Case nn & "2.104_NoCopy_F2a_02"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box0")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_REF_box0")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_blank_box5")
        End If
      Case nn & "2.104_Student_F2a_01"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_REF_box0")
        End If
      Case nn & "2.104_Student_F2a_02"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_nocopy_REF_box0")
        End If
      Case nn & "2.104_A3_F2av", nn & "2.104_A3_F2v", nn & "2.104_Eng_A3_F2av", nn & "2.104_Eng_A3_F2v"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_blank_box5")
        End If
      Case nn & "2.104_A3_F2ah", nn & "2.104_A3_F2h", nn & "2.104_Eng_A3_F2ah", nn & "2.104_Eng_A3_F2h"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_blank_box5")
        End If
        Case nn & "2.104_A3_F2ar"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_DP_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_DP_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_DP_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_DP_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_DP_box5")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_blank_box1")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_blank_box2")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_blank_box3")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_blank_box4")
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_blank_box5")
        End If
    End Select
    Select Case sBuildingBlock
      Case nn & "2.104_F2a_01", nn & "2.104_Eng_F2a_01"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_copy_REF_box0")
        End If
      Case nn & "2.104_F2a_02", nn & "2.104_Eng_F2a_02"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ra_copy_REF_box0")
        End If
      Case nn & "2.104_F2a_03"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_copy_REF_box0")
        End If
      Case nn & "2.104_NoCopy_F2a_03", nn & "2.104_Student_F2a_03"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4ha_nocopy_REF_box0")
        End If
      Case nn & "2.104_NoCopy_F2a_01"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a4va_nocopy_REF_box0")
        End If
      Case nn & "2.104_A3_F2av", nn & "2.104_Eng_A3_F2av"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a3va_copy_REF_box0")
        End If
      Case nn & "2.104_A3_F2ah", nn & "2.104_Eng_A3_F2ah"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a3ha_copy_REF_box0")
        End If
      Case nn & "2.104_A3_F2ar"
        If frmBwtHeaderFooterDialog.chkDocpropertyESKD.Value Then
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_DP_box0")
        Else
          Call BwtInsertBuildingBlock("BWT_2.104_a3ra_copy_REF_box0")
        End If
    End Select
  Select Case sBuildingBlock
    Case "BWT_R21.1101_F5_01", "BWT_R21.1101_CopyF5_01", "BWT_R21.1101_F5_02", "BWT_R21.1101_CopyF5_02", _
          "BWT_R21.1101_F6_01", "BWT_R21.1101_CopyF6_01"
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_DP_box1")
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_DP_box2")
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_DP_box3")
    Case "BWT_R21.1101_F6_02", "BWT_R21.1101_CopyF6_02"
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4ra_DP_box1")
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4ra_DP_box2")
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4ra_DP_box3")
  End Select
  Select Case sBuildingBlock
    Case "BWT_R_21.1101-2013_Title_02", "BWT_R_21.1101-2013_Title_03"
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_noform_DP_box1")
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_noform_DP_box2")
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_noform_DP_box3")
  End Select
  Select Case sBuildingBlock
    Case "BWT_R21.1101_F6_01", "BWT_R21.1101_CopyF6_01"
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_DP_box0")
    Case "BWT_R21.1101_F6_02", "BWT_R21.1101_CopyF6_02"
      Call BwtInsertBuildingBlock("BWT_R21.1101_a4ra_DP_box0")
  End Select
  If frmBwtHeaderFooterDialog.chkFilename.Value Then
    Select Case sBuildingBlock
      Case "BWT_R21.1101_F5_01", "BWT_R21.1101_CopyF5_01", "BWT_R21.1101_F5_02", "BWT_R21.1101_CopyF5_02", "BWT_R21.1101_F6_01", "BWT_R21.1101_CopyF6_01"
        Call BwtInsertBuildingBlock("BWT_R21.1101_a4va_DP_FILENAME")
      Case "BWT_R21.1101_F6_02", "BWT_R21.1101_CopyF6_02"
        Call BwtInsertBuildingBlock("BWT_R21.1101_a4ra_DP_FILENAME")
    End Select
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
End Sub
Sub MemoryHeaderFooterDialogTab(blnRead As Boolean, varMultiPageIndex)
  Static V1
  If IsEmpty(V1) Then V1 = 0
  If blnRead Then
    varMultiPageIndex = V1
  Else
    V1 = varMultiPageIndex
  End If
End Sub
Function MemoryHeaderFooterDialogDevXY(blnRead As Boolean, _
     ByRef varFormLeftPosition, ByRef varFormTopPosition) As Boolean
Static V1, V2
  MemoryHeaderFooterDialogDevXY = True
  If blnRead Then
    If IsEmpty(V1) Then MemoryHeaderFooterDialogDevXY = False Else varFormLeftPosition = V1
    If IsEmpty(V2) Then MemoryHeaderFooterDialogDevXY = False Else varFormTopPosition = V2
  Else
    If IsEmpty(varFormLeftPosition) Then MemoryHeaderFooterDialogDevXY = False Else V1 = varFormLeftPosition
    If IsEmpty(varFormTopPosition) Then MemoryHeaderFooterDialogDevXY = False Else V2 = varFormTopPosition
  End If
End Function
Function MemoryHeaderFooterDialogXY(blnRead As Boolean, _
     ByRef varFormLeftPosition, ByRef varFormTopPosition) As Boolean
Static V1, V2
  MemoryHeaderFooterDialogXY = True
  If blnRead Then
    If IsEmpty(V1) Then MemoryHeaderFooterDialogXY = False Else varFormLeftPosition = V1
    If IsEmpty(V2) Then MemoryHeaderFooterDialogXY = False Else varFormTopPosition = V2
  Else
    If IsEmpty(varFormLeftPosition) Then MemoryHeaderFooterDialogXY = False Else V1 = varFormLeftPosition
    If IsEmpty(varFormTopPosition) Then MemoryHeaderFooterDialogXY = False Else V2 = varFormTopPosition
  End If
End Function
Sub TestSelectionInformation()
Dim R As Range
  Select Case Selection.StoryType
    Case wdMainTextStory
      MsgBox "Основное тело документа"
    Case wdEvenPagesFooterStory, wdFirstPageFooterStory, wdPrimaryFooterStory, _
        wdEvenPagesHeaderStory, wdFirstPageHeaderStory, wdPrimaryHeaderStory
      MsgBox "Колонтитул"
    Case wdTextFrameStory
      MsgBox "Надпись"
      Selection.Collapse
      Set R = Selection.Range
      ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
      R.Select
    Case Else
      MsgBox "Другое"
  End Select
End Sub
Sub InsertInvisibleTable(nTop As Single, nCor1 As Single, Optional ByVal x)
Dim nA As Single
  nA = 0.3
  If KeyPressed(VK_CONTROL) Then
    Exit Sub
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=1, _
    NumColumns:=1, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
    .Columns.Width = CentimetersToPoints(21 - 2.5 - nCor1)
    On Error Resume Next
    .Style = g_strTableStyleInvisible
    On Error GoTo 0
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    If IsMissing(x) Then
      .Columns(1).Width = CentimetersToPoints(21 - 2.5 - nCor1)
      .Rows(1).Height = CentimetersToPoints(nTop)
    Else
      .Columns(1).Width = CentimetersToPoints(nTop)
      .Rows(1).Height = CentimetersToPoints(21 - 2.5 - nCor1)
    End If
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    If IsMissing(x) Then
      .HorizontalPosition = CentimetersToPoints(2)
      .VerticalPosition = CentimetersToPoints(29.7 - (nTop + 0.5 + nCor1 + nA))
    Else
      .HorizontalPosition = CentimetersToPoints(0.5 + nCor1 + nA)
      .VerticalPosition = CentimetersToPoints(2)
    End If
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection.Tables(1)
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
  End With
  Selection.TypeText Text:="?"
  Selection.TypeBackspace
  If Not IsMissing(x) Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    ActiveDocument.Tables.Add Range:=Selection.Range, _
      NumRows:=1, _
      NumColumns:=1, _
      DefaultTableBehavior:=wdWord9TableBehavior, _
      AutoFitBehavior:=wdAutoFitFixed
    With Selection.Tables(1)
      .ApplyStyleHeadingRows = True
      .ApplyStyleLastRow = False
      .ApplyStyleFirstColumn = True
      .ApplyStyleLastColumn = False
      .ApplyStyleRowBands = True
      .ApplyStyleColumnBands = False
      .Rows.HeightRule = wdRowHeightExactly
      On Error Resume Next
      .Style = g_strTableStyleInvisible
      On Error GoTo 0
    End With
    With Selection.Tables(1)
      .TopPadding = CentimetersToPoints(0)
      .BottomPadding = CentimetersToPoints(0)
      .LeftPadding = CentimetersToPoints(0)
      .RightPadding = CentimetersToPoints(0)
      .Spacing = 0
      .AllowPageBreaks = True
      .AllowAutoFit = False
      .Columns(1).Width = CentimetersToPoints(29.7 - 1 - 2 * nCor1)
      .Rows(1).Height = CentimetersToPoints(1.2 + 0.4)
      .Select
      Selection.Orientation = wdTextOrientationHorizontal
      On Error Resume Next
      Call ApplyBwtStyle(g_strGostType2)
      On Error GoTo 0
    End With
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
    Selection.Font.Size = 10
    With Selection.Tables(1).Rows
      .WrapAroundText = True
      .HorizontalPosition = CentimetersToPoints(0.5 + nCor1)
      .VerticalPosition = CentimetersToPoints(0.8)
      .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
      .RelativeVerticalPosition = wdRelativeVerticalPositionPage
      .DistanceLeft = CentimetersToPoints(0)
      .DistanceRight = CentimetersToPoints(0)
      .DistanceTop = CentimetersToPoints(0)
      .DistanceBottom = CentimetersToPoints(0)
      .AllowOverlap = True
    End With
    With Selection.Tables(1)
      .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Borders(wdBorderRight).LineStyle = wdLineStyleNone
      .Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    End With
  End If
End Sub
Sub InsertLeftBottomTableAsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nLineWeight
Dim shp As Shape
  nCor2 = 0.052917
  nLineWeight = wdLineWidth150pt
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=5, _
    NumColumns:=2, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(0.5)
    .Columns(2).Width = CentimetersToPoints(0.7)
    .Rows(1).Height = CentimetersToPoints(3.5 - nCor2)
    .Rows(2).Height = CentimetersToPoints(2.5 - nCor2)
    .Rows(3).Height = CentimetersToPoints(2.5 - nCor2)
    .Rows(4).Height = CentimetersToPoints(3.5 - nCor2)
    .Rows(5).Height = CentimetersToPoints(2.5 - nCor2)
    .Cell(1, 1).Range.Text = "Подп. и дата"
    .Cell(2, 1).Range.Text = "Инв. № дубл."
    .Cell(3, 1).Range.Text = "Взам. инв. №"
    .Cell(4, 1).Range.Text = "Подп. и дата"
    .Cell(5, 1).Range.Text = "Инв. № подл."
    .Select
    Selection.Orientation = wdTextOrientationUpward
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(0.8 + nCor2 / 2)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (14.5 + 0.5 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
End Sub
Sub InsertLeftTopTableAsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nLineWeight
Dim shp As Shape
  nCor1 = 0.2
  nCor2 = 0.052917
  nLineWeight = wdLineWidth150pt
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=2, _
    NumColumns:=2, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(0.5)
    .Columns(2).Width = CentimetersToPoints(0.7)
    .Rows(1).Height = CentimetersToPoints(6 - nCor2)
    .Rows(2).Height = CentimetersToPoints(6 - nCor2)
    .Cell(1, 1).Range.Text = "Перв. примен."
    .Cell(2, 1).Range.Text = "Справ. №"
    .Select
    Selection.Orientation = wdTextOrientationUpward
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(0.8 + nCor2 / 2)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(0 + 0.5 + nCor1 + nCor2 / 2)
    .VerticalPosition = CentimetersToPoints(0.5 + nCor1 - nCor2 / 2)
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
End Sub
Sub InsertBottomTable1LeftHalfAsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
Dim i As Integer
Dim j As Integer
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=8, _
    NumColumns:=5, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(0.7)
    .Columns(2).Width = CentimetersToPoints(1)
    .Columns(3).Width = CentimetersToPoints(2.3)
    .Columns(4).Width = CentimetersToPoints(1.5)
    .Columns(5).Width = CentimetersToPoints(1)
    .Rows(1).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(2).Height = CentimetersToPoints(0.5 - nCor2 / 2 + nCor3 / 2)
    .Rows(3).Height = CentimetersToPoints(0.5)
    .Rows(4).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(5).Height = CentimetersToPoints(0.5 + nCor3 / 2)
    .Rows(6).Height = CentimetersToPoints(0.5)
    .Rows(7).Height = CentimetersToPoints(0.5)
    .Rows(8).Height = CentimetersToPoints(0.5)
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (4 + 0.5 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(3, 1).Range.Text = "Изм."
    .Cell(3, 1).Range.Select
    Selection.Font.Spacing = -1
    .Cell(3, 2).Range.Text = "Лист"
    .Cell(3, 3).Range.Text = "№ докум."
    .Cell(3, 4).Range.Text = "Подп."
    .Cell(3, 5).Range.Text = "Дата"
    .Cell(4, 1).Range.Text = "Разраб."
    .Cell(5, 1).Range.Text = "Пров."
    .Cell(7, 1).Range.Text = "Н. контр."
    .Cell(8, 1).Range.Text = "Утв."
    For i = 1 To 7
      If i <> 2 And i <> 3 Then
        For j = 1 To 5
          .Cell(i, j).Borders(wdBorderBottom).LineWidth = nLineWeight2
        Next j
      End If
    Next i
    For i = 4 To 8
      .Cell(Row:=i, Column:=1).Merge MergeTo:=.Cell(Row:=i, Column:=2)
    Next i
    For i = 4 To 8
      For j = 1 To 2
        .Cell(i, j).Select
        .Cell(i, j).LeftPadding = CentimetersToPoints(0.05)
        .Cell(i, j).RightPadding = CentimetersToPoints(0.05)
        Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
      Next j
    Next i
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
  End With
End Sub
Sub InsertBottomTable1RightHalfAsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
Dim i As Integer
Dim j As Integer
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=4, _
    NumColumns:=6, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(7 - nCor1 - nCor2 / 2)
    .Columns(2).Width = CentimetersToPoints(0.5)
    .Columns(3).Width = CentimetersToPoints(0.5)
    .Columns(4).Width = CentimetersToPoints(0.5)
    .Columns(5).Width = CentimetersToPoints(1.5)
    .Columns(6).Width = CentimetersToPoints(2)
    .Rows(1).Height = CentimetersToPoints(1.5)
    .Rows(2).Height = CentimetersToPoints(0.5)
    .Rows(3).Height = CentimetersToPoints(0.5)
    .Rows(4).Height = CentimetersToPoints(1.5)
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 + 6.5 + nCor2 / 2 - nCor3)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (4 + 0.5 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(2, 2).Range.Text = "Лит."
    .Cell(2, 5).Range.Text = "Лист"
    .Cell(3, 5).Range.Select
    Call InsertField("PAGE")
    .Cell(2, 6).Range.Text = "Листов"
    .Cell(3, 6).Range.Select
    Call InsertField("NUMPAGES")
    .Cell(3, 2).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(3, 3).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(Row:=2, Column:=2).Merge MergeTo:=.Cell(Row:=2, Column:=4)
    .Cell(Row:=4, Column:=2).Merge MergeTo:=.Cell(Row:=4, Column:=6)
    .Cell(Row:=2, Column:=1).Merge MergeTo:=.Cell(Row:=4, Column:=1)
    .Cell(Row:=1, Column:=1).Merge MergeTo:=.Cell(Row:=1, Column:=6)
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Borders(wdBorderRight).LineStyle = wdLineStyleNone
  End With
End Sub
Sub InsertBottomTable1ApproximateAsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
Dim i As Integer
Dim j As Integer
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=8, _
    NumColumns:=11, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(0.7)
    .Columns(2).Width = CentimetersToPoints(1)
    .Columns(3).Width = CentimetersToPoints(2.3)
    .Columns(4).Width = CentimetersToPoints(1.5)
    .Columns(5).Width = CentimetersToPoints(1)
    .Columns(6).Width = CentimetersToPoints(7 - nCor1)
    .Columns(7).Width = CentimetersToPoints(0.5)
    .Columns(8).Width = CentimetersToPoints(0.5)
    .Columns(9).Width = CentimetersToPoints(0.5)
    .Columns(10).Width = CentimetersToPoints(1.5)
    .Columns(11).Width = CentimetersToPoints(2)
    .Rows(1).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(2).Height = CentimetersToPoints(0.5 - nCor2 / 2 + nCor3 / 2)
    .Rows(3).Height = CentimetersToPoints(0.5)
    .Rows(4).Height = CentimetersToPoints(0.5)
    .Rows(5).Height = CentimetersToPoints(0.5)
    .Rows(6).Height = CentimetersToPoints(0.5)
    .Rows(7).Height = CentimetersToPoints(0.5)
    .Rows(8).Height = CentimetersToPoints(0.5)
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 + nCor2 / 2)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (4 + 0.5 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(3, 1).Range.Text = "Изм."
    .Cell(3, 1).Range.Select
    Selection.Font.Spacing = -1
    .Cell(3, 2).Range.Text = "Лист"
    .Cell(3, 3).Range.Text = "№ докум."
    .Cell(3, 4).Range.Text = "Подп."
    .Cell(3, 5).Range.Text = "Дата"
    .Cell(4, 1).Range.Text = "Разраб."
    .Cell(5, 1).Range.Text = "Пров."
    .Cell(7, 1).Range.Text = "Н. контр."
    .Cell(8, 1).Range.Text = "Утв."
    .Cell(4, 7).Range.Text = "Лит."
    .Cell(4, 10).Range.Text = "Лист"
    .Cell(5, 10).Range.Select
    Call InsertField("PAGE")
    .Cell(4, 11).Range.Text = "Листов"
    .Cell(5, 11).Range.Select
    Call InsertField("NUMPAGES")
    For i = 1 To 7
      If i <> 2 And i <> 3 Then
        For j = 1 To 5
          .Cell(i, j).Borders(wdBorderBottom).LineWidth = nLineWeight2
        Next j
      End If
    Next i
    .Cell(5, 7).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(5, 8).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(Row:=4, Column:=7).Merge MergeTo:=.Cell(Row:=4, Column:=9)
    .Cell(Row:=6, Column:=7).Merge MergeTo:=.Cell(Row:=8, Column:=11)
    .Cell(Row:=4, Column:=6).Merge MergeTo:=.Cell(Row:=8, Column:=6)
    .Cell(Row:=1, Column:=6).Merge MergeTo:=.Cell(Row:=3, Column:=11)
    For i = 4 To 8
      .Cell(Row:=i, Column:=1).Merge MergeTo:=.Cell(Row:=i, Column:=2)
    Next i
    For i = 4 To 8
      For j = 1 To 2
        .Cell(i, j).Select
        .Cell(i, j).LeftPadding = CentimetersToPoints(0.05)
        .Cell(i, j).RightPadding = CentimetersToPoints(0.05)
        Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
      Next j
    Next i
  End With
End Sub
Sub InsertBottomTable1ExactAsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
Dim i As Integer
Dim j As Integer
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=8 + 2, _
    NumColumns:=11, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(0.7)
    .Columns(2).Width = CentimetersToPoints(1)
    .Columns(3).Width = CentimetersToPoints(2.3)
    .Columns(4).Width = CentimetersToPoints(1.5)
    .Columns(5).Width = CentimetersToPoints(1)
    .Columns(6).Width = CentimetersToPoints(7 - nCor1)
    .Columns(7).Width = CentimetersToPoints(0.5)
    .Columns(8).Width = CentimetersToPoints(0.5)
    .Columns(9).Width = CentimetersToPoints(0.5)
    .Columns(10).Width = CentimetersToPoints(1.5)
    .Columns(11).Width = CentimetersToPoints(2)
    .Rows(1).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(2).Height = CentimetersToPoints(0.5 - nCor2 / 2 + nCor3 / 2)
    .Rows(3).Height = CentimetersToPoints(0.5)
    .Rows(4).Height = CentimetersToPoints(0.5 - nCor3)
    .Rows(5).Height = CentimetersToPoints(nCor3)
    .Rows(6).Height = CentimetersToPoints(0.5 - nCor2 / 2 - nCor3 / 2)
    .Rows(7).Height = CentimetersToPoints(nCor3 / 2)
    .Rows(8).Height = CentimetersToPoints(0.5)
    .Rows(9).Height = CentimetersToPoints(0.5)
    .Rows(10).Height = CentimetersToPoints(0.5 - nCor2 / 2 + nCor3 / 2)
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 + nCor2 / 2)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (4 + 0.5 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(3, 1).Range.Text = "Изм."
    .Cell(3, 1).Range.Select
    Selection.Font.Spacing = -1
    .Cell(3, 2).Range.Text = "Лист"
    .Cell(3, 3).Range.Text = "№ докум."
    .Cell(3, 4).Range.Text = "Подп."
    .Cell(3, 5).Range.Text = "Дата"
    .Cell(4, 1).Range.Text = "Разраб."
    .Cell(5 + 2, 1).Range.Text = "Пров."
    .Cell(7 + 2, 1).Range.Text = "Н. контр."
    .Cell(8 + 2, 1).Range.Text = "Утв."
    .Cell(4, 7).Range.Text = "Лит."
    .Cell(4, 10).Range.Text = "Лист"
    .Cell(5, 10).Range.Select
    Call InsertField("PAGE")
    .Cell(4, 11).Range.Text = "Листов"
    .Cell(5, 11).Range.Select
    Call InsertField("NUMPAGES")
    For i = 1 To 7 + 2
      Select Case i
        Case 1, 5, 7, 8, 9
          For j = 1 To 5
            .Cell(i, j).Borders(wdBorderBottom).LineWidth = nLineWeight2
          Next j
        Case 4, 6
          For j = 1 To 5
            .Cell(i, j).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
          Next j
      End Select
    Next i
    .Cell(5, 7).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(5, 8).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(6, 7).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(6, 8).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(Row:=6 + 1, Column:=7).Merge MergeTo:=.Cell(Row:=8 + 2, Column:=11)
    .Cell(Row:=4, Column:=7).Merge MergeTo:=.Cell(Row:=4, Column:=9)
    For j = 7 To 9 + 2
      .Cell(Row:=5, Column:=j).Merge MergeTo:=.Cell(Row:=6, Column:=j)
    Next j
    .Cell(Row:=4, Column:=6).Merge MergeTo:=.Cell(Row:=8 + 2, Column:=6)
    .Cell(Row:=1, Column:=6).Merge MergeTo:=.Cell(Row:=3, Column:=11)
    For i = 4 To 8 + 2
      .Cell(Row:=i, Column:=1).Merge MergeTo:=.Cell(Row:=i, Column:=2)
    Next i
    For i = 4 To 8 + 2
      For j = 1 To 2
        .Cell(i, j).Select
        .Cell(i, j).LeftPadding = CentimetersToPoints(0.05)
        .Cell(i, j).RightPadding = CentimetersToPoints(0.05)
        Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
      Next j
    Next i
    For j = 1 To 4
      .Cell(Row:=6, Column:=j).Merge MergeTo:=.Cell(Row:=7, Column:=j)
      .Cell(Row:=4, Column:=j).Merge MergeTo:=.Cell(Row:=5, Column:=j)
    Next j
  End With
End Sub
Sub DetermineBasicLegendCorrection(ByRef nLD As Single, ByRef nTD As Single)
Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With ActiveDocument.Sections(lng1).PageSetup
    If Abs(.PageWidth - CentimetersToPoints(21)) <= 1 Then
      nLD = 0
    ElseIf Abs(.PageWidth - CentimetersToPoints(29.7)) <= 1 Then
      nLD = 29.7 - 21
    ElseIf Abs(.PageWidth - CentimetersToPoints(42)) <= 1 Then
      nLD = 42 - 21
    End If
    If Abs(.PageHeight - CentimetersToPoints(21)) <= 1 Then
      nTD = 29.7 - 21
    ElseIf Abs(.PageHeight - CentimetersToPoints(29.7)) <= 1 Then
      nTD = 0
    ElseIf Abs(.PageHeight - CentimetersToPoints(42)) <= 1 Then
      nTD = 29.7 - 42
    End If
  End With
End Sub
Sub BasicLegendTableF2Move( _
  nLD As Single, _
  nTD As Single, _
  blnAdditionalTextBox As Boolean, _
  blnThinLine As Boolean, _
  Optional nTopShift As Single)
Dim nProtectInterval As Single
  nProtectInterval = 0.5
Dim nA As Single
  nA = 0.3
Dim n As Integer
Dim d As Single
  If blnAdditionalTextBox = True Then
    n = 2
    d = 1.4 + 0.8
  Else
    n = 0
    d = 0
  End If
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Select
Dim nCorL As Single, nCorT As Single
  If blnThinLine Then
    nCorL = 0.02
    If nLD = 42 - 21 Then
      nCorL = nCorL + 0.01
    End If
    nCorT = 0
  Else
    nCorL = 0
    nCorT = 0.02
  End If
  With Selection.Tables(1).Rows
    .HorizontalPosition = CentimetersToPoints(2 - 0.05 - nCor2 / 2 + nLD + nCorL)
    .VerticalPosition = CentimetersToPoints(29.7 + nTopShift - (4 + 0.5 + nCor1 + nCor2 / 2 + nProtectInterval + d - nCor3 + nA + nTD) - nCorT)
  End With
  Dim iProjectDocOption As Integer
  iProjectDocOption = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
  If frmBwtHeaderFooterDialog.chkStudentForm = True _
  And iProjectDocOption > 0 Then
    Dim sSectionBookmark1 As String
    sSectionBookmark1 = "s" & iProjectDocOption
    Dim sPageX As String
    sPageX = "{ = { PAGE }-{ PAGEREF " & sSectionBookmark1 & " } }"
    Dim sSectionBookmark2
    sSectionBookmark2 = "s" & (iProjectDocOption + 1)
    Dim sNumpagesX As String
    sNumpagesX = "{ IF { PAGEREF " & sSectionBookmark2 _
      & " } = { PAGEREF absent } { ={ NUMPAGES }-{ PAGEREF " & sSectionBookmark1 _
      & " } } { { PAGEREF " & sSectionBookmark2 _
      & " }-{ PAGEREF " & sSectionBookmark1 _
      & " } } }"
    If blnAdditionalTextBox = True Then
      Selection.Tables(1).Cell(8, 10).Range.Delete
      Call CreateWordField(sPageX)
      Selection.Tables(1).Cell(8, 11).Range.Select
      Selection.Tables(1).Cell(8, 11).Range.Delete
      Call CreateWordField(sNumpagesX)
    Else
      Selection.Tables(1).Cell(6, 10).Range.Delete
      Call CreateWordField(sPageX)
      Selection.Tables(1).Cell(6, 11).Range.Select
      Selection.Tables(1).Cell(6, 11).Range.Delete
      Call CreateWordField(sNumpagesX)
    End If
  End If
  Selection.Tables(1).Select
End Sub
Sub BasicLegendTableSPDSMove(nLD As Single, nTD As Single, blnAdditionalTextBox As Boolean, Optional nTopShift As Single)
Dim nProtectInterval As Single
  nProtectInterval = 0.5
Dim nA As Single
  nA = 0.3
Dim n As Integer
Dim d As Single
  If blnAdditionalTextBox = True Then
    n = 1
    d = 1
  Else
    n = 0
    d = 0
  End If
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nCor4 As Single
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nCor4 = 0.2
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Select
  With Selection.Tables(1).Rows
    .HorizontalPosition = CentimetersToPoints(2 - 0.05 - nCor2 / 2 + nCor4 + nLD)
    .VerticalPosition = CentimetersToPoints(29.7 - (4 + 0.5 + nCor1 + nCor2 / 2 + nProtectInterval + d - nCor3 + nA + nTD))
  End With
  Selection.Tables(1).Select
End Sub
Sub InsertFacsimileIntoBasicLegend()
Dim sBlockName As String
Dim k As Integer
  Call SetTemplateFacsimile
  k = fncGetProperty(ActiveDocument, "FacsimileOption", 1)
  Select Case k
    Case 0
      sBlockName = ""
    Case 1
      sBlockName = fncGetProperty(g_Template, "Facsimile1")
    Case 2
      sBlockName = fncGetProperty(g_Template, "Facsimile2")
    Case 3
      sBlockName = fncGetProperty(g_Template, "Facsimile3")
    Case 4
      sBlockName = fncGetProperty(g_Template, "Facsimile4")
    Case 5
      sBlockName = fncGetProperty(g_Template, "Facsimile5")
    Case 6
      sBlockName = fncGetProperty(g_Template, "Facsimile6")
    Case 7
      sBlockName = fncGetProperty(g_Template, "Facsimile7")
    Case 8
      sBlockName = fncGetProperty(g_Template, "Facsimile8")
    Case 9
      sBlockName = fncGetProperty(g_Template, "Facsimile9")
    Case 10
      sBlockName = fncGetProperty(g_Template, "Facsimile10")
    Case 11
      sBlockName = fncGetProperty(g_Template, "Facsimile11")
    Case 12
      sBlockName = fncGetProperty(g_Template, "Facsimile12")
  End Select
  ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Select
  Call InsertFacsimile(sBlockName)
End Sub
Sub InsertBasicLegendTableF2a()
Application.ScreenUpdating = False
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=4, _
    NumColumns:=7 + 1, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).PreferredWidth = CentimetersToPoints(0.05)
    .Columns(2).PreferredWidth = CentimetersToPoints(0.7)
    .Columns(3).PreferredWidth = CentimetersToPoints(1)
    .Columns(4).PreferredWidth = CentimetersToPoints(2.3)
    .Columns(5).PreferredWidth = CentimetersToPoints(1.5)
    .Columns(6).PreferredWidth = CentimetersToPoints(1)
    .Columns(7).PreferredWidth = CentimetersToPoints(11 - nCor1)
    .Columns(8).PreferredWidth = CentimetersToPoints(1)
    .Rows(1).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(2).Height = CentimetersToPoints(0.2 - nCor2 / 2 + nCor3 / 2)
    .Rows(3).Height = CentimetersToPoints(0.3)
    .Rows(4).Height = CentimetersToPoints(0.5)
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 - 0.05 - nCor2 / 2)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (1.5 + 0.5 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(4, 1 + 1).Range.Text = "Изм."
    .Cell(4, 1 + 1).Range.Select
    Selection.Font.Spacing = -1
    .Cell(4, 1 + 1).LeftPadding = CentimetersToPoints(0.05)
    .Cell(4, 2 + 1).Range.Text = "Лист"
    .Cell(4, 3 + 1).Range.Text = "№ докум."
    .Cell(4, 4 + 1).Range.Text = "Подп."
    .Cell(4, 5 + 1).Range.Text = "Дата"
    .Cell(1, 7 + 1).Range.Text = "Лист"
    .Cell(4, 7 + 1).Range.Select
    Call InsertField("PAGE")
    .Cell(1, 6 + 1).Select
    Selection.Font.Size = 14
    .Cell(1, 6 + 1).LeftPadding = CentimetersToPoints(0.05)
    .Cell(1, 6 + 1).RightPadding = CentimetersToPoints(0.05)
    Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
    Call BwtFontReset
    .Cell(1, 1 + 1).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 2 + 1).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 3 + 1).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 4 + 1).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 5 + 1).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(2, 1 + 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 2 + 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 3 + 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 4 + 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 5 + 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
  End With
  With Selection.Tables(1)
    .Cell(Row:=1, Column:=6 + 1).Merge MergeTo:=.Cell(Row:=4, Column:=6 + 1)
    .Cell(Row:=1, Column:=7 + 1).Merge MergeTo:=.Cell(Row:=2, Column:=7 + 1)
    .Cell(Row:=3, Column:=7 + 1).Merge MergeTo:=.Cell(Row:=4, Column:=7 + 1)
    .Cell(Row:=2, Column:=1 + 1).Merge MergeTo:=.Cell(Row:=3, Column:=1 + 1)
    .Cell(Row:=2, Column:=2 + 1).Merge MergeTo:=.Cell(Row:=3, Column:=2 + 1)
    .Cell(Row:=2, Column:=3 + 1).Merge MergeTo:=.Cell(Row:=3, Column:=3 + 1)
    .Cell(Row:=2, Column:=4 + 1).Merge MergeTo:=.Cell(Row:=3, Column:=4 + 1)
    .Cell(Row:=2, Column:=5 + 1).Merge MergeTo:=.Cell(Row:=3, Column:=5 + 1)
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(1, 1).Merge MergeTo:=.Cell(4, 1)
    .Cell(1, 1).Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Cell(1, 1).Borders(wdBorderTop).LineStyle = wdLineStyleNone
  End With
End Sub
Sub InsertBasicLegendTableESKD(blnAdditionalTextBox As Boolean, Optional x)
Application.ScreenUpdating = False
  If Selection.Information(wdWithInTable) Then
    MsgBox "Выделение должно быть вне таблицы. Завершение макроса."
    Exit Sub
  End If
Dim nA As Single
  If IsMissing(x) Then
    nA = 0.3
  Else
    nA = 0
  End If
Dim n As Integer
Dim d As Single
  If blnAdditionalTextBox = True Then
    n = 2
    d = 1.4 + 0.8
  Else
    n = 0
    d = 0
  End If
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nCor4 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
Dim i As Integer
Dim j As Integer
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nCor4 = 0.2
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=11 + n, _
    NumColumns:=13, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).PreferredWidth = CentimetersToPoints(0.05)
    .Columns(2).PreferredWidth = CentimetersToPoints(0.7)
    .Columns(3).PreferredWidth = CentimetersToPoints(1)
    .Columns(4).PreferredWidth = CentimetersToPoints(2.3)
    .Columns(5).PreferredWidth = CentimetersToPoints(1.5)
    .Columns(6).PreferredWidth = CentimetersToPoints(1)
    .Columns(7).PreferredWidth = CentimetersToPoints(7 - nCor1 - nCor4)
    .Columns(8).PreferredWidth = CentimetersToPoints(0.5)
    .Columns(9).PreferredWidth = CentimetersToPoints(0.5)
    .Columns(10).PreferredWidth = CentimetersToPoints(0.5)
    .Columns(11).PreferredWidth = CentimetersToPoints(1.5)
    .Columns(12).PreferredWidth = CentimetersToPoints(2)
    .Columns(13).PreferredWidth = CentimetersToPoints(0.05)
    .Rows(1).Height = CentimetersToPoints(1)
    If n = 2 Then
      .Rows(2).Height = CentimetersToPoints(1.4)
      .Rows(3).Height = CentimetersToPoints(0.8)
    End If
    .Rows(2 + n).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(3 + n).Height = CentimetersToPoints(0.5 - nCor2 / 2 + nCor3 / 2)
    .Rows(4 + n).Height = CentimetersToPoints(0.5)
    .Rows(5 + n).Height = CentimetersToPoints(0.5 - nCor3)
    .Rows(6 + n).Height = CentimetersToPoints(nCor3)
    .Rows(7 + n).Height = CentimetersToPoints(0.5 - nCor2 / 2 - nCor3 / 2)
    .Rows(8 + n).Height = CentimetersToPoints(nCor3 / 2)
    .Rows(9 + n).Height = CentimetersToPoints(0.5)
    .Rows(10 + n).Height = CentimetersToPoints(0.5)
    .Rows(11 + n).Height = CentimetersToPoints(0.5 - nCor2 / 2 + nCor3 / 2)
    .Rows(11 + n).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 - 0.05 - nCor2 / 2 + nCor4)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (4 + 0.5 + nCor1 + nCor2 / 2 + 1 + d - nCor3 + nA))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(4 + n, 2).Range.Text = "Изм."
    .Cell(4 + n, 2).Range.Select
    Selection.Font.Spacing = -1
    .Cell(4 + n, 3).Range.Text = "Лист"
    .Cell(4 + n, 4).Range.Text = "№ докум."
    .Cell(4 + n, 5).Range.Text = "Подп."
    .Cell(4 + n, 6).Range.Text = "Дата"
    .Cell(5 + n, 2).Range.Text = "Разраб."
    .Cell(8 + n, 2).Range.Text = "Пров."
    .Cell(10 + n, 2).Range.Text = "Н. контр."
    .Cell(11 + n, 2).Range.Text = "Утв."
    .Cell(5 + n, 8).Range.Text = "Лит."
    .Cell(5 + n, 11).Range.Text = "Лист"
    .Cell(6 + n, 11).Range.Select
    Call InsertField("PAGE")
    .Cell(5 + n, 12).Range.Text = "Листов"
    .Cell(6 + n, 12).Range.Select
    Call InsertField("NUMPAGES")
    For i = 2 + n To 10 + n
      Select Case i
        Case 2 + n, 6 + n, 8 + n, 9 + n, 10 + n
          For j = 1 To 6
            .Cell(i, j).Borders(wdBorderBottom).LineWidth = nLineWeight2
          Next j
        Case 5 + n, 7 + n
          For j = 1 To 6
            .Cell(i, j).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
          Next j
      End Select
    Next i
    .Cell(6 + n, 8).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(6 + n, 9).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(7 + n, 8).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(7 + n, 9).Borders(wdBorderRight).LineWidth = nLineWeight2
    .Cell(Row:=8 + n, Column:=8).Merge MergeTo:=.Cell(Row:=11 + n, Column:=12)
    .Cell(8 + n, 8).Select
    .Cell(8 + n, 8).LeftPadding = CentimetersToPoints(0.05)
    .Cell(8 + n, 8).RightPadding = CentimetersToPoints(0.05)
    .Cell(Row:=5 + n, Column:=8).Merge MergeTo:=.Cell(Row:=5 + n, Column:=10)
    For j = 8 To 12
      .Cell(Row:=6 + n, Column:=j).Merge MergeTo:=.Cell(Row:=7 + n, Column:=j)
    Next j
    .Cell(Row:=5 + n, Column:=7).Merge MergeTo:=.Cell(Row:=11 + n, Column:=7)
    .Cell(5 + n, 7).Select
    .Cell(5 + n, 7).LeftPadding = CentimetersToPoints(0.05)
    .Cell(5 + n, 7).RightPadding = CentimetersToPoints(0.05)
    .Cell(Row:=2 + n, Column:=7).Merge MergeTo:=.Cell(Row:=4 + n, Column:=12)
    .Cell(2 + n, 7).Select
    Selection.Font.Size = 14
    .Cell(2 + n, 7).LeftPadding = CentimetersToPoints(0.05)
    .Cell(2 + n, 7).RightPadding = CentimetersToPoints(0.05)
    Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
    Call BwtFontReset
    For i = 5 + n To 11 + n
      .Cell(Row:=i, Column:=2).Merge MergeTo:=.Cell(Row:=i, Column:=3)
    Next i
    For i = 5 + n To 11 + n
      For j = 2 To 3
        .Cell(i, j).Select
        .Cell(i, j).LeftPadding = CentimetersToPoints(0.05)
        .Cell(i, j).RightPadding = CentimetersToPoints(0.05)
        Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
      Next j
    Next i
    For j = 2 To 5
      .Cell(Row:=7 + n, Column:=j).Merge MergeTo:=.Cell(Row:=8 + n, Column:=j)
      .Cell(Row:=5 + n, Column:=j).Merge MergeTo:=.Cell(Row:=6 + n, Column:=j)
    Next j
    .Cell(Row:=1, Column:=2).Merge MergeTo:=.Cell(Row:=1, Column:=12)
    For j = 1 To 3
      .Cell(1, j).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(1, j).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Cell(1, j).Borders(wdBorderRight).LineStyle = wdLineStyleNone
    Next j
    .Cell(1, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(1, 3).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(Row:=2, Column:=1).Merge MergeTo:=.Cell(Row:=12 + n, Column:=1)
    .Cell(2, 1).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Cell(2, 1).Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Cell(2, 1).Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Cell(2, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    If n = 0 Then
      .Cell(Row:=2, Column:=8).Merge MergeTo:=.Cell(Row:=11, Column:=8)
      .Cell(2, 8).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Cell(2, 8).Borders(wdBorderRight).LineStyle = wdLineStyleNone
      .Cell(2, 8).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(2, 8).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    ElseIf n = 2 Then
      .Cell(3, 7).Merge MergeTo:=.Cell(3, 12)
      .Cell(3, 7).LeftPadding = CentimetersToPoints(0.05)
      .Cell(3, 7).RightPadding = CentimetersToPoints(0.05)
      .Cell(2, 7).Merge MergeTo:=.Cell(2, 12)
      .Cell(2, 7).Split NumRows:=1, NumColumns:=2
      .Cell(2, 7).PreferredWidth = CentimetersToPoints(1.4)
      .Cell(2, 8).PreferredWidth = CentimetersToPoints(1)
      .Cell(2, 8).Split NumRows:=1, NumColumns:=2
      .Cell(2, 8).LeftPadding = CentimetersToPoints(0.05)
      .Cell(2, 8).RightPadding = CentimetersToPoints(0.05)
      .Cell(2, 9).LeftPadding = CentimetersToPoints(0.05)
      .Cell(2, 9).RightPadding = CentimetersToPoints(0.05)
      .Cell(2, 10).Merge MergeTo:=.Cell(11 + n, 8)
      .Cell(2, 10).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Cell(2, 10).Borders(wdBorderRight).LineStyle = wdLineStyleNone
      .Cell(2, 10).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(2, 10).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
      .Cell(2, 2).Merge MergeTo:=.Cell(3, 6)
      .Cell(2, 2).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(2, 2).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Cell(1, 2).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
      .Cell(2, 3).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
      .Cell(2, 4).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
      .Cell(2, 5).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
      .Cell(2, 3).Borders(wdBorderTop).LineWidth = nLineWeight
      .Cell(2, 4).Borders(wdBorderTop).LineWidth = nLineWeight
      .Cell(2, 5).Borders(wdBorderTop).LineWidth = nLineWeight
    End If
  End With
End Sub
Sub InsertBasicLegendTableSPDS_New(blnAdditionalTextBox As Boolean, blnDocproperty As Boolean, blnBookmark As Boolean, Optional x)
Application.ScreenUpdating = False
Dim nLD As Single
  If Abs(ActiveDocument.PageSetup.PageWidth - CentimetersToPoints(21)) <= 1 Then
    nLD = 0
  ElseIf Abs(ActiveDocument.PageSetup.PageWidth - CentimetersToPoints(29.7)) <= 1 Then
    nLD = 29.7 - 21
  ElseIf Abs(ActiveDocument.PageSetup.PageWidth - CentimetersToPoints(42)) <= 1 Then
    nLD = 42 - 21
  End If
Dim nTD As Single
  If Abs(ActiveDocument.PageSetup.PageHeight - CentimetersToPoints(21)) <= 1 Then
    nTD = 29.7 - 21
  ElseIf Abs(ActiveDocument.PageSetup.PageHeight - CentimetersToPoints(29.7)) <= 1 Then
    nTD = 0
  ElseIf Abs(ActiveDocument.PageSetup.PageHeight - CentimetersToPoints(42)) <= 1 Then
    nTD = 29.7 - 42
  End If
  If Selection.Information(wdWithInTable) Then
    Selection.Tables(1).Delete
  End If
Dim nProtectInterval As Single
  nProtectInterval = 0.5
Dim nA As Single
  If IsMissing(x) Then
    nA = 0.3
  Else
    nA = 0
  End If
Dim n As Integer
Dim d As Single
  If blnAdditionalTextBox = True Then
    n = 1
    d = 1
  Else
    n = 0
    d = 0
  End If
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nCor4 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
Dim i As Integer
Dim j As Integer
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nCor4 = 0.2
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=9 + n, _
    NumColumns:=13 + 1, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).PreferredWidth = CentimetersToPoints(0.05)
    .Columns(2).PreferredWidth = CentimetersToPoints(1)
    .Columns(3).PreferredWidth = CentimetersToPoints(1)
    .Columns(4).PreferredWidth = CentimetersToPoints(1)
    .Columns(5).PreferredWidth = CentimetersToPoints(1)
    .Columns(6).PreferredWidth = CentimetersToPoints(1.5)
    .Columns(7).PreferredWidth = CentimetersToPoints(1)
    .Columns(8).PreferredWidth = CentimetersToPoints(7 - nCor1 - nCor4)
    .Columns(9).PreferredWidth = CentimetersToPoints(0.5)
    .Columns(10).PreferredWidth = CentimetersToPoints(0.5)
    .Columns(11).PreferredWidth = CentimetersToPoints(0.5)
    .Columns(12).PreferredWidth = CentimetersToPoints(1.5)
    .Columns(13).PreferredWidth = CentimetersToPoints(2)
    .Columns(14).PreferredWidth = CentimetersToPoints(0.05)
    .Rows(1).Height = CentimetersToPoints(nProtectInterval)
    If n = 1 Then
      .Rows(2).Height = CentimetersToPoints(1)
    End If
    .Rows(2 + n).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(3 + n).Height = CentimetersToPoints(0.5 - nCor2 / 2 + nCor3 / 2)
    .Rows(4 + n).Height = CentimetersToPoints(0.5)
    .Rows(5 + n).Height = CentimetersToPoints(0.5)
    .Rows(6 + n).Height = CentimetersToPoints(0.5)
    .Rows(7 + n).Height = CentimetersToPoints(0.5)
    .Rows(8 + n).Height = CentimetersToPoints(0.5)
    .Rows(9 + n).Height = CentimetersToPoints(0.5)
    .Rows(9 + n).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 - 0.05 - nCor2 / 2 + nCor4 + nLD)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (4 + 0.5 + nCor1 + nCor2 / 2 + nProtectInterval + d - nCor3 + nA + nTD))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(4 + n, 2).Range.Text = "Изм."
    .Cell(4 + n, 3).Range.Text = "Кол.уч."
    .Cell(4 + n, 3).Range.Select
    Call ApplyBwtStyle(g_strGostType3)
    .Cell(4 + n, 4).Range.Text = "Лист"
    .Cell(4 + n, 5).Range.Text = "№ док."
    .Cell(4 + n, 5).Range.Select
    Call ApplyBwtStyle(g_strGostType3)
    .Cell(4 + n, 6).Range.Text = "Подп."
    .Cell(4 + n, 7).Range.Text = "Дата"
    If blnDocproperty Then
      .Cell(5 + n, 2).Select
      Call InsertField("DOCPROPERTY  ""dp_1_Designed""")
    Else
      .Cell(5 + n, 2).Range.Text = "Разраб."
    End If
    If blnDocproperty Then
      .Cell(6 + n, 2).Select
      Call InsertField("DOCPROPERTY  ""dp_2_Verified""")
    Else
      .Cell(6 + n, 2).Range.Text = "Пров."
    End If
    If blnDocproperty Then
      .Cell(7 + n, 2).Select
      Call InsertField("DOCPROPERTY  ""dp_3_JobType""")
    Else
    End If
    If blnDocproperty Then
      .Cell(8 + n, 2).Select
      Call InsertField("DOCPROPERTY  ""dp_5_Inspector""")
    Else
      .Cell(8 + n, 2).Range.Text = "Н. контр."
    End If
    If blnDocproperty Then
      .Cell(9 + n, 2).Select
      Call InsertField("DOCPROPERTY  ""dp_6_Approved""")
    Else
      .Cell(9 + n, 2).Range.Text = "Утв."
    End If
    .Cell(5 + n, 8 + 1).Range.Text = "Стадия"
    .Cell(5 + n, 11 + 1).Range.Text = "Лист"
    .Cell(6 + n, 11 + 1).Range.Select
    If frmBwtHeaderFooterDialog.chkInsertDocproperty.Value Then
      Selection.Collapse
      Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
      Selection.TypeText Text:="IF "
      Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
      Selection.TypeText Text:="SECTIONPAGES"
      Selection.MoveRight Unit:=wdCharacter, Count:=2
      Selection.TypeText Text:=" = 1 "" "" "
      Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
      Selection.TypeText Text:="PAGE"
      Selection.Fields.Update
    Else
      Call InsertField("PAGE")
    End If
    .Cell(5 + n, 12 + 1).Range.Text = "Листов"
    .Cell(6 + n, 12 + 1).Range.Select
  Dim bSPDS As Byte
    If frmBwtHeaderFooterDialog.optSPDS1.Value Then
      bSPDS = 1
    ElseIf frmBwtHeaderFooterDialog.optSPDS2.Value Then
      bSPDS = 2
    ElseIf frmBwtHeaderFooterDialog.optSPDS3.Value Then
      bSPDS = 3
    ElseIf frmBwtHeaderFooterDialog.optSPDS4.Value Then
      bSPDS = 4
    ElseIf frmBwtHeaderFooterDialog.optSPDS5.Value Then
      bSPDS = 5
    End If
    If frmBwtHeaderFooterDialog.chkInsertDocproperty.Value Then
      If frmBwtHeaderFooterDialog.chkUseBookmarksSPDS.Value Then
        Selection.Collapse
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="IF "
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="PAGEREF s" & (bSPDS + 1)
        Selection.MoveRight Unit:=wdCharacter, Count:=2
        Selection.TypeText Text:=" = "
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="PAGEREF absent"
        Selection.MoveRight Unit:=wdCharacter, Count:=2
        Selection.TypeText Text:=" "
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="="
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="NUMPAGES"
        For i = 1 To bSPDS
          Selection.MoveRight Unit:=wdCharacter, Count:=2
          Selection.TypeText Text:="-"
          Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
          Selection.TypeText Text:="PAGEREF s" & i
        Next i
        Selection.MoveRight Unit:=wdCharacter, Count:=4
        Selection.TypeText Text:=" "
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="PAGEREF s" & (bSPDS + 1)
        Selection.Fields.Update
      Else
        Selection.Collapse
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="="
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="NUMPAGES"
        Selection.MoveRight Unit:=wdCharacter, Count:=2
        Selection.TypeText Text:="-"
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeText Text:="DOCPROPERTY  """
        Selection.TypeText Text:="dp_PageCountBeforeDoc"
        Selection.TypeText Text:=""""
        Selection.Fields.Update
      End If
    Else
      Call InsertField("NUMPAGES")
    End If
    For i = 2 + n To 10 + n
      Select Case i
        Case 2 + n, 5 + n, 6 + n, 7 + n, 8 + n
          For j = 1 To 6 + 1
            .Cell(i, j).Borders(wdBorderBottom).LineWidth = nLineWeight2
          Next j
      End Select
    Next i
    .Cell(Row:=7 + n, Column:=8 + 1).Merge MergeTo:=.Cell(Row:=10 + n, Column:=12 + 1)
    .Cell(7 + n, 8 + 1).Select
    .Cell(7 + n, 8 + 1).LeftPadding = CentimetersToPoints(0.05)
    .Cell(7 + n, 8 + 1).RightPadding = CentimetersToPoints(0.05)
    .Cell(Row:=5 + n, Column:=8 + 1).Merge MergeTo:=.Cell(Row:=5 + n, Column:=10 + 1)
    .Cell(Row:=5 + n, Column:=7 + 1).Merge MergeTo:=.Cell(Row:=11 + n, Column:=7 + 1)
    .Cell(5 + n, 7 + 1).Select
    .Cell(5 + n, 7 + 1).LeftPadding = CentimetersToPoints(0.05)
    .Cell(5 + n, 7 + 1).RightPadding = CentimetersToPoints(0.05)
    .Cell(Row:=2 + n, Column:=7 + 1).Merge MergeTo:=.Cell(Row:=4 + n, Column:=12 + 1)
    .Cell(2 + n, 7 + 1).Select
    .Cell(2 + n, 7 + 1).LeftPadding = CentimetersToPoints(0.05)
    .Cell(2 + n, 7 + 1).RightPadding = CentimetersToPoints(0.05)
    If blnDocproperty Then
      Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Else
      Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
    End If
    Call BwtFontReset
    .Cell(2 + n, 7 + 1).Select
    Selection.Font.Bold = False
    Call ApplyBwtStyle(g_strGostType1)
    For i = 5 + n To 9 + n
      .Cell(Row:=i, Column:=2).Merge MergeTo:=.Cell(Row:=i, Column:=3)
    Next i
    For i = 5 + n To 9 + n
      For j = 2 To 3
        .Cell(i, j).Select
        .Cell(i, j).LeftPadding = CentimetersToPoints(0.05)
        .Cell(i, j).RightPadding = CentimetersToPoints(0.05)
        Call ApplyBwtStyle(g_strGostType2L)
      Next j
    Next i
    .Cell(Row:=1, Column:=2).Merge MergeTo:=.Cell(Row:=1, Column:=12 + 1)
    For j = 1 To 3
      .Cell(1, j).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(1, j).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Cell(1, j).Borders(wdBorderRight).LineStyle = wdLineStyleNone
    Next j
    .Cell(1, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(1, 3).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(Row:=2, Column:=1).Merge MergeTo:=.Cell(Row:=10 + n, Column:=1)
    .Cell(2, 1).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Cell(2, 1).Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Cell(2, 1).Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Cell(2, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    If n = 0 Then
      .Cell(Row:=2, Column:=8 + 1).Merge MergeTo:=.Cell(Row:=11, Column:=8 + 1)
      .Cell(2, 8 + 1).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Cell(2, 8 + 1).Borders(wdBorderRight).LineStyle = wdLineStyleNone
      .Cell(2, 8 + 1).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(2, 8 + 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    ElseIf n = 1 Then
      .Cell(2, 7 + 1).Merge MergeTo:=.Cell(2, 12 + 1)
      .Cell(2, 7 + 1).LeftPadding = CentimetersToPoints(0.05)
      .Cell(2, 7 + 1).RightPadding = CentimetersToPoints(0.05)
      .Cell(2, 2).Merge MergeTo:=.Cell(2, 7)
      .Cell(2, 2).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(1, 2).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
      .Cell(2, 3).Select
      .Cell(2, 3).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
      .Cell(2, 3).Borders(wdBorderTop).LineWidth = nLineWeight
      .Cell(2, 4).Merge MergeTo:=.Cell(12, 9)
      .Cell(2, 4).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      .Cell(2, 4).Borders(wdBorderRight).LineStyle = wdLineStyleNone
      .Cell(2, 4).Borders(wdBorderTop).LineStyle = wdLineStyleNone
      .Cell(2, 4).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    End If
    .Cell(5 + n, 3).Merge MergeTo:=.Cell(5 + n, 4)
    .Cell(6 + n, 3).Merge MergeTo:=.Cell(6 + n, 4)
    .Cell(7 + n, 3).Merge MergeTo:=.Cell(7 + n, 4)
    .Cell(8 + n, 3).Merge MergeTo:=.Cell(8 + n, 4)
    .Cell(9 + n, 3).Merge MergeTo:=.Cell(9 + n, 4)
    .Cell(6 + n, 7).Merge MergeTo:=.Cell(6 + n, 9)
    For i = 5 To 9
      .Cell(i + n, 3).Select
      Call ApplyBwtStyle(g_strGostType2L)
    Next i
    If blnDocproperty Then
      .Cell(5 + n, 3).Select
      Call InsertField("DOCPROPERTY  ""dp_1_LastName""")
      .Cell(5 + n, 4).Select
      Call InsertField("DOCPROPERTY  ""dp_1_Sign""")
      .Cell(5 + n, 5).Select
      Call InsertField("DOCPROPERTY  ""dp_1_SignDate""")
      .Cell(6 + n, 3).Select
      Call InsertField("DOCPROPERTY  ""dp_2_LastName""")
      .Cell(6 + n, 4).Select
      Call InsertField("DOCPROPERTY  ""dp_2_Sign""")
      .Cell(6 + n, 5).Select
      Call InsertField("DOCPROPERTY  ""dp_2_SignDate""")
      .Cell(7 + n, 3).Select
      Call InsertField("DOCPROPERTY  ""dp_3_LastName""")
      .Cell(7 + n, 4).Select
      Call InsertField("DOCPROPERTY  ""dp_3_Sign""")
      .Cell(7 + n, 5).Select
      Call InsertField("DOCPROPERTY  ""dp_3_SignDate""")
      .Cell(8 + n, 3).Select
      Call InsertField("DOCPROPERTY  ""dp_5_LastName""")
      .Cell(8 + n, 4).Select
      Call InsertField("DOCPROPERTY  ""dp_5_Sign""")
      .Cell(8 + n, 5).Select
      Call InsertField("DOCPROPERTY  ""dp_5_SignDate""")
      .Cell(9 + n, 3).Select
      Call InsertField("DOCPROPERTY  ""dp_6_LastName""")
      .Cell(9 + n, 4).Select
      Call InsertField("DOCPROPERTY  ""dp_6_Sign""")
      .Cell(9 + n, 5).Select
      Call InsertField("DOCPROPERTY  ""dp_6_SignDate""")
      .Cell(6 + n, 7).Select
      Call InsertField("DOCPROPERTY  ""dp_Stage""")
      .Cell(7 + n, 7).Select
      Call ApplyBwtStyle(g_strGostType1S)
      Call InsertField("DOCPROPERTY  ""dp_Contractor""")
    End If
    For i = 5 To 9
      .Cell(i + n, 5).Select
      Call ApplyBwtStyle(g_strGostType4)
    Next i
    .Cell(5 + n, 6).Select
    Call ApplyBwtStyle(g_strGostType1S)
  End With
  If blnBookmark Then
    If ActiveDocument.Bookmarks.Exists("BWT_temp_bookmark_for_BasicLegend") Then
      ActiveDocument.Bookmarks("BWT_temp_bookmark_for_BasicLegend").Delete
    End If
    ActiveDocument.Bookmarks.Add Range:=Selection.Range, Name:="BWT_temp_bookmark_for_BasicLegend"
    With Selection.Tables(1).Rows
      .HorizontalPosition = CentimetersToPoints(2.1)
      .VerticalPosition = CentimetersToPoints(2)
    End With
  End If
End Sub
Sub InsertBasicLegendTableF2aRotated()
Application.ScreenUpdating = False
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=7, _
    NumColumns:=4, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Select
    Selection.Orientation = wdTextOrientationVertical
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
    .Rows(1).Height = CentimetersToPoints(0.7)
    .Rows(2).Height = CentimetersToPoints(1)
    .Rows(3).Height = CentimetersToPoints(2.3)
    .Rows(4).Height = CentimetersToPoints(1.5)
    .Rows(5).Height = CentimetersToPoints(1)
    .Rows(6).Height = CentimetersToPoints(11 - nCor1)
    .Rows(7).Height = CentimetersToPoints(1)
    .Columns(1).PreferredWidth = CentimetersToPoints(0.5)
    .Columns(2).PreferredWidth = CentimetersToPoints(0.3)
    .Columns(3).PreferredWidth = CentimetersToPoints(0.2)
    .Columns(4).PreferredWidth = CentimetersToPoints(0.5)
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(0.5 + nCor1)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(2 - nCor2 / 2)
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(1, 1).Range.Text = "Изм."
    .Cell(1, 1).Range.Select
    Selection.Font.Spacing = -1
    .Cell(1, 1).TopPadding = CentimetersToPoints(0.1)
    .Cell(2, 1).Range.Text = "Лист"
    .Cell(3, 1).Range.Text = "№ докум."
    .Cell(4, 1).Range.Text = "Подп."
    .Cell(5, 1).Range.Text = "Дата"
    .Cell(7, 4).Range.Text = "Лист"
    .Cell(7, 1).Range.Select
    Call InsertField("PAGE")
    .Cell(6, 1).Select
    Selection.Font.Size = 14
    .Cell(6, 1).LeftPadding = CentimetersToPoints(0.05)
    .Cell(6, 1).RightPadding = CentimetersToPoints(0.05)
    Call InsertField("REF BWT_dec_expanded \h  \* MERGEFORMAT")
    Call BwtFontReset
    .Cell(1, 4).Borders(wdBorderLeft).LineWidth = nLineWeight2
    .Cell(2, 4).Borders(wdBorderLeft).LineWidth = nLineWeight2
    .Cell(3, 4).Borders(wdBorderLeft).LineWidth = nLineWeight2
    .Cell(4, 4).Borders(wdBorderLeft).LineWidth = nLineWeight2
    .Cell(5, 4).Borders(wdBorderLeft).LineWidth = nLineWeight2
    .Cell(1, 3).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Cell(2, 3).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Cell(3, 3).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Cell(4, 3).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Cell(5, 3).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
  End With
  With Selection.Tables(1)
    .Cell(6, 1).Merge MergeTo:=.Cell(6, 4)
    .Cell(7, 3).Merge MergeTo:=.Cell(7, 4)
    .Cell(7, 1).Merge MergeTo:=.Cell(7, 2)
    .Cell(1, 2).Merge MergeTo:=.Cell(1, 3)
    .Cell(2, 2).Merge MergeTo:=.Cell(2, 3)
    .Cell(3, 2).Merge MergeTo:=.Cell(3, 3)
    .Cell(4, 2).Merge MergeTo:=.Cell(4, 3)
    .Cell(5, 2).Merge MergeTo:=.Cell(5, 3)
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
  End With
End Sub
Sub InsertAdditionalTableAsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=3, _
    NumColumns:=3, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(1.4)
    .Columns(2).Width = CentimetersToPoints(5.3 - nCor1 / 2)
    .Columns(3).Width = CentimetersToPoints(5.3 - nCor1 / 2)
    .Rows(1).Height = CentimetersToPoints(1)
    .Rows(2).Height = CentimetersToPoints(1.4)
    .Rows(3).Height = CentimetersToPoints(0.8)
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 + 6.5)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (6.2 + 0.5 + 1 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(Row:=1, Column:=1).Merge MergeTo:=.Cell(Row:=1, Column:=3)
    .Cell(Row:=3, Column:=1).Merge MergeTo:=.Cell(Row:=3, Column:=3)
    .Cell(Row:=1, Column:=1).Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Cell(Row:=1, Column:=1).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Cell(Row:=1, Column:=1).Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Borders(wdBorderRight).LineStyle = wdLineStyleNone
  End With
End Sub
Sub InsertBottomTable2AsTableInFrame()
Dim nCor1 As Single
Dim nCor2 As Single
Dim nCor3 As Single
Dim nLineWeight
Dim nLineWeight2
Dim nSize As Single
Dim shp As Shape
  nCor1 = 0.2
  nCor2 = 0.052917
  nCor3 = 0.017639
  nLineWeight = wdLineWidth150pt
  nLineWeight2 = wdLineWidth050pt
  nSize = 8
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=4, _
    NumColumns:=7, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
    .Rows.HeightRule = wdRowHeightExactly
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0)
    .RightPadding = CentimetersToPoints(0)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
    .Columns(1).Width = CentimetersToPoints(0.7)
    .Columns(2).Width = CentimetersToPoints(1)
    .Columns(3).Width = CentimetersToPoints(2.3)
    .Columns(4).Width = CentimetersToPoints(1.5)
    .Columns(5).Width = CentimetersToPoints(1)
    .Columns(6).Width = CentimetersToPoints(11 - nCor1)
    .Columns(7).Width = CentimetersToPoints(1)
    .Rows(1).Height = CentimetersToPoints(0.5 + nCor2 / 2 - nCor3 / 2)
    .Rows(2).Height = CentimetersToPoints(0.2 - nCor2 / 2 + nCor3 / 2)
    .Rows(3).Height = CentimetersToPoints(0.3)
    .Rows(4).Height = CentimetersToPoints(0.5)
    .Select
    Selection.Orientation = wdTextOrientationHorizontal
    On Error Resume Next
    Call ApplyBwtStyle(g_strGostType2)
    On Error GoTo 0
  End With
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Font.Size = 10
  With Selection.Tables(1).Rows
    .WrapAroundText = True
    .HorizontalPosition = CentimetersToPoints(2 + nCor2 / 2)
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .DistanceLeft = CentimetersToPoints(0)
    .DistanceRight = CentimetersToPoints(0)
    .VerticalPosition = CentimetersToPoints(29.7 - (1.5 + 0.5 + nCor1 + nCor2 / 2))
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .DistanceTop = CentimetersToPoints(0)
    .DistanceBottom = CentimetersToPoints(0)
    .AllowOverlap = True
  End With
  With Selection
    .Borders(wdBorderTop).LineWidth = nLineWeight
    .Borders(wdBorderLeft).LineWidth = nLineWeight
    .Borders(wdBorderBottom).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
    .Borders(wdBorderHorizontal).LineWidth = nLineWeight
    .Borders(wdBorderVertical).LineWidth = nLineWeight
    .Borders(wdBorderRight).LineWidth = nLineWeight
  End With
  With Selection.Tables(1)
    .Cell(4, 1).Range.Text = "Изм."
    .Cell(4, 1).Range.Select
    Selection.Font.Spacing = -1
    .Cell(4, 2).Range.Text = "Лист"
    .Cell(4, 3).Range.Text = "№ докум."
    .Cell(4, 4).Range.Text = "Подп."
    .Cell(4, 5).Range.Text = "Дата"
    .Cell(1, 7).Range.Text = "Лист"
    .Cell(4, 7).Range.Select
    Call InsertField("PAGE")
    .Cell(1, 1).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 2).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 3).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 4).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(1, 5).Borders(wdBorderBottom).LineWidth = nLineWeight2
    .Cell(2, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 2).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 3).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 4).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    .Cell(2, 5).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
  End With
  With Selection.Tables(1)
    .Cell(Row:=1, Column:=6).Merge MergeTo:=.Cell(Row:=4, Column:=6)
    .Cell(Row:=1, Column:=7).Merge MergeTo:=.Cell(Row:=2, Column:=7)
    .Cell(Row:=3, Column:=7).Merge MergeTo:=.Cell(Row:=4, Column:=7)
    .Cell(Row:=2, Column:=1).Merge MergeTo:=.Cell(Row:=3, Column:=1)
    .Cell(Row:=2, Column:=2).Merge MergeTo:=.Cell(Row:=3, Column:=2)
    .Cell(Row:=2, Column:=3).Merge MergeTo:=.Cell(Row:=3, Column:=3)
    .Cell(Row:=2, Column:=4).Merge MergeTo:=.Cell(Row:=3, Column:=4)
    .Cell(Row:=2, Column:=5).Merge MergeTo:=.Cell(Row:=3, Column:=5)
  End With
End Sub
Sub DeleteCurrentSectionHeadersFooters()
Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
Dim hf As HeaderFooter
  For Each hf In ActiveDocument.Sections(lng1).Headers
    hf.Range.Delete
  Next hf
  For Each hf In ActiveDocument.Sections(lng1).Footers
    hf.Range.Delete
  Next hf
End Sub
Sub GroupHFShapes(blnGroup As Boolean)
Dim R As Range
Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
Dim lngHeaderFooterType
Dim lngHeaderFooterIndex
  If Selection.StoryType = wdTextFrameStory Then
    Set R = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If R.StoryType = wdMainTextStory Then
      ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
      Set R = Selection.Range
    End If
  ElseIf Selection.StoryType = wdMainTextStory Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    Set R = Selection.Range
  Else
    Set R = Selection.Range
  End If
  lngHeaderFooterType = R.Information(wdHeaderFooterType)
  Select Case lngHeaderFooterType
    Case 0, 2
      lngHeaderFooterIndex = wdHeaderFooterEvenPages
    Case 1, 3
      lngHeaderFooterIndex = wdHeaderFooterPrimary
    Case 4, 5
      lngHeaderFooterIndex = wdHeaderFooterFirstPage
  End Select
Dim shpGrouped As Shape
  If blnGroup Then
    If ActiveDocument.Sections(lng1).Headers(lngHeaderFooterIndex).Range.ShapeRange.Count > 1 Then
      Set shpGrouped = ActiveDocument.Sections(lng1).Headers(lngHeaderFooterIndex).Range.ShapeRange.Group
      shpGrouped.Select
      Selection.ShapeRange.LockAnchor = True
      Selection.ShapeRange.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
      Selection.ShapeRange.RelativeVerticalPosition = wdRelativeVerticalPositionPage
    End If
    If ActiveDocument.Sections(lng1).Footers(lngHeaderFooterIndex).Range.ShapeRange.Count > 1 Then
      Set shpGrouped = ActiveDocument.Sections(lng1).Footers(lngHeaderFooterIndex).Range.ShapeRange.Group
      shpGrouped.Select
      Selection.ShapeRange.LockAnchor = True
      Selection.ShapeRange.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
      Selection.ShapeRange.RelativeVerticalPosition = wdRelativeVerticalPositionPage
    End If
  Else
    If ActiveDocument.Sections(lng1).Headers(lngHeaderFooterIndex).Range.ShapeRange.Count > 0 Then
      On Error Resume Next
      ActiveDocument.Sections(lng1).Headers(lngHeaderFooterIndex).Range.ShapeRange.Ungroup
      On Error GoTo 0
    End If
    If ActiveDocument.Sections(lng1).Footers(lngHeaderFooterIndex).Range.ShapeRange.Count > 0 Then
      On Error Resume Next
      ActiveDocument.Sections(lng1).Footers(lngHeaderFooterIndex).Range.ShapeRange.Ungroup
      On Error GoTo 0
    End If
  End If
End Sub
Sub DeleteCurrentHeadersFooters()
Dim R As Range
Dim lngHeaderFooterType
Dim lngHeaderFooterIndex
  If Selection.StoryType = wdTextFrameStory Then
    Set R = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If R.StoryType = wdMainTextStory Then
      ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
      Set R = Selection.Range
    End If
  ElseIf Selection.StoryType = wdMainTextStory Then
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    Set R = Selection.Range
  Else
    Set R = Selection.Range
  End If
  lngHeaderFooterType = R.Information(wdHeaderFooterType)
  Select Case lngHeaderFooterType
    Case 0, 2
      lngHeaderFooterIndex = wdHeaderFooterEvenPages
    Case 1, 3
      lngHeaderFooterIndex = wdHeaderFooterPrimary
    Case 4, 5
      lngHeaderFooterIndex = wdHeaderFooterFirstPage
  End Select
  Selection.Sections(1).Headers(lngHeaderFooterIndex).Range.Delete
  Selection.Sections(1).Footers(lngHeaderFooterIndex).Range.Delete
End Sub
Sub DeleteAllHeadersFooters()
Dim sec As Section
Dim hf As HeaderFooter
Dim rng As Range
  For Each sec In ActiveDocument.Sections
    For Each hf In sec.Headers
      hf.Range.Delete
    Next hf
    For Each hf In sec.Footers
      hf.Range.Delete
    Next hf
  Next sec
End Sub
Sub Kill_Link_To_Previous()
  Dim j As Single
  With Selection.Sections(1)
    For j = 1 To 3
      .Headers(j).LinkToPrevious = False
      .Footers(j).LinkToPrevious = False
    Next j
   .PageSetup.DifferentFirstPageHeaderFooter = False
   .PageSetup.OddAndEvenPagesHeaderFooter = False
    End With
End Sub
Sub SetHFOddAndEvenPages(blnSet As Boolean)
  Selection.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter = blnSet
End Sub
Sub SetHFDifferentFirstPage(blnSet As Boolean)
  Selection.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = blnSet
End Sub
Sub SetHFLinkToPrevious(blnSet As Boolean, blnTop As Boolean, blnBottom As Boolean)
Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
Dim hf As HeaderFooter
  If blnTop Then
    For Each hf In ActiveDocument.Sections(lng1).Headers
      hf.LinkToPrevious = blnSet
    Next hf
  End If
  If blnBottom Then
    For Each hf In ActiveDocument.Sections(lng1).Footers
      hf.LinkToPrevious = blnSet
    Next hf
  End If
End Sub
Sub SetPageMarginLRTBG( _
  nCor1 As Single, _
  sForm As String, _
  sRotated As String, _
  nLeftMargin1 As Single, _
  nRightMargin1 As Single, _
  nTopMargin1 As Single, _
  nBottomMargin1 As Single, _
  nGutter1 As Single)
Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With Selection.Sections(1).PageSetup
    If sForm = "b" And sRotated = "" Then
    On Error Resume Next
      .Orientation = wdOrientPortrait
    On Error GoTo 0
      .LeftMargin = CentimetersToPoints(nRightMargin1 + nCor1 / 2)
      .RightMargin = CentimetersToPoints(nLeftMargin1 - nCor1 / 2)
      .TopMargin = CentimetersToPoints(nTopMargin1 + nCor1)
      .BottomMargin = CentimetersToPoints(nBottomMargin1 + nCor1)
      .Gutter = CentimetersToPoints(nGutter1)
      .GutterPos = wdGutterPosLeft
    ElseIf sRotated = "" Then
    On Error Resume Next
      .Orientation = wdOrientPortrait
    On Error GoTo 0
      .LeftMargin = CentimetersToPoints(nLeftMargin1 - nCor1 / 2)
      .RightMargin = CentimetersToPoints(nRightMargin1 + nCor1 / 2)
      .TopMargin = CentimetersToPoints(nTopMargin1 + nCor1)
      .BottomMargin = CentimetersToPoints(nBottomMargin1 + nCor1)
      .Gutter = CentimetersToPoints(nGutter1)
      .GutterPos = wdGutterPosLeft
    ElseIf sRotated = "-" Then
      On Error Resume Next
      .Orientation = wdOrientLandscape
      On Error GoTo 0
      .LeftMargin = CentimetersToPoints(nBottomMargin1 + nCor1)
      .RightMargin = CentimetersToPoints(nTopMargin1 + nCor1)
      .TopMargin = CentimetersToPoints(nLeftMargin1 - nCor1 / 2)
      .BottomMargin = CentimetersToPoints(nRightMargin1 + nCor1 / 2)
      .Gutter = CentimetersToPoints(nGutter1)
      .GutterPos = wdGutterPosTop
    ElseIf sRotated = "+" Then
    On Error Resume Next
      .Orientation = wdOrientLandscape
    On Error GoTo 0
      .LeftMargin = CentimetersToPoints(nBottomMargin1 + nCor1)
      .RightMargin = CentimetersToPoints(nTopMargin1 + nCor1)
      .TopMargin = CentimetersToPoints(nLeftMargin1 - nCor1 / 2)
      .BottomMargin = CentimetersToPoints(nRightMargin1 + nCor1 / 2)
      .Gutter = CentimetersToPoints(nGutter1)
      .GutterPos = wdGutterPosTop
    End If
  End With
End Sub
Sub SetPageMarginLRTBG2021( _
  nLeftMargin1 As Single, _
  nRightMargin1 As Single, _
  nTopMargin1 As Single, _
  nBottomMargin1 As Single, _
  nGutter1 As Single)
Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With ActiveDocument.Sections(lng1).PageSetup
    .LeftMargin = CentimetersToPoints(nLeftMargin1)
    .RightMargin = CentimetersToPoints(nRightMargin1)
    .TopMargin = CentimetersToPoints(nTopMargin1)
    .BottomMargin = CentimetersToPoints(nBottomMargin1)
    .Gutter = CentimetersToPoints(nGutter1)
    .GutterPos = wdGutterPosLeft
  End With
End Sub
Sub SetHFDistanseVtVbHtHb( _
  nVT As Single, _
  nVB As Single, _
  nHT As Single, _
  nHB As Single, _
  Optional blnCentimetersToPoints As Boolean = True)
  If blnCentimetersToPoints Then
    With Selection.PageSetup
      If .Orientation = wdOrientPortrait Then
        .HeaderDistance = CentimetersToPoints(nVT)
        .FooterDistance = CentimetersToPoints(nVB)
      ElseIf .Orientation = wdOrientLandscape Then
        .HeaderDistance = CentimetersToPoints(nHT)
        .FooterDistance = CentimetersToPoints(nHB)
      End If
    End With
  Else
    With Selection.PageSetup
      If .Orientation = wdOrientPortrait Then
        .HeaderDistance = nVT
        .FooterDistance = nVB
      ElseIf .Orientation = wdOrientLandscape Then
        .HeaderDistance = nHT
        .FooterDistance = nHB
      End If
    End With
  End If
End Sub
Sub SetPageParameters( _
  sDocType As String, _
  sForm As String, _
  nCor1 As Single, _
  sRotated As String, _
  sModePageMargin As String, nL As Single, nR As Single, nT As Single, nB As Single, nA As Single, nG As Single, _
  sModeHF As String, nVT As Single, nVB As Single, nHT As Single, nHB As Single)
  Select Case sDocType
    Case "none"
    Case "title"
      If sModePageMargin = "auto" Then Call SetPageMarginLRTBG(nCor1, sForm, sRotated, 2.5, 1, 1.5, 1.5 + nA, 0)
      If sModeHF = "auto" Then Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "f2"
      If sModePageMargin = "auto" Then Call SetPageMarginLRTBG(nCor1, sForm, sRotated, 2.5, 1, 1.5, 2.5, 0)
      If sModeHF = "auto" Then
        If sForm = "a" Then
          Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
        Else
          Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0, 0.7)
        End If
      End If
    Case "spec"
      If sModePageMargin = "auto" Then Call SetPageMarginLRTBG(0, sForm, sRotated, 2, 0.5 + nCor1, 1.9 + nCor1, 2.8 + nCor1, 0)
      If sModeHF = "auto" Then Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "report"
      If sModePageMargin = "auto" Then Call SetPageMarginLRTBG(nCor1, sForm, sRotated, 2, 1, 2, 2, 0)
      If sModeHF = "auto" Then Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
    Case "program"
      If sModePageMargin = "auto" Then Call SetPageMarginLRTBG(nCor1, sForm, sRotated, 2, 1, 2.5, 1.5, 0)
      If sModeHF = "auto" Then Call SetHFDistanseVtVbHtHb(0.7, 0.7, 0.7, 0)
  End Select
  If sModePageMargin = "manual" Or sDocType = "" Then
    Call SetPageMarginLRTBG(0, sForm, sRotated, nL, nR, nT, nB, nG)
  End If
  If sModeHF = "manual" Or sDocType = "" Then
    Call SetHFDistanseVtVbHtHb(nVT, nVB, nHT, nHB)
  End If
End Sub
Sub AddLine( _
  nLeft As Single, _
  nTop As Single, _
  nWidth As Single, _
  nHeight As Single, _
  nLineWeight As Single, _
  nCor1 As Single, _
  sRotated As String, _
  shp As Shape, _
  Optional nA)
  If Not IsMissing(nA) Then
    nTop = nTop + nA
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Set shp = Selection.HeaderFooter.Shapes.AddConnector( _
    msoConnectorStraight, _
    10, _
    10, _
    100, _
    50)
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    .Line.ForeColor = wdBlack
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .WidthRelative = wdShapeSizeRelativeNone
    .HeightRelative = wdShapeSizeRelativeNone
    If sRotated = "" Then
      .Left = CentimetersToPoints(nLeft)
      .Top = CentimetersToPoints(29.7 - 0.5 - nTop - nCor1)
      .Width = CentimetersToPoints(nWidth)
      .Height = CentimetersToPoints(nHeight)
    ElseIf sRotated = "-" Then
      .Left = CentimetersToPoints(0.5 + nCor1 + nTop - nHeight)
      .Top = CentimetersToPoints(nLeft)
      .Width = CentimetersToPoints(nHeight)
      .Height = CentimetersToPoints(nWidth)
    ElseIf sRotated = "+" Then
      .Left = CentimetersToPoints(29.7 - nTop - 0.5 - nCor1)
      .Top = CentimetersToPoints(21 - nLeft - nWidth)
      .Width = CentimetersToPoints(nHeight)
      .Height = CentimetersToPoints(nWidth)
    End If
  End With
End Sub
Sub test_AddTextBoxBWT()
  Dim shp As Shape
  Call AddTextBoxBWT("@", False, 1, 2, 5, 0.5, "bwt_Base", 1.5, wdAlignParagraphCenter, 0, 0, "", shp)
End Sub
Sub AddTextBoxBWT( _
  sText As String, _
  blnVertical As Boolean, _
  nLeft As Single, _
  nTop As Single, _
  nWidth As Single, _
  nHeight As Single, _
  sStyleName As String, _
  nLineWeight As Single, _
  vAlign, _
  nSize As Single, _
  nCor1 As Single, _
  sRotated As String, _
  shp As Shape, _
  Optional nA, _
  Optional blnA3 As Boolean)
  If Not IsMissing(nA) Then
    nTop = nTop + nA
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Set shp = Selection.HeaderFooter.Shapes.AddTextbox( _
    msoTextOrientationHorizontal, _
    10, _
    10, _
    100, _
    50)
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    If nLineWeight = 0 Then
      .Line.visible = msoFalse
    End If
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    If sRotated = "" Then
      .Left = CentimetersToPoints(nLeft)
      If blnA3 Then
        .Top = CentimetersToPoints(42.005 - 0.5 - nTop - nCor1)
      Else
        .Top = CentimetersToPoints(29.7 - 0.5 - nTop - nCor1)
      End If
      .Width = CentimetersToPoints(nWidth)
      .Height = CentimetersToPoints(nHeight)
    ElseIf sRotated = "-" Then
      .Left = CentimetersToPoints(0.5 + nCor1 + nTop - nHeight)
      .Top = CentimetersToPoints(nLeft)
      .Width = CentimetersToPoints(nHeight)
      .Height = CentimetersToPoints(nWidth)
    ElseIf sRotated = "+" Then
      .Left = CentimetersToPoints(29.7 - nTop - 0.5 - nCor1)
      .Top = CentimetersToPoints(21 - nLeft - nWidth)
      .Width = CentimetersToPoints(nHeight)
      .Height = CentimetersToPoints(nWidth)
    Else
      MsgBox "Надо задать плюс или минус"
      Exit Sub
    End If
  End With
  If blnVertical = True And sRotated = "" Then
    Selection.Orientation = wdTextOrientationUpward
  ElseIf blnVertical = False And sRotated = "-" Then
    Selection.Orientation = wdTextOrientationDownward
  ElseIf blnVertical = False And sRotated = "+" Then
    Selection.Orientation = wdTextOrientationUpward
  End If
  Selection.ShapeRange.TextFrame.MarginLeft = 0
  Selection.ShapeRange.TextFrame.MarginRight = 0
  Selection.ShapeRange.TextFrame.MarginTop = 0
  Selection.ShapeRange.TextFrame.MarginBottom = 0
  Selection.ShapeRange.TextFrame.VerticalAnchor = msoAnchorMiddle
  shp.TextFrame.TextRange.Select
  On Error Resume Next
  If sStyleName = g_strStyleBwtHeaderA4v Then
    Call ApplyBwtStyle(g_strStyleHeader)
    Call ApplyIfExistStyle(g_strStyleHF)
    Call ApplyIfExistStyle(g_strStyleBwtHeaderA4v)
  Else
    Call ApplyBwtStyle(g_strStyleFooter)
    Call ApplyIfExistStyle(sStyleName)
  End If
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  On Error GoTo 0
  If nSize <> 0 Then
    Selection.Font.Size = nSize
  End If
  If vAlign <> 0 Then
    Selection.ParagraphFormat.Alignment = vAlign
  End If
  Selection.TypeText Text:=sText
  shp.Select
End Sub
Sub AddTextBoxFooter( _
  sText As String, _
  blnVertical As Boolean, _
  nLeft As Single, _
  nTop As Single, _
  nWidth As Single, _
  nHeight As Single, _
  sStyleName As String, _
  nLineWeight As Single, _
  vAlign, _
  nSize As Single, _
  nCor1 As Single, _
  sRotated As String, _
  shp As Shape, _
  Optional nA)
  If Not IsMissing(nA) Then
    nTop = nTop + nA
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
  Set shp = Selection.HeaderFooter.Shapes.AddTextbox( _
    msoTextOrientationHorizontal, _
    10, _
    600, _
    100, _
    50)
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    If nLineWeight = 0 Then
      .Line.visible = msoFalse
    End If
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    If sRotated = "" Then
      .Left = CentimetersToPoints(nLeft)
      .Top = CentimetersToPoints(29.7 - 0.5 - nTop - nCor1)
      .Width = CentimetersToPoints(nWidth)
      .Height = CentimetersToPoints(nHeight)
    ElseIf sRotated = "-" Then
      .Left = CentimetersToPoints(0.5 + nCor1 + nTop - nHeight)
      .Top = CentimetersToPoints(nLeft)
      .Width = CentimetersToPoints(nHeight)
      .Height = CentimetersToPoints(nWidth)
    ElseIf sRotated = "+" Then
      .Left = CentimetersToPoints(29.7 - nTop - 0.5 - nCor1)
      .Top = CentimetersToPoints(21 - nLeft - nWidth)
      .Width = CentimetersToPoints(nHeight)
      .Height = CentimetersToPoints(nWidth)
    Else
      MsgBox "Надо задать плюс или минус"
      Exit Sub
    End If
  End With
  If blnVertical = True And sRotated = "" Then
    Selection.Orientation = wdTextOrientationUpward
  ElseIf blnVertical = False And sRotated = "-" Then
    Selection.Orientation = wdTextOrientationDownward
  ElseIf blnVertical = False And sRotated = "+" Then
    Selection.Orientation = wdTextOrientationUpward
  End If
  With Selection.ShapeRange.TextFrame
    If blnVertical = True And sRotated = "" Then
      Selection.ShapeRange.TextFrame.MarginLeft = 0
      Selection.ShapeRange.TextFrame.MarginRight = 0
      Selection.ShapeRange.TextFrame.MarginTop = CentimetersToPoints(0.05)
      Selection.ShapeRange.TextFrame.MarginBottom = CentimetersToPoints(0.05)
    Else
      Selection.ShapeRange.TextFrame.MarginLeft = CentimetersToPoints(0.05)
      Selection.ShapeRange.TextFrame.MarginRight = CentimetersToPoints(0.05)
      Selection.ShapeRange.TextFrame.MarginTop = 0
      Selection.ShapeRange.TextFrame.MarginBottom = 0
    End If
  End With
  Selection.ShapeRange.TextFrame.VerticalAnchor = msoAnchorMiddle
  shp.TextFrame.TextRange.Select
  On Error Resume Next
  Selection.Style = ActiveDocument.Styles(sStyleName)
  If nSize <> 0 Then
    Selection.Font.Size = nSize
  End If
  If vAlign <> 0 Then
    Selection.ParagraphFormat.Alignment = vAlign
  End If
  Selection.TypeText Text:=sText
  shp.Select
End Sub
Sub AddGostFrame( _
  nCor1 As Single, _
  nLineWeight As Single, _
  sForm As String, _
  sRotated As String, _
  shp As Shape, _
  nA As Single)
Dim nW As Single, nH As Single
  If sRotated = "" Then
    nW = 21 - 2 - 0.5 - nCor1
    nH = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
  Else
    nW = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
    nH = 21 - 2 - 0.5 - nCor1
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Set shp = Selection.HeaderFooter.Shapes.AddShape( _
    msoTextOrientationHorizontal, _
    10, _
    10, _
    100, _
    50)
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    .Line.ForeColor = wdBlack
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    If sRotated = "" Then
      If sForm = "a" Then
        .Left = CentimetersToPoints(2)
        .Top = CentimetersToPoints(0.5 + nCor1)
      ElseIf sForm = "b" Then
        .Left = CentimetersToPoints(0.5 + nCor1)
        .Top = CentimetersToPoints(0.5 + nCor1)
      Else
        MsgBox "Надо задать a или b"
        Exit Sub
      End If
    Else
      If sForm = "a" Then
        .Left = CentimetersToPoints(0.5 + nCor1 + nA)
        .Top = CentimetersToPoints(2)
      ElseIf sForm = "b" Then
        .Left = CentimetersToPoints(0.5 + nCor1 + nA)
        .Top = CentimetersToPoints(0.5 + nCor1)
      End If
    End If
    .Width = CentimetersToPoints(nW)
    .Height = CentimetersToPoints(nH)
  End With
  Selection.Collapse
End Sub
Sub AddGostFrame2021_testing()
Dim shp(1) As Shape
  Call AddGostFrame2021("eskd", "a4", "v", "a", 0.2, 1.5, shp(1), 0.3)
End Sub
Sub AddGostFrame2021( _
  ByVal sESKD As String, _
  sA4 As String, _
  sV As String, _
  sA As String, _
  nCor1 As Single, _
  nLineWeight As Single, _
  shp As Shape, _
  nA As Single)
Dim nW As Single, nH As Single, nLeft As Single, nTop As Single
  If sESKD <> "eskd" And sESKD <> "spds" Then
    sESKD = "eskd"
  End If
  Select Case sESKD & " " & sA4 & " " & sV
    Case "eskd a4 v", "eskd_eng a4 v"
      nW = 21 - 2 - 0.5 - nCor1
      nH = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
    Case "eskd a4 r", "eskd_eng a4 r"
      nH = 21 - 2 - 0.5 - nCor1
      nW = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
    Case "eskd a4 h"
      nW = 29.7 - 2 - 0.5 - nCor1
      nH = 21 - 0.5 - 0.5 - 2 * nCor1 - nA
    Case "eskd a3 v"
      nW = 29.7 - 2 - 0.5 - nCor1
      nH = 42 - 0.5 - 0.5 - 2 * nCor1 - nA + 0.0015
    Case "eskd a3 h"
      nW = 42 - 2 - 0.5 - nCor1
      nH = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
    Case "eskd a3 r"
      nW = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
      nH = 42 - 2 - 0.5 - nCor1
  End Select
  Select Case sA & " " & sV
    Case "a v"
      nLeft = 2
      nTop = 0.5 + nCor1
    Case "a h"
      nLeft = 2
      nTop = 0.5 + nCor1
    Case "a r"
      nTop = 2
      nLeft = 0.5 + nCor1 + nA
    Case "b v"
      nLeft = 0.5 + nCor1
      nTop = 0.5 + nCor1
  End Select
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Set shp = Selection.HeaderFooter.Shapes.AddShape(msoTextOrientationHorizontal, 10, 10, 100, 50)
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    .Line.ForeColor = wdBlack
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .Width = CentimetersToPoints(nW)
    .Height = CentimetersToPoints(nH)
    .Left = CentimetersToPoints(nLeft)
    .Top = CentimetersToPoints(nTop)
  End With
  Selection.Collapse
End Sub
Sub SetPageSetup_test()
  Call SetPageSetup("a3", "h")
End Sub
Sub SetPageSetup(sA4 As String, sV As String)
Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With ActiveDocument.Sections(lng1).PageSetup
    On Error Resume Next
    Select Case sA4
      Case "a3"
        If sV = "v" Then
          .Orientation = wdOrientPortrait
          .PageWidth = CentimetersToPoints(29.7)
          .PageHeight = CentimetersToPoints(42.005)
        ElseIf sV = "r" Then
          .Orientation = wdOrientPortrait
          .PageWidth = CentimetersToPoints(29.7)
          .PageHeight = CentimetersToPoints(42.005)
        Else
          .Orientation = wdOrientLandscape
          .PageWidth = CentimetersToPoints(42.005)
          .PageHeight = CentimetersToPoints(29.7)
        End If
      Case "a4"
        If sV = "v" Then
          .Orientation = wdOrientPortrait
          .PageWidth = CentimetersToPoints(21)
          .PageHeight = CentimetersToPoints(29.7)
        Else
          .Orientation = wdOrientLandscape
          .PageWidth = CentimetersToPoints(29.7)
          .PageHeight = CentimetersToPoints(21)
        End If
      Case "a3_NTO"
        If sV = "v" Then
          .PageWidth = CentimetersToPoints(29.7)
          .PageHeight = CentimetersToPoints(42.005)
        Else
          .PageWidth = CentimetersToPoints(42.005)
          .PageHeight = CentimetersToPoints(29.7)
        End If
    End Select
    On Error GoTo 0
  End With
End Sub
Sub SetPageSetupA4()
  With ActiveDocument.PageSetup
    .LineNumbering.Active = False
    .Orientation = wdOrientPortrait
    .TopMargin = CentimetersToPoints(2)
    .BottomMargin = CentimetersToPoints(2)
    .LeftMargin = CentimetersToPoints(2)
    .RightMargin = CentimetersToPoints(2)
    .Gutter = CentimetersToPoints(0)
    .HeaderDistance = CentimetersToPoints(0.7)
    .FooterDistance = CentimetersToPoints(0.7)
    .PageWidth = CentimetersToPoints(21)
    .PageHeight = CentimetersToPoints(29.7)
  End With
End Sub
Sub SetPageSetupA5()
  With ActiveDocument.PageSetup
    .Orientation = wdOrientLandscape
    .TopMargin = CentimetersToPoints(1.5)
    .BottomMargin = CentimetersToPoints(1.5)
    .LeftMargin = CentimetersToPoints(2)
    .RightMargin = CentimetersToPoints(2)
    .Gutter = CentimetersToPoints(0)
    .HeaderDistance = CentimetersToPoints(0.6)
    .FooterDistance = CentimetersToPoints(0.6)
    .PageWidth = CentimetersToPoints(21)
    .PageHeight = CentimetersToPoints(14.8)
  End With
End Sub
Sub AddGostFrame2( _
  nCor1 As Single, _
  nLineWeight As Single, _
  sForm As String, _
  sRotated As String, _
  shp As Shape, _
  nA As Single)
Dim nW As Single, nH As Single
Dim nX As Single
  nX = 0.2
  If sRotated = "" Then
    nW = 21 - 2 - 0.5 - nCor1 - nX
    nH = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
  Else
    nW = 29.7 - 0.5 - 0.5 - 2 * nCor1 - nA
    nH = 21 - 2 - 0.5 - nCor1 - nX
  End If
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Set shp = Selection.HeaderFooter.Shapes.AddShape( _
    msoTextOrientationHorizontal, _
    10, _
    10, _
    100, _
    50)
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    .Line.ForeColor = wdBlack
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    If sRotated = "" Then
      If sForm = "a" Then
        .Left = CentimetersToPoints(2 + nX)
        .Top = CentimetersToPoints(0.5 + nCor1)
      ElseIf sForm = "b" Then
        .Left = CentimetersToPoints(0.5 + nCor1)
        .Top = CentimetersToPoints(0.5 + nCor1)
      Else
        MsgBox "Надо задать a или b"
        Exit Sub
      End If
    Else
      .Left = CentimetersToPoints(0.5 + nCor1 + nA)
      .Top = CentimetersToPoints(2 + nX)
    End If
    .Width = CentimetersToPoints(nW)
    .Height = CentimetersToPoints(nH)
  End With
  Selection.Collapse
End Sub
Public Function fncGetFileName()
  Dim F As Object
  Set F = Application.FileDialog(msoFileDialogFilePicker)
  Dim varFile As Variant
  Dim sFile As String
  With F
    .Title = "Выбор файла со стандартными блоками для колонтитулов"
    .InitialFileName = ActiveDocument.Path
    Dim sStartUp As String, s As String
    sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
    s = sStartUp & "\BWT\Blocks"
    .InitialFileName = s
    .Filters.Clear
    .Filters.Add "Word files", "*.dotx; *.dotm"
    .Show
    .AllowMultiSelect = False
    For Each varFile In .SelectedItems
       sFile = varFile
    Next varFile
  End With
  Dim i As Integer
  For i = 1 To Len(sFile)
    If VBA.Left(VBA.Right(sFile, i), 1) = "\" Then
      sFile = VBA.Right(sFile, i - 1)
    End If
  Next i
  fncGetFileName = sFile
End Function
Sub GetFilePathAndName(sAfterSTARTUP As String, ByRef sFilePath As String, ByRef sFileName As String)
  Dim F As Object
  Set F = Application.FileDialog(msoFileDialogFilePicker)
  Dim varFile As Variant
  With F
    .Title = "Выбор файла со стандартными блоками для колонтитулов"
    .InitialFileName = ActiveDocument.Path
    Dim sStartUp As String, s As String
    sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
    s = sStartUp & sAfterSTARTUP
    .InitialFileName = s
    .Filters.Clear
    .Filters.Add "Word files", "*.dotx; *.dotm"
    .Show
    .AllowMultiSelect = False
    For Each varFile In .SelectedItems
       sFilePath = varFile
    Next varFile
  End With
  Dim i As Integer
  For i = Len(sFilePath) To 1 Step -1
    If VBA.Mid(sFilePath, i, 1) = "\" Then
      sFileName = VBA.Right(sFilePath, Len(sFilePath) - i)
      Exit For
    End If
  Next i
End Sub
Public Sub InsertBBFromTemplate(sBB As String)
  Dim blnExitSub As Boolean, sFile As String, sFullPath As String
  Dim nTM As Single, nBM As Single, nLM As Single, nRM As Single, nPW As Single, nPH As Single
  Dim oWordDoc As Word.Document
  Set oWordDoc = ActiveDocument
  Dim sStartUp As String
  sFile = frmBwtHeaderFooterDialog.txtFileWithF.Text
  sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
  sFullPath = sStartUp & "\BWT\Blocks\" & sFile
  On Error Resume Next
  Documents.Open fileName:=sFullPath, ReadOnly:=True
  If Err.Number <> 0 Then
    MsgBox "Укажите имя существующего файла!"
    blnExitSub = True
    Exit Sub
  End If
  On Error GoTo 0
  oWordDoc.Activate
  If blnExitSub Then Exit Sub
  Call InsertBuildingBlockFromAnyTemplate(sFullPath, sFile, sBB)
  Documents(sFullPath).Close SaveChanges:=wdDoNotSaveChanges
  oWordDoc.Activate
End Sub
Private Sub TestInsertBuildingBlockFromClosedTemplate()
  Dim s As String
  s = "C:\Users\AlexBir\AppData\Roaming\Microsoft\Word\STARTUP\BWT\" _
    & "ГП 1.6 (2023.12.10)(исходник).dotm"
  Dim oWordDoc As Word.Document
  Set oWordDoc = ActiveDocument
  Documents.Open fileName:=s, ReadOnly:=True
  oWordDoc.Activate
  On Error Resume Next
  Dim oTmp As Template
  For Each oTmp In Templates
    If oTmp.Name = "ГП 1.6 (2023.12.10)(исходник).dotm" Then
      Application.Templates(s).BuildingBlockEntries("me").Insert _
        Where:=Selection.Range, RichText:=True
      Documents(s).Close SaveChanges:=wdDoNotSaveChanges
      Exit Sub
    End If
  Next oTmp
  On Error GoTo 0
End Sub
Public Sub InsertBuildingBlockFromAnyTemplate(sFullPath As String, sFile As String, sBlock As String)
  On Error Resume Next
  Dim oTmp As Template
  For Each oTmp In Templates
    If oTmp.Name = sFile Then
      If Selection.Information(wdWithInTable) Then
        Dim oRange As Range
        Set oRange = Selection.Range
        Selection.Tables(1).Select
        Selection.Collapse
        Selection.MoveUp Unit:=wdLine, Count:=1
        Application.Templates(sFullPath).BuildingBlockEntries(sBlock).Insert _
          Where:=Selection.Range, RichText:=True
        oRange.Select
      Else
        Application.Templates(sFullPath).BuildingBlockEntries(sBlock).Insert _
          Where:=Selection.Range, RichText:=True
      End If
      Debug.Print "Вставка блока из файла: " & vbCrLf _
        & sFullPath
      On Error GoTo 0
      Selection.Delete
      Exit Sub
    End If
  Next oTmp
  On Error GoTo 0
End Sub
Public Sub GetHeaderFooterPropeties()
  Dim k As Integer
  k = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
  With frmBwtHeaderFooterDialog.cbProjectDocNumber
    .AddItem "0"
    .AddItem "1" & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment1", frmStamp_data.txtProjectDocComment1)
    .AddItem "2" & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment2", frmStamp_data.txtProjectDocComment2)
    .AddItem "3" & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment3", frmStamp_data.txtProjectDocComment3)
    .AddItem "4" & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment4", frmStamp_data.txtProjectDocComment4)
    .AddItem "5" & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment5", frmStamp_data.txtProjectDocComment5)
    .AddItem "6" & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment6", frmStamp_data.txtProjectDocComment6)
    .AddItem "7" & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment7", frmStamp_data.txtProjectDocComment7)
    If k > 0 Then
      .Value = k & " - " & fncGetProperty(ActiveDocument, "ProjectDocComment" & k)
    Else
      .Value = k
    End If
  End With
  With frmBwtHeaderFooterDialog.lbComment
    Select Case k
      Case 0
        .Caption = ""
      Case 1
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment1", frmStamp_data.txtProjectDocComment1)
      Case 2
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment2", frmStamp_data.txtProjectDocComment2)
      Case 3
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment3", frmStamp_data.txtProjectDocComment3)
      Case 4
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment4", frmStamp_data.txtProjectDocComment4)
      Case 5
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment5", frmStamp_data.txtProjectDocComment5)
      Case 6
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment6", frmStamp_data.txtProjectDocComment6)
      Case 7
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment7", frmStamp_data.txtProjectDocComment7)
      Case 8
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment8", frmStamp_data.txtProjectDocComment8)
      Case 9
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment9", frmStamp_data.txtProjectDocComment9)
      Case 10
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment10", frmStamp_data.txtProjectDocComment10)
      Case 11
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment11", frmStamp_data.txtProjectDocComment11)
      Case 12
        .Caption = fncGetProperty(ActiveDocument, "ProjectDocComment12", frmStamp_data.txtProjectDocComment12)
    End Select
    If .Caption <> "" Then .Caption = .Caption & ":"
  End With
End Sub
Sub DetermineA3_test()
  Dim k As Integer
  k = Selection.Information(wdActiveEndSectionNumber)
  Dim sPageSetup As String
  Call DetermineA3(k, sPageSetup)
  Debug.Print sPageSetup
End Sub
Sub DetermineA3(k As Integer, sPageSetup As String)
  Dim PW As Single
  Dim PH As Single
  With ActiveDocument.Sections(k).PageSetup
    PW = PointsToCentimeters(.PageWidth)
    PH = PointsToCentimeters(.PageHeight)
    If PW < PH Then
      If Abs(PW - 29.7) < 0.1 _
      And Abs(PH - 42) < 0.1 Then
        sPageSetup = "A3v"
      Else
        sPageSetup = "A4v"
      End If
    Else
      If Abs(PW - 42) < 0.1 _
      And Abs(PH - 29.7) < 0.1 Then
        sPageSetup = "A3h"
      Else
        sPageSetup = "A4h"
      End If
    End If
  End With
End Sub
