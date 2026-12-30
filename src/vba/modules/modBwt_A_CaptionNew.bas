Attribute VB_Name = "modBwt_A_CaptionNew"
' Назначение — Оформление номера формулы и исправление сетки таблицы с формулой.
' Вход — Текущая формула или ячейка, положение выделения и параметры команды.
' Обработка — A_InsertCaptionEquation обрабатывает подпись формулы, FixEquationGrid исправляет
'   табличное размещение. Вспомогательные тесты работают с ячейками и полями.
' Выход — Меняются подпись формулы и, для команды исправления, оформление таблицы.
Option Explicit
Option Private Module
Sub Test_DeleteCellText()
  Selection.Cells(1).Range.Select
  Selection.Delete
End Sub
Sub Test_SelectCutField()
  Dim F As Field
  Dim iFieldLength As Integer
  Dim rngF As Range
  For Each F In Selection.Paragraphs(1).Range.Fields
    If F.Type = wdFieldSequence Then
      iFieldLength = Len(F.Code)
      If F.result.End + 1 + 1 > ActiveDocument.Range.End Then
        Set rngF = ActiveDocument.Range(F.result.Start - 3 - iFieldLength, ActiveDocument.Range.End)
      Else
        Set rngF = ActiveDocument.Range(F.result.Start - 3 - iFieldLength, F.result.End + 1 + 1)
      End If
      If VBA.Left(rngF.Text, 1) = "(" _
      And VBA.Right(rngF.Text, 1) = ")" Then
        rngF.Select
      End If
      Selection.Cut
      Exit For
    End If
  Next F
End Sub
Sub TestCopyPasteEqFromTable()
  Call DefineStylesP
  Selection.Paragraphs(1).Range.Select
  Selection.EndOf wdCell
  Selection.TypeParagraph
  Selection.Cells(1).Range.Paragraphs(1).Range.Select
  Selection.Copy
  Selection.SplitTable
  Selection.Paste
  Selection.Delete
  Dim oTable As Table
  Set oTable = Selection.Tables(1)
  Selection.MoveLeft
  Call A_InsertCaptionEquation("Center", "NoKeyPressed")
  oTable.Select
End Sub
Sub TestNumberOfParsInCell()
  Dim iRowNumber As Integer
  Dim iColumnNumber As Integer
  Dim iParNumber As Integer
  iRowNumber = Selection.Information(wdEndOfRangeRowNumber)
  iColumnNumber = Selection.Information(wdEndOfRangeColumnNumber)
  iParNumber = Selection.Tables(1).Cell(iRowNumber, iColumnNumber).Range.Paragraphs.Count
  Debug.Print Selection.Cells(1).Range.Paragraphs.Count
End Sub
Public Sub A_InsertCaptionEquation(strInput As String, Optional x As Variant, Optional blnNoSEQ As Boolean)
  Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
  Application.ScreenUpdating = False
  Dim blnEsc As Boolean:   If KeyPressed(VK_ESCAPE) Then blnEsc = True
  Dim blnCtrl As Boolean:  If KeyPressed(VK_CONTROL) Then blnCtrl = True
  Dim blnShift As Boolean: If KeyPressed(VK_SHIFT) Then blnShift = True
  Dim blnAlt As Boolean:   If KeyPressed(VK_MENU) Then blnAlt = True
  Call DefineOptionVariables
  Call DefineStylesP
  Dim blnInsertParEq As Variant
  Call DefineWordVariable(True, wv_InsertParEq, g_blnDefaultInsertParEq, blnInsertParEq)
  If blnInsertParEq = "-1" Then blnInsertParEq = True
  If (blnMissing And blnEsc) _
  Or x = "Esc" Then
    Call FixEquationGrid
    Exit Sub
  End If
  Dim blnWithoutNumber As Boolean
  If (blnMissing And blnShift) _
  Or x = "Shift" Or x = "CtrlShift" Then
    blnWithoutNumber = True
  End If
Dim blnEqParAbove As Variant
Dim blnEqParBelow As Variant
Dim bEqGoToNextPar As Byte
Dim blnEqWithoutGrid As Variant
  Call DefineWordVariable(True, wv_EqParAbove, g_blnDefaultEqParAbove, blnEqParAbove)
  Call DefineWordVariable(True, wv_EqParBelow, g_blnDefaultEqParBelow, blnEqParBelow)
  Call DefineWordVariable(True, wv_EqGoToNextPar, g_bDefaultEqGoToNextPar, bEqGoToNextPar)
  Call DefineWordVariable(True, wv_EqWithoutGrid, g_blnDefaultEqWithoutGrid, blnEqWithoutGrid)
  If blnEqParAbove = "-1" Then blnEqParAbove = True
  If blnEqParBelow = "-1" Then blnEqParBelow = True
  If blnEqWithoutGrid = "-1" Then blnEqWithoutGrid = True
  If blnEqParAbove = "0" Then blnEqParAbove = False
  If blnEqParBelow = "0" Then blnEqParBelow = False
  If blnEqWithoutGrid = "0" Then blnEqWithoutGrid = False
  blnEqParAbove = False
  blnEqParBelow = False
  bEqGoToNextPar = 0
  Dim blnEquation2007 As Boolean
  Selection.Paragraphs(1).Range.Select
  blnEquation2007 = fncEquation2007
  Dim blnUseTable As Boolean
  If (blnCtrl = True And blnEqWithoutGrid = True) _
  Or (blnCtrl = False And blnEqWithoutGrid = False) _
  Or blnEquation2007 = True Then
    blnUseTable = True
  End If
  Dim blnInTable As Boolean
  blnInTable = Selection.Information(wdWithInTable)
  Dim F As Field
  Dim blnFixEquation2007 As Boolean
  Dim iFieldLength As Integer
  Dim rngF As Range
  Dim blnCopyPaste As Boolean
  If blnInTable Then
    If blnNoSEQ = False Then
      For Each F In Selection.Tables(1).Range.Fields
        If F.Type = wdFieldSequence Then
          If blnInsertParEq Then
            Call InsertParagraphsTableEquation
          End If
          Selection.MoveLeft Unit:=wdCharacter, Count:=2
          Call FixEquationGrid
          Exit Sub
        End If
      Next F
    End If
      Dim iParCount As Integer
      iParCount = Selection.Cells(1).Range.Paragraphs.Count
      Selection.EndOf wdCell
      Selection.TypeParagraph
      If iParCount = 1 Then
        Selection.Cells(1).Range.Paragraphs(1).Range.Select
      Else
        Dim lngS As Long
        Dim lngE As Long
        lngS = Selection.Cells(1).Range.Paragraphs(1).Range.Start
        lngE = Selection.Cells(1).Range.Paragraphs(iParCount).Range.End
        ActiveDocument.Range(lngS, lngE).Select
      End If
      Selection.Copy
      Dim rngInitialCell As Range
      Set rngInitialCell = Selection.Range
      Selection.EndOf wdCell
      Selection.MoveLeft
      Selection.Delete
      rngInitialCell.Select
      Dim rngInitialPar As Range
      Set rngInitialPar = Selection.Paragraphs(1).Range
      Selection.Range.HighlightColorIndex = wdYellow
      Selection.SplitTable
      If iParCount = 1 Then
        Selection.Paste
        Selection.Delete
      Else
        Selection.MoveRight
      End If
      blnCopyPaste = True
      Selection.MoveLeft
      blnInTable = False
  ElseIf blnInTable = False And blnUseTable Then
    For Each F In Selection.Paragraphs(1).Range.Fields
      If F.Type = wdFieldSequence Then
        Set rngF = ActiveDocument.Range(F.result.End, F.result.End)
        rngF.SetRange rngF.Paragraphs(1).Range.Start, rngF.Paragraphs(1).Range.End
        Dim lngStart As Long
        Dim lngEnd As Long
        With rngF.Find
          .Text = ")"
          .Forward = False
          If .Execute Then
            lngEnd = rngF.End
          End If
          rngF.Collapse wdCollapseStart
          .Text = "("
          If .Execute Then
            lngStart = rngF.Start
          End If
        End With
        If lngStart > 0 And lngEnd > 0 Then
          Set rngF = ActiveDocument.Range(lngStart, lngEnd)
          rngF.Select
          Selection.Cut
          blnFixEquation2007 = True
        End If
        Exit For
      End If
    Next F
  End If
Dim sText As String
Dim sReplacement As String
Dim bForward As Boolean
Dim vWrap
Dim bFormat As Boolean
Dim bMatchCase As Boolean
Dim bMatchWholeWord As Boolean
Dim bMatchWildcards As Boolean
Dim bMatchSoundsLike As Boolean
Dim bMatchAllWordForms As Boolean
  sText = Selection.Find.Text
  sReplacement = Selection.Find.Replacement.Text
  bForward = Selection.Find.Forward
  vWrap = Selection.Find.Wrap
  bFormat = Selection.Find.Format
  bMatchCase = Selection.Find.MatchCase
  bMatchWholeWord = Selection.Find.MatchWholeWord
  bMatchWildcards = Selection.Find.MatchWildcards
  bMatchSoundsLike = Selection.Find.MatchSoundsLike
  bMatchAllWordForms = Selection.Find.MatchAllWordForms
  With Selection.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Text = ""
    .Replacement.Text = ""
    .Wrap = wdFindStop
    .Execute
  End With
Dim varHAH
Dim varAlt
Dim bChapterNumber As Byte
Dim varInsertCaptionSuffix As Variant
Dim strTextLabel As String
Dim bCaptionSeparator As Variant
Dim strCaptionLabel As String
Dim varCaptionSuffix As Variant
  Dim blnInsertFieldsOnly As Variant
  Call DefineWordVariable(True, wv_InsertFieldsOnly, g_blnDefaultInsertFieldsOnly, blnInsertFieldsOnly)
  Dim blnNoUpdateFieldsAfterCaptionInsertion As Variant
  Call DefineWordVariable(True, wv_NoUpdateFieldsAfterCaptionInsertion, _
    g_blnDefaultNoUpdateFieldsAfterCaptionInsertion, blnNoUpdateFieldsAfterCaptionInsertion)
  strTextLabel = g_strTextLabelEquation
  Call MemoryHAH(True, varHAH)
  Call MemoryAlt(True, varAlt)
  If varAlt = "NoAlt" Then
    Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  ElseIf varAlt = "Alt" Then
    Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparator)
  End If
  If varHAH = "H" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingE, g_bDefaultNumberingE, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelEquation1
      varCaptionSuffix = ""
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingEa, g_bDefaultNumberingEa, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelEquation1A
      varCaptionSuffix = ""
    End If
  ElseIf varHAH = "AH" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelEquation2
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelEquation2A
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    End If
  End If
  If varInsertCaptionSuffix = True Then
    strTextLabel = VBA.Left(strTextLabel, 1) & varCaptionSuffix & VBA.Right(strTextLabel, 1)
  End If
  If blnMissing Then
    If (blnEqWithoutGrid = True And blnCtrl = False) _
    Or (blnEqWithoutGrid = False And blnCtrl = True) Then
      blnEqWithoutGrid = True
    Else
      blnEqWithoutGrid = False
    End If
  ElseIf x = "NoKeyPressed" Then
    blnEqWithoutGrid = True
  ElseIf x = "Ctrl" Or x = "CtrlShift" Then
    blnEqWithoutGrid = False
  End If
  If Selection.Information(wdWithInTable) = True _
  And blnInsertFieldsOnly = False _
  And blnEqWithoutGrid = False _
  Then
    MsgBox "Выделение не должно быть в таблице."
    Exit Sub
  End If
  If blnInsertFieldsOnly = False _
  And Selection.Information(wdWithInTable) = False Then '(!) это обязательно, не то абзац будет удален
    Call RemoveTrashE
  End If
  If blnEquation2007 Then
    blnEqWithoutGrid = False
  End If
  If iParCount > 1 Then
    blnEqWithoutGrid = False
  End If
  If strInput = "Left" Then
    Call InsertCaptionEquationL( _
            strCaptionLabel, _
            strTextLabel, _
            varInsertCaptionSuffix, _
            varCaptionSuffix, _
            blnEqParAbove, _
            blnEqParBelow, _
            bEqGoToNextPar, _
            bChapterNumber, _
            bCaptionSeparator, _
            blnInsertFieldsOnly, _
            blnEqWithoutGrid, _
            blnWithoutNumber, iParCount)
  ElseIf strInput = "Center" Then
    Call InsertCaptionEquationC( _
            strCaptionLabel, _
            strTextLabel, _
            varInsertCaptionSuffix, _
            varCaptionSuffix, _
            blnEqParAbove, _
            blnEqParBelow, _
            bEqGoToNextPar, _
            bChapterNumber, _
            bCaptionSeparator, _
            blnInsertFieldsOnly, _
            blnEqWithoutGrid, _
            blnWithoutNumber, iParCount)
  End If
  If blnShift = False Then
    If blnNoUpdateFieldsAfterCaptionInsertion = False Then
      Call UpdateAllFieldsOnSteroids(False)
    End If
  End If
  Call ReopenRefDialog
  If frmBwtRefDialog.visible Then frmBwtRefDialog.ListBoxEquations.TopIndex = frmBwtRefDialog.ListBoxEquations.TopIndex + 1
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = sText
    .Replacement.Text = sReplacement
    .Forward = bForward
    .Wrap = vWrap
    .Format = bFormat
    .MatchCase = bMatchCase
    .MatchWholeWord = bMatchWholeWord
    .MatchWildcards = bMatchWildcards
    .MatchSoundsLike = bMatchSoundsLike
    .MatchAllWordForms = bMatchAllWordForms
  End With
  Call TransformParagraphEquations
  If blnFixEquation2007 Then
    Selection.Delete
    Selection.MoveLeft Unit:=wdCharacter, Count:=2
    Selection.Cells(1).Range.Select
    Selection.Delete
    Selection.Paste
  End If
  If blnInsertParEq Then
    If blnNoSEQ = False Then
      If blnFixEquation2007 Then
      Else
        Selection.MoveLeft Unit:=wdCharacter, Count:=2
      End If
    ElseIf blnNoSEQ = True Then
      Selection.MoveLeft Unit:=wdCharacter, Count:=2
    End If
    If Selection.Information(wdWithInTable) Then
      Call InsertParagraphsTableEquation
    Else
      Call InsertParagraphsTabulationEquation
    End If
  End If
  If blnCopyPaste _
  And blnNoSEQ = False Then
    rngInitialPar.Select
    Selection.Rows(1).Range.Select
  End If
End Sub
Sub TestRowSelect()
  Selection.Rows(1).Range.Select
End Sub
Sub FixEquationGrid()
  Dim NumberOfColumns As Integer
  Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  If Selection.Information(wdWithInTable) = True Then
    With Selection
      .Style = ActiveDocument.Styles(g_strTableStyleEquation)
      .Tables(1).AutoFitBehavior (wdAutoFitWindow)
      NumberOfColumns = .Tables(1).Columns.Count
      .Columns.PreferredWidthType = wdPreferredWidthPercent
      If NumberOfColumns = 2 Then
        .Tables(1).Columns(1).PreferredWidth = 98
        .Tables(1).Columns(2).PreferredWidth = 2
        .Tables(1).Columns(1).Select
        .Style = ActiveDocument.Styles(g_strStyleEq1L)
      ElseIf NumberOfColumns = 3 Then
        On Error GoTo Line1
        .Tables(1).Columns(1).PreferredWidth = 11
        .Tables(1).Columns(2).PreferredWidth = 78
        .Tables(1).Columns(3).PreferredWidth = 11
        On Error GoTo 0
        .Tables(1).Columns(1).Select
        .Style = ActiveDocument.Styles(g_strStyleEq1C)
        .Tables(1).Columns(2).Select
        .Style = ActiveDocument.Styles(g_strStyleEq1C)
      End If
      .Tables(1).Columns(NumberOfColumns).Select
      .Style = ActiveDocument.Styles(g_strStyleEqR)
      Selection.Rows.HeightRule = wdRowHeightAuto
      Selection.Rows.Height = CentimetersToPoints(0)
    End With
    R.Select
    Exit Sub
  Else
    MsgBox "Выделение не в таблице."
    Exit Sub
  End If
Line1:
On Error GoTo 0
End Sub
