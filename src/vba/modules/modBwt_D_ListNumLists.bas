Attribute VB_Name = "modBwt_D_ListNumLists"
' Назначение — Нумерация пунктов списков полями LISTNUM.
' Вход — Абзацы или ячейки в выделении, префикс схемы списка, уровень и обозначение пункта.
' Обработка — Обрабатывает один пункт или группу пунктов, учитывает границы ячеек и настройки
'   оформления.
' Выход — В обработанных пунктах установлены поля LISTNUM и соответствующее оформление списка.
Option Explicit
Option Private Module
Sub SeveralListNumsL( _
      strListNumPrefix As String, _
      varA As Variant, _
      i As Integer, _
      j As Integer, _
      strSymbol As String, _
      blnSpecial As Boolean, _
      blnKeepWithNext As Boolean, _
      blnSeverelParagraphsSelected As Boolean)
Dim blnFieldCodesWereShowed As Boolean
Dim lngStart As Long, lngEnd As Long
Dim oRng As Range
Dim blnWithInTable As Boolean
Dim blnEmptyParagraph As Boolean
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
Dim varRemoveTrash
  Call MemoryRemoveTrash(True, varRemoveTrash)
  If varRemoveTrash = "Remove" Then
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
  End If
  If ActiveWindow.View.ShowFieldCodes = True Then
    blnFieldCodesWereShowed = True
  Else
    blnFieldCodesWereShowed = False
  End If
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  If Selection.Information(wdWithInTable) = True Then
    blnWithInTable = True
  Else
    blnWithInTable = False
  End If
  If lngStart = lngEnd _
  And (Selection.Text = VBA.Chr(13) Or Selection.Text = VBA.Chr(13) & VBA.Chr(7)) Then
    blnEmptyParagraph = True
  Else
    blnEmptyParagraph = False
  End If
Dim blnFirstParagraph As Boolean
  blnFirstParagraph = True
Dim lngCurrent As Long
Dim lngTmp As Long
  If blnWithInTable Then
    Call InsertListnumInCellsL(strListNumPrefix, varA, i, j, strSymbol, blnSpecial, _
      blnKeepWithNext, blnFirstParagraph, blnSeverelParagraphsSelected, oRng) '!!!
  Else
    ActiveDocument.Range(Start:=lngStart, End:=lngStart).Select
    lngCurrent = lngStart
    Do
      lngTmp = Selection.Range.Start
      Call OneListNumL(strListNumPrefix, varA, i, j, strSymbol, blnSpecial, _
        blnKeepWithNext, blnSeverelParagraphsSelected, blnFirstParagraph) 'вставляем LISTNUM !!!
      blnFirstParagraph = False
      If lngEnd - lngStart <= 1 Then Exit Do
      Selection.MoveDown Unit:=wdParagraph, Count:=1
      lngCurrent = Selection.Range.Start
      If lngCurrent >= oRng.End Or lngTmp = lngCurrent Then
        Exit Do
      End If
    Loop
  End If
  oRng.Select
  If i = 1 Or i = 37 Then
    Call ListnumToText
  End If
  If varRemoveTrash = "Remove" Then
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
  End If
  If blnEmptyParagraph = True Then
    Selection.EndKey Unit:=wdLine
    If Selection.Text = VBA.Chr(11) Then
      Selection.MoveRight Unit:=wdCharacter, Count:=1
    End If
  End If
  If blnFieldCodesWereShowed = True Then
    ActiveWindow.View.ShowFieldCodes = True
  Else
    ActiveWindow.View.ShowFieldCodes = False
  End If
End Sub
Sub InsertListnumInCellsL( _
      strListNumPrefix As String, _
      varA As Variant, _
      ii As Integer, _
      jj As Integer, _
      strSymbol As String, _
      blnSpecial As Boolean, _
      blnKeepWithNext As Boolean, _
      blnFirstParagraph As Boolean, _
      blnSeverelParagraphsSelected As Boolean, _
      oRng)
Dim lngCurrent As Long
Dim lngTmp As Long
Dim lngStart As Long, lngEnd As Long
  lngStart = oRng.Start
  lngEnd = oRng.End
Dim iRowStart As Integer
Dim iRowEnd As Integer
Dim iColumnStart As Integer
Dim iColumnEnd As Integer
Dim i As Integer, j As Integer
Dim RowNum As Long, ColNum As Long
  Call GetSelectedCellsInfo(iRowStart, iRowEnd, iColumnStart, iColumnEnd)
  For i = iRowStart To iRowEnd
    For j = iColumnStart To iColumnEnd
      If blnFirstParagraph = False Then
        On Error Resume Next
        Selection.Tables(1).Cell(Row:=i, Column:=j).Range.Select
        If Err.Number <> 0 Then
          On Error GoTo 0
          Err.Number = 0
          Exit For
        End If
        Selection.MoveLeft
        On Error GoTo 0
      Else
        Selection.StartOf Unit:=wdParagraph
      End If
      Do
        Call OneListNumL(strListNumPrefix, varA, ii, jj, strSymbol, blnSpecial, _
          blnKeepWithNext, blnSeverelParagraphsSelected, blnFirstParagraph) ' первое отличие !!!!
        blnFirstParagraph = False
        If lngEnd - lngStart <= 1 Then Exit Do
        lngTmp = Selection.Range.Start
        Selection.MoveDown Unit:=wdParagraph, Count:=1
        lngCurrent = Selection.Range.Start
        If lngCurrent >= oRng.End Or lngTmp = lngCurrent Then
          Exit Sub
        End If
        On Error Resume Next
        RowNum = -33
        ColNum = -33
        If Selection.Information(wdWithInTable) Then
          RowNum = Selection.Cells(1).RowIndex
          ColNum = Selection.Cells(1).ColumnIndex
        End If
        On Error GoTo 0
        If RowNum = -33 Or ColNum = -33 _
        Or RowNum <> i Or ColNum <> j Then
          Exit Do
        End If
      Loop
    Next j
  Next i
End Sub
Sub OneListNumL( _
      strListNumPrefix As String, _
      A As Variant, _
      i As Integer, _
      j As Integer, _
      strSymbol As String, _
      blnSpecial As Boolean, _
      blnKeepWithNext As Boolean, _
      blnSeverelParagraphsSelected As Boolean, _
      blnFirstParagraph As Boolean)
  Dim blnClear As Boolean
  blnClear = True
Dim strListnumName As String
Dim intIS As Integer
Dim intLevel As Integer
Dim strStyle As String
Dim s As String
Dim blnBreak As Boolean
Dim blnListnum As Boolean
Dim sFieldCode As String
  Selection.StartOf Unit:=wdParagraph
  If Selection.Text = VBA.Chr(12) Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1
    blnBreak = True
  Else
    blnBreak = False
  End If
Dim myRange As Range
Dim x1
  x1 = Selection.Range.Start
  Set myRange = ActiveDocument.Range(Start:=x1, End:=x1)
  myRange.Select
  If blnFirstParagraph = False Or blnSpecial = True Then
    intIS = -1
  ElseIf blnFirstParagraph = True And Selection.Information(wdWithInTable) = True Then
    Dim parNum
    parNum = ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count
    Selection.StartOf Unit:=wdCell
    If ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count = parNum Then
      intIS = 1
    Else
      intIS = -33
      myRange.Select
    End If
  Else
    intIS = -33
  End If
  If intIS = -33 Then
    If blnBreak = False Then
      Selection.MoveUp Unit:=wdParagraph, Count:=1
    Else
      Selection.MoveUp Unit:=wdParagraph, Count:=2
    End If
    If Selection.Range.Start = x1 Then
      intIS = 1
      GoTo LineStartOfDocument
    End If
    s = ActiveDocument.Paragraphs _
      (ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count).Style
    If s = A(i + 1) Or s = A(i + 2) Or s = A(i + 3) Then
      Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      If Selection.Fields.Count > 0 Then
        sFieldCode = Selection.Fields(1).Code.Text
        If sFieldCode Like "*LISTNUM*" & strListNumPrefix & A(i) & "*[7-9]*" Then
          blnListnum = True
        Else
          blnListnum = False
        End If
      Else
        blnListnum = False
      End If
      If blnListnum = True Then
        intIS = -1
      Else
        intIS = 1
      End If
    Else
      intIS = 1
    End If
  End If
LineStartOfDocument:
  myRange.Select
  If j <> 1 And j <> 2 And j <> 3 Then
    intLevel = 7
    strStyle = ""
    strListnumName = A(i)
    GoTo Line2
  End If
  strListnumName = A(i)
  s = ActiveDocument.Paragraphs _
    (ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count).Style
Dim ii As Integer
Dim jj As Integer
    For ii = 1 To 40
      If s = A(ii) Then
        GoTo Line1
      End If
    Next ii
Line1:
  Select Case ii
    Case 2, 6, 10, 14, 18, 22, 26, 30, 34, 38
      intLevel = 7
      strStyle = A(i + 1)
    Case 3, 7, 11, 15, 19, 23, 27, 31, 35, 39
      intLevel = 8
      strStyle = A(i + 2)
    Case 4, 8, 12, 16, 20, 24, 28, 32, 36, 40
      intLevel = 9
      strStyle = A(i + 3)
    Case Else
      intLevel = 7
      strStyle = A(i + 1)
  End Select
Line2:
  If strListnumName <> "" Then
  Dim oRngTemp As Range
  Dim blnEmptyLastPar As Boolean
    Set oRngTemp = Selection.Range
    Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    If Selection.Paragraphs.Count > 1 Then
      oRngTemp.Select
      blnEmptyLastPar = True
    End If
  Dim blnFuckingTOC As Boolean
    If Selection.Fields.Count = 0 _
    And Selection.Range.Start = Selection.Range.End Then
      blnFuckingTOC = True
      If blnEmptyLastPar = False Then
        Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      End If
    End If
    If Selection.Fields.Count > 0 Then
      sFieldCode = Selection.Fields(1).Code.Text
      If sFieldCode Like "*LISTNUM*" Then
        blnListnum = True
      Else
        blnListnum = False
      End If
    Else
      blnListnum = False
    End If
  Dim strIS As String
    If intIS = -1 Then
      strIS = ""
    Else
      strIS = " \s " & intIS
    End If
  Dim strLevel As String
    strLevel = " \l " & intLevel
    If blnListnum = True Then
      If strListnumName <> g_strListNumNameL1Bullet Then
        Selection.Fields(1).Code.Text = " LISTNUM  " & strListNumPrefix & _
          strListnumName & strLevel & strIS & " "
      End If
      If strListnumName = g_strListNumNameL1Bullet Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      Else
        Selection.MoveRight Unit:=wdCharacter, Count:=1
      End If
    Else
      myRange.Select
      If fncEquation2007 Then
        Selection.MoveLeft
      End If
      On Error Resume Next
      If strListnumName <> g_strListNumNameL1Bullet Then
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
          Text:="LISTNUM  " & strListNumPrefix & _
           strListnumName & strLevel & strIS, PreserveFormatting:=False
      End If
      On Error GoTo 0
      If blnClear Then
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
        Selection.MoveRight Unit:=wdCharacter, Count:=1
      End If
    End If
    Call RemoveTrashL
    If strListnumName <> "" Then
      If Selection.Text = vbTab _
      Or Selection.Text = VBA.Chr(11) _
      Or Selection.Text = " " _
      Or Selection.Text = " " Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      End If
      If strListnumName = g_strListNumNameL1Bullet Then
        strSymbol = ""
      End If
      If strSymbol = vbTab Or strSymbol = VBA.Chr(11) Or strSymbol = " " Then
        Selection.TypeText Text:=strSymbol
      End If
    End If
  End If
  If strStyle <> "" And blnSpecial = False Then
    If Selection.ParagraphFormat.KeepWithNext _
    And blnSeverelParagraphsSelected Then
      Call ApplyBwtStyle(strStyle, True)
    Else
      Call ApplyBwtStyle(strStyle, blnKeepWithNext)
    End If
  End If
End Sub
