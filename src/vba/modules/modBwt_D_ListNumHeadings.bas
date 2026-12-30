Attribute VB_Name = "modBwt_D_ListNumHeadings"
' Назначение — Нумерация заголовков полями LISTNUM.
' Вход — Выделенные абзацы или ячейки, имя схемы, уровень заголовка и параметры начального номера.
' Обработка — Различает одиночное и групповое выделение, определяет границы ячеек и вставляет поля
'   с нужными параметрами.
' Выход — У обработанных заголовков появляются поля нумерации заданного уровня.
Option Explicit
Option Private Module
Sub SeveralListNumsH( _
      strListNumPrefix As String, _
      strListnumName As String, _
      bLevel As Byte, _
      strSymbol As String, _
      strStyleName As String)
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
  Dim blnP2 As Boolean
  If ActiveWindow.View.ShowAll = False Then
    blnP2 = False
    ActiveWindow.View.ShowAll = True
  Else
    blnP2 = True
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
Dim lngCurrent As Long
Dim lngTmp As Long
  If blnWithInTable Then
    Call InsertListnumInCellsH(strListNumPrefix, strListnumName, bLevel, strSymbol, strStyleName, oRng)
  Else
    ActiveDocument.Range(Start:=lngStart, End:=lngStart).Select
    lngCurrent = lngStart
    Do
      lngTmp = Selection.Range.Start
      Call OneListNumH(strListNumPrefix, strListnumName, bLevel, strSymbol, strStyleName)
      If lngEnd - lngStart <= 1 Then Exit Do
      Selection.MoveDown Unit:=wdParagraph, Count:=1
      lngCurrent = Selection.Range.Start
      If lngCurrent >= oRng.End Or lngTmp = lngCurrent Then
        Exit Do
      End If
    Loop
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
  oRng.Select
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
  If blnP2 = True Then
    ActiveWindow.View.ShowAll = True
  Else
    ActiveWindow.View.ShowAll = False
  End If
End Sub
Sub InsertListnumInCellsH( _
      strListNumPrefix As String, _
      strListnumName As String, _
      bLevel As Byte, _
      strSymbol As String, _
      strStyleName As String, _
      oRng)
Dim lngCurrent As Long
Dim lngTmp As Long
Dim lngStart As Long, lngEnd As Long
  lngStart = oRng.Start
  lngEnd = oRng.End
Dim blnFirstParagraph
  blnFirstParagraph = True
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
        blnFirstParagraph = False
      End If
      Do
        Call OneListNumH(strListNumPrefix, strListnumName, bLevel, strSymbol, strStyleName)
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
Sub OneListNumOnly( _
      strListNumPrefix As String, _
      strListnumName As String, _
      bLevel As Byte, _
      strSymbol As String)
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
    Text:="LISTNUM  " & strListNumPrefix & strListnumName & " \l " & bLevel, PreserveFormatting:=False
  Selection.TypeText Text:=" "
  Selection.TypeBackspace
  Selection.TypeText Text:=strSymbol
End Sub
Sub GetListnumStartValue(blnListnum As Boolean, ss As String)
Dim s As String, si As String
Dim i As Long
Dim P, p1, p2
  ss = ""
  blnListnum = False
  If Selection.Fields.Count > 0 Then
    s = Selection.Fields(1).Code.Text
    If s Like "*LISTNUM*" Then
      blnListnum = True
    End If
    If s Like "*LISTNUM*\s #*" Then
      P = InStr(s, "\s")
      For i = P + 3 To Len(s)
        si = VBA.Mid(s, i, 1)
        If si Like "#" Then
          ss = ss & si
        Else
          Exit For
        End If
      Next i
      If ss <> "" Then
        ss = " \s " & ss & " "
      End If
    End If
  End If
End Sub
Sub OneListNumH( _
      strListNumPrefix As String, _
      strListnumName As String, _
      bLevel As Byte, _
      strSymbol As String, _
      strStyleName As String)
  Dim blnClear As Boolean
  blnClear = True
  Selection.StartOf Unit:=wdParagraph
  If Selection.Text = VBA.Chr(12) Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1
  End If
Dim myRange As Range
Dim x1
  x1 = Selection.Range.Start
  Set myRange = ActiveDocument.Range(Start:=x1, End:=x1)
Dim blnEmptyLastPar As Boolean
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  If Selection.Paragraphs.Count > 1 Then
    myRange.Select
    blnEmptyLastPar = True
  End If
Dim blnFuckingTOC As Boolean
Dim blnFuckingTOC2 As Boolean
  If Selection.Fields.Count = 0 _
  And Selection.Range.Start = Selection.Range.End Then
    blnFuckingTOC = True
    If blnEmptyLastPar = False Then
      Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    End If
  ElseIf Selection.Fields.Count >= 1 Then
    If Selection.Fields(1).Code.Text Like "*TOC*" Then
      blnFuckingTOC2 = True
      Selection.MoveRight Unit:=wdCharacter, Count:=1
      Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    End If
  End If
  If Selection.Fields.Count > 1 Then
    Selection.Fields(Selection.Fields.Count).Select
  ElseIf Selection.Range.Start = Selection.Range.End Then
    If strStyleName <> "" Then
      Call ApplyBwtStyle(strStyleName)
    End If
  End If
Dim blnListnum As Boolean
Dim ss As String
  Call GetListnumStartValue(blnListnum, ss)
Dim blnHideForList
  If Selection.Style = g_strCharacterStyleHideForList Then
     blnHideForList = True
  Else
     blnHideForList = False
  End If
  If strListnumName = "" Or bLevel = 0 Then
    If blnListnum = True Then
      If blnHideForList = False Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      End If
    Else
      myRange.Select
    End If
  Else
    If blnListnum = True Then
      If blnHideForList = False Then
        If blnClear Then
          Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
        End If
        Selection.Fields(1).Code.Text = " LISTNUM  " & strListNumPrefix & strListnumName & " \l " & bLevel & ss
        Selection.Collapse (wdCollapseEnd)
      Else
        myRange.Select
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
          Text:="LISTNUM  " & strListNumPrefix & _
          strListnumName & " \l " & bLevel, PreserveFormatting:=False
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.ClearFormatting
        Selection.Collapse (wdCollapseEnd)
      End If
    Else
      myRange.Select
      If blnFuckingTOC = True Then
        If blnEmptyLastPar = False Then
          Selection.MoveRight Unit:=wdCharacter, Count:=1
        End If
      ElseIf blnFuckingTOC2 = True Then
        Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.MoveRight Unit:=wdCharacter, Count:=1
      End If
      Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
        Text:="LISTNUM  " & strListNumPrefix & _
        strListnumName & " \l " & bLevel, PreserveFormatting:=False
      If blnClear Then
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
        Selection.MoveRight Unit:=wdCharacter, Count:=1
      End If
    End If
  End If
  Call RemoveTrashH
  If Selection.Information(wdWithInTable) = False Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Dim blnStartEqualToEnd
    If Selection.Range.Start = Selection.Range.End Then
      blnStartEqualToEnd = True
    Else
      blnStartEqualToEnd = False
    End If
    If blnStartEqualToEnd = True And bLevel <> 0 Then
    End If
    Dim k As Integer
    For k = 1 To 10
      If Selection.Fields.Count = 1 Then
        If Selection.Fields(1).Type = wdFieldListNum _
        Or Selection.Fields(1).Type = wdFieldSequence Then
          Selection.Collapse (wdCollapseEnd)
          Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Else
          If blnStartEqualToEnd = False Then
            Selection.MoveLeft Unit:=wdCharacter, Count:=1
          End If
          Exit For
        End If
      Else
        If blnStartEqualToEnd = False Then
          Selection.MoveLeft Unit:=wdCharacter, Count:=1
        End If
        Exit For
      End If
    Next k
  End If
  If Selection.Text = vbTab _
  Or Selection.Text = VBA.Chr(11) _
  Or Selection.Text = " " _
  Or Selection.Text = " " Then
    Selection.Delete Unit:=wdCharacter, Count:=1
  End If
  If Selection.Text = " " Then
    Selection.Delete Unit:=wdCharacter, Count:=1
  End If
  Selection.Collapse
  If strSymbol = vbTab Or strSymbol = VBA.Chr(11) Or strSymbol = " " Then
    If blnHideForList = False Then
      Selection.TypeText Text:=strSymbol
      Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      Dim oStyle As Style
      Set oStyle = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
      Selection.Style = ActiveDocument.Styles(oStyle.NameLocal)
      Selection.MoveRight Unit:=wdCharacter, Count:=1
    End If
  End If
  If strStyleName <> "" Then
    Call ApplyBwtStyle(strStyleName)
    On Error GoTo 0
  End If
End Sub
Sub GetSelectedCellsInfo( _
      iRowStart As Integer, _
      iRowEnd As Integer, _
      iColumnStart As Integer, _
      iColumnEnd As Integer)
  Dim lngStart As Long
  Dim lngEnd As Long
  If Selection.Information(wdWithInTable) = False Then
    MsgBox "Выделение не в таблице."
  Else
    lngStart = Selection.Range.Start
    lngEnd = Selection.Range.End
    iRowEnd = Selection.Information(wdEndOfRangeRowNumber)
    iColumnEnd = Selection.Information(wdEndOfRangeColumnNumber)
    Selection.Collapse Direction:=wdCollapseStart
    iRowStart = Selection.Information(wdEndOfRangeRowNumber)
    iColumnStart = Selection.Information(wdEndOfRangeColumnNumber)
    ActiveDocument.Range(Start:=lngStart, End:=lngEnd).Select
  End If
End Sub
Sub GetSelectedParagraphsNumber(ByRef i As Long, ByRef A, ByRef B)
Dim myRange As Range
  A = Selection.Range.Start
  B = Selection.Range.End
  If A = B Then
    i = 1
    Exit Sub
  End If
  Set myRange = ActiveDocument.Range(Start:=A, End:=A)
  myRange.Select
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "^p"
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  i = 0
  Do
    Selection.Find.Execute
    i = i + 1
    If Selection.Range.End >= B Then Exit Do
  Loop
  myRange.Select
End Sub
