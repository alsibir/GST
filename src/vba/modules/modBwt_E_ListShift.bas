Attribute VB_Name = "modBwt_E_ListShift"
' Назначение — Сдвиг уровня заголовков и пунктов списка.
' Вход — Выделение, направление сдвига, текущие стили и поля LISTNUM.
' Обработка — Определяет способ нумерации, заменяет стили абзацев или меняет уровни полей, в том
'   числе в ячейках таблиц.
' Выход — Выбранные заголовки или пункты переходят на другой уровень вложенности.
Option Explicit
Option Private Module
Sub E_ShiftList(sShiftDirection As String)
  Dim varGo
  Call MemoryGoToNext(True, varGo)
  If varGo = "Go" Then
    Dim blnLeft As Boolean
    If sShiftDirection = "ShiftToLeft" Then blnLeft = True Else blnLeft = False
    Call GoToNext(blnLeft)
    Exit Sub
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
  Call SeveralListShifts(sShiftDirection)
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
  Call ReopenRefDialog
End Sub
Sub ShiftHeadingBasedOnStyles(A, strShiftDirection As String, strShiftType)
Dim i As Integer, j As Integer
Dim s1 As String, s2 As String
  If strShiftType = "ShiftOfLevel" Then
    If strShiftDirection = "ShiftToRight" Then
      For i = 4 To 1 Step -1
        For j = 1 To 6
          s1 = A(i, j)
          s2 = A(i + 1, j)
          Call ReplaceParagraphStylesInSelection(s1, s2)
        Next j
      Next i
    ElseIf strShiftDirection = "ShiftToLeft" Then
      For i = 2 To 5
        For j = 1 To 6
          s1 = A(i, j)
          s2 = A(i - 1, j)
          Call ReplaceParagraphStylesInSelection(s1, s2)
        Next j
      Next i
    End If
  ElseIf strShiftType = "ShiftOfStyle" Then
    If strShiftDirection = "ShiftToRight" Then
      For i = 1 To 5
        For j = 2 To 1 Step -1
          s1 = A(i, j)
          s2 = A(i, j + 1)
          Call ReplaceParagraphStylesInSelection(s1, s2)
        Next j
        For j = 5 To 4 Step -1
          s1 = A(i, j)
          s2 = A(i, j + 1)
          Call ReplaceParagraphStylesInSelection(s1, s2)
        Next j
      Next i
    ElseIf strShiftDirection = "ShiftToLeft" Then
      For i = 1 To 5
        For j = 2 To 3
          s1 = A(i, j)
          s2 = A(i, j - 1)
          Call ReplaceParagraphStylesInSelection(s1, s2)
        Next j
        For j = 5 To 6
          s1 = A(i, j)
          s2 = A(i, j - 1)
          Call ReplaceParagraphStylesInSelection(s1, s2)
        Next j
      Next i
    End If
  End If
End Sub
Sub ShiftListBasedOnStyles(A, strShiftDirection As String, strShiftType As String)
Dim i As Integer, j As Integer
Dim s1 As String, s2 As String
  If strShiftType = "ShiftOfStyle" Then
    If strShiftDirection = "ShiftToRight" Then
      For i = 1 To 40
          s1 = A(i)
          Call ChangeKeepWithNext(s1, True)
      Next i
    ElseIf strShiftDirection = "ShiftToLeft" Then
      For i = 1 To 40
          s1 = A(i)
          Call ChangeKeepWithNext(s1, False)
      Next i
    End If
    Exit Sub
  End If
  If strShiftDirection = "ShiftToRight" Then
    For i = 3 To 2 Step -1
        s1 = A(i)
        s2 = A(i + 1)
        Call ReplaceParagraphStylesInSelection(s1, s2, True)
    Next i
  ElseIf strShiftDirection = "ShiftToLeft" Then
    For i = 3 To 4
        s1 = A(i)
        s2 = A(i - 1)
        Call ReplaceParagraphStylesInSelection(s1, s2, True)
    Next i
  End If
  If strShiftDirection = "ShiftToRight" Then
    For i = 35 To 34 Step -1
        s1 = A(i)
        s2 = A(i + 1)
        Call ReplaceParagraphStylesInSelection(s1, s2, True)
    Next i
  ElseIf strShiftDirection = "ShiftToLeft" Then
    For i = 35 To 36
        s1 = A(i)
        s2 = A(i - 1)
        Call ReplaceParagraphStylesInSelection(s1, s2, True)
    Next i
  End If
  If strShiftDirection = "ShiftToRight" Then
    For i = 39 To 38 Step -1
        s1 = A(i)
        s2 = A(i + 1)
        Call ReplaceParagraphStylesInSelection(s1, s2, True)
    Next i
  ElseIf strShiftDirection = "ShiftToLeft" Then
    For i = 39 To 40
        s1 = A(i)
        s2 = A(i - 1)
        Call ReplaceParagraphStylesInSelection(s1, s2, True)
    Next i
  End If
End Sub
Public Sub ReplaceParagraphStylesInSelection(strStyleName1 As String, strStyleName2 As String, Optional blnSaveDirectFormatting)
Dim blnKeepWithNext As Boolean
Dim Par As Paragraph
  For Each Par In Selection.Paragraphs
    If Par.Style = strStyleName1 Then
      blnKeepWithNext = Par.Format.KeepWithNext
      Par.Style = strStyleName2
      If Not IsMissing(blnSaveDirectFormatting) Then
        Par.Format.KeepWithNext = blnKeepWithNext
      End If
    End If
  Next Par
End Sub
Public Sub ChangeKeepWithNext(strStyleName1 As String, blnKeepWithNext As Boolean)
Dim Par As Paragraph
  For Each Par In Selection.Paragraphs
    If Par.Style = strStyleName1 Then
      Par.Format.KeepWithNext = blnKeepWithNext
    End If
  Next Par
End Sub
Public Sub ReplaceParagraphStylesInDocument(strStyleName1 As String, strStyleName2 As String, Optional blnSaveDirectFormatting)
Dim blnKeepWithNext As Boolean
Dim Par As Paragraph
  For Each Par In ActiveDocument.Paragraphs
    If Par.Style = strStyleName1 Then
      blnKeepWithNext = Par.Format.KeepWithNext
      Par.Style = strStyleName2
      If Not IsMissing(blnSaveDirectFormatting) Then
        Par.Format.KeepWithNext = blnKeepWithNext
      End If
    End If
  Next Par
End Sub
Public Sub ReplaceParagraphStylesInTablesInDocument(strStyleName1 As String, strStyleName2 As String, Optional blnSaveDirectFormatting)
Dim blnKeepWithNext As Boolean
Dim Par As Paragraph
  For Each Par In ActiveDocument.Paragraphs
    If Par.Style = strStyleName1 Then
      If Par.Range.Information(wdWithInTable) Then
        blnKeepWithNext = Par.Format.KeepWithNext
        Par.Style = strStyleName2
        If Not IsMissing(blnSaveDirectFormatting) Then
          Par.Format.KeepWithNext = blnKeepWithNext
        End If
      End If
    End If
  Next Par
End Sub
Sub SeveralListShifts(strShiftDirection As String)
Dim strShiftType As String
  If KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False Then
    strShiftType = "ShiftOfStyle"
  ElseIf KeyPressed(VK_SHIFT) = False And KeyPressed(VK_CONTROL) Then
    strShiftType = "ShiftOfStartValue"
  ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) Then
    strShiftType = "ShiftOfRepair"
  ElseIf KeyPressed(VK_MENU) Then
    strShiftType = "ShiftAltNoAlt"
  Else
    strShiftType = "ShiftOfLevel"
  End If
  If strShiftType = "ShiftAltNoAlt" Then
    If strShiftDirection = "ShiftToRight" Then
      Call ChangeNumerationFTE("HAH_ALT")
    Else
      Call ChangeNumerationFTE("HAH_Standard")
    End If
  End If
Dim blnFieldCodesWereShowed As Boolean
Dim lngStart As Long, lngEnd As Long
Dim oRng As Range
Dim blnWithInTable As Boolean
Dim blnEmptyParagraph As Boolean
Dim k As Integer, i As Integer, j As Integer
Dim sStyleName As String
Dim sFieldCode As String
Dim blnListnum As Boolean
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
  Selection.StartOf Unit:=wdParagraph
  If Selection.Text = VBA.Chr(12) Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1
  End If
Dim rngParStart As Range
  Set rngParStart = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call DefineListNumNames
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
Dim blnFuckingTOC As Boolean
  If Selection.Fields.Count = 0 _
  And Selection.Range.Start = Selection.Range.End Then
    blnFuckingTOC = True
    Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  End If
Call DefineStylesP
Dim blnHideForList
  If Selection.Style = g_strCharacterStyleHideForList Then
     blnHideForList = True
  Else
     blnHideForList = False
  End If
Dim strLNN As String
  strLNN = ""
  If Selection.Fields.Count > 0 Then
    sFieldCode = Selection.Fields(1).Code.Text
    If sFieldCode Like "*LISTNUM*" & g_strListNumNamePrefix & "*[0-9]*" Then
      blnListnum = True
    Else
      blnListnum = False
    End If
  Else
    blnListnum = False
  End If
  If blnListnum And blnHideForList = False Then
    Dim m_LNN
    ReDim m_LNN(13)
    Call DefineMatrixListnumNames(m_LNN)
    For k = 1 To 13
      If m_LNN(k) <> "" _
      And m_LNN(k) <> g_strListNumNameL1Bullet Then
        If sFieldCode Like "*" & m_LNN(k) & "*[0-9]*" Then
          strLNN = g_strListNumNamePrefix & m_LNN(k)
          Exit For
        End If
      End If
    Next k
  End If
  sStyleName = Selection.Paragraphs(1).Style
  oRng.Select
Dim varA
  If strLNN = "" Then
    ReDim varA(6, 6)
    Call DefineMatrixH(varA)
    For i = 1 To 5
      For j = 1 To 6
        If varA(i, j) = sStyleName Then
          Call ShiftHeadingBasedOnStyles(varA, strShiftDirection, strShiftType)
          Exit Sub
        End If
      Next j
    Next i
    ReDim varA(6, 6)
    Call DefineMatrixAH(varA)
    For i = 1 To 5
      For j = 1 To 6
        If varA(i, j) = sStyleName Then
          Call ShiftHeadingBasedOnStyles(varA, strShiftDirection, strShiftType)
          Exit Sub
        End If
      Next j
    Next i
    ReDim varA(40)
    Call DefineMatrixL(varA)
    For i = 2 To 40
        If varA(i) = sStyleName Then
          Call ShiftListBasedOnStyles(varA, strShiftDirection, strShiftType)
          Exit Sub
        End If
    Next i
    Exit Sub
  End If
  Select Case strLNN
    Case g_strListNumNamePrefix & g_strListNumNameH, g_strListNumNamePrefix & g_strListNumNameHAlt
      ReDim varA(6, 6)
      Call DefineMatrixH(varA)
    Case g_strListNumNamePrefix & g_strListNumNameAH, g_strListNumNamePrefix & g_strListNumNameAHAlt
      ReDim varA(6, 6)
      Call DefineMatrixAH(varA)
    Case Else
      ReDim varA(40) As String
      Call DefineMatrixL(varA)
  End Select
Dim blnFirstParagraph As Boolean
Dim intL As Integer
Dim intX As Integer
  blnFirstParagraph = True
  intL = 0
  intX = 0
  Call DefineOptionVariables
Dim varAlt
  Call MemoryAlt(True, varAlt)
Dim bBSR As Byte
  If varAlt = "NoAlt" Then
    Call DefineWordVariable(True, wv_SmartShiftRule, g_bDefaultSmartShiftRule, bBSR)
  ElseIf varAlt = "Alt" Then
    Call DefineWordVariable(True, wv_SmartShiftRuleA, g_bDefaultSmartShiftRuleA, bBSR)
  End If
Dim lngCurrent As Long
Dim lngTmp As Long
  If blnWithInTable Then
    If strLNN = g_strListNumNamePrefix & g_strListNumNameH _
    Or strLNN = g_strListNumNamePrefix & g_strListNumNameAH _
    Or strLNN = g_strListNumNamePrefix & g_strListNumNameHAlt _
    Or strLNN = g_strListNumNamePrefix & g_strListNumNameAHAlt Then '(!)
      Call ShiftListnumInCellsH(strLNN, varA, strShiftType, strShiftDirection, blnFirstParagraph, oRng)
    Else
      Call ShiftListnumInCellsL(strLNN, bBSR, intL, intX, varA, strShiftType, strShiftDirection, _
        blnFirstParagraph, oRng)
    End If
  Else
    ActiveDocument.Range(Start:=lngStart, End:=lngStart).Select
    lngCurrent = lngStart
    Do
      lngTmp = Selection.Range.Start
      If Selection.Information(wdWithInTable) = True Then
        Selection.Tables(1).Select
        Selection.MoveRight Unit:=wdCharacter, Count:=1
      End If
      If strLNN = g_strListNumNamePrefix & g_strListNumNameH _
      Or strLNN = g_strListNumNamePrefix & g_strListNumNameAH _
      Or strLNN = g_strListNumNamePrefix & g_strListNumNameHAlt _
      Or strLNN = g_strListNumNamePrefix & g_strListNumNameAHAlt Then '(!)
        Call ShiftHeading(strLNN, varA, strShiftType, strShiftDirection, blnFirstParagraph)
      Else
        Call ShiftList(strLNN, bBSR, intL, intX, varA, strShiftType, strShiftDirection, blnFirstParagraph)
      End If
      If lngEnd - lngStart <= 1 Then
        Exit Do
      End If
      Selection.MoveDown Unit:=wdParagraph, Count:=1
      lngCurrent = Selection.Range.Start
      If lngCurrent >= oRng.End Or lngTmp = lngCurrent Or Selection.Range.Start = oRng.End - 1 Then
        Exit Do
      End If
    Loop
  End If
  oRng.Select
  If blnEmptyParagraph = True Then
    Selection.EndKey Unit:=wdLine
  End If
  If blnFieldCodesWereShowed = True Then ActiveWindow.View.ShowFieldCodes = True
  If blnP2 = False Then ActiveWindow.View.ShowAll = False
End Sub
Sub ShiftListnumInCellsL( _
      ByVal strLNN As String, _
      ByVal bBSR As Byte, _
      ByRef intL As Integer, _
      ByRef intX As Integer, _
      ByVal varA, _
      strShiftType As String, _
      strShiftDirection As String, _
      ByRef blnFirstParagraph As Boolean, _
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
        Call ShiftList(strLNN, bBSR, intL, intX, varA, strShiftType, strShiftDirection, blnFirstParagraph)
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
Sub ShiftListnumInCellsH( _
      strLNN As String, _
      ByVal varA, _
      strShiftType As String, _
      strShiftDirection As String, _
      ByRef blnFirstParagraph As Boolean, _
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
        Call ShiftHeading(strLNN, varA, strShiftType, strShiftDirection, blnFirstParagraph)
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
Private Sub ShiftList( _
              ByVal strLNN As String, _
              ByVal bBSR As Byte, _
              ByRef intL As Integer, _
              ByRef intX As Integer, _
              ByVal A, _
              strShiftType As String, _
              strShiftDirection As String, _
              ByRef blnFirstParagraph As Boolean)
Dim strShiftOfLevel As String
Dim strShiftOfStyle As String
Dim strShiftOfStartValue As String
Dim strShiftOfRepair As String
  strShiftOfLevel = "ShiftOfLevel"
  strShiftOfStyle = "ShiftOfStyle"
  strShiftOfStartValue = "ShiftOfStartValue"
  strShiftOfRepair = "ShiftOfRepair"
Dim strShiftToLeft As String
Dim strShiftToRight As String
  strShiftToLeft = "ShiftToLeft"
  strShiftToRight = "ShiftToRight"
  Selection.StartOf Unit:=wdParagraph
  If Selection.Text = VBA.Chr(12) Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1
  End If
Dim rngParStart As Range
  Set rngParStart = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  If strShiftType = strShiftOfStartValue And blnFirstParagraph = False Then
    Selection.Fields.Update
    Exit Sub
  End If
  If strShiftType = strShiftOfRepair And strLNN = "" Then
    Selection.Fields.Update
    Exit Sub
  End If
Dim strStyleName As String
Dim strListnumName As String
Dim intLevel As Integer
Dim intIS As Integer
Dim strLevel As String
Dim strIS As String
Dim sTemp As String
Dim myRange As Range
Dim i As Integer
Dim j As Integer
Dim blnFieldExistance As Boolean
Dim blnStyleFound As Boolean
Dim jj As Integer
  Selection.Fields.Update
  If ActiveWindow.View.ShowFieldCodes = False Then
    Selection.Fields.ToggleShowCodes
  End If
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "LISTNUM*" & g_strListNumNamePrefix & "*[0-9]"
    .Replacement.Text = ""
    .Forward = False
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = True
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  If Selection.Find.Execute Then
    Set myRange = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    For i = 1 To 40
      If i = 1 Or i = 5 Or i = 9 Or i = 13 Or i = 17 Or i = 21 Or i = 25 Or i = 29 Or i = 33 Or i = 37 Then
          If A(i) <> "" Then
            Selection.Find.Text = A(i) & "*[0-9]"
            If Selection.Find.Execute Then
              strListnumName = g_strListNumNamePrefix & A(i)
              blnFieldExistance = True
              GoTo Line1
            End If
          End If
      End If
    Next i
  End If
  blnFieldExistance = False
  Selection.Fields.Update
  rngParStart.Select
Line1:
  If blnFieldExistance = True Then
    myRange.Select
    Selection.Find.Text = "\\s*[0-9]"
    If Selection.Find.Execute = True Then
      sTemp = Selection.Text
      On Error Resume Next
      intIS = Val(VBA.Right(sTemp, Len(sTemp) - 2))
      If intIS > 9998 _
      And strShiftDirection = strShiftToRight Then
        intIS = 9998
      End If
      If Err.Number <> 0 _
      And strShiftDirection = strShiftToRight Then
        On Error GoTo 0
        intIS = 9998
      End If
      myRange.Select
    Else
      intIS = -1
    End If
    Selection.Find.Text = "\\l [0-9]"
    If Selection.Find.Execute = True Then
      sTemp = Selection.Text
      intLevel = Val(VBA.Right(sTemp, Len(sTemp) - 2))
      myRange.Select
    Else
      intLevel = -1
    End If
Dim blnKeepWithNext As Boolean
    Select Case strShiftType
      Case strShiftOfLevel
        If strShiftDirection = strShiftToLeft And intLevel > 7 Then
          intLevel = intLevel - 1
        ElseIf strShiftDirection = strShiftToRight And intLevel < 9 Then
          intLevel = intLevel + 1
        End If
      Case strShiftOfStyle
        If strShiftDirection = strShiftToLeft Then blnKeepWithNext = False
        If strShiftDirection = strShiftToRight Then blnKeepWithNext = True
    End Select
    If intLevel <> 7 And intLevel <> 8 And intLevel <> 9 Then
      intLevel = 7
    End If
    strStyleName = A(i + intLevel + 1 - 7)
    If strShiftType = strShiftOfRepair And intL = 0 Then
      intL = intLevel
    End If
    If strShiftType = strShiftOfRepair And strLNN = strListnumName And intL = intLevel Then
      Dim intSNAH As Integer
      intSNAH = 1
      intX = intX + 1
      If strShiftDirection = strShiftToLeft Then
        Call RepairHeadingNumbering(intX, intIS, 3, intSNAH)
      ElseIf strShiftDirection = strShiftToRight Then
        Call RepairHeadingNumbering(intX, intIS, bBSR, intSNAH)
      End If
    End If
    If strShiftType = strShiftOfStartValue Then
      If blnFirstParagraph = False Then
        strIS = ""
      Else
        If strShiftDirection = strShiftToLeft Then
          intIS = intIS - 1
        ElseIf strShiftDirection = strShiftToRight Then
          intIS = intIS + 1
        End If
      End If
    End If
  End If
  If blnFieldExistance = False And _
  (strShiftType = strShiftOfStartValue Or strShiftType = strShiftOfRepair Or strShiftType = strShiftOfLevel) Then
    Selection.Fields.Update
    blnFirstParagraph = False
    Exit Sub
  End If
  If blnFieldExistance = False And strShiftType = strShiftOfStyle Then
    Selection.Fields.Update
    blnFirstParagraph = False
  End If
  jj = j
  sTemp = Selection.Paragraphs(1).Style
  For i = 1 To 40
    If i <> 1 And i <> 5 And i <> 9 And i <> 13 And i <> 17 And i <> 21 And i <> 25 And i <> 29 And i <> 33 And i <> 37 Then
        If sTemp = A(i) Then
          blnStyleFound = True
          GoTo Line2
        End If
    End If
  Next i
  blnStyleFound = False
Line2:
  If blnFieldExistance = False And blnStyleFound = False Then
    Exit Sub
  End If
  If blnFieldExistance = True And blnStyleFound = False Then
    strStyleName = ""
  End If
  If blnFieldExistance = True And blnStyleFound = True Then
    Select Case strShiftType
      Case strShiftOfLevel
        If i <> 2 And i <> 6 And i <> 10 And i <> 14 And i <> 18 And i <> 22 And i <> 26 And i <> 30 And i <> 34 And i <> 38 _
          And strShiftDirection = strShiftToLeft Then i = i - 1
        If i <> 4 And i <> 8 And i <> 12 And i <> 16 And i <> 20 And i <> 24 And i <> 28 And i <> 32 And i <> 36 And i <> 40 _
          And strShiftDirection = strShiftToRight Then i = i + 1
    End Select
    strStyleName = A(i)
    Select Case i
      Case 2, 6, 10, 14, 18, 22, 26, 30, 34, 38
        strListnumName = A(i - 1)
        intLevel = 7
      Case 3, 7, 11, 15, 19, 23, 27, 31, 35, 39
        strListnumName = A(i - 2)
        intLevel = 8
      Case 4, 8, 12, 16, 20, 24, 28, 32, 36, 40
        strListnumName = A(i - 3)
        intLevel = 9
    End Select
    strListnumName = g_strListNumNamePrefix & strListnumName
  End If
  If strShiftType = strShiftOfLevel Then
    intIS = -1
  End If
  If intIS < 0 Then
    strIS = ""
  Else
    strIS = " \s " & intIS
  End If
  strLevel = " \l " & intLevel
  If blnFieldExistance = True Then
    Selection.Text = "LISTNUM  " & strListnumName & strLevel & strIS
    Selection.Fields.Update
    If ActiveWindow.View.ShowFieldCodes = True Then
      Selection.MoveRight Unit:=wdCharacter, Count:=3
    Else
      Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      Selection.MoveRight Unit:=wdCharacter, Count:=1
    End If
  Else
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
      Text:="LISTNUM  " & strListnumName & strLevel & strIS, PreserveFormatting:=False
  End If
  If blnStyleFound = True Then
  Dim strSymbol As String
  Dim bSAL1 As Byte
    Call DefineWordVariable(True, wv_SymbolAfterL1, g_bDefaultSymbolAfterL1, bSAL1)
  Dim bSym As Byte
    bSym = bSAL1
    Select Case bSym
      Case 0
        strSymbol = ""
      Case 1
        strSymbol = " "
      Case 2
        strSymbol = vbTab
      Case 3
        strSymbol = VBA.Chr(11)
    End Select
    If Selection.Text = vbTab _
    Or Selection.Text = VBA.Chr(11) _
    Or Selection.Text = " " _
    Or Selection.Text = " " Then
      Selection.Delete Unit:=wdCharacter, Count:=1
    End If
    If strSymbol = vbTab Or strSymbol = VBA.Chr(11) Or strSymbol = " " Then
      Selection.TypeText Text:=strSymbol
    End If
  End If
  blnFirstParagraph = False
  If strStyleName <> "" Then
    If strShiftType = strShiftOfStyle Then
      Call ApplyBwtStyle(strStyleName, blnKeepWithNext)
    Else
      blnKeepWithNext = Selection.ParagraphFormat.KeepWithNext
      Selection.Style = ActiveDocument.Styles(strStyleName)
      Selection.ParagraphFormat.KeepWithNext = blnKeepWithNext
    End If
  End If
End Sub
Private Sub ShiftHeading( _
              strLNN As String, _
              ByVal A, _
              strShiftType As String, _
              strShiftDirection As String, _
              ByRef blnFirstParagraph As Boolean)
Dim strShiftOfLevel As String
Dim strShiftOfStyle As String
Dim strShiftOfStartValue As String
Dim strShiftOfRepair As String
  strShiftOfLevel = "ShiftOfLevel"
  strShiftOfStyle = "ShiftOfStyle"
  strShiftOfStartValue = "ShiftOfStartValue"
  strShiftOfRepair = "ShiftOfRepair"
Dim strShiftToLeft As String
Dim strShiftToRight As String
  strShiftToLeft = "ShiftToLeft"
  strShiftToRight = "ShiftToRight"
  Selection.StartOf Unit:=wdParagraph
  If Selection.Text = VBA.Chr(12) Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1
  End If
  If (strShiftType = strShiftOfStartValue Or strShiftType = strShiftOfRepair) And blnFirstParagraph = False Then
    Selection.Fields.Update
    Exit Sub
  End If
  Dim sTemp As String
  sTemp = Selection.Paragraphs(1).Style
Dim i As Integer
Dim j As Integer
Dim blnStyleFound As Boolean
  blnStyleFound = False
  For i = 1 To 6
    For j = 1 To 6
      If sTemp = A(i, j) Then
        blnStyleFound = True
        GoTo Line1
      End If
    Next j
  Next i
Line1:
  If blnStyleFound = False And strShiftType = strShiftOfStyle Then
    Selection.Fields.Update
    Exit Sub
  End If
Dim intLevel As Integer
Dim intIS As Integer
  Selection.Fields.Update
  Selection.Fields.ToggleShowCodes
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
Dim blnHideForList
  On Error Resume Next
  If Selection.Style = g_strCharacterStyleHideForList Then
     blnHideForList = True
  Else
     blnHideForList = False
  End If
  If Err.Number <> 0 Then
    Exit Sub
  End If
  On Error GoTo 0
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "LISTNUM*" & strLNN & "*[0-9]"
    .Replacement.Text = ""
    .Forward = False
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = True
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
Dim myRange As Range
Dim blnFieldExistance As Boolean
  If Selection.Find.Execute = True And blnHideForList = False Then
    blnFieldExistance = True
    Set myRange = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    Selection.Find.Text = "\\s*[0-9]"
    If Selection.Find.Execute = True Then
      sTemp = Selection.Text
      intIS = Val(VBA.Right(sTemp, Len(sTemp) - 2))
      myRange.Select
    Else
      intIS = -1
    End If
    If blnStyleFound = True Then
      intLevel = i
    ElseIf blnStyleFound = False Then
      Selection.Find.Text = "\\l [0-9]"
      If Selection.Find.Execute = True Then
        sTemp = Selection.Text
        intLevel = Val(VBA.Right(sTemp, Len(sTemp) - 2))
        myRange.Select
      Else
        intLevel = -1
      End If
    End If
  Else
    blnFieldExistance = False
    Selection.Collapse
    Selection.Fields.Update
    Exit Sub
  End If
  i = intLevel
  Select Case strShiftType
    Case strShiftOfLevel
      If i = -1 Then
        i = 1
      ElseIf strShiftDirection = strShiftToLeft Then
        If i > 1 And i < 6 Then
          i = i - 1
        End If
      Else
        If i < 5 Then
          i = i + 1
        End If
      End If
    Case strShiftOfStyle
      If strShiftDirection = strShiftToLeft Then
        Select Case j
          Case 1, 2, 3
            If j > 1 Then j = j - 1
          Case 4, 5, 6
            If j > 4 Then j = j - 1
        End Select
      Else
        Select Case j
          Case 1, 2, 3
            If j < 3 Then j = j + 1
          Case 4, 5, 6
            If j < 6 Then j = j + 1
        End Select
      End If
    Case strShiftOfStartValue
    Case strShiftOfRepair
    Case Else
      MsgBox "неправильно задан тип сдвига"
      Exit Sub
  End Select
Dim strStyleName As String
  If blnStyleFound = True Then
    strStyleName = A(i, j)
  Else
    strStyleName = ""
  End If
intLevel = i
Dim strIS As String
  If strShiftType = strShiftOfStartValue Then
    If blnFirstParagraph = False Then
      strIS = ""
    Else
      If strShiftDirection = strShiftToLeft Then
        intIS = intIS - 1
      ElseIf strShiftDirection = strShiftToRight Then
        intIS = intIS + 1
      End If
      If intIS < 0 Then
        strIS = ""
      Else
        strIS = " \s " & intIS
      End If
    End If
  ElseIf strShiftType = strShiftOfRepair Then
    If blnFirstParagraph = False Then
      strIS = ""
    Else
    Dim varAlt
      Call MemoryAlt(True, varAlt)
    Dim bBSR As Byte
      If varAlt = "NoAlt" Then
        Call DefineWordVariable(True, wv_SmartShiftRule, g_bDefaultSmartShiftRule, bBSR)
      ElseIf varAlt = "Alt" Then
        Call DefineWordVariable(True, wv_SmartShiftRuleA, g_bDefaultSmartShiftRuleA, bBSR)
      End If
      Call BigShiftListNumIS(intIS, bBSR, strShiftDirection)
      If intIS < 0 Then
        strIS = ""
      Else
        strIS = " \s " & intIS
      End If
    End If
  Else
    strIS = ""
  End If
Dim strLevel As String
  strLevel = " \l " & intLevel
  If blnFieldExistance = True Then
    Selection.Text = "LISTNUM  " & strLNN & strLevel & strIS
    Selection.Fields.Update
    Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  End If
  If blnFieldExistance = False Or blnStyleFound = False Then
    GoTo Line2
  End If
  Selection.MoveRight Unit:=wdCharacter, Count:=1
Dim strSymbol As String
Dim bSAH1 As Byte
Dim bSAAH1 As Byte
Dim bSAH2 As Byte
Dim bSAHI2 As Byte
Dim bSAHIS2 As Byte
Dim bSABibl As Byte
  Call DefineWordVariable(True, wv_SymbolAfterH1, g_bDefaultSymbolAfterH1, bSAH1)
  Call DefineWordVariable(True, wv_SymbolAfterAH1, g_bDefaultSymbolAfterAH1, bSAAH1)
  Call DefineWordVariable(True, wv_SymbolAfterH2, g_bDefaultSymbolAfterH2, bSAH2)
  Call DefineWordVariable(True, wv_SymbolAfterHI2, g_bDefaultSymbolAfterHI2, bSAHI2)
  Call DefineWordVariable(True, wv_SymbolAfterHIS2, g_bDefaultSymbolAfterHIS2, bSAHIS2)
  Call DefineWordVariable(True, wv_SymbolAfterBibl, g_bDefaultSymbolAfterBibl, bSABibl)
Dim bSym As Byte
  Select Case strLNN
    Case g_strListNumNamePrefix & g_strListNumNameH, g_strListNumNamePrefix & g_strListNumNameHAlt
      If i = 1 Then
        bSym = bSAH1
      ElseIf i = 6 Then
        bSym = bSABibl
      ElseIf i <> 1 And j = 1 Then
        bSym = bSAH2
      ElseIf i <> 1 And j = 2 Then
        bSym = bSAHI2
      ElseIf i <> 1 And j = 3 Then
        bSym = bSAHIS2
      ElseIf i <> 1 And j = 4 Then
        bSym = bSAH2
      End If
    Case g_strListNumNamePrefix & g_strListNumNameAH, g_strListNumNamePrefix & g_strListNumNameAHAlt
      If i = 1 Then
        bSym = bSAAH1
      ElseIf i = 6 Then
        bSym = bSABibl
      ElseIf i <> 1 And j = 1 Then
        bSym = bSAH2
      ElseIf i <> 1 And j = 2 Then
        bSym = bSAHI2
      ElseIf i <> 1 And j = 3 Then
        bSym = bSAHIS2
      ElseIf i <> 1 And j = 4 Then
        bSym = bSAH2
      End If
    Case Else
      MsgBox "неверно задано strLNN"
      Exit Sub
  End Select
  Select Case bSym
    Case 0
      strSymbol = ""
    Case 1
      strSymbol = " "
    Case 2
      strSymbol = vbTab
    Case 3
      strSymbol = VBA.Chr(11)
  End Select
  If blnStyleFound = False Then
    strSymbol = ""
  End If
  If Selection.Information(wdWithInTable) = False Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Dim k As Integer
    For k = 1 To 10
      If Selection.Fields.Count = 1 Then
        If Selection.Fields(1).Type = wdFieldListNum _
        Or Selection.Fields(1).Type = wdFieldSequence Then
          Selection.MoveRight Unit:=wdCharacter, Count:=1
          Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Else
          Selection.MoveLeft Unit:=wdCharacter, Count:=1
          Exit For
        End If
      Else
        Selection.MoveLeft Unit:=wdCharacter, Count:=1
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
    Selection.TypeText Text:=strSymbol
    Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Dim oStyle As Style
    Set oStyle = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
    Selection.Style = ActiveDocument.Styles(oStyle.NameLocal)
    Selection.MoveRight Unit:=wdCharacter, Count:=1
  End If
Line2:
  blnFirstParagraph = False
  If strStyleName <> "" Then
    Selection.Style = ActiveDocument.Styles(strStyleName)
  End If
End Sub
Private Sub BigShiftListNumIS(ByRef x As Integer, bRule As Byte, strShiftDirection As String)
Dim A
Dim n As Integer
Dim i As Integer
  Select Case bRule
    Case 1
      ReDim A(5) As Integer
      A(1) = -1
      A(2) = 9
      A(3) = 15
      A(4) = 24
      A(5) = 27
    Case 2
      ReDim A(3) As Integer
      A(1) = -1
      A(2) = 10
      A(3) = 16
    Case 3
      ReDim A(2) As Integer
      A(1) = -1
      A(2) = 1
    Case Else
      MsgBox "неверно значение правила выбора начальных значений"
  End Select
  n = UBound(A)
  If strShiftDirection = "ShiftToLeft" Then
    For i = 1 To n - 1
      If x <= A(i + 1) Then
        x = A(i)
        GoTo Line1
      End If
    Next i
    x = A(n)
  ElseIf strShiftDirection = "ShiftToRight" Then
    For i = n - 1 To 1 Step -1
      If x >= A(i) Then
        x = A(i + 1)
        GoTo Line1
      End If
    Next i
    x = A(1)
  End If
Line1:
End Sub
