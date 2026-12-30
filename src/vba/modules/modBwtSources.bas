Attribute VB_Name = "modBwtSources"
' Назначение — Разбор ссылок на источники и упорядочение номеров литературы.
' Вход — Строка или выделение со ссылками, в том числе поля REF и номера в квадратных скобках.
' Обработка — Разбирает номера, формирует массив источников, сортирует выбранные ссылки и по
'   команде добавляет или удаляет внешние скобки.
' Выход — Массив номеров для дальнейшей обработки либо исправленная запись ссылок в документе.
Option Explicit
Option Private Module
Sub AddSquareBracketsByAnalizeResult(Optional blnDelete As Boolean)
  If Selection.Range.End - Selection.Range.Start < 2 Then
    Selection.WholeStory
  End If
  Dim rngS As Range
  Set rngS = Selection.Range
  Dim rngF As Range
  Dim sFieldCode As String
  Dim iFieldLength As Integer
  Dim F As Field
  For Each F In rngS.Fields
    If F.Type = wdFieldRef Then
      If F.result Like "[[]*]" Then
        Set rngF = ActiveDocument.Range(F.result.Start, F.result.End)
        sFieldCode = F.Code
        iFieldLength = Len(sFieldCode)
        If blnDelete = False Then
          Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3, F.result.End + 1)
          rngF.InsertBefore "["
          rngF.InsertAfter "]"
        ElseIf blnDelete = True Then
          Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3 - 1, F.result.End + 1)
          If VBA.Left(rngF.Text, 1) = "[" Then
            rngF.Collapse
            rngF.Delete
          End If
          Set rngF = ActiveDocument.Range(F.result.End + 1, F.result.End + 2)
          If VBA.Right(rngF.Text, 1) = "]" Then
            rngF.Text = ""
          End If
        End If
      End If
    End If
  Next
End Sub
Sub AnalyseSourceRefsInString_test()
  Dim s As String
  s = "[2хрунь5]. [5]] Ссылка на [1]-[3] книгу [4,5]. Вот так [1-3]. Вывывывы [(че за хрень)], [12], [1]-[2]. Так привет."
  s = "[1.1]"
  Dim sOut As String
  Call AnalyseSourceRefsInString(s, sOut)
  Debug.Print sOut
End Sub
Public Sub AnalyseSourceRefsInString(s As String, ByRef sOut As String, Optional blnE As Boolean, Optional blnErrorOut As Boolean)
  blnErrorOut = False
  Dim sInitial As String
  sInitial = s
  Dim sOutTmp As String
  sOut = ""
  s = Replace(s, VBA.ChrW(160), " ")
  s = Replace(s, ", ", ",")
  s = Replace(s, ", ", ",")
  s = Replace(s, " ,", ",")
  s = Replace(s, " ,", ",")
  s = Replace(s, VBA.Chr(30), "-")
  s = Replace(s, VBA.ChrW(8210), "-")
  s = Replace(s, VBA.ChrW(8211), "-")
  s = Replace(s, VBA.ChrW(8722), "-")
  s = Replace(s, "- ", "-")
  s = Replace(s, "- ", "-")
  s = Replace(s, " -", "-")
  s = Replace(s, " -", "-")
  s = Replace(s, "= ", "=")
  s = Replace(s, "= ", "=")
  s = Replace(s, " =", "=")
  s = Replace(s, " =", "=")
  Dim sBL As String
  Dim sBR As String
  If blnE = True Then
    sBL = "("
    sBR = ")"
  Else
    sBL = "["
    sBR = "]"
  End If
  Dim iStartCurrent As Integer
  Dim iStart As Integer
  Dim iEnd As Integer
  Dim k As Integer
  Dim sChar As String
  Dim i1 As Integer
  Dim i2 As Integer
  If blnE = False Then
    Dim A()
    ReDim A(9)
    A(1) = "рис"
    A(2) = "табл"
    A(3) = "с."
    A(4) = "стр"
    A(5) = "разд"
    A(6) = "пп."
    A(7) = "п.п."
    A(8) = "п."
    A(9) = "пункт"
    For k = 1 To UBound(A)
      sChar = A(k)
      iStart = InStrRev(s, sChar)
      If iStart > 0 Then
        s = VBA.Left(s, iStart - 2) & "]"
      End If
    Next
  End If
  Dim blnError As Boolean
  Dim blnSuccess As Boolean
  iStartCurrent = 1
  Dim iRobust As Integer
  blnSuccess = False
  Do
    iStart = InStr(iStartCurrent, s, sBL)
    iEnd = InStr(iStartCurrent, s, sBR)
    If iStart = 0 Or iEnd = 0 Then
      Exit Do
    End If
    i1 = InStr(iStart + 1, s, sBL)
    If i1 > 0 _
    And i1 < iEnd Then
      sOut = ""
      blnErrorOut = True
      MsgBox "Исправьте расстановку скобок в тексте:" _
        & vbCrLf & sInitial
      Exit Sub
    End If
    If iStart > 1 Then
      sChar = VBA.Mid(s, iStart - 1, 1)
      Select Case sChar
        Case "="
          blnError = True
        Case Else
          blnError = False
      End Select
    End If
    If blnError = False _
    And iEnd > 1 Then
      sChar = VBA.Mid(s, iEnd + 1, 1)
      Select Case sChar
        Case "=", sBL
          blnError = True
        Case Else
          blnError = False
      End Select
    End If
    If blnE = False _
    And blnError = False Then
      For k = iStart + 1 To iEnd - 1
        sChar = VBA.Mid(s, k, 1)
        Select Case sChar
          Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, ".", ",", "-", VBA.Chr(30), VBA.ChrW(8210), VBA.ChrW(8211), VBA.ChrW(8722)
            If blnE = False And sChar = "." Then
              blnError = True
              Exit For
            Else
              blnError = False
            End If
          Case " "
            If k = iStart + 1 _
            Or k = iEnd - 1 Then
              blnError = True
              Exit For
            Else
              blnError = False
            End If
          Case Else
            blnError = True
            Exit For
        End Select
      Next k
    End If
    If blnE = True _
    And blnError = False Then
      For k = iStart + 1 To iEnd - 1
        sChar = VBA.Mid(s, k, 1)
        If sChar Like "[A-ZА-Я0-9.,\-]" Then
          blnError = False
        ElseIf sChar = VBA.Chr(30) _
        Or sChar = VBA.ChrW(8210) _
        Or sChar = VBA.ChrW(8211) _
        Or sChar = VBA.ChrW(8722) Then
          blnError = False
        ElseIf sChar = " " Then
          If k = iStart + 1 _
          Or k = iEnd - 1 Then
            blnError = True
            Exit For
          Else
            blnError = False
          End If
        Else
          blnError = True
          Exit For
        End If
      Next k
    End If
    If blnError = False Then
      If blnSuccess Then
        sChar = VBA.Mid(s, iStartCurrent, 1)
        If iStart - iStartCurrent = 1 Then
          Select Case sChar
            Case "-"
              sOut = sOut & "-"
            Case ","
              sOut = sOut & ","
            Case Else
              sOut = sOut & ","
          End Select
        End If
      End If
      iRobust = 0
      sOutTmp = ""
      For k = iStart + 1 To iEnd - 1
        sChar = VBA.Mid(s, k, 1)
        If sChar Like "#" Then
          sOutTmp = sOutTmp & sChar
          iRobust = iRobust + 1
        ElseIf sChar Like "[A-ZА-Я.]" Then
          sOutTmp = sOutTmp & sChar
        ElseIf sChar = "," Then
          sOutTmp = sOutTmp & sChar
          iRobust = 0
        ElseIf sChar = "-" Then
          sOutTmp = sOutTmp & "-"
          iRobust = 0
        ElseIf sChar = " " Then
          sOutTmp = ""
          Exit For
        End If
        If iRobust = 4 _
        And blnE = False Then 'только для ссылок на литературу
          sOutTmp = ""
          Exit For
        End If
      Next k
      If sOutTmp <> "" Then
        If sOut = "" Then
          sOut = sOut & sOutTmp
        Else
          If VBA.Right(sOut, 1) = "," _
          Or VBA.Right(sOut, 1) = "-" Then
            sOut = sOut & sOutTmp
          Else
            sOut = sOut & "," & sOutTmp
          End If
        End If
      End If
      If sOut <> "" Then
        blnSuccess = True
      End If
    End If
    iStartCurrent = iEnd + 1
  Loop
  Debug.Print sOut
End Sub
Public Sub AnalyseSourceRefsInSelectionForAnyText()
  Dim rngS As Range
  Set rngS = Selection.Range
  If rngS.Start - rngS.End = 0 Then
    MsgBox "Выделите ненулевой диапазон!" _
      & vbCrLf & "Завершение процедуры."
    Exit Sub
  End If
  Dim lngEnd As Long
  lngEnd = rngS.End
  Dim lngParNumberOld As Long
  Dim lngParNumberNew As Long
  Dim s As String
  Dim sParagraphOut As String
  Dim sOut As String
  With rngS.Find
    .ClearFormatting
    .Text = "["
    .Wrap = wdFindStop
  End With
  Do
    If rngS.Find.Execute Then
      If rngS.End > lngEnd Then
        Exit Do
      Else
        lngParNumberNew = ActiveDocument.Range(End:=rngS.End).Paragraphs.Count
        If lngParNumberNew > lngParNumberOld Then
          s = ActiveDocument.Paragraphs(lngParNumberNew).Range.Text
          Call AnalyseSourceRefsInString(s, sParagraphOut)
          If sParagraphOut <> "" Then
            If sOut = "" Then
              sOut = sParagraphOut
            Else
              sOut = sOut & "," & sParagraphOut
            End If
          End If
          lngParNumberOld = lngParNumberNew
        End If
      End If
    Else
      Exit Do
    End If
  Loop
  Dim k As Integer
  Dim sChar As String
  Dim sNumber As String
  Dim iNumber As Integer
  Dim iMax As Integer
  iMax = 0
  For k = 1 To Len(sOut)
    sChar = VBA.Mid(sOut, k, 1)
    Select Case sChar
      Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9
        sNumber = sNumber & sChar
      Case Else
        iNumber = sNumber
        sNumber = ""
        If iNumber > iMax Then
          iMax = iNumber
        End If
    End Select
  Next
  Select Case sChar
    Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9
      iNumber = sNumber
      If iNumber > iMax Then
        iMax = iNumber
      End If
  End Select
  Dim A() As Integer
  ReDim A(iMax)
  Call GenerateSourceRefsArray(sOut, A)
  Beep
  MsgBox "Порядок ссылок на источники:" _
    & vbCrLf & sOut
  Dim blnAnalyseDone As Boolean
    blnAnalyseDone = True
  Call MemorySourceRefs(False, blnAnalyseDone, sOut, A)
End Sub
Public Sub AnalyseSourceRefsInSelectionForRefFields(Optional blnE As Boolean)
  Dim rngL As Range
  Dim rngR As Range
  Dim rngMid As Range
  Dim rngPrev As Range
  If Selection.Range.End - Selection.Range.Start < 2 Then
    Selection.WholeStory
  End If
  Set rngL = Selection.Range
  Dim lngInitialEnd As Long
  lngInitialEnd = rngL.End
  Dim lngParNumberL As Long
  Dim lngParNumberR As Long
  Dim lngParNumberPrev As Long
  Dim s As String
  Dim sParagraphOut As String
  Dim sOut As String
  Dim sBL As String
  Dim sBR As String
  If blnE = True Then
    sBL = "("
    sBR = ")"
  Else
    sBL = "["
    sBR = "]"
  End If
  With rngL.Find
    .ClearFormatting
    .Text = sBL
    .Wrap = wdFindStop
  End With
  Dim F As Field
  Dim blnOnlyRef As Boolean
  Dim blnFound As Boolean
  Dim blnRSS As Boolean
  Dim iFieldsCount As Integer
  Dim iFieldsCountExt As Integer
  Dim sFieldCode As String
  Dim iFieldLength As Integer
  Dim lngStart As Long
  Dim lngEnd As Long
  Do
    If rngL.Find.Execute Then
      If rngL.End > lngInitialEnd Then
        Exit Do
      Else
        lngParNumberL = ActiveDocument.Range(End:=rngL.End).Paragraphs.Count
        Set rngR = ActiveDocument.Range(Start:=rngL.Start, End:=rngL.Start)
        With rngR.Find
          .ClearFormatting
          .Text = sBR
          .Wrap = wdFindStop
        End With
        If rngR.Find.Execute Then
          If rngR.End > lngInitialEnd Then
            Exit Do
          Else
            lngParNumberR = ActiveDocument.Range(End:=rngR.End).Paragraphs.Count
            If lngParNumberR = lngParNumberL Then
              iFieldsCount = ActiveDocument.Range(Start:=rngL.Start, End:=rngR.End).Fields.Count
              iFieldsCountExt = ActiveDocument.Range(Start:=rngL.Start, End:=rngR.End + 1).Fields.Count
              If iFieldsCount = 0 And iFieldsCountExt = 1 Then
                blnRSS = True
                Set rngMid = ActiveDocument.Range(Start:=rngL.Start, End:=rngR.End + 1)
              ElseIf iFieldsCount > 0 Then
                Set rngMid = ActiveDocument.Range(Start:=rngL.Start, End:=rngR.End)
              End If
              If iFieldsCount > 0 Or iFieldsCountExt > 0 Then
                blnOnlyRef = True
                For Each F In rngMid.Fields
                  If F.Type <> wdFieldRef Then
                    blnOnlyRef = False
                    Exit For
                  End If
                Next
              End If
              If (iFieldsCount > 0 Or iFieldsCountExt > 0) _
              And blnOnlyRef Then
                s = ActiveDocument.Range(Start:=rngL.Start, End:=rngR.End).Text
                Call AnalyseSourceRefsInString(s, sParagraphOut, blnE)
                If sOut <> "" _
                And lngParNumberPrev = lngParNumberR Then
                  If blnRSS Then
                    sFieldCode = rngMid.Fields(1).Code
                    iFieldLength = Len(sFieldCode)
                    lngStart = rngL.Start - iFieldLength - 3
                    lngEnd = rngL.Start - iFieldLength
                    Set rngPrev = ActiveDocument.Range(Start:=lngStart - 3, End:=lngEnd)
                  ElseIf blnRSS = False Then
                    Set rngPrev = ActiveDocument.Range(Start:=rngL.Start - 3, End:=rngL.Start)
                  End If
                  s = rngPrev.Text
                  s = Replace(s, VBA.ChrW(160), "")
                  s = Replace(s, " ", "")
                  s = Replace(s, VBA.Chr(30), "-")
                  s = Replace(s, VBA.ChrW(8210), "-")
                  s = Replace(s, VBA.ChrW(8211), "-")
                  s = Replace(s, VBA.ChrW(8722), "-")
                  s = VBA.Right(s, 1)
                End If
                If sParagraphOut <> "" Then
                  If sOut = "" Then
                    sOut = sParagraphOut
                  ElseIf s = "-" Then
                    sOut = sOut & "-" & sParagraphOut
                  Else
                    sOut = sOut & "," & sParagraphOut
                  End If
                End If
                lngParNumberPrev = lngParNumberR
              End If
            End If
          End If
        End If
      End If
    Else
      Exit Do
    End If
  Loop
  Dim k As Integer
  Dim sChar As String
  Dim sNumber As String
  Dim iNumber As Integer
  Dim iMax As Integer
  iMax = 0
  For k = 1 To Len(sOut)
    sChar = VBA.Mid(sOut, k, 1)
    Select Case sChar
      Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9
        sNumber = sNumber & sChar
      Case Else
        iNumber = sNumber
        sNumber = ""
        If iNumber > iMax Then
          iMax = iNumber
        End If
    End Select
  Next
  Select Case sChar
    Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9
      iNumber = sNumber
      If iNumber > iMax Then
        iMax = iNumber
      End If
  End Select
  If blnE = True Then
    MsgBox "Анализ завершен. Порядок ссылок на формулы:" _
      & vbCrLf & sOut
  Else
    Dim A() As Integer
    ReDim A(iMax)
    Call GenerateSourceRefsArray(sOut, A)
    Beep
    MsgBox "Анализ завершен. Порядок ссылок на источники:" _
      & vbCrLf & sOut
    Dim blnAnalyseDone As Boolean
      blnAnalyseDone = True
    Call MemorySourceRefs(False, blnAnalyseDone, sOut, A)
  End If
End Sub
Sub TestReadMemory()
  Dim blnAnalyseDone As Boolean
  Dim sOut As String
  Dim A()
  Call MemorySourceRefs(True, blnAnalyseDone, sOut, A)
  Debug.Print sOut
End Sub
Sub MemorySourceRefs(blnRead As Boolean, varAnalysisDone, varOutString, varArray)
  Static V1, V2, V3
  If IsEmpty(V1) Then V1 = False
  If IsEmpty(V2) Then V2 = ""
  If IsEmpty(V3) Then V3 = 0
  If blnRead Then
    varAnalysisDone = V1
    varOutString = V2
      If varAnalysisDone = True Then
        ReDim varArray(UBound(V3))
        Dim k As Integer
        For k = 1 To UBound(V3)
          varArray(k) = V3(k)
        Next
      End If
  Else
    V1 = varAnalysisDone
    V2 = varOutString
    V3 = varArray
  End If
End Sub
Public Sub GenerateSourceRefsArray_test()
  Dim s As String
  s = "7,1-3,7,1-3,7,1-2"
  Dim A() As Integer
  Call GenerateSourceRefsArray(s, A)
  Dim i As Integer
  For i = 1 To UBound(A)
    Debug.Print A(i)
  Next
End Sub
Public Sub GenerateSourceRefsArray(ByVal s As String, A)
  Dim k As Integer
  Dim sChar As String
  Dim sPrev As String
  sPrev = ""
  Dim s1 As String
  Dim s2 As String
  Dim iCounter As Integer
  iCounter = 0
  Dim i As Integer
  s = s & ","
  For k = 1 To Len(s)
    sChar = VBA.Mid(s, k, 1)
    Select Case sChar
      Case ","
        If s1 <> "" And s2 = "" Then
          If A(s1) = 0 Then
            iCounter = iCounter + 1
            A(s1) = iCounter
          End If
        ElseIf s1 <> "" And s2 <> "" Then
          For i = s1 To s2
            If A(i) = 0 Then
              iCounter = iCounter + 1
              A(i) = iCounter
            End If
          Next
        End If
        sPrev = ","
        s1 = ""
        s2 = ""
      Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9
        If sPrev = "," Or sPrev = "" Then
          s1 = s1 & sChar
        ElseIf sPrev = "-" Then
          s2 = s2 & sChar
        End If
      Case "-"
        sPrev = "-"
    End Select
  Next
End Sub
Public Sub SortSelectedSources()
    Application.ScreenUpdating = False
  Dim blnAnalyseDone As Boolean
  Dim sOut As String
  Dim A()
  Call MemorySourceRefs(True, blnAnalyseDone, sOut, A)
  If blnAnalyseDone = False Then
    MsgBox "Сначала надо определить порядок ссылок на источники." _
      & vbCrLf _
      & vbCrLf & "Выделите фрагмент со ссылками и нажмите кнопку:" _
      & vbCrLf & """Определить порядок ссылок [  ]""."
    Exit Sub
  End If
  Dim iMax As Integer
  iMax = UBound(A)
  Dim rngR As Word.Range
  Set rngR = Selection.Range
  Dim iParCount As Integer
  iParCount = rngR.Paragraphs.Count
  If iParCount < iMax Then
    MsgBox "Выделите все источники!" _
      & vbCrLf & "Должно быть выделено не менее " & iMax & " абзацев."
    Exit Sub
  End If
  If iParCount > iMax Then
    ReDim Preserve A(iParCount)
  End If
  Dim i As Integer
  Dim j As Integer
  Dim iC As Integer
  Dim cmax As Integer
  cmax = 0
  For i = 1 To iParCount
    If A(i) > 0 Then
      cmax = cmax + 1
    End If
  Next i
  For i = 1 To iParCount
    If A(i) = 0 Then
      cmax = cmax + 1
      A(i) = cmax
      rngR.Paragraphs(i).Range.Select
      Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      Selection.Range.HighlightColorIndex = wdRed
    End If
  Next i
  For i = 1 To iParCount - 1
    For j = 1 To cmax
      If A(j) = cmax Then
        iC = j
        cmax = cmax - 1
        Exit For
      End If
    Next j
    For j = iC To iParCount - 1
      A(j) = A(j + 1)
    Next j
    rngR.Paragraphs(iC).Range.Select
    Selection.Cut
    rngR.Paragraphs(iParCount - i).Range.Select
    Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Selection.Collapse wdCollapseEnd
    Selection.InsertAfter (vbCrLf)
    Selection.Collapse wdCollapseEnd
    Selection.Paste
    Selection.Delete Unit:=wdCharacter, Count:=1
  Next i
  Beep
End Sub
