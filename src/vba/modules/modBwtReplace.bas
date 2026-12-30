Attribute VB_Name = "modBwtReplace"
' Назначение — Пакетная замена текста по внешней базе правил.
' Вход — Выделенный текст, номер базы, файл _config.txt и файлы замен.
' Обработка — Находит каталог базы, читает правила, параметры подстановочных знаков и цвета, затем
'   выполняет замены в выделении.
' Выход — Изменённый текст и заданная правилами подсветка. При отсутствии выделения команда
'   завершается сообщением.
Option Explicit
Option Private Module
Sub ExecuteReplace(iNumber As Integer)
Application.ScreenUpdating = False
Dim sPath As String
  If Selection.Type <> wdSelectionNormal Then
    MsgBox "Текст не выделен."
    Exit Sub
  End If
  sPath = GetReplacePath(iNumber)
  If sPath = "" Then
    Exit Sub
  End If
Dim R As Range
Const AUX As String = "$$$$"
Const COMMENT As String = "'"
Dim lng1 As Long
Dim lng2 As Long
Dim sLine As String
Dim k As Integer
Dim lngLineCounter As Long
Dim sFindText As String
Dim sReplaceWith As String
Dim bWild As Boolean
Dim bLineReadError As Boolean
Dim sParametersInLine(3) As String
Dim lngColor1 As Long
Dim lngColor2 As Long
Dim lngColor3 As Long
Dim blnIgnore As Boolean
Dim mbProcessFile(99) As Boolean
Dim lngCurrentColor1 As Long
Dim lngCurrentColor2 As Long
Dim lngCurrentColor3 As Long
Dim blnCurrentHighlight1 As Boolean
Dim blnCurrentHighlight2 As Boolean
Dim blnCurrentHighlight3 As Boolean
Dim str1 As String, str2 As String, str3 As String
  lngColor1 = wdTurquoise
  lngColor2 = wdPink
  lngColor3 = wdRed
  blnIgnore = False
  On Error Resume Next
  Open sPath & "_config.txt" For Input As #1
  If Err.Number = 0 Then
    On Error GoTo 0
    Do While Not EOF(1)
      Line Input #1, sLine
      If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> "'" Then
        If sLine Like "*цвет_1 = н*" Then
          lngColor1 = wdNoHighlight
        ElseIf sLine Like "*цвет_1 = ж*" Then
          lngColor1 = wdYellow
        ElseIf sLine Like "*цвет_1 = з*" Then
          lngColor1 = wdBrightGreen
        ElseIf sLine Like "*цвет_1 = б*" Then
          lngColor1 = wdTurquoise
        ElseIf sLine Like "*цвет_1 = р*" Then
          lngColor1 = wdPink
        ElseIf sLine Like "*цвет_1 = с*" Then
          lngColor1 = wdBlue
        ElseIf sLine Like "*цвет_1 = к*" Then
          lngColor1 = wdRed
        ElseIf sLine Like "*цвет_2 = н*" Then
          lngColor2 = wdNoHighlight
        ElseIf sLine Like "*цвет_2 = ж*" Then
          lngColor2 = wdYellow
        ElseIf sLine Like "*цвет_2 = з*" Then
          lngColor2 = wdBrightGreen
        ElseIf sLine Like "*цвет_2 = б*" Then
          lngColor2 = wdTurquoise
        ElseIf sLine Like "*цвет_2 = р*" Then
          lngColor2 = wdPink
        ElseIf sLine Like "*цвет_2 = с*" Then
          lngColor2 = wdBlue
        ElseIf sLine Like "*цвет_2 = к*" Then
          lngColor2 = wdRed
        ElseIf sLine Like "*цвет_3 = н*" Then
          lngColor3 = wdNoHighlight
        ElseIf sLine Like "*цвет_3 = ж*" Then
          lngColor3 = wdYellow
        ElseIf sLine Like "*цвет_3 = з*" Then
          lngColor3 = wdBrightGreen
        ElseIf sLine Like "*цвет_3 = б*" Then
          lngColor3 = wdTurquoise
        ElseIf sLine Like "*цвет_3 = р*" Then
          lngColor3 = wdPink
        ElseIf sLine Like "*цвет_3 = с*" Then
          lngColor3 = wdBlue
        ElseIf sLine Like "*цвет_3 = к*" Then
          lngColor3 = wdRed
        ElseIf sLine Like "*игнорировать = нет*" Then
          blnIgnore = False
        ElseIf sLine Like "*игнорировать = да*" Then
          blnIgnore = True
        End If
        If sLine Like "*файлы =*" Then
          If sLine Like "*файлы*=*1*" Then mbProcessFile(1) = True Else mbProcessFile(1) = False
          If sLine Like "*файлы*=*2*" Then mbProcessFile(2) = True Else mbProcessFile(2) = False
          If sLine Like "*файлы*=*3*" Then mbProcessFile(3) = True Else mbProcessFile(3) = False
          If sLine Like "*файлы*=*4*" Then mbProcessFile(4) = True Else mbProcessFile(4) = False
          If sLine Like "*файлы*=*5*" Then mbProcessFile(5) = True Else mbProcessFile(5) = False
          If sLine Like "*файлы*=*6*" Then mbProcessFile(6) = True Else mbProcessFile(6) = False
          If sLine Like "*файлы*=*7*" Then mbProcessFile(7) = True Else mbProcessFile(7) = False
          If sLine Like "*файлы*=*8*" Then mbProcessFile(8) = True Else mbProcessFile(8) = False
          If sLine Like "*файлы*=*9*" Then mbProcessFile(9) = True Else mbProcessFile(9) = False
          If sLine Like "*файлы*=*99*" Then mbProcessFile(99) = True Else mbProcessFile(99) = False
        End If
      End If
    Loop
    Close #1
  Else
    MsgBox "Файл с конфигурацией не найден:" & vbCr & sPath
    Exit Sub
  End If
  If mbProcessFile(1) Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    lngCurrentColor1 = lngColor1
    If lngCurrentColor1 = wdNoHighlight Then
      blnCurrentHighlight1 = False
    Else
      blnCurrentHighlight1 = True
    End If
    On Error Resume Next
    Open sPath & "01_first_replaces.txt" For Input As #1
    If Err.Number = 0 Then
      On Error GoTo 0
      lngLineCounter = 1
      Do While Not EOF(1)
        Line Input #1, sLine
        If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> "'" Then
          If Not GetCurrentColor(sLine, lngColor1, lngColor2, lngColor3, lngCurrentColor1, blnCurrentHighlight1) Then
            bLineReadError = False
            lng2 = 0
            For k = 1 To 3
              lng1 = InStr(lng2 + 1, sLine, """")
              lng2 = InStr(lng1 + 1, sLine, """")
              If lng1 <> 0 And lng2 <> 0 Then
                sParametersInLine(k) = VBA.Mid(sLine, lng1 + 1, lng2 - lng1 - 1)
              Else
                bLineReadError = True
                Exit For
              End If
            Next
            If Not bLineReadError Then
              sFindText = sParametersInLine(2)
              sReplaceWith = sParametersInLine(3)
              bWild = CBool(sParametersInLine(1))
              If blnIgnore = True Then
                lngCurrentColor1 = lngColor1
                If lngCurrentColor1 = wdNoHighlight Then
                  blnCurrentHighlight1 = False
                Else
                  blnCurrentHighlight1 = True
                End If
              End If
              Options.DefaultHighlightColorIndex = lngCurrentColor1
              With R.Find
                .ClearFormatting
                .Replacement.Highlight = blnCurrentHighlight1
                .Execute sFindText, , , bWild, , , , 0, blnCurrentHighlight1, sReplaceWith, 2
              End With
            End If
          End If
        End If
        lngLineCounter = lngLineCounter + 1
      Loop
      Close #1
    Else
      On Error GoTo 0
      Err.Number = 0
    End If
  End If
  If mbProcessFile(2) Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    lngCurrentColor1 = lngColor1
    If lngCurrentColor1 = wdNoHighlight Then
      blnCurrentHighlight1 = False
    Else
      blnCurrentHighlight1 = True
    End If
    On Error Resume Next
    Open sPath & "02_second_replaces.txt" For Input As #1
    If Err.Number = 0 Then
      On Error GoTo 0
      lngLineCounter = 1
      Do While Not EOF(1)
        Line Input #1, sLine
        If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> COMMENT Then
          If Not GetCurrentColor(sLine, lngColor1, lngColor2, lngColor3, lngCurrentColor1, blnCurrentHighlight1) Then
            bLineReadError = False
            lng2 = 0
            For k = 1 To 3
              lng1 = InStr(lng2 + 1, sLine, """")
              lng2 = InStr(lng1 + 1, sLine, """")
              If lng1 <> 0 And lng2 <> 0 Then
                sParametersInLine(k) = VBA.Mid(sLine, lng1 + 1, lng2 - lng1 - 1)
              Else
                bLineReadError = True
                Exit For
              End If
            Next
            If Not bLineReadError Then
              sFindText = sParametersInLine(2)
              sReplaceWith = sParametersInLine(3)
              bWild = CBool(sParametersInLine(1))
              If blnIgnore = True Then
                lngCurrentColor1 = lngColor1
                If lngCurrentColor1 = wdNoHighlight Then
                  blnCurrentHighlight1 = False
                Else
                  blnCurrentHighlight1 = True
                End If
              End If
              Options.DefaultHighlightColorIndex = lngCurrentColor1
              With R.Find
                .ClearFormatting
                .Replacement.Highlight = blnCurrentHighlight1
                .Execute sFindText, , , bWild, , , , 0, blnCurrentHighlight1, sReplaceWith, 2
              End With
            End If
          End If
        End If
        lngLineCounter = lngLineCounter + 1
      Loop
      Close #1
    Else
      On Error GoTo 0
      Err.Number = 0
    End If
  End If
  If mbProcessFile(3) Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    bWild = True
    lngCurrentColor1 = lngColor1
    If lngCurrentColor1 = wdNoHighlight Then
      blnCurrentHighlight1 = False
    Else
      blnCurrentHighlight1 = True
    End If
    On Error Resume Next
    Open sPath & "03_replace_nonbracking_space_1_km.txt" For Input As #1
    If Err.Number = 0 Then
      On Error GoTo 0
      lngLineCounter = 1
      Do While Not EOF(1)
        Line Input #1, sLine
        If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> COMMENT Then
          If Not GetCurrentColor(sLine, lngColor1, lngColor2, lngColor3, lngCurrentColor1, blnCurrentHighlight1) Then
            lng1 = InStr(1, sLine, COMMENT)
            If lng1 <> 0 Then
              sLine = VBA.Trim(VBA.Left(sLine, lng1 - 1))
            Else
              sLine = VBA.Trim(sLine)
            End If
            If blnIgnore = True Then
              lngCurrentColor1 = lngColor1
              If lngCurrentColor1 = wdNoHighlight Then
                blnCurrentHighlight1 = False
              Else
                blnCurrentHighlight1 = True
              End If
            End If
            Options.DefaultHighlightColorIndex = lngCurrentColor1
            With R.Find
              .ClearFormatting
              .Replacement.Highlight = blnCurrentHighlight1
              .Execute "([0-9])^0032" & sLine, , , bWild, , , , 0, blnCurrentHighlight1, "\1^s" & sLine, 2
            End With
          End If
        End If
        lngLineCounter = lngLineCounter + 1
      Loop
      Close #1
    Else
      On Error GoTo 0
      Err.Number = 0
    End If
  End If
  If mbProcessFile(4) Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    bWild = True
    lngCurrentColor1 = lngColor1
    lngCurrentColor2 = lngColor2
    If lngCurrentColor1 = wdNoHighlight Then
      blnCurrentHighlight1 = False
    Else
      blnCurrentHighlight1 = True
    End If
    If lngCurrentColor2 = wdNoHighlight Then
      blnCurrentHighlight2 = False
    Else
      blnCurrentHighlight2 = True
    End If
    On Error Resume Next
    Open sPath & "04_replace_nonbracking_space_1_s.txt" For Input As #1
    If Err.Number = 0 Then
      On Error GoTo 0
      lngLineCounter = 1
      Do While Not EOF(1)
        Line Input #1, sLine
        If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> COMMENT Then
          If Not GetCurrentColor(sLine, lngColor1, lngColor2, lngColor3, lngCurrentColor1, blnCurrentHighlight1) Then
            lng1 = InStr(1, sLine, COMMENT)
            If lng1 <> 0 Then
              sLine = VBA.Trim(VBA.Left(sLine, lng1 - 1))
            Else
              sLine = VBA.Trim(sLine)
            End If
            If blnIgnore = True Then
              lngCurrentColor1 = lngColor1
              If lngCurrentColor1 = wdNoHighlight Then
                blnCurrentHighlight1 = False
              Else
                blnCurrentHighlight1 = True
              End If
              lngCurrentColor2 = lngColor2
              If lngCurrentColor2 = wdNoHighlight Then
                blnCurrentHighlight2 = False
              Else
                blnCurrentHighlight2 = True
              End If
            End If
            With R.Find
              .ClearFormatting
              Options.DefaultHighlightColorIndex = lngCurrentColor1
              .Replacement.Highlight = blnCurrentHighlight1
              .Execute "([0-9])^0032" & sLine & "([.,;\)])", , , bWild, , , , 0, blnCurrentHighlight1, "\1^s" & sLine & "\2", 2
              .Execute "([0-9]^0032" & sLine & ")", , , bWild, , , , 0, False, "\1" & AUX, 2
              Options.DefaultHighlightColorIndex = lngCurrentColor2
              Options.DefaultHighlightColorIndex = wdNoHighlight
              .Replacement.Highlight = blnCurrentHighlight2
              .Execute AUX & "(?)", , , bWild, , , , 0, blnCurrentHighlight2, "\1", 2
              Options.DefaultHighlightColorIndex = lngCurrentColor1
              .Execute "([0-9])^0032" & sLine & AUX, , , bWild, , , , 0, blnCurrentHighlight1, "\1^s" & sLine, 2
            End With
          End If
        End If
        lngLineCounter = lngLineCounter + 1
      Loop
      Close #1
    Else
      On Error GoTo 0
      Err.Number = 0
    End If
  End If
  If mbProcessFile(5) Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    bWild = True
    lngCurrentColor1 = lngColor1
    If lngCurrentColor1 = wdNoHighlight Then
      blnCurrentHighlight1 = False
    Else
      blnCurrentHighlight1 = True
    End If
    On Error Resume Next
    Open sPath & "05_replace_nonbreaking_hyphen_1_bit.txt" For Input As #1
    If Err.Number = 0 Then
      On Error GoTo 0
      lngLineCounter = 1
      Do While Not EOF(1)
        Line Input #1, sLine
        If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> COMMENT Then
          If Not GetCurrentColor(sLine, lngColor1, lngColor2, lngColor3, lngCurrentColor1, blnCurrentHighlight1) Then
            lng1 = InStr(1, sLine, COMMENT)
            If lng1 <> 0 Then
              sLine = VBA.Trim(VBA.Left(sLine, lng1 - 1))
            Else
              sLine = VBA.Trim(sLine)
            End If
            If blnIgnore = True Then
              lngCurrentColor1 = lngColor1
              If lngCurrentColor1 = wdNoHighlight Then
                blnCurrentHighlight1 = False
              Else
                blnCurrentHighlight1 = True
              End If
            End If
            Options.DefaultHighlightColorIndex = lngCurrentColor1
            With R.Find
              .ClearFormatting
              .Replacement.Highlight = blnCurrentHighlight1
              .Execute "([0-9A-Za-z])-" & sLine, , , bWild, , , , 0, blnCurrentHighlight1, "\1^~" & sLine, 2
            End With
          End If
        End If
        lngLineCounter = lngLineCounter + 1
      Loop
      Close #1
    Else
      On Error GoTo 0
      Err.Number = 0
    End If
  End If
  If mbProcessFile(6) Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    bWild = True
    lngCurrentColor1 = lngColor1
    If lngCurrentColor1 = wdNoHighlight Then
      blnCurrentHighlight1 = False
    Else
      blnCurrentHighlight1 = True
    End If
    On Error Resume Next
    Open sPath & "06_replace_nonbreaking_space_Fig_1.txt" For Input As #1
    If Err.Number = 0 Then
      On Error GoTo 0
      lngLineCounter = 1
      Do While Not EOF(1)
        Line Input #1, sLine
        If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> COMMENT Then
          If Not GetCurrentColor(sLine, lngColor1, lngColor2, lngColor3, lngCurrentColor1, blnCurrentHighlight1) Then
            lng1 = InStr(1, sLine, COMMENT)
            If lng1 <> 0 Then
              sLine = VBA.Trim(VBA.Left(sLine, lng1 - 1))
            Else
              sLine = VBA.Trim(sLine)
            End If
            If blnIgnore = True Then
              lngCurrentColor1 = lngColor1
              If lngCurrentColor1 = wdNoHighlight Then
                blnCurrentHighlight1 = False
              Else
                blnCurrentHighlight1 = True
              End If
            End If
            Options.DefaultHighlightColorIndex = lngCurrentColor1
            With R.Find
              .ClearFormatting
              .Replacement.Highlight = blnCurrentHighlight1
              .Execute sLine & "^0032([0-9])", , , bWild, , , , 0, blnCurrentHighlight1, sLine & "^s\1", 2
            End With
          End If
        End If
        lngLineCounter = lngLineCounter + 1
      Loop
      Close #1
    Else
      On Error GoTo 0
      Err.Number = 0
    End If
  End If
  If mbProcessFile(7) Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    bWild = True
    lngCurrentColor1 = lngColor1
    If lngCurrentColor1 = wdNoHighlight Then
      blnCurrentHighlight1 = False
    Else
      blnCurrentHighlight1 = True
    End If
    On Error Resume Next
    Open sPath & "07_insert_nonbreaking_space_Fig1.txt" For Input As #1
    If Err.Number = 0 Then
      On Error GoTo 0
      lngLineCounter = 1
      Do While Not EOF(1)
        Line Input #1, sLine
        If VBA.Trim(sLine) <> "" And VBA.Left(VBA.LTrim(sLine), 1) <> COMMENT Then
          If Not GetCurrentColor(sLine, lngColor1, lngColor2, lngColor3, lngCurrentColor1, blnCurrentHighlight1) Then
            lng1 = InStr(1, sLine, COMMENT)
            If lng1 <> 0 Then
              sLine = VBA.Trim(VBA.Left(sLine, lng1 - 1))
            Else
              sLine = VBA.Trim(sLine)
            End If
            If blnIgnore = True Then
              lngCurrentColor1 = lngColor1
              If lngCurrentColor1 = wdNoHighlight Then
                blnCurrentHighlight1 = False
              Else
                blnCurrentHighlight1 = True
              End If
            End If
            Options.DefaultHighlightColorIndex = lngCurrentColor1
            With R.Find
              .ClearFormatting
              .Replacement.Highlight = blnCurrentHighlight1
              .Execute "(" & sLine & ")" & "([0-9])", , , bWild, , , , 0, blnCurrentHighlight1, "\1^s\2", 2
            End With
          End If
        End If
        lngLineCounter = lngLineCounter + 1
      Loop
      Close #1
    Else
      On Error GoTo 0
      Err.Number = 0
    End If
  End If
  Application.ScreenUpdating = True
  Beep
End Sub
Private Function GetReplacePath(iNumber As Integer) As String
Dim strFolderName As String
Dim strFileName As String
Dim i As Integer
Dim sPath(0 To 3) As String
Dim s(6, 0 To 3) As String
Dim blnError As Boolean
  strFolderName = "BWT\Replace_database_" & iNumber & "\"
  strFileName = "_config.txt"
  s(1, 0) = VBA.Environ("appdata")
  s(2, 0) = "\Microsoft\Word\STARTUP\"
  s(3, 0) = ""
  s(4, 0) = ""
  s(5, 0) = strFolderName
  s(1, 1) = VBA.Environ("systemdrive")
  s(2, 1) = "\"
  s(3, 1) = ""
  s(4, 1) = ""
  s(5, 1) = strFolderName
  s(1, 2) = VBA.Environ("systemdrive")
  s(2, 2) = "\Users\"
  s(3, 2) = VBA.Environ("username")
  s(4, 2) = "\Documents\"
  s(5, 2) = strFolderName
  s(1, 3) = VBA.Environ("systemdrive")
  s(2, 3) = "\Documents and Settings\"
  s(3, 3) = VBA.Environ("username")
  s(4, 3) = "\Мои документы\"
  s(5, 3) = strFolderName
  On Error Resume Next
  For i = 0 To 3
    sPath(i) = s(1, i) & s(2, i) & s(3, i) & s(4, i) & s(5, i)
    Open sPath(i) & strFileName For Input As #1
    If Err.Number = 0 Then
      blnError = False
      GetReplacePath = sPath(i)
      Close #1
      Exit Function
    Else
      blnError = True
    End If
    Err.Number = 0
  Next i
  If blnError = True Then
    MsgBox "Файл не найден!" _
      & vbCrLf & vbCrLf _
      & "Проверенные адреса:" _
      & vbCrLf & vbCrLf _
      & "1) Папка STARTUP" _
      & vbCrLf & sPath(0) _
      & vbCrLf & vbCrLf _
      & "2) Системный диск" _
      & vbCrLf & sPath(1) _
      & vbCrLf & vbCrLf _
      & "3) Документы" _
      & vbCrLf & sPath(2) _
      & vbCrLf & vbCrLf _
      & "4) Мои документы" _
      & vbCrLf & sPath(3)
  End If
End Function
Private Function GetCurrentColor( _
  s As String, _
  lngColor1 As Long, _
  lngColor2 As Long, _
  lngColor3 As Long, _
  lng As Long, _
  bln As Boolean) As Boolean
  GetCurrentColor = True
  If s Like "*цвет = н*" Then
    lng = wdNoHighlight
    bln = False
  ElseIf s Like "*цвет = ж*" Then
    lng = wdYellow
    bln = True
  ElseIf s Like "*цвет = з*" Then
    lng = wdBrightGreen
    bln = True
  ElseIf s Like "*цвет = б*" Then
    lng = wdTurquoise
    bln = True
  ElseIf s Like "*цвет = р*" Then
    lng = wdPink
    bln = True
  ElseIf s Like "*цвет = с*" Then
    lng = wdBlue
    bln = True
  ElseIf s Like "*цвет = к*" Then
    lng = wdRed
    bln = True
  ElseIf s Like "*цвет = 1*" Then
    lng = lngColor1
    bln = True
  ElseIf s Like "*цвет = 2*" Then
    lng = lngColor2
    bln = True
  ElseIf s Like "*цвет = 3*" Then
    lng = lngColor3
    bln = True
  Else
    GetCurrentColor = False
  End If
End Function
