Attribute VB_Name = "modBwtStylesCopyFromFile"
' Назначение — Импорт готового комплекта стилей в активный документ.
' Вход — Базовое имя файла strFileName и необязательный признак ошибки blnError, передаваемый по
'   ссылке.
' Обработка — Перебирает каталоги BWT\\Styles и поддерживаемые расширения, затем вызывает
'   CopyStylesFromTemplate.
' Выход — При успехе обновляются стили активного документа. При неудаче устанавливается blnError и
'   выводятся проверенные пути.
Option Explicit
Option Private Module
Sub CopyBWTStylesFromFile(strFileName, Optional ByRef blnError As Boolean)
  Call DeleteHeadingAlias
Dim i As Integer
Dim j As Integer
Dim sPathWithoutDot(0 To 3) As String
Dim sPath As String
Dim s(7, 0 To 3) As String
Dim sExt(5) As String
  sExt(1) = "docx"
  sExt(2) = "docm"
  sExt(3) = "dotm"
  sExt(4) = "doc"
  sExt(5) = "dot"
  s(1, 0) = VBA.Environ("appdata")
  s(2, 0) = "\"
  s(3, 0) = "Microsoft\Word\STARTUP\"
  s(4, 0) = ""
  s(5, 0) = "BWT\Styles\"
  s(6, 0) = strFileName
  s(7, 0) = "."
  s(1, 1) = VBA.Environ("systemdrive")
  s(2, 1) = "\"
  s(3, 1) = ""
  s(4, 1) = ""
  s(5, 1) = "BWT\Styles\"
  s(6, 1) = strFileName
  s(7, 1) = "."
  s(1, 2) = VBA.Environ("systemdrive")
  s(2, 2) = "\Users\"
  s(3, 2) = VBA.Environ("username")
  s(4, 2) = "\Documents\"
  s(5, 2) = "BWT\Styles\"
  s(6, 2) = strFileName
  s(7, 2) = "."
  s(1, 3) = VBA.Environ("systemdrive")
  s(2, 3) = "\Documents and Settings\"
  s(3, 3) = VBA.Environ("username")
  s(4, 3) = "\Мои документы\"
  s(5, 3) = "BWT\Styles\"
  s(6, 3) = strFileName
  s(7, 3) = "."
  On Error Resume Next
  For i = 0 To 3
    sPathWithoutDot(i) = s(1, i) & s(2, i) & s(3, i) & s(4, i) & s(5, i) & s(6, i)
    sPath = sPathWithoutDot(i) & s(7, i)
    For j = 1 To 5
      ActiveDocument.CopyStylesFromTemplate (sPath & sExt(j))
      If Err.Number = 0 Then
        blnError = False
        ActiveDocument.CopyStylesFromTemplate (sPath & sExt(j))
        Exit For
      Else
        blnError = True
      End If
      Err.Number = 0
    Next j
    If blnError = False Then Exit For
  Next i
  If blnError = True Then
    MsgBox "Файл не найден!" _
      & vbCrLf & vbCrLf _
      & "Проверенные адреса:" _
      & vbCrLf & vbCrLf _
      & "1) Папка STARTUP" _
      & vbCrLf & sPathWithoutDot(0) _
      & vbCrLf & vbCrLf _
      & "2) Системный диск" _
      & vbCrLf & sPathWithoutDot(1) _
      & vbCrLf & vbCrLf _
      & "3) Документы" _
      & vbCrLf & sPathWithoutDot(2) _
      & vbCrLf & vbCrLf _
      & "4) Мои документы" _
      & vbCrLf & sPathWithoutDot(3)
    Exit Sub
  End If
Dim dr
Dim LM, RM, PW
Dim W
Dim nTab
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  W = PW - LM - RM
  Call DefineStylesP
  nTab = ActiveDocument.Styles(g_strStyleEq1L).ParagraphFormat.TabStops(1).Position
  If Abs(nTab - W) > 0.1 Then
    LM = Round(PointsToCentimeters(LM) * 100) / 100
    RM = Round(PointsToCentimeters(RM) * 100) / 100
    dr = MsgBox("Исправить табуляцию в стилях" _
       & vbLf & "текущего файла, чтобы она соответствовала" _
       & vbLf & "боковым полям текущей страницы:" _
       & vbLf & LM & " и " & RM & " см?", vbYesNo, "Проверка стилей")
    If dr = 6 Then
      Call CreateEquationTabstops
    End If
  End If
End Sub
