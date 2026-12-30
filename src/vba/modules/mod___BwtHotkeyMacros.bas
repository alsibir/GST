Attribute VB_Name = "mod___BwtHotkeyMacros"
' Назначение — Точки входа макросов, назначаемых сочетаниям клавиш.
' Вход — Вызов назначенного макроса и текущее выделение Word.
' Обработка — Переключает начертание символов, применяет стили заголовков и абзацев, запускает
'   вставку подписей. Отдельные команды открывают служебные папки.
' Выход — Меняется оформление выделения, вставляется подпись либо открывается выбранный каталог.
Option Explicit
Sub A_OpenStartupFolder()
  On Error Resume Next
  Dim sPath As String
  sPath = VBA.Environ("appdata") & "\Microsoft\Word\STARTUP"
  ActiveDocument.FollowHyperlink sPath
  If Err.Number > 0 Then
    MsgBox "Не удалось открыть папку. Попробуйте найти её вручную."
  End If
End Sub
Sub A_OpenNormalFolder()
  Dim sPath As String
  On Error Resume Next
  sPath = VBA.Environ("appdata") & "\Microsoft\Шаблоны"
  ActiveDocument.FollowHyperlink sPath
  If Err.Number = 0 Then
    Exit Sub
  Else
    Err.Number = 0
  End If
  sPath = VBA.Environ("appdata") & "\Microsoft\Templates"
  ActiveDocument.FollowHyperlink sPath
  If Err.Number > 0 Then
    MsgBox "Не удалось открыть папку. Попробуйте найти её вручную."
  End If
End Sub
Sub A_OpenMathTypeFolder()
  Dim sPath As String
  On Error Resume Next
  sPath = VBA.Environ("systemdrive") & "\Program Files\Microsoft Office\root\Office16\STARTUP"
  ActiveDocument.FollowHyperlink sPath
  If Err.Number > 0 Then
    MsgBox "Не удалось открыть папку. Попробуйте найти её вручную."
  End If
End Sub
Public Sub A_HotkeyToggleBold()
Rem Полужирный CTRL+B
  Selection.Font.Bold = wdToggle
End Sub
Public Sub A_HotkeyToggleItalic()
Rem Наклонный CTRL+I
  Selection.Font.Italic = wdToggle
End Sub
Public Sub A_HotkeyUnderline()
Rem Подчеркнутый Ctrl+U
  If Selection.Font.Underline = wdUnderlineNone Then
    Selection.Font.Underline = wdUnderlineSingle
  Else
    Selection.Font.Underline = wdUnderlineNone
  End If
End Sub
Public Sub A_HotkeyStrikethrough()
Rem Зачеркнутый
  Selection.Font.StrikeThrough = wdToggle
End Sub
Public Sub A_HotkeyToggleSubscript()
Rem Подстрочный CTRL+=
  Selection.Font.Subscript = wdToggle
End Sub
Public Sub A_HotkeyToggleSuperscript()
Rem Надстрочный CTRL+SHIFT++
  Selection.Font.Superscript = wdToggle
End Sub
Public Sub A_HotkeyHeading_NoNum1()
Rem Заголовок без номера с новой страницы
Rem Рекомендуемое сочетание: Ctrl+0
  Call FormatHeading(0, "NoKeyPressed")
End Sub
Public Sub A_HotkeyHeading_NoNum2()
Rem Заголовок без номера в произвольном месте страницы, включаемый в содержание
Rem Рекомендуемое сочетание: Ctrl+Shift+0
  Call FormatHeading(0, "Ctrl")
End Sub
Public Sub A_HotkeyHeading_NoNum3()
Rem Заголовок без номера с новой страницы, не включаемый в содержание
  Call FormatHeading(0, "Shift")
End Sub
Public Sub A_HotkeyHeading_NoNum4()
Rem Заголовок без номера в произвольном месте страницы, не включаемый в содержание
  Call FormatHeading(0, "CtrlShift")
End Sub
Public Sub A_HotkeyHeading_1()
Rem Заголовок уровня 1
Rem Рекомендуемое сочетание: Ctrl+1
  Call FormatHeading(1, "NoKeyPressed")
End Sub
Public Sub A_HotkeyHeading_2()
  Call FormatHeading(2, "NoKeyPressed")
End Sub
Public Sub A_HotkeyHeading_3()
  Call FormatHeading(3, "NoKeyPressed")
End Sub
Public Sub A_HotkeyHeading_4()
  Call FormatHeading(4, "NoKeyPressed")
End Sub
Public Sub A_HotkeyHeading_5()
  Call FormatHeading(5, "NoKeyPressed")
End Sub
Public Sub A_HotkeyHeading_6()
Rem Список литературы
Rem Рекомендуемое сочетание: Ctrl+6
  Call FormatHeading(6, "NoKeyPressed")
End Sub
Public Sub A_HotkeyParagraph_1()
Rem Нумерованный абзац уровня 1
Rem Рекомендуемое сочетание: Ctrl+Shift+1
  Call FormatHeading(1, "Shift")
End Sub
Public Sub A_HotkeyParagraph_2()
  Call FormatHeading(2, "Shift")
End Sub
Public Sub A_HotkeyParagraph_3()
  Call FormatHeading(3, "Shift")
End Sub
Public Sub A_HotkeyParagraph_4()
  Call FormatHeading(4, "Shift")
End Sub
Public Sub A_HotkeyParagraph_5()
  Call FormatHeading(5, "Shift")
End Sub
Public Sub A_HotkeyBody1()
Rem Основной текст
Rem Рекомендуемое сочетание: Ctrl+Shift+N
  Call DefineStylesP
  Call ApplyBwtStyle(g_strStyleBT)
  Call RemoveTrashP
  Call GoToNext
End Sub
Public Sub A_HotkeyBody2()
Rem Основной текст, не отрывать от следующего
Rem Рекомендуемое сочетание: Ctrl+N
  Call DefineStylesP
  Call ApplyBwtStyle(g_strStyleBT2)
  Call RemoveTrashP
  Call GoToNext
End Sub
Public Sub A_HotkeyCaptionFigure()
  Call A_InsertCaptionFigure
End Sub
Public Sub A_HotkeyCaptionTable()
  Call A_InsertCaptionTableHotkey
End Sub
Public Sub A_HotkeyCaptionEquationL()
  Call A_InsertCaptionEquationHotkey("Left")
End Sub
Public Sub A_HotkeyCaptionEquationC()
  Call A_InsertCaptionEquationHotkey("Center")
End Sub
