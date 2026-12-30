Attribute VB_Name = "Module_X"
' Назначение — Проверочные макросы для полей, абзацев и замены стилей.
' Вход — Текущий документ и выделение, для TestUpdateParagraphStyles — исходный и целевой стили.
' Обработка — Проверяет вставку поля перед абзацем, подсчитывает абзацы, заменяет стили. Test2
'   может удалить предыдущий абзац стиля bwt_Bib.
' Выход — В зависимости от теста выводится число абзацев или изменяется содержимое проверяемого
'   документа.
Option Explicit
Option Private Module
Sub X_TestMacro1()
  Call InsertFieldBeforeParagraph("Заголовок 1;h1", True, "bwt_Bib", "LISTNUM  BWT_Headings \l 1 \s 0", True, "bwt_Body1")
End Sub
Sub X_TestMacro2()
  Call InsertFieldBeforeParagraph("Заголовок 1;h1", False, "bwt_Bib", , True, "bwt_Body1")
End Sub
Sub X_TestMacro3()
MsgBox ActiveDocument.Range(0, Selection.End).Paragraphs.Count
End Sub
Public Sub TestUpdateParagraphStyles( _
  strStyleName1 As String, _
  strStyleName2 As String, _
  Optional blnDirectFormatting, _
  Optional sStyleName)
Dim Par As Paragraph
  For Each Par In ActiveDocument.Paragraphs
    If Par.Style = strStyleName1 Then
      Par.Style = strStyleName2
      If Not IsMissing(blnDirectFormatting) _
      And Not IsMissing(sStyleName) Then
        If blnDirectFormatting = True _
        And (Par.Alignment = wdAlignParagraphLeft Or Par.Alignment = wdAlignParagraphJustify) Then
          Par.Alignment = wdAlignParagraphLeft
          Par.FirstLineIndent = CentimetersToPoints(0)
          Par.LeftIndent = ActiveDocument.Styles(sStyleName).ParagraphFormat.FirstLineIndent
        End If
      End If
    End If
  Next Par
End Sub
Sub Test2()
Dim n
Dim sStyleName As String
  n = ActiveDocument.Range(0, Selection.Start).Paragraphs.Count
  ActiveDocument.Paragraphs(n - 1).Range.Select
  sStyleName = Selection.Paragraphs(1).Style
  If sStyleName = "bwt_Bib" Then
    Selection.Paragraphs(1).Range.Delete
  Else
    Selection.EndKey Unit:=wdLine
    Selection.TypeParagraph
  End If
End Sub
