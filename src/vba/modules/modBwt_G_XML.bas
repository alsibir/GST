Attribute VB_Name = "modBwt_G_XML"
' Назначение — Подготовка исходного текста VBA, содержащего XML для проекта Visio.
' Вход — XML в тексте текущего документа Word.
' Обработка — Убирает лишние пробелы и разрывы абзацев, формирует VBA-код и копирует результат
'   через Selection.Copy.
' Выход — Преобразованный текст в документе и его копия в буфере обмена.
Option Explicit
Option Private Module
Sub ProcessTextInCurrentDocumentToFormVBACodeForXMLInVisioProject()
  Dim b1 As Boolean, b2 As Boolean
  b1 = Options.AutoFormatAsYouTypeReplaceQuotes
  b2 = Options.AutoFormatReplaceQuotes
  Options.AutoFormatAsYouTypeReplaceQuotes = False
  Options.AutoFormatReplaceQuotes = False
  ReplaceText "^p", " "
  ReplaceText "^w", " "
  ReplaceText "> <", "><"
  Call FormVBACode
  Options.AutoFormatAsYouTypeReplaceQuotes = b1
  Options.AutoFormatReplaceQuotes = b2
  Selection.WholeStory
  Selection.Copy
End Sub
Sub ReplaceText(sText As String, sReplacement As String)
  Selection.Find.ClearFormatting
  Selection.Find.Replacement.ClearFormatting
  With Selection.Find
    .Text = sText
    .Replacement.Text = sReplacement
    .Forward = True
    .Wrap = wdFindContinue
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Selection.Find.Execute Replace:=wdReplaceAll
End Sub
Sub FormVBACode()
  Dim rng As Range
  Set rng = ActiveDocument.Range
  Dim lngStart As Long, lngEnd As Long
  lngStart = rng.Start
  lngEnd = rng.End
  Dim iCount As Integer, iStep As Integer
  iStep = 200
  iCount = (lngEnd - lngStart) / iStep + 0.5
  Dim k As Integer
  Dim s() As String
  ReDim s(1 To iCount)
  For k = 1 To iCount - 1
    s(k) = ActiveDocument.Range(Start:=(k - 1) * iStep, End:=k * iStep).Text
  Next k
  s(iCount) = ActiveDocument.Range(Start:=(iCount - 1) * iStep, End:=lngEnd - 1).Text
  ActiveDocument.Range.Delete
  With Selection
    .TypeText "  Dim s() As String" & vbCrLf
    .TypeText "  ReDim s(1 To " & iCount & ")" & vbCrLf
    For k = 1 To iCount - 1
      s(k) = Replace(s(k), """", """""")
      .TypeText Text:="  s(" & k & ") = """ & s(k) & """" & vbCrLf
    Next k
    s(iCount) = Replace(s(iCount), """", """""")
    .TypeText Text:="  s(" & k & ") = """ & s(k) & """" & vbCrLf
    .TypeText "  Dim sXML as String" & vbCrLf
    .TypeText "  Dim k As Integer" & vbCrLf
    .TypeText "  For k = 1 To " & iCount & vbCrLf
    .TypeText "    sXML = sXML & s(k)" & vbCrLf
    .TypeText "  Next k" & vbCrLf
    .TypeText "  getRibbonXML = sXML"
  End With
End Sub
Sub TestString()
  Dim s(1 To 9) As String
  s(1) = "1"
  s(2) = "2"
  s(3) = "3"
  s(4) = "4"
  Dim k As Integer
  Dim sXML As String
  For k = 1 To UBound(s)
    sXML = sXML + s(k)
  Next k
  Debug.Print sXML
End Sub
Sub TestReplaceString()
  Dim s As String
  s = "<tab id=""TabAB"", insertBeforeMso=""TabHome"" label=""AБ"">"
  s = Replace(s, """", """""")
  Debug.Print s
End Sub
