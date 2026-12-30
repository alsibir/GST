Attribute VB_Name = "modBwt_G_Usefulness"
' Назначение — Вспомогательные команды редактирования и проверки технических документов.
' Вход — Активный документ, выделение, параметры вызываемой команды, поля, закладки или исправления
'   Word.
' Обработка — В зависимости от команды принимает исправления с подсветкой, обновляет поля,
'   обрабатывает абзацы и ссылки или преобразует выделенный текст в таблицу.
' Выход — Обновлённый фрагмент документа, перемещённое выделение или сведения о поле и ячейке для
'   пользователя.
Option Explicit
Option Private Module
Public wv_MatchCase As String
Public g_blnDefaultMatchCase As Boolean
Public wv_MatchWholeWord As String
Public g_blnDefaultMatchWholeWord As Boolean
Public wv_MatchWildcards As String
Public g_blnDefaultMatchWildcards As Boolean
Sub AcceptAndHighlightRevisionsInMainBody()
  ActiveDocument.TrackRevisions = False
  Dim rev As Revision
  For Each rev In ActiveDocument.Revisions
    rev.Range.Select
    Selection.Range.HighlightColorIndex = wdTurquoise
    rev.Accept
  Next
End Sub
Sub AcceptAndHighlightRevisions_test()
  Call AcceptAndHighlightRevisions
End Sub
Sub AcceptAndHighlightRevisions(Optional vColor = wdTurquoise)
  Application.ScreenUpdating = False
  ActiveDocument.TrackRevisions = False
  Dim iNOP As Integer
  iNOP = ActiveDocument.ComputeStatistics(wdStatisticPages)
  Dim A() As Boolean
  ReDim A(1 To iNOP)
  Dim k As Integer
  Dim j As Integer
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim rev As Revision
  Dim iPageStart As Integer
  Dim iPageEnd As Integer
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      For Each rev In rngStory.Revisions
        rev.Range.Select
        Selection.Range.HighlightColorIndex = vColor
        rev.Accept
        iPageEnd = Selection.Information(wdActiveEndPageNumber)
        A(iPageEnd) = True
        Selection.Collapse wdCollapseStart
        iPageStart = Selection.Information(wdActiveEndPageNumber)
        A(iPageStart) = True
        For k = iPageStart To iPageEnd
          A(k) = True
        Next k
      Next
      Select Case rngStory.StoryType
        Case 6, 7, 8, 9, 10, 11
          If rngStory.ShapeRange.Count > 0 Then
            For Each oShp In rngStory.ShapeRange
              If oShp.TextFrame.HasText Then
                For Each rev In oShp.TextFrame.TextRange.Revisions
                  rev.Range.Select
                  Selection.Range.HighlightColorIndex = vColor
                  rev.Accept
                  iPageEnd = Selection.Information(wdActiveEndPageNumber)
                  A(iPageEnd) = True
                  Selection.Collapse wdCollapseStart
                  iPageStart = Selection.Information(wdActiveEndPageNumber)
                  A(iPageStart) = True
                  For k = iPageStart To iPageEnd
                    A(k) = True
                  Next k
                Next
              End If
            Next
          End If
        Case Else
      End Select
      On Error GoTo 0
      Set rngStory = rngStory.NextStoryRange
    Loop Until rngStory Is Nothing
  Next
  rngI.Select
  Beep
  Dim s As String
  For k = 1 To iNOP
    If A(k) = True Then
      s = s & k
      If k < iNOP Then
        If A(k + 1) = True Then
          s = s & "-"
          For j = k + 2 To iNOP
            If A(j) = False Then
              s = s & j - 1
              k = j - 1
              Exit For
            End If
          Next j
          If VBA.Right(s, 1) = "-" Then
            s = s & iNOP
          End If
        End If
      End If
      s = s & ", "
    End If
  Next k
  If s <> "" Then
    s = s & "end"
    s = Replace(s, ", end", ".", 1, 1)
    s = "Номера страниц, на которых есть изменения:" _
    & vbCrLf & s
    Debug.Print s
    Selection.Collapse
    Dim lngStart As Long
    lngStart = Selection.Range.Start
    s = Replace(s, "-", VBA.ChrW(8211))
    Selection.TypeText Text:=s
    ActiveDocument.Range(lngStart, Selection.Range.Start).Select
    Selection.Range.HighlightColorIndex = vColor
  Else
    MsgBox "Исправлений нет!"
  End If
End Sub
Sub Test_SelectionPosition()
  Debug.Print Selection.Range.Start
  Selection.TypeText Text:="  "
  Selection.MoveLeft
End Sub
Sub MdFileTextToTable()
  Application.ScreenUpdating = False
  Dim rngR As Range
  Set rngR = Selection.Range
  With rngR.Find
    .ClearFormatting
    .Execute " | ", , , False, , , , 0, , "|", 2
    .Execute "| ", , , False, , , , 0, , "|", 2
    .Execute " |", , , False, , , , 0, , "|", 2
    .Execute "|:-", , , False, , , , 0, , "|:--", 1
    .Execute "|-", , , False, , , , 0, , "|--", 1
    .Execute "-:|", , , False, , , , 0, , "--:|", 1
    .Execute "-|", , , False, , , , 0, , "--|", 1
  End With
  Call DefineStylesP
  Dim iNumberOfPar As Integer
  iNumberOfPar = rngR.Paragraphs.Count
  Application.DefaultTableSeparator = "|"
  Selection.ConvertToTable Separator:="|", _
    NumRows:=iNumberOfPar, AutoFitBehavior:=wdAutoFitFixed
  With Selection.Tables(1)
    On Error Resume Next
    .Style = g_strTableStyle1
    On Error GoTo 0
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
  End With
  On Error Resume Next
  Selection.Style = ActiveDocument.Styles(g_strStyleT2C)
  On Error GoTo 0
  Dim Tbl As Table
  Set Tbl = Selection.Tables(1)
  Set rngR = Tbl.Range
  With rngR.Find
    .ClearFormatting
    .Execute "--", , , False, , , , 0, , "--", 1
  End With
  Dim iRN As Integer
  iRN = rngR.Information(wdEndOfRangeRowNumber)
  Tbl.Rows(iRN).Delete
  iRN = iRN - 1
  Dim NumberOfColumns As Integer
  Dim NumberOfRows As Integer
  NumberOfColumns = Tbl.Columns.Count
  NumberOfRows = Tbl.Rows.Count
  Dim k As Integer
  Dim i As Integer
  Dim iTmp As Integer
  iTmp = NumberOfColumns
  For k = NumberOfColumns To 1 Step -1
    If Tbl.Cell(iRN + 1, k).Range.Text = VBA.Chr(13) & VBA.Chr(7) Then
      For i = 1 To NumberOfRows
        Tbl.Cell(i, k).Delete
      Next i
      iTmp = iTmp - 1
      If k < iTmp Then
        Tbl.Cell(Row:=iRN, Column:=k).Merge MergeTo:=Tbl.Cell(Row:=iRN, Column:=iTmp)
        iTmp = k - 1
      End If
    End If
  Next k
  Tbl.AutoFitBehavior (wdAutoFitWindow)
  With Tbl.Rows(iRN + 1).Range.Find
    .Execute " (", , , False, , , , 0, , ", ", 2
    .Execute ")" & VBA.Chr(7), , , False, , , , 0, , "", 2
  End With
End Sub
Sub RevisionsAcceptAll()
  Application.ScreenUpdating = False
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      For Each F In rngStory.Fields
        F.Select
        Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.Range.Revisions.AcceptAll
        Selection.Collapse wdCollapseStart
        Selection.MoveLeft Unit:=wdCharacter, Count:=2, Extend:=wdExtend
        Selection.Range.Revisions.AcceptAll
      Next
      Select Case rngStory.StoryType
        Case 6, 7, 8, 9, 10, 11
          If rngStory.ShapeRange.Count > 0 Then
            For Each oShp In rngStory.ShapeRange
              If oShp.TextFrame.HasText Then
                For Each F In oShp.TextFrame.TextRange.Fields
                  F.Select
                  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
                  Selection.Range.Revisions.AcceptAll
                  Selection.Collapse wdCollapseStart
                  Selection.MoveLeft Unit:=wdCharacter, Count:=2, Extend:=wdExtend
                  Selection.Range.Revisions.AcceptAll
                Next
              End If
            Next
          End If
        Case Else
      End Select
      On Error GoTo 0
      Set rngStory = rngStory.NextStoryRange
    Loop Until rngStory Is Nothing
  Next
  rngI.Select
  Beep
End Sub
Sub RevisionsMainBodyAcceptAll()
  Application.ScreenUpdating = False
  Dim F As Field
  For Each F In ActiveDocument.Fields
    F.Select
    Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Selection.Range.Revisions.AcceptAll
    Selection.Collapse wdCollapseStart
    Selection.MoveLeft Unit:=wdCharacter, Count:=2, Extend:=wdExtend
    Selection.Range.Revisions.AcceptAll
  Next
End Sub
Sub ApplyTermStyleInParagraphs()
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngR As Range
  Dim Par As Paragraph
  Dim F As Field
  Dim lngStart As Long
  Dim lngEnd As Long
  Call DefineStylesP
  For Each Par In rngI.Paragraphs
    Set rngR = Par.Range
    lngStart = rngR.Start
    For Each F In rngR.Fields
      If F.Type = wdFieldListNum Then
        lngStart = F.result.End
      End If
    Next F
    rngR.Find.Text = ":"
    If rngR.Find.Execute Then
      lngEnd = rngR.End
      If lngStart < lngEnd Then
        Set rngR = ActiveDocument.Range(lngStart, lngEnd)
        On Error Resume Next
        rngR.Style = ActiveDocument.Styles(g_strCharacterStyleTerm)
        On Error GoTo 0
      End If
    End If
  Next Par
End Sub
Sub ProcessPageRefsInStyle_bwt_Eq1_I()
  Application.ScreenUpdating = False
  Call DefineStylesP
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngR As Range
  Set rngR = ActiveDocument.Range
  Dim lngStart As Long
  Dim lngEnd As Long
  lngStart = rngR.Start
  lngEnd = rngR.End
  Call MemoryParagraphMarks(False)
  Call MemorySelectionFind(False)
  With rngR.Find
    .ClearFormatting
    .Style = ActiveDocument.Styles(g_strStyleEq1I)
    .Format = True
  End With
  If rngR.Find.Execute Then
    Call G_ParagraphMarksHide
  Else
    rngR.Find.Style = ActiveDocument.Styles(g_strStyleEq2I)
    If rngR.Find.Execute Then
      Call G_ParagraphMarksHide
    Else
      Call MemorySelectionFind(True)
      Exit Sub
    End If
  End If
  Call UpdateFields2020(True)
  Dim A(1 To 2) As String
  A(1) = g_strStyleEq1I
  A(2) = g_strStyleEq2I
  Dim k As Integer
  For k = 1 To UBound(A)
    Set rngR = ActiveDocument.Range(lngStart, lngStart)
    With rngR.Find
      .ClearFormatting
      .Forward = True
      .Style = ActiveDocument.Styles(A(k))
      .Format = True
      .MatchCase = True
      .Wrap = wdFindStop
    End With
    Do
      If rngR.Find.Execute Then
        If rngR.End <= lngEnd Then
          rngR.Select
          Call ProcessPageRefsInOneParagraph
          With rngR.Find
            .Text = ""
            .Forward = True
          End With
        End If
      Else
        Exit Do
      End If
    Loop
  Next k
  Call MemoryParagraphMarks(True)
  Call MemorySelectionFind(True)
  rngI.Select
End Sub
Sub ProcessPageRefsInOneParagraph()
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  If rngR.End - rngR.Start > 1 Then
    rngR.Select
    With rngR.Find
      .ClearFormatting
      .Execute "^0032{2;}", , , True, , , , 0, , "^0032", 2
      .Execute "^0032^p", , , False, , , , 0, , "^p", 2
      .Execute "^0032^s", , , True, , , , 0, , "^s", 2
      .Execute "^s^0032", , , True, , , , 0, , "^s", 2
    End With
  End If
  Dim F As Field
  Dim k As Integer
  Dim sB As String
  Dim iFC As Integer
  iFC = Selection.Paragraphs(1).Range.Fields.Count
  If iFC = 0 Then
    Exit Sub
  End If
  Dim A() As String
  Dim B() As Long
  ReDim A(1 To iFC)
  ReDim B(1 To iFC)
  For Each F In Selection.Paragraphs(1).Range.Fields
    If F.Type = wdFieldPageRef Then
      k = k + 1
      sB = fncGetBookmark(F.Code)
      A(k) = sB
      If ActiveDocument.Bookmarks.Exists(sB) = True Then
        B(k) = ActiveDocument.Bookmarks(sB).Range.End
      Else
        B(k) = ActiveDocument.Range.Start
      End If
    End If
  Next
  ReDim Preserve A(1 To k)
  ReDim Preserve B(1 To k)
  Dim i As Integer
  Dim j As Integer
  Dim blnExit As Boolean
  Dim lngTmp As Long
  Dim sTmp As String
  For i = 1 To UBound(A) - 1
    blnExit = True
    For j = 1 To UBound(A) - 1
      If B(j) > B(j + 1) Then
        lngTmp = B(j)
        B(j) = B(j + 1)
        B(j + 1) = lngTmp
        sTmp = A(j)
        A(j) = A(j + 1)
        A(j + 1) = sTmp
        blnExit = False
      End If
    Next j
    If blnExit Then
      Exit For
    End If
  Next i
  k = 0
  For Each F In Selection.Paragraphs(1).Range.Fields
    If F.Type = wdFieldPageRef Then
      k = k + 1
      F.Code.Text = " PAGEREF " & A(k) & " \h  \* MERGEFORMAT "
      F.Update
    End If
  Next
  Selection.Paragraphs(1).Range.Select
  On Error Resume Next
  Selection.ClearCharacterStyle
  On Error GoTo 0
  k = 0
  Dim sResult As String
  For Each F In Selection.Paragraphs(1).Range.Fields
    If F.Type = wdFieldPageRef Then
      k = k + 1
      If k > 1 Then
        If F.result = sResult Then
          F.Select
          Selection.Style = ActiveDocument.Styles(g_strCharacterStyleHideForRef)
          Selection.MoveLeft Unit:=wdCharacter, Count:=2, Extend:=wdExtend
          Selection.Style = ActiveDocument.Styles(g_strCharacterStyleHideForRef)
          k = k - 1
        End If
      End If
      If F.result <> "" Then
        sResult = F.result
      End If
    End If
  Next
  Selection.Paragraphs(1).Range.Select
  Selection.Find.Forward = False
  If k = 1 Then
    Selection.Find.Text = "Листы"
    If Selection.Find.Execute Then Selection.TypeText "Лист"
  ElseIf k > 1 Then
    Selection.Find.Text = "Лист"
    If Selection.Find.Execute Then Selection.TypeText "Листы"
    If Selection.Characters(1) = "ы" Then
      Selection.Delete Unit:=wdCharacter, Count:=1
    End If
  End If
End Sub
Sub HidePageRefsInParagraph()
  Call DefineStylesP
End Sub
Function fncRound(n As Variant, Optional k As Integer = 0) As Variant
  If k < 0 Then
    fncRound = Round(n / 10 ^ -k + n * 2E-16, 0) * 10 ^ -k
  Else
    fncRound = Round(n + n * 2E-16, k)
  End If
  If Abs(fncRound) = 0 Then fncRound = 0
End Function
Sub fncRound_Test()
  Debug.Print fncRound(222.225, -2)
End Sub
Sub UpdateFieldsInAllBookmarks()
  Dim oBookmark As Bookmark
  ActiveDocument.Bookmarks.ShowHidden = True
  If ActiveDocument.Bookmarks.Count >= 1 Then
    For Each oBookmark In ActiveDocument.Bookmarks
      oBookmark.Range.Fields.Update
    Next oBookmark
  End If
End Sub
Sub UpdateFieldsInSelectedParagraphs()
  Dim oRange As Range
  Set oRange = ActiveDocument.Range(Selection.Range.Start, Selection.Range.End)
  Dim oParagraph As Paragraph
  For Each oParagraph In oRange.Paragraphs
    oParagraph.Range.Fields.Update
  Next oParagraph
End Sub
Public Sub ApplyStyleToPars(sStyleName As String, nFLI As Single)
  Selection.Find.ClearFormatting
  With Selection.Find.ParagraphFormat
    .Alignment = wdAlignParagraphJustify
    .FirstLineIndent = CentimetersToPoints(nFLI)
    .CharacterUnitFirstLineIndent = 0
  End With
  Selection.Find.Replacement.ClearFormatting
  Selection.Find.Replacement.Style = ActiveDocument.Styles(sStyleName)
  With Selection.Find
    .Text = ""
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindContinue
    .Format = True
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Selection.Find.Execute Replace:=wdReplaceAll
End Sub
Sub GoToNext(Optional blnLeft As Boolean)
Dim R As Range
Dim varGo
  Call MemoryGoToNext(True, varGo)
  If varGo = "Go" Then
    If blnLeft = True Then
      Selection.Paragraphs(1).Previous.Range.Select
    Else
      Selection.MoveDown Unit:=wdParagraph, Count:=1
    End If
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    ActiveWindow.ActivePane.SmallScroll Down:=50
    R.Select
    R.Paragraphs(1).Range.Select
    ActiveWindow.ActivePane.SmallScroll Up:=10
  End If
End Sub
Sub RemoveTrashE()
Dim R As Range
Dim s As String
Dim blnDelete As Boolean
  blnDelete = False
Dim varRemove
  Call MemoryRemoveTrash(True, varRemove)
    Selection.StartOf Unit:=wdParagraph
    Do
      s = Selection.Characters(1)
      If s Like " " _
      Or s Like " " _
      Or s Like vbTab Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      Else
        Exit Do
      End If
    Loop
    Set R = Selection.Paragraphs(1).Range
    If R.End - R.Start <= 1 Then
      Exit Sub
    End If
    With R.Find
      .ClearFormatting
      .Execute "^t{2;}", , , True, , , , 0, , "", 2
      .Execute "^t", , , False, , , , 0, , " ", 2
      .Execute "^0032@^0013", , , True, , , , 0, , "^0013", 2
      .Execute "^0032{4;}", , , True, , , , 0, , "^0032", 2
      If varRemove = "Remove" Then
        .Execute "^0032{2;}", , , True, , , , 0, , "^0032", 2
      End If
    End With
End Sub
Sub RemoveTrashL()
  Dim R As Range
  Dim r2 As Range
  Dim s As String
  Dim i As Long
  Dim n As Long
  Dim blnExitSub As Boolean
  Dim varRemove
  Call MemoryRemoveTrash(True, varRemove)
  If varRemove = "Remove" Then
    Set R = Selection.Range
    Set r2 = Selection.Paragraphs(1).Range
    If r2.End - r2.Start > 2 Then
      r2.Select
      With r2.Find
        .ClearFormatting
        .Execute "^0032{2;}", , , True, , , , 0, , "^0032", 2
        .Execute "^0032^p", , , False, , , , 0, , "^p", 2
        .Execute "^0032^s", , , True, , , , 0, , "^s", 2
        .Execute "^s^0032", , , True, , , , 0, , "^s", 2
      End With
    End If
    R.Select
    Do
      s = Selection.Characters(1)
      Select Case s
        Case " ", VBA.ChrW(160), vbTab
          Selection.Delete Unit:=wdCharacter, Count:=1
        Case Else
          Exit Do
      End Select
    Loop
    Do
      s = Selection.Characters(1)
      Select Case s
        Case " ", VBA.ChrW(160), vbTab, "-", VBA.Chr(30), VBA.ChrW(8210), VBA.ChrW(8211), VBA.ChrW(8212), VBA.ChrW(8722)
          Selection.Delete Unit:=wdCharacter, Count:=1
          blnExitSub = True
        Case Else
          Exit Do
      End Select
    Loop
    If blnExitSub Then
      Exit Sub
    End If
    n = 0
    blnExitSub = True
    If Selection.Characters(1) Like "[а-яa-z]" Then
      Do
        s = Selection.Characters(1)
        If s Like "[а-яa-z]" Then
          Selection.MoveRight Unit:=wdCharacter, Count:=1
          n = n + 1
        ElseIf s Like "[\).]" Then
          Selection.MoveRight Unit:=wdCharacter, Count:=1
          n = n + 1
          blnExitSub = False
          For i = 1 To n
            Selection.TypeBackspace
          Next
          Exit Do
        Else
          For i = 1 To n
            Selection.MoveLeft Unit:=wdCharacter, Count:=1
          Next
          Exit Do
        End If
        If n = 3 Then
          For i = 1 To n
            Selection.MoveLeft Unit:=wdCharacter, Count:=1
          Next
          Exit Do
        End If
      Loop
    ElseIf Selection.Characters(1) Like "[0123456789]" Then
      Do
        s = Selection.Characters(1)
        If s Like "[0123456789]" Then
          Selection.MoveRight Unit:=wdCharacter, Count:=1
          n = n + 1
        ElseIf s Like "[\).]" Then
          Selection.MoveRight Unit:=wdCharacter, Count:=1
          n = n + 1
          If s = "." Then
            If Selection.Characters(1) Like "[0123456789]" Then
              For i = 1 To n
                Selection.MoveLeft Unit:=wdCharacter, Count:=1
              Next
            Else
              For i = 1 To n
                Selection.TypeBackspace
              Next
              blnExitSub = False
            End If
          Else
            For i = 1 To n
              Selection.TypeBackspace
            Next
            blnExitSub = False
          End If
          Exit Do
        ElseIf s Like vbTab Then
          blnExitSub = False
          For i = 1 To n
            Selection.TypeBackspace
          Next
          Exit Do
        Else
          For i = 1 To n
            Selection.MoveLeft Unit:=wdCharacter, Count:=1
          Next
          Exit Do
        End If
      Loop
    End If
    If blnExitSub Then
      Exit Sub
    End If
    Do
      s = Selection.Characters(1)
      Select Case s
        Case " ", VBA.ChrW(160), vbTab, "-", VBA.Chr(30), VBA.ChrW(8210), VBA.ChrW(8211), VBA.ChrW(8212), VBA.ChrW(8722)
          Selection.Delete Unit:=wdCharacter, Count:=1
          blnExitSub = True
        Case Else
          Exit Do
      End Select
    Loop
  End If
End Sub
Sub RemoveTrashH()
  Dim R As Range
  Dim r2 As Range
  Dim s As String
  Dim i As Long
  Dim n As Long
  Dim blnSpace As Boolean
  Dim blnExitSub As Boolean
  Dim varRemove
  Call MemoryRemoveTrash(True, varRemove)
  If varRemove = "Remove" Then
    Set R = Selection.Range
    Set r2 = Selection.Paragraphs(1).Range
    If r2.End - r2.Start > 2 Then
      r2.Select
      With r2.Find
        .ClearFormatting
        .Execute "^0032{2;}", , , True, , , , 0, , "^0032", 2
        .Execute "^0032^p", , , False, , , , 0, , "^p", 2
        .Execute "^0032^s", , , True, , , , 0, , "^s", 2
        .Execute "^s^0032", , , True, , , , 0, , "^s", 2
      End With
    End If
    R.Select
    Do
      s = Selection.Characters(1)
      Select Case s
        Case " ", VBA.ChrW(160), vbTab
          Selection.Delete Unit:=wdCharacter, Count:=1
        Case Else
          Exit Do
      End Select
    Loop
    Do
      s = Selection.Characters(1)
      Select Case s
        Case " ", VBA.ChrW(160), vbTab, "-", VBA.Chr(30), VBA.ChrW(8210), VBA.ChrW(8211), VBA.ChrW(8212), VBA.ChrW(8722)
          Selection.Delete Unit:=wdCharacter, Count:=1
          blnExitSub = True
        Case Else
          Exit Do
      End Select
    Loop
    If blnExitSub Then
      Exit Sub
    End If
    Selection.MoveRight Unit:=wdCharacter, Count:=4, Extend:=wdExtend
    s = Selection.Text
    If s Like "[А-ЯЁA-Z].[А-ЯЁA-Z]." _
    Or s Like "[А-ЯЁA-Z].[А-ЯЁA-Z][^s ]" _
    Or s Like "[А-ЯЁA-Z].[^s ][А-ЯЁA-Z]" Then 'неразрывный пробел учитываем на всякий случай
      Selection.Collapse
      Exit Sub
    End If
    Selection.Collapse
    If Selection.Characters(1) Like "[А-ЯA-Z]" Then
      Selection.MoveRight Unit:=wdCharacter, Count:=1
      If Selection.Characters(1) = "." Then
        Selection.MoveRight Unit:=wdCharacter, Count:=1
        Selection.TypeBackspace
        Selection.TypeBackspace
      End If
    End If
    Do
      s = Selection.Characters(1)
      If s Like "[0123456789.]" Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      Else
        Exit Do
      End If
    Loop
    Do
      s = Selection.Characters(1)
      Select Case s
        Case " ", VBA.ChrW(160), vbTab, "-", VBA.Chr(30), VBA.ChrW(8210), VBA.ChrW(8211), VBA.ChrW(8212), VBA.ChrW(8722)
          Selection.Delete Unit:=wdCharacter, Count:=1
        Case Else
          Exit Do
      End Select
    Loop
  End If
End Sub
Sub RemoveTrashP()
Dim R As Range, r2 As Range
Dim P As Paragraph
Dim s As String
Dim varRemove
  Call MemoryRemoveTrash(True, varRemove)
  If varRemove = "Remove" Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    For Each P In R.Paragraphs
      P.Range.Select
      Selection.StartOf Unit:=wdParagraph
      Do
        s = Selection.Characters(1)
        If s Like " " _
        Or s Like " " _
        Or s Like vbTab Then
          Selection.Delete Unit:=wdCharacter, Count:=1
        Else
          Exit Do
        End If
      Loop
      Set r2 = Selection.Paragraphs(1).Range
      If r2.End - r2.Start > 1 Then
        r2.Select
        With r2.Find
          .ClearFormatting
          .Execute "^0032{2;}", , , True, , , , 0, , "^0032", 2
          .Execute "^0032^p", , , False, , , , 0, , "^p", 2
          .Execute "^0032^s", , , True, , , , 0, , "^s", 2
        End With
      End If
    Next P
    R.Select
  End If
End Sub
Sub RemoveTrashPE()
Dim R As Range, r2 As Range
Dim P As Paragraph
Dim s As String
Dim varRemove
  Call MemoryRemoveTrash(True, varRemove)
  If varRemove = "Remove" Then
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    For Each P In R.Paragraphs
      P.Range.Select
      Selection.StartOf Unit:=wdParagraph
      Do
        s = Selection.Characters(1)
        If s Like " " _
        Or s Like " " _
        Or s Like vbTab Then
          Selection.Delete Unit:=wdCharacter, Count:=1
        Else
          Exit Do
        End If
      Loop
      Set r2 = Selection.Paragraphs(1).Range
      If r2.End - r2.Start > 1 Then
        r2.Select
        With r2.Find
          .ClearFormatting
          .Execute "^0032{2;}", , , True, , , , 0, , "^0032", 2
          .Execute "^0032^p", , , False, , , , 0, , "^p", 2
          .Execute "^0032^s", , , True, , , , 0, , "^s", 2
          .Execute "^t", , , False, , , , 0, , "", 2
        End With
      End If
    Next P
    R.Select
  End If
End Sub
Public Sub InsertField(s As String, Optional B)
  Selection.Collapse wdCollapseEnd
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
    Text:=s, PreserveFormatting:=False
  Selection.Paragraphs(1).Range.Fields.Update
  If Not IsMissing(B) Then
    Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    If B = True Then
      Selection.Font.Bold = True
    Else
      Selection.Font.Bold = False
    End If
    Selection.MoveRight Unit:=wdCharacter, Count:=1
  End If
End Sub
Public Sub MsgBoxFieldCode()
  Dim s As String
  If Selection.Range.End = Selection.Range.Start Then
    Selection.Extend
    Selection.Extend
    If Selection.Range.Fields.Count > 0 Then
      s = Selection.Fields(1).Code.Text
    Else
      MsgBox "Поле не обнаружено!"
      Selection.Collapse
      Exit Sub
    End If
  Else
    If Selection.Range.Fields.Count > 0 Then
      s = Selection.Fields(1).Code.Text
    Else
      MsgBox "Поле не обнаружено!"
      Exit Sub
    End If
  End If
  s = Replace(s, VBA.ChrW(19), "{")
  s = Replace(s, VBA.ChrW(21), "}")
  s = VBA.Trim(s)
  MsgBox s
End Sub
Public Sub ReadField()
  Dim s As String
  If Selection.Range.End = Selection.Range.Start Then
    Selection.Extend
    Selection.Extend
    If Selection.Range.Fields.Count > 0 Then
      s = Selection.Fields(1).Code.Text
    Else
      frmInsertFieldDialog.txtCustomField = "Поле не обнаружено!"
      Selection.Collapse
      Exit Sub
    End If
  Else
    If Selection.Range.Fields.Count > 0 Then
      s = Selection.Fields(1).Code.Text
    Else
      frmInsertFieldDialog.txtCustomField = "Поле не обнаружено!"
      Exit Sub
    End If
  End If
  s = Replace(s, VBA.ChrW(19), "{")
  s = Replace(s, VBA.ChrW(21), "}")
  s = VBA.Trim(s)
  frmInsertFieldDialog.txtCustomField = "{ " & s & " }"
End Sub
Public Sub MsgBoxCellCoordinates()
  MsgBox "Строка:    " & Selection.Information(wdEndOfRangeRowNumber) & vbCrLf _
    & "Cтолбец:  " & Selection.Information(wdEndOfRangeColumnNumber)
End Sub
Public Sub DeleteInsertField(s As String, Optional B, Optional blnHidden As Boolean)
  If s = "" Then Exit Sub
  If Selection.Range.Start = Selection.Range.End Then
    Selection.Collapse
  Else
    Selection.Delete
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:=s
  Selection.Fields.Update
  With Selection
    If ActiveWindow.View.ShowFieldCodes = True Then
      .MoveRight Unit:=wdCharacter, Count:=2
      .MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Else
      .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    End If
  End With
  If Not IsMissing(B) Then
    If B = True Then
      Selection.Font.Bold = True
    Else
      Selection.Font.Bold = False
    End If
  End If
  If blnHidden Then
    Selection.Style = ActiveDocument.Styles("bwt_HideList")
  End If
  Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub
Sub InsertFieldResetFont(s As String)
  Selection.Collapse
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:=s
  Selection.Fields.Update
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.Font.Reset
  Selection.Range.HighlightColorIndex = wdNoHighlight
  Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub
Function MemoryInsertFieldDialogXY(blnRead As Boolean, _
     ByRef varFormLeftPosition, ByRef varFormTopPosition) As Boolean
Static V1, V2
  MemoryInsertFieldDialogXY = True
  If blnRead Then
    If IsEmpty(V1) Then MemoryInsertFieldDialogXY = False Else varFormLeftPosition = V1
    If IsEmpty(V2) Then MemoryInsertFieldDialogXY = False Else varFormTopPosition = V2
  Else
    If IsEmpty(varFormLeftPosition) Then MemoryInsertFieldDialogXY = False Else V1 = varFormLeftPosition
    If IsEmpty(varFormTopPosition) Then MemoryInsertFieldDialogXY = False Else V2 = varFormTopPosition
  End If
End Function
Sub TestHyperlink()
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  Debug.Print rngR.Hyperlinks.Count
End Sub
Sub ProcessActiveDocHyperlinks()
  Call DefineRefDialogVariables
  Dim vDeleteAppendixStatusFromTOC As Variant
  Call DefineWordVariable(True, wv_DeleteAppendixStatusFromTOC, g_blnDefaultDeleteAppendixStatusFromTOC, vDeleteAppendixStatusFromTOC)
  If vDeleteAppendixStatusFromTOC = "-1" Then vDeleteAppendixStatusFromTOC = True
  Call DefineOptionVariables
  Dim vUseListnumH1 As Variant
  Call DefineWordVariable(True, wv_UseListnumH1, g_blnDefaultUseListnumH1, vUseListnumH1)
  Dim blnNoListnum As Boolean
  If vUseListnumH1 = "True" Then
    blnNoListnum = False
  Else
    blnNoListnum = True
  End If
  Dim h As Hyperlink
  Dim sTextToDisplay As String
  Dim sStyle As String
  Dim sBookmark As String
  Dim L As Integer
  Dim blnNumberFullContext As Boolean
  For Each h In ActiveDocument.Hyperlinks
    sStyle = h.Range.Style
    Select Case sStyle
      Case g_strStyleBwtTOC1, g_strStyleBwtTOC2, g_strStyleBwtTOC3, g_strStyleBwtTOC4, g_strStyleBwtTOC5, g_strStyleBwtTOCA1ru, g_strStyleBwtTOCA1en
        With h.Range.Fields(1)
          sBookmark = fncGetBookmark(h.Range.Fields(1).Code.Text)
          sTextToDisplay = h.TextToDisplay
          sTextToDisplay = VBA.Trim(sTextToDisplay)
          L = Len(sTextToDisplay)
          If VBA.Left(sTextToDisplay, 1) Like "[0-9]" Then
            If sTextToDisplay Like "*[А-ЯЁа-яёA-Za-z]*" Then
              blnNumberFullContext = False
            Else
              blnNumberFullContext = True
            End If
          ElseIf VBA.Left(sTextToDisplay, 2) Like "[А-ЯA-Z]." Then
            If VBA.Right(sTextToDisplay, L - 2) Like "*[А-ЯЁа-яёA-Za-z]*" Then
              blnNumberFullContext = False
            Else
              blnNumberFullContext = True
            End If
          End If
          If (VBA.UCase(sTextToDisplay) Like "ПРИЛОЖЕНИЕ*" And L < 14) _
          Or (VBA.UCase(sTextToDisplay) Like "APPENDIX*" And L < 12) _
          Or blnNumberFullContext = True Then
            .Code.Text = " REF " & sBookmark & " \w \h "
          Else
            .Code.Text = " REF " & sBookmark & " \h "
          End If
          .Update
          sTextToDisplay = .result
          If VBA.Left(sTextToDisplay, 1) = VBA.Chr(11) Then
            sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), "", 1, 1)
          End If
          .Code.Text = " HYPERLINK \l """ & sBookmark & """ "
          .Update
        End With
        If vDeleteAppendixStatusFromTOC = True Then
          sTextToDisplay = fncGetTextToDisplay(sTextToDisplay, blnNoListnum)
        Else
          sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), " ")
          sTextToDisplay = Replace(sTextToDisplay, "ПРИЛОЖЕНИЕ", "Приложение", 1, 1)
          sTextToDisplay = Replace(sTextToDisplay, "APPENDIX", "Appendix", 1, 1)
        End If
        h.TextToDisplay = sTextToDisplay
    End Select
  Next
End Sub
Sub UpdateFieldsOnStyles(sStyleName As String)
  Dim Par As Paragraph
  Dim F As Field
  For Each Par In ActiveDocument.Paragraphs
    If Par.Style = sStyleName Then
      Par.Range.Select
      Selection.Fields.Update
    End If
  Next Par
End Sub
Sub UpdateRefHyperlinkOnStyles(sStyleName As String)
  Dim Par As Paragraph
  Dim F As Field
  Dim sBookmark As String
  Dim sTextToDisplay As String
  Dim rngR As Range
  Dim h As Hyperlink
  For Each Par In ActiveDocument.Paragraphs
    If Par.Style = sStyleName Then
      For Each F In Par.Range.Fields
        If F.Type = wdFieldHyperlink Then
          sBookmark = fncGetBookmark(F.Code.Text)
          F.Code.Text = " REF " & sBookmark & " \h "
          F.Update
          sTextToDisplay = F.result
          F.Code.Text = " HYPERLINK \l """ & sBookmark & """ "
          F.Update
          sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), " ")
          Par.Range.Hyperlinks(1).TextToDisplay = sTextToDisplay
        End If
        Par.Range.Fields.Update
      Next F
    End If
  Next Par
End Sub
Sub UpdateBwtTOC()
  Dim rngR As Range
  Set rngR = Selection.Range
    Dim lngVerticalScroll
    Dim k As Long
    Dim nk As Long
    k = 0
    nk = 0
    lngVerticalScroll = ActiveWindow.VerticalPercentScrolled
    If lngVerticalScroll < 100 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
          nk = k
          Exit Do
        End If
      Loop
    ElseIf lngVerticalScroll = 100 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=-1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Or k >= 9999 Then
          nk = k
          Exit Do
        End If
      Loop
    End If
    ActiveWindow.VerticalPercentScrolled = 100
  Call DefineStylesP
  Call ExtendBookmarksForBwtTOC(g_strStyleBwtTOC1)
  Call ExtendBookmarksForBwtTOC(g_strStyleBwtTOC2)
  Call ExtendBookmarksForBwtTOC(g_strStyleBwtTOC3)
  Call ExtendBookmarksForBwtTOC(g_strStyleBwtTOC4)
  Call ExtendBookmarksForBwtTOC(g_strStyleBwtTOC5)
  Call ExtendBookmarksForBwtTOC(g_strStyleBwtTOCA1ru)
  Call ExtendBookmarksForBwtTOC(g_strStyleBwtTOCA1en)
  Call ProcessActiveDocHyperlinks
  Call UpdateFieldsOnStyles(g_strStyleBwtTOC1)
  Call UpdateFieldsOnStyles(g_strStyleBwtTOC2)
  Call UpdateFieldsOnStyles(g_strStyleBwtTOC3)
  Call UpdateFieldsOnStyles(g_strStyleBwtTOC4)
  Call UpdateFieldsOnStyles(g_strStyleBwtTOC5)
  Call UpdateFieldsOnStyles(g_strStyleBwtTOCA1ru)
  Call UpdateFieldsOnStyles(g_strStyleBwtTOCA1en)
  rngR.Select
    ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
    ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
    k = 0
    If lngVerticalScroll < 100 And nk < 9999 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
          ActiveWindow.ActivePane.SmallScroll Down:=-nk
          Exit Do
        End If
      Loop
    ElseIf lngVerticalScroll = 100 And nk < 9999 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=-1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Then
          ActiveWindow.ActivePane.SmallScroll Down:=nk
          Exit Do
        End If
      Loop
    End If
End Sub
Sub ExtendBookmarksForBwtTOC(sStyleName As String)
  Dim Par As Paragraph
  Dim F As Field
  Dim sB As String
  Dim rngR As Range
  For Each Par In ActiveDocument.Paragraphs
    If Par.Style = sStyleName Then
      For Each F In Par.Range.Fields
        sB = F.Code.Text
        sB = fncGetBookmark(sB)
        If ActiveDocument.Bookmarks.Exists(sB) = True Then
          Set rngR = ActiveDocument.Bookmarks(sB).Range.Paragraphs(1).Range
          Set rngR = ActiveDocument.Range(Start:=rngR.Start, End:=rngR.End - 1)
          If ActiveDocument.Bookmarks.Exists(sB) Then
            ActiveDocument.Bookmarks(sB).Delete
          End If
          ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sB
        End If
      Next F
    End If
  Next Par
End Sub
Sub DefineMatrixSettingsPath(strFileName As String, sPath)
Dim s(7, 0 To 3) As String
  s(1, 0) = VBA.Environ("appdata")
  s(2, 0) = "\"
  s(3, 0) = "Microsoft\Word\STARTUP\"
  s(4, 0) = ""
  s(5, 0) = "BWT\"
  s(6, 0) = strFileName
  s(7, 0) = ".txt"
  s(1, 1) = VBA.Environ("systemdrive")
  s(2, 1) = "\"
  s(3, 1) = ""
  s(4, 1) = ""
  s(5, 1) = "BWT\"
  s(6, 1) = strFileName
  s(7, 1) = ".txt"
  s(1, 2) = VBA.Environ("systemdrive")
  s(2, 2) = "\Users\"
  s(3, 2) = VBA.Environ("username")
  s(4, 2) = "\Documents\"
  s(5, 2) = "BWT\"
  s(6, 2) = strFileName
  s(7, 2) = ".txt"
  s(1, 3) = VBA.Environ("systemdrive")
  s(2, 3) = "\Documents and Settings\"
  s(3, 3) = VBA.Environ("username")
  s(4, 3) = "\Мои документы\"
  s(5, 3) = "BWT\"
  s(6, 3) = strFileName
  s(7, 3) = ".txt"
  sPath(1, 0) = s(1, 0) & s(2, 0) & s(3, 0) & s(4, 0) & s(5, 0) & s(6, 0) & s(7, 0)
  sPath(1, 1) = s(1, 1) & s(2, 1) & s(3, 1) & s(4, 1) & s(5, 1) & s(6, 1) & s(7, 1)
  sPath(1, 2) = s(1, 2) & s(2, 2) & s(3, 2) & s(4, 2) & s(5, 2) & s(6, 2) & s(7, 2)
  sPath(1, 3) = s(1, 3) & s(2, 3) & s(3, 3) & s(4, 3) & s(5, 3) & s(6, 3) & s(7, 3)
End Sub
Function fncGetErrorWord() As String
  fncGetErrorWord = "Ошибка!"
  Dim n As Integer
  n = 1
  Dim ss As String
  Dim i As Integer
  Dim j As Integer
  Dim sPath(1, 0 To 3) As String
  Dim blnError As Boolean
  Dim x1 As Integer, x2 As Integer
  Call DefineMatrixSettingsPath("settings", sPath)
  For i = 0 To 3
    On Error Resume Next
    Open sPath(1, i) For Input As #n
    If Err.Number = 0 Then
      On Error GoTo 0
      Do While Not EOF(n)
        Line Input #n, ss
        If ss Like "error_word*" Then
          fncGetErrorWord = ""
          x1 = InStr(ss, "=") + 1
          x2 = InStr(ss, "!")
          For j = x1 To x2
            fncGetErrorWord = fncGetErrorWord & VBA.Mid(ss, j, 1)
          Next
        End If
      Loop
      Close #n
      Exit Function
    Else
      Err.Number = 0
    End If
  Next i
End Function
Sub TestChangeScreenWidth()
  Call ChangeScreenWidth(0)
End Sub
Public Sub ChangeScreenWidth(iScreenWidth As Integer)
Dim sFileContent As String
Dim n As Integer
Dim ss As String
  n = 1
Dim i As Integer
Dim j As Integer
Dim sPath(1, 0 To 3) As String
Dim blnError As Boolean
Dim x1 As Integer, x2 As Integer
  Call DefineMatrixSettingsPath("settings", sPath)
  For i = 0 To 3
    On Error Resume Next
    Open sPath(1, i) For Input As #n
    If Err.Number = 0 Then
      On Error GoTo 0
      sFileContent = VBA.Input(LOF(n), n)
      Close #n
      sFileContent = Replace(sFileContent, "screenwidth=0", "screenwidth=" & iScreenWidth)
      sFileContent = Replace(sFileContent, "screenwidth=1", "screenwidth=" & iScreenWidth)
      sFileContent = Replace(sFileContent, "screenwidth=2", "screenwidth=" & iScreenWidth)
      sFileContent = Replace(sFileContent, "screenwidth=3", "screenwidth=" & iScreenWidth)
      Open sPath(1, i) For Output As #n
      Print #n, sFileContent
      Close n
      Exit Sub
    Else
      Err.Number = 0
    End If
  Next i
End Sub
Public Sub ChangeFunctions(iEnableFunctions As Integer)
Dim sFileContent As String
Dim n As Integer
Dim ss As String
  n = 1
Dim i As Integer
Dim j As Integer
Dim sPath(1, 0 To 3) As String
Dim blnError As Boolean
Dim x1 As Integer, x2 As Integer
  Call DefineMatrixSettingsPath("settings", sPath)
  For i = 0 To 3
    On Error Resume Next
    Open sPath(1, i) For Input As #n
    If Err.Number = 0 Then
      On Error GoTo 0
      sFileContent = VBA.Input(LOF(n), n)
      Close #n
      sFileContent = Replace(sFileContent, "functions=0", "functions=" & iEnableFunctions)
      sFileContent = Replace(sFileContent, "functions=1", "functions=" & iEnableFunctions)
      Open sPath(1, i) For Output As #n
      Print #n, sFileContent
      Close n
      Exit Sub
    Else
      Err.Number = 0
    End If
  Next i
End Sub
Public Sub GetFullUpdateMode(blnFullUpdate As Boolean)
blnFullUpdate = True
Dim n As Integer
Dim ss As String
  n = 1
Dim i As Integer
Dim j As Integer
Dim sPath(1, 0 To 3) As String
Dim blnError As Boolean
  Call DefineMatrixSettingsPath("settings", sPath)
  For i = 0 To 3
    On Error Resume Next
    Open sPath(1, i) For Input As #n
    If Err.Number = 0 Then
      On Error GoTo 0
      Do While Not EOF(n)
        Line Input #n, ss
        If ss Like "fullupdate=0*" Then
          blnFullUpdate = False
          Exit Do
        End If
      Loop
      Close #n
      Exit Sub
    Else
      Err.Number = 0
    End If
  Next i
End Sub
Public Sub GetNumberOfGroups(iScreenWidth As Integer)
Dim n As Integer
Dim ss As String
Dim i As Integer
Dim j As Integer
Dim sPath(1, 0 To 3) As String
Dim blnError As Boolean
  iScreenWidth = 0
  n = 1
  Call DefineMatrixSettingsPath("settings", sPath)
  For i = 0 To 3
    On Error Resume Next
    Open sPath(1, i) For Input As #n
    If Err.Number = 0 Then
      On Error GoTo 0
      Do While Not EOF(n)
        Line Input #n, ss
        If ss Like "screenwidth=1*" Then iScreenWidth = 1
        If ss Like "screenwidth=2*" Then iScreenWidth = 2
        If ss Like "screenwidth=3*" Then iScreenWidth = 3
      Loop
      Close #n
      Exit Sub
    Else
      Err.Number = 0
    End If
  Next i
End Sub
Public Function fncFunctions() As Boolean
Dim n As Integer
Dim ss As String
Dim i As Integer
Dim j As Integer
Dim sPath(1, 0 To 3) As String
Dim blnError As Boolean
  fncFunctions = False
  n = 1
  Call DefineMatrixSettingsPath("settings", sPath)
  For i = 0 To 3
    On Error Resume Next
    Open sPath(1, i) For Input As #n
    If Err.Number = 0 Then
      On Error GoTo 0
      Do While Not EOF(n)
        Line Input #n, ss
        If ss Like "functions=1*" Then fncFunctions = True
      Loop
      Close #n
      Exit Function
    Else
      Err.Number = 0
    End If
  Next i
End Function
Public Sub UpdateParagraphStyles( _
  strStyleName1 As String, _
  strStyleName2 As String, _
  Optional blnDirectFormatting, _
  Optional sStyleName)
Dim nSpaceBefore As Single
Dim blnPageBreakBefore As Boolean
Dim Par As Paragraph
  For Each Par In ActiveDocument.Paragraphs
    If Par.Style = strStyleName1 Then
      nSpaceBefore = Par.SpaceBefore
      blnPageBreakBefore = Par.PageBreakBefore
      Par.Style = strStyleName2
      With ActiveDocument.Styles(strStyleName2).ParagraphFormat
        If .SpaceBefore <> nSpaceBefore Then Par.SpaceBefore = nSpaceBefore
        If .PageBreakBefore <> blnPageBreakBefore Then Par.PageBreakBefore = blnPageBreakBefore
      End With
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
Public Sub UpdateHeadingStyles()
Dim s As String
  s = frmBwtOptionDialog.cmdUpdateStyles.Caption
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "0%"
  frmBwtOptionDialog.Repaint
  Call DefineStylesP
Dim blnDirectFormatting As Boolean
  If frmBwtOptionDialog.chkUseListnumH1 = False And frmBwtOptionDialog.chkDirectFormatting = True Then
    blnDirectFormatting = True
  End If
  Call UpdateParagraphStyles(g_strStyleHeading1, g_strStyleHeading1, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHeading2, g_strStyleHeading2, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHeading3, g_strStyleHeading3, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHeading4, g_strStyleHeading4, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHeading5, g_strStyleHeading5, blnDirectFormatting, g_strStyleBT)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "10%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleHI1, g_strStyleHI1)
  Call UpdateParagraphStyles(g_strStyleHI2, g_strStyleHI2)
  Call UpdateParagraphStyles(g_strStyleHI3, g_strStyleHI3)
  Call UpdateParagraphStyles(g_strStyleHI4, g_strStyleHI4)
  Call UpdateParagraphStyles(g_strStyleHI5, g_strStyleHI5)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "20%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleHIS1, g_strStyleHIS1)
  Call UpdateParagraphStyles(g_strStyleHIS2, g_strStyleHIS2)
  Call UpdateParagraphStyles(g_strStyleHIS3, g_strStyleHIS3)
  Call UpdateParagraphStyles(g_strStyleHIS4, g_strStyleHIS4)
  Call UpdateParagraphStyles(g_strStyleHIS5, g_strStyleHIS5)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "30%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleHISA1, g_strStyleHISA1, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHISA2, g_strStyleHISA2, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHISA3, g_strStyleHISA3, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHISA4, g_strStyleHISA4, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleHISA5, g_strStyleHISA5, blnDirectFormatting, g_strStyleBT)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "40%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleAppendixHeading1, g_strStyleAppendixHeading1, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAppendixHeading2, g_strStyleAppendixHeading2, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAppendixHeading3, g_strStyleAppendixHeading3, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAppendixHeading4, g_strStyleAppendixHeading4, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAppendixHeading5, g_strStyleAppendixHeading5, blnDirectFormatting, g_strStyleBT)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "50%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleAHI1, g_strStyleAHI1)
  Call UpdateParagraphStyles(g_strStyleAHI2, g_strStyleAHI2)
  Call UpdateParagraphStyles(g_strStyleAHI3, g_strStyleAHI3)
  Call UpdateParagraphStyles(g_strStyleAHI4, g_strStyleAHI4)
  Call UpdateParagraphStyles(g_strStyleAHI5, g_strStyleAHI5)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "60%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleAHIS1, g_strStyleAHIS1)
  Call UpdateParagraphStyles(g_strStyleAHIS2, g_strStyleAHIS2)
  Call UpdateParagraphStyles(g_strStyleAHIS3, g_strStyleAHIS3)
  Call UpdateParagraphStyles(g_strStyleAHIS4, g_strStyleAHIS4)
  Call UpdateParagraphStyles(g_strStyleAHIS5, g_strStyleAHIS5)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "70%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleAHISA1, g_strStyleAHISA1, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAHISA2, g_strStyleAHISA2, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAHISA3, g_strStyleAHISA3, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAHISA4, g_strStyleAHISA4, blnDirectFormatting, g_strStyleBT)
  Call UpdateParagraphStyles(g_strStyleAHISA5, g_strStyleAHISA5, blnDirectFormatting, g_strStyleBT)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "80%"
  frmBwtOptionDialog.Repaint
  Call UpdateParagraphStyles(g_strStyleL1Bullet7, g_strStyleL1Bullet7)
  Call UpdateParagraphStyles(g_strStyleL1Bullet8, g_strStyleL1Bullet8)
  Call UpdateParagraphStyles(g_strStyleL1Bullet9, g_strStyleL1Bullet9)
  Call UpdateParagraphStyles(g_strStyleBibliography, g_strStyleBibliography)
  Call UpdateParagraphStyles(g_strStyleBibliographyAH, g_strStyleBibliographyAH)
  Call UpdateParagraphStyles(g_strStyleBibliographyAlt, g_strStyleBibliographyAlt)
  Call UpdateParagraphStyles(g_strStyleBibliographyAHAlt, g_strStyleBibliographyAHAlt)
  frmBwtOptionDialog.cmdUpdateStyles.Caption = "90%"
  frmBwtOptionDialog.Repaint
  frmBwtOptionDialog.cmdUpdateStyles.Caption = s
End Sub
Public Sub RepairBookmarksForListnumParagraphs()
  Application.ScreenUpdating = False
  Dim rngR As Range
  Set rngR = ActiveDocument.Range
  Dim F As Field
  Dim F2 As Field
  Dim sBookmark As String
  Dim rngBookmark As Range
  Dim lngS As Long
  Dim lngE As Long
  For Each F In rngR.Fields
    If F.Type = wdFieldRef Then
      If F.Code Like "*_Ref* \n \h \t *" Then
        sBookmark = fncGetBookmark(F.Code)
        If ActiveDocument.Bookmarks.Exists(sBookmark) Then
          Set rngBookmark = ActiveDocument.Bookmarks(sBookmark).Range
          lngS = rngBookmark.Paragraphs(1).Range.Start
          For Each F2 In rngBookmark.Paragraphs(1).Range.Fields
            If F2.Type = wdFieldTOC Then
              lngS = F2.result.End + 1
              Exit For
            End If
          Next
          lngE = rngBookmark.Paragraphs(rngBookmark.Paragraphs.Count).Range.End - 1
          Set rngBookmark = ActiveDocument.Range(lngS, lngE)
          ActiveDocument.Bookmarks.Add Range:=rngBookmark, Name:=sBookmark
        End If
      End If
    End If
  Next F
  Application.ScreenUpdating = True
End Sub
Public Sub RepairBookmarksForListnumParagraphs_Old()
  Application.ScreenUpdating = False
  Dim i As Long
  Dim R As Range
  Dim rInitial As Range
  Dim rTemp As Range
  Dim strBookmarkName As String
  ActiveWindow.View.ShowFieldCodes = False
  Set rInitial = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  If Selection.Range.End - Selection.Range.Start < 2 Then
    Selection.WholeStory
  End If
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  With R
    For i = .Fields.Count To 1 Step -1
      With .Fields(i)
        If .Type = wdFieldRef Then
          R.Fields(i).Select
          .Update
          Selection.Fields.ToggleShowCodes
          Selection.Find.ClearFormatting
          With Selection.Find
            .Text = "\n \h \t  \* MERGEFORMAT"
            .Replacement.Text = ""
            .Forward = True
            .Format = False
            .MatchCase = True
            .MatchWholeWord = False
            .MatchAllWordForms = False
            .MatchSoundsLike = False
            .MatchWildcards = False
            .Wrap = wdFindStop
          End With
          If Selection.Find.Execute Then
            R.Fields(i).Select
            Selection.Find.ClearFormatting
            With Selection.Find
              .Text = "_Ref* "
              .Replacement.Text = ""
              .Forward = True
              .Wrap = wdFindStop
              .Format = False
              .MatchCase = True
              .MatchWholeWord = False
              .MatchAllWordForms = False
              .MatchSoundsLike = False
              .MatchWildcards = True
            End With
            If Selection.Find.Execute Then
              Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
              strBookmarkName = Selection.Text
              Dim rngBkMk As Range
              On Error Resume Next
              Set rngBkMk = ActiveDocument.Bookmarks(strBookmarkName).Range
              If Err.Number = 0 Then
                On Error GoTo 0
                Set rngBkMk = rngBkMk.Paragraphs(1).Range
                Set rngBkMk = ActiveDocument.Range(Start:=rngBkMk.Start, End:=rngBkMk.End - 1)
                If ActiveDocument.Bookmarks.Exists(strBookmarkName) Then
                  ActiveDocument.Bookmarks(strBookmarkName).Delete
                End If
                ActiveDocument.Bookmarks.Add Range:=rngBkMk, Name:=strBookmarkName
              Else
                On Error GoTo 0
                Err.Number = 0
              End If
            End If
          End If
          .Update
        End If
      End With
    Next
  End With
  Call ClearFindDialog
  rInitial.Select
  Application.ScreenUpdating = True
End Sub
Public Sub UpdateFieldsInShapes()
Dim R As Range
Dim shp As Shape
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  For Each shp In ActiveDocument.Shapes
    shp.Select
    Selection.Fields.Update
  Next
  R.Select
End Sub
Public Sub UpdateFieldsInSelection()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Selection.WholeStory
  Selection.Fields.Update
  R.Select
End Sub
Public Sub UpdateFieldsInSelectionAndShapes()
Dim R As Range
Dim shp As Shape
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Selection.WholeStory
  Selection.Fields.Update
  For Each shp In ActiveDocument.Shapes
    shp.Select
    Selection.Fields.Update
  Next
  R.Select
End Sub
Sub DeleteRefBookmarks()
Dim stBookmark As Bookmark
  ActiveDocument.Bookmarks.ShowHidden = True
  If ActiveDocument.Bookmarks.Count >= 1 Then
    For Each stBookmark In ActiveDocument.Bookmarks
      If VBA.Left(stBookmark, 4) = "_Ref" Then
        stBookmark.Delete
      End If
    Next stBookmark
  End If
End Sub
Sub DeleteHltBookmarks()
Dim stBookmark As Bookmark
  ActiveDocument.Bookmarks.ShowHidden = True
  If ActiveDocument.Bookmarks.Count >= 1 Then
    For Each stBookmark In ActiveDocument.Bookmarks
      If VBA.Left(stBookmark, 4) = "_Hlt" Then
        stBookmark.Delete
      End If
    Next stBookmark
  End If
End Sub
Sub UpdateFieldsPrintPreview()
  PrintPreview = True
  PrintPreview = False
End Sub
Sub UpdatePageRefFields()
  Dim F As Field
  For Each F In ActiveDocument.StoryRanges(wdMainTextStory).Fields
    If F.Type = wdFieldPageRef Then
      F.Update
    End If
  Next
End Sub
Public Sub UpdateAllFieldsOnSteroidsMini()
  ActiveDocument.StoryRanges(wdMainTextStory).Fields.Update
End Sub
Public Sub UpdateSeqRefFields()
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      For Each F In rngStory.Fields
        If F.Type = wdFieldSequence Then
          F.Update
        End If
      Next
      For Each F In rngStory.Fields
        If F.Type = wdFieldRef Then
          F.Update
        End If
      Next
      Select Case rngStory.StoryType
      Case 6, 7, 8, 9, 10, 11
        If rngStory.ShapeRange.Count > 0 Then
          For Each oShp In rngStory.ShapeRange
            If oShp.TextFrame.HasText Then
              For Each F In oShp.TextFrame.TextRange.Fields
                If F.Type = wdFieldRef Then
                  F.Update
                End If
              Next
            End If
          Next
        End If
      Case Else
      End Select
      On Error GoTo 0
      Set rngStory = rngStory.NextStoryRange
    Loop Until rngStory Is Nothing
  Next
End Sub
Public Sub UpdateFields2020(Optional blnUpdateFieldsPP)
  Call DefineOptionVariables
  If IsMissing(blnUpdateFieldsPP) Then
    Call DefineWordVariable(True, wv_UpdateFieldsPP, g_blnDefaultUpdateFieldsPP, blnUpdateFieldsPP)
  End If
  Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    Dim lngVerticalScroll
    Dim k As Long
    Dim nk As Long
    k = 0
    nk = 0
    lngVerticalScroll = ActiveWindow.VerticalPercentScrolled
    If lngVerticalScroll < 100 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
          nk = k
          Exit Do
        End If
      Loop
    ElseIf lngVerticalScroll = 100 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=-1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Or k >= 9999 Then
          nk = k
          Exit Do
        End If
      Loop
    End If
    ActiveWindow.VerticalPercentScrolled = 100
  If blnUpdateFieldsPP = True Then
    PrintPreview = True
    PrintPreview = False
  Else
    Dim rngStory As Word.Range
    Dim lngJunk As Long
    Dim oShp As Shape
    Dim F As Field
    lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
    For Each rngStory In ActiveDocument.StoryRanges
      Do
        On Error Resume Next
        rngStory.Fields.Update
        Select Case rngStory.StoryType
          Case 6, 7, 8, 9, 10, 11
            If rngStory.ShapeRange.Count > 0 Then
              For Each oShp In rngStory.ShapeRange
                If oShp.TextFrame.HasText Then
                  oShp.TextFrame.TextRange.Fields.Update
                End If
              Next
            End If
          Case Else
        End Select
        On Error GoTo 0
        Set rngStory = rngStory.NextStoryRange
      Loop Until rngStory Is Nothing
    Next
  End If
    R.Select
    ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
    ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
    k = 0
    If lngVerticalScroll < 100 And nk < 9999 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
          ActiveWindow.ActivePane.SmallScroll Down:=-nk
          Exit Do
        End If
      Loop
    ElseIf lngVerticalScroll = 100 And nk < 9999 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=-1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Then
          ActiveWindow.ActivePane.SmallScroll Down:=nk
          Exit Do
        End If
      Loop
    End If
End Sub
Public Sub UpdateTOC2020()
  Dim oTOC As TableOfContents
  Dim oTOA As TableOfAuthorities
  Dim oTOF As TableOfFigures
  On Error Resume Next
  With ActiveDocument
    For Each oTOC In .TablesOfContents
      oTOC.Update
    Next
    For Each oTOF In .TablesOfFigures
      oTOF.Update
    Next
    For Each oTOA In .TablesOfAuthorities
      oTOA.Update
    Next
  End With
  With ActiveDocument
    For Each oTOC In .TablesOfContents
      oTOC.UpdatePageNumbers
    Next
    For Each oTOF In .TablesOfFigures
      oTOF.UpdatePageNumbers
    Next
  End With
End Sub
Public Sub FastUpdateTOC()
  Dim oTOC As TableOfContents
  Dim oTOA As TableOfAuthorities
  Dim oTOF As TableOfFigures
  With ActiveDocument
    For Each oTOC In .TablesOfContents
      oTOC.Update
    Next
    For Each oTOF In .TablesOfFigures
      oTOF.Update
    Next
    For Each oTOA In .TablesOfAuthorities
      oTOA.Update
    Next
  End With
End Sub
Public Sub UpdateDocpropertyFields()
  Application.ScreenUpdating = False
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      rngStory.Fields.Update
      Select Case rngStory.StoryType
        Case 6, 7, 8, 9, 10, 11
          If rngStory.ShapeRange.Count > 0 Then
            For Each oShp In rngStory.ShapeRange
              If oShp.TextFrame.HasText Then
                oShp.TextFrame.TextRange.Fields.Update
              End If
            Next
          End If
        Case Else
      End Select
      On Error GoTo 0
      Set rngStory = rngStory.NextStoryRange
    Loop Until rngStory Is Nothing
  Next
  Beep
End Sub
Public Sub UpdateAllFieldsOnSteroids(blnUpdateTOC As Boolean)
  Application.ScreenUpdating = False
  Call DefineOptionVariables
Dim blnUpdateFieldsPP As Variant
  Call DefineWordVariable(True, wv_UpdateFieldsPP, g_blnDefaultUpdateFieldsPP, blnUpdateFieldsPP)
Dim blnFullUpdate As Boolean
  Call GetFullUpdateMode(blnFullUpdate)
  If KeyPressed(VK_CONTROL) Then
  Dim lngVerticalScroll
  Dim k As Long
  Dim nk As Long
    k = 0
    nk = 0
    lngVerticalScroll = ActiveWindow.VerticalPercentScrolled
    If lngVerticalScroll < 100 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
          nk = k
          Exit Do
        End If
      Loop
    ElseIf lngVerticalScroll = 100 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=-1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Or k >= 9999 Then
          nk = k
          Exit Do
        End If
      Loop
    End If
    ActiveWindow.VerticalPercentScrolled = 100
  ElseIf blnUpdateFieldsPP = True Then
    ActiveWindow.VerticalPercentScrolled = 100
  End If
  Dim oTOC As TableOfContents
  Dim oTOA As TableOfAuthorities
  Dim oTOF As TableOfFigures
If blnUpdateFieldsPP = True Then
  PrintPreview = True
  PrintPreview = False
ElseIf blnUpdateFieldsPP = False Then
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
    If blnFullUpdate = True Then
      lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          rngStory.Fields.Update
          Select Case rngStory.StoryType
            Case 6, 7, 8, 9, 10, 11
              If rngStory.ShapeRange.Count > 0 Then
                For Each oShp In rngStory.ShapeRange
                  If oShp.TextFrame.HasText Then
                    oShp.TextFrame.TextRange.Fields.Update
                  End If
                Next
              End If
            Case Else
          End Select
          On Error GoTo 0
          Set rngStory = rngStory.NextStoryRange
        Loop Until rngStory Is Nothing
      Next
    Else
      lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For Each F In rngStory.Fields
            If F.Type = wdFieldStyleRef Then
              F.Update
            End If
          Next
          For Each F In rngStory.Fields
            If F.Type = wdFieldSequence Then
              F.Update
            End If
          Next
          For Each F In rngStory.Fields
            If F.Type = wdFieldRef Then
              F.Update
            End If
          Next
          Select Case rngStory.StoryType
            Case 6, 7, 8, 9, 10, 11
              If rngStory.ShapeRange.Count > 0 Then
                For Each oShp In rngStory.ShapeRange
                  If oShp.TextFrame.HasText Then
                    For Each F In oShp.TextFrame.TextRange.Fields
                      If F.Type = wdFieldRef Then
                        F.Update
                      End If
                    Next
                  End If
                Next
              End If
            Case Else
          End Select
          On Error GoTo 0
          Set rngStory = rngStory.NextStoryRange
        Loop Until rngStory Is Nothing
      Next
    End If
    If blnFullUpdate = False Then
      lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For Each F In rngStory.Fields
            If F.Type = wdFieldNumPages Then
              F.Update
            End If
          Next
          Select Case rngStory.StoryType
            Case 6, 7, 8, 9, 10, 11
              If rngStory.ShapeRange.Count > 0 Then
                For Each oShp In rngStory.ShapeRange
                  If oShp.TextFrame.HasText Then
                    For Each F In oShp.TextFrame.TextRange.Fields
                      If F.Type = wdFieldNumPages Then
                        F.Update
                      End If
                    Next
                  End If
                Next
              End If
            Case Else
          End Select
          On Error GoTo 0
          Set rngStory = rngStory.NextStoryRange
        Loop Until rngStory Is Nothing
      Next
    End If
End If
  If KeyPressed(VK_CONTROL) Then
    ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
    ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
    k = 0
    If lngVerticalScroll < 100 And nk < 9999 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
          ActiveWindow.ActivePane.SmallScroll Down:=-nk
          Exit Do
        End If
      Loop
    ElseIf lngVerticalScroll = 100 And nk < 9999 Then
      Do
        ActiveWindow.ActivePane.SmallScroll Down:=-1
        k = k + 1
        If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Then
          ActiveWindow.ActivePane.SmallScroll Down:=nk
          Exit Do
        End If
      Loop
    End If
  End If
  If blnUpdateTOC = True Then
    With ActiveDocument
      For Each oTOC In .TablesOfContents
        oTOC.Update
      Next
      For Each oTOF In .TablesOfFigures
        oTOF.Update
      Next
      For Each oTOA In .TablesOfAuthorities
        oTOA.Update
      Next
    End With
    With ActiveDocument
      For Each oTOC In .TablesOfContents
        oTOC.UpdatePageNumbers
      Next
      For Each oTOF In .TablesOfFigures
        oTOF.UpdatePageNumbers
      Next
    End With
  End If
End Sub
Sub G_Equation3()
    If KeyPressed(VK_SHIFT) = False And KeyPressed(VK_CONTROL) = True Then
      Call TransformSelectedEquations
      Beep
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) Then
      MsgBox "Для преобразования формул, зажмите клавишу CTRL." _
      & vbCrLf _
      & vbCrLf _
      & "Раньше использовалась комбинация CTRL+SHIFT, но она нежелательна, т.к. можно в процессе тяжелой работы случайно нажать CTRL+SHIFT+F9 (преобразование в обычный текст)."
    Else
        Selection.InlineShapes.AddOLEObject ClassType:="Equation.3", fileName:="", _
             LinkToFile:=False, DisplayAsIcon:=False
    End If
End Sub
Sub G_UpdateFields()
  If KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) Then
    Call G_TransformFieldsDialog
  ElseIf KeyPressed(VK_SHIFT) = False And KeyPressed(VK_CONTROL) Then
    Call UpdateFields2020(False)
    Beep
  Else
    Call UpdateFields2020
    Beep
  End If
  Call ReopenRefDialog
End Sub
Sub G_UpdateFields2()
  If KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) Then
  ElseIf KeyPressed(VK_SHIFT) = False And KeyPressed(VK_CONTROL) Then
  Else
    Call UpdateTOC2020
    Call UpdateBwtTOC
    Call ProcessPageRefsInStyle_bwt_Eq1_I
    Beep
    Call ReopenRefDialog
  End If
End Sub
Sub G_FieldShading()
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    ActiveWindow.View.FieldShading = wdFieldShadingWhenSelected
  Else
    ActiveWindow.View.FieldShading = wdFieldShadingAlways
  End If
End Sub
Sub G_ParagraphMarks()
  On Error Resume Next
  If KeyPressed(VK_SHIFT) Then
    With ActiveWindow.View
      .ShowTabs = False
      .ShowSpaces = False
      .ShowParagraphs = False
      .ShowHyphens = False
      .ShowHiddenText = False
      .ShowObjectAnchors = False
      .ShowAll = True
      .ShowBookmarks = True
    End With
  ElseIf KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    With ActiveWindow.View
      .ShowTabs = False
      .ShowSpaces = False
      .ShowParagraphs = False
      .ShowHyphens = False
      .ShowHiddenText = False
      .ShowObjectAnchors = False
      .ShowAll = False
      .ShowBookmarks = False
    End With
  Else
    With ActiveWindow.View
      .ShowTabs = True
      .ShowSpaces = True
      .ShowParagraphs = True
      .ShowHyphens = True
      .ShowHiddenText = False
      .ShowObjectAnchors = True
      .ShowAll = False
      .ShowBookmarks = True
    End With
  End If
End Sub
Sub G_ParagraphMarksShow()
  On Error Resume Next
  With ActiveWindow.View
    .ShowTabs = False
    .ShowSpaces = False
    .ShowParagraphs = False
    .ShowHyphens = False
    .ShowHiddenText = False
    .ShowObjectAnchors = False
    .ShowAll = True
    .ShowBookmarks = True
  End With
End Sub
Sub G_ParagraphMarksWithout()
  On Error Resume Next
  With ActiveWindow.View
    .ShowTabs = True
    .ShowSpaces = True
    .ShowParagraphs = True
    .ShowHyphens = True
    .ShowHiddenText = False
    .ShowObjectAnchors = True
    .ShowAll = False
    .ShowBookmarks = True
  End With
End Sub
Sub G_ParagraphMarksHide()
  On Error Resume Next
  With ActiveWindow.View
    .ShowTabs = False
    .ShowSpaces = False
    .ShowParagraphs = False
    .ShowHyphens = False
    .ShowHiddenText = False
    .ShowObjectAnchors = False
    .ShowAll = False
    .ShowBookmarks = False
  End With
End Sub
Sub G_TransformFieldsDialog()
  Call DefineStylesP
  With frmUserTransformFields
    .optTransformFieldsOnlyRef.Value = True
    .Show vbModeless
  End With
End Sub
Sub G_InsertFieldDialog()
Dim varFormLeftPosition, varFormTopPosition
Dim varMultiPageIndex
Dim varAltTOC
Dim varTOCLevels
Dim varCustomField
  Call DefineStylesP
  If MemoryInsertFieldDialogXY(True, varFormLeftPosition, varFormTopPosition) Then
    With frmInsertFieldDialog
      .StartUpPosition = 0
      .Left = varFormLeftPosition
      .Top = varFormTopPosition
    End With
  End If
  Call MemoryInsertFieldDialogOptions(True, varMultiPageIndex, varAltTOC, varTOCLevels, varCustomField)
  With frmInsertFieldDialog
    .MultiPageInsertField.Value = varMultiPageIndex
    Select Case varAltTOC
      Case 0
        .optAltTOC1.Value = True
      Case 1
        .optAltTOC2.Value = True
    End Select
    Select Case varTOCLevels
      Case 0
        .optTOCLevels1.Value = True
      Case 1
        .optTOCLevels2.Value = True
      Case 2
        .optTOCLevels3.Value = True
      Case 3
        .optTOCLevels4.Value = True
      Case 4
        .optTOCLevels5.Value = True
    End Select
    If varCustomField <> "" Then
      .txtCustomField.Value = varCustomField
    End If
    .Show vbModeless
  End With
End Sub
Sub TransformParagraphEquations()
  On Error Resume Next
  Dim F As Word.Field
  For Each F In Selection.Paragraphs(1).Range.Fields
    If F.Type <> Word.wdFieldEmbed Then
    ElseIf Not (F.OLEFormat.ClassType Like "Equation.*") Then
    Else
      F.OLEFormat.ConvertTo ClassType:=F.OLEFormat.ClassType
      F.InlineShape.ScaleWidth = 100
      F.InlineShape.ScaleHeight = 100
    End If
  Next F
  On Error GoTo 0
End Sub
Sub TransformSelectedEquations()
On Error Resume Next
Dim F As Word.Field
Dim n1 As Long, n2 As Long, n3 As Long
Dim percent As String
Dim tempP
    Application.ScreenUpdating = False
    n1 = 0: n2 = 0: n3 = ActiveDocument.Fields.Count
    percent = ""
    For Each F In Selection.Fields
        If F.Type <> Word.wdFieldEmbed Then
        ElseIf Not (F.OLEFormat.ClassType Like "Equation.*") Then
        Else
            n1 = n1 + 1
            Err.Clear
            F.OLEFormat.ConvertTo ClassType:=F.OLEFormat.ClassType
            F.InlineShape.ScaleWidth = 100
            F.InlineShape.ScaleHeight = 100
            If Err.Number <> 0 Then
                n2 = n2 + 1
                Application.ScreenUpdating = True
                F.Select
                Select Case MsgBox(Prompt:="Ошибка! " & vbLf & vbLf & _
                                           "Нет возможности обработать формулу типа: " & vbLf & _
                                           F.OLEFormat.ClassType & vbLf & vbLf & _
                                           "Продолжить?", _
                                   Buttons:=VBA.vbCritical + VBA.vbYesNo)
                    Case VBA.vbOK, VBA.vbYes
                    Case Else: Exit For
                End Select
                Application.ScreenUpdating = False
            End If
        End If
        tempP = VBA.Format(n1 / n3 * 100, "0")
        If Not percent = tempP Then
            percent = tempP
            StatusBar = "Обработано: " & percent & "%"
        End If
    Next F
    Application.ScreenUpdating = True
    StatusBar = "Обработано формул: " & n1 & ", ошибок: " & n2
End Sub
Function fncMemoryTextProcessingDialog( _
    blnRead As Boolean, _
    ByRef varFormLeftPosition, _
    ByRef varFormTopPosition, _
    varMultiPageIndex) As Boolean
Static V1, V2, V3
  fncMemoryTextProcessingDialog = True
  If IsEmpty(V3) Then V3 = 0
  If blnRead Then
    If IsEmpty(V1) Then fncMemoryTextProcessingDialog = False Else varFormLeftPosition = V1
    If IsEmpty(V2) Then fncMemoryTextProcessingDialog = False Else varFormTopPosition = V2
    varMultiPageIndex = V3
  Else
    If IsEmpty(varFormLeftPosition) Then fncMemoryTextProcessingDialog = False Else V1 = varFormLeftPosition
    If IsEmpty(varFormTopPosition) Then fncMemoryTextProcessingDialog = False Else V2 = varFormTopPosition
    V3 = varMultiPageIndex
  End If
End Function
Function MemoryStampDataDialog(blnRead As Boolean, _
     ByRef varFormLeftPosition, ByRef varFormTopPosition) As Boolean
Static V1, V2
  MemoryStampDataDialog = True
  If blnRead Then
    If IsEmpty(V1) Then MemoryStampDataDialog = False Else varFormLeftPosition = V1
    If IsEmpty(V2) Then MemoryStampDataDialog = False Else varFormTopPosition = V2
  Else
    If IsEmpty(varFormLeftPosition) Then MemoryStampDataDialog = False Else V1 = varFormLeftPosition
    If IsEmpty(varFormTopPosition) Then MemoryStampDataDialog = False Else V2 = varFormTopPosition
  End If
End Function
Public Sub InvokeTextProcessingSubForm()
  Dim varFormLeftPosition, varFormTopPosition
  If frmTextProcessingSubForm.visible Then
    Unload frmTextProcessingSubForm
  End If
  With frmTextProcessingSubForm
    .StartUpPosition = 0
    .Left = frmTextProcessingDialog.Left + 0
    .Top = frmTextProcessingDialog.Top + 105
  End With
  Dim sErrorWord As String
  sErrorWord = fncGetErrorWord
  frmTextProcessingSubForm.lbFindFieldError = sErrorWord
  frmTextProcessingSubForm.Show vbModeless
End Sub
Public Sub InvokeTextProcessingDialog()
  wv_MatchCase = "BWT_Match_Case"
  g_blnDefaultMatchCase = True
  Dim vMatchCase As Variant
  Call DefineWordVariable(True, wv_MatchCase, g_blnDefaultMatchCase, vMatchCase)
  If vMatchCase = "-1" Then vMatchCase = True
  frmTextProcessingDialog.chkMatchCase.Value = vMatchCase
  wv_MatchWholeWord = "BWT_Match_Whole_Word"
  g_blnDefaultMatchWholeWord = True
  Dim vMatchWholeWord As Variant
  Call DefineWordVariable(True, wv_MatchWholeWord, g_blnDefaultMatchWholeWord, vMatchWholeWord)
  If vMatchWholeWord = "-1" Then vMatchWholeWord = True
  frmTextProcessingDialog.chkMatchWholeWord.Value = vMatchWholeWord
  wv_MatchWildcards = "BWT_Match_Wildcards"
  g_blnDefaultMatchWildcards = False
  Dim vMatchWildcards As Variant
  Call DefineWordVariable(True, wv_MatchWildcards, g_blnDefaultMatchWildcards, vMatchWildcards)
  If vMatchWildcards = "-1" Then vMatchWildcards = True
  frmTextProcessingDialog.chkMatchWildcards.Value = vMatchWildcards
  Dim varFormLeftPosition, varFormTopPosition
  Dim varMultiPageIndex
  If frmTextProcessingDialog.visible Then
    Unload frmTextProcessingDialog
  End If
  If fncMemoryTextProcessingDialog(True, varFormLeftPosition, varFormTopPosition, varMultiPageIndex) Then
    With frmTextProcessingDialog
      .StartUpPosition = 0
      .Left = varFormLeftPosition
      .Top = varFormTopPosition
    End With
  End If
  frmTextProcessingDialog.MultiPageTextProcessing.Value = varMultiPageIndex
  Dim s, k
  If MemoryAbb(True, s, k) Then
    With frmTextProcessingDialog
      .txtAbb = s
      If Not IsEmpty(k) Then
        .cmdNumberOfAbbs.Caption = "Опр. (" & CStr(k) & ")"
      End If
    End With
  End If
  Dim sErrorWord As String
  sErrorWord = fncGetErrorWord
  frmTextProcessingDialog.cmdFindErrorForward.Caption = sErrorWord
  frmTextProcessingDialog.Show vbModeless
End Sub
Function fncCharToUnicode(strChar As String)
  Dim lngUnicode As Long
  lngUnicode = AscW(strChar)
  If lngUnicode < 0 Then
    lngUnicode = 65536 + lngUnicode
  End If
  fncCharToUnicode = lngUnicode
End Function
Sub fncCharToUnicode_Test1()
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim x
  x = fncCharToUnicode(VBA.Right(rngR.Text, 1))
  Debug.Print x
End Sub
Sub fncCharToUnicode_Test2()
  Dim x
  x = fncCharToUnicode("”")
  Debug.Print x
  Dim rngR As Range
  Set rngR = Selection.Range
  x = fncCharToUnicode(VBA.Right(rngR.Text, 1))
  Debug.Print x
  x = fncCharToUnicode(" ")
  Debug.Print x
End Sub
Sub Test()
  Selection.TypeText VBA.ChrW(176)
End Sub
Sub DeleteBookmarksInSelection(sPrefix As String, Optional blnSelectParagraph As Boolean)
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Dim Bkm As Bookmark
  Dim rngR As Range
  If blnSelectParagraph Then
    Dim lngS As Long
    Dim lngE As Long
    lngS = Selection.Paragraphs(1).Range.Start
    Dim F As Field
    For Each F In Selection.Paragraphs(1).Range.Fields
      If F.Type = wdFieldTOC Then
        lngS = F.result.End + 1
        Exit For
      End If
    Next
    lngE = Selection.Paragraphs(Selection.Paragraphs.Count).Range.End - 1
    Set rngR = ActiveDocument.Range(lngS, lngE)
    rngR.Select
  Else
    Set rngR = Selection.Range
  End If
  If blnCtrlPressed Then
    For Each Bkm In rngR.Bookmarks
      Bkm.Delete
    Next
  Else
    For Each Bkm In rngR.Bookmarks
      If VBA.Left(Bkm.Name, Len(sPrefix)) = sPrefix Then
        Bkm.Delete
      End If
    Next
  End If
End Sub
Sub TestSelectionCharacters()
  Debug.Print Selection.Characters.Count
End Sub
Function fncGetListnumResult() As String
  Dim rngL As Range
  Selection.Fields(1).Select
  Set rngL = ActiveDocument.Range(Selection.Range.End, Selection.Range.End + 1)
  Selection.Copy
  Selection.Fields.Unlink
  rngL.Select
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Dim sListnumResult As String
  sListnumResult = Selection.Range.Text
  Selection.Collapse wdCollapseStart
  Selection.Paste
  rngL.Select
  With rngL.Find
    .Text = sListnumResult
    .Replacement.Text = ""
    .Execute Replace:=wdReplaceAll
  End With
  sListnumResult = VBA.Trim(sListnumResult)
  fncGetListnumResult = sListnumResult
End Function
Sub TestTOCAtParStart()
  Dim rngR As Range
  Dim lngS As Long
  Dim lngE As Long
  Set rngR = Selection.Range
  lngS = Selection.Paragraphs(1).Range.Start
  Debug.Print lngS
  Dim F As Field
  For Each F In Selection.Paragraphs(1).Range.Fields
    If F.Type = wdFieldTOC Then
      lngS = F.result.End + 1
      Debug.Print lngS
      Exit For
    End If
  Next
  lngE = Selection.Paragraphs(Selection.Paragraphs.Count).Range.End - 1
  Set rngR = ActiveDocument.Range(lngS, lngE)
  With ActiveDocument.Bookmarks
    .Add Range:=rngR, Name:="dfsfdsdg"
  End With
End Sub
Sub InsertBookmarkOnSelection(sPrefix As String, Optional blnSelectParagraph As Boolean)
  Application.ScreenUpdating = False
  Dim rngR As Range
  Set rngR = Selection.Range
  If Selection.Range.Start = Selection.Range.End Then
    blnSelectParagraph = True
  End If
  If blnSelectParagraph = True Then
    Dim lngS As Long
    Dim lngE As Long
    lngS = Selection.Paragraphs(1).Range.Start
    Dim F As Field
    For Each F In Selection.Paragraphs(1).Range.Fields
      If F.Type = wdFieldTOC Then
        lngS = F.result.End + 1
        Exit For
      End If
    Next
    lngE = Selection.Paragraphs(Selection.Paragraphs.Count).Range.End - 1
    Set rngR = ActiveDocument.Range(lngS, lngE)
    rngR.Select
    Dim blnListnum As Boolean
    Dim sListnumResult As String
    For Each F In rngR.Fields
      If F.Type = wdFieldListNum Then
        blnListnum = True
        sListnumResult = fncGetListnumResult
        rngR.Select
        Exit For
      End If
    Next
  End If
  Dim s As String
  If blnListnum Then
    s = sListnumResult & VBA.Trim(rngR.Text)
  Else
    s = VBA.Trim(rngR.Text)
  End If
  s = Replace(s, " ", "_")
  s = Replace(s, VBA.ChrW(160), "_")
  s = Replace(s, "-", "_")
  s = Replace(s, VBA.Chr(30), "_")
  s = Replace(s, VBA.ChrW(8210), "_")
  s = Replace(s, VBA.ChrW(8211), "_")
  s = Replace(s, VBA.ChrW(8722), "_")
  s = Replace(s, VBA.Chr(11), "_")
  s = Replace(s, ",", "_")
  s = Replace(s, ".", "_")
  s = Replace(s, ";", "_")
  s = Replace(s, ":", "_")
  s = Replace(s, "(", "_")
  s = Replace(s, ")", "_")
  s = Replace(s, VBA.Chr(34), "")
  s = Replace(s, VBA.Chr(171), "")
  s = Replace(s, VBA.Chr(187), "")
  s = Replace(s, VBA.ChrW(8220), "")
  s = Replace(s, VBA.ChrW(8221), "")
  Dim k As Integer
  Dim sBookmarkName As String
  For k = 1 To Len(s)
    If VBA.Mid(s, k, 1) Like "[A-Za-zА-ЯЁа-яё0-9_]" Then
      sBookmarkName = sBookmarkName & VBA.Mid(s, k, 1)
    End If
  Next k
  sBookmarkName = sPrefix & sBookmarkName
  If ActiveDocument.Bookmarks.Exists(sBookmarkName) Then
    ActiveDocument.Bookmarks(sBookmarkName).Delete
  End If
  ActiveDocument.Bookmarks.Add Range:=Selection.Range, Name:=sBookmarkName
End Sub
Sub GoToBookmark(blnForward As Boolean)
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  If blnCtrlPressed Then
    Dim blnHiddenBookmarksWereShowed
    If ActiveDocument.Bookmarks.ShowHidden = True Then
      blnHiddenBookmarksWereShowed = True
    End If
    ActiveDocument.Bookmarks.ShowHidden = False
    ActiveDocument.Bookmarks.ShowHidden = True
  End If
  Dim rngR As Range
  Dim k As Long
  Dim lngStart As Long
  Dim lngEnd As Long
  If blnForward Then
    lngEnd = Selection.Range.End
    Set rngR = ActiveDocument.Range(Start:=Selection.Range.End, End:=ActiveDocument.Range.End)
    If rngR.Bookmarks.Count > 0 Then
      For k = 1 To rngR.Bookmarks.Count
        If rngR.Bookmarks(k).Range.End > lngEnd Then
          If blnCtrlPressed Then
            If rngR.Bookmarks(k).Name Like "*_Ref*" Then
              If rngR.Bookmarks(k).Range.Paragraphs.Count > 1 Then
                rngR.Bookmarks(k).Select
                Call MemoryRefBookmark(False, rngR.Bookmarks(k))
                Exit For
              End If
            End If
          Else
            If VBA.Left(rngR.Bookmarks(k).Name, 2) = "a_" Then
              rngR.Bookmarks(k).Select
              Exit For
            End If
          End If
        End If
      Next k
    End If
  Else
    lngStart = Selection.Range.Start
    Set rngR = ActiveDocument.Range(Start:=ActiveDocument.Range.Start, End:=Selection.Range.Start)
    If rngR.Bookmarks.Count > 0 Then
      For k = rngR.Bookmarks.Count To 1 Step -1
        If rngR.Bookmarks(k).Range.Start < lngStart Then
          If blnCtrlPressed Then
            If rngR.Bookmarks(k).Name Like "*_Ref*" Then
              If rngR.Bookmarks(k).Range.Paragraphs.Count > 1 Then
                rngR.Bookmarks(k).Select
                Call MemoryRefBookmark(False, rngR.Bookmarks(k))
                Exit For
              End If
            End If
          Else
            If VBA.Left(rngR.Bookmarks(k).Name, 2) = "a_" Then
              rngR.Bookmarks(k).Select
              Exit For
            End If
          End If
        End If
      Next k
    End If
  End If
  If blnCtrlPressed Then
    ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
  End If
End Sub
Public Sub NumberOfAbbs(Optional blnSelectFromStartToDash As Boolean)
  If blnSelectFromStartToDash = True Then
    Selection.Paragraphs(1).Range.Select
    Dim rngPar As Range
    Dim lngStart As Long
    Dim lngEnd As Long
    Set rngPar = Selection.Range
    lngStart = rngPar.Start
    With rngPar.Find
      .ClearFormatting
      .Text = VBA.ChrW(8211)
      .Wrap = wdFindStop
    End With
    If rngPar.Find.Execute Then
      lngEnd = rngPar.End - 1
      Set rngPar = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
      rngPar.Select
    End If
  End If
Dim s As String
  Selection.Expand Unit:=wdWord
  s = VBA.Trim(Selection.Text)
  Dim R As Range
  Set R = ActiveDocument.Range
  R.Find.ClearFormatting
  With R.Find
    .Text = s
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = True
    .MatchWholeWord = True
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Dim k As Integer
  k = 0
  While R.Find.Execute
    k = k + 1
  Wend
  If k > 999 Then
    k = 999
  End If
  Call MemoryAbb(False, s, k)
  With frmTextProcessingDialog
    .txtAbb = s
    .cmdNumberOfAbbs.Caption = "Опр. (" & CStr(k) & ")"
  End With
End Sub
Sub SmartRemovingOfAbbs()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  Application.ScreenUpdating = False
  Dim lngParCount As Long
  lngParCount = Selection.Paragraphs.Count
  If lngParCount = 1 Then
    Selection.Paragraphs(1).Range.Delete
    Call NumberOfAbbs(True)
    Exit Sub
  End If
  Dim lngParNo1 As Long
  Dim lngParNo2 As Long
  lngParNo1 = ActiveDocument.Range(End:=Selection.Paragraphs(1).Range.End).Paragraphs.Count
  lngParNo2 = ActiveDocument.Range(End:=Selection.Paragraphs(lngParCount).Range.End).Paragraphs.Count
  Dim k As Long
  For k = lngParNo2 To lngParNo1 Step -1
    If ActiveDocument.Paragraphs(k).Range.HighlightColorIndex = 0 Then
      ActiveDocument.Paragraphs(k).Range.Select
      Call SmartDeleteAbbPar(blnCtrlPressed)
    End If
  Next k
End Sub
Public Sub SmartDeleteAbbPar(Optional blnDeletePar As Boolean)
  Dim rngPar As Range
  Dim lngStart As Long
  Dim lngEnd As Long
  Set rngPar = Selection.Range
  lngStart = rngPar.Start
  With rngPar.Find
    .ClearFormatting
    .Text = VBA.ChrW(8211)
    .Wrap = wdFindStop
  End With
  If rngPar.Find.Execute Then
    lngEnd = rngPar.End - 1
    Set rngPar = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
    rngPar.Select
  Else
    Exit Sub
  End If
  Dim s As String
  Selection.Expand Unit:=wdWord
  s = VBA.Trim(Selection.Text)
  Dim R As Range
  Set R = ActiveDocument.Range
  R.Find.ClearFormatting
  With R.Find
    .Text = s
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = True
    .MatchWholeWord = True
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Dim k As Integer
  k = 0
  While R.Find.Execute
    k = k + 1
    If k > 1 Then
      GoTo Line1
    End If
  Wend
Line1:
  If k < 2 Then
    If blnDeletePar Then
      Selection.Paragraphs(1).Range.Delete
    Else
      Selection.Range.HighlightColorIndex = wdYellow
    End If
  End If
End Sub
Public Sub FindAbb( _
  blnForward As Boolean, _
  blnMatchCase As Boolean, _
  blnMatchWholeWord As Boolean, _
  blnMatchWildcards As Boolean)
  Call MemorySelectionFind(False)
  Dim s, k
  Call MemoryAbb(True, s, k)
  s = frmTextProcessingDialog.txtAbb.Text
  Dim sSelectedText
  sSelectedText = Selection.Text
  If sSelectedText <> s Then
    If blnForward = True Then
      Selection.Collapse Direction:=wdCollapseEnd
    Else
      Selection.Collapse Direction:=wdCollapseStart
    End If
  End If
  With Selection.Find
    .Text = s
    .Replacement.Text = ""
    .Forward = blnForward
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = blnMatchCase
    .MatchWholeWord = blnMatchWholeWord
    .MatchWildcards = blnMatchWildcards
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Selection.Find.Execute
  Call MemoryAbb(False, s, k)
  Call MemorySelectionFind(True)
End Sub
Function MemoryAbb(blnRead As Boolean, _
     ByRef varAbb, ByRef varNumberOfAbbs) As Boolean
Static V1, V2
  MemoryAbb = True
  If blnRead Then
    If IsEmpty(V1) Then MemoryAbb = False Else varAbb = V1
    varNumberOfAbbs = V2
  Else
    If IsEmpty(varAbb) Then MemoryAbb = False Else V1 = varAbb
    If IsEmpty(varNumberOfAbbs) Then MemoryAbb = False Else V2 = varNumberOfAbbs
  End If
End Function
Sub DeleteDotForSpecificStyles()
  Dim bResult As Boolean
  Call DefineStylesP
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
Dim iFontItalic As Long
Dim iFontBold As Long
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
  iFontItalic = Selection.Find.Font.Italic
  iFontBold = Selection.Find.Font.Bold
Dim iReplacementFontItalic As Long
  iReplacementFontItalic = Selection.Find.Replacement.Font.Italic
  With Selection.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Text = ""
    .Replacement.Text = ""
    .Execute
  End With
  Call FindStyle(".^p", "^p", g_strStyleCaptionF1, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionF1
  Call FindStyle(".^p", "^p", g_strStyleCaptionF1a, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionF1a
  Call FindStyle(".^p", "^p", g_strStyleCaptionF2, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionF2
  Call FindStyle(".^p", "^p", g_strStyleCaptionT0, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT0
  Call FindStyle(".^p", "^p", g_strStyleCaptionT1, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT1
  Call FindStyle("." & VBA.Chr(7), "", g_strStyleCaptionT1, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT1
  Call FindStyle(".^p", "^p", g_strStyleCaptionT1a, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT1a
  Call FindStyle(".^p", "^p", g_strStyleCaptionT2, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT2
  Call FindStyle(".^p", "^p", g_strStyleHeading1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading1
  Call FindStyle(".^p", "^p", g_strStyleHeading2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading2
  Call FindStyle(".^p", "^p", g_strStyleHeading3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading3
  Call FindStyle(".^p", "^p", g_strStyleHeading4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading4
  Call FindStyle(".^p", "^p", g_strStyleHeading5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading5
  Call FindStyle(".^p", "^p", g_strStyleHISA1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA1
  Call FindStyle(".^p", "^p", g_strStyleHISA2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA2
  Call FindStyle(".^p", "^p", g_strStyleHISA3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA3
  Call FindStyle(".^p", "^p", g_strStyleHISA4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA4
  Call FindStyle(".^p", "^p", g_strStyleHISA5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA5
  Call FindStyle(".^p", "^p", g_strStyleAppendixHeading1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading1
  Call FindStyle(".^p", "^p", g_strStyleAppendixHeading2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading2
  Call FindStyle(".^p", "^p", g_strStyleAppendixHeading3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading3
  Call FindStyle(".^p", "^p", g_strStyleAppendixHeading4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading4
  Call FindStyle(".^p", "^p", g_strStyleAppendixHeading5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading5
  Call FindStyle(".^p", "^p", g_strStyleAHISA1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA1
  Call FindStyle(".^p", "^p", g_strStyleAHISA2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA2
  Call FindStyle(".^p", "^p", g_strStyleAHISA3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA3
  Call FindStyle(".^p", "^p", g_strStyleAHISA4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA4
  Call FindStyle(".^p", "^p", g_strStyleAHISA5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA5
  Call FindStyle(".^w^p", "^p", g_strStyleCaptionF1, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionF1
  Call FindStyle(".^w^p", "^p", g_strStyleCaptionF1a, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionF1a
  Call FindStyle(".^w^p", "^p", g_strStyleCaptionF2, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionF2
  Call FindStyle(".^w^p", "^p", g_strStyleCaptionT1, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT1
  Call FindStyle(".^w^p", "^p", g_strStyleCaptionT1a, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT1a
  Call FindStyle(".^w^p", "^p", g_strStyleCaptionT2, True, bResult):  If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleCaptionT2
  Call FindStyle(".^w^p", "^p", g_strStyleHeading1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading1
  Call FindStyle(".^w^p", "^p", g_strStyleHeading2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading2
  Call FindStyle(".^w^p", "^p", g_strStyleHeading3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading3
  Call FindStyle(".^w^p", "^p", g_strStyleHeading4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading4
  Call FindStyle(".^w^p", "^p", g_strStyleHeading5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHeading5
  Call FindStyle(".^w^p", "^p", g_strStyleHISA1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA1
  Call FindStyle(".^w^p", "^p", g_strStyleHISA2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA2
  Call FindStyle(".^w^p", "^p", g_strStyleHISA3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA3
  Call FindStyle(".^w^p", "^p", g_strStyleHISA4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA4
  Call FindStyle(".^w^p", "^p", g_strStyleHISA5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleHISA5
  Call FindStyle(".^w^p", "^p", g_strStyleAppendixHeading1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading1
  Call FindStyle(".^w^p", "^p", g_strStyleAppendixHeading2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading2
  Call FindStyle(".^w^p", "^p", g_strStyleAppendixHeading3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading3
  Call FindStyle(".^w^p", "^p", g_strStyleAppendixHeading4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading4
  Call FindStyle(".^w^p", "^p", g_strStyleAppendixHeading5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAppendixHeading5
  Call FindStyle(".^w^p", "^p", g_strStyleAHISA1, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA1
  Call FindStyle(".^w^p", "^p", g_strStyleAHISA2, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA2
  Call FindStyle(".^w^p", "^p", g_strStyleAHISA3, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA3
  Call FindStyle(".^w^p", "^p", g_strStyleAHISA4, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA4
  Call FindStyle(".^w^p", "^p", g_strStyleAHISA5, True, bResult): If bResult Then Debug.Print "Удалены точки для стиля " & g_strStyleAHISA5
  Selection.Find.Replacement.ClearFormatting
  Selection.Find.Replacement.Font.Italic = iReplacementFontItalic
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
    .Font.Italic = iFontItalic
    .Font.Bold = iFontBold
  End With
End Sub
Sub test_FindStyle()
  Dim rngR As Range
  Set rngR = ActiveDocument.Range
  Dim s As String
  s = "." & VBA.Chr(13) & VBA.Chr(7)
  s = "." & VBA.Chr(7)
  rngR.Find.Style = ActiveDocument.Styles("bwt_Caption_T1")
  With rngR.Find
    .Text = s
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindContinue
    .Format = True
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Do
    If rngR.Find.Execute Then
      rngR.Select
      Selection.Collapse
      Selection.Delete
    Else
      Exit Do
    End If
  Loop
End Sub
Private Sub FindStyle( _
                      sText As String, _
                      Optional sReplacementText As String, _
                      Optional sStyle As String, _
                      Optional blnReplaceAll As Boolean, _
                      Optional ByRef blnResult As Boolean)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range
  If sStyle <> "" Then
    rngR.Find.Style = ActiveDocument.Styles(sStyle)
  End If
  With rngR.Find
    .Text = sText
    .Replacement.Text = sReplacementText
    .Forward = True
    .Wrap = wdFindContinue
    .Format = True
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  blnResult = False
  Do
    If rngR.Find.Execute Then
      rngR.Select
      Selection.Collapse
      Selection.Delete
      blnResult = True
    Else
      Exit Do
    End If
  Loop
End Sub
Sub FindSectionInsertBookmark_test()
  Dim s As String
  s = "s1"
  Call FindSectionInsertBookmark(s)
End Sub
Sub FindSectionInsertBookmark(sBookmark As String)
  Dim lngSectionNumber As Long
  lngSectionNumber = ActiveDocument.Range(Selection.Range.Start, Selection.Range.Start).Information(wdActiveEndSectionNumber)
  If lngSectionNumber = 1 Then
    Beep
    MsgBox "Невозможно вставить закладку, т.к. выделен первый раздел Word." _
      & vbCrLf _
      & vbCrLf _
      & "Текущий макрос пытается наложить закладку """ & sBookmark & """ на ближайший разрыв раздела перед началом текущего выделения." _
      & " Но поскольку текущий раздел Word является первым, то перед ним нет разрыва раздела."
    Exit Sub
  End If
  Dim rngInitial As Range
  Set rngInitial = ActiveDocument.Range(Selection.Range.Start, Selection.Range.End)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(ActiveDocument.Range.Start, Selection.Range.Start)
  rngR.Find.ClearFormatting
  With rngR.Find
    .Text = "^b"
    .Replacement.Text = ""
    .Forward = False
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  If rngR.Find.Execute Then
    If ActiveDocument.Bookmarks.Exists(sBookmark) Then
      ActiveDocument.Bookmarks(sBookmark).Delete
    End If
    ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
  End If
  rngInitial.Select
End Sub
Public Sub ProcessAbbreviations(Optional blnDeleteDot As Boolean)
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  If Selection.Tables.Count > 0 Then
    MsgBox "В выделении не должно быть таблиц!"
    Exit Sub
  End If
  Dim lngParCount As Long
  lngParCount = Selection.Paragraphs.Count
  If lngParCount < 2 Then
    MsgBox "Выделите не менее двух абзацев!"
    Exit Sub
  End If
  Dim rngR As Range
  Dim lngStart As Long, lngEnd As Long
  lngStart = Selection.Paragraphs(1).Range.Start
  lngEnd = Selection.Paragraphs(lngParCount).Range.End
  Set rngR = ActiveDocument.Range(lngStart, lngEnd)
  rngR.Select
  With rngR.Find
    .Execute VBA.ChrW(8210), , , True, , , , 0, , "^=", 2
  End With
  Selection.Sort _
    ExcludeHeader:=False, _
    FieldNumber:="абзацам", _
    SortFieldType:=wdSortFieldAlphanumeric, _
    SortOrder:=wdSortOrderAscending
  rngR.Find.ClearFormatting
  With rngR.Find
    .Text = ";^p"
    .Replacement.Text = "^p"
    .Forward = True
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  rngR.Find.Execute Replace:=wdReplaceAll
  If blnDeleteDot Then
    With rngR.Find
      .Text = ".^p"
    End With
    rngR.Find.Execute Replace:=wdReplaceAll
  End If
  With rngR.Find
    .Text = "^w^p"
  End With
  rngR.Find.Execute Replace:=wdReplaceAll
  Dim i As Long, j As Long
  Dim s As String
  i = lngParCount
  Dim nProcessingDepth As Integer
  If blnCtrlPressed Then
    nProcessingDepth = lngParCount
  Else
    nProcessingDepth = 3
  End If
  Do While i > 0
    s = rngR.Paragraphs(i).Range.Text
    If Len(s) = 1 Then
      rngR.Paragraphs(i).Range.Delete
      i = i - 1
    Else
      For j = i - 1 To i - 1 - nProcessingDepth Step -1
        If j > 0 Then
          If rngR.Paragraphs(j).Range.Text = s Then
            rngR.Paragraphs(j).Range.Delete
            i = i - 1
          End If
        End If
      Next j
      i = i - 1
    End If
  Loop
  rngR.Select
  lngParCount = Selection.Paragraphs.Count
  Set rngR = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  Dim lngEnd2 As Long
  lngEnd2 = rngR.End
  For i = 1 To lngParCount
    s = rngR.Paragraphs(i).Range.Text
    If s Like "[А-ЯЁа-яё]*" Then
      rngR.Paragraphs(i).Range.Select
      Dim lngStart2 As Long
      lngStart2 = Selection.Paragraphs(1).Range.Start
      Dim rngR2 As Range
      Set rngR2 = ActiveDocument.Range(lngStart2, lngEnd2)
      rngR2.Select
      Selection.Cut
      rngR.Select
      Selection.Collapse
      Selection.Paste
      rngR.Select
      Exit For
    End If
  Next i
  Beep
End Sub
Sub CreateWordFieldTest()
  Dim s As String
  s = "{ = { PAGE }-{ PAGEREF s1 } }"
  Call CreateWordField(s)
End Sub
Sub CreateWordField(s As String)
  s = VBA.Trim(s)
  s = Replace(s, "{{", VBA.ChrW(9492))
  s = Replace(s, "}}", VBA.ChrW(9496))
  Dim k As Integer
  For k = 1 To Len(s)
    Select Case VBA.Mid(s, k, 1)
      Case VBA.ChrW(9492)
        Selection.TypeText Text:="{"
      Case VBA.ChrW(9496)
        Selection.TypeText Text:="}"
      Case "{"
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeBackspace
        Selection.Delete Unit:=wdCharacter, Count:=1
      Case "}"
        Selection.MoveRight Unit:=wdCharacter, Count:=1
      Case Else
        Selection.TypeText Text:=VBA.Mid(s, k, 1)
    End Select
  Next k
  Selection.Paragraphs(1).Range.Fields.Update
End Sub
Sub ShowPageNumberInTextProcessingDialog()
  frmTextProcessingDialog.Caption = "Поиск текста" _
    & "  |  Страница " _
    & Selection.Information(wdActiveEndPageNumber) _
    & " из " _
    & ActiveDocument.ComputeStatistics(wdStatisticPages)
End Sub
Sub ClearDebugConsole()
  Dim k As Integer
  For k = 0 To 100
    Debug.Print ""
  Next
End Sub
Sub ClearImmediateWindow()
  Debug.Print Now
End Sub
Sub FindBwtFTEField_test()
  Dim blnForward As Boolean
  blnForward = True
  Dim sFTE As String
  sFTE = "Table"
  Call FindBwtFTEField(blnForward, sFTE)
End Sub
Sub FindBwtFTEField(blnForward As Boolean, sFTE As String)
  Application.ScreenUpdating = False
  Call MemorySelectionFind(False)
  Call DefineOptionVariables
  Dim s1 As String
  Dim s2 As String
  Dim s3 As String
  Dim s4 As String
  Select Case sFTE
    Case "Figure"
      s1 = g_strCaptionLabelFigure1
      s2 = g_strCaptionLabelFigure2
      s3 = g_strCaptionLabelFigure1A
      s4 = g_strCaptionLabelFigure2A
    Case "Table"
      s1 = g_strCaptionLabelTable1
      s2 = g_strCaptionLabelTable2
      s3 = g_strCaptionLabelTable1A
      s4 = g_strCaptionLabelTable2A
    Case "Equation"
      s1 = g_strCaptionLabelEquation1
      s2 = g_strCaptionLabelEquation2
      s3 = g_strCaptionLabelEquation1A
      s4 = g_strCaptionLabelEquation2A
  End Select
  Dim rngI As Range
  Set rngI = Selection.Range
  If ActiveWindow.View.ShowFieldCodes = False Then
    ActiveWindow.View.ShowFieldCodes = True
  End If
  If blnForward Then
    Selection.Collapse wdCollapseEnd
  Else
    Selection.Collapse wdCollapseStart
  End If
  Dim rngR As Range
  Set rngR = Selection.Range
  With rngR.Find
    .ClearFormatting
    .Text = "^d SEQ"
    .Wrap = wdFindStop
    If blnForward Then
      rngR.Find.Forward = True
    Else
      rngR.Find.Forward = False
    End If
  End With
  Dim sCode As String
  Do
    If rngR.Find.Execute Then
      sCode = rngR.Fields(1).Code.Text
      If sCode Like "*" & s1 & "*" _
      Or sCode Like "*" & s2 & "*" _
      Or sCode Like "*" & s3 & "*" _
      Or sCode Like "*" & s4 & "*" Then
        Set rngI = rngR
        Exit Do
      End If
    Else
      Exit Do
    End If
  Loop
  Call MemorySelectionFind(True)
  rngI.Select
  Select Case sFTE
    Case "Figure"
      ActiveWindow.ActivePane.PageScroll Up:=1
    Case "Table", "Equation"
      ActiveWindow.ActivePane.PageScroll Down:=1
  End Select
  rngI.Select
End Sub
Sub FindFieldError(blnForward As Boolean, Optional sErrorWord As String)
  Dim rngR As Range
  Dim F As Field
  Dim lngStart As Long
  Dim lngEnd As Long
  Dim i As Long
  If blnForward Then
    lngEnd = Selection.Range.End
    Set rngR = ActiveDocument.Range(Start:=Selection.Range.End, End:=ActiveDocument.Range.End)
    For Each F In rngR.Fields
      If F.result.End > lngEnd Then
        If F.result Like "*" & sErrorWord & "*" Then
          F.Select
          Exit For
        End If
      End If
    Next
  Else
    lngStart = Selection.Range.Start
    Set rngR = ActiveDocument.Range(Start:=ActiveDocument.Range.Start, End:=Selection.Range.Start)
    For i = rngR.Fields.Count To 1 Step -1
      If rngR.Fields(i).result.Start < lngStart Then
        If rngR.Fields(i).result Like "*" & sErrorWord & "*" Then
          rngR.Fields(i).Select
          Exit For
        End If
      End If
    Next
  End If
End Sub
Sub FindHeadingRefField(blnForward As Boolean, Optional sMode As String)
  Application.ScreenUpdating = False
  Call MemorySelectionFind(False)
  Dim rngI As Range
  Set rngI = Selection.Range
  If ActiveWindow.View.ShowFieldCodes = False Then
    ActiveWindow.View.ShowFieldCodes = True
  End If
  If blnForward Then
    Selection.Collapse wdCollapseEnd
  Else
    Selection.Collapse wdCollapseStart
  End If
  Dim rngR As Range
  Set rngR = Selection.Range
  With rngR.Find
    .ClearFormatting
    .Text = "^d REF"
    .Wrap = wdFindStop
    If blnForward Then
      rngR.Find.Forward = True
    Else
      rngR.Find.Forward = False
    End If
  End With
  Dim sResult As String
  Dim iLevel As Integer
  Do
    If rngR.Find.Execute Then
      If rngR.Fields(1).Code Like "*_Ref* \n \h \t *" Then
        sResult = rngR.Fields(1).result
        Select Case sMode
          Case ""
            Set rngI = rngR
            Exit Do
          Case "0"
            If sResult = "0" Then
              Set rngI = rngR
              Exit Do
            End If
          Case "1"
            iLevel = fncGetHeadingLevel(sResult)
            If iLevel = 1 Then
              Set rngI = rngR
              Exit Do
            End If
          Case "1.1"
            iLevel = fncGetHeadingLevel(sResult)
            Select Case iLevel
              Case 2, 3, 4, 5
                Set rngI = rngR
                Exit Do
            End Select
          Case "А"
            If fncGetHeadingLevel(sResult) = -1 Then
              Set rngI = rngR
              Exit Do
            End If
          Case "А.1"
            If fncGetHeadingLevel(sResult) < -1 Then
              Set rngI = rngR
              Exit Do
            End If
          Case "а)"
            If fncGetHeadingLevel(sResult) = 7 Then
              Set rngI = rngR
              Exit Do
            End If
          Case "1)"
            If fncGetHeadingLevel(sResult) = 8 Then
              Set rngI = rngR
              Exit Do
            End If
        End Select
      End If
    Else
      Exit Do
    End If
  Loop
  Call MemorySelectionFind(True)
  rngI.Select
End Sub
Sub FindPageA3_test()
  Dim blnForward As Boolean
  blnForward = True
  Call FindPageA3(blnForward)
End Sub
Sub FindPageA3(blnForward As Boolean)
  Dim k As Integer, iFirst As Integer, iLast As Integer
  Dim sPageSetup As String
  If blnForward Then
    iFirst = Selection.Range.Sections.First.Index
    iLast = ActiveDocument.Range.Sections.Last.Index
    For k = iFirst + 1 To iLast
      Call DetermineA3(k, sPageSetup)
      If sPageSetup = "A3h" Or sPageSetup = "A3v" Then
        ActiveDocument.Sections(k).Range.Select
        Selection.Collapse wdCollapseStart
        Exit For
      End If
    Next
  Else
    iFirst = ActiveDocument.Range.Sections.First.Index
    iLast = Selection.Range.Sections.Last.Index
    For k = iLast - 1 To iFirst Step -1
      Call DetermineA3(k, sPageSetup)
      If sPageSetup = "A3h" Or sPageSetup = "A3v" Then
        ActiveDocument.Sections(k).Range.Select
        Selection.Collapse wdCollapseStart
        Exit For
      End If
    Next
  End If
  Selection.Range.Select
End Sub
Sub ShowInfoA3()
  Dim rngR As Range
  Dim k As Integer, iFirst As Integer, iLast As Integer
  Dim sPageSetup As String
  Dim k1 As Integer, k2 As Integer
  Dim sOut As String
  Set rngR = ActiveDocument.Range
  iFirst = rngR.Sections.First.Index
  iLast = rngR.Sections.Last.Index
  k1 = -999
  For k = iFirst To iLast
    Call DetermineA3(k, sPageSetup)
    If sPageSetup = "A3h" Or sPageSetup = "A3v" Then
      If k > 1 Then
        k1 = rngR.Sections(k - 1).Range.Information(wdActiveEndPageNumber) + 1
      Else
        k1 = -999
      End If
      k2 = rngR.Sections(k).Range.Information(wdActiveEndPageNumber)
      If k1 = k2 Or k1 < 0 Then
        If sOut = "" Then
          sOut = k2
        Else
          sOut = sOut & "," & k2
        End If
      ElseIf k1 > 0 Then
        If sOut = "" Then
          sOut = k1 & "-" & k2
        Else
          sOut = sOut & "," & k1 & "-" & k2
        End If
      End If
    End If
  Next
  If sOut = "" Then
    sOut = "Листы А3 отсутствуют"
  End If
  frmTextProcessingDialog.txtAbb = sOut
End Sub
Sub ApplyRemoveStyleC2_test()
  Call ApplyRemoveStyleC2(True)
End Sub
Sub ApplyRemoveStyleC2(Optional blnRemove As Boolean)
  Dim rngActiveDoc As Range
  Set rngActiveDoc = ActiveDocument.Range
  If blnRemove = False Then
    Call ReplaceStyledText(rngActiveDoc, "where" & vbTab, "where" & vbTab, "bwt_BodyN1", "bwt__C2")
    Call ReplaceStyledText(rngActiveDoc, vbTab, vbTab, "bwt__C2", ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal)
    Call ReplaceStyledText(rngActiveDoc, "where" & vbTab, "where" & vbTab, "bwt_BodyN2", "bwt__C2")
    Call ReplaceStyledText(rngActiveDoc, vbTab, vbTab, "bwt__C2", ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal)
  Else
    Call ReplaceStyledText(rngActiveDoc, "(?)", "\1", "bwt__C2", ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal, True)
  End If
End Sub
Sub StyleC2_ApplyToWhereWord()
  Dim rngActiveDoc As Range
  Set rngActiveDoc = ActiveDocument.Range
  Call ReplaceStyledText(rngActiveDoc, "where" & vbTab, "where" & vbTab, "bwt_BodyN1", "bwt__C2")
  Call ReplaceStyledText(rngActiveDoc, vbTab, vbTab, "bwt__C2", ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal)
  Call ReplaceStyledText(rngActiveDoc, "where" & vbTab, "where" & vbTab, "bwt_BodyN2", "bwt__C2")
  Call ReplaceStyledText(rngActiveDoc, vbTab, vbTab, "bwt__C2", ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal)
End Sub
Sub StyleC2_RemoveFromText()
  Dim rngActiveDoc As Range
  Set rngActiveDoc = ActiveDocument.Range
  Call ReplaceStyledText(rngActiveDoc, "(?)", "\1", "bwt__C2", ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal, True)
End Sub
Public Sub ReplaceStyledText( _
  rngR As Word.Range, _
  sTextFind As String, _
  sTextReplacement As String, _
  sStyleFind As String, _
  sStyleReplacement As String, _
  Optional blnWildcards As Boolean)
  With rngR.Find
    .ClearFormatting
    .Style = ActiveDocument.Styles(sStyleFind)
    .Replacement.ClearFormatting
    .Replacement.Style = ActiveDocument.Styles(sStyleReplacement)
    .Text = sTextFind
    .Replacement.Text = sTextReplacement
    .Wrap = wdFindContinue
    .MatchWildcards = blnWildcards
    .Execute Replace:=wdReplaceAll
  End With
End Sub
Public Sub ApplyPrimitiveSpacingToNote(blnApply As Boolean)
  Call DefineStylesP
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  With rngR.Find
    .ClearFormatting
    .Text = "Примечани"
    .MatchCase = True
    .Replacement.ClearFormatting
    .Replacement.Text = "Примечани"
    If blnApply Then
      .Replacement.Style = ActiveDocument.Styles(g_strCharacterStyleNote)
    Else
      .Replacement.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
    End If
    .Execute Replace:=wdReplaceAll
  End With
  rngR.Select
End Sub
Public Sub ApplySpacingToNoteBasedOnRange()
  Dim blnApply As Boolean
  blnApply = False
  blnApply = True
  Dim s As String
  s = "Примечани"
  Call DefineStylesP
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  Dim lngStart As Long
  Dim lngEnd As Long
  lngStart = rngR.Start
  lngEnd = rngR.End
  With rngR.Find
    .ClearFormatting
    .Text = s
    .MatchCase = True
    .Wrap = wdFindStop
  End With
  Do
    If rngR.Find.Execute Then
      If rngR.End <= lngEnd Then
        rngR.Start = rngR.Paragraphs(1).Range.Start
        rngR.End = rngR.Paragraphs(1).Range.End
        If rngR.Text Like s & "*" Then
          If Not Selection.Information(wdWithInTable) Then
            rngR.Select
            If rngR.Text Like s & "е" & "*" Then
              Call ApplyIfExistStyle(g_strStyleNote1)
            ElseIf rngR.Text Like s & "я" & "*" Then
              Call ApplyIfExistStyle(g_strStyleNote2)
            End If
          End If
          Dim nFontSize As Single
          nFontSize = Selection.Range.Font.Size
          If rngR.Text Like s & "е" & "*" _
          Or rngR.Text Like s & "я" & "*" Then
            ActiveDocument.Range(rngR.Start, rngR.Start + Len(s) + 1).Select
          Else
            ActiveDocument.Range(rngR.Start, rngR.Start + Len(s)).Select
          End If
          Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
          If blnApply Then
            If ActiveDocument.Styles(g_strCharacterStyleNote).Font.Spacing > 0 Then
              ActiveDocument.Range(rngR.Start, rngR.Start + Len(s)).Select
            Else
            End If
          Else
          End If
          Call ApplyIfExistStyle(g_strCharacterStyleNote)
          If Selection.Range.Font.Size <> nFontSize Then
            Selection.Font.Size = nFontSize
          End If
        End If
        rngR.Start = rngR.End
        rngR.End = lngEnd
      End If
    Else
      Exit Do
    End If
  Loop
  ActiveDocument.Range(lngStart, lngEnd).Select
End Sub
Sub Test_EndOfCell()
  Dim sText As String
  sText = Selection.Paragraphs(1).Range.Text
  If VBA.Right(sText, 2) = VBA.Chr(13) & VBA.Chr(7) Then
    Debug.Print "Выделение в ячейке"
  Else
    Debug.Print "Нет"
  End If
End Sub
Sub ClearCharacterStyleNoteExample()
  Application.ScreenUpdating = False
  Call DefineStylesP
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  Dim lngStart As Long
  Dim lngEnd As Long
  lngStart = rngR.Start
  lngEnd = rngR.End
  rngR.Collapse wdCollapseStart
  With rngR.Find
    .ClearFormatting
    .Style = ActiveDocument.Styles(g_strCharacterStyleNote)
    .Text = ""
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindStop
    .Format = True
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Do
    If rngR.Find.Execute Then
      If rngR.End <= lngEnd Then
        rngR.Select
        Selection.ClearFormatting
        rngR.Collapse wdCollapseEnd
      Else
        Exit Do
      End If
    Else
      Exit Do
    End If
  Loop
  rngR.Start = lngStart
  rngR.End = lngStart
  rngR.Find.Style = ActiveDocument.Styles(g_strCharacterStyleExample)
  Do
    If rngR.Find.Execute Then
      If rngR.End <= lngEnd Then
        rngR.Select
        Selection.ClearFormatting
        rngR.Collapse wdCollapseEnd
      Else
        Exit Do
      End If
    Else
      Exit Do
    End If
  Loop
  rngI.Select
  If rngI.End - rngI.Start < 2 Then
    Selection.WholeStory
  End If
End Sub
Public Sub ApplySpacingToNote(blnApply As Boolean, rngI As Range)
  Application.ScreenUpdating = False
  Dim rngR As Range
  If rngI.End - rngI.Start < 2 Then
    Set rngR = ActiveDocument.Range
  Else
    Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  End If
  Dim sText As String
  Dim blnKeepWithNext As Boolean
  Dim nFontSize As Single
  Call DefineStylesP
  Dim blnDirectFormat As Boolean
  With ActiveDocument.Styles(g_strStyleNote1).ParagraphFormat
    If .SpaceBefore > 0 And .SpaceAfter > 0 Then
      blnDirectFormat = True
    Else
      blnDirectFormat = False
    End If
  End With
  Dim nStyleNoteSpacing As Single
  Dim nStyleExampleSpacing As Single
  Dim blnStyleExampleBold As Boolean
  On Error Resume Next
  nStyleNoteSpacing = ActiveDocument.Styles(g_strCharacterStyleNote).Font.Spacing
  nStyleExampleSpacing = ActiveDocument.Styles(g_strCharacterStyleExample).Font.Spacing
  blnStyleExampleBold = ActiveDocument.Styles(g_strCharacterStyleExample).Font.Bold
  On Error GoTo 0
  Dim lngStart As Long
  Dim lngEnd As Long
  lngStart = rngR.Start
  lngEnd = rngR.End
  Call MemorySelectionFind(False)
  With Selection.Find
    .ClearFormatting
    .Forward = True
    .Text = "Примечани"
    .MatchCase = True
    .Wrap = wdFindStop
  End With
  Do
    If Selection.Find.Execute Then
      If Selection.Range.End <= lngEnd Then
        If Selection.Paragraphs(1).Range.Text Like "Примечани*" Then
          sText = Selection.Paragraphs(1).Range.Text
          If (sText Like "Примечания*" And Len(sText) < Len("Примечания:   ")) _
          Or (Not (sText Like "Примечани[ея] [а-яё]*") And Len(sText) > Len("Примечание - Текст")) Then
            If Not Selection.Information(wdWithInTable) Then
              Selection.Paragraphs(1).Range.Select
              sText = Selection.Paragraphs(1).Range.Text
              If sText Like "Примечание*" Then
                Call ApplyIfExistStyle(g_strStyleNote1)
              ElseIf sText Like "Примечания*" Then
                If blnDirectFormat Then
                  Call ApplyIfExistStyle(g_strStyleNote1)
                  Selection.Paragraphs(1).Range.ParagraphFormat.KeepWithNext = True
                Else
                  Call ApplyIfExistStyle(g_strStyleNote2)
                End If
              End If
            End If
            sText = Replace(sText, " ", "")
            sText = Replace(sText, "Примечания", "", 1, 1)
            sText = Replace(sText, "Примечание", "", 1, 1)
            If sText = VBA.Chr(13) & VBA.Chr(7) Then
            Else
              nFontSize = Selection.Range.Font.Size
              Set rngR = Selection.Paragraphs(1).Range
              If rngR.Text Like "Примечание*" _
              Or rngR.Text Like "Примечания*" Then
                ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примечания")).Select
                Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
              End If
              If blnApply Then
                If nStyleNoteSpacing > 0 Then
                  ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примечани")).Select
                End If
                Call ApplyIfExistStyle(g_strCharacterStyleNote)
                If nStyleNoteSpacing > 0 Then
                  ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примечания")).Select
                End If
                If Selection.Range.Font.Size <> nFontSize Then
                  Selection.Font.Size = nFontSize
                End If
              Else
                If Selection.Range.Font.Size <> nFontSize Then
                  Selection.Font.Size = nFontSize
                End If
              End If
            End If
          End If
        End If
        Set rngR = Selection.Paragraphs(1).Range
        rngR.Collapse wdCollapseEnd
        rngR.Select
      End If
    Else
      Exit Do
    End If
  Loop
  Dim blnPlural As Boolean
  rngI.Select
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  With Selection.Find
    .ClearFormatting
    .Forward = True
    .Text = "Пример"
    .MatchCase = True
    .Wrap = wdFindStop
  End With
  Do
    If Selection.Find.Execute Then
      If Selection.Range.End <= lngEnd Then
        If Selection.Paragraphs(1).Range.Text Like "Пример*" Then
          sText = Selection.Paragraphs(1).Range.Text
          If (sText Like "Примеры*" And Len(sText) < Len("Примеры:   ")) _
          Or (Not (sText Like "Пример[ аоы][ а-яё]*") And Len(sText) > Len("Пример - Текст")) _
          Or (sText Like "Пример*" And Len(sText) < Len("Пример:   ")) Then
            If Not Selection.Information(wdWithInTable) Then
              Selection.Paragraphs(1).Range.Select
              sText = Selection.Paragraphs(1).Range.Text
              If sText Like "Примеры*" _
              Or Replace(sText, " ", "") = "Пример" & VBA.Chr(13) Then
                If blnDirectFormat Then
                  Call ApplyIfExistStyle(g_strStyleExample1)
                  Selection.Paragraphs(1).Range.ParagraphFormat.KeepWithNext = True
                Else
                  Call ApplyIfExistStyle(g_strStyleExample2)
                End If
              Else
                blnKeepWithNext = Selection.Paragraphs(1).Range.ParagraphFormat.KeepWithNext
                If blnDirectFormat Then
                  Call ApplyIfExistStyle(g_strStyleExample1)
                  Selection.Paragraphs(1).Range.ParagraphFormat.KeepWithNext = blnKeepWithNext
                Else
                  If blnKeepWithNext Then
                    Call ApplyIfExistStyle(g_strStyleExample2)
                  Else
                    Call ApplyIfExistStyle(g_strStyleExample1)
                  End If
                End If
              End If
            End If
            sText = Replace(sText, " ", "")
            sText = Replace(sText, "Примеры", "", 1, 1)
            sText = Replace(sText, "Пример", "", 1, 1)
            If sText = VBA.Chr(13) & VBA.Chr(7) Then
            Else
              nFontSize = Selection.Range.Font.Size
              Set rngR = Selection.Paragraphs(1).Range
              If rngR.Text Like "Примеры*" Then
                ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примеры")).Select
                blnPlural = True
              Else
                ActiveDocument.Range(rngR.Start, rngR.Start + Len("Пример")).Select
                blnPlural = False
              End If
              Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
              If blnApply Then
                If nStyleExampleSpacing > 0 Then
                  If blnPlural Then
                    ActiveDocument.Range(rngR.Start, rngR.Start + Len("Пример")).Select
                  Else
                    ActiveDocument.Range(rngR.Start, rngR.Start + Len("Приме")).Select
                  End If
                End If
                If blnStyleExampleBold Then
                  If Selection.Font.Bold = False Then
                    Call ApplyIfExistStyle(g_strCharacterStyleExample)
                  End If
                ElseIf nStyleExampleSpacing > 0 Then
                  Call ApplyIfExistStyle(g_strCharacterStyleExample)
                Else
                End If
                If nStyleExampleSpacing > 0 Then
                  If blnPlural Then
                    ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примеры")).Select
                  Else
                    ActiveDocument.Range(rngR.Start, rngR.Start + Len("Пример")).Select
                  End If
                End If
                If Selection.Range.Font.Size <> nFontSize Then
                  Selection.Font.Size = nFontSize
                End If
              Else
                If Selection.Range.Font.Size <> nFontSize Then
                  Selection.Font.Size = nFontSize
                End If
              End If
            End If
          End If
        End If
        Set rngR = Selection.Paragraphs(1).Range
        rngR.Collapse wdCollapseEnd
        rngR.Select
      End If
    Else
      Exit Do
    End If
  Loop
  Call MemorySelectionFind(True)
  If blnApply Then
    Call FormatParAfterNotesWord(rngI)
  End If
  rngI.Select
  If rngI.End - rngI.Start < 2 Then
    Selection.WholeStory
  End If
End Sub
Public Sub ApplyItalicToLat(iMode As Integer)
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  With rngR.Find
    .ClearFormatting
    .Font.Italic = False
    .Text = "([A-Za-z])"
    .Replacement.ClearFormatting
    .Replacement.Font.Italic = True
    .Replacement.Text = "\1"
    .Format = True
    .MatchWildcards = True
    .Execute Replace:=wdReplaceAll
  End With
  If iMode = 2 Then
    With rngR.Find
      .ClearFormatting
      .Font.Italic = True
      .Text = "([!A-Za-z])"
      .Replacement.ClearFormatting
      .Replacement.Font.Italic = False
      .Replacement.Text = "\1"
      .Format = True
      .MatchWildcards = True
      .Execute Replace:=wdReplaceAll
    End With
  End If
  rngR.Select
End Sub
Sub ApplyItalicToLat2()
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  Dim C As Variant
  For Each C In rngR.Characters
    If C Like "[A-Za-z]" Then
      If C.Font.Italic = False Then
        C.Font.Italic = True
      End If
    End If
  Next C
End Sub
Public Sub DeleteNoobSpacesBeforeRef()
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  With rngR.Find
    .ClearFormatting
    .Text = " ^s"
    .Replacement.ClearFormatting
    .Replacement.Text = "^s"
    .Execute Replace:=wdReplaceAll
  End With
  rngR.Select
End Sub
Sub RepairAllBookmarks1()
  Dim bmk As Bookmark
  Dim sName As String
  Dim rngR As Range
  For Each bmk In ActiveDocument.Bookmarks
    If bmk.Range.Paragraphs.Count > 1 Then
      sName = bmk.Name
      Set rngR = ActiveDocument.Bookmarks(sName).Range
      Set rngR = rngR.Paragraphs(rngR.Paragraphs.Count).Range
      Set rngR = ActiveDocument.Range(rngR.Start, rngR.End - 1)
      If ActiveDocument.Bookmarks.Exists(sName) Then
        ActiveDocument.Bookmarks(sName).Delete
      End If
      ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sName
    End If
  Next
End Sub
Sub testBook()
  Debug.Print ActiveDocument.Bookmarks("d1").Range.Paragraphs.Count
End Sub
Sub RepairAllBookmarks2()
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    Selection.WholeStory
    Set rngR = Selection.Range
  End If
  Dim bmk As Bookmark
  Dim sName As String
  Dim rngB As Range
  Dim blnHiddenBookmarksWereShowed
  If ActiveDocument.Bookmarks.ShowHidden = False Then
    ActiveDocument.Bookmarks.ShowHidden = True
    blnHiddenBookmarksWereShowed = False
  Else
    blnHiddenBookmarksWereShowed = True
  End If
  For Each bmk In rngR.Bookmarks
      If bmk.Name <> sName Then
        sName = bmk.Name
        Set rngB = ActiveDocument.Bookmarks(sName).Range
        If rngB.End > 0 Then
          If bmk.Range.Paragraphs.Count > 1 _
          Or ActiveDocument.Range(rngB.End - 1, rngB.End) = VBA.Chr(13) Then
            Set rngB = rngB.Paragraphs(1).Range
            Set rngB = ActiveDocument.Range(rngB.Start, rngB.End - 1)
            If ActiveDocument.Bookmarks.Exists(sName) Then
              ActiveDocument.Bookmarks(sName).Delete
            End If
            ActiveDocument.Bookmarks.Add Range:=rngB, Name:=sName
          End If
        Else
          ActiveDocument.Bookmarks(sName).Delete
        End If
      End If
  Next
  ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
  rngR.Select
End Sub
Sub SelectTextOfStyleSlow1()
  Call DefineStylesP
  Dim sStyleName As String
  sStyleName = Selection.Paragraphs(1).Style
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim lngStart As Long
  Dim lngEnd As Long
  lngStart = rngR.Start
  lngEnd = rngR.End
  Set rngR = Selection.Paragraphs(1).Range
  Dim lngParNo As Long
  lngParNo = ActiveDocument.Range(End:=rngR.End).Paragraphs.Count
  Dim k As Long
  For k = lngParNo To 1 Step -1
    If ActiveDocument.Paragraphs(k).Style <> sStyleName Then
      lngStart = ActiveDocument.Paragraphs(k + 1).Range.Start
      Exit For
    End If
  Next k
  If k = 0 Then
    lngStart = 0
  End If
  For k = lngParNo To ActiveDocument.Paragraphs.Count
    If ActiveDocument.Paragraphs(k).Style <> sStyleName Then
      lngEnd = ActiveDocument.Paragraphs(k - 1).Range.End
      Exit For
    End If
  Next k
  If k = ActiveDocument.Paragraphs.Count + 1 Then
    lngEnd = ActiveDocument.Range.End
  End If
  rngR.SetRange lngStart, lngEnd
  rngR.Select
End Sub
Sub SelectTextOfStyleSlow2()
  Dim sStyleName As String
  sStyleName = Selection.Paragraphs(1).Style
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  Dim lngParNo1 As Long
  Dim lngParNo2 As Long
  Dim lngParNoIni As Long
  Dim lngStart As Long
  Dim lngEnd As Long
  lngParNo1 = ActiveDocument.Range(End:=rngR.End).Paragraphs.Count
  lngParNoIni = lngParNo1
  rngR.Find.Style = ActiveDocument.Styles(sStyleName)
  rngR.Find.Forward = False
  Do While rngR.Find.Execute
    lngParNo2 = ActiveDocument.Range(End:=rngR.End).Paragraphs.Count
    If lngParNo1 - lngParNo2 > 1 Then
      lngStart = ActiveDocument.Paragraphs(lngParNo1).Range.Start
      Exit Do
    Else
      lngParNo1 = lngParNo2
    End If
  Loop
  If lngStart = 0 Then
    lngStart = rngR.Start
  End If
  With ActiveDocument.Paragraphs(lngParNoIni).Range
    rngR.SetRange .Start, .End
  End With
  lngParNo1 = lngParNoIni
  rngR.Find.Forward = True
  Do While rngR.Find.Execute
    lngParNo2 = ActiveDocument.Range(End:=rngR.End).Paragraphs.Count
    If lngParNo2 - lngParNo1 > 1 Then
      lngEnd = ActiveDocument.Paragraphs(lngParNo1).Range.End
      Exit Do
    Else
      lngParNo1 = lngParNo2
    End If
  Loop
  If lngEnd = 0 Then
    lngEnd = ActiveDocument.Range.End
  End If
  ActiveDocument.Range(lngStart, lngEnd).Select
End Sub
Sub SelectTextOfStyleFast(Optional blnAbove As Boolean = True, Optional blnBelow As Boolean = True)
  If blnAbove = False _
  And blnBelow = False Then
    blnAbove = True
    blnBelow = True
  End If
  Dim sStyleName As String
  sStyleName = Selection.Paragraphs(1).Style
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  Dim lngParPos1 As Long
  Dim lngParPos2 As Long
  Dim lngParNoIni As Long
  Dim lngStart As Long
  Dim lngEnd As Long
  lngParPos1 = rngR.Start
  lngParNoIni = ActiveDocument.Range(End:=rngR.End).Paragraphs.Count
  rngR.Find.Style = ActiveDocument.Styles(sStyleName)
  If blnAbove Then
    rngR.Find.Forward = False
    Do While rngR.Find.Execute
      lngParPos2 = rngR.End
      If lngParPos2 <> lngParPos1 Then
        Exit Do
      Else
        lngParPos1 = rngR.Start
      End If
    Loop
  End If
  lngStart = lngParPos1
  With ActiveDocument.Paragraphs(lngParNoIni).Range
    rngR.SetRange .Start, .End
  End With
  lngParPos1 = rngR.End
  If blnBelow Then
    rngR.Find.Forward = True
    Do While rngR.Find.Execute
      lngParPos2 = rngR.Start
      If lngParPos2 <> lngParPos1 Then
        Exit Do
      Else
        lngParPos1 = rngR.End
      End If
    Loop
  End If
  lngEnd = lngParPos1
  ActiveDocument.Range(lngStart, lngEnd).Select
End Sub
Sub SelectBib()
  Call DefineStylesP
  Dim sStyleName As String
  sStyleName = Selection.Paragraphs(1).Style
  Select Case sStyleName
    Case g_strStyleBibliography, g_strStyleBibliographyAH, g_strStyleBibliographyAlt, g_strStyleBibliographyAHAlt
    Case Else
      MsgBox "Щелкните по абзацу, к которому применен один из четырех стилей:" _
        & vbCrLf & g_strStyleBibliography _
        & vbCrLf & g_strStyleBibliographyAH _
        & vbCrLf & g_strStyleBibliographyAlt _
        & vbCrLf & g_strStyleBibliographyAHAlt
      Exit Sub
  End Select
  Dim rngR As Range
  Set rngR = Selection.Range
  rngR.Find.Style = ActiveDocument.Styles(sStyleName)
  rngR.Find.Forward = False
  Do While rngR.Find.Execute
  Loop
  Dim lngStart As Long
  lngStart = rngR.Start
  rngR.Find.Forward = True
  Do While rngR.Find.Execute
  Loop
  Dim lngEnd As Long
  lngEnd = rngR.End
  ActiveDocument.Range(lngStart, lngEnd).Select
End Sub
Sub FindBib(blnForward As Boolean)
  Call DefineStylesP
  Dim vStyle(1 To 4) As String
  vStyle(1) = g_strStyleBibliography
  vStyle(2) = g_strStyleBibliographyAH
  vStyle(3) = g_strStyleBibliographyAlt
  vStyle(4) = g_strStyleBibliographyAHAlt
  Dim k As Integer
  Dim sStyleName As String
  Dim blnFound As Boolean
  Dim rngR As Range
  Set rngR = Selection.Range
  If blnForward Then
    rngR.Collapse wdCollapseEnd
    rngR.Find.Forward = True
  Else
    rngR.Collapse wdCollapseStart
    rngR.Find.Forward = False
  End If
  Dim lngInitialStart As Long
  lngInitialStart = rngR.Start
  Dim lngStart As Long
  For k = 1 To UBound(vStyle)
    sStyleName = vStyle(k)
    rngR.Find.Style = ActiveDocument.Styles(sStyleName)
    If rngR.Find.Execute Then
      blnFound = True
      If lngStart = 0 Then
        lngStart = rngR.Start
      End If
      If (blnForward = True And rngR.Start < lngStart) _
      Or (blnForward = False And rngR.Start > lngStart) Then
        lngStart = rngR.Start
      End If
      rngR.SetRange lngInitialStart, lngInitialStart
    End If
  Next k
  If blnFound Then
    rngR.SetRange lngStart, lngStart
    rngR.SetRange lngStart, rngR.Paragraphs(1).Range.End
    rngR.Select
  End If
End Sub
Sub test_select_field()
  Selection.Fields.ToggleShowCodes
  Selection.Extend
  Selection.Extend
  Selection.Fields.Update
  Debug.Print Selection.Fields.Count
End Sub
Sub RepairBookmarkInRef()
  Dim rngR As Range
  Set rngR = Selection.Range
  Set rngR = ActiveDocument.Range(rngR.Start, rngR.Start + 2)
  If rngR.Fields.Count = 0 Then
    Selection.Fields.ToggleShowCodes
    Selection.Extend
    Selection.Extend
    Selection.Fields.Update
    Set rngR = Selection.Range
    If rngR.Fields.Count = 0 Then
      MsgBox "Щелкните по перекрестной ссылке или слева от неё!"
      Selection.Collapse wdCollapseStart
      Exit Sub
    End If
  End If
  Dim F As Field
  Set F = rngR.Fields(1)
  If F.Type <> wdFieldRef And F.Type <> wdFieldPageRef Then
    MsgBox "Щелкните по перекрестной ссылке или слева от неё!"
    Selection.Collapse wdCollapseStart
    Exit Sub
  End If
  Dim sBookmark As String
  sBookmark = fncGetBookmark(F.Code)
  Call MemoryRefBookmark(False, sBookmark)
  Set rngR = ActiveDocument.Bookmarks(sBookmark).Range
  Dim iLevel As Integer
  Dim rngPar2 As Range
  F.Update
  If F.Code Like "*_Ref* \n \h \t *" Then
    Do While rngR.Paragraphs.Count > 1
      If F.result = "0" Then
        iLevel = 0
      Else
        iLevel = fncGetHeadingLevel(F.result)
      End If
      Select Case iLevel
        Case 1, 2, 3, 4, 5, 7, 8, -1, -2, -3, -4, -5
          Set rngR = rngR.Paragraphs(1).Range
          Set rngR = ActiveDocument.Range(rngR.Start, rngR.End - 1)
        Case Else
          Set rngPar2 = rngR.Paragraphs(2).Range
          Set rngR = ActiveDocument.Range(rngPar2.Start, rngR.End)
      End Select
      If ActiveDocument.Bookmarks.Exists(sBookmark) Then
        ActiveDocument.Bookmarks(sBookmark).Delete
      End If
      ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
      F.Update
    Loop
    Set rngR = rngR.Paragraphs(1).Range
    Set rngR = ActiveDocument.Range(rngR.Start, rngR.End - 1)
    If ActiveDocument.Bookmarks.Exists(sBookmark) Then
      ActiveDocument.Bookmarks(sBookmark).Delete
    End If
    ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
    F.Update
  ElseIf F.Code Like "*_Ref* \h *" _
  And Not F.Code Like "*_Ref* \n \h \t *" _
  And Not F.Code Like "*PAGEREF*_Ref* \h *" Then
    Dim s As String
    Dim k As Integer
    Dim blnExitSub As Boolean
    s = F.result
    blnExitSub = True
    For k = 1 To Len(s)
      If VBA.Mid(s, k, 1) Like "[A-ZА-Я0-9]" Then
        blnExitSub = False
        Exit For
      End If
    Next
    If k = 1 Or blnExitSub Then
      Exit Sub
    End If
    Set rngR = ActiveDocument.Bookmarks(sBookmark).Range
    With rngR.Find
      If rngR.End - rngR.Start > 1 Then
        .ClearFormatting
        .Text = "^w"
        .Replacement.Text = ""
        .Execute Replace:=wdReplaceAll
      End If
    End With
    rngR.InsertBefore VBA.ChrW(160)
    Set rngR = ActiveDocument.Range(rngR.Start + 1, rngR.End)
    If ActiveDocument.Bookmarks.Exists(sBookmark) Then
      ActiveDocument.Bookmarks(sBookmark).Delete
    End If
    ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
    F.Update
  End If
  Selection.Collapse wdCollapseStart
End Sub
Sub TestRngDelete()
  Dim rngR As Range
  Set rngR = Selection.Range
  With rngR.Find
    If rngR.End - rngR.Start > 1 Then
      .ClearFormatting
      .Text = "?"
      .Replacement.Text = ""
      .MatchWildcards = True
      .Execute Replace:=wdReplaceAll
    Else
      rngR.Delete
    End If
  End With
End Sub
Sub MemoryRefBookmark(blnRead As Boolean, varBookmark)
  Static V1
  If IsEmpty(V1) Then V1 = ""
  If blnRead Then
    varBookmark = V1
  Else
    V1 = varBookmark
  End If
End Sub
Sub BookmarkInRefOperations(sMode As String)
  Dim rngR As Range
  Dim sBookmark As String
  Dim sAuxBookmark As String
  sAuxBookmark = "_Aux_BWT_Return_Bookmark"
  Select Case sMode
    Case "Select"
      Set rngR = Selection.Range
      Set rngR = ActiveDocument.Range(rngR.Start, rngR.Start + 2)
      If rngR.Fields.Count = 0 Then
        Selection.Fields.ToggleShowCodes
        Selection.Extend
        Selection.Extend
        Selection.Fields.Update
        Set rngR = Selection.Range
        If rngR.Fields.Count = 0 Then
          MsgBox "Щелкните по перекрестной ссылке или слева от неё!"
          Selection.Collapse wdCollapseStart
          Exit Sub
        End If
      End If
      Dim F As Field
      Set F = rngR.Fields(1)
      If F.Type <> wdFieldRef And F.Type <> wdFieldPageRef Then
        MsgBox "Щелкните по перекрестной ссылке или слева от неё!"
        Selection.Collapse wdCollapseStart
        Exit Sub
      End If
      sBookmark = fncGetBookmark(F.Code)
      Call MemoryRefBookmark(False, sBookmark)
      If ActiveDocument.Bookmarks.Exists(sAuxBookmark) Then
        ActiveDocument.Bookmarks(sAuxBookmark).Delete
      End If
      ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sAuxBookmark
      Set rngR = ActiveDocument.Bookmarks(sBookmark).Range
      rngR.Select
    Case "Add"
      Call MemoryRefBookmark(True, sBookmark)
      If sBookmark = "" Then
        MsgBox "Сначала закладку надо сохранить в оперативную память с помощью кнопки слева:""Выд"" или ""Авто исп.""!"
      Else
        Set rngR = Selection.Range
        If ActiveDocument.Bookmarks.Exists(sBookmark) Then
          ActiveDocument.Bookmarks(sBookmark).Delete
        End If
        ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
      End If
    Case "Return"
      If ActiveDocument.Bookmarks.Exists(sAuxBookmark) Then
        ActiveDocument.Bookmarks(sAuxBookmark).Select
        Selection.Collapse wdCollapseStart
        Selection.Paragraphs(1).Range.Fields.Update
      End If
  End Select
End Sub
Sub TestCharactersCount()
  Dim rngInitial As Range
  Set rngInitial = Selection.Range
  Debug.Print rngInitial.Characters.Count
End Sub
Sub ReplaceHyphenByDash()
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    MsgBox "Выделите не менее двух символов!"
    Exit Sub
  End If
  Dim A() As String
  ReDim A(1 To 4)
  A(1) = "-"
  A(2) = VBA.Chr(30)
  A(3) = VBA.ChrW(8210)
  A(4) = VBA.ChrW(8722)
  Dim k As Integer
  For k = 1 To UBound(A)
    With rngR.Find
      .Text = A(k)
      .Replacement.Text = VBA.ChrW(8211)
      .Execute Replace:=wdReplaceAll
    End With
  Next k
End Sub
Sub ReplaceDashByHyphen()
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    MsgBox "Выделите не менее двух символов!"
    Exit Sub
  End If
  Dim A() As String
  ReDim A(1 To 4)
  A(1) = VBA.ChrW(8211)
  A(2) = VBA.ChrW(8210)
  A(3) = VBA.ChrW(8722)
  A(4) = VBA.Chr(30)
  Dim k As Integer
  For k = 1 To UBound(A)
    With rngR.Find
      .Text = A(k)
      .Replacement.Text = "-"
      .Execute Replace:=wdReplaceAll
    End With
  Next k
End Sub
Sub SimpleReplaceAll(sText As String, sReplacementText As String, Optional blnMatchWildcards As Boolean)
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    MsgBox "Выделите не менее двух символов!"
    Exit Sub
  End If
  With rngR.Find
    .Text = sText
    .Replacement.Text = sReplacementText
    .MatchWildcards = blnMatchWildcards
    .Execute Replace:=wdReplaceAll
  End With
End Sub
Sub ReplaceTabByDash()
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.End - rngR.Start < 2 Then
    MsgBox "Выделите не менее двух символов!"
    Exit Sub
  End If
  Dim A() As String
  ReDim A(1 To 11)
  A(1) = vbTab & vbTab
  A(2) = vbTab & "-" & vbTab
  A(3) = vbTab & VBA.Chr(30) & vbTab
  A(4) = vbTab & VBA.ChrW(8210) & vbTab
  A(5) = vbTab & VBA.ChrW(8211) & vbTab
  A(6) = vbTab & VBA.ChrW(8722) & vbTab
  A(7) = " - "
  A(8) = " " & VBA.Chr(30) & " "
  A(9) = " " & VBA.ChrW(8210) & " "
  A(10) = " " & VBA.ChrW(8722) & " "
  A(11) = vbTab
  Dim k As Integer
  For k = 1 To UBound(A)
    With rngR.Find
      .Text = A(k)
      .Replacement.Text = " – "
      .Execute Replace:=wdReplaceAll
    End With
  Next k
  With rngR.Find
    .Text = "  "
    .Replacement.Text = " "
    .Execute Replace:=wdReplaceAll
  End With
End Sub
Sub ConvertTableAbbToText()
  With Selection
    If .Information(wdWithInTable) Then
      .Tables(1).Range.Select
      .Copy
      .InsertRowsBelow 1
      .Rows.ConvertToText Separator:=wdSeparateByTabs
      Dim rngR As Range
      Set rngR = Selection.Paragraphs(1).Range
      Set rngR = ActiveDocument.Range(rngR.Start, rngR.End - 1)
      With rngR.Find
        If rngR.End - rngR.Start > 1 Then
          .ClearFormatting
          .Text = "?"
          .Replacement.Text = ""
          .MatchWildcards = True
          .Execute Replace:=wdReplaceAll
        End If
      End With
      .Collapse wdCollapseStart
      .PasteAndFormat (wdFormatPlainText)
    Else
      MsgBox "Щелкните по таблице!"
      Exit Sub
    End If
  End With
  Set rngR = ActiveDocument.Range(rngR.Start, Selection.Range.End)
  rngR.Select
  Call ReplaceTabByDash
  Call DefineStylesP
  Call ApplyBwtStyle(g_strStyleBT)
End Sub
Sub AddMergeformatToRef(blnAdd As Boolean)
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
  Dim rngR As Range
  Dim iFontSize As Integer
  Dim blnItalic As Boolean
  Dim blnBold As Boolean
  If Selection.Range.End - Selection.Range.Start < 2 Then
    lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
    For Each rngStory In ActiveDocument.StoryRanges
      Do
        On Error Resume Next
        For Each F In rngStory.Fields
          With F
            If .Type = wdFieldRef _
            Or .Type = wdFieldPageRef Then
              If blnAdd Then
                If Not .Code Like "* MERGEFORMAT*" Then
                  .Code.Text = .Code & " \* MERGEFORMAT "
                  .Update
                  .Select
                  Selection.Collapse
                  iFontSize = Selection.Font.Size
                  blnBold = Selection.Font.Bold
                  .Select
                  Selection.Font.Size = iFontSize
                  Selection.Font.Bold = blnBold
                End If
              Else
                If .Code Like "* MERGEFORMAT*" Then
                  .Code.Text = Replace(.Code, " \* MERGEFORMAT ", "")
                  .Update
                End If
              End If
            End If
          End With
        Next F
        Select Case rngStory.StoryType
          Case 6, 7, 8, 9, 10, 11
            If rngStory.ShapeRange.Count > 0 Then
              For Each oShp In rngStory.ShapeRange
                If oShp.TextFrame.HasText Then
                  For Each F In oShp.TextFrame.TextRange
                    With F
                      If .Type = wdFieldRef _
                      Or .Type = wdFieldPageRef Then
                        If blnAdd Then
                          If Not .Code Like "* MERGEFORMAT*" Then
                            .Code.Text = .Code & " \* MERGEFORMAT "
                            .Update
                            .Select
                            Selection.Collapse
                            iFontSize = Selection.Font.Size
                            blnBold = Selection.Font.Bold
                            .Select
                            Selection.Font.Size = iFontSize
                            Selection.Font.Bold = blnBold
                          End If
                        Else
                          If .Code Like "* MERGEFORMAT*" Then
                            .Code.Text = Replace(.Code, " \* MERGEFORMAT ", "")
                            .Update
                          End If
                        End If
                      End If
                    End With
                  Next F
                End If
              Next
            End If
          Case Else
        End Select
        On Error GoTo 0
        Set rngStory = rngStory.NextStoryRange
      Loop Until rngStory Is Nothing
    Next
  Else
    Set rngR = Selection.Range
    For Each F In rngR.Fields
      With F
        If .Type = wdFieldRef _
        Or .Type = wdFieldPageRef Then
          If blnAdd Then
            If Not .Code Like "* MERGEFORMAT*" Then
              .Code.Text = .Code & " \* MERGEFORMAT "
              .Update
              .Select
              Selection.Collapse
              iFontSize = Selection.Font.Size
              blnBold = Selection.Font.Bold
              .Select
              Selection.Font.Size = iFontSize
              Selection.Font.Bold = blnBold
            End If
          Else
            If .Code Like "* MERGEFORMAT*" Then
              .Code.Text = Replace(.Code, " \* MERGEFORMAT ", "")
              .Update
            End If
          End If
        End If
      End With
    Next F
  End If
End Sub
Sub MakeTextNonbreaking()
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.Characters.Count < 3 Then
    MsgBox "Выделите как минимум 3 символа!"
  End If
  Dim sIn As String
  sIn = rngR.Text
  sIn = Replace(sIn, VBA.Chr(13), "")
  sIn = VBA.Trim(sIn)
  Dim s As String
  s = sIn
  s = Replace(s, " ", VBA.ChrW(160))
  s = Replace(s, "-", VBA.Chr(30))
  s = Replace(s, VBA.ChrW(8210), VBA.Chr(30))
  s = Replace(s, VBA.ChrW(8211), VBA.Chr(30))
  s = Replace(s, VBA.ChrW(8722), VBA.Chr(30))
  rngR.WholeStory
  With rngR.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Replacement.Font.Italic = False
    .Wrap = wdFindContinue
    .MatchCase = True
    .Text = sIn
    .Replacement.Text = s
    .Execute Replace:=wdReplaceAll
  End With
End Sub
Sub TestSelectionInformation()
  If Selection.Information(wdInFieldResult) Then
    Debug.Print "dsfsdafsadf"
  End If
End Sub
Sub SelectBetweenBrackets(sBracket As String, Optional blnSuccess As Boolean)
  blnSuccess = True
  If Selection.Information(wdInFieldResult) Then
    Exit Sub
  End If
  Dim s As String
  s = VBA.Left(Selection.Range.Text, 1)
  Dim sOpenBracket As String
  Select Case sBracket
    Case "]"
      sOpenBracket = "["
    Case ")"
      sOpenBracket = "("
  End Select
  If s <> sOpenBracket Then
    Exit Sub
  End If
  On Error Resume Next
  Dim vJunk
  vJunk = Selection.OMaths(1).ParentOMath.Justification
  If Err.Number = 0 Then
    Exit Sub
  End If
  On Error GoTo 0
  Dim lngS As Long
  lngS = Selection.Range.Start
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(lngS, Selection.Paragraphs(1).Range.End - 1)
  With rngR.Find
    .Text = sBracket
    If .Execute Then
      Set rngR = ActiveDocument.Range(lngS, rngR.End)
      rngR.Select
    End If
  End With
  If VBA.Right(Selection.Range.Text, 2) Like "#)" Then
    blnSuccess = True
  Else
    blnSuccess = False
  End If
End Sub
Sub RemoveRedundantSourceAltLogic(sMode As String)
  If Selection.Paragraphs.Count > 1 Then
    MsgBox "Выделите только один абзац (щелкните по нему)."
    Exit Sub
  End If
  Dim blnHiddenBookmarksWereShowed
  If ActiveDocument.Bookmarks.ShowHidden = True Then
    blnHiddenBookmarksWereShowed = True
  End If
  ActiveDocument.Bookmarks.ShowHidden = False
  ActiveDocument.Bookmarks.ShowHidden = True
  Dim iBC As Integer
  iBC = Selection.Bookmarks.Count
  If iBC = 0 Then
    MsgBox "В выделенном абзаце закладок нет!" _
      & vbCrLf & "Завершение макроса."
    Exit Sub
  End If
  Dim arrA() As String
  Dim arrB() As String
  Dim k As Integer
  Select Case sMode
    Case "Cut"
      ReDim arrA(1 To iBC)
      For k = 1 To iBC
        arrA(k) = Selection.Bookmarks(k).Name
      Next k
      Call MemorySourceBookmarks(False, True, arrA)
      Selection.Paragraphs(1).Range.HighlightColorIndex = wdRed
    Case "Paste"
      Dim blnAnalysisDone As Boolean
      Call MemorySourceBookmarks(True, blnAnalysisDone, arrA)
      If blnAnalysisDone = False Then
        MsgBox "Отсутствуют сохраненные закладки." _
          & vbCrLf & "Сначала скопируйте закладки из другого абзаца."
        Exit Sub
      End If
      ReDim arrB(1 To iBC)
      For k = 1 To iBC
        arrB(k) = Selection.Bookmarks(k).Name
      Next k
      Dim sLastBookmark As String
      sLastBookmark = arrB(1)
      For k = 1 To iBC
        If arrB(k) Like "*_Ref*" Then
          sLastBookmark = arrB(k)
          Exit For
        End If
      Next k
      If iBC > 1 Then
        Dim i As Integer
        i = UBound(arrA)
        ReDim Preserve arrA(i + iBC - 1)
        For k = 1 To iBC
          If arrB(k) <> sLastBookmark Then
            i = i + 1
            arrA(i) = arrB(k)
          End If
        Next k
      End If
      Dim rngStory As Word.Range
      Dim lngJunk As Long
      Dim oShp As Shape
      Dim F As Field
      Dim sFieldCode As String
      Dim sBookmark As String
      lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For Each F In rngStory.Fields
            With F
              If .Type = wdFieldRef Then
                sFieldCode = .Code.Text
                sBookmark = fncGetBookmark(sFieldCode)
                For k = 1 To UBound(arrA)
                  If sBookmark = arrA(k) Then
                    .Code.Text = Replace(sFieldCode, sBookmark, sLastBookmark)
                    .Update
                    Exit For
                  End If
                Next k
              End If
            End With
          Next
          Select Case rngStory.StoryType
          Case 6, 7, 8, 9, 10, 11
            If rngStory.ShapeRange.Count > 0 Then
              For Each oShp In rngStory.ShapeRange
                If oShp.TextFrame.HasText Then
                  For Each F In oShp.TextFrame.TextRange.Fields
                    With F
                      If .Type = wdFieldRef Then
                        sFieldCode = .Code.Text
                        sBookmark = fncGetBookmark(sFieldCode)
                        For k = 1 To UBound(arrA)
                          If sBookmark = arrA(k) Then
                            .Code.Text = Replace(sFieldCode, sBookmark, sLastBookmark)
                            .Update
                            Exit For
                          End If
                        Next k
                      End If
                    End With
                  Next
                End If
              Next
            End If
          Case Else
          End Select
          On Error GoTo 0
          Set rngStory = rngStory.NextStoryRange
        Loop Until rngStory Is Nothing
      Next
      For k = 1 To UBound(arrA)
        If ActiveDocument.Bookmarks.Exists(arrA(k)) Then
          ActiveDocument.Bookmarks(arrA(k)).Delete
        End If
      Next k
  End Select
  ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
End Sub
Sub RemoveRedundantSource(sMode As String)
  If Selection.Paragraphs.Count > 1 Then
    MsgBox "Выделите только один абзац!" _
      & vbCrLf & "Достаточно щелкнуть по абзацу."
    Exit Sub
  End If
  Dim blnHiddenBookmarksWereShowed
  If ActiveDocument.Bookmarks.ShowHidden = True Then
    blnHiddenBookmarksWereShowed = True
  End If
  ActiveDocument.Bookmarks.ShowHidden = False
  ActiveDocument.Bookmarks.ShowHidden = True
  Dim iBC As Integer
  iBC = Selection.Bookmarks.Count
  If iBC = 0 Then
    MsgBox "В выделенном абзаце закладок нет!" _
      & vbCrLf & "Завершение макроса."
    Exit Sub
  End If
  Dim arrA() As String
  Dim arrB() As String
  Dim k As Integer
  Select Case sMode
    Case "Save"
      ReDim arrA(1 To iBC)
      For k = 1 To iBC
        arrA(k) = Selection.Bookmarks(k).Name
      Next k
      Call MemorySourceBookmarks(False, True, arrA)
      Selection.Paragraphs(1).Range.HighlightColorIndex = wdTurquoise
    Case "Delete"
      Dim blnAnalysisDone As Boolean
      Call MemorySourceBookmarks(True, blnAnalysisDone, arrA)
      If blnAnalysisDone = False Then
        MsgBox "Отсутствуют сохраненные закладки!" _
          & vbCrLf & "Сначала выполните ""Сохранить закл""."
        Exit Sub
      End If
      ReDim arrB(1 To iBC)
      For k = 1 To iBC
        arrB(k) = Selection.Bookmarks(k).Name
      Next k
      Dim sLastBookmark As String
      sLastBookmark = arrA(1)
      For k = 1 To UBound(arrA)
        If arrA(k) Like "*_Ref*" Then
          sLastBookmark = arrA(k)
          Exit For
        End If
      Next k
      Dim i As Integer
      i = UBound(arrA)
      If i > 1 Then
        ReDim Preserve arrB(1 To iBC + i - 1)
        i = iBC
        For k = 1 To UBound(arrA)
          If arrA(k) <> sLastBookmark Then
            i = i + 1
            arrB(i) = arrA(k)
          End If
        Next k
      End If
      Dim rngStory As Word.Range
      Dim lngJunk As Long
      Dim oShp As Shape
      Dim F As Field
      Dim sFieldCode As String
      Dim sBookmark As String
      lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For Each F In rngStory.Fields
            With F
              If .Type = wdFieldRef Then
                sFieldCode = .Code.Text
                sBookmark = fncGetBookmark(sFieldCode)
                For k = 1 To UBound(arrB)
                  If sBookmark = arrB(k) Then
                    .Code.Text = Replace(sFieldCode, sBookmark, sLastBookmark)
                    .Update
                    Exit For
                  End If
                Next k
              End If
            End With
          Next
          Select Case rngStory.StoryType
          Case 6, 7, 8, 9, 10, 11
            If rngStory.ShapeRange.Count > 0 Then
              For Each oShp In rngStory.ShapeRange
                If oShp.TextFrame.HasText Then
                  For Each F In oShp.TextFrame.TextRange.Fields
                    With F
                      If .Type = wdFieldRef Then
                        sFieldCode = .Code.Text
                        sBookmark = fncGetBookmark(sFieldCode)
                        For k = 1 To UBound(arrB)
                          If sBookmark = arrB(k) Then
                            .Code.Text = Replace(sFieldCode, sBookmark, sLastBookmark)
                            .Update
                            Exit For
                          End If
                        Next k
                      End If
                    End With
                  Next
                End If
              Next
            End If
          Case Else
          End Select
          On Error GoTo 0
          Set rngStory = rngStory.NextStoryRange
        Loop Until rngStory Is Nothing
      Next
      For k = 1 To UBound(arrB)
        If ActiveDocument.Bookmarks.Exists(arrB(k)) Then
          ActiveDocument.Bookmarks(arrB(k)).Delete
        End If
      Next k
      Selection.Paragraphs(1).Range.Delete
  End Select
  ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
End Sub
Sub MemorySourceBookmarks(blnRead As Boolean, varAnalysisDone, varArray)
  Static V1, V3
  If IsEmpty(V1) Then V1 = False
  If IsEmpty(V3) Then V3 = 0
  If blnRead Then
    varAnalysisDone = V1
    If varAnalysisDone = True Then
      ReDim varArray(UBound(V3))
      Dim k As Integer
      For k = 1 To UBound(V3)
        varArray(k) = V3(k)
      Next
    End If
  Else
    V1 = varAnalysisDone
    V3 = varArray
  End If
End Sub
Sub TypeReportAbstactString(sGOST As String)
  Selection.Collapse wdCollapseEnd
  Selection.TypeText Text:="Отчет "
  Call InsertField("NUMPAGES")
  Selection.TypeText Text:=VBA.ChrW(160)
  Selection.TypeText Text:="с., "
  If sGOST = "7.32" Then
    Selection.TypeText Text:="1 кн., "
  ElseIf sGOST = "RV" Then
    Selection.TypeText Text:="2 части, часть 1 – 304 с., часть 2 – 152 с., "
  End If
  Call InsertField("DOCPROPERTY  ""Number_of_figures_Total"" ")
  Selection.TypeText Text:=VBA.ChrW(160)
  Selection.TypeText Text:="рис."
  Selection.TypeText Text:=", "
  Call InsertField("DOCPROPERTY  ""Number_of_tables_Total"" ")
  Selection.TypeText Text:=VBA.ChrW(160)
  If sGOST = "7.32" Then
    Selection.TypeText Text:="табл."
  ElseIf sGOST = "RV" Then
    Selection.TypeText Text:="таб."
  End If
  Selection.TypeText Text:=", "
  Call InsertField("DOCPROPERTY  ""Number_of_sources"" ")
  Selection.TypeText Text:=VBA.ChrW(160)
  If sGOST = "7.32" Then
    Selection.TypeText Text:="источн."
  ElseIf sGOST = "RV" Then
    Call InsertField("DOCPROPERTY  ""sources"" ")
  End If
  Selection.TypeText Text:=", "
  Call InsertField("DOCPROPERTY  ""Number_of_appendices"" ")
  Selection.TypeText Text:=VBA.ChrW(160)
  If sGOST = "7.32" Then
    Selection.TypeText Text:="прил."
  ElseIf sGOST = "RV" Then
    Call InsertField("DOCPROPERTY  ""appendices"" ")
  End If
End Sub
Sub MemorySelectionFind(blnRead As Boolean)
  Static sFindText, bForward, vWrap, bFormat, _
    bMatchCase, bMatchWholeWord, bMatchWildcards, bMatchSoundsLike, bMatchAllWordForms, _
    iFontItalic, iFontBold, blnFontHidden ''', sFindStyle
  Static sReplacementText
  Static blnFieldCodesWereShowed
  If blnRead = False Then
    With Selection.Find
      sFindText = .Text
      bForward = .Forward
      vWrap = .Wrap
      bFormat = .Format
      bMatchCase = .MatchCase
      bMatchWholeWord = .MatchWholeWord
      bMatchWildcards = .MatchWildcards
      bMatchSoundsLike = .MatchSoundsLike
      bMatchAllWordForms = .MatchAllWordForms
      iFontItalic = .Font.Italic
      iFontBold = .Font.Bold
      blnFontHidden = .Font.Hidden
    End With
    With Selection.Find.Replacement
      sReplacementText = .Text
    End With
    If ActiveWindow.View.ShowFieldCodes = True Then
      blnFieldCodesWereShowed = True
    Else
      blnFieldCodesWereShowed = False
    End If
  Else
    With Selection.Find
      .ClearFormatting
      .Text = sFindText
      .Forward = bForward
      .Wrap = vWrap
      .Format = bFormat
      .MatchCase = bMatchCase
      .MatchWholeWord = bMatchWholeWord
      .MatchWildcards = bMatchWildcards
      .MatchSoundsLike = bMatchSoundsLike
      .MatchAllWordForms = bMatchAllWordForms
      .Font.Italic = iFontItalic
      .Font.Bold = iFontBold
      .Font.Hidden = blnFontHidden
    End With
    With Selection.Find.Replacement
      .ClearFormatting
      .Text = sReplacementText
    End With
    If blnFieldCodesWereShowed = True Then
      ActiveWindow.View.ShowFieldCodes = True
    Else
      ActiveWindow.View.ShowFieldCodes = False
    End If
  End If
End Sub
Sub MemoryParagraphMarks(blnRead As Boolean)
  Static bShowTabs, bShowSpaces, bShowParagraphs, bShowHyphens, bShowHiddenText, bShowObjectAnchors, bShowAll, bShowBookmarks
  If blnRead = False Then
    With ActiveWindow.View
      bShowTabs = .ShowTabs
      bShowSpaces = .ShowSpaces
      bShowParagraphs = .ShowParagraphs
      bShowHyphens = .ShowHyphens
      bShowHiddenText = .ShowHiddenText
      bShowObjectAnchors = .ShowObjectAnchors
      bShowAll = .ShowAll
      bShowBookmarks = .ShowBookmarks
    End With
  Else
    With ActiveWindow.View
      .ShowTabs = bShowTabs
      .ShowSpaces = bShowSpaces
      .ShowParagraphs = bShowParagraphs
      .ShowHyphens = bShowHyphens
      .ShowHiddenText = bShowHiddenText
      .ShowObjectAnchors = bShowObjectAnchors
      .ShowAll = bShowAll
      .ShowBookmarks = bShowBookmarks
    End With
  End If
End Sub
