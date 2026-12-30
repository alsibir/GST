Attribute VB_Name = "modBwt_G_TransformFields"
' Назначение — Подготовка статического текста из динамических полей Word.
' Вход — Диапазон или области документа, типы полей и выбранный цвет подсветки.
' Обработка — Обходит поля REF, SEQ, STYLEREF и LISTNUM, разрывает связь с кодом поля или
'   подсвечивает ссылки. Отдельные процедуры удаляют скрытый текст.
' Выход — В обработанной области остаются текстовые результаты выбранных полей либо применённая
'   подсветка.
Option Explicit
Option Private Module
Sub HighlightRefFields(varColor)
  Application.ScreenUpdating = False
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
  Dim rngF As Range
  Dim iFieldLength As Integer
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      For Each F In rngStory.Fields
        With F
          If .Type = wdFieldRef _
          Or .Type = wdFieldPageRef Then
            Set rngF = .result
            rngF.HighlightColorIndex = varColor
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
                      Set rngF = .result
                      rngF.HighlightColorIndex = varColor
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
  Application.ScreenUpdating = True
  Beep
End Sub
Sub ListnumToText()
Dim i As Long
Dim s As String
Dim R As Range, rInitial As Range
Dim vStart, vEnd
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
  Call DefineListNumNames
  ActiveWindow.View.ShowFieldCodes = False
  Set rInitial = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  vEnd = Selection.Range.End
  Selection.StartOf Unit:=wdParagraph
  vStart = Selection.Range.Start
  Set R = ActiveDocument.Range(Start:=vStart, End:=vEnd)
  For i = R.Fields.Count To 1 Step -1
    With R.Fields(i)
      If .Type = wdFieldListNum Then
        R.Fields(i).Select
        Selection.Fields.Update
        Selection.Fields.ToggleShowCodes
        Selection.Find.Text = g_strListNumNamePrefix & VBA.Left(g_strListNumNameL1X, 1)
        Selection.Find.Wrap = wdFindStop
        If Selection.Find.Execute = True Then .Unlink Else .Update
      End If
    End With
  Next
  rInitial.Select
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
End Sub
Sub TestColorListnum()
  Dim rngF As Range
  Set rngF = Selection.Range
  Dim F As Field
  Dim sFieldCode As String
  Dim iFieldLength As Integer
  For Each F In rngF.Fields
    With F
      Set rngF = ActiveDocument.Range(.result.Start, .result.End)
      sFieldCode = F.Code
      iFieldLength = Len(sFieldCode)
      Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 2, F.result.End)
      rngF.HighlightColorIndex = wdYellow
    End With
  Next F
End Sub
Sub UnlinkFieldsMainBody(bMode As Byte, varColor)
  Dim i As Long
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim F As Field
  Dim sBookmark As String
  Dim B As Bookmark
  Dim rngF As Range
  Dim iFieldLength As Integer
  Select Case bMode
    Case 1
      With rngR
        For Each F In rngR.Fields
          With F
            If .Type = wdFieldRef _
            Or .Type = wdFieldPageRef Then
              If varColor <> wdNoHighlight Then
                Set rngF = .result
                rngF.HighlightColorIndex = varColor
              End If
              .Unlink
            End If
          End With
        Next
        For Each B In ActiveDocument.Bookmarks
          If ActiveDocument.Bookmarks.Exists(B) Then
            ActiveDocument.Bookmarks(B).Delete
          End If
        Next
      End With
      Call RemoveHideTextMainBody(g_strCharacterStyleHideForRef)
    Case 2
      With rngR
        For Each F In rngR.Fields
          With F
            If .Type = wdFieldRef Then
              If .Code Like "*_Ref* \h *" _
              And Not .Code Like "*_Ref* \n \h \t *" _
              And Not .Code Like "*PAGEREF*_Ref* \h *" Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                sBookmark = fncGetBookmark(.Code)
                If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                  ActiveDocument.Bookmarks(sBookmark).Delete
                End If
                .Unlink
              End If
            ElseIf .Type = wdFieldSequence _
            Or .Type = wdFieldStyleRef Then
              If varColor <> wdNoHighlight Then
                Set rngF = .result
                rngF.HighlightColorIndex = varColor
              End If
              .Unlink
            End If
          End With
        Next
      End With
    Case 3
      With rngR
        For i = .Fields.Count To 1 Step -1
          With .Fields(i)
            If .Type = wdFieldListNum Then
              If varColor <> wdNoHighlight Then
                iFieldLength = Len(.Code)
                Set rngF = ActiveDocument.Range(.result.Start - iFieldLength - 2, .result.End)
                rngF.HighlightColorIndex = varColor
              End If
              .Unlink
            ElseIf .Type = wdFieldRef Then
              If .Code Like "*_Ref* \n \h \t *" Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                sBookmark = fncGetBookmark(.Code)
                If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                  ActiveDocument.Bookmarks(sBookmark).Delete
                End If
                .Unlink
              End If
            ElseIf .Type = wdFieldPageRef Then
              If .Code Like "*PAGEREF*_Ref* \h *" Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                sBookmark = fncGetBookmark(.Code)
                If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                  ActiveDocument.Bookmarks(sBookmark).Delete
                End If
                .Unlink
              End If
            End If
          End With
        Next
      End With
      Call RemoveHideTextMainBody(g_strCharacterStyleHideForRef)
    Case 4
      With rngR
        For i = .Fields.Count To 1 Step -1
          With .Fields(i)
            If .Type = wdFieldRef _
            Or .Type = wdFieldPageRef _
            Or .Type = wdFieldSequence _
            Or .Type = wdFieldStyleRef Then
              If varColor <> wdNoHighlight Then
                Set rngF = .result
                rngF.HighlightColorIndex = varColor
              End If
              .Unlink
            ElseIf .Type = wdFieldListNum Then
              If varColor <> wdNoHighlight Then
                iFieldLength = Len(.Code)
                Set rngF = ActiveDocument.Range(.result.Start - iFieldLength - 2, .result.End)
                rngF.HighlightColorIndex = varColor
              End If
              .Unlink
            End If
          End With
        Next
        For Each B In ActiveDocument.Bookmarks
          If ActiveDocument.Bookmarks.Exists(B) Then
            ActiveDocument.Bookmarks(B).Delete
          End If
        Next
      End With
      Call RemoveHideTextMainBody(g_strCharacterStyleHideForList)
      Call RemoveHideTextMainBody(g_strCharacterStyleHideForRef)
    Case 5
      With rngR
        For Each F In rngR.Fields
          With F
            If .Type = wdFieldEmbed Then
              If varColor <> wdNoHighlight Then
                Set rngF = .result
                rngF.HighlightColorIndex = varColor
              End If
              .Unlink
            End If
          End With
        Next
      End With
    Case 6
      With rngR
        For Each F In rngR.Fields
          With F
            If .Type = wdFieldDocProperty Then
              If varColor <> wdNoHighlight Then
                Set rngF = .result
                rngF.HighlightColorIndex = varColor
              End If
              .Unlink
            End If
          End With
        Next
      End With
  End Select
End Sub
Sub fncStyleExists_test()
  Debug.Print fncStyleExists("Заг 1")
End Sub
Function fncStyleExists(ByVal sStyleName As String) As Boolean
  Dim stlTest As Style
  On Error Resume Next
  Set stlTest = ActiveDocument.Styles(sStyleName)
  fncStyleExists = Not stlTest Is Nothing
End Function
Sub RemoveHideTextMainBody(strStyleName As String)
  If fncStyleExists(strStyleName) Then
    Dim rngR As Range
    Set rngR = ActiveDocument.Range
    With rngR.Find
      .ClearFormatting
      .Style = ActiveDocument.Styles(strStyleName)
      .Replacement.ClearFormatting
      .Text = ""
      .Replacement.Text = ""
      .Execute Replace:=wdReplaceAll
    End With
  End If
End Sub
Public Sub UnlinkRefSeqStylerefListnumFieldsAnywhere(varColor)
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim sField As Field
  Dim i As Long
  Dim rngF As Range
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      For i = rngStory.Fields.Count To 1 Step -1
        With rngStory.Fields(i)
          If .Type = wdFieldRef _
          Or .Type = wdFieldSequence _
          Or .Type = wdFieldStyleRef _
          Or .Type = wdFieldListNum Then
            If varColor <> wdNoHighlight Then
              Set rngF = ActiveDocument.Range(.result.Start, .result.End)
              rngF.HighlightColorIndex = varColor
            End If
            .Unlink
          End If
        End With
      Next
      Select Case rngStory.StoryType
      Case 6, 7, 8, 9, 10, 11
        If rngStory.ShapeRange.Count > 0 Then
          For Each oShp In rngStory.ShapeRange
            If oShp.TextFrame.HasText Then
              For i = oShp.TextFrame.TextRange.Fields.Count To 1 Step -1
                With oShp.TextFrame.TextRange.Fields(i)
                  If .Type = wdFieldRef _
                  Or .Type = wdFieldSequence _
                  Or .Type = wdFieldStyleRef _
                  Or .Type = wdFieldListNum Then
                    If varColor <> wdNoHighlight Then
                      Set rngF = ActiveDocument.Range(.result.Start, .result.End)
                      rngF.HighlightColorIndex = varColor
                    End If
                    .Unlink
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
  Call RemoveHideTextAnywhere(g_strCharacterStyleHideForRef)
  Call RemoveHideTextAnywhere(g_strCharacterStyleHideForList)
End Sub
Public Sub UnlinkSomeFieldsAnywhere(varFieldType, varColor)
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim sField As Field
  Dim i As Long
  Dim rngF As Range
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      For i = rngStory.Fields.Count To 1 Step -1
        With rngStory.Fields(i)
          If .Type = varFieldType Then
            If varColor <> wdNoHighlight Then
              Set rngF = ActiveDocument.Range(.result.Start, .result.End)
              rngF.HighlightColorIndex = varColor
            End If
            .Unlink
          End If
        End With
      Next
      Select Case rngStory.StoryType
      Case 6, 7, 8, 9, 10, 11
        If rngStory.ShapeRange.Count > 0 Then
          For Each oShp In rngStory.ShapeRange
            If oShp.TextFrame.HasText Then
              For i = oShp.TextFrame.TextRange.Fields.Count To 1 Step -1
                With oShp.TextFrame.TextRange.Fields(i)
                  If .Type = varFieldType Then
                    If varColor <> wdNoHighlight Then
                      Set rngF = ActiveDocument.Range(.result.Start, .result.End)
                      rngF.HighlightColorIndex = varColor
                    End If
                    .Unlink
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
End Sub
Public Sub RemoveHideTextAnywhere(strStyle As String)
  Dim rngStory As Word.Range
  Dim pFindTxt As String
  Dim pReplaceTxt As String
  Dim lngJunk As Long
  Dim oShp As Shape
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      Call RemoveHideTextInStory(rngStory, strStyle)
      On Error Resume Next
      Select Case rngStory.StoryType
      Case 6, 7, 8, 9, 10, 11
        If rngStory.ShapeRange.Count > 0 Then
          For Each oShp In rngStory.ShapeRange
            If oShp.TextFrame.HasText Then
              Call RemoveHideTextInStory(oShp.TextFrame.TextRange, strStyle)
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
Public Sub RemoveHideTextInStory(rngStory As Word.Range, strStyleName As String)
  On Error Resume Next
  With rngStory.Find
    .ClearFormatting
    .Style = ActiveDocument.Styles(strStyleName)
    If Err.Number <> 0 Then
      On Error GoTo 0
      Exit Sub
    End If
    .Replacement.ClearFormatting
    .Text = ""
    .Replacement.Text = ""
    .Wrap = wdFindContinue
    .Execute Replace:=wdReplaceAll
  End With
End Sub
Sub ClearFindDialog()
    Selection.Find.ClearFormatting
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
End Sub
Sub UnlinkFieldsAnywhere(bMode As Byte, varColor)
  Dim i As Long
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
  Dim sBookmark As String
  Dim B As Bookmark
  Dim rngF As Range
  Dim iFieldLength As Integer
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  Select Case bMode
    Case 1
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For Each F In rngStory.Fields
            With F
              If .Type = wdFieldRef _
              Or .Type = wdFieldPageRef Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                .Unlink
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
                      If .Type = wdFieldRef _
                      Or .Type = wdFieldPageRef Then
                        If varColor <> wdNoHighlight Then
                          Set rngF = .result
                          rngF.HighlightColorIndex = varColor
                        End If
                        .Unlink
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
      For Each B In ActiveDocument.Bookmarks
        If ActiveDocument.Bookmarks.Exists(B) Then
          ActiveDocument.Bookmarks(B).Delete
        End If
      Next
      Call RemoveHideTextAnywhere(g_strCharacterStyleHideForRef)
    Case 2
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For i = rngStory.Fields.Count To 1 Step -1
            With rngStory.Fields(i)
              If .Type = wdFieldRef Then
                If .Code Like "*_Ref* \h *" _
                And Not .Code Like "*_Ref* \n \h \t *" _
                And Not .Code Like "*PAGEREF*_Ref* \h *" Then
                  If varColor <> wdNoHighlight Then
                    Set rngF = .result
                    rngF.HighlightColorIndex = varColor
                  End If
                  sBookmark = fncGetBookmark(.Code)
                  If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                    ActiveDocument.Bookmarks(sBookmark).Delete
                  End If
                  .Unlink
                End If
              ElseIf .Type = wdFieldSequence _
              Or .Type = wdFieldStyleRef Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                .Unlink
              End If
            End With
          Next
          Select Case rngStory.StoryType
          Case 6, 7, 8, 9, 10, 11
            If rngStory.ShapeRange.Count > 0 Then
              For Each oShp In rngStory.ShapeRange
                If oShp.TextFrame.HasText Then
                  For i = oShp.TextFrame.TextRange.Fields.Count To 1 Step -1
                    With oShp.TextFrame.TextRange.Fields(i)
                      If .Type = wdFieldRef Then
                        If .Code Like "*_Ref* \h *" _
                        And Not .Code Like "*_Ref* \n \h \t *" _
                        And Not .Code Like "*PAGEREF*_Ref* \h *" Then
                          If varColor <> wdNoHighlight Then
                            Set rngF = .result
                            rngF.HighlightColorIndex = varColor
                          End If
                          sBookmark = fncGetBookmark(.Code)
                          If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                            ActiveDocument.Bookmarks(sBookmark).Delete
                          End If
                          .Unlink
                        End If
                      ElseIf .Type = wdFieldSequence _
                      Or .Type = wdFieldStyleRef Then
                        If varColor <> wdNoHighlight Then
                          Set rngF = .result
                          rngF.HighlightColorIndex = varColor
                        End If
                        .Unlink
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
    Case 3
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For i = rngStory.Fields.Count To 1 Step -1
            With rngStory.Fields(i)
              If .Type = wdFieldListNum Then
                If varColor <> wdNoHighlight Then
                  iFieldLength = Len(.Code)
                  Set rngF = ActiveDocument.Range(.result.Start - iFieldLength - 2, .result.End)
                  rngF.HighlightColorIndex = varColor
                End If
                .Unlink
              ElseIf .Type = wdFieldRef Then
                If .Code Like "*_Ref* \n \h \t *" Then
                  If varColor <> wdNoHighlight Then
                    Set rngF = .result
                    rngF.HighlightColorIndex = varColor
                  End If
                  sBookmark = fncGetBookmark(.Code)
                  If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                    ActiveDocument.Bookmarks(sBookmark).Delete
                  End If
                  .Unlink
                End If
              ElseIf .Type = wdFieldPageRef Then
                If .Code Like "*PAGEREF*_Ref* \h *" Then
                  If varColor <> wdNoHighlight Then
                    Set rngF = .result
                    rngF.HighlightColorIndex = varColor
                  End If
                  sBookmark = fncGetBookmark(.Code)
                  If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                    ActiveDocument.Bookmarks(sBookmark).Delete
                  End If
                  .Unlink
                End If
              End If
            End With
          Next
          Select Case rngStory.StoryType
          Case 6, 7, 8, 9, 10, 11
            If rngStory.ShapeRange.Count > 0 Then
              For Each oShp In rngStory.ShapeRange
                If oShp.TextFrame.HasText Then
                  For i = oShp.TextFrame.TextRange.Fields.Count To 1 Step -1
                    With oShp.TextFrame.TextRange.Fields(i)
                      If .Type = wdFieldListNum Then
                        If varColor <> wdNoHighlight Then
                          iFieldLength = Len(.Code)
                          Set rngF = ActiveDocument.Range(.result.Start - iFieldLength - 2, .result.End)
                          rngF.HighlightColorIndex = varColor
                        End If
                        .Unlink
                      ElseIf .Type = wdFieldRef Then
                        If .Code Like "*_Ref* \n \h \t *" Then
                          If varColor <> wdNoHighlight Then
                            Set rngF = .result
                            rngF.HighlightColorIndex = varColor
                          End If
                          sBookmark = fncGetBookmark(.Code)
                          If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                            ActiveDocument.Bookmarks(sBookmark).Delete
                          End If
                          .Unlink
                        End If
                      ElseIf .Type = wdFieldPageRef Then
                        If .Code Like "*PAGEREF*_Ref* \h *" Then
                          If varColor <> wdNoHighlight Then
                            Set rngF = .result
                            rngF.HighlightColorIndex = varColor
                          End If
                          sBookmark = fncGetBookmark(.Code)
                          If ActiveDocument.Bookmarks.Exists(sBookmark) Then
                            ActiveDocument.Bookmarks(sBookmark).Delete
                          End If
                          .Unlink
                        End If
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
      Call RemoveHideTextAnywhere(g_strCharacterStyleHideForRef)
    Case 4
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For i = rngStory.Fields.Count To 1 Step -1
            With rngStory.Fields(i)
              If .Type = wdFieldRef _
              Or .Type = wdFieldPageRef _
              Or .Type = wdFieldSequence _
              Or .Type = wdFieldStyleRef Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                .Unlink
              ElseIf .Type = wdFieldListNum Then
                If varColor <> wdNoHighlight Then
                  iFieldLength = Len(.Code)
                  Set rngF = ActiveDocument.Range(.result.Start - iFieldLength - 2, .result.End)
                  rngF.HighlightColorIndex = varColor
                End If
                .Unlink
              End If
            End With
          Next
          Select Case rngStory.StoryType
          Case 6, 7, 8, 9, 10, 11
            If rngStory.ShapeRange.Count > 0 Then
              For Each oShp In rngStory.ShapeRange
                If oShp.TextFrame.HasText Then
                  For i = oShp.TextFrame.TextRange.Fields.Count To 1 Step -1
                    With oShp.TextFrame.TextRange.Fields(i)
                      If .Type = wdFieldRef _
                      Or .Type = wdFieldPageRef _
                      Or .Type = wdFieldSequence _
                      Or .Type = wdFieldStyleRef Then
                        If varColor <> wdNoHighlight Then
                          Set rngF = .result
                          rngF.HighlightColorIndex = varColor
                        End If
                        .Unlink
                      ElseIf .Type = wdFieldListNum Then
                        If varColor <> wdNoHighlight Then
                          iFieldLength = Len(.Code)
                          Set rngF = ActiveDocument.Range(.result.Start - iFieldLength - 2, .result.End)
                          rngF.HighlightColorIndex = varColor
                        End If
                        .Unlink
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
      For Each B In ActiveDocument.Bookmarks
        If ActiveDocument.Bookmarks.Exists(B) Then
          ActiveDocument.Bookmarks(B).Delete
        End If
      Next
      Call RemoveHideTextAnywhere(g_strCharacterStyleHideForList)
      Call RemoveHideTextAnywhere(g_strCharacterStyleHideForRef)
    Case 5
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For Each F In rngStory.Fields
            With F
              If .Type = wdFieldEmbed Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                .Unlink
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
                      If .Type = wdFieldEmbed Then
                        If varColor <> wdNoHighlight Then
                          Set rngF = .result
                          rngF.HighlightColorIndex = varColor
                        End If
                        .Unlink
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
    Case 6
      For Each rngStory In ActiveDocument.StoryRanges
        Do
          On Error Resume Next
          For Each F In rngStory.Fields
            With F
              If .Type = wdFieldDocProperty Then
                If varColor <> wdNoHighlight Then
                  Set rngF = .result
                  rngF.HighlightColorIndex = varColor
                End If
                .Unlink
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
                      If .Type = wdFieldDocProperty Then
                        If varColor <> wdNoHighlight Then
                          Set rngF = .result
                          rngF.HighlightColorIndex = varColor
                        End If
                        .Unlink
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
  End Select
End Sub
