Attribute VB_Name = "modBwt_A_Caption"
' Назначение — Создание и обслуживание нумерованных подписей рисунков, таблиц и формул.
' Вход — Положение выделения, тип объекта, режим нумерации и параметры подписи.
' Обработка — Вставляет поля и текст подписи, применяет стили, обрабатывает табличное размещение и
'   разделение таблиц.
' Выход — В документ добавляется или переоформляется подпись. Для табличных команд может измениться
'   структура таблицы.
Option Explicit
Option Private Module
Sub MakeOldTables()
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineOptionVariables
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngR As Range
  If Selection.Information(wdWithInTable) Then
    Set rngR = Selection.Tables(1).Range
  Else
    Set rngR = Selection.Range
    If rngR.End - rngR.Start < 2 Then
      Selection.WholeStory
      Set rngR = Selection.Range
    End If
  End If
  Dim oTable As Table
  Dim blnResume As Boolean
  Dim rngP As Range
  Dim F As Field
  Dim lngParNum As Long
  Dim k As Integer
  Dim k_len As Long
  Dim lngParNumPrev As Long
  Dim lngStart As Long
  Dim lngEnd As Long
  For Each oTable In rngR.Tables
    oTable.Select
    With Selection.Tables(1).Cell(1, 1).Range
      If .Text Like "Продолжение таблицы*" _
      Or .Text Like "Continuation of the table*" Then
        blnResume = False
      Else
        blnResume = True
      End If
    End With
    If blnResume Then
      Selection.MoveLeft Unit:=wdCharacter, Count:=2
      If Selection.Information(wdWithInTable) = False Then
        blnResume = False
        Set rngP = Selection.Range
        Selection.Paragraphs(1).Range.Select
        lngParNum = ActiveDocument.Range(0, Selection.Range.End).Paragraphs.Count
        k_len = lngParNum - 1
        If k_len > 3 Then
          k_len = 3
        End If
        For k = 1 To k_len
          For Each F In ActiveDocument.Paragraphs(lngParNum - k + 1).Range.Fields
            If F.Type = wdFieldSequence Then
              lngParNumPrev = lngParNum - k + 1
              blnResume = True
              k = 99
              Exit For
            End If
          Next F
        Next k
      Else
        blnResume = False
      End If
    End If
    If blnResume Then
      rngP.Select
      Selection.TypeParagraph
      Selection.TypeParagraph
      lngStart = ActiveDocument.Paragraphs(lngParNumPrev).Range.Start
      lngEnd = ActiveDocument.Paragraphs(lngParNum + 1).Range.End
      ActiveDocument.Range(lngStart, lngEnd).Select
      Selection.Cut
      Dim n
      n = ActiveDocument.Range(0, Selection.Start).Paragraphs.Count
      Select Case ActiveDocument.Paragraphs(n).Style
        Case g_strStyleBeforeT1, g_strStyleBeforeT2
          ActiveDocument.Paragraphs(n).Range.Delete
      End Select
      Call ApplyBwtStyle(g_strStyleBeforeT1)
      Selection.Collapse wdCollapseStart
      Selection.MoveRight Unit:=wdCharacter, Count:=1
      Selection.Tables(1).Cell(1, 1).Select
      Selection.InsertRowsAbove 1
      Selection.Cells.Merge
      Selection.Rows.HeightRule = wdRowHeightAuto
      Selection.Rows.Height = CentimetersToPoints(0)
      With Selection.Cells(1)
        .TopPadding = CentimetersToPoints(0)
        .BottomPadding = CentimetersToPoints(0)
        .LeftPadding = CentimetersToPoints(0)
        .RightPadding = CentimetersToPoints(0)
      End With
      Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
      Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
      Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
      Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
      Selection.Cells(1).Range.Select
      Selection.Paste
      Selection.TypeBackspace
      Selection.TypeBackspace
    End If
    oTable.Cell(1, 1).Select
    For Each F In Selection.Fields
      If F.Type = wdFieldSequence Then
        oTable.Rows.WrapAroundText = False
        oTable.AutoFitBehavior (wdAutoFitWindow)
        If fncTextOrientationHorizontal(oTable) Then
          oTable.Rows.HeightRule = wdRowHeightAuto
          oTable.Rows.Height = CentimetersToPoints(0)
        End If
        If F.Code.Text Like "*" & g_strCaptionLabelTable1 & "*" _
        Or F.Code.Text Like "*" & g_strCaptionLabelTable2 & "*" Then
          F.Select: Selection.Collapse
          Call ApplyBwtStyle(g_strStyleCaptionT1)
        ElseIf F.Code.Text Like "*" & g_strCaptionLabelTable1A & "*" _
        Or F.Code.Text Like "*" & g_strCaptionLabelTable2A & "*" Then
          F.Select: Selection.Collapse
          Call ApplyBwtStyle(g_strStyleCaptionT1a)
        End If
        Exit For
      End If
    Next F
  Next oTable
  rngI.Select
End Sub
Sub Test_MakeNewTables()
  Call MakeNewTables(True)
End Sub
Sub MakeNewTables(Optional blnForcedResume As Boolean)
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineOptionVariables
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngR As Range
  If Selection.Information(wdWithInTable) Then
    Set rngR = Selection.Tables(1).Range
  Else
    Set rngR = Selection.Range
    If rngR.End - rngR.Start < 2 Then
      Selection.WholeStory
      Set rngR = Selection.Range
    End If
  End If
  Dim oTable As Table
  Dim blnResume As Boolean
  Dim F As Field
  Dim lngParNum As Long
  For Each oTable In rngR.Tables
    oTable.Cell(1, 1).Select
    blnResume = False
    For Each F In Selection.Fields
      If F.Type = wdFieldSequence Then
        If F.Code.Text Like "*" & g_strCaptionLabelTable1 & "*" _
        Or F.Code.Text Like "*" & g_strCaptionLabelTable2 & "*" Then
          F.Select: Selection.Collapse
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleCaptionT0
              Call ApplyBwtStyle(g_strStyleCaptionT0)
            Case Else
              Call ApplyBwtStyle(g_strStyleCaptionT1)
          End Select
          blnResume = True
          Exit For
        ElseIf F.Code.Text Like "*" & g_strCaptionLabelTable1A & "*" _
        Or F.Code.Text Like "*" & g_strCaptionLabelTable2A & "*" Then
          F.Select: Selection.Collapse
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleCaptionT0a
              Call ApplyBwtStyle(g_strStyleCaptionT0a)
            Case Else
              Call ApplyBwtStyle(g_strStyleCaptionT1a)
          End Select
          blnResume = True
          Exit For
        End If
      End If
    Next F
    If blnResume _
    Or blnForcedResume Then
      oTable.Rows.WrapAroundText = False
      oTable.AutoFitBehavior (wdAutoFitWindow)
      If fncTextOrientationHorizontal(oTable) Then
        oTable.Rows.HeightRule = wdRowHeightAuto
        oTable.Rows.Height = CentimetersToPoints(0)
      End If
      Selection.EndOf Unit:=wdCell
      Selection.TypeParagraph
      oTable.Cell(1, 1).Select
      Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      Selection.Cut
      Selection.Rows.Delete
      Selection.SplitTable
      Selection.MoveLeft Unit:=wdCharacter, Count:=1
      Select Case Selection.Paragraphs(1).Style
        Case g_strStyleBeforeT1, g_strStyleBeforeT2
          Selection.Paragraphs(1).Range.Delete
          Selection.Paste
          Selection.TypeBackspace
        Case Else
          Selection.MoveRight Unit:=wdCharacter, Count:=1
          Selection.Paragraphs(1).Range.Select
          lngParNum = ActiveDocument.Range(0, Selection.Range.End).Paragraphs.Count
          Selection.Collapse wdCollapseStart
          Selection.Paste
          Selection.TypeBackspace
          ActiveDocument.Paragraphs(lngParNum).Range.Select
      End Select
    ElseIf blnResume = False Then
      Dim rngP As Range
      Dim k_len As Long
      Dim k As Integer
      Dim lngParNumPrev As Long
      oTable.Cell(1, 1).Select
      Selection.MoveLeft Unit:=wdCharacter, Count:=2
      If Selection.Information(wdWithInTable) = False Then
        Set rngP = Selection.Range
        Selection.Paragraphs(1).Range.Select
        lngParNum = ActiveDocument.Range(0, Selection.Range.End).Paragraphs.Count
        k_len = lngParNum - 1
        If k_len > 3 Then
          k_len = 3
        End If
        For k = 1 To k_len
          For Each F In ActiveDocument.Paragraphs(lngParNum - k + 1).Range.Fields
            If F.Type = wdFieldSequence Then
              If F.Code.Text Like "*" & g_strCaptionLabelTable1 & "*" _
              Or F.Code.Text Like "*" & g_strCaptionLabelTable2 & "*" Then
                F.Select: Selection.Collapse
                Select Case Selection.Paragraphs(1).Style
                  Case g_strStyleCaptionT0
                    Call ApplyBwtStyle(g_strStyleCaptionT0)
                  Case g_strStyleCaptionT5
                    Call ApplyBwtStyle(g_strStyleCaptionT5)
                  Case Else
                    Call ApplyBwtStyle(g_strStyleCaptionT1)
                End Select
                lngParNumPrev = lngParNum - k + 1
                blnResume = True
                k = 99
                Exit For
              ElseIf F.Code.Text Like "*" & g_strCaptionLabelTable1A & "*" _
              Or F.Code.Text Like "*" & g_strCaptionLabelTable2A & "*" Then
                F.Select: Selection.Collapse
                Select Case Selection.Paragraphs(1).Style
                  Case g_strStyleCaptionT0a
                    Call ApplyBwtStyle(g_strStyleCaptionT0a)
                  Case g_strStyleCaptionT5a
                    Call ApplyBwtStyle(g_strStyleCaptionT5a)
                  Case Else
                    Call ApplyBwtStyle(g_strStyleCaptionT1a)
                End Select
                lngParNumPrev = lngParNum - k + 1
                blnResume = True
                k = 99
                Exit For
              End If
            End If
          Next F
        Next k
        If blnResume Then
          oTable.Rows.WrapAroundText = False
          oTable.AutoFitBehavior (wdAutoFitWindow)
          If fncTextOrientationHorizontal(oTable) Then
            oTable.Rows.HeightRule = wdRowHeightAuto
            oTable.Rows.Height = CentimetersToPoints(0)
          End If
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleCaptionT0, g_strStyleCaptionT1, g_strStyleCaptionT0a, g_strStyleCaptionT1a
              If lngParNumPrev > 1 Then
                Select Case ActiveDocument.Paragraphs(lngParNumPrev - 1).Style
                  Case g_strStyleBeforeT1, g_strStyleBeforeT2
                    ActiveDocument.Paragraphs(lngParNumPrev - 1).Range.Delete
                End Select
              End If
          End Select
        End If
      End If
    End If
  Next oTable
  rngI.Select
  If Selection.Characters(1) = VBA.Chr(12) Then
    Selection.Delete
  End If
End Sub
Sub SplitTableBWT()
  Dim oTable As Table
  Dim rngR As Range
  For Each oTable In ActiveDocument.Tables
    oTable.Cell(1, 1).Select
    Selection.Cut
    Selection.Rows.Delete
    Selection.SplitTable
    Selection.Paste
  Next
End Sub
Sub InsertCaptionTableInTB(intMode As Integer, ByRef R As Range)
Dim varHAH
Dim varAlt
Dim bChapterNumber As Byte
Dim varInsertCaptionSuffix As Variant
Dim strTextLabel As String
Dim varSymbol As Variant
Dim bCaptionSeparator As Variant
Dim varPosition As Variant
Dim strCaptionLabel As String
Dim varCaptionSuffix As Variant
  Call MemoryHAH(True, varHAH)
  Call MemoryAlt(True, varAlt)
  Dim sStyleNameT1 As String
  Dim sStyleNameT0 As String
  If varAlt = "NoAlt" Then
    sStyleNameT1 = g_strStyleCaptionT1
    sStyleNameT0 = g_strStyleCaptionT0
  ElseIf varAlt = "Alt" Then
    sStyleNameT1 = g_strStyleCaptionT1a
    sStyleNameT0 = g_strStyleCaptionT0a
  End If
  Call DefineWordVariable(True, wv_CaptionTablePosition, g_bDefaultCaptionTablePosition, varPosition)
  If varAlt = "NoAlt" Then
    Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, strTextLabel)
    Call DefineWordVariable(True, wv_SymbolAfterCaptionT, g_strDefaultSymbolAfterCaptionT, varSymbol)
    Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  ElseIf varAlt = "Alt" Then
    Call DefineWordVariable(True, wv_TextLabelTableA, g_strDefaultTextLabelTableA, strTextLabel)
    Call DefineWordVariable(True, wv_SymbolAfterCaptionTa, g_strDefaultSymbolAfterCaptionTa, varSymbol)
    Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparator)
  End If
  If varHAH = "H" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingT, g_bDefaultNumberingT, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelTable1
      varCaptionSuffix = ""
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingTa, g_bDefaultNumberingTa, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelTable1A
      varCaptionSuffix = ""
    End If
  ElseIf varHAH = "AH" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelTable2
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelTable2A
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    End If
  End If
  Dim blnInsertFieldsOnly As Variant
  Call DefineWordVariable(True, wv_InsertFieldsOnly, g_blnDefaultInsertFieldsOnly, blnInsertFieldsOnly)
  Dim blnNoUpdateFieldsAfterCaptionInsertion As Variant
  Call DefineWordVariable(True, wv_NoUpdateFieldsAfterCaptionInsertion, _
    g_blnDefaultNoUpdateFieldsAfterCaptionInsertion, blnNoUpdateFieldsAfterCaptionInsertion)
  Dim blnInsertCaption As Boolean
  If intMode = 22 Then blnInsertCaption = False Else blnInsertCaption = True
  If Selection.Information(wdWithInTable) = True Then
    Dim blnTableNoBottomLine As Variant
    Call DefineWordVariable(True, wv_TableNoBottomLine, g_blnDefaultTableNoBottomLine, blnTableNoBottomLine)
    If blnTableNoBottomLine = "-1" Then blnTableNoBottomLine = True
    Dim blnOldTables As Variant
    Call DefineWordVariable(True, wv_OldTables, g_blnDefaultOldTables, blnOldTables)
    If blnOldTables = "-1" Then blnOldTables = True
    Dim rngInitial As Range
    Set rngInitial = Selection.Range
    Dim iRowNumber As Integer
    Dim iColumnNumber As Integer
    iRowNumber = Selection.Information(wdEndOfRangeRowNumber)
    iColumnNumber = Selection.Information(wdEndOfRangeColumnNumber)
    If iRowNumber = 1 And iColumnNumber = 1 Then
      On Error Resume Next
      Selection.Tables(1).Cell(1, 2).Range.Select
      On Error Resume Next
      Selection.Collapse
      Set rngInitial = Selection.Range
    End If
    Select Case intMode
      Case 1
        If blnTableNoBottomLine = True _
        And blnOldTables = False Then '(!)(2026) Если установлен флажок "Старые табл.", то флажок "Нет линии" не действует
          Selection.Style = ActiveDocument.Styles(g_strTableStyle2)
        Else
          Selection.Style = ActiveDocument.Styles(g_strTableStyle1)
        End If
      Case 2
        Selection.Style = ActiveDocument.Styles(g_strTableStyle2)
      Case 3
        Selection.Style = ActiveDocument.Styles(g_strTableStyle3)
      Case 4
        Selection.Style = ActiveDocument.Styles(g_strTableStyle4)
    End Select
    Dim rngCell As Range
    Set rngCell = Selection.Tables(1).Cell(1, 1).Range
    Dim F As Field
    Dim rngF As Range
    For Each F In rngCell.Fields
      If F.Code.Text Like "*" & g_strCaptionLabelTable1 & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelTable2 & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelTable1A & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelTable2A & "*" Then
        Select Case intMode
          Case 1
            intMode = 11
          Case 3
            intMode = 33
          Case 4
            intMode = 44
          Case 0
            intMode = -1
        End Select
        F.Select
        Set rngF = Selection.Range
        Exit For
      End If
    Next
    If rngCell.Text Like "Продолжение таблицы*" _
    Or rngCell.Text Like "Continuation of the table*" Then
      If intMode = 1 _
      Or intMode = 2 Then 'решил сделать так, чтобы при нажатии просто Т, длинная таблица также правилась
        intMode = 22
      ElseIf intMode = 0 Then
        intMode = -1
      End If
    End If
    Selection.Tables(1).Rows.WrapAroundText = False
    Selection.Tables(1).AutoFitBehavior (wdAutoFitWindow)
    If fncTextOrientationHorizontal(Selection.Tables(1)) Then
      Selection.Rows.HeightRule = wdRowHeightAuto
      Selection.Rows.Height = CentimetersToPoints(0)
    End If
    If intMode = 2 Or intMode = 22 _
    Or ((intMode = 1 Or intMode = 11) And blnTableNoBottomLine = True And blnOldTables = False) Then '(!)(2026)
      With Selection
        .Tables(1).Select
        .MoveRight Unit:=wdCharacter, Count:=1
        .MoveLeft Unit:=wdCharacter, Count:=1
        .InsertRowsBelow 1
        .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        .Rows.Delete
        .MoveLeft Unit:=wdCharacter, Count:=1
      End With
    End If
    Selection.Tables(1).Cell(1, 1).Select
    Selection.MoveLeft
    If intMode = 2 _
    Or (blnOldTables = True And intMode < 5 And intMode > 0) Then
      Selection.Tables(1).Cell(1, 1).Select
      Selection.InsertRowsAbove 1
      Selection.Cells.Merge
      Selection.Rows.HeightRule = wdRowHeightAuto
      Selection.Rows.Height = CentimetersToPoints(0)
    End If
    rngInitial.Select
      If blnOldTables = True Then
        If Selection.Tables(1).Range.Cells.Count > 2 Then
          If Selection.Information(wdEndOfRangeRowNumber) = 1 _
          And Selection.Information(wdEndOfRangeRowNumber) = 1 Then
            Selection.Tables(1).Range.Cells(2).Select
          End If
          Call PaintDoubleLineInTable
        End If
      Else
        If Selection.Tables(1).Range.Cells.Count > 1 Then
          Call PaintDoubleLineInTable
        End If
      End If
      Select Case intMode
        Case 2, 22
          Selection.Rows.HeadingFormat = True
        Case Else
          If blnOldTables = False Then
            Selection.Rows.HeadingFormat = True
          End If
      End Select
      If blnOldTables = True _
      Or intMode = 2 _
      Or intMode = 22 _
      Or intMode = 11 _
      Or intMode = 33 _
      Or intMode = 44 _
      Or intMode = -1 Then
        Selection.Tables(1).Cell(1, 1).Select
        Selection.EndOf Unit:=wdCell
        With Selection.Cells(1)
          .TopPadding = CentimetersToPoints(0)
          .BottomPadding = CentimetersToPoints(0)
          .LeftPadding = CentimetersToPoints(0)
          .RightPadding = CentimetersToPoints(0)
        End With
        Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
        Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
        Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
      End If
    Select Case intMode
      Case 2
        Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
        If strTextLabel Like "*T*" Then
          Selection.TypeText Text:="Continuation of the table"
        Else
          Selection.TypeText Text:="Продолжение таблицы"
        End If
        Selection.Style = ActiveDocument.Styles(g_strStyleCaptionT3)
        Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
      Case 22
        Selection.Style = ActiveDocument.Styles(g_strStyleCaptionT3)
      Case 11, 33, 44
        rngF.Select
        Selection.Paragraphs(1).Range.Select
        Select Case Selection.Paragraphs(1).Style
          Case g_strStyleCaptionT0, g_strStyleCaptionT0a, g_strStyleCaptionT1, g_strStyleCaptionT1a
          Case Else
            Call ApplyBwtStyle(sStyleNameT1)
        End Select
      Case 1
        If blnOldTables Then
          Call ApplyBwtStyle(sStyleNameT1)
        End If
    End Select
    If (intMode = 1 And blnOldTables = False) _
    Or (intMode = 2) _
    Or (intMode = 3 And blnOldTables = False) _
    Or (intMode = 4 And blnOldTables = False) Then
        CaptionLabels.Add Name:="BWT_Temp"
        With CaptionLabels("BWT_Temp")
          .NumberStyle = wdCaptionNumberStyleArabic
          .IncludeChapterNumber = False
        End With
        Selection.InsertCaption _
          Label:="BWT_Temp", _
          Title:="", _
          Position:=wdCaptionPositionAbove, _
          ExcludeLabel:=1 'позиция со входа
        Dim lngParNum As Long
        lngParNum = ActiveDocument.Range(0, Selection.Range.End).Paragraphs.Count
        CaptionLabels("BWT_Temp").Delete
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.Delete Unit:=wdCharacter, Count:=1
        Call ApplyBwtStyle(sStyleNameT1)
        Dim k As Integer
        Dim k_len As Integer
        k_len = lngParNum - 1
        If k_len > 3 Then
          k_len = 3
        End If
        For k = 1 To k_len
          For Each F In ActiveDocument.Paragraphs(lngParNum - k).Range.Fields
            If F.Code.Text Like "*" & g_strCaptionLabelTable1 & "*" _
            Or F.Code.Text Like "*" & g_strCaptionLabelTable2 & "*" _
            Or F.Code.Text Like "*" & g_strCaptionLabelTable1A & "*" _
            Or F.Code.Text Like "*" & g_strCaptionLabelTable2A & "*" Then
              ActiveDocument.Paragraphs(lngParNum).Range.Delete
              Selection.MoveLeft Unit:=wdCharacter, Count:=1
              Select Case ActiveDocument.Paragraphs(lngParNum - k).Style
                Case g_strStyleCaptionT0, g_strStyleCaptionT0a, g_strStyleCaptionT1, g_strStyleCaptionT1a
                Case Else
                  ActiveDocument.Paragraphs(lngParNum - k).Range.Select
                  Call ApplyBwtStyle(sStyleNameT1)
              End Select
              rngInitial.Select
              Exit Sub
            End If
          Next F
        Next k
        Call InsertCaptionTable(strCaptionLabel, varPosition, strTextLabel, varSymbol, _
          varInsertCaptionSuffix, varCaptionSuffix, bChapterNumber, bCaptionSeparator, _
          blnInsertFieldsOnly, blnInsertCaption, intMode, sStyleNameT1)
    ElseIf blnOldTables = True Then
      Select Case intMode
        Case 1, 3, 4
        Selection.Tables(1).Cell(1, 1).Select
        Selection.EndOf Unit:=wdCell
          Call InsertCaptionTable(strCaptionLabel, varPosition, strTextLabel, varSymbol, _
            varInsertCaptionSuffix, varCaptionSuffix, bChapterNumber, bCaptionSeparator, _
            blnInsertFieldsOnly, blnInsertCaption, intMode, sStyleNameT1)
      End Select
    End If
    If blnOldTables = True Then
      Select Case intMode
        Case 11, 33, 44
          rngInitial.Select
        Case Else
      End Select
    Else
      Select Case intMode
        Case 1, 2, 22, 3, 4
        Case Else
          rngInitial.Select
      End Select
    End If
  End If
  If intMode = 2 Then
    Selection.StartOf wdParagraph
  Dim LM, RM, PW
    LM = Selection.PageSetup.LeftMargin
    RM = Selection.PageSetup.RightMargin
    PW = Selection.PageSetup.PageWidth
  Dim h, W
    h = 0.7
    W = PW - LM - RM
  Dim shp As Shape
    Set shp = ActiveDocument.Shapes.AddTextbox(1, fcnXCoord, fcnYCoord + 1, 288, 72)
    With shp
      .TextFrame.TextRange.InsertSymbol CharacterNumber:=9679, Unicode:=True
      .Line.visible = msoFalse
      .Fill.visible = msoTrue
    End With
    shp.Select
    Set shp = Nothing
    Selection.ShapeRange.Fill.ForeColor.RGB = RGB(255, 255, 255)
    Selection.ShapeRange.Fill.visible = msoTrue
    Selection.ShapeRange.Fill.Solid
    Selection.ShapeRange.Height = CentimetersToPoints(h)
    Selection.ShapeRange.Width = W
    Selection.ShapeRange.Left = CentimetersToPoints(0)
    Selection.ShapeRange.Top = CentimetersToPoints(-0.7)
    Selection.ShapeRange.TextFrame.MarginLeft = 0#
    Selection.ShapeRange.TextFrame.MarginRight = 0#
    Selection.ShapeRange.TextFrame.MarginTop = 0#
    Selection.ShapeRange.TextFrame.MarginBottom = 0#
    Selection.ShapeRange.LockAnchor = True
    Selection.ShapeRange.TextFrame.TextRange.Text = ""
    Selection.Style = ActiveDocument.Styles(g_strStyleCaptionT7)
  End If
End Sub
Function fcnXCoord() As Double
  fcnXCoord = Selection.Information(wdHorizontalPositionRelativeToPage)
End Function
Function fcnYCoord() As Double
  fcnYCoord = Selection.Information(wdVerticalPositionRelativeToPage)
End Function
Sub MemoryHAH(blnRead As Boolean, varHAH)
Static V1
  If IsEmpty(V1) Then
    V1 = "H"
  End If
  If blnRead Then
    varHAH = V1
  Else
    V1 = varHAH
  End If
End Sub
Sub MemoryRemoveTrash(blnRead As Boolean, varRemove)
Static V1
  If IsEmpty(V1) Then
    V1 = "DontRemove"
  End If
  If blnRead Then
    varRemove = V1
  Else
    V1 = varRemove
  End If
End Sub
Sub MemoryGoToNext(blnRead As Boolean, varGo)
Static V1
  If IsEmpty(V1) Then
    V1 = "DontGo"
  End If
  If blnRead Then
    varGo = V1
  Else
    V1 = varGo
  End If
End Sub
Sub MemoryAlt(blnRead As Boolean, varAlt)
Static V1
  If IsEmpty(V1) Then
    V1 = "NoAlt"
  End If
  If blnRead Then
    varAlt = V1
  Else
    V1 = varAlt
  End If
End Sub
Sub MemoryApplyLevel(blnRead As Boolean, varApplyLevel)
Static V1
  If IsEmpty(V1) Then
    V1 = "DontApply"
  End If
  If blnRead Then
    varApplyLevel = V1
  Else
    V1 = varApplyLevel
  End If
End Sub
Public Sub A_InsertCaptionFigure()
  Application.ScreenUpdating = False
If Selection.StoryType = wdTextFrameStory Then
  Selection.ShapeRange(1).Anchor.Select
  Selection.Collapse
End If
Dim varHAH
Dim varAlt
Dim bChapterNumber As Byte
Dim varInsertCaptionSuffix As Variant
Dim strTextLabel As String
Dim varSymbol As Variant
Dim bCaptionSeparator As Variant
Dim varPosition As Variant
Dim strCaptionLabel As String
Dim varCaptionSuffix As Variant
  Call DefineOptionVariables
  Call DefineStylesP
  Call DefineWordVariable(True, wv_CaptionFigurePosition, g_bDefaultCaptionFigurePosition, varPosition)
  Call MemoryHAH(True, varHAH)
  Call MemoryAlt(True, varAlt)
  If varAlt = "NoAlt" Then
    Call DefineWordVariable(True, wv_TextLabelFigure, g_strDefaultTextLabelFigure, strTextLabel)
    Call DefineWordVariable(True, wv_SymbolAfterCaptionF, g_strDefaultSymbolAfterCaptionF, varSymbol)
    Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  ElseIf varAlt = "Alt" Then
    Call DefineWordVariable(True, wv_TextLabelFigureA, g_strDefaultTextLabelFigureA, strTextLabel)
    Call DefineWordVariable(True, wv_SymbolAfterCaptionFa, g_strDefaultSymbolAfterCaptionFa, varSymbol)
    Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparator)
  End If
  If varHAH = "H" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingF, g_bDefaultNumberingF, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelFigure1
      varCaptionSuffix = ""
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingFa, g_bDefaultNumberingFa, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelFigure1A
      varCaptionSuffix = ""
    End If
  ElseIf varHAH = "AH" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelFigure2
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelFigure2A
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    End If
  End If
  Dim blnInsertFieldsOnly As Variant
  Call DefineWordVariable(True, wv_InsertFieldsOnly, g_blnDefaultInsertFieldsOnly, blnInsertFieldsOnly)
  Dim blnNoUpdateFieldsAfterCaptionInsertion As Variant
  Call DefineWordVariable(True, wv_NoUpdateFieldsAfterCaptionInsertion, _
    g_blnDefaultNoUpdateFieldsAfterCaptionInsertion, blnNoUpdateFieldsAfterCaptionInsertion)
  Dim sStyleNameF1 As String
  If varAlt = "NoAlt" Then
    sStyleNameF1 = g_strStyleCaptionF1
  ElseIf varAlt = "Alt" Then
    sStyleNameF1 = g_strStyleCaptionF1a
  End If
  Call InsertCaptionFigure(strCaptionLabel, varPosition, strTextLabel, varSymbol, _
    varInsertCaptionSuffix, varCaptionSuffix, bChapterNumber, bCaptionSeparator, blnInsertFieldsOnly, sStyleNameF1)
  If blnNoUpdateFieldsAfterCaptionInsertion = False Then
    Call UpdateAllFieldsOnSteroids(False)
  End If
  Call ReopenRefDialog
  If frmBwtRefDialog.visible Then frmBwtRefDialog.ListBoxFigures.TopIndex = frmBwtRefDialog.ListBoxFigures.TopIndex + 1
End Sub
Public Sub A_InsertCaptionTable(Optional x As Variant)
  Application.ScreenUpdating = False
  Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
  Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
  Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
  Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
  Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
  Dim varHAH
  Dim varAlt
  Dim bChapterNumber As Byte
  Dim varInsertCaptionSuffix As Variant
  Dim strTextLabel As String
  Dim varSymbol As Variant
  Dim bCaptionSeparator As Variant
  Dim varPosition As Variant
  Dim strCaptionLabel As String
  Dim varCaptionSuffix As Variant
  Dim R As Range
  Call DefineOptionVariables
  Call DefineStylesP
  Dim intMode As Integer
  If (blnMissing And blnEsc) _
  Or x = "Esc" Then
    intMode = 0
  ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt = False) _
  Or x = "NoKeyPressed" Then
    intMode = 1
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
  Or x = "Ctrl" Then
    intMode = 2
  ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
  Or x = "Shift" Then
    intMode = 3
  ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
  Or x = "CtrlShift" Then
    intMode = 4
  End If
  If Selection.StoryType = wdTextFrameStory Then
    Call SetTextBoxWidth
    Exit Sub
  End If
  Dim blnInsertFieldsOnly As Variant
  Call DefineWordVariable(True, wv_InsertFieldsOnly, g_blnDefaultInsertFieldsOnly, blnInsertFieldsOnly)
  Dim blnWithInTable As Boolean
  If Selection.Information(wdWithInTable) Then
    blnWithInTable = True
  End If
  If blnInsertFieldsOnly = False Then
      Call InsertCaptionTableInTB(intMode, R)
      If blnWithInTable _
      And intMode <> 2 Then
        Exit Sub
      End If
  End If
  If intMode <> 1 And intMode <> 2 And intMode <> 3 And intMode <> 4 Then
    Exit Sub
  End If
  Call DefineWordVariable(True, wv_CaptionTablePosition, g_bDefaultCaptionTablePosition, varPosition)
  Call MemoryHAH(True, varHAH)
  Call MemoryAlt(True, varAlt)
  If varAlt = "NoAlt" Then
    Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, strTextLabel)
    Call DefineWordVariable(True, wv_SymbolAfterCaptionT, g_strDefaultSymbolAfterCaptionT, varSymbol)
    Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  ElseIf varAlt = "Alt" Then
    Call DefineWordVariable(True, wv_TextLabelTableA, g_strDefaultTextLabelTableA, strTextLabel)
    Call DefineWordVariable(True, wv_SymbolAfterCaptionTa, g_strDefaultSymbolAfterCaptionTa, varSymbol)
    Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparator)
  End If
  If varHAH = "H" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingT, g_bDefaultNumberingT, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelTable1
      varCaptionSuffix = ""
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingTa, g_bDefaultNumberingTa, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelTable1A
      varCaptionSuffix = ""
    End If
  ElseIf varHAH = "AH" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelTable2
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelTable2A
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    End If
  End If
  Dim blnNoUpdateFieldsAfterCaptionInsertion As Variant
  Call DefineWordVariable(True, wv_NoUpdateFieldsAfterCaptionInsertion, _
    g_blnDefaultNoUpdateFieldsAfterCaptionInsertion, blnNoUpdateFieldsAfterCaptionInsertion)
  Dim blnInsertCaption As Boolean
  If intMode = 1 _
  Or intMode = 3 _
  Or intMode = 4 Then
    blnInsertCaption = True
  Else
    blnInsertCaption = False
  End If
  Dim sStyleNameT1 As String
  If varAlt = "NoAlt" Then
    sStyleNameT1 = g_strStyleCaptionT1
  ElseIf varAlt = "Alt" Then
    sStyleNameT1 = g_strStyleCaptionT1a
  End If
  If Selection.Information(wdWithInTable) = False Then
    Call InsertCaptionTable(strCaptionLabel, varPosition, strTextLabel, varSymbol, _
      varInsertCaptionSuffix, varCaptionSuffix, bChapterNumber, bCaptionSeparator, _
      blnInsertFieldsOnly, blnInsertCaption, intMode, sStyleNameT1)
  End If
  On Error Resume Next
  If intMode = 2 Then
    R.Select
  End If
  On Error GoTo 0
  If intMode = 1 Or intMode = 2 Or intMode = 3 Or intMode = 4 Then
    If blnNoUpdateFieldsAfterCaptionInsertion = False Then
      Call UpdateAllFieldsOnSteroids(False)
    End If
  End If
  Call ReopenRefDialog
  If frmBwtRefDialog.visible Then frmBwtRefDialog.ListBoxTables.TopIndex = frmBwtRefDialog.ListBoxTables.TopIndex + 1
End Sub
Sub Test_fncEquation2007()
  Dim rngR As Range
  Set rngR = Selection.Range
  Debug.Print fncEquation2007(rngR)
  Debug.Print fncEquation2007()
End Sub
Function fncEquation2007(Optional rngR) As Boolean
    On Error Resume Next
    Dim tmpJunk
    If IsMissing(rngR) Then
      tmpJunk = Selection.OMaths(1).ParentOMath.Type
    Else
      tmpJunk = rngR.OMaths(1).ParentOMath.Type
    End If
    If Err.Number = 0 Then
      fncEquation2007 = True
    Else
      fncEquation2007 = False
    End If
    On Error GoTo 0
End Function
Public Sub A_InsertCaptionEquationOld(strInput As String, Optional x As Variant)
  Application.ScreenUpdating = False
  Dim blnEquation2007 As Boolean
  blnEquation2007 = fncEquation2007
  Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
  Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
  Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
  Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
  Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
  Dim blnWithoutNumber As Boolean
  If (blnMissing And blnShift) _
  Or x = "Shift" Or x = "CtrlShift" Then
    blnWithoutNumber = True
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
Dim varHAH
Dim varAlt
Dim bChapterNumber As Byte
Dim varInsertCaptionSuffix As Variant
Dim strTextLabel As String
Dim bCaptionSeparator As Variant
Dim strCaptionLabel As String
Dim varCaptionSuffix As Variant
  Call DefineOptionVariables
  Call DefineStylesP
  If (blnMissing And blnEsc) _
  Or x = "Esc" Then
    Dim NumberOfColumns As Integer
    Dim R As Range
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    If Selection.Information(wdWithInTable) = True Then
      With Selection
        .Style = ActiveDocument.Styles(g_strTableStyleEquation)
        .Tables(1).AutoFitBehavior (wdAutoFitWindow)
        NumberOfColumns = .Tables(1).Columns.Count
        .Columns.PreferredWidthType = wdPreferredWidthPercent
        If NumberOfColumns = 2 Then
          .Tables(1).Columns(1).PreferredWidth = 98
          .Tables(1).Columns(2).PreferredWidth = 2
          .Tables(1).Columns(1).Select
          .Style = ActiveDocument.Styles(g_strStyleEq1L)
        ElseIf NumberOfColumns = 3 Then
          .Tables(1).Columns(1).PreferredWidth = 11
          .Tables(1).Columns(2).PreferredWidth = 78
          .Tables(1).Columns(3).PreferredWidth = 11
          .Tables(1).Columns(1).Select
          .Style = ActiveDocument.Styles(g_strStyleEq1C)
          .Tables(1).Columns(2).Select
          .Style = ActiveDocument.Styles(g_strStyleEq1C)
        End If
        .Tables(1).Columns(NumberOfColumns).Select
        .Style = ActiveDocument.Styles(g_strStyleEqR)
      End With
      R.Select
      Exit Sub
    Else
      MsgBox "Выделение не в таблице."
      Exit Sub
    End If
  End If
  Dim blnInsertFieldsOnly As Variant
  Call DefineWordVariable(True, wv_InsertFieldsOnly, g_blnDefaultInsertFieldsOnly, blnInsertFieldsOnly)
  Dim blnNoUpdateFieldsAfterCaptionInsertion As Variant
  Call DefineWordVariable(True, wv_NoUpdateFieldsAfterCaptionInsertion, _
    g_blnDefaultNoUpdateFieldsAfterCaptionInsertion, blnNoUpdateFieldsAfterCaptionInsertion)
  strTextLabel = g_strTextLabelEquation
  Call MemoryHAH(True, varHAH)
  Call MemoryAlt(True, varAlt)
  If varAlt = "NoAlt" Then
    Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  ElseIf varAlt = "Alt" Then
    Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparator)
  End If
  If varHAH = "H" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingE, g_bDefaultNumberingE, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelEquation1
      varCaptionSuffix = ""
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingEa, g_bDefaultNumberingEa, bChapterNumber)
      varInsertCaptionSuffix = False
      strCaptionLabel = g_strCaptionLabelEquation1A
      varCaptionSuffix = ""
    End If
  ElseIf varHAH = "AH" Then
    If varAlt = "NoAlt" Then
      Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelEquation2
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    ElseIf varAlt = "Alt" Then
      Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumber)
      Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, varInsertCaptionSuffix)
      strCaptionLabel = g_strCaptionLabelEquation2A
      Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
    End If
  End If
Dim blnEqParAbove As Variant
Dim blnEqParBelow As Variant
Dim bEqGoToNextPar As Byte
Dim blnEqWithoutGrid As Variant
  Call DefineWordVariable(True, wv_EqParAbove, g_blnDefaultEqParAbove, blnEqParAbove)
  Call DefineWordVariable(True, wv_EqParBelow, g_blnDefaultEqParBelow, blnEqParBelow)
  Call DefineWordVariable(True, wv_EqGoToNextPar, g_bDefaultEqGoToNextPar, bEqGoToNextPar)
  Call DefineWordVariable(True, wv_EqWithoutGrid, g_blnDefaultEqWithoutGrid, blnEqWithoutGrid)
  If blnEqParAbove = "-1" Then blnEqParAbove = True
  If blnEqParBelow = "-1" Then blnEqParBelow = True
  If blnEqWithoutGrid = "-1" Then blnEqWithoutGrid = True
  If blnEqParAbove = "0" Then blnEqParAbove = False
  If blnEqParBelow = "0" Then blnEqParBelow = False
  If blnEqWithoutGrid = "0" Then blnEqWithoutGrid = False
  If varInsertCaptionSuffix = True Then
    strTextLabel = VBA.Left(strTextLabel, 1) & varCaptionSuffix & VBA.Right(strTextLabel, 1)
  End If
  If blnMissing Then
    If (blnEqWithoutGrid = True And blnCtrl = False) _
    Or (blnEqWithoutGrid = False And blnCtrl = True) Then
      blnEqWithoutGrid = True
    Else
      blnEqWithoutGrid = False
    End If
  ElseIf x = "NoKeyPressed" Then
    blnEqWithoutGrid = True
  ElseIf x = "Ctrl" Or x = "CtrlShift" Then
    blnEqWithoutGrid = False
  End If
  If Selection.Information(wdWithInTable) = True _
  And blnInsertFieldsOnly = False _
  And blnEqWithoutGrid = False _
  Then
    MsgBox "Выделение не должно быть в таблице."
    Exit Sub
  End If
  If blnInsertFieldsOnly = False _
  And Selection.Information(wdWithInTable) = False Then '(!) это обязательно, не то абзац будет удален
    Call RemoveTrashE
  End If
  If blnEquation2007 Then
    blnEqWithoutGrid = False
  End If
  If strInput = "Left" Then
    Call InsertCaptionEquationL( _
            strCaptionLabel, _
            strTextLabel, _
            varInsertCaptionSuffix, _
            varCaptionSuffix, _
            blnEqParAbove, _
            blnEqParBelow, _
            bEqGoToNextPar, _
            bChapterNumber, _
            bCaptionSeparator, _
            blnInsertFieldsOnly, _
            blnEqWithoutGrid, _
            blnWithoutNumber)
  ElseIf strInput = "Center" Then
    Call InsertCaptionEquationC( _
            strCaptionLabel, _
            strTextLabel, _
            varInsertCaptionSuffix, _
            varCaptionSuffix, _
            blnEqParAbove, _
            blnEqParBelow, _
            bEqGoToNextPar, _
            bChapterNumber, _
            bCaptionSeparator, _
            blnInsertFieldsOnly, _
            blnEqWithoutGrid, _
            blnWithoutNumber)
  End If
  If blnShift = False Then
    If blnNoUpdateFieldsAfterCaptionInsertion = False Then
      Call UpdateAllFieldsOnSteroids(False)
    End If
  End If
  Call ReopenRefDialog
  If frmBwtRefDialog.visible Then frmBwtRefDialog.ListBoxEquations.TopIndex = frmBwtRefDialog.ListBoxEquations.TopIndex + 1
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
  Call TransformParagraphEquations
End Sub
Sub TestCreateCaption()
  Dim strCaptionLabel As String
  strCaptionLabel = "BWT_Figure"
  On Error Resume Next
  CaptionLabels(strCaptionLabel).Delete
  On Error GoTo 0
  CaptionLabels.Add Name:=strCaptionLabel
  With CaptionLabels(strCaptionLabel)
    .NumberStyle = wdCaptionNumberStyleArabic
  End With
End Sub
Sub CreateCaption(strCaptionLabel As String, bChapterNumber As Byte, bCaptionSeparator As Variant)
  CaptionLabels.Add Name:=strCaptionLabel
  If bChapterNumber = 0 _
  Or bChapterNumber = 99 Then
    With CaptionLabels(strCaptionLabel)
      .ChapterStyleLevel = 9
      .ChapterStyleLevel = 1
      .Separator = bCaptionSeparator
      .NumberStyle = wdCaptionNumberStyleArabic
      .IncludeChapterNumber = False
    End With
  Else
    With CaptionLabels(strCaptionLabel)
      .ChapterStyleLevel = 9
      .ChapterStyleLevel = bChapterNumber
      .Separator = bCaptionSeparator
      .NumberStyle = wdCaptionNumberStyleArabic
      .IncludeChapterNumber = True
    End With
  End If
End Sub
Sub CreateCaptionFast(strCaptionLabel As String, bChapterNumber As Byte, bCaptionSeparator As Variant)
  CaptionLabels.Add Name:=strCaptionLabel
  If bChapterNumber = 0 _
  Or bChapterNumber = 99 Then
    With CaptionLabels(strCaptionLabel)
      .NumberStyle = wdCaptionNumberStyleArabic
      .IncludeChapterNumber = False
    End With
  Else
    With CaptionLabels(strCaptionLabel)
      .NumberStyle = wdCaptionNumberStyleArabic
      .IncludeChapterNumber = True
      .ChapterStyleLevel = bChapterNumber
      .Separator = bCaptionSeparator
    End With
  End If
End Sub
Sub InsertCaptionFast( _
      strCaptionLabel As String, _
      varPosition As Variant, _
      bChapterNumber As Byte, _
      bCaptionSeparator As Variant, _
      strFTE As String)
  If strFTE = "F" Then
    CaptionLabels.Add Name:="BWT_Temp"
    With CaptionLabels("BWT_Temp")
      .NumberStyle = wdCaptionNumberStyleArabic
      .IncludeChapterNumber = False
    End With
    Selection.InsertCaption Label:="BWT_Temp", Title:="", Position:=varPosition, ExcludeLabel:=1
    If Selection.Information(wdWithInTable) = False Then
      CaptionLabels("BWT_Temp").Delete
    End If
    Selection.TypeBackspace
    Selection.TypeBackspace
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
Dim strCaptionSeparator As String
  Select Case bCaptionSeparator
    Case wdSeparatorPeriod
      strCaptionSeparator = "."
    Case wdSeparatorHyphen
      strCaptionSeparator = "-"
  End Select
  Select Case bChapterNumber
    Case 0
      Selection.TypeText Text:="SEQ " & strCaptionLabel & " \* ARABIC"
    Case 1, 2, 3, 4, 5, 6, 7, 8, 9
      Selection.TypeText Text:="STYLEREF " & bChapterNumber & " \s"
    Case 99
      Selection.TypeText Text:="SEQ " & strCaptionLabel & " \* ARABIC \s " & g_bDefaultNumberingAFTE
    Case Else
      MsgBox "Неверно задан номер главы"
      Exit Sub
  End Select
  Selection.Fields.Update
  If bChapterNumber <> 0 _
  And bChapterNumber <> 99 Then
    With Selection
      If ActiveWindow.View.ShowFieldCodes = True Then
        .MoveRight Unit:=wdCharacter, Count:=2
      Else
        .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        .MoveRight Unit:=wdCharacter, Count:=1
      End If
      .TypeText Text:=strCaptionSeparator
      .Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
    End With
    Select Case bChapterNumber
      Case 1, 2, 3, 4, 5, 6, 7, 8, 9
        Selection.TypeText Text:="SEQ " & strCaptionLabel & " \* ARABIC \s " & bChapterNumber
      Case Else
        MsgBox "Опять неверно задан номер главы"
        Exit Sub
    End Select
    Selection.Fields.Update
  End If
End Sub
Sub InsertCaptionFieldOnly( _
      strCaptionLabel As String, _
      bChapterNumber As Byte, _
      bCaptionSeparator As Variant, _
      varInsertCaptionSuffix As Variant, _
      varCaptionSuffix As Variant)
  If Selection.Range.Start <> Selection.Range.End Then
    Selection.Delete Unit:=wdCharacter, Count:=1
  End If
  If varInsertCaptionSuffix = True Then
    Selection.TypeText Text:=varCaptionSuffix
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
Dim strCaptionSeparator As String
  Select Case bCaptionSeparator
    Case wdSeparatorPeriod
      strCaptionSeparator = "."
    Case wdSeparatorHyphen
      strCaptionSeparator = "-"
  End Select
  Select Case bChapterNumber
    Case 0
      Selection.TypeText Text:="SEQ " & strCaptionLabel & " \* ARABIC"
    Case 1, 2, 3, 4, 5, 6, 7, 8, 9
      Selection.TypeText Text:="STYLEREF " & bChapterNumber & " \s"
    Case 99
      Selection.TypeText Text:="SEQ " & strCaptionLabel & " \* ARABIC \s " & g_bDefaultNumberingAFTE
    Case Else
      MsgBox "Неверно задан номер главы"
      Exit Sub
  End Select
  Selection.Fields.Update
  If bChapterNumber <> 0 _
  And bChapterNumber <> 99 Then
    With Selection
      If ActiveWindow.View.ShowFieldCodes = True Then
        .MoveRight Unit:=wdCharacter, Count:=2
      Else
        .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        .MoveRight Unit:=wdCharacter, Count:=1
      End If
      .TypeText Text:=strCaptionSeparator
      .Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
    End With
    Select Case bChapterNumber
      Case 1, 2, 3, 4, 5, 6, 7, 8, 9
        Selection.TypeText Text:="SEQ " & strCaptionLabel & " \* ARABIC \s " & bChapterNumber
      Case Else
        MsgBox "Опять неверно задан номер главы"
        Exit Sub
    End Select
    Selection.Fields.Update
  End If
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub
Private Sub InsertCaptionTable( _
          strCaptionLabel As String, _
          varPosition As Variant, _
          ByVal strTextLabel As String, _
          ByVal varSymbol As Variant, _
          varInsertCaptionSuffix As Variant, _
          varCaptionSuffix As Variant, _
          bChapterNumber As Byte, _
          bCaptionSeparator As Variant, _
          blnInsertFieldsOnly As Variant, _
          blnInsertCaption As Boolean, _
          intMode As Integer, _
          sStyleNameT1 As String)
Dim lngStart As Long, lngEnd As Long
  lngEnd = 0
  If varSymbol = g_strSymbolAfterCaptionT3 Then varSymbol = ""
  If strTextLabel = g_strSymbolAfterCaptionT3 Then strTextLabel = ""
  If blnInsertCaption = True Then
    If blnInsertFieldsOnly = True Then
      Dim blnAlwaysTL As Variant
      Call DefineWordVariable(True, wv_AlwaysTL, g_blnDefaultAlwaysTL, blnAlwaysTL)
      If blnAlwaysTL Then Selection.TypeText strTextLabel & " "
      Call InsertCaptionFieldOnly(strCaptionLabel, bChapterNumber, bCaptionSeparator, _
            varInsertCaptionSuffix, varCaptionSuffix)
      If blnAlwaysTL Then Selection.TypeText varSymbol
      Exit Sub
    End If
    Call InsertCaptionFast(strCaptionLabel, varPosition, bChapterNumber, bCaptionSeparator, "T")
    Selection.EndKey Unit:=wdLine
    lngEnd = Selection.Range.Start
  End If
  Selection.HomeKey Unit:=wdLine
  lngStart = Selection.Range.Start
  If lngEnd = 0 Then
    lngEnd = lngStart
  End If
  Dim oRng As Range
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  Dim rngCaptionT As Range
  If strTextLabel <> "" Then
    If Selection.StoryType = wdTextFrameStory Then
      Call ApplyIfExistStyle(g_strCharacterStyleTable)
      Selection.TypeText Text:=strTextLabel
      Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
      Selection.TypeText Text:=VBA.ChrW(160)
      Set rngCaptionT = ActiveDocument.Range(lngStart, Selection.Range.End)
    Else
      Selection.TypeText Text:=strTextLabel & g_strSpaceFT
      If VBA.Right(strTextLabel, 1) = "." Then
        Set rngCaptionT = ActiveDocument.Range(lngStart, Selection.Range.End - 3)
      Else
        Set rngCaptionT = ActiveDocument.Range(lngStart, Selection.Range.End - 1)
      End If
    End If
  End If
  If varInsertCaptionSuffix = True Then
    Selection.TypeText Text:=varCaptionSuffix
  End If
  Dim R As Range
  With Selection
    .EndKey Unit:=wdLine
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    .TypeText Text:=varSymbol
    If .Information(wdWithInTable) = False And (intMode = 1 Or intMode = 3 Or intMode = 4) Then
      .Style = ActiveDocument.Styles(sStyleNameT1)
    End If
    .EndKey Unit:=wdLine
  End With
  Dim blnTableSpacing As Variant
  Call DefineWordVariable(True, wv_TableSpacing, g_blnDefaultTableSpacing, blnTableSpacing)
  If blnTableSpacing Then
    If Selection.StoryType = wdTextFrameStory Then
    Else
      rngCaptionT.Select
      Call ApplyIfExistStyle(g_strCharacterStyleTable)
      Selection.EndKey Unit:=wdLine
    End If
  End If
  Dim rngR As Range
  Dim blnBoldTextLabelT As Variant
  Call DefineWordVariable(True, wv_BoldTextLabelT, g_blnDefaultBoldTextLabelT, blnBoldTextLabelT)
  If blnBoldTextLabelT = True And varSymbol <> "" Then
    Selection.TypeText Text:="x"
    If Selection.StoryType = wdTextFrameStory Then
      With Selection.ShapeRange(1).TextFrame.TextRange
        Set rngR = .Characters(rngCaptionT.Start + 1)
        rngR.End = .Characters(rngCaptionT.End).End
        rngR.Select
      End With
    Else
      oRng.Select
    End If
    Selection.Font.Bold = True
    Selection.EndKey Unit:=wdLine
    Selection.TypeBackspace
  End If
  Dim blnBoldSymbolAfterCaptionT As Variant
  Call DefineWordVariable(True, wv_BoldSymbolAfterCaptionT, g_blnDefaultBoldSymbolAfterCaptionT, blnBoldSymbolAfterCaptionT)
  If blnBoldSymbolAfterCaptionT = True And varSymbol <> "" Then
    If Selection.StoryType = wdTextFrameStory Then
      With Selection.ShapeRange(1).TextFrame.TextRange
        Set rngR = .Characters(R.End + 1)
        Debug.Print R.End
        rngR.End = R.End + Len(varSymbol) - 1
        Debug.Print rngR.End
        rngR.Select
      End With
    Else
      R.Select
      lngEnd = Selection.Range.Start
      Selection.EndKey Unit:=wdLine
      ActiveDocument.Range(Start:=lngEnd, End:=Selection.Range.Start - 1).Select
    End If
    Selection.Font.Bold = True
    Selection.EndKey Unit:=wdLine
  End If
End Sub
Sub Test_TextRange()
  If Selection.StoryType = wdTextFrameStory Then
    Dim rngR As Range
    With Selection.ShapeRange(1).TextFrame.TextRange
      Set rngR = .Characters(1)
      rngR.End = .Characters(7).End
      rngR.Select
    End With
  End If
End Sub
Private Sub InsertCaptionFigure( _
          strCaptionLabel As String, _
          varPosition As Variant, _
          ByVal strTextLabel As String, _
          ByVal varSymbol As Variant, _
          varInsertCaptionSuffix As Variant, _
          varCaptionSuffix As Variant, _
          bChapterNumber As Byte, _
          bCaptionSeparator As Variant, _
          blnInsertFieldsOnly As Variant, _
          sStyleNameF1 As String)
Dim lngStart As Long, lngEnd As Long
Dim oRng As Range
  If varSymbol = g_strSymbolAfterCaptionF3 Then varSymbol = ""
  If strTextLabel = g_strSymbolAfterCaptionF3 Then strTextLabel = ""
  If blnInsertFieldsOnly = True Then
    Dim blnAlwaysTL As Variant
    Call DefineWordVariable(True, wv_AlwaysTL, g_blnDefaultAlwaysTL, blnAlwaysTL)
    If blnAlwaysTL Then Selection.TypeText strTextLabel & " "
    Call InsertCaptionFieldOnly(strCaptionLabel, bChapterNumber, bCaptionSeparator, _
          varInsertCaptionSuffix, varCaptionSuffix)
    If blnAlwaysTL Then Selection.TypeText varSymbol
    Exit Sub
  End If
Dim blnErrorApplyStyle As Boolean
  On Error Resume Next
  Selection.Style = ActiveDocument.Styles(g_strStyleF1)
  If Err.Number <> 0 Then
    blnErrorApplyStyle = True
  Else
    blnErrorApplyStyle = False
  End If
  On Error GoTo 0
  If blnErrorApplyStyle = True Then
    Selection.MoveRight Unit:=wdCharacter, Count:=1
    Selection.Style = ActiveDocument.Styles(g_strStyleF2)
    Selection.TypeParagraph
  End If
  Call InsertCaptionFast(strCaptionLabel, varPosition, bChapterNumber, bCaptionSeparator, "F")
  Selection.EndKey Unit:=wdLine
  lngEnd = Selection.Range.Start
  Selection.HomeKey Unit:=wdLine
  lngStart = Selection.Range.Start
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  If strTextLabel <> "" Then
    Selection.TypeText Text:=strTextLabel & g_strSpaceFT
  End If
  If varInsertCaptionSuffix = True Then
    Selection.TypeText Text:=varCaptionSuffix
  End If
Dim R As Range
  With Selection
    .EndKey Unit:=wdLine
    Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
    .TypeText Text:=varSymbol
    .Style = ActiveDocument.Styles(sStyleNameF1)
    .EndKey Unit:=wdLine
  End With
Dim blnBoldTextLabelF As Variant
  Call DefineWordVariable(True, wv_BoldTextLabelF, g_blnDefaultBoldTextLabelF, blnBoldTextLabelF)
  If blnBoldTextLabelF = True And varSymbol <> "" Then
    Selection.TypeText Text:="x"
    oRng.Select
    Selection.Font.Bold = True
    Selection.EndKey Unit:=wdLine
    Selection.TypeBackspace
  End If
Dim blnBoldSymbolAfterCaptionF As Variant
  Call DefineWordVariable(True, wv_BoldSymbolAfterCaptionF, g_blnDefaultBoldSymbolAfterCaptionF, blnBoldSymbolAfterCaptionF)
  If blnBoldSymbolAfterCaptionF = True And varSymbol <> "" Then
    R.Select
    lngEnd = Selection.Range.Start
    Selection.EndKey Unit:=wdLine
    ActiveDocument.Range(Start:=lngEnd, End:=Selection.Range.Start - 1).Select
    Selection.Font.Bold = True
    Selection.EndKey Unit:=wdLine
  End If
End Sub
Public Sub InsertCaptionEquationL( _
          strCaptionLabel As String, _
          strTextLabel As String, _
          varInsertCaptionSuffix As Variant, _
          varCaptionSuffix As Variant, _
          blnEqParAbove As Variant, _
          blnEqParBelow As Variant, _
          bEqGoToNextPar As Byte, _
          bChapterNumber As Byte, _
          bCaptionSeparator As Variant, _
          blnInsertFieldsOnly As Variant, _
          blnEqWithoutGrid As Variant, _
          blnWithoutNumber, _
          Optional iParCount As Integer = 0)
  If blnInsertFieldsOnly = True Then
    Dim blnAlwaysTL As Variant
    Call DefineWordVariable(True, wv_AlwaysTL, g_blnDefaultAlwaysTL, blnAlwaysTL)
    If blnAlwaysTL Then Selection.TypeText "("
    Call InsertCaptionFieldOnly(strCaptionLabel, bChapterNumber, bCaptionSeparator, varInsertCaptionSuffix, varCaptionSuffix)
    If blnAlwaysTL Then Selection.TypeText ")"
    Exit Sub
  End If
Dim lngStartOfEq As Long
Dim lngEndOfInitialSelection As Long
  lngEndOfInitialSelection = Selection.Range.End
  Selection.StartOf Unit:=wdParagraph
  If Selection.Range.Start <> lngEndOfInitialSelection Then
    ActiveDocument.Range(Start:=Selection.Range.Start, End:=lngEndOfInitialSelection).Select
    Selection.Find.ClearFormatting
    With Selection.Find
      .Text = "^l"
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
    If Selection.Find.Execute Then
      Selection.MoveRight Unit:=wdCharacter, Count:=1
    End If
  End If
  lngStartOfEq = Selection.Range.Start
Dim rngStartOfEq As Range
  Set rngStartOfEq = ActiveDocument.Range(Start:=lngStartOfEq, End:=lngStartOfEq)
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = ""
    .Forward = True
    .Wrap = wdFindStop
  End With
  Selection.Find.Execute
Dim x1, x2
Dim blnEmptyParagraph As Boolean
  If Selection.Text = VBA.Chr(13) Then
    blnEmptyParagraph = True
  Else
    blnEmptyParagraph = False
  End If
  rngStartOfEq.Select
  Selection.Style = ActiveDocument.Styles(g_strStyleBT)
  If blnEqWithoutGrid = False Then
    Selection.TypeParagraph
  End If
  x1 = Selection.Range.Start
  Set rngStartOfEq = ActiveDocument.Range(Start:=x1, End:=x1)
  Selection.Expand wdParagraph
  x2 = Selection.Range.End
  x2 = x2 - 1
  ActiveDocument.Range(Start:=x2, End:=x2).Select
  With Selection
    .EndKey Unit:=wdLine
    If blnWithoutNumber Then
      .TypeText Text:=vbTab
    Else
      .TypeText Text:=vbTab & strTextLabel
      .MoveLeft Unit:=wdCharacter, Count:=1
      Call InsertCaptionFast(strCaptionLabel, wdCaptionPositionBelow, bChapterNumber, bCaptionSeparator, "E")
      Selection.EndKey Unit:=wdLine
    End If
  End With
  If blnEqWithoutGrid = True Then
    Selection.Style = ActiveDocument.Styles(g_strStyleEq1L)
    Exit Sub
  End If
  Selection.Style = ActiveDocument.Styles(g_strStyleBT)
  x2 = Selection.Range.Start
  ActiveDocument.Range(Start:=x1, End:=x2).Select
  With Selection
    .ConvertToTable Separator:=wdSeparateByTabs, NumColumns:=2, NumRows:=1
    .Style = ActiveDocument.Styles(g_strTableStyleEquation)
    .Style = ActiveDocument.Styles(g_strStyleEq1L)
    .Columns.PreferredWidthType = wdPreferredWidthPercent
      .Tables(1).Columns(1).PreferredWidth = 98
      .Tables(1).Columns(2).PreferredWidth = 2
    If iParCount > 1 Then
      .Tables(1).Columns(1).Select
      Selection.Paste
      Selection.TypeBackspace
    End If
    .Tables(1).Columns(2).Select
    .Style = ActiveDocument.Styles(g_strStyleEqR)
    .Cells.VerticalAlignment = wdCellAlignVerticalCenter
    .Tables(1).AutoFitBehavior (wdAutoFitWindow)
  End With
Dim lngStart As Long, lngEnd As Long
Dim oRng As Range
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  Selection.MoveUp Unit:=wdLine, Count:=1
  If blnEqParAbove = False Then Selection.Delete Unit:=wdCharacter, Count:=1
  Selection.MoveDown Unit:=wdParagraph, Count:=3
  Selection.Style = ActiveDocument.Styles(g_strStyleBT)
  If blnEqParBelow = False Then Selection.Delete Unit:=wdCharacter, Count:=1
  oRng.Select
  Select Case bEqGoToNextPar
    Case 0
      Selection.MoveRight Unit:=wdCharacter, Count:=2
    Case 1
      Selection.MoveLeft Unit:=wdCharacter, Count:=2
    Case 2
      If blnEmptyParagraph = True Then
        Selection.MoveLeft Unit:=wdCharacter, Count:=2
      Else
        Selection.MoveRight Unit:=wdCharacter, Count:=2
      End If
  End Select
  Set oRng = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
  rngStartOfEq.Select
  On Error Resume Next
  Selection.OMaths(1).ParentOMath.Justification = wdOMathJcLeft
  On Error GoTo 0
  oRng.Select
End Sub
Public Sub InsertCaptionEquationC( _
          strCaptionLabel As String, _
          strTextLabel As String, _
          varInsertCaptionSuffix As Variant, _
          varCaptionSuffix As Variant, _
          blnEqParAbove As Variant, _
          blnEqParBelow As Variant, _
          bEqGoToNextPar As Byte, _
          bChapterNumber As Byte, _
          bCaptionSeparator As Variant, _
          blnInsertFieldsOnly As Variant, _
          blnEqWithoutGrid As Variant, _
          blnWithoutNumber As Boolean, _
          Optional iParCount As Integer = 0)
  If blnInsertFieldsOnly = True Then
    Dim blnAlwaysTL As Variant
    Call DefineWordVariable(True, wv_AlwaysTL, g_blnDefaultAlwaysTL, blnAlwaysTL)
    If blnAlwaysTL Then Selection.TypeText "("
    Call InsertCaptionFieldOnly(strCaptionLabel, bChapterNumber, bCaptionSeparator, varInsertCaptionSuffix, varCaptionSuffix)
    If blnAlwaysTL Then Selection.TypeText ")"
    Exit Sub
  End If
Dim lngStartOfEq As Long
Dim lngEndOfInitialSelection As Long
  lngEndOfInitialSelection = Selection.Range.End
  Selection.StartOf Unit:=wdParagraph
  If Selection.Range.Start <> lngEndOfInitialSelection Then
    ActiveDocument.Range(Start:=Selection.Range.Start, End:=lngEndOfInitialSelection).Select
    Selection.Find.ClearFormatting
    With Selection.Find
      .Text = "^l"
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
    If Selection.Find.Execute Then
      Selection.MoveRight Unit:=wdCharacter, Count:=1
    End If
  End If
  lngStartOfEq = Selection.Range.Start
Dim rngStartOfEq As Range
  Set rngStartOfEq = ActiveDocument.Range(Start:=lngStartOfEq, End:=lngStartOfEq)
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = ""
    .Forward = True
    .Wrap = wdFindStop
  End With
  Selection.Find.Execute
Dim x1, x2
Dim blnEmptyParagraph As Boolean
  If Selection.Text = VBA.Chr(13) Then
    blnEmptyParagraph = True
  Else
    blnEmptyParagraph = False
  End If
  rngStartOfEq.Select
  Selection.Style = ActiveDocument.Styles(g_strStyleBT)
  If blnEqWithoutGrid = False Then
    Selection.TypeParagraph
  End If
  Selection.HomeKey Unit:=wdLine
 x1 = Selection.Range.Start
 Selection.TypeText Text:=vbTab
  Selection.Expand wdParagraph
  x2 = Selection.Range.End
  x2 = x2 - 1
  ActiveDocument.Range(Start:=x2, End:=x2).Select
 With Selection
    .EndKey Unit:=wdLine
    If blnWithoutNumber Then
      .TypeText Text:=vbTab
    Else
      .TypeText Text:=vbTab & strTextLabel
      .MoveLeft Unit:=wdCharacter, Count:=1
      Call InsertCaptionFast(strCaptionLabel, wdCaptionPositionBelow, bChapterNumber, bCaptionSeparator, "E")
      Selection.EndKey Unit:=wdLine
    End If
  End With
  If blnEqWithoutGrid = True Then
    Selection.Style = ActiveDocument.Styles(g_strStyleEq1C)
    Exit Sub
  End If
  Selection.Style = ActiveDocument.Styles(g_strStyleBT)
  x2 = Selection.Range.Start
  ActiveDocument.Range(Start:=x1, End:=x2).Select
  With Selection
    .ConvertToTable Separator:=wdSeparateByTabs, NumColumns:=3, NumRows:=1
    .Style = ActiveDocument.Styles(g_strTableStyleEquation)
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .Columns.PreferredWidthType = wdPreferredWidthPercent
    .Tables(1).Columns(1).PreferredWidth = 11
    .Tables(1).Columns(2).PreferredWidth = 78
    .Tables(1).Columns(3).PreferredWidth = 11
    If iParCount > 1 Then
      .Tables(1).Columns(2).Select
      Selection.Paste
      Selection.TypeBackspace
    End If
    .Tables(1).Columns(3).Select
    .Style = ActiveDocument.Styles(g_strStyleEqR)
    .Cells.VerticalAlignment = wdCellAlignVerticalCenter
    .Tables(1).AutoFitBehavior (wdAutoFitWindow)
  End With
Dim lngStart As Long, lngEnd As Long
Dim oRng As Range
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  Selection.MoveUp Unit:=wdLine, Count:=1
  If blnEqParAbove = False Then Selection.Delete Unit:=wdCharacter, Count:=1
  If iParCount = 1 Then
    Selection.MoveDown Unit:=wdParagraph, Count:=4
  Else
    Selection.MoveDown Unit:=wdParagraph, Count:=3 + iParCount
  End If
  Selection.Style = ActiveDocument.Styles(g_strStyleBT)
  If blnEqParBelow = False Then
    Selection.Delete Unit:=wdCharacter, Count:=1
  End If
  oRng.Select
  Select Case bEqGoToNextPar
    Case 0
      Selection.MoveRight Unit:=wdCharacter, Count:=2
    Case 1
      Selection.MoveLeft Unit:=wdCharacter, Count:=2
    Case 2
      If blnEmptyParagraph = True Then
        Selection.MoveLeft Unit:=wdCharacter, Count:=2
      Else
        Selection.MoveRight Unit:=wdCharacter, Count:=2
      End If
  End Select
End Sub
Public Sub ReopenRefDialog()
  If frmBwtRefDialog.visible Then
    Unload frmBwtRefDialog
    Call B_RefDialog
  End If
End Sub
Public Sub ReopenInsertFieldDialog()
  If frmInsertFieldDialog.visible Then
    Unload frmInsertFieldDialog
    Call G_InsertFieldDialog
  End If
End Sub
Public Sub OpenCloseRefDialog()
  If frmBwtRefDialog.visible Then
    Unload frmBwtRefDialog
    Call B_RefDialog
  Else
    Call B_RefDialog
    Unload frmBwtRefDialog
  End If
End Sub
Public Sub ReopenHeaderFooterDialog()
  If frmBwtHeaderFooterDialog.visible And g_blnModal = False Then
    Unload frmBwtHeaderFooterDialog
    Call InvokeHeaderFooterDialog
  End If
End Sub
Public Sub CreateCaptionsAll(Optional ByVal x)
  Call CreateCaptionsAllWithoutFieldUpDate(x)
End Sub
Public Sub CreateCaptionsAllWithoutFieldUpDate(Optional ByVal x)
Dim bCaptionSeparator
Dim bCaptionSeparatorA
Dim bChapterNumberF As Byte
Dim bChapterNumberT As Byte
Dim bChapterNumberE As Byte
Dim bChapterNumberAFTE As Byte
Dim bChapterNumberFa As Byte
Dim bChapterNumberTa As Byte
Dim bChapterNumberEa As Byte
Dim bChapterNumberAFTEa As Byte
Dim strCaptionLabel As String
  Call DefineOptionVariables
  Call DefineStylesP
  Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparatorA)
  If IsMissing(x) Then
    Call DefineWordVariable(True, wv_NumberingF, g_bDefaultNumberingF, bChapterNumberF)
    Call DefineWordVariable(True, wv_NumberingT, g_bDefaultNumberingT, bChapterNumberT)
    Call DefineWordVariable(True, wv_NumberingE, g_bDefaultNumberingE, bChapterNumberE)
    Call DefineWordVariable(True, wv_NumberingFa, g_bDefaultNumberingFa, bChapterNumberFa)
    Call DefineWordVariable(True, wv_NumberingTa, g_bDefaultNumberingTa, bChapterNumberTa)
    Call DefineWordVariable(True, wv_NumberingEa, g_bDefaultNumberingEa, bChapterNumberEa)
  Else
    bChapterNumberF = x
    bChapterNumberT = x
    bChapterNumberE = x
    bChapterNumberFa = x
    bChapterNumberTa = x
    bChapterNumberEa = x
  End If
  Call CreateCaption(g_strCaptionLabelFigure1, bChapterNumberF, bCaptionSeparator)
  Call CreateCaption(g_strCaptionLabelTable1, bChapterNumberT, bCaptionSeparator)
  Call CreateCaption(g_strCaptionLabelEquation1, bChapterNumberE, bCaptionSeparator)
  Call CreateCaption(g_strCaptionLabelFigure1A, bChapterNumberFa, bCaptionSeparatorA)
  Call CreateCaption(g_strCaptionLabelTable1A, bChapterNumberTa, bCaptionSeparatorA)
  Call CreateCaption(g_strCaptionLabelEquation1A, bChapterNumberEa, bCaptionSeparatorA)
  If IsMissing(x) Then
    Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumberAFTE)
    Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumberAFTEa)
  Else
    bChapterNumberAFTE = x
    bChapterNumberAFTEa = x
  End If
  strCaptionLabel = g_strCaptionLabelFigure2
  Call CreateCaption(strCaptionLabel, bChapterNumberAFTE, bCaptionSeparator)
  strCaptionLabel = g_strCaptionLabelTable2
  Call CreateCaption(strCaptionLabel, bChapterNumberAFTE, bCaptionSeparator)
  strCaptionLabel = g_strCaptionLabelEquation2
  Call CreateCaption(strCaptionLabel, bChapterNumberAFTE, bCaptionSeparator)
  strCaptionLabel = g_strCaptionLabelFigure2A
  Call CreateCaption(strCaptionLabel, bChapterNumberAFTEa, bCaptionSeparatorA)
  strCaptionLabel = g_strCaptionLabelTable2A
  Call CreateCaption(strCaptionLabel, bChapterNumberAFTEa, bCaptionSeparatorA)
  strCaptionLabel = g_strCaptionLabelEquation2A
  Call CreateCaption(strCaptionLabel, bChapterNumberAFTEa, bCaptionSeparatorA)
  If IsMissing(x) And bChapterNumberAFTE = 99 Then
    ActiveWindow.View.ShowFieldCodes = True
    Call RepairAppendixFTE(g_strCaptionLabelFigure2)
    Call RepairAppendixFTE(g_strCaptionLabelTable2)
    Call RepairAppendixFTE(g_strCaptionLabelEquation2)
    ActiveWindow.View.ShowFieldCodes = False
  End If
  If IsMissing(x) And bChapterNumberAFTEa = 99 Then
    ActiveWindow.View.ShowFieldCodes = True
    Call RepairAppendixFTE(g_strCaptionLabelFigure2A)
    Call RepairAppendixFTE(g_strCaptionLabelTable2A)
    Call RepairAppendixFTE(g_strCaptionLabelEquation2A)
    ActiveWindow.View.ShowFieldCodes = False
  End If
End Sub
Public Sub CreateCaptionsForRefDialog()
Dim bCaptionSeparator
Dim bCaptionSeparatorA
Dim bChapterNumberF As Byte
Dim bChapterNumberT As Byte
Dim bChapterNumberE As Byte
Dim bChapterNumberAFTE As Byte
Dim bChapterNumberFa As Byte
Dim bChapterNumberTa As Byte
Dim bChapterNumberEa As Byte
Dim bChapterNumberAFTEa As Byte
Dim strCaptionLabel As String
  Call DefineOptionVariables
  Call DefineStylesP
  Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparatorA)
  Call DefineWordVariable(True, wv_NumberingF, g_bDefaultNumberingF, bChapterNumberF)
  Call DefineWordVariable(True, wv_NumberingT, g_bDefaultNumberingT, bChapterNumberT)
  Call DefineWordVariable(True, wv_NumberingE, g_bDefaultNumberingE, bChapterNumberE)
  Call DefineWordVariable(True, wv_NumberingFa, g_bDefaultNumberingFa, bChapterNumberFa)
  Call DefineWordVariable(True, wv_NumberingTa, g_bDefaultNumberingTa, bChapterNumberTa)
  Call DefineWordVariable(True, wv_NumberingEa, g_bDefaultNumberingEa, bChapterNumberEa)
  Call CreateCaptionFast(g_strCaptionLabelFigure1, bChapterNumberF, bCaptionSeparator)
  Call CreateCaptionFast(g_strCaptionLabelTable1, bChapterNumberT, bCaptionSeparator)
  Call CreateCaptionFast(g_strCaptionLabelEquation1, bChapterNumberE, bCaptionSeparator)
  Call CreateCaptionFast(g_strCaptionLabelFigure1A, bChapterNumberFa, bCaptionSeparatorA)
  Call CreateCaptionFast(g_strCaptionLabelTable1A, bChapterNumberTa, bCaptionSeparatorA)
  Call CreateCaptionFast(g_strCaptionLabelEquation1A, bChapterNumberEa, bCaptionSeparatorA)
  Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumberAFTE)
  Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumberAFTEa)
  strCaptionLabel = g_strCaptionLabelFigure2
  Call CreateCaptionFast(strCaptionLabel, bChapterNumberAFTE, bCaptionSeparator)
  strCaptionLabel = g_strCaptionLabelTable2
  Call CreateCaptionFast(strCaptionLabel, bChapterNumberAFTE, bCaptionSeparator)
  strCaptionLabel = g_strCaptionLabelEquation2
  Call CreateCaptionFast(strCaptionLabel, bChapterNumberAFTE, bCaptionSeparator)
  strCaptionLabel = g_strCaptionLabelFigure2A
  Call CreateCaptionFast(strCaptionLabel, bChapterNumberAFTEa, bCaptionSeparatorA)
  strCaptionLabel = g_strCaptionLabelTable2A
  Call CreateCaptionFast(strCaptionLabel, bChapterNumberAFTEa, bCaptionSeparatorA)
  strCaptionLabel = g_strCaptionLabelEquation2A
  Call CreateCaptionFast(strCaptionLabel, bChapterNumberAFTEa, bCaptionSeparatorA)
End Sub
Sub RepairAppendixFTE(s As String)
  Selection.Find.ClearFormatting
  Selection.Find.Replacement.ClearFormatting
  With Selection.Find
    .Text = "SEQ " & s & " \* ARABIC"
    .Replacement.Text = "SEQ " & s & " \* ARABIC \s 6"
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
Public Function VariableNotExists(strVariableName As String) As Boolean
  On Error Resume Next
  If ActiveDocument.Variables(strVariableName).Name <> "" Then
    If Err.Number = 0 Then
      VariableNotExists = False
    Else
      VariableNotExists = True
    End If
  End If
End Function
Public Sub ChangeNumerationFTE(sInput As String)
  Application.ScreenUpdating = False
  If Selection.Paragraphs.Count < 2 Then
    MsgBox "Выделите не менее двух абзацев!" & vbCr & "Завершение макроса."
    Exit Sub
  End If
Dim lngVerticalScroll
Dim k As Long, nk As Long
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
Dim blnP As Boolean
  If ActiveWindow.View.ShowFieldCodes = False Then
    blnP = False
    ActiveWindow.View.ShowFieldCodes = True
  Else
    blnP = True
  End If
Dim myRange As Range
  Set myRange = ActiveDocument.Range(Selection.Range.Start, Selection.Range.End)
  Call DefineStylesP
  Call DefineStylesL
  Call DefineListNumNames
  Call CreateCaptionsAll(1)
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
Dim blnUseListnumH1 As Variant
  Call DefineWordVariable(True, wv_UseListnumH1, g_blnDefaultUseListnumH1, blnUseListnumH1)
  If sInput = "H" Then
    ActiveWindow.View.ShowFieldCodes = True
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable2, g_strCaptionLabelTable1)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure2, g_strCaptionLabelFigure1)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation2, g_strCaptionLabelEquation1)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable2A, g_strCaptionLabelTable1A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure2A, g_strCaptionLabelFigure1A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation2A, g_strCaptionLabelEquation1A)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading1, g_strStyleHeading1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading2, g_strStyleHeading2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading3, g_strStyleHeading3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading4, g_strStyleHeading4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading5, g_strStyleHeading5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliographyAH, g_strStyleBibliography)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI1, g_strStyleHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI2, g_strStyleHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI3, g_strStyleHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI4, g_strStyleHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI5, g_strStyleHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS1, g_strStyleHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS2, g_strStyleHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS3, g_strStyleHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS4, g_strStyleHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS5, g_strStyleHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA1, g_strStyleHISA1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA2, g_strStyleHISA2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA3, g_strStyleHISA3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA4, g_strStyleHISA4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA5, g_strStyleHISA5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliographyAHAlt, g_strStyleBibliographyAlt)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI1, g_strStyleHHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI2, g_strStyleHHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI3, g_strStyleHHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI4, g_strStyleHHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI5, g_strStyleHHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS1, g_strStyleHHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS2, g_strStyleHHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS3, g_strStyleHHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS4, g_strStyleHHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS5, g_strStyleHHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeAppendixHeading1, g_strStyleBeforeHeading1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeAHISA1, g_strStyleBeforeHISA1)
    ActiveWindow.View.ShowFieldCodes = False
    If blnUseListnumH1 = False Then
      g_strListNumNameH = ""
      g_strListNumNameHAlt = ""
    End If
    Call DefineListNumNames
    ActiveWindow.View.ShowFieldCodes = True
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameAH, g_strListNumNameH)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameAHAlt, g_strListNumNameHAlt)
  ElseIf sInput = "AH" Then
    ActiveWindow.View.ShowFieldCodes = True
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable1, g_strCaptionLabelTable2)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure1, g_strCaptionLabelFigure2)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation1, g_strCaptionLabelEquation2)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable1A, g_strCaptionLabelTable2A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure1A, g_strCaptionLabelFigure2A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation1A, g_strCaptionLabelEquation2A)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading1, g_strStyleAppendixHeading1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading2, g_strStyleAppendixHeading2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading3, g_strStyleAppendixHeading3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading4, g_strStyleAppendixHeading4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading5, g_strStyleAppendixHeading5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliography, g_strStyleBibliographyAH)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI1, g_strStyleAHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI2, g_strStyleAHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI3, g_strStyleAHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI4, g_strStyleAHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI5, g_strStyleAHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS1, g_strStyleAHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS2, g_strStyleAHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS3, g_strStyleAHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS4, g_strStyleAHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS5, g_strStyleAHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA1, g_strStyleAHISA1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA2, g_strStyleAHISA2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA3, g_strStyleAHISA3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA4, g_strStyleAHISA4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA5, g_strStyleAHISA5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliographyAlt, g_strStyleBibliographyAHAlt)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI1, g_strStyleAHHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI2, g_strStyleAHHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI3, g_strStyleAHHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI4, g_strStyleAHHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI5, g_strStyleAHHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS1, g_strStyleAHHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS2, g_strStyleAHHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS3, g_strStyleAHHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS4, g_strStyleAHHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS5, g_strStyleAHHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeHeading1, g_strStyleBeforeAppendixHeading1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeHISA1, g_strStyleBeforeAHISA1)
    ActiveWindow.View.ShowFieldCodes = False
    If blnUseListnumH1 = False Then
      g_strListNumNameAH = ""
      g_strListNumNameAHAlt = ""
    End If
    Call DefineListNumNames
    ActiveWindow.View.ShowFieldCodes = True
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameH, g_strListNumNameAH)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameHAlt, g_strListNumNameAHAlt)
  ElseIf sInput = "HAH_ALT" Then
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable1, g_strCaptionLabelTable1A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure1, g_strCaptionLabelFigure1A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation1, g_strCaptionLabelEquation1A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable2, g_strCaptionLabelTable2A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure2, g_strCaptionLabelFigure2A)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation2, g_strCaptionLabelEquation2A)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading1, g_strStyleHISA1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading2, g_strStyleHISA2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading3, g_strStyleHISA3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading4, g_strStyleHISA4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHeading5, g_strStyleHISA5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliography, g_strStyleBibliographyAlt)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI1, g_strStyleHHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI2, g_strStyleHHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI3, g_strStyleHHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI4, g_strStyleHHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHI5, g_strStyleHHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS1, g_strStyleHHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS2, g_strStyleHHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS3, g_strStyleHHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS4, g_strStyleHHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHIS5, g_strStyleHHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading1, g_strStyleAHISA1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading2, g_strStyleAHISA2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading3, g_strStyleAHISA3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading4, g_strStyleAHISA4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAppendixHeading5, g_strStyleAHISA5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliographyAH, g_strStyleBibliographyAHAlt)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI1, g_strStyleAHHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI2, g_strStyleAHHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI3, g_strStyleAHHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI4, g_strStyleAHHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHI5, g_strStyleAHHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS1, g_strStyleAHHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS2, g_strStyleAHHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS3, g_strStyleAHHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS4, g_strStyleAHHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHIS5, g_strStyleAHHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeHeading1, g_strStyleBeforeHISA1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeAppendixHeading1, g_strStyleBeforeAHISA1)
    ActiveWindow.View.ShowFieldCodes = False
    If blnUseListnumH1 = False Then
      g_strListNumNameHAlt = ""
      g_strListNumNameAHAlt = ""
    End If
    Call ReplaceParagraphStylesInSelection(g_strStyleHNoNum1, g_strStyleHNoNum5)
    Call ReplaceParagraphStylesInSelection(g_strStyleHNoNum2, g_strStyleHNoNum6)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1Main7, g_strStyleL1AltMain7, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1Main8, g_strStyleL1AltMain8, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1Main9, g_strStyleL1AltMain9, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1X7, g_strStyleL1AltX7, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1X8, g_strStyleL1AltX8, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1X9, g_strStyleL1AltX9, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleCaptionF1, g_strStyleCaptionF1a)
    Call ReplaceParagraphStylesInSelection(g_strStyleCaptionT1, g_strStyleCaptionT1a)
    Call DefineListNumNames
    ActiveWindow.View.ShowFieldCodes = True
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameH, g_strListNumNameHAlt)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameAH, g_strListNumNameAHAlt)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameL1Main, g_strListNumNameL1AltMain)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameL1X, g_strListNumNameL1AltX)
  ElseIf sInput = "HAH_Standard" Then
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable1A, g_strCaptionLabelTable1)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure1A, g_strCaptionLabelFigure1)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation1A, g_strCaptionLabelEquation1)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelTable2A, g_strCaptionLabelTable2)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelFigure2A, g_strCaptionLabelFigure2)
    Call ChangeFieldsBWT("SEQ", "", g_strCaptionLabelEquation2A, g_strCaptionLabelEquation2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA1, g_strStyleHeading1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA2, g_strStyleHeading2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA3, g_strStyleHeading3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA4, g_strStyleHeading4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHISA5, g_strStyleHeading5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliographyAlt, g_strStyleBibliography)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI1, g_strStyleHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI2, g_strStyleHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI3, g_strStyleHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI4, g_strStyleHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHI5, g_strStyleHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS1, g_strStyleHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS2, g_strStyleHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS3, g_strStyleHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS4, g_strStyleHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleHHIS5, g_strStyleHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA1, g_strStyleAppendixHeading1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA2, g_strStyleAppendixHeading2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA3, g_strStyleAppendixHeading3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA4, g_strStyleAppendixHeading4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHISA5, g_strStyleAppendixHeading5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBibliographyAHAlt, g_strStyleBibliographyAH)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI1, g_strStyleAHI1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI2, g_strStyleAHI2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI3, g_strStyleAHI3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI4, g_strStyleAHI4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHI5, g_strStyleAHI5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS1, g_strStyleAHIS1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS2, g_strStyleAHIS2)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS3, g_strStyleAHIS3)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS4, g_strStyleAHIS4)
    Call A_FindAndReplaceHeadingStyles(g_strStyleAHHIS5, g_strStyleAHIS5)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeHISA1, g_strStyleBeforeHeading1)
    Call A_FindAndReplaceHeadingStyles(g_strStyleBeforeAHISA1, g_strStyleBeforeAppendixHeading1)
    ActiveWindow.View.ShowFieldCodes = False
    If blnUseListnumH1 = False Then
      g_strListNumNameH = ""
      g_strListNumNameAH = ""
    End If
    Call ReplaceParagraphStylesInSelection(g_strStyleHNoNum5, g_strStyleHNoNum1)
    Call ReplaceParagraphStylesInSelection(g_strStyleHNoNum6, g_strStyleHNoNum2)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1AltMain7, g_strStyleL1Main7, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1AltMain8, g_strStyleL1Main8, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1AltMain9, g_strStyleL1Main9, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1AltX7, g_strStyleL1X7, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1AltX8, g_strStyleL1X8, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleL1AltX9, g_strStyleL1X9, True)
    Call ReplaceParagraphStylesInSelection(g_strStyleCaptionF1a, g_strStyleCaptionF1)
    Call ReplaceParagraphStylesInSelection(g_strStyleCaptionT1a, g_strStyleCaptionT1)
    Call DefineListNumNames
    ActiveWindow.View.ShowFieldCodes = True
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameHAlt, g_strListNumNameH)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameAHAlt, g_strListNumNameAH)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameL1AltMain, g_strListNumNameL1Main)
    Call ChangeFieldsBWT("LISTNUM", g_strListNumNamePrefix, g_strListNumNameL1AltX, g_strListNumNameL1X)
  End If
  Call CreateCaptionsAll
  Call ReopenRefDialog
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
  If blnP = True Then
    ActiveWindow.View.ShowFieldCodes = True
  Else
    ActiveWindow.View.ShowFieldCodes = False
  End If
  myRange.Select
  Selection.Fields.Update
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
  Beep
End Sub
Public Sub A_FindAndReplaceCaptionsFTE(strCaptionLabelFigure1 As String, strCaptionLabelFigure2 As String)
    Selection.Find.ClearFormatting
    Selection.Find.Replacement.ClearFormatting
    With Selection.Find
        .Text = "SEQ " & strCaptionLabelFigure1
        .Replacement.Text = "SEQ " & strCaptionLabelFigure2
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
    End With
    Selection.Find.Execute Replace:=wdReplaceAll
End Sub
Public Sub A_FindAndReplaceHeadingStyles(strStyleName1 As String, strStyleName2 As String)
    Selection.Find.ClearFormatting
    Selection.Find.Style = ActiveDocument.Styles(strStyleName1)
    Selection.Find.Replacement.ClearFormatting
    Selection.Find.Replacement.Style = ActiveDocument.Styles(strStyleName2)
    With Selection.Find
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
    Selection.Find.Execute Replace:=wdReplaceAll
End Sub
Public Sub ChangeFieldsBWT(sField As String, sPrefix As String, sListnumName1 As String, sListnumName2 As String)
Dim lngStart As Long
Dim lngEnd As Long
Dim R As Range
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  If lngStart = lngEnd Then
    Exit Sub
  End If
  Set R = ActiveDocument.Range(lngStart, lngEnd)
  ActiveDocument.Range(lngStart, lngStart).Select
  Selection.StartOf Unit:=wdParagraph
  With Selection.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Text = "^d " & sField
    .Forward = True
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  With Selection.Find
    Do
      .Text = "^d " & sField
      If .Execute Then
        If Selection.Range.End <= R.End Then
          .Text = sPrefix & sListnumName1
          If .Execute Then
            Selection.TypeText Text:=sPrefix & sListnumName2
          End If
        Else
          Exit Do
        End If
      Else
        Exit Do
      End If
    Loop
  End With
  R.Select
End Sub
Public Sub ChangeTextInField(sField As String, sText1 As String, sText2 As String)
Dim lngStart As Long
Dim lngEnd As Long
Dim R As Range
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  If lngStart = lngEnd Then
    Exit Sub
  End If
  Set R = ActiveDocument.Range(lngStart, lngEnd)
  ActiveDocument.Range(lngStart, lngStart).Select
  Selection.StartOf Unit:=wdParagraph
  With Selection.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Text = "^d " & sField
    .Forward = True
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = True
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  With Selection.Find
    Do
      .Text = "^d " & sField
      If .Execute Then
        If Selection.Range.End <= R.End Then
          .Text = sText1
          Do
            If .Execute Then
              If Selection.Range.End <= R.End Then
                Selection.TypeText Text:=sText2
              Else
                Exit Do
              End If
            Else
              Exit Do
            End If
          Loop
        Else
          Exit Do
        End If
      Else
        Exit Do
      End If
    Loop
  End With
  R.Select
End Sub
Private Sub SetTextBoxWidth()
  If Selection.StoryType = wdTextFrameStory Then
  Dim shp As Shape
    Set shp = Selection.ShapeRange(1)
    shp.Anchor.Select
    Selection.Collapse
  Dim LM, RM, PW
    LM = Selection.PageSetup.LeftMargin
    RM = Selection.PageSetup.RightMargin
    PW = Selection.PageSetup.PageWidth
  Dim h, W
    h = 0.6
    W = PW - LM - RM
    shp.Select
    Set shp = Nothing
    Selection.ShapeRange.Left = CentimetersToPoints(0)
    Selection.ShapeRange.Width = W
  End If
End Sub
Public Sub A_InsertCaptionTableHotkey()
  Call A_InsertCaptionTable("NoKeyPressed")
End Sub
Public Sub A_InsertCaptionEquationHotkey(strInput As String)
  If strInput = "Left" Then
    Call A_InsertCaptionEquation("Left")
  ElseIf strInput = "Center" Then
    Call A_InsertCaptionEquation("Center")
  Else
    MsgBox "Задайте Left или Center!"
  End If
End Sub
Public Sub PaintDoubleLineInTable_Test1()
  Dim rngR As Range
  Dim iRowEnd As Integer
  Dim iColumnEnd As Integer
  If Selection.Information(wdWithInTable) Then
    If Selection.Cells.Count > 1 Then
      Selection.InsertRowsBelow 1
      With Selection.Borders(wdBorderTop)
        .LineStyle = wdLineStyleDouble
        .LineWidth = wdLineWidth050pt
        .Color = wdColorAutomatic
      End With
      Selection.Rows.Delete
    Else
      Dim iCellsCount As Integer
      iCellsCount = Selection.Tables(1).Range.Cells.Count
      Dim iRowsCount As Integer
      iRowsCount = Selection.Tables(1).Rows.Count
      Dim blnLineStyleNone As Boolean
      If Selection.Tables(1).Borders(wdBorderTop).LineStyle = wdLineStyleNone Then
        blnLineStyleNone = True
      End If
      If (blnLineStyleNone = False And iCellsCount = 2 And iRowsCount = 2) _
      Or (blnLineStyleNone = True And iCellsCount = 3 And iRowsCount = 3) Then
        With Selection.Tables(1).Range.Cells(iRowsCount - 1).Borders(wdBorderBottom)
          .LineStyle = wdLineStyleDouble
          .LineWidth = wdLineWidth050pt
          .Color = wdColorAutomatic
        End With
      End If
    End If
  End If
End Sub
Public Sub PaintDoubleLineInTable_Test2()
  Dim rngR As Range
  Dim iRowEnd As Integer
  Dim iColumnEnd As Integer
  If Selection.Information(wdWithInTable) Then
    If Selection.Cells.Count = 1 Then
      Dim iCellsCount As Integer
      iCellsCount = Selection.Tables(1).Range.Cells.Count
      Dim iRowsCount As Integer
      iRowsCount = Selection.Tables(1).Rows.Count
      Dim blnLineStyleNone As Boolean
      If Selection.Tables(1).Borders(wdBorderTop).LineStyle = wdLineStyleNone Then
        blnLineStyleNone = True
      End If
      If (blnLineStyleNone = False And iCellsCount = 2 And iRowsCount = 2) _
      Or (blnLineStyleNone = True And iCellsCount = 3 And iRowsCount = 3) Then
        With Selection.Tables(1).Range.Cells(1).Borders(wdBorderBottom)
          .LineStyle = wdLineStyleDouble
          .LineWidth = wdLineWidth050pt
          .Color = wdColorAutomatic
        End With
      End If
    End If
  End If
End Sub
Public Sub PaintDoubleLineInTable_Test3()
  Dim rngR As Range
  If Selection.Information(wdWithInTable) Then
    If Selection.Cells.Count > 1 Then
      Dim iCellsCount As Integer
      iCellsCount = Selection.Tables(1).Range.Cells.Count
      Dim iRowsCount As Integer
      iRowsCount = Selection.Tables(1).Rows.Count
      Dim blnLineStyleNone As Boolean
      If Selection.Tables(1).Borders(wdBorderTop).LineStyle = wdLineStyleNone Then
        blnLineStyleNone = True
      End If
      If (blnLineStyleNone = False And iCellsCount = 2 And iRowsCount = 2) _
      Or (blnLineStyleNone = True And iCellsCount = 3 And iRowsCount = 3) Then
        With Selection.Tables(1).Range.Cells(iRowsCount - 1).Borders(wdBorderBottom)
          .LineStyle = wdLineStyleDouble
          .LineWidth = wdLineWidth050pt
          .Color = wdColorAutomatic
        End With
      Else
        Selection.InsertRowsBelow 1
        With Selection.Borders(wdBorderTop)
          .LineStyle = wdLineStyleDouble
          .LineWidth = wdLineWidth050pt
          .Color = wdColorAutomatic
        End With
        Selection.Rows.Delete
      End If
    End If
  End If
End Sub
Public Sub PaintDoubleLineInTable()
  Dim rngR As Range
  If Selection.Information(wdWithInTable) Then
    If Selection.Cells.Count = 1 Then
      Dim iCellsCount As Integer
      iCellsCount = Selection.Tables(1).Range.Cells.Count
      Dim iRowsCount As Integer
      iRowsCount = Selection.Tables(1).Rows.Count
      Dim blnLineStyleNone As Boolean
      If Selection.Tables(1).Borders(wdBorderTop).LineStyle = wdLineStyleNone Then
        blnLineStyleNone = True
      End If
      If (blnLineStyleNone = False And iCellsCount = 2 And iRowsCount = 2) _
      Or (blnLineStyleNone = True And iCellsCount = 3 And iRowsCount = 3) Then
        With Selection.Tables(1).Range.Cells(iRowsCount - 1).Borders(wdBorderBottom)
          .LineStyle = wdLineStyleDouble
          .LineWidth = wdLineWidth050pt
          .Color = wdColorAutomatic
        End With
      Else
        Dim iRowEnd As Integer
        Dim iColumnEnd As Integer
        iRowEnd = Selection.Information(wdEndOfRangeRowNumber)
        iColumnEnd = Selection.Information(wdEndOfRangeColumnNumber)
        Set rngR = ActiveDocument.Range( _
          Start:=Selection.Tables(1).Cell(1, 1).Range.Start, _
          End:=Selection.Tables(1).Cell(iRowEnd, iColumnEnd).Range.End)
        rngR.Select
        Selection.InsertRowsBelow 1
        With Selection.Borders(wdBorderTop)
          .LineStyle = wdLineStyleDouble
          .LineWidth = wdLineWidth050pt
          .Color = wdColorAutomatic
        End With
        Selection.Rows.Delete
        rngR.Select
      End If
    End If
  End If
End Sub
Sub AnalyseFirstCell()
  Call DefineOptionVariables
  Dim rngCell As Range
  Set rngCell = Selection.Tables(1).Cell(1, 1).Range
  Dim F As Field
  For Each F In rngCell.Fields
    If F.Code.Text Like "*" & g_strCaptionLabelTable1 & "*" _
    Or F.Code.Text Like "*" & g_strCaptionLabelTable2 & "*" _
    Or F.Code.Text Like "*" & g_strCaptionLabelTable1A & "*" _
    Or F.Code.Text Like "*" & g_strCaptionLabelTable2A & "*" Then
      Debug.Print "В первой ячейке поле SEQ ГСТ"
    End If
  Next
End Sub
Sub TestShapeRangOperations()
  Dim rngInitial As Range
  Set rngInitial = Selection.Range
  If Selection.StoryType = wdTextFrameStory Then
    Selection.ShapeRange(1).Anchor.Select
    Selection.Collapse
    rngInitial.Select
  End If
End Sub
Sub InsertReqCaption_Test()
  Dim sPrefix As String
  sPrefix = "RQ"
  Dim sCaption As String
  sCaption = "BWT_Req"
  Dim iLevel As Integer
  iLevel = 2
  Call InsertReqCaption(sPrefix, sCaption, iLevel)
End Sub
Sub InsertReqCaption1()
  Call InsertReqCaption("RQ", "BWT_Req", 1)
End Sub
Sub InsertReqCaption2()
  Call InsertReqCaption("RQ", "BWT_Req", 2)
End Sub
Sub InsertReqCaption(sPrefix As String, sCaption As String, iLevel As Integer)
  Selection.TypeText sPrefix
  Dim sFieldCode As String
  sFieldCode = "STYLEREF \s " & iLevel
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:=sFieldCode, PreserveFormatting:=False
  Selection.Fields.Update
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Debug.Print Selection.Fields(1).Code
  Dim sResult As String
  sResult = Selection.Fields(1).result
  Debug.Print sResult
  Dim i As Integer
  If iLevel = 1 Then
    sResult = sResult
  ElseIf iLevel >= 2 Then
    i = InStrRev(sResult, ".")
    sResult = VBA.Right(sResult, Len(sResult) - i)
  End If
  If Len(sResult) = 1 Then
    sResult = "0" & sResult
  End If
  Debug.Print sResult
  Dim sTextToDisplay
  sTextToDisplay = sResult
  Selection.Fields(1).Code.Text = " HYPERLINK \l ""BWT " & iLevel & """ "
  Selection.Range.Hyperlinks(1).TextToDisplay = sTextToDisplay
  Selection.Collapse wdCollapseEnd
  Call CreateCaption(sCaption, 0, False)
  sFieldCode = "SEQ " & sCaption & " \# ""00"" \s " & iLevel
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:=sFieldCode, PreserveFormatting:=False
  Selection.Fields.Update
  Selection.TypeText ":" & VBA.ChrW(160)
End Sub
