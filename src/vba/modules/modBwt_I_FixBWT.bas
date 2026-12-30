Attribute VB_Name = "modBwt_I_FixBWT"
' Назначение — Автоматическая обработка текста и исправление оформления документа средствами ГСТ.
' Вход — Выделение или обрабатываемая область, существующие стили, поля SEQ и LISTNUM, таблицы и
'   формулы.
' Обработка — Команды создания и исправления распознают элементы документа, устраняют лишние
'   символы и абзацы, обрабатывают подписи, нумерацию и оформление.
' Выход — Текст, поля, таблицы и стили в обрабатываемой области изменены в соответствии с выбранной
'   командой.
Option Explicit
Option Private Module
Sub TestLanguage()
  Dim objLangSet As Object
  Set objLangSet = Application.LanguageSettings
  Debug.Print objLangSet.LanguageID(msoLanguageIDInstall)
  Debug.Print Application.LanguageSettings.LanguageID(msoLanguageIDInstall)
End Sub
Sub TestArray()
  Dim arrA()
  arrA = Array("1", "2", "3")
  Dim vElement
  For Each vElement In arrA
    Debug.Print vElement
  Next
End Sub
Sub Test_RemoveTrash()
  Dim rngR As Range
  Set rngR = Selection.Range
  Set rngR = ActiveDocument.Range( _
    Selection.Paragraphs(1).Range.Start, _
    Selection.Paragraphs(rngR.Paragraphs.Count).Range.End)
  Dim k As Integer
  Dim sTmp As String
  sTmp = VBA.ChrW(8284) & VBA.ChrW(9787)
  Dim sX As String
  sX = VBA.ChrW(8729)
  Call DefineStylesP
  With rngR.Find
    .Execute "^w^0013", , , False, , , , 0, , "^0013", 1
    rngR.Find.Execute "^w", , , False, , , , 0, , "", 1
  End With
End Sub
Sub Test_SetRngI()
  Dim rngI As Range
  Call SetRngI(rngI)
  rngI.Select
End Sub
Sub SetRngI(rngI As Range)
  If Selection.Information(wdWithInTable) Then
    Set rngI = Selection.Tables(1).Range
  Else
    If Selection.Range.End - Selection.Range.Start < 2 Then
      Set rngI = ActiveDocument.Range
    Else
      Set rngI = ActiveDocument.Range( _
        Selection.Paragraphs(1).Range.Start, _
        Selection.Paragraphs(Selection.Range.Paragraphs.Count).Range.End)
    End If
  End If
End Sub
Sub I_RemoveTrash1()
  Dim rngI As Range
  Call SetRngI(rngI)
  Dim rngR As Range
  Set rngR = Selection.Range
  Application.ScreenUpdating = False
  Dim k As Integer
  Call DefineStylesP
  With rngI.Find
    .ClearFormatting
    .Execute VBA.ChrW(8210), , , True, , , , 0, , "^=", 2
    Call DeleteSpacesAtParEnd(rngI)
    Call ReplaceOutsideEquation2007(rngI, "^0032{2;}", True, "^0032")
    .Execute "^0032@^s", , , True, , , , 0, , "^s", 2
    .Execute "([A-Za-zА-ЯЁа-яё])^0032@([.,:;\!\?])", , , True, , , , 0, , "\1\2", 2
    Call ReplaceOutsideEquation2007(rngI, "^0032{1;}^t", True, "^t")
    Call ReplaceOutsideEquation2007(rngI, "^t^0032{1;}", True, "^t")
    Call ReplaceOutsideEquation2007(rngI, "^t{2;}", True, "")
    .Execute "^0032@[-^~]^0032{1;}", , , True, , , , 0, , " ^= ", 2
    .Execute "([a-zа-яё])[-^~]^0032([a-zа-яё])", , , True, , , , 0, , "\1-\2", 2
    .Execute "^s{1;}[-^~]^0032{1;}", , , True, , , , 0, , "^s^= ", 2
    Call DeleteSpacesAroundSymbol(rngI, "^=")
  End With
  Set rngI = ActiveDocument.Range(rngI.Start, rngI.End)
  With rngI.Find
    Call ReplaceOutsideEquation2007(rngI, "\(^0032{1;}", True, "(")
    .Execute "(т.)[^0032^s]([едкпч].)", , , True, , , , 0, , "\1\2", 2
    .Execute "(Т.)[^0032^s]([ек].)", , , True, , , , 0, , "\1\2", 2
    .Execute "в.[^0032^s]д.", , , True, , , , 0, , "в.д.", 2
    .Execute "з.[^0032^s]д.", , , True, , , , 0, , "з.д.", 2
    .Execute "с.[^0032^s]ш.", , , True, , , , 0, , "с.ш.", 2
    .Execute "ю.[^0032^s]ш.", , , True, , , , 0, , "ю.ш.", 2
    .Execute "^0176в.д.", , , False, , , , 0, , "^0176^sв.д.", 2
    .Execute "^0176з.д.", , , False, , , , 0, , "^0176^sз.д.", 2
    .Execute "^0176с.ш.", , , False, , , , 0, , "^0176^sс.ш.", 2
    .Execute "^0176ю.ш.", , , False, , , , 0, , "^0176^sю.ш.", 2
    .Execute "^0176 в.д.", , , True, , , , 0, , "^0176^sв.д.", 2
    .Execute "^0176 з.д.", , , True, , , , 0, , "^0176^sз.д.", 2
    .Execute "^0176 с.ш.", , , True, , , , 0, , "^0176^sс.ш.", 2
    .Execute "^0176 ю.ш.", , , True, , , , 0, , "^0176^sю.ш.", 2
    .Execute "([Сс]м.)^0032([а-яё0-9])", , , True, , , , 0, , "\1^s\2", 2
    .Execute " %", , , True, , , , 0, , "^s%", 2
    .Execute "([!^s])%", , , True, , , , 0, , "\1^s%", 2
  End With
  Call DeleteEmptyParagraphs(rngI)
  Call ProcessSymbolsBeforeRef(rngI, "[-^~^=]^s", "^~")
  Call ProcessSymbolsBeforeRef(rngI, "[ ^s]^s", "^s")
  Call ProcessSymbolsBeforeRef(rngI, "[ ^s][-^~^=][ ^s]", "^~")
  Call ProcessSymbolsBeforeRef(rngI, "-", "^~")
  Call DeleteSpacesAfterLISTNUM(rngI)
  Dim sTmp As String
  sTmp = VBA.ChrW(8284) & VBA.ChrW(9787)
  Dim sX As String
  sX = VBA.ChrW(8729)
  With rngI.Find
    .ClearFormatting
    Dim arSign(1 To 3, 1 To 2) As String
    arSign(1, 1) = "=":   arSign(1, 2) = "="
    arSign(2, 1) = "\<":  arSign(2, 2) = "<"
    arSign(3, 1) = "\>":  arSign(3, 2) = ">"
    For k = 1 To UBound(arSign, 1)
      Call ReplaceOutsideEquation2007(rngI, arSign(k, 1) & "[^0032^s]{1;}", True, arSign(k, 2))
      Call ReplaceOutsideEquation2007(rngI, arSign(k, 1), True, sTmp & "^s" & arSign(k, 2) & "^s")
      Call ReplaceOutsideEquation2007(rngI, "^w" & sTmp, False, "")
      Call ReplaceOutsideEquation2007(rngI, sTmp, False, "")
    Next k
  End With
  With rngI.Find
    .Execute "\*([0-9A-Za-zА-ЯЁа-яё])", , , True, , , , 0, , sX & "\1", 2
    .Execute "\*\(([0-9A-Za-zА-ЯЁа-яё])", , , True, , , , 0, , sX & "(\1", 2
    Dim A(1 To 6, 1 To 2) As String
    A(1, 1) = "[ео]го":   A(1, 2) = "го"
    A(2, 1) = "го":       A(2, 2) = "го"
    A(3, 1) = "[еоы]м":    A(3, 2) = "м"
    A(4, 1) = "м":        A(4, 2) = "м"
    A(5, 1) = "[оы]й":    A(5, 2) = "й"
    A(6, 1) = "й":        A(6, 2) = "й"
    .Replacement.Font.Italic = False
    For k = 1 To UBound(A, 1)
      .Execute "[-^~]" & A(k, 1), , , True, , , , 0, , "^~" & A(k, 2), 2
    Next k
    Dim k2 As Integer
    Dim arStyle(1 To 2) As String
    arStyle(1) = g_strStyleExample1
    arStyle(2) = g_strStyleExample2
    .Replacement.Font.Italic = True
    For k2 = 1 To UBound(arStyle)
      .Style = ActiveDocument.Styles(arStyle(k2))
      If ActiveDocument.Styles(arStyle(k2)).Font.Italic Then
        For k = 1 To UBound(A, 1) Step 2
          .Execute "^~" & A(k, 2), , , False, , , , 0, , "^~" & A(k, 2), 2
        Next k
      End If
    Next k2
    .ClearFormatting
    .Replacement.ClearFormatting
    .Execute "([а-яё])^~го", , , True, , , , 0, , "\1-го", 2
    .Execute "([0-1])[-^~]ти^0032{1;}", , , True, , , , 0, , "\1^~", 2
  End With
  rngI.Select
End Sub
Sub I_RemoveTrashExtra1()
  Dim rngI As Range
  Call SetRngI(rngI)
  Dim rngR As Range
  Set rngR = Selection.Range
  Application.ScreenUpdating = False
  Call DefineStylesP
  Dim k As Integer
  Dim sTmp As String
  sTmp = VBA.ChrW(8284) & VBA.ChrW(9787)
  With rngI.Find
    .Execute "^+", , , False, , , , 0, , "^=", 2
    .Execute "^0013[Гг]де^0013", , , True, , , , 0, , "^0013ГДЕ^t^0013", 2
    .Execute "^0013[Гг]де:^0013", , , True, , , , 0, , "^0013ГДЕ^t^0013", 2
    .Execute "^0013[Гг]де:^0032{1;}", , , True, , , , 0, , "^0013ГДЕ^t", 2
    .Execute "^0013[Гг]де:^t", , , True, , , , 0, , "^0013ГДЕ^t", 2
    .Execute "^0013[Гг]де:", , , True, , , , 0, , "^0013ГДЕ^t", 2
    .Execute "^0013[Гг]де^t", , , True, , , , 0, , "^0013ГДЕ^t", 2
    Call FixWhereWordBeforeMathType(rngI)
    .Execute "^0013Здесь^0013", , , True, , , , 0, , "^0013ГДЕ^t^0013", 2
    .Execute "^0013Здесь:^0013", , , True, , , , 0, , "^0013ГДЕ^t^0013", 2
    On Error Resume Next
    .Replacement.Style = g_strStyleBT_NoInd
    If Err.Number > 0 Then
      MsgBox "Отсуствует стиль: " & g_strStyleBT_NoInd _
        & vbCrLf & "Сначала надо вставить стили в документ!"
      On Error GoTo 0
      Exit Sub
    End If
    .Execute "ГДЕ", True, , True, , , , 0, , "где", 2
  End With
  Set rngI = ActiveDocument.Range(rngI.Start, rngI.End)
  Call ApplyStyleBT2(rngI, ":^0013")
  Call FixLeftSpaceForDash(rngI, "^=", sTmp)
  Call FixLeftSpaceForDash(rngI, VBA.ChrW(8594), sTmp)
  Call FixLeftSpaceForDash(rngI, VBA.ChrW(8596), sTmp)
  Call FixLeftSpaceForDash(rngI, "±", sTmp)
  Call ReplaceOutsideEquation2007(rngI, " ± ", False, "^s±^s")
  Call ReplaceOutsideEquation2007(rngI, "±([0-9])", True, "±^s\1")
  Call ReplaceOutsideEquation2007(rngI, "±^0032{1;}([0-9])", True, "±^s\1")
  Call MakeSuperscriptMinusSign(rngI)
  With rngI.Find
    .Execute "по формуле:^0013", , , True, , , , 0, , "по формуле^0013", 2
    .Execute "по следующей формуле:^0013", , , True, , , , 0, , "по формуле^0013", 2
    Dim arrA()
    arrA = Array("м", "с", "Гц", "дБ")
    Dim vElement
    For Each vElement In arrA
      .Execute "^w(" & vElement & ").^p", , , False, , , , 0, , ",^s" & vElement & ".^p", 2
      .Execute "^w(" & vElement & "),^p", , , False, , , , 0, , ",^s" & vElement & ";^p", 2
        .Execute "(" & vElement & "),^p", , , False, , , , 0, , ",^s" & vElement & ";^p", 2
    Next
    .Execute ",,", , , False, , , , 0, , ",", 2
    Call AddSpaceBetweenValueAndUnit(rngI, "с", "[.,;:]")
    Call AddSpaceBetweenValueAndUnit(rngI, "м", "[ .,;:]")
    Call AddSpaceBetweenValueAndUnit(rngI, "т", "[ .,;:]")
    Call AddSpaceBetweenValueAndUnit(rngI, "ч", "[ .,;:]")
    Call AddSpaceBetweenValueAndUnit(rngI, "мс")
    Call AddSpaceBetweenValueAndUnit(rngI, "мк")
    Call AddSpaceBetweenValueAndUnit(rngI, "тыс")
    Call AddSpaceBetweenValueAndUnit(rngI, "дБ")
    Call AddSpaceBetweenValueAndUnit(rngI, "шт")
    Call AddSpaceBetweenValueAndUnit(rngI, "мм")
    Call AddSpaceBetweenValueAndUnit(rngI, "см", "[ .,;:]")
    Call AddSpaceBetweenValueAndUnit(rngI, "дм")
    Call AddSpaceBetweenValueAndUnit(rngI, "км")
    Call AddSpaceBetweenValueAndUnit(rngI, "Гц")
    Call AddSpaceBetweenValueAndUnit(rngI, "кГц")
    Call AddSpaceBetweenValueAndUnit(rngI, "МГц")
    Call AddSpaceBetweenValueAndUnit(rngI, "ГГц")
    Call AddSpaceBetweenValueAndUnit(rngI, "Вт")
  End With
  With rngI.Find
    .Execute "№([0-9])", , , True, , , , 0, , "№^s\1", 2
    .Execute "№ {1;}([0-9])", , , True, , , , 0, , "№^s\1", 2
    .Execute " п.([0-9])", , , True, , , , 0, , " п.^s\1", 2
    .Execute " п. {1;}([0-9])", , , True, , , , 0, , " п.^s\1", 2
    .Execute " пп.([0-9])", , , True, , , , 0, , " пп.^s\1", 2
    .Execute " пп. {1;}([0-9])", , , True, , , , 0, , " пп.^s\1", 2
    .Execute "руб./", , , False, , , , 0, , "руб/", 2
  End With
  Call DeleteDotAtParEnd(rngI)
  Call ApplySpacingToNote(True, rngI)
  rngI.Select
End Sub
Sub Test_DeleteEmptyParagraphs()
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim Par As Paragraph
  For Each Par In rngR.Paragraphs
    If Par.Range.Text = VBA.Chr(13) Then
      If Par.Range.Information(wdWithInTable) = False Then
        Par.Range.Delete
      End If
    End If
  Next Par
End Sub
Sub DeleteEmptyParagraphs(rngI As Range)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  Dim Par As Paragraph
  On Error Resume Next
  For Each Par In rngI.Paragraphs
    If Par.Range.Text = VBA.Chr(13) Then
      If Par.Range.Information(wdWithInTable) = False Then
        Select Case Par.Style
          Case g_strStyleAfterT1, g_strStyleCaptionT8
          Case Else
            rngR.SetRange Par.Range.End, Par.Range.End + 1
            If rngR.Text <> VBA.Chr(12) Then
              Par.Range.Delete
            End If
        End Select
      End If
    End If
  Next Par
  On Error GoTo 0
End Sub
Sub I_BwtDocCreate()
  Dim rngI As Range
  Call SetRngI(rngI)
  Dim rngR As Range
  Set rngR = Selection.Range
  Application.ScreenUpdating = False
  Call DefineStylesP
  On Error Resume Next
  Dim iTmp As Integer
  iTmp = ActiveDocument.Styles(g_strStyleBeforeT1).Font.Size
  If Err.Number > 0 Then
    MsgBox "Отсуствует стиль: " & g_strStyleBeforeT1 _
      & vbCrLf & "Сначала надо вставить стили в документ!"
    On Error GoTo 0
    Exit Sub
  End If
  Call DefineOptionVariables
  Call DeleteSpacesAtParEnd(rngI)
  Call CreateBwtEquations(rngI)
  Call DefineOptionVariables
  Dim strTextLabel As String
  Call DefineWordVariable(True, wv_TextLabelFigure, g_strDefaultTextLabelFigure, strTextLabel)
  Call FixBadFigures(rngI)
  Call CreateBwtFigures(rngI)
  Dim oTable As Table
  For Each oTable In rngI.Tables
    oTable.Rows.WrapAroundText = False
  Next oTable
  Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, strTextLabel)
  With rngI.Find
    .ClearFormatting
    .Execute "^0013^w" & VBA.Left(strTextLabel, 4), , , False, , , , 0, , "^0013" & VBA.Left(strTextLabel, 4), 2
  End With
  Call CreateBwtTables(rngI)
  Dim blnOldTables As Variant
  Call DefineWordVariable(True, wv_OldTables, g_blnDefaultOldTables, blnOldTables)
  If blnOldTables = "-1" Then blnOldTables = True
  If blnOldTables Then
    Call MakeOldTables
  Else
    Call MakeNewTables
  End If
End Sub
Sub I_BwtDocFix()
  Dim rngI As Range
  Call SetRngI(rngI)
  Dim rngR As Range
  Set rngR = Selection.Range
  Application.ScreenUpdating = False
  Call DeleteSpacesAtParEnd(rngI)
  Call FixBadFigures(rngI)
  Call DefineStylesP
  Call DefineOptionVariables
  Dim blnInsertParEq As Variant
  Call DefineWordVariable(True, wv_InsertParEq, g_blnDefaultInsertParEq, blnInsertParEq)
  If blnInsertParEq = "-1" Then blnInsertParEq = True
  Dim F As Field
  Dim lngParNum As Long
  Dim lngParCount As Long
  Dim k As Integer
  Dim k_len As Integer
  Dim rngE As Range
  For Each F In rngI.Fields
    If F.Type = wdFieldSequence Then
      If F.Code.Text Like "*" & g_strCaptionLabelTable1 & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelTable2 & "*" Then
        F.Select: Selection.Collapse
        If Selection.Information(wdWithInTable) Then
          Call ApplyBwtStyle(g_strStyleCaptionT1)
          Call ProcessTableWithSeqField
        Else
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleCaptionT0
              Call ApplyBwtStyle(g_strStyleCaptionT0)
            Case g_strStyleCaptionT5
              Call ApplyBwtStyle(g_strStyleCaptionT5)
            Case Else
              Call ApplyBwtStyle(g_strStyleCaptionT1)
          End Select
          Call ProcessTableAfterSeqField
        End If
        GoTo Line1
      End If
      If F.Code.Text Like "*" & g_strCaptionLabelTable1A & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelTable2A & "*" Then
        F.Select: Selection.Collapse
        If Selection.Information(wdWithInTable) Then
          Call ApplyBwtStyle(g_strStyleCaptionT1a)
          Call ProcessTableWithSeqField
        Else
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleCaptionT0a
              Call ApplyBwtStyle(g_strStyleCaptionT0a)
            Case g_strStyleCaptionT5a
              Call ApplyBwtStyle(g_strStyleCaptionT5a)
            Case Else
              Call ApplyBwtStyle(g_strStyleCaptionT1a)
          End Select
          Call ProcessTableAfterSeqField
        End If
        GoTo Line1
      End If
      If F.Code.Text Like "*" & g_strCaptionLabelFigure1 & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelFigure2 & "*" Then
        F.Select: Selection.Collapse
        Call ApplyBwtStyle(g_strStyleCaptionF1)
        Call ApplyStyleBeforeCaptionF1
        GoTo Line1
      End If
      If F.Code.Text Like "*" & g_strCaptionLabelFigure1A & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelFigure2A & "*" Then
        F.Select: Selection.Collapse
        Call ApplyBwtStyle(g_strStyleCaptionF1a)
        Call ApplyStyleBeforeCaptionF1
        GoTo Line1
      End If
      If F.Code.Text Like "*" & g_strCaptionLabelEquation1 & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelEquation2 & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelEquation1A & "*" _
      Or F.Code.Text Like "*" & g_strCaptionLabelEquation2A & "*" Then
        F.Select: Selection.Collapse
        If Selection.Information(wdWithInTable) Then
          If blnInsertParEq Then
            Call InsertParagraphsTableEquation
            Selection.MoveLeft Unit:=wdCharacter, Count:=2
          End If
          Call FixEquationGrid
        Else
          Selection.Paragraphs(1).Range.Select
          If fncEquation2007 Then
            Call A_InsertCaptionEquation("Center")
            GoTo Line1
          End If
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleEq1L
              Call ApplyBwtStyle(g_strStyleEq1C)
            Case g_strStyleEq2L
              Call ApplyBwtStyle(g_strStyleEq2C)
            Case g_strStyleEq2C
              Call ApplyBwtStyle(g_strStyleEq2C)
            Case Else
              Call ApplyBwtStyle(g_strStyleEq1C)
          End Select
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleEq1C, g_strStyleEq2C
              Set rngE = Selection.Paragraphs(1).Range
              If rngE.Text Like "где" & vbTab & "*" Then
                With rngE.Find
                  .Execute "где^t", , , True, , , , 0, , "где^t^0013^t", 1
                  rngE.Paragraphs(1).Range.Select
                  Call ApplyBwtStyle(g_strStyleBT_NoInd)
                  Set rngE = rngE.Paragraphs(2).Range
                End With
              ElseIf rngE.Text Like "где*" Then
                With rngE.Find
                  .Execute "где", , , True, , , , 0, , "где^t^0013^t", 1
                  rngE.Paragraphs(1).Range.Select
                  Call ApplyBwtStyle(g_strStyleBT_NoInd)
                  Set rngE = rngE.Paragraphs(2).Range
                End With
              Else
                Selection.StartOf Unit:=wdParagraph
                If fncEquation2007 Then
                  Selection.MoveLeft
                End If
                If Selection.Characters(1) <> vbTab Then
                  Selection.TypeText Text:=vbTab
                End If
              End If
          End Select
          Select Case Selection.Paragraphs(1).Style
            Case g_strStyleEq1C, g_strStyleEq2C
              Call InsertEquationRightTabulation
          End Select
          If blnInsertParEq Then
            Call InsertParagraphsTabulationEquation
          End If
        End If
        GoTo Line1
      End If
    End If
Line1:
  Next F
  Call DeleteParagraphsBeforeT1(rngI)
  Dim blnOldTables As Variant
  Call DefineWordVariable(True, wv_OldTables, g_blnDefaultOldTables, blnOldTables)
  If blnOldTables = "-1" Then blnOldTables = True
  If blnOldTables Then
    Call MakeOldTables
  Else
    Call MakeNewTables
  End If
  Selection.Collapse
  Call AddMergeformatToRef(False)
  Call AddMergeformatToRef(True)
  rngI.Select
End Sub
Sub ApplyStyleBeforeCaptionF1()
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  If rngR.Start = 0 Then
    Exit Sub
  End If
  rngR.SetRange rngR.Start - 1, rngR.Start - 1
  If rngR.Information(wdWithInTable) Then
    Exit Sub
  End If
  Select Case rngR.Paragraphs(1).Style
    Case g_strStyleF1, g_strStyleF2
    Case Else
      Set rngR = rngR.Paragraphs(1).Range
      rngR.Find.Text = "^g"
      If rngR.Find.Execute Then
        rngR.Select
        Call ApplyBwtStyle(g_strStyleF1)
      End If
  End Select
End Sub
Sub InsertEquationRightTabulation()
  Dim rngE As Range
  Set rngE = Selection.Paragraphs(1).Range
  rngE.Start = rngE.Start + 1
  If InStr(rngE.Text, vbTab) = 0 Then
    rngE.Find.Execute "(", , , False, , , False, 0, , "^t(", 1
  End If
  Set rngE = Selection.Paragraphs(1).Range
  rngE.Find.Execute "^t^0032{1;}", , , True, , , False, 0, , "^t", 1
  Set rngE = Selection.Paragraphs(1).Range
  rngE.Find.Execute "^0032{1;}^t", , , True, , , False, 0, , "^t", 1
End Sub
Sub ProcessTableWithSeqField(Optional sMode As String = "Fix")
  With Selection.Tables(1)
    .Rows.WrapAroundText = False
    .AutoFitBehavior (wdAutoFitWindow)
    If fncTextOrientationHorizontal(Selection.Tables(1)) Then
      .Rows.HeightRule = wdRowHeightAuto
      .Rows.Height = CentimetersToPoints(0)
    End If
  End With
  Dim P As Paragraph
  Select Case sMode
    Case "Fix"
      For Each P In Selection.Tables(1).Range.Paragraphs
        Select Case P.Style
          Case g_strStyleT1L, g_strStyleT1C, g_strStyleT1R, g_strStyleT1I, g_strStyleT1W, _
               g_strStyleT2L, g_strStyleT2C, g_strStyleT2R, g_strStyleT2I, g_strStyleT2W, _
               g_strStyleCaptionT1, g_strStyleCaptionT1a
          Case Else
            P.Style = g_strStyleT2L
        End Select
      Next P
    Case "Create"
      For Each P In Selection.Tables(1).Range.Paragraphs
        Select Case P.Style
          Case g_strStyleT2I, g_strStyleCaptionT1, g_strStyleCaptionT1a
          Case Else
            P.Style = g_strStyleT2L
        End Select
      Next P
  End Select
End Sub
Sub ProcessTableAfterSeqField(Optional sMode As String = "Fix")
  Dim lngParNum As Long
  Dim lngParCount As Long
  Dim k As Integer
  Dim k_len As Integer
  Dim rngR As Range
  Dim blnTableExists As Boolean
  lngParNum = ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count
  lngParCount = ActiveDocument.Range(0, ActiveDocument.Range.End).Paragraphs.Count
  k_len = lngParCount - lngParNum
  If k_len > 3 Then
    k_len = 3
  End If
  For k = 1 To k_len
    With ActiveDocument.Paragraphs(lngParNum + k).Range
      If .Information(wdWithInTable) Then
        .Tables(1).Rows.WrapAroundText = False
        .Tables(1).AutoFitBehavior (wdAutoFitWindow)
        If fncTextOrientationHorizontal(.Tables(1)) Then
          .Tables(1).Rows.HeightRule = wdRowHeightAuto
          .Tables(1).Rows.Height = CentimetersToPoints(0)
        End If
        Dim P As Paragraph
        Select Case sMode
          Case "Fix"
            For Each P In .Tables(1).Range.Paragraphs
              Select Case P.Style
                Case g_strStyleT1L, g_strStyleT1C, g_strStyleT1R, g_strStyleT1I, g_strStyleT1W, _
                     g_strStyleT2L, g_strStyleT2C, g_strStyleT2R, g_strStyleT2I, g_strStyleT2W
                Case Else
                  P.Style = g_strStyleT2L
              End Select
            Next P
          Case "Create"
            For Each P In .Tables(1).Range.Paragraphs
              Select Case P.Style
                Case g_strStyleT2I
                Case Else
                  If P.Range.Information(wdEndOfRangeRowNumber) = 1 Then
                    P.Style = g_strStyleT2C
                  Else
                    P.Style = g_strStyleT2L
                  End If
              End Select
            Next P
            .Tables(1).Cell(1, 1).Select
            Call A_InsertCaptionTable("NoKeyPressed")
        End Select
        blnTableExists = True
        Exit For
      End If
    End With
  Next k
  If blnTableExists = False Then
    Exit Sub
  End If
  ActiveDocument.Paragraphs(lngParNum + k).Range.Tables(1).Range.Select
  Selection.Collapse wdCollapseEnd
  If Selection.Paragraphs(1).Range.Text = VBA.Chr(13) Then
  Else
    Selection.TypeParagraph
    Selection.MoveLeft
    If Selection.Bookmarks.Count > 0 Then
      Dim Bkm As Bookmark
      Dim sBookmark As String
      For Each Bkm In Selection.Bookmarks
        sBookmark = Bkm.Name
        Set rngR = ActiveDocument.Bookmarks(sBookmark).Range
        Set rngR = ActiveDocument.Range(rngR.Start + 1, rngR.End)
        If ActiveDocument.Bookmarks.Exists(sBookmark) Then
          ActiveDocument.Bookmarks(sBookmark).Delete
        End If
        ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
      Next Bkm
    End If
  End If
  Selection.Style = ActiveDocument.Styles(g_strStyleAfterT1)
End Sub
Sub InsertParagraphsTableEquation()
  Dim rngR As Range
  Dim lngParNum As Long
  Call DefineStylesP
  Selection.SplitTable
  Selection.Style = ActiveDocument.Styles(g_strStyleBeforeT1)
  lngParNum = ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count
  If lngParNum > 1 Then
    Selection.MoveLeft
    If Selection.Information(wdWithInTable) Then
      Selection.MoveRight
    Else
      If Selection.Paragraphs(1).Range.Text = VBA.Chr(13) Then
        Selection.Delete
        If lngParNum > 2 Then
          Selection.MoveLeft
          If fncShortPar Then
            If Selection.Paragraphs(1).Style = g_strStyleBT Then
              Selection.Style = ActiveDocument.Styles(g_strStyleBT2)
            ElseIf Selection.Paragraphs(1).Style = g_strStyleBT_NoInd Then
              Selection.Style = ActiveDocument.Styles(g_strStyleBT_NoInd2)
            End If
          End If
          Selection.MoveRight
        End If
      Else
        If fncShortPar Then
          If Selection.Paragraphs(1).Style = g_strStyleBT Then
            Selection.Style = ActiveDocument.Styles(g_strStyleBT2)
          ElseIf Selection.Paragraphs(1).Style = g_strStyleBT_NoInd Then
            Selection.Style = ActiveDocument.Styles(g_strStyleBT_NoInd2)
          End If
        End If
        Selection.MoveRight
      End If
    End If
  End If
  Selection.MoveRight
  If Selection.Tables(1).Rows.Count = 1 Then
    Selection.Tables(1).Range.Select
    Selection.MoveRight
    If Selection.Paragraphs(1).Range.Text = VBA.Chr(13) Then
      Selection.Style = ActiveDocument.Styles(g_strStyleBeforeT1)
    Else
      Selection.TypeParagraph
      If fncEquation2007 Then
        Selection.MoveLeft
      End If
      Selection.MoveLeft
      If Selection.Bookmarks.Count > 0 Then
        Dim Bkm As Bookmark
        Dim sBookmark As String
        For Each Bkm In Selection.Bookmarks
          sBookmark = Bkm.Name
          Set rngR = ActiveDocument.Bookmarks(sBookmark).Range
          Set rngR = ActiveDocument.Range(rngR.Start + 1, rngR.End)
          If ActiveDocument.Bookmarks.Exists(sBookmark) Then
            ActiveDocument.Bookmarks(sBookmark).Delete
          End If
          ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
        Next Bkm
      End If
      Selection.Style = ActiveDocument.Styles(g_strStyleBeforeT1)
    End If
  Else
    Selection.Tables(1).Rows(2).Range.Select
    Selection.SplitTable
    Selection.Style = ActiveDocument.Styles(g_strStyleBeforeT1)
  End If
End Sub
Function fncShortPar()
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  Dim lngStart As Long
  Dim lngEnd As Long
  lngStart = rngR.Start
  lngEnd = rngR.End - 1
  Dim lngLineNumberStart As Long
  Dim lngLineNumberEnd As Long
  rngR.SetRange lngStart, lngStart
  lngLineNumberStart = rngR.Information(wdFirstCharacterLineNumber)
  rngR.SetRange lngEnd, lngEnd
  lngLineNumberEnd = rngR.Information(wdFirstCharacterLineNumber)
  If lngLineNumberStart = lngLineNumberEnd Then
    fncShortPar = True
  Else
    fncShortPar = False
  End If
End Function
Sub TestInsertAfterTable()
  Selection.Tables(1).Range.Select
  Selection.MoveRight
  If Selection.Paragraphs(1).Range.Text = VBA.Chr(13) Then
    Selection.Style = ActiveDocument.Styles(g_strStyleBeforeT1)
  Else
    Selection.TypeParagraph
  End If
End Sub
Sub RepairBookmarkAfterTable()
  Dim rngR As Range
  If Selection.Bookmarks.Count > 0 Then
    Dim Bkm As Bookmark
    Dim sBookmark As String
    For Each Bkm In Selection.Bookmarks
      sBookmark = Bkm.Name
      Set rngR = ActiveDocument.Bookmarks(sBookmark).Range
      Set rngR = ActiveDocument.Range(rngR.Start + 1, rngR.End)
      If ActiveDocument.Bookmarks.Exists(sBookmark) Then
        ActiveDocument.Bookmarks(sBookmark).Delete
      End If
      ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
    Next Bkm
  End If
End Sub
Sub InsertParagraphsTabulationEquation()
  Call DefineStylesP
  Selection.StartOf Unit:=wdParagraph
  Selection.TypeParagraph
  Selection.MoveLeft
  Selection.Style = ActiveDocument.Styles(g_strStyleBeforeT1)
  Dim lngParNum As Long
  lngParNum = ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count
  If lngParNum > 1 Then
    Selection.MoveLeft
    If Selection.Information(wdWithInTable) Then
      Selection.MoveRight
    Else
      If Selection.Paragraphs(1).Range.Text = VBA.Chr(13) Then
        If Selection.Paragraphs(1).Style <> ActiveDocument.Styles(g_strStyleAfterT1) Then
          Selection.Delete
        End If
        If lngParNum > 2 Then
          Selection.MoveLeft
          If fncShortPar Then
            If Selection.Paragraphs(1).Style = g_strStyleBT Then
              Selection.Style = ActiveDocument.Styles(g_strStyleBT2)
            ElseIf Selection.Paragraphs(1).Style = g_strStyleBT_NoInd Then
              Selection.Style = ActiveDocument.Styles(g_strStyleBT_NoInd2)
            End If
          End If
          Selection.MoveRight
        End If
      Else
        If fncShortPar Then
          If Selection.Paragraphs(1).Style = g_strStyleBT Then
            Selection.Style = ActiveDocument.Styles(g_strStyleBT2)
          ElseIf Selection.Paragraphs(1).Style = g_strStyleBT_NoInd Then
            Selection.Style = ActiveDocument.Styles(g_strStyleBT_NoInd2)
          End If
        End If
        Selection.MoveRight
      End If
    End If
  End If
  Selection.MoveRight
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  rngR.End = rngR.End - 1
  rngR.Start = rngR.End
  rngR.Select
  Selection.TypeParagraph
  Selection.Style = ActiveDocument.Styles(g_strStyleBeforeT1)
  lngParNum = ActiveDocument.Range(0, Selection.Paragraphs(1).Range.End).Paragraphs.Count
  If lngParNum < ActiveDocument.Paragraphs.Count Then
    With ActiveDocument.Paragraphs(lngParNum + 1).Range
      If .Information(wdWithInTable) = False Then
        If .Text = VBA.Chr(13) Then
          .Delete
        End If
      End If
    End With
  End If
End Sub
Sub Test_FindPar()
  Call DefineStylesP
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.Paragraphs.Count > 1 Then
    With rngR.Find
      .Text = "^w^p"
      .Replacement.Text = "^p"
      .Execute Replace:=wdReplaceAll
    End With
    Dim Par As Paragraph
    For Each Par In rngR.Paragraphs
      If Par.Range.End - Par.Range.Start = 1 Then
        Par.Range.Select
        Selection.ClearFormatting
        Call ApplyBwtStyle(g_strStyleBeforeT1)
      End If
    Next Par
  End If
End Sub
Sub Test_GetParText()
  Debug.Print Selection.Paragraphs(1).Range.Text
  Debug.Print Selection.ParagraphFormat.OutlineLevel
End Sub
Sub DeleteSpacesAfterLISTNUM(rngR As Range)
  Dim rngF As Range
  Dim F As Field
  For Each F In rngR.Fields
    If F.Type = wdFieldListNum Then
      Set rngF = ActiveDocument.Range(F.result.End, F.result.End + 1)
      If rngF.Text = " " Then
        rngF.Collapse wdCollapseStart
        rngF.Find.Execute "^0032{1;}", , , True, , , , 0, , "", 1
      End If
    End If
  Next F
End Sub
Sub ProcessSymbolsBeforeRef(rngI As Range, sFindText As String, sReplaceWith As String)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  Dim rngF As Range
  rngR.Find.Text = sFindText
  rngR.Find.MatchWildcards = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      Set rngF = ActiveDocument.Range(rngR.End, rngR.End)
      rngF.Expand wdWord
      If rngF.Fields.Count > 0 Then
        Select Case rngF.Fields(1).Type
          Case wdFieldRef, wdFieldPageRef
            rngR.Find.Execute sFindText, , , True, , , , 0, , sReplaceWith, 1
            rngR.Collapse wdCollapseEnd
        End Select
      End If
    Else
      Exit Do
    End If
  Loop
End Sub
Sub ReplaceOutsideEquation2007(rngI As Range, sFindText As String, blnMatchWildcards As Boolean, sReplaceWith As String)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = sFindText
  rngR.Find.MatchWildcards = blnMatchWildcards
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If Not fncEquation2007(rngR) Then
        rngR.Collapse
        rngR.Find.Execute sFindText, , , blnMatchWildcards, , , , 0, , sReplaceWith, 1
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub AddSpaceBetweenValueAndUnit(rngI As Range, sText As String, Optional sAfterText As String)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.MatchWildcards = True
  Do
    rngR.Find.Text = "[0-9]" & sText & sAfterText
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      rngR.Find.Execute sText, , , True, , , , 0, , "^s" & sText, 1
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.MatchWildcards = True
  Do
    rngR.Find.Text = "[0-9]" & "[ ^s]" & sText & sAfterText
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      rngR.Find.Execute sText, , , True, , , , 0, , "^s" & sText, 1
      ActiveDocument.Range(rngR.Start - 1, rngR.Start).Delete
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub CreateBwtEquationsOld(rngI As Range)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = "[0-9]\)^0013"
  rngR.Find.MatchWildcards = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      rngR.Paragraphs(1).Range.Select
      If fncIsEquation(Selection.Range) Then
        Call A_InsertCaptionEquation("Center")
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub CreateBwtEquations(rngI As Range)
  Dim sText As String
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = "[0-9]\)"
  rngR.Find.MatchWildcards = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If rngR.Information(wdWithInTable) Then
        sText = rngR.Cells(1).Range.Text
        sText = Replace(sText, VBA.Chr(13) & VBA.Chr(7), "")
        sText = VBA.Trim(sText)
        If sText Like "(*)" Then
          rngR.Cells(1).Range.Select
          Call CopyPasteNumberingEquation
        End If
      Else
        If fncEquation2007(rngR) = False Then
          If ActiveDocument.Range(rngR.End, rngR.End + 1).Text = VBA.Chr(13) Then
            rngR.Paragraphs(1).Range.Select
            If fncIsEquation(Selection.Range) Then
              Call A_InsertCaptionEquation("Center")
            End If
          End If
        End If
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub CopyPasteNumberingEquation()
  Dim intColumnsCount As Integer
  intColumnsCount = Selection.Tables(1).Columns.Count
  If intColumnsCount < 4 _
  And intColumnsCount > 1 Then
    If Selection.Information(wdEndOfRangeColumnNumber) = intColumnsCount Then
      Selection.Cells(1).Range.Select
      Selection.MoveLeft Unit:=wdCharacter, Count:=2
      Selection.Cells(1).Range.Select
      Call A_InsertCaptionEquation("Center", "NoKeyPressed", True)
    End If
  End If
End Sub
Sub Test_fncNotAFormula()
  Debug.Print fncIsEquation(Selection.Range)
End Sub
Function fncIsEquation(rngI As Range)
  Dim rngR As Range
  Set rngR = Selection.Range
  If rngR.Start > 0 Then
    rngR.Start = rngR.Start - 1
  End If
  Dim arrWord() As Variant
  Dim vElement As Variant
  arrWord = Array("[Фф]ормул", "[Вв]ыражени", "[Сс]оотношени", "[Рр]авенств", "[Нн]еравенств", _
    "[Сс]огласно", "[Вв] соответствии", "[Ии]спользуя", _
    "[Оо]тсюда", "[Оо]ткуда", "[Пп]олучае", "вытекает", "[Сс]ледующ")
  With rngR.Find
    .MatchWildcards = True
    For Each vElement In arrWord
      .Text = vElement
      If .Execute Then
        fncIsEquation = False
        Exit Function
      End If
    Next
  End With
  fncIsEquation = True
End Function
Sub CreateBwtFigures(rngI As Range)
  Call DefineOptionVariables
  Dim strTextLabel As String
  Call DefineWordVariable(True, wv_TextLabelFigure, g_strDefaultTextLabelFigure, strTextLabel)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = "^0013" & VBA.Left(strTextLabel, 3)
  rngR.Find.MatchWildcards = True
  Dim F As Field
  Dim blnNoSEQ As Boolean
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      blnNoSEQ = True
      rngR.SetRange rngR.Start, rngR.Paragraphs(rngR.Paragraphs.Count).Range.End - 1
      If rngR.Fields.Count > 0 Then
        If rngR.Fields(1).Type = wdFieldSequence Then
          rngR.Collapse wdCollapseEnd
          blnNoSEQ = False
        End If
      End If
      If blnNoSEQ = True Then
        rngR.Paragraphs(1).Range.Select
        Call A_InsertCaptionFigure
        Selection.MoveRight
        rngR.SetRange Selection.Paragraphs(1).Range.Start, Selection.Paragraphs(1).Range.End - 1
        rngR.Select
        Call ApplyBwtStyle(g_strStyleCaptionF1)
        Selection.Cut
        Selection.Delete
        Selection.MoveLeft
        Selection.Paste
      End If
    Else
      Exit Do
    End If
  Loop
End Sub
Sub DeleteParagraphsBeforeT1(rngI As Range)
  Dim Par As Paragraph
  Dim rngP As Range
  Dim blnPrevStyleBeforeT1 As Boolean
  Dim nSpaceBefore As Single
  nSpaceBefore = ActiveDocument.Styles(g_strStyleBeforeT1).ParagraphFormat.SpaceBefore
  For Each Par In rngI.Paragraphs
    If blnPrevStyleBeforeT1 Then
      If Par.Format.SpaceBefore > nSpaceBefore Then
        rngP.Delete
      End If
    End If
    If Par.Style = g_strStyleBeforeT1 Then
      blnPrevStyleBeforeT1 = True
      Set rngP = Par.Range
    Else
      blnPrevStyleBeforeT1 = False
    End If
  Next Par
End Sub
Sub OldCreateBwtTables(rngI As Range)
  Call DefineOptionVariables
  Dim strTextLabel As String
  Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, strTextLabel)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = "^0013" & VBA.Left(strTextLabel, 4)
  rngR.Find.MatchWildcards = True
  Dim F As Field
  Dim blnNoSEQ As Boolean
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      blnNoSEQ = True
      rngR.SetRange rngR.Start + 1, rngR.Paragraphs(rngR.Paragraphs.Count).Range.End - 1
      If rngR.Fields.Count > 0 Then
        If rngR.Fields(1).Type = wdFieldSequence Then
          rngR.Collapse wdCollapseEnd
          blnNoSEQ = False
        End If
      End If
      If blnNoSEQ = True Then
        rngR.Select
        Call ApplyBwtStyle(g_strStyleCaptionT1)
        Selection.Cut
        Selection.Paragraphs(1).Range.Select
        Selection.ClearFormatting
        Selection.Collapse
        Call A_InsertCaptionTable("NoKeyPressed")
        Selection.Paste
      End If
    Else
      Exit Do
    End If
  Loop
End Sub
Sub CreateBwtTables(rngI As Range)
  Call DefineOptionVariables
  Dim strTextLabel As String
  Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, strTextLabel)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  Dim iLen As Integer
  iLen = 4
  Dim sFindText As String
  sFindText = VBA.Left(strTextLabel, iLen)
  rngR.Find.Text = sFindText
  rngR.Find.MatchWildcards = False
  Dim F As Field
  Dim blnNoSEQ As Boolean
  Dim s As String
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      blnNoSEQ = True
      rngR.SetRange rngR.Paragraphs(1).Range.Start, rngR.Paragraphs(1).Range.End - 1
      s = rngR.Text
      If VBA.Left(s, iLen) = sFindText Then
        If rngR.Fields.Count > 0 Then
          If rngR.Fields(1).Type = wdFieldSequence Then
            rngR.Collapse wdCollapseEnd
            blnNoSEQ = False
          End If
        End If
        If VBA.Left(s, Len("Таблица р")) Like "Таблица [а-яё]" _
        Or VBA.Left(s, Len("Таблица 1 п")) Like "Таблица # [а-яё]" _
        Or VBA.Left(s, Len("Таблица 11 п")) Like "Таблица ## [а-яё]" Then
          rngR.Collapse wdCollapseEnd
          blnNoSEQ = False
        End If
      Else
        rngR.Collapse wdCollapseEnd
        blnNoSEQ = False
      End If
      If blnNoSEQ = True Then
        rngR.Select
        Call ApplyBwtStyle(g_strStyleCaptionT1)
        If Selection.Information(wdWithInTable) Then
          Call MakeNewTables(True)
          rngR.SetRange rngR.Start, rngR.Paragraphs(rngR.Paragraphs.Count).Range.End - 1
          rngR.Select
        End If
        Selection.Cut
        Selection.Paragraphs(1).Range.Select
        Selection.ClearFormatting
        Selection.Collapse
        Call A_InsertCaptionTable("NoKeyPressed")
        Selection.Paste
        rngR.SetRange Selection.Range.End, Selection.Range.End
        Call ProcessTableAfterSeqField("Create")
      End If
    Else
      Exit Do
    End If
  Loop
End Sub
Sub FixLeftSpaceForDash(rngI As Range, sIn As String, sTmp As String)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  Dim rngDash As Range
  rngR.Find.MatchWildcards = True
  Do
    rngR.Find.Text = "^0032{1;}" & sIn & "^0032{1;}"
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If Not fncEquation2007(rngR) Then
        Set rngDash = ActiveDocument.Range(rngR.Start, rngR.End)
        With rngR.Find
          rngR.Collapse
          .Execute sIn & "^0032{1;}", , , True, , , , 0, , sIn, 1
          rngR.SetRange rngDash.Start, rngDash.Start
          .Execute sIn & "([!^s])", , , True, , , , 0, , sTmp & " " & sIn & " \1", 1
          rngR.SetRange rngDash.Start, rngDash.Start
          .Execute "^0032{1;}" & sTmp, , , True, , , , 0, , "", 1
        End With
      End If
      rngR.SetRange rngR.End + 3, rngR.End + 3
    Else
      Exit Do
    End If
  Loop
End Sub
Sub FixWhereWordBeforeMathType(rngI As Range)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  Dim rngWhere As Range
  Dim lngParNumber As Long
  rngR.Find.Text = "^0013[Гг]де"
  rngR.Find.MatchWildcards = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If Not fncEquation2007(rngR) Then
        Set rngWhere = ActiveDocument.Range(rngR.Start, rngR.End)
        With rngR.Find
          rngR.Collapse wdCollapseEnd
          rngR.Select
          Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
          If Selection.Fields.Count > 0 Then
            rngR.SetRange rngWhere.Start, rngWhere.Start
            .Execute "^0013[Гг]де", , , True, , , , 0, , "^0013ГДЕ^t", 1
          ElseIf Selection.Text = " " Then
            lngParNumber = ActiveDocument.Range(0, rngR.Paragraphs(1).Range.End).Paragraphs.Count
            Select Case ActiveDocument.Paragraphs(lngParNumber - 1).Style
              Case g_strStyleBeforeT1, g_strStyleBeforeT2
                rngR.SetRange rngWhere.Start, rngWhere.Start
                .Execute "^0013[Гг]де^0032{1;}", , , True, , , , 0, , "^0013ГДЕ^t", 1
            End Select
          End If
        End With
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub ApplyStyleBT2(rngI As Range, sFindText As Variant)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = sFindText
  rngR.Find.MatchWildcards = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If Not fncEquation2007(rngR) Then
        With rngR.Find
          rngR.Select
          If fncShortPar Then
            If rngR.Paragraphs(1).Style = ActiveDocument.Styles(g_strStyleBT) Then
              rngR.Paragraphs(1).Style = ActiveDocument.Styles(g_strStyleBT2)
            End If
          End If
        End With
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub MakeSuperscriptMinusSign(rngI As Range)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = "[-^~^=]"
  rngR.Find.MatchWildcards = True
  rngR.Find.Font.Superscript = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If Not fncEquation2007(rngR) Then
        With rngR.Find
          rngR.SetRange rngR.Start - 1, rngR.Start
          If rngR.Font.Superscript = False Then
            rngR.Collapse
            .Execute "[-^~^=]", , , True, , , , 0, , VBA.ChrW(8722), 1
          Else
            rngR.SetRange rngR.End + 1, rngR.End + 1
          End If
        End With
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub DeleteSpacesAroundSymbol(rngI As Range, sFindText As String)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = "([0-9]) " & sFindText & " ([0-9])"
  rngR.Find.MatchWildcards = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If Not fncEquation2007(rngR) Then
        rngR.Collapse
        rngR.Find.Execute , , , True, , , , 0, , "\1" & sFindText & "\2", 1
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub AddSpaceAfterPlusMinus()
  Dim rngI As Range
  Set rngI = Selection.Range
  Set rngI = ActiveDocument.Range( _
    Selection.Paragraphs(1).Range.Start, _
    Selection.Paragraphs(rngI.Paragraphs.Count).Range.End)
  Dim sFindText As String
  sFindText = "±"
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = "±([0-9])"
  rngR.Find.Text = "([0-9]) " & sFindText & " ([0-9])"
  rngR.Find.MatchWildcards = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      If Not fncEquation2007(rngR) Then
        rngR.Collapse
        rngR.Find.Execute , , , True, , , , 0, , "\1" & sFindText & "\2", 1
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Public Sub CreateAndApplyBody1Old()
  Dim rngI As Range
  Set rngI = ActiveDocument.Range
  Dim sFontName As String:   sFontName = "Times New Roman"
  Dim nFontSize As Integer:  nFontSize = 14
  Dim nFLI As Single:        nFLI = 1.25
  Dim nSpace As Single:      nSpace = 1.5
  Dim nFli075 As Single:     nFli075 = 0.75
  Dim nFontSizeFootnote As Single:  nFontSizeFootnote = 12
  Call DefineStylesP
  Selection.StartOf Unit:=wdParagraph
  Selection.TypeParagraph
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Call CreateStyle(g_strStyleBT, g_strStyleBase, g_strStyleBT, 0, nFLI, 0, wdAlignParagraphLeft, 0, nSpace, _
    wdAlignParagraphJustify, False, 0, 0, False, False, False, True, sFontName, nFontSize, False, False, False)
  Call CreateStyle(g_strStyleT2I, g_strStyleBase, g_strStyleT2I, 0, nFli075, 0, wdAlignParagraphLeft, 0, 1, _
    wdAlignParagraphJustify, False, 0, 0, False, False, False, True, sFontName, nFontSizeFootnote, False, False, False)
  Selection.Delete Unit:=wdCharacter, Count:=1
  Call DefinePrefixPostfix
  Dim iPrefixLen As Integer
  iPrefixLen = Len(g_strPrefixParagraphStyle)
  Dim P As Paragraph
  Dim rngS As Range
  Set rngS = Selection.Range
  Dim blnResume As Boolean
  Dim s As String
  For Each P In rngI.Paragraphs
    If P.FirstLineIndent < CentimetersToPoints(1.76) _
    And P.FirstLineIndent > CentimetersToPoints(0.49) _
    And P.OutlineLevel = wdOutlineLevelBodyText _
    And VBA.Left(P.Style, iPrefixLen) <> g_strPrefixParagraphStyle Then
      If P.Range.Information(wdWithInTable) Then
        P.Style = g_strStyleT2I
      Else
        P.Style = g_strStyleBT
      End If
    End If
    blnResume = False
    Select Case P.Range.Characters(1)
      Case " "
        s = VBA.Left(P.Range.Text, 3)
        s = Replace(s, " ", "")
        s = Replace(s, vbTab, "")
        If s = "" Then
          blnResume = True
        End If
      Case vbTab
        blnResume = True
    End Select
    If blnResume Then
      rngS.SetRange P.Range.Start, P.Range.Start
      rngS.Find.Execute "^w", , , False, , , , 0, , "", 1
      If P.Range.Information(wdWithInTable) Then
        P.Style = g_strStyleT2I
      Else
        P.Style = g_strStyleBT
      End If
    End If
    s = VBA.Right(P.Range.Text, 3)
    s = Replace(s, VBA.Chr(13), "")
    s = Replace(s, VBA.Chr(7), "")
    s = Replace(s, ",", ";")
    If VBA.Right(s, 1) = ";" Then
      If P.Range.Information(wdWithInTable) Then
        P.Style = g_strStyleT2I
      Else
        P.Style = g_strStyleBT
      End If
    End If
  Next
  Beep
End Sub
Public Sub I_CreateAndApplyBody1()
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Dim rngI As Range
  If Selection.Range.Paragraphs.Count = 1 Then
    Set rngI = ActiveDocument.Range
  Else
    Set rngI = Selection.Range
  End If
  Dim sFontName As String:   sFontName = "Times New Roman"
  Dim nFontSize As Integer:  nFontSize = 14
  Dim nFLI As Single:        nFLI = 1.25
  Dim nSpace As Single:      nSpace = 1.5
  Dim nFli075 As Single:     nFli075 = 0.75
  Dim nFontSizeFootnote As Single:  nFontSizeFootnote = 12
  Call DefineStylesP
  Call DefineStylesL
  Selection.StartOf Unit:=wdParagraph
  Selection.TypeParagraph
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Call CreateStyle(g_strStyleBT, g_strStyleBase, g_strStyleBT, 0, nFLI, 0, wdAlignTabLeft, 0, nSpace, _
    wdAlignParagraphJustify, False, 0, 0, False, False, False, True, sFontName, nFontSize, False, False, False)
  Call CreateStyle(g_strStyleT2I, g_strStyleBase, g_strStyleT2I, 0, nFli075, 0, wdAlignTabLeft, 0, 1, _
    wdAlignParagraphJustify, False, 0, 0, False, False, False, True, sFontName, nFontSizeFootnote, False, False, False)
  Call CreateStyle(g_strStyleL1A8, g_strStyleBase, g_strStyleL1A8, 1.25, 0.85, 2.95, wdAlignTabLeft, 0, nSpace, _
      wdAlignParagraphJustify, False, 0, 0, False, False, False, True, sFontName, nFontSize, False, False, False)
  Selection.Delete Unit:=wdCharacter, Count:=1
  Call DefinePrefixPostfix
  Dim iPrefixLen As Integer
  iPrefixLen = Len(g_strPrefixParagraphStyle)
  Dim P As Paragraph
  Dim rngP As Range
  Set rngP = Selection.Range
  Dim blnResume As Boolean
  Dim s As String
  Call DeleteSpacesAtParEnd(rngI)
  For Each P In rngI.Paragraphs
    If VBA.Left(P.Style, iPrefixLen) <> g_strPrefixParagraphStyle Then
      If P.Range.ListParagraphs.Count = 0 _
      And P.OutlineLevel = wdOutlineLevelBodyText _
      And (P.Alignment = wdAlignParagraphLeft Or P.Alignment = wdAlignParagraphJustify) Then
        If P.Range.Information(wdWithInTable) Then
          If P.FirstLineIndent < CentimetersToPoints(1.76) _
          And P.FirstLineIndent > CentimetersToPoints(0.49) Then
            P.Style = g_strStyleT2I
          End If
          Select Case P.Range.Characters(1)
            Case " "
              s = VBA.Left(P.Range.Text, 3)
              s = Replace(s, " ", "")
              s = Replace(s, vbTab, "")
              If s = "" Then
                blnResume = True
              End If
            Case vbTab
              blnResume = True
          End Select
          If blnResume Then
            P.Style = g_strStyleT2I
            blnResume = False
          End If
        Else
          If P.LeftIndent > CentimetersToPoints(0.49) Then
            If VBA.Right(P.Range.Text, 2) = "." & VBA.Chr(13) Then
              P.Style = g_strStyleBT
            Else
              P.Style = g_strStyleL1A8
            End If
          Else
            P.Style = g_strStyleBT
          End If
        End If
      End If
    End If
    If blnCtrlPressed Then
      Select Case P.Range.Characters(1)
        Case " ", vbTab
          rngP.SetRange P.Range.Start, P.Range.Start
          rngP.Find.Execute "^w", , , False, , , True, 0, , "", 1
      End Select
      If P.Range.Information(wdWithInTable) = False Then
        rngP.SetRange P.Range.Start, P.Range.Start
        Select Case P.Range.Characters(1)
          Case "-", VBA.ChrW(8211)
            rngP.SetRange P.Range.Start, P.Range.Start
            rngP.Find.Execute "[-^=][^0032^t]{1;}", , , True, , , True, 0, , "-^t", 1
        End Select
      End If
    End If
  Next
  Beep
End Sub
Sub TestRange()
  Dim s As String
  s = Selection.Paragraphs(1).Range.Text
  Debug.Print Len(s)
End Sub
Sub DeleteSpacesAtParStart(rngI As Range, Optional blnProcessAllParagraphs As Boolean = True)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Text = VBA.Chr(7)
  rngR.Find.MatchWildcards = False
  rngR.Find.Forward = True
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      rngR.SetRange rngR.End + 1, rngR.End + 20
      Debug.Print "Вывод: " & rngR.Text
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub Test_SearchSpaceChr7InRange()
  Dim rngR As Range
  Set rngR = Selection.Range
  rngR.Collapse wdCollapseEnd
  rngR.Find.Text = "^w" & VBA.Chr(7)
  rngR.Find.Text = "^?" & VBA.Chr(7)
  If rngR.Find.Execute Then
    Debug.Print "Найдено"
  Else
    Debug.Print "Нет"
  End If
  rngR.Paragraphs(1).Range.Select
End Sub
Sub Test_SearchSpaceChr7InRange2()
  Dim rngR As Range
  Set rngR = Selection.Range
  rngR.Collapse wdCollapseStart
  rngR.Find.Text = VBA.Chr(7) & "^?"
  rngR.Find.Forward = False
  If rngR.Find.Execute Then
    Debug.Print "Найдено"
  Else
    Debug.Print "Нет"
  End If
  rngR.Paragraphs(1).Range.Select
End Sub
Sub Test_SearchSpaceAtParStart()
  Dim rngR As Range
  Set rngR = Selection.Range
  rngR.Collapse wdCollapseEnd
  rngR.Find.MatchWildcards = True
  rngR.Find.Text = "[ ^s^t]{3;}([!^13]@^13)"
  If rngR.Find.Execute Then
    Debug.Print "Найдено"
    Debug.Print rngR.Paragraphs(1).Range.Text
  Else
    Debug.Print "Нет"
  End If
  rngR.Select
End Sub
Sub TestSymbolsOut()
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim s As String
  s = rngR.Text
  Dim i As Integer
  For i = 1 To Len(s)
    Debug.Print VBA.Mid(s, i, 1) & " : " & fncCharToUnicode(VBA.Mid(s, i, 1))
  Next i
End Sub
Sub DeleteSpacesAtParEnd(rngI As Range)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Execute "^w^0013", , , False, , , , 0, , "^0013", 2
  rngR.Find.Execute "^w" & VBA.Chr(7), , , False, , , , 0, , "", 2
  Do
    rngR.Find.Text = "^w^0013"
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      rngR.Find.Execute "^w", , , False, , , , 0, , "", 1
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub Test_FindBadFigure()
  Dim rngR As Range
  Set rngR = Selection.Range
  rngR.Collapse wdCollapseEnd
  rngR.Find.Forward = True
  rngR.Find.MatchWildcards = True
  rngR.Find.Text = "[!A-Za-zА-ЯЁа-яё0-9^0013]Рис"
  If rngR.Find.Execute Then
    rngR.Select
  End If
End Sub
Sub FixBadFigures(rngI As Range)
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.Execute "^32@([^32^s])([Рр])ис", , , True, , , , 0, , "\1\2ис", 2
  rngR.Find.Execute "^32@([^32^s])([Ff])ig", , , True, , , , 0, , "\1\2ig", 2
  Dim arFig1
  arFig1 = Array("Рис", " Рис", _
                 "Fig", " Fig")
  Dim vElement
  For Each vElement In arFig1
    Do
      rngR.Find.MatchWildcards = False
      rngR.Find.Text = "^g" & vElement
      If rngR.Find.Execute Then
        If rngR.End > rngI.End Then
          Exit Do
        End If
        rngR.Find.Execute vElement, , , False, , , , 0, , "^p" & VBA.LTrim(vElement), 1
        rngR.Collapse wdCollapseEnd
      Else
        Exit Do
      End If
    Loop
  Next vElement
End Sub
Sub DeleteDotAtParEnd(rngI As Range)
  Call DefineStylesP
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.MatchWildcards = False
  Dim rngP As Range
  Set rngP = Selection.Range
  rngP.Find.MatchWildcards = True
  rngP.Find.Forward = False
  Dim arStyle
  Dim vStyle
  arStyle = Array( _
    g_strStyleCaptionF1, g_strStyleCaptionF1a, g_strStyleCaptionF2, _
    g_strStyleCaptionT1, g_strStyleCaptionT1a, g_strStyleCaptionT2, _
    g_strStyleHeading1, g_strStyleHeading2, g_strStyleHeading3, g_strStyleHeading4, g_strStyleHeading5, _
    g_strStyleHISA1, g_strStyleHISA2, g_strStyleHISA3, g_strStyleHISA4, g_strStyleHISA5, _
    g_strStyleAppendixHeading1, g_strStyleAppendixHeading2, g_strStyleAppendixHeading3, g_strStyleAppendixHeading4, g_strStyleAppendixHeading5, _
    g_strStyleAHISA1, g_strStyleAHISA2, g_strStyleAHISA3, g_strStyleAHISA4, g_strStyleAHISA5)
  Dim arWord
  Dim vWord
  arWord = Array( _
    "[0-9^s ]г.", _
    "гг.", _
    "руб.", _
    "[a-zа-я].[a-zа-я].")
  Dim blnDeleteDot As Boolean
  Dim arFindText
  Dim vFindText
  arFindText = Array("^0013", VBA.Chr(7))
  For Each vStyle In arStyle
    rngR.Find.Style = vStyle
    For Each vFindText In arFindText
      rngR.SetRange rngI.Start, rngI.End
      Do
        rngR.Find.Text = "." & vFindText
        If rngR.Find.Execute Then
          If rngR.End > rngI.End Then
            Exit Do
          End If
          rngP.SetRange rngR.Paragraphs(1).Range.Start, rngR.Paragraphs(1).Range.End
          blnDeleteDot = True
          For Each vWord In arWord
            rngP.Find.Text = vWord
            If rngP.Find.Execute Then
              If rngR.End - rngP.End < 2 Then
                blnDeleteDot = False
                Exit For
              End If
            End If
          Next vWord
          If blnDeleteDot Then
            rngR.Collapse
            rngR.Find.Execute ".", , , False, , , , 0, , "", 1
          End If
          rngR.Collapse wdCollapseEnd
        Else
          Exit Do
        End If
      Loop
    Next vFindText
  Next vStyle
End Sub
Sub Test_ListString()
  MsgBox Selection.Paragraphs(1).Range.ListFormat.ListString
End Sub
Sub Test_ListFormat()
  If Selection.Paragraphs(1).Range.ListParagraphs.Count = 1 Then
    MsgBox Selection.Paragraphs(1).Range.ListFormat.ListLevelNumber
  Else
    MsgBox "Not a numbered paragraph"
  End If
End Sub
Sub Test_fncNotNumberedPar()
  Debug.Print Selection.Paragraphs(1).Range.ListParagraphs.Count
End Sub
Sub FormatParAfterNotesWord(rngI As Range)
  Call DefineStylesP
  Call DefineOptionVariables
  Dim rngR As Range
  Set rngR = ActiveDocument.Range(rngI.Start, rngI.End)
  rngR.Find.MatchWildcards = False
  Dim rngP As Range
  Set rngP = Selection.Range
  rngP.Find.MatchWildcards = True
  rngR.Find.Text = "Примечания"
  Dim sText As String
  Dim lngParNumber As Long
  Dim lngNumberOfPars As Long
  lngNumberOfPars = ActiveDocument.Paragraphs.Count
  Dim blnTextNumberExists As Boolean
  Dim blnListExists As Boolean
  Dim blnStyleNoteApplied As Boolean
  Dim bSAL1 As Byte
  Call DefineWordVariable(True, wv_SymbolAfterL1, g_bDefaultSymbolAfterL1, bSAL1)
  Dim strSymbol As String
  Select Case bSAL1
    Case 0
      strSymbol = ""
    Case 1
      strSymbol = " "
    Case 2
      strSymbol = vbTab
    Case 3
      strSymbol = VBA.Chr(11)
  End Select
  Do
    If rngR.Find.Execute Then
      If rngR.End > rngI.End Then
        Exit Do
      End If
      sText = rngR.Paragraphs(1).Range.Text
      If Len(sText) < Len("Примечания:   ") Then
        If rngR.Information(wdWithInTable) Then
        Else
          lngParNumber = ActiveDocument.Range(0, rngR.Paragraphs(1).Range.End).Paragraphs.Count
          Do While lngParNumber < lngNumberOfPars
            lngParNumber = lngParNumber + 1
            With ActiveDocument.Paragraphs(lngParNumber)
              sText = .Range.Text
              If .Format.OutlineLevel = 10 Then
                If VBA.Left(sText, 2) Like "#[" & vbTab & VBA.ChrW(160) & " ]" _
                Or VBA.Left(sText, 3) Like "#.[" & vbTab & VBA.ChrW(160) & " ]" Then
                  blnTextNumberExists = True
                Else
                  blnTextNumberExists = False
                End If
                If VBA.RTrim(.Range.ListFormat.ListString) Like "#" _
                Or VBA.RTrim(.Range.ListFormat.ListString) Like "#." Then
                  blnListExists = True
                Else
                  blnListExists = False
                End If
                If .Style = g_strStyleNote1 _
                Or .Style = g_strStyleNote2 Then
                  blnStyleNoteApplied = True
                Else
                  blnStyleNoteApplied = False
                End If
                If blnTextNumberExists _
                Or blnListExists Then
                  If blnStyleNoteApplied = False Then
                    If .Format.KeepWithNext = True Then
                      .Style = g_strStyleNote2
                    Else
                      .Style = g_strStyleNote1
                    End If
                    If blnTextNumberExists Then
                      .Range.Find.Execute "^w", , , False, , , , 0, , strSymbol, 1
                    End If
                  End If
                Else
                  Exit Do
                End If
              Else
                Exit Do
              End If
            End With
          Loop
        End If
      End If
      rngR.Collapse wdCollapseEnd
    Else
      Exit Do
    End If
  Loop
End Sub
Sub Test_Like()
  Dim sText As String
  sText = Selection.Paragraphs(1).Range.Text
  If VBA.Left(sText, 2) Like "#[" & vbTab & VBA.ChrW(160) & " ]" Then
    Debug.Print "да"
  Else
    Debug.Print "нет"
  End If
End Sub
Function fncTextOrientationHorizontal(oTable As Table) As Boolean
  Dim oCell As Cell
    For Each oCell In oTable.Range.Cells
      If oCell.Range.Orientation = wdTextOrientationUpward Then
        fncTextOrientationHorizontal = False
        Exit Function
      End If
    Next oCell
  fncTextOrientationHorizontal = True
End Function
