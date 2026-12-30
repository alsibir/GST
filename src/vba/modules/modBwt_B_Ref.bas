Attribute VB_Name = "modBwt_B_Ref"
' Назначение — Подготовка и вставка перекрёстных ссылок Word.
' Вход — Выбранный тип ссылки, целевой объект или закладка, текущий диапазон и настройки диалога.
' Обработка — Формирует списки доступных объектов, проверяет условия вставки и подбирает
'   представление номера или текста.
' Выход — Поле ссылки в документе либо данные для отображения в обычном или быстром диалоге.
Option Explicit
Option Private Module
Public wv_InsertSpace As String
Public g_blnDefaultInsertSpace As Boolean
Public wv_InsertBracketsForBibl As String
Public g_blnDefaultInsertBracketsForBibl As Boolean
Public wv_InsertBracketsForEq As String
Public g_blnDefaultInsertBracketsForEq As Boolean
Public wv_TwoParTOC As String
Public g_blnDefaultTwoParTOC As Boolean
Public wv_DeleteAppendixStatusFromTOC As String
Public g_blnDefaultDeleteAppendixStatusFromTOC As Boolean
Public wv_BookmarkAutoPrefix As String
Public g_blnDefaultBookmarkAutoPrefix As Boolean
Public wv_BookmarkPrefix As String
Public g_sDefaultBookmarkPrefix As String
Sub DefineRefDialogVariables()
  wv_InsertSpace = "wv_Insert_Space"
  g_blnDefaultInsertSpace = True
  wv_InsertBracketsForBibl = "Insert_Brackets_For_Bibl"
  g_blnDefaultInsertBracketsForBibl = True
  wv_InsertBracketsForEq = "wv_Insert_Brackets_For_Eq"
  g_blnDefaultInsertBracketsForEq = True
  wv_DeleteAppendixStatusFromTOC = "wv_Delete_Appendix_Status_From_TOC"
  g_blnDefaultDeleteAppendixStatusFromTOC = True
  wv_TwoParTOC = "wv_Two_Par_TOC"
  g_blnDefaultTwoParTOC = False
  wv_BookmarkAutoPrefix = "wv_Bookmark_Auto_Prefix"
  g_blnDefaultBookmarkAutoPrefix = False
  wv_BookmarkPrefix = "wv_Bookmark_Prefix"
  g_sDefaultBookmarkPrefix = "_Bwt"
End Sub
Sub FastRefInsert()
  Dim sMode As String
  Call SelectTextRef(sMode)
  Select Case sMode
    Case "H"
      Call AutoRefFigureTableSeveral("H")
    Case "F"
      Call AutoRefFigureTableSeveral("F")
    Case "T"
      Call AutoRefFigureTableSeveral("T")
    Case "E"
      Call AutoRefLiteratureSeveral(True, True)
    Case "B"
      Call AutoRefLiteratureSeveral(, True)
    Case "EB"
      Call AutoRefLiteratureSeveral(True, False)
      Call AutoRefLiteratureSeveral(, False)
  End Select
End Sub
Sub SelectTextRef(ByRef sMode As String)
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim s As String
  Dim sL As String
  s = rngR.Text
  s = Replace(s, VBA.ChrW(160), " ")
  s = Replace(s, VBA.Chr(13), "")
  s = VBA.Trim(s)
  Dim k As Integer
  Dim i As Integer
  Dim i2 As Integer
  Dim i3 As Integer
  If s = "" Then
    Set rngR = rngR.Paragraphs(1).Range
    s = rngR.Text
    If InStr(s, "(") Then
      sMode = sMode & "E"
    End If
    If InStr(s, "[") Then
      sMode = sMode & "B"
    End If
    Select Case sMode
      Case "E", "EB", "B"
        Selection.Collapse
    End Select
    Exit Sub
  End If
  i = InStr(s, "(")
  i2 = InStr(s, "[")
  If i = 0 Then
    Do
      Select Case VBA.Right(s, 1)
        Case ")", ".", ",", ";", "-", VBA.Chr(30), VBA.ChrW(8211)
          s = VBA.Left(s, Len(s) - 1)
        Case Else
          Exit Do
      End Select
    Loop
  Else
    Do
      Select Case VBA.Right(s, 1)
        Case ".", ",", ";", "-", VBA.Chr(30), VBA.ChrW(8211)
          s = VBA.Left(s, Len(s) - 1)
        Case Else
          Exit Do
      End Select
    Loop
  End If
  If i = 0 And i2 = 0 Then
    sL = VBA.LCase(s)
    Dim arF(1 To 2) As String
    arF(1) = "рис"
    arF(2) = "fig"
    For k = 1 To UBound(arF)
      i3 = InStr(sL, arF(k))
      If i3 > 0 Then
        sMode = "F"
        GoTo Line1
      End If
    Next k
    Dim arT(1 To 2) As String
    arT(1) = "таб"
    arT(2) = "tab"
    For k = 1 To UBound(arT)
      i3 = InStr(sL, arT(k))
      If i3 > 0 Then
        sMode = "T"
        GoTo Line1
      End If
    Next k
  End If
  If i = 0 And i2 = 0 Then
    sMode = "H"
    GoTo Line1
  ElseIf i > 0 And i2 = 0 Then
    sMode = "E"
  ElseIf i = 0 And i2 > 0 Then
    sMode = "B"
  ElseIf i < i2 Then
    sMode = "E"
  ElseIf i2 < i Then
    sMode = "B"
  End If
  Select Case sMode
    Case "E"
      i = InStr(s, ")")
      If i = 0 Then
        Selection.Paragraphs(1).Range.Select
      End If
    Case "B"
      i2 = InStr(s, "]")
      If i2 = 0 Then
        Selection.Paragraphs(1).Range.Select
      End If
  End Select
  Exit Sub
Line1:
  Select Case sMode
    Case "F", "T"
      Dim lngStart As Long
      Dim lngEnd As Long
      lngStart = rngR.Start
      lngEnd = rngR.End
      Dim blnOneRef As Boolean
      If Not s Like "*[0-9]*" Then
        blnOneRef = True
        If Selection.Information(wdWithInTable) Then
          rngR.End = rngR.Paragraphs(1).Range.End - 1
        Else
          rngR.End = rngR.Paragraphs(1).Range.End
        End If
      End If
      With rngR.Find
        .Text = "[А-ЯA-Z].[0-9]{1;}"
        .MatchWildcards = True
      End With
      Dim blnFound As Boolean
      If rngR.Find.Execute Then
        blnFound = True
      End If
      If blnFound = False Then
        With rngR.Find
          .Text = "[0-9]{1;}.[0-9]{1;}"
        End With
        If rngR.Find.Execute Then
          blnFound = True
        End If
      End If
      If blnFound = False Then
        With rngR.Find
          .Text = "[0-9]{1;}"
        End With
        If rngR.Find.Execute Then
          blnFound = True
        End If
      End If
      If blnFound Then
        If blnOneRef Then
          s = rngR.Text
        Else
          rngR.SetRange rngR.Start, lngEnd
          s = rngR.Text
          s = Replace(s, VBA.Chr(13), "")
          s = VBA.Trim(s)
          Do
            Select Case VBA.Right(s, 1)
              Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9"
                Exit Do
              Case Else
                s = VBA.Left(s, Len(s) - 1)
            End Select
            If s = "" Then
              Exit Do
            End If
          Loop
        End If
      Else
        Exit Sub
      End If
    Case "H"
  End Select
  s = VBA.Trim(s)
  rngR.Collapse wdCollapseStart
  rngR.Find.ClearFormatting
  With rngR.Find
    .Text = s
    .MatchWildcards = False
    .MatchCase = True
    .Execute
  End With
  rngR.Select
End Sub
Sub InvokeFastRefDialog()
  If frmBwtFastRefDialog.visible Then Unload frmBwtFastRefDialog
  Dim varFormLeftPosition, varFormTopPosition
  If MemoryFastRefDialogXY(True, varFormLeftPosition, varFormTopPosition) Then
    With frmBwtFastRefDialog
      .StartUpPosition = 0
      .Left = varFormLeftPosition
      .Top = varFormTopPosition
    End With
  End If
  frmBwtFastRefDialog.Show vbModeless
End Sub
Sub InvokeRefDialog()
  If KeyPressed(VK_ESCAPE) = False _
  And KeyPressed(VK_CONTROL) = False _
  And KeyPressed(VK_SHIFT) = False _
  And KeyPressed(VK_MENU) = False Then
    Call B_RefDialog
  ElseIf KeyPressed(VK_MENU) Then
    Call DefineStylesP
    Call ApplyBwtStyle(g_strCharacterStyleHideForRef)
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False Then
    Dim sErrorWord As String
    sErrorWord = fncGetErrorWord
    Selection.Find.ClearFormatting
    With Selection.Find
      .Text = sErrorWord
      .Replacement.Text = ""
      .Forward = True
      .Wrap = wdFindContinue
      .Format = False
      .MatchCase = False
      .MatchWholeWord = False
      .MatchWildcards = False
      .MatchSoundsLike = False
      .MatchAllWordForms = False
    End With
    Selection.Find.Execute
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) Then
    Call InvokeTextProcessingDialog
  End If
End Sub
Public Sub B_RefDialog()
  Call DefineRefDialogVariables
Dim s As String
Dim k As Long
Dim varFormLeftPosition, varFormTopPosition
Dim varRefItemsHeading As Variant
Dim varRefItemsLiterature As Variant
Dim varRefItemsNumberedItem As Variant
Dim varRefItemsBookmark As Variant
Dim lngListIndexHeadings As Long
Dim lngTopIndexHeadings As Long
Dim lngListIndexFigures As Long
Dim lngTopIndexFigures As Long
Dim lngListIndexTables As Long
Dim lngTopIndexTables As Long
Dim lngListIndexEquations As Long
Dim lngTopIndexEquations As Long
Dim lngListIndexLiterature As Long
Dim lngTopIndexLiterature As Long
Dim lngListIndexNumberedItem As Long
Dim lngTopIndexNumberedItem As Long
Dim lngListIndexBookmark As Long
Dim lngTopIndexBookmark As Long
Dim lngNumFigures1 As Long
Dim lngNumFigures2 As Long
Dim lngNumFigures3 As Long
Dim lngNumFigures4 As Long
Dim lngNumTables1 As Long
Dim lngNumTables2 As Long
Dim lngNumTables3 As Long
Dim lngNumTables4 As Long
Dim lngNumEquations1 As Long
Dim lngNumEquations2 As Long
Dim lngNumEquations3 As Long
Dim lngNumEquations4 As Long
Dim varMultiPageIndex
Dim varOptFigureOnlyNumber
Dim varOptFigurePageNumber
Dim varOptFigurePosition
Dim varOptFigureEntireCaption
Dim varOptFigureOnlyLabelAndNumber
Dim varOptFigureOnlyCaptionText
Dim varOptTableOnlyNumber
Dim varOptTablePageNumber
Dim varOptTablePosition
Dim varOptTableEntireCaption
Dim varOptTableOnlyLabelAndNumber
Dim varOptTableOnlyCaptionText
Dim varOptEquationOnlyNumber
Dim varOptEquationPageNumber
Dim varOptEquationPosition
Dim varOptEquationEntireCaption
Dim varOptEquationOnlyLabelAndNumber
Dim varOptEquationOnlyCaptionText
Dim varOptLiteratureOnlyNumber
Dim varOptLiteraturePageNumber
Dim varOptLiteraturePosition
Dim varOptLiteratureEntireCaption
Dim varOptLiteratureOnlyLabelAndNumber
Dim varOptLiteratureOnlyCaptionText
Dim varOptHeadingOnlyNumber
Dim varOptHeadingPageNumber
Dim varOptHeadingPosition
Dim varOptHeadingContentText
Dim varOptHeadingNumberNoContext
Dim varOptHeadingNumberFullContext
Dim varOptNumberedItemOnlyNumber
Dim varOptNumberedItemPageNumber
Dim varOptNumberedItemPosition
Dim varOptNumberedItemContentText
Dim varOptNumberedItemNumberNoContext
Dim varOptNumberedItemNumberFullContext
Dim varOptBookmarkOnlyNumber
Dim varOptBookmarkPageNumber
Dim varOptBookmarkPosition
Dim varOptBookmarkContentText
Dim varOptBookmarkNumberNoContext
Dim varOptBookmarkNumberFullContext
  If ActiveDocument.Bookmarks.ShowHidden = True Then
    ActiveDocument.Bookmarks.ShowHidden = True
  End If
  If frmBwtRefDialog.visible Then Unload frmBwtRefDialog
  Call AllowToInsertRef(False)
  If MemoryRefDialogXY(True, varFormLeftPosition, varFormTopPosition) Then
    With frmBwtRefDialog
      .StartUpPosition = 0
      .Left = varFormLeftPosition
      .Top = varFormTopPosition
    End With
  End If
  Call MemoryRefDialogTab(True, varMultiPageIndex)
  frmBwtRefDialog.MultiPageRef.Value = varMultiPageIndex
  Call MemoryRefDialogOptionsFTE(True, _
        varOptFigureOnlyNumber, varOptFigurePageNumber, varOptFigurePosition, _
        varOptFigureEntireCaption, varOptFigureOnlyLabelAndNumber, varOptFigureOnlyCaptionText, _
        varOptTableOnlyNumber, varOptTablePageNumber, varOptTablePosition, _
        varOptTableEntireCaption, varOptTableOnlyLabelAndNumber, varOptTableOnlyCaptionText, _
        varOptEquationOnlyNumber, varOptEquationPageNumber, varOptEquationPosition, _
        varOptEquationEntireCaption, varOptEquationOnlyLabelAndNumber, varOptEquationOnlyCaptionText)
  With frmBwtRefDialog
    .optFigureOnlyNumber.Value = varOptFigureOnlyNumber
    .optFigurePageNumber.Value = varOptFigurePageNumber
    .optFigurePosition.Value = varOptFigurePosition
    .optFigureEntireCaption.Value = varOptFigureEntireCaption
    .optFigureOnlyLabelAndNumber.Value = varOptFigureOnlyLabelAndNumber
    .optFigureOnlyCaptionText.Value = varOptFigureOnlyCaptionText
    .optTableOnlyNumber.Value = varOptTableOnlyNumber
    .optTablePageNumber.Value = varOptTablePageNumber
    .optTablePosition.Value = varOptTablePosition
    .optTableEntireCaption.Value = varOptTableEntireCaption
    .optTableOnlyLabelAndNumber.Value = varOptTableOnlyLabelAndNumber
    .optTableOnlyCaptionText.Value = varOptTableOnlyCaptionText
    .optEquationOnlyNumber.Value = varOptEquationOnlyNumber
    .optEquationPageNumber.Value = varOptEquationPageNumber
    .optEquationPosition.Value = varOptEquationPosition
    .optEquationEntireCaption.Value = varOptEquationEntireCaption
    .optEquationOnlyLabelAndNumber.Value = varOptEquationOnlyLabelAndNumber
    .optEquationOnlyCaptionText.Value = varOptEquationOnlyCaptionText
  End With
  Call MemoryRefDialogOptionsBibl(True, _
    varOptLiteratureOnlyNumber, varOptLiteraturePageNumber, varOptLiteraturePosition, _
    varOptLiteratureEntireCaption, varOptLiteratureOnlyLabelAndNumber, varOptLiteratureOnlyCaptionText)
  With frmBwtRefDialog
    .optLiteratureOnlyNumber.Value = varOptLiteratureOnlyNumber
    .optLiteraturePageNumber.Value = varOptLiteraturePageNumber
    .optLiteraturePosition.Value = varOptLiteraturePosition
    .optLiteratureContentText.Value = varOptLiteratureEntireCaption
    .optLiteratureNumberNoContext.Value = varOptLiteratureOnlyLabelAndNumber
    .optLiteratureNumberFullContext.Value = varOptLiteratureOnlyCaptionText
  End With
  Call MemoryRefDialogOptionsHP(True, _
        varOptHeadingOnlyNumber, varOptHeadingPageNumber, varOptHeadingPosition, _
        varOptHeadingContentText, varOptHeadingNumberNoContext, varOptHeadingNumberFullContext, _
        varOptNumberedItemOnlyNumber, varOptNumberedItemPageNumber, varOptNumberedItemPosition, _
        varOptNumberedItemContentText, varOptNumberedItemNumberNoContext, varOptNumberedItemNumberFullContext)
  With frmBwtRefDialog
    .optHeadingOnlyNumber.Value = varOptHeadingOnlyNumber
    .optHeadingPageNumber.Value = varOptHeadingPageNumber
    .optHeadingPosition.Value = varOptHeadingPosition
    .optHeadingContentText.Value = varOptHeadingContentText
    .optHeadingNumberNoContext.Value = varOptHeadingNumberNoContext
    .optHeadingNumberFullContext.Value = varOptHeadingNumberFullContext
    .optNumberedItemOnlyNumber.Value = varOptNumberedItemOnlyNumber
    .optNumberedItemPageNumber.Value = varOptNumberedItemPageNumber
    .optNumberedItemPosition.Value = varOptNumberedItemPosition
    .optNumberedItemContentText.Value = varOptNumberedItemContentText
    .optNumberedItemNumberNoContext.Value = varOptNumberedItemNumberNoContext
    .optNumberedItemNumberFullContext.Value = varOptNumberedItemNumberFullContext
  End With
  Call MemoryRefDialogOptionsBookmark(True, _
    varOptBookmarkOnlyNumber, varOptBookmarkPageNumber, varOptBookmarkPosition, _
    varOptBookmarkContentText, varOptBookmarkNumberNoContext, varOptBookmarkNumberFullContext)
    With frmBwtRefDialog
      .optBookmarkOnlyNumber.Value = varOptBookmarkOnlyNumber
      .optBookmarkPageNumber.Value = varOptBookmarkPageNumber
      .optBookmarkPosition.Value = varOptBookmarkPosition
      .optBookmarkContentText.Value = varOptBookmarkContentText
      .optBookmarkNumberNoContext.Value = varOptBookmarkNumberNoContext
      .optBookmarkNumberFullContext.Value = varOptBookmarkNumberFullContext
    End With
  Call DefineOptionVariables
  Call CreateCaptionsForRefDialog
  Call DefineWordVariable(True, wv_TextLabelFigure, g_strDefaultTextLabelFigure, g_strCurrentTextLabelFigure)
  Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, g_strCurrentTextLabelTable)
  Call MemoryRefLists(True, _
       lngListIndexHeadings, lngTopIndexHeadings, _
       lngListIndexFigures, lngTopIndexFigures, _
       lngListIndexTables, lngTopIndexTables, _
       lngListIndexEquations, lngTopIndexEquations, _
       lngListIndexLiterature, lngTopIndexLiterature, _
       lngListIndexNumberedItem, lngTopIndexNumberedItem, _
       lngListIndexBookmark, lngTopIndexBookmark)
  Call FormRefListFTE( _
        g_strCaptionLabelFigure1, _
        g_strCaptionLabelFigure2, _
        g_strCaptionLabelFigure1A, _
        g_strCaptionLabelFigure2A, _
        frmBwtRefDialog.ListBoxFigures, _
        lngListIndexFigures, _
        lngTopIndexFigures, _
        lngNumFigures1, _
        lngNumFigures2, _
        lngNumFigures3, _
        lngNumFigures4, _
        "F")
  Call FormRefListFTE( _
        g_strCaptionLabelTable1, _
        g_strCaptionLabelTable2, _
        g_strCaptionLabelTable1A, _
        g_strCaptionLabelTable2A, _
        frmBwtRefDialog.ListBoxTables, _
        lngListIndexTables, _
        lngTopIndexTables, _
        lngNumTables1, _
        lngNumTables2, _
        lngNumTables3, _
        lngNumTables4, _
        "T")
  Call FormRefListFTE( _
        g_strCaptionLabelEquation1, _
        g_strCaptionLabelEquation2, _
        g_strCaptionLabelEquation1A, _
        g_strCaptionLabelEquation2A, _
        frmBwtRefDialog.ListBoxEquations, _
        lngListIndexEquations, _
        lngTopIndexEquations, _
        lngNumEquations1, _
        lngNumEquations2, _
        lngNumEquations3, _
        lngNumEquations4, _
        "E")
  Call MemoryNumberOfFTE(False, _
        lngNumFigures1, _
        lngNumFigures2, _
        lngNumFigures3, _
        lngNumTables1, _
        lngNumTables2, _
        lngNumTables3, _
        lngNumEquations1, _
        lngNumEquations2, _
        lngNumEquations3)
Dim iMaxLevel As Integer
  Call MemoryLevelNumberedItem(True, iMaxLevel)
Dim iLevel As Integer
Dim sTmp As String
Dim iTmp1 As Integer
Dim iTmp2 As Integer
Dim blnDash As Boolean
Dim m_NumItemsAll
  m_NumItemsAll = ActiveDocument.GetCrossReferenceItems(wdRefTypeNumberedItem)
  ReDim varRefItemsNumberedItem(UBound(m_NumItemsAll)) As Integer
  ReDim varRefItemsLiterature(UBound(m_NumItemsAll)) As Integer
  iTmp1 = 0
  iTmp2 = 0
  For k = 1 To UBound(m_NumItemsAll)
    sTmp = m_NumItemsAll(k)
    Call GetRefLevel(sTmp, iLevel, blnDash)
    If iLevel = 6 And blnDash = False Then
      iTmp2 = iTmp2 + 1
      varRefItemsLiterature(iTmp2) = k
    ElseIf iLevel <= iMaxLevel And blnDash = False Then
      iTmp1 = iTmp1 + 1
      varRefItemsNumberedItem(iTmp1) = k
    End If
  Next
  ReDim Preserve varRefItemsNumberedItem(iTmp1)
  ReDim Preserve varRefItemsLiterature(iTmp2)
  If iTmp1 > 0 Then
    frmBwtRefDialog.lblNumberOfNumberedItems.Caption = "(" & iTmp1 & ")"
  Else
    frmBwtRefDialog.lblNumberOfNumberedItems.Caption = ""
  End If
  Call MemoryRefItemsNumberedItem(False, varRefItemsNumberedItem)
  Call MemoryRefItemsLiterature(False, varRefItemsLiterature)
  For k = 1 To UBound(varRefItemsNumberedItem)
    frmBwtRefDialog.ListBoxNumberedItem.AddItem m_NumItemsAll(varRefItemsNumberedItem(k))
  Next
  If lngListIndexNumberedItem <= UBound(varRefItemsNumberedItem) - 1 Then
    frmBwtRefDialog.ListBoxNumberedItem.ListIndex = lngListIndexNumberedItem
    If lngListIndexNumberedItem <> -1 Then _
         frmBwtRefDialog.ListBoxNumberedItem.Selected(lngListIndexNumberedItem) = False
  ElseIf UBound(varRefItemsNumberedItem) >= 1 Then
    frmBwtRefDialog.ListBoxNumberedItem.Selected(UBound(varRefItemsNumberedItem) - 1) = True
    frmBwtRefDialog.ListBoxNumberedItem.Selected(UBound(varRefItemsNumberedItem) - 1) = False
  End If
  If UBound(varRefItemsNumberedItem) >= 1 Then
    frmBwtRefDialog.ListBoxNumberedItem.TopIndex = lngTopIndexNumberedItem
  End If
  For k = 1 To UBound(varRefItemsLiterature)
    frmBwtRefDialog.ListBoxLiterature.AddItem m_NumItemsAll(varRefItemsLiterature(k))
  Next
  Dim sR As String
  Dim sSources As String
  s = "(" & CStr(UBound(varRefItemsLiterature))
  Call ChangeOrCreateCustomProperties("Number_of_sources", CStr(UBound(varRefItemsLiterature)), msoPropertyTypeString)
  sR = VBA.Right(CStr(UBound(varRefItemsLiterature)), 1)
  If sR = "1" Then
    sSources = "источник"
  ElseIf sR = "2" Or sR = "3" Or sR = "4" Then
    sSources = "источника"
  Else
    sSources = "источников"
  End If
  sR = CStr(UBound(varRefItemsLiterature))
  If Len(sR) >= 2 Then
    sR = VBA.Right(sR, 2)
    If VBA.Left(sR, 1) = "1" Then
      sSources = "использованных источников"
    End If
  End If
  Call ChangeOrCreateCustomProperties("sources", sSources, msoPropertyTypeString)
  If UBound(varRefItemsLiterature) = 0 Then
    s = ""
  Else
    s = s & " источ.)"
  End If
  frmBwtRefDialog.lblNumberOfSourses = s
  If lngListIndexLiterature <= UBound(varRefItemsLiterature) - 1 Then
    frmBwtRefDialog.ListBoxLiterature.ListIndex = lngListIndexLiterature
    If lngListIndexLiterature <> -1 Then _
         frmBwtRefDialog.ListBoxLiterature.Selected(lngListIndexLiterature) = False
  ElseIf UBound(varRefItemsLiterature) >= 1 Then
    frmBwtRefDialog.ListBoxLiterature.Selected(UBound(varRefItemsLiterature) - 1) = True
    frmBwtRefDialog.ListBoxLiterature.Selected(UBound(varRefItemsLiterature) - 1) = False
  End If
  If UBound(varRefItemsLiterature) >= 1 Then
    frmBwtRefDialog.ListBoxLiterature.TopIndex = lngTopIndexLiterature
  End If
  Call MemoryLevelHeading(True, iMaxLevel)
Dim m_HeadAll
  m_HeadAll = ActiveDocument.GetCrossReferenceItems(wdRefTypeHeading)
  ReDim varRefItemsHeading(UBound(m_HeadAll)) As Integer
Dim x
  x = g_bDefaultNumberingAFTE
  iTmp1 = 0
  iTmp2 = 0
  If iMaxLevel <= 2 Or iMaxLevel = 9 Then
    For k = 1 To UBound(m_HeadAll)
      sTmp = m_HeadAll(k)
      Call GetRefLevel(sTmp, iLevel, blnDash)
      If iLevel <= iMaxLevel And blnDash = False Then
        iTmp1 = iTmp1 + 1
        varRefItemsHeading(iTmp1) = k
      ElseIf iLevel >= x And iLevel <= iMaxLevel + x - 1 And blnDash = False Then
        iTmp1 = iTmp1 + 1
        varRefItemsHeading(iTmp1) = k
      End If
      If iLevel = x Then iTmp2 = iTmp2 + 1
    Next
  ElseIf iMaxLevel = 3 Then
    For k = 1 To UBound(m_HeadAll)
      sTmp = m_HeadAll(k)
      Call GetRefLevel(sTmp, iLevel, blnDash)
      Select Case iLevel
        Case 1, 2, 3, 6, 7
          iTmp1 = iTmp1 + 1
          If iLevel = x Then iTmp2 = iTmp2 + 1
          varRefItemsHeading(iTmp1) = k
      End Select
    Next
  ElseIf iMaxLevel = 4 Then
    For k = 1 To UBound(m_HeadAll)
      sTmp = m_HeadAll(k)
      Call GetRefLevel(sTmp, iLevel, blnDash)
      Select Case iLevel
        Case 4, 8
          iTmp1 = iTmp1 + 1
          varRefItemsHeading(iTmp1) = k
      End Select
    Next
  ElseIf iMaxLevel = 5 Then
    For k = 1 To UBound(m_HeadAll)
      sTmp = m_HeadAll(k)
      Call GetRefLevel(sTmp, iLevel, blnDash)
      Select Case iLevel
        Case 4, 5, 8, 9
          iTmp1 = iTmp1 + 1
          varRefItemsHeading(iTmp1) = k
      End Select
    Next
  End If
  Call ChangeOrCreateCustomProperties("Number_of_appendices", CStr(iTmp2), msoPropertyTypeString)
  Dim sAppendices As String
  sR = VBA.Right(iTmp2, 1)
  If sR = "1" Then
    sAppendices = "приложение"
  ElseIf sR = "2" Or sR = "3" Or sR = "4" Then
    sAppendices = "приложения"
  Else
    sAppendices = "приложений"
  End If
  If Len(CStr(iTmp2)) >= 2 Then
    sR = VBA.Right(CStr(iTmp2), 2)
    If VBA.Left(sR, 1) = "1" Then
      sAppendices = "приложений"
    End If
  End If
  Call ChangeOrCreateCustomProperties("appendices", sAppendices, msoPropertyTypeString)
  ReDim Preserve varRefItemsHeading(iTmp1)
  If iTmp1 > 0 Then
    frmBwtRefDialog.lblNumberOfHeadings.Caption = "(" & iTmp1 & ")"
  Else
    frmBwtRefDialog.lblNumberOfHeadings.Caption = ""
  End If
  Call MemoryRefItemsHeading(False, varRefItemsHeading)
  For k = 1 To UBound(varRefItemsHeading)
    frmBwtRefDialog.ListBoxHeadings.AddItem m_HeadAll(varRefItemsHeading(k))
  Next
  If lngListIndexHeadings <= UBound(varRefItemsHeading) - 1 Then
    frmBwtRefDialog.ListBoxHeadings.ListIndex = lngListIndexHeadings
    If lngListIndexHeadings <> -1 Then
      frmBwtRefDialog.ListBoxHeadings.Selected(lngListIndexHeadings) = False
    End If
  ElseIf UBound(varRefItemsHeading) >= 1 Then
    frmBwtRefDialog.ListBoxHeadings.Selected(UBound(varRefItemsHeading) - 1) = True
    frmBwtRefDialog.ListBoxHeadings.Selected(UBound(varRefItemsHeading) - 1) = False
  End If
  If UBound(varRefItemsHeading) >= 1 Then
    frmBwtRefDialog.ListBoxHeadings.TopIndex = lngTopIndexHeadings
  End If
  varRefItemsBookmark = ActiveDocument.GetCrossReferenceItems(wdRefTypeBookmark)
  For k = 1 To UBound(varRefItemsBookmark)
    frmBwtRefDialog.ListBoxBookmark.AddItem varRefItemsBookmark(k)
  Next
  If lngListIndexBookmark <= UBound(varRefItemsBookmark) - 1 Then
    frmBwtRefDialog.ListBoxBookmark.ListIndex = lngListIndexBookmark
    If lngListIndexBookmark <> -1 Then
        frmBwtRefDialog.ListBoxBookmark.Selected(lngListIndexBookmark) = False
    End If
  ElseIf UBound(varRefItemsBookmark) >= 1 Then
    frmBwtRefDialog.ListBoxBookmark.Selected(UBound(varRefItemsBookmark) - 1) = True
    frmBwtRefDialog.ListBoxBookmark.Selected(UBound(varRefItemsBookmark) - 1) = False
  End If
  If UBound(varRefItemsBookmark) >= 1 Then
    frmBwtRefDialog.ListBoxBookmark.TopIndex = lngTopIndexBookmark
  End If
  Dim blnTOC As Boolean
  Call MemoryRefDialogTOC(True, blnTOC)
  frmBwtRefDialog.chkTOC_Heading.Value = blnTOC
Dim vInsertSpace As Variant
  Call DefineWordVariable(True, wv_InsertSpace, g_blnDefaultInsertSpace, vInsertSpace)
  If vInsertSpace = "-1" Then vInsertSpace = True
  frmBwtRefDialog.chkInsertSpace.Value = vInsertSpace
Dim vInsertBracketsForBibl As Variant
  Call DefineWordVariable(True, wv_InsertBracketsForBibl, g_blnDefaultInsertBracketsForBibl, vInsertBracketsForBibl)
  If vInsertBracketsForBibl = "-1" Then vInsertBracketsForBibl = True
  frmBwtRefDialog.chkInsertBracketsForBibl.Value = vInsertBracketsForBibl
Dim vInsertBracketsForEq As Variant
  Call DefineWordVariable(True, wv_InsertBracketsForEq, g_blnDefaultInsertBracketsForEq, vInsertBracketsForEq)
  If vInsertBracketsForEq = "-1" Then vInsertBracketsForEq = True
  frmBwtRefDialog.chkInsertBracketsForEq.Value = vInsertBracketsForEq
Dim vDeleteAppendixStatusFromTOC As Variant
  Call DefineWordVariable(True, wv_DeleteAppendixStatusFromTOC, g_blnDefaultDeleteAppendixStatusFromTOC, vDeleteAppendixStatusFromTOC)
  If vDeleteAppendixStatusFromTOC = "-1" Then vDeleteAppendixStatusFromTOC = True
  frmBwtRefDialog.chkDeleteAppendixStatusFromTOC.Value = vDeleteAppendixStatusFromTOC
Dim vTwoParTOC As Variant
  Call DefineWordVariable(True, wv_TwoParTOC, g_blnDefaultTwoParTOC, vTwoParTOC)
  If vTwoParTOC = "-1" Then vTwoParTOC = True
  frmBwtRefDialog.chkTwoParTOC.Value = vTwoParTOC
Dim vBookmarkAutoPrefix As Variant
  Call DefineWordVariable(True, wv_BookmarkAutoPrefix, g_blnDefaultBookmarkAutoPrefix, vBookmarkAutoPrefix)
  If vBookmarkAutoPrefix = "-1" Then vBookmarkAutoPrefix = True
  frmBwtRefDialog.chkBookmarkAutoPrefix.Value = vBookmarkAutoPrefix
Dim vBookmarkPrefix As Variant
  Call DefineWordVariable(True, wv_BookmarkPrefix, g_sDefaultBookmarkPrefix, vBookmarkPrefix)
  If vBookmarkPrefix = " " Then vBookmarkPrefix = ""
  frmBwtRefDialog.txtBookmarkPrefix.Value = vBookmarkPrefix
Dim sPartFTE As String
  Call MemoryPartFTE(True, sPartFTE)
  With frmBwtRefDialog
    Select Case sPartFTE
      Case "NoAlt"
        .lbNoAltF.BackColor = wdColorGray25
        .lbNoAltT.BackColor = wdColorGray25
        .lbNoAltE.BackColor = wdColorGray25
        .lblRefTypeFigure.Top = 12
        .lblNumberOfFigures.Top = 12
        .lblRefTypeFigureA.visible = False
        .lblNumberOfFiguresA.visible = False
        .lblRefTypeTable.Top = 12
        .lblNumberOfTables.Top = 12
        .lblRefTypeTableA.visible = False
        .lblNumberOfTablesA.visible = False
        .lblRefTypeEquation.Top = 12
        .lblNumberOfEquations.Top = 12
        .lblRefTypeEquationA.visible = False
        .lblNumberOfEquationsA.visible = False
      Case "Alt"
        .lbAltF.BackColor = wdColorGray25
        .lbAltT.BackColor = wdColorGray25
        .lbAltE.BackColor = wdColorGray25
        .lblRefTypeFigureA.Top = 12
        .lblNumberOfFiguresA.Top = 12
        .lblRefTypeFigure.visible = False
        .lblNumberOfFigures.visible = False
        .lblRefTypeTableA.Top = 12
        .lblNumberOfTablesA.Top = 12
        .lblRefTypeTable.visible = False
        .lblNumberOfTables.visible = False
        .lblRefTypeEquationA.Top = 12
        .lblNumberOfEquationsA.Top = 12
        .lblRefTypeEquation.visible = False
        .lblNumberOfEquations.visible = False
      Case "All"
        .lbAllF.BackColor = wdColorGray25
        .lbAllT.BackColor = wdColorGray25
        .lbAllE.BackColor = wdColorGray25
    End Select
  End With
  frmBwtRefDialog.Show vbModeless
End Sub
Sub FormRefListFTE( _
      strCaptionLabelFTE1 As String, _
      strCaptionLabelFTE2 As String, _
      strCaptionLabelFTE3 As String, _
      strCaptionLabelFTE4 As String, _
      ctrListBox As control, _
      lngListIndex As Long, _
      lngTopIndex As Long, _
      ByRef lngNumFTE1 As Long, _
      ByRef lngNumFTE2 As Long, _
      ByRef lngNumFTE3 As Long, _
      ByRef lngNumFTE4 As Long, _
      strFTE As String)
Dim m_RefItemsFTE1
Dim m_RefItemsFTE2
Dim m_RefItemsFTE3
Dim m_RefItemsFTE4
Dim n As Long
Dim k As Long
Dim sPartFTE As String
Dim s As String
Dim i As Integer
Dim iLen As Integer
  Call MemoryPartFTE(True, sPartFTE)
  If sPartFTE = "NoAlt" Or sPartFTE = "All" Then
    Debug.Print UBound(ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE1))
    Call ReopenRefDialog
    m_RefItemsFTE1 = ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE1)
    lngNumFTE1 = UBound(m_RefItemsFTE1)
    For k = 1 To lngNumFTE1
      If strFTE = "E" Then
        iLen = Len(m_RefItemsFTE1(k))
          s = m_RefItemsFTE1(k)
          For i = 1 To iLen
            If VBA.Left(VBA.Right(s, i), 1) = vbTab Then
              m_RefItemsFTE1(k) = VBA.Right(s, i - 1)
              Exit For
            End If
          Next i
      End If
      ctrListBox.AddItem m_RefItemsFTE1(k)
    Next
  End If
  If sPartFTE = "NoAlt" Or sPartFTE = "All" Then
    Debug.Print UBound(ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE2))
    Call ReopenRefDialog
    m_RefItemsFTE2 = ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE2)
    lngNumFTE2 = UBound(m_RefItemsFTE2)
    If lngNumFTE2 > 0 Then
      ctrListBox.AddItem "----  обычные приложения  ----"
    End If
    For k = 1 To lngNumFTE2
      If strFTE = "E" Then
        iLen = Len(m_RefItemsFTE2(k))
          s = m_RefItemsFTE2(k)
          For i = 1 To iLen
            If VBA.Left(VBA.Right(s, i), 1) = vbTab Then
              m_RefItemsFTE2(k) = VBA.Right(s, i - 1)
              Exit For
            End If
          Next i
      End If
      ctrListBox.AddItem m_RefItemsFTE2(k)
    Next
  End If
  If sPartFTE = "Alt" Or sPartFTE = "All" Then
    Debug.Print UBound(ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE3))
    Call ReopenRefDialog
    m_RefItemsFTE3 = ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE3)
    lngNumFTE3 = UBound(m_RefItemsFTE3)
    If lngNumFTE3 > 0 Then
      ctrListBox.AddItem "----  альтернативные разделы  ----"
    End If
    For k = 1 To lngNumFTE3
      If strFTE = "E" Then
        iLen = Len(m_RefItemsFTE3(k))
          s = m_RefItemsFTE3(k)
          For i = 1 To iLen
            If VBA.Left(VBA.Right(s, i), 1) = vbTab Then
              m_RefItemsFTE3(k) = VBA.Right(s, i - 1)
              Exit For
            End If
          Next i
      End If
      ctrListBox.AddItem m_RefItemsFTE3(k)
    Next
  End If
  If sPartFTE = "Alt" Or sPartFTE = "All" Then
    Debug.Print UBound(ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE4))
    Call ReopenRefDialog
    m_RefItemsFTE4 = ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE4)
    lngNumFTE4 = UBound(m_RefItemsFTE4)
    If lngNumFTE4 > 0 Then
      ctrListBox.AddItem "----  альтернативные приложения  ----"
    End If
    For k = 1 To lngNumFTE4
      If strFTE = "E" Then
        iLen = Len(m_RefItemsFTE4(k))
          s = m_RefItemsFTE4(k)
          For i = 1 To iLen
            If VBA.Left(VBA.Right(s, i), 1) = vbTab Then
              m_RefItemsFTE4(k) = VBA.Right(s, i - 1)
              Exit For
            End If
          Next i
      End If
      ctrListBox.AddItem m_RefItemsFTE4(k)
    Next
  End If
  n = lngNumFTE1 + lngNumFTE2 + lngNumFTE3 + lngNumFTE4
  If lngNumFTE2 > 0 Then n = n + 1
  If lngNumFTE3 > 0 Then n = n + 1
  If lngNumFTE4 > 0 Then n = n + 1
  If lngListIndex <= n - 1 Then
    ctrListBox.ListIndex = lngListIndex
    If lngListIndex <> -1 Then
      ctrListBox.Selected(lngListIndex) = False
    End If
  ElseIf n > 0 Then
    ctrListBox.Selected(n - 1) = True
    ctrListBox.Selected(n - 1) = False
    ctrListBox.TopIndex = lngTopIndex
  End If
  If (lngNumFTE1 + lngNumFTE2 + lngNumFTE3 + lngNumFTE4) >= 1 Then
    ctrListBox.TopIndex = lngTopIndex
  End If
  Dim n1 As Long, n2 As Long
    n1 = lngNumFTE1
    n2 = lngNumFTE2
    If n1 = 0 And n2 = 0 Then
      s = ""
    ElseIf n1 = 0 And n2 <> 0 Then
      s = "(" & CStr(n2)
    ElseIf n1 <> 0 And n2 = 0 Then
      s = "(" & CStr(n1)
    ElseIf n1 <> 0 And n2 <> 0 Then
      s = "(" & CStr(n1) & " + " & CStr(n2) & " = " & CStr(n1 + n2)
    End If
  Dim sFT As String
  Dim sRight As String
  If n1 <> 0 Or n2 <> 0 Then
    If strFTE = "F" Then
      frmBwtRefDialog.lblNumberOfFigures = s & " рис.)"
    ElseIf strFTE = "T" Then
      frmBwtRefDialog.lblNumberOfTables = s & " табл.)"
    ElseIf strFTE = "E" Then
      frmBwtRefDialog.lblNumberOfEquations = s & " форм.)"
    End If
  Else
    If strFTE = "F" Then
      frmBwtRefDialog.lblNumberOfFigures = "(нет)"
    ElseIf strFTE = "T" Then
      frmBwtRefDialog.lblNumberOfTables = "(нет)"
    ElseIf strFTE = "E" Then
      frmBwtRefDialog.lblNumberOfEquations = "(нет)"
    End If
  End If
  If strFTE = "F" Then
      Call ChangeOrCreateCustomProperties("Number_of_figures_1", CStr(n1), msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("Number_of_figures_2", CStr(n2), msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("Number_of_figures_Total", CStr(n1 + n2), msoPropertyTypeString)
      sRight = VBA.Right(CStr(n1 + n2), 1)
      If sRight = "1" Then
        sFT = "рисунок"
      ElseIf sRight = "2" Or sRight = "3" Or sRight = "4" Then
        sFT = "рисунка"
      Else
        sFT = "рисунков"
      End If
      If Len(CStr(n1 + n2)) >= 2 Then
        sRight = VBA.Right(CStr(n1 + n2), 2)
        If VBA.Left(sRight, 1) = "1" Then
          sFT = "рисунков"
        End If
      End If
      Call ChangeOrCreateCustomProperties("figures", sFT, msoPropertyTypeString)
    ElseIf strFTE = "T" Then
      Call ChangeOrCreateCustomProperties("Number_of_tables_1", CStr(n1), msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("Number_of_tables_2", CStr(n2), msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("Number_of_tables_Total", CStr(n1 + n2), msoPropertyTypeString)
      sRight = VBA.Right(CStr(n1 + n2), 1)
      If sRight = "1" Then
        sFT = "таблица"
      ElseIf sRight = "2" Or sRight = "3" Or sRight = "4" Then
        sFT = "таблицы"
      Else
        sFT = "таблиц"
      End If
      If Len(CStr(n1 + n2)) >= 2 Then
        sRight = VBA.Right(CStr(n1 + n2), 2)
        If VBA.Left(sRight, 1) = "1" Then
          sFT = "таблиц"
        End If
      End If
      Call ChangeOrCreateCustomProperties("tables", sFT, msoPropertyTypeString)
    End If
  Dim sA As String
  Dim n3 As Long, n4 As Long
    n3 = lngNumFTE3
    n4 = lngNumFTE4
    If n3 = 0 And n4 = 0 Then
      sA = ""
    ElseIf n3 = 0 And n4 <> 0 Then
      sA = "(" & CStr(n4)
    ElseIf n3 <> 0 And n4 = 0 Then
      sA = "(" & CStr(n3)
    ElseIf n3 <> 0 And n4 <> 0 Then
      sA = "(" & CStr(n3) & " + " & CStr(n4) & " = " & CStr(n3 + n4)
    End If
  If n3 <> 0 Or n4 <> 0 Then
    If strFTE = "F" Then
      frmBwtRefDialog.lblNumberOfFiguresA = sA & " рис.)"
    ElseIf strFTE = "T" Then
      frmBwtRefDialog.lblNumberOfTablesA = sA & " табл.)"
    ElseIf strFTE = "E" Then
      frmBwtRefDialog.lblNumberOfEquationsA = sA & " форм.)"
    End If
  Else
    If strFTE = "F" Then
      frmBwtRefDialog.lblNumberOfFiguresA = "(нет)"
    ElseIf strFTE = "T" Then
      frmBwtRefDialog.lblNumberOfTablesA = "(нет)"
    ElseIf strFTE = "E" Then
      frmBwtRefDialog.lblNumberOfEquationsA = "(нет)"
    End If
  End If
End Sub
Public Sub GetRefLevel(ByRef sX As String, i As Integer, ByRef blnDash As Boolean)
  Dim s As String
  blnDash = False
  If VBA.Left(sX, 2) = "  " Then
    For i = 2 To 20 Step 2
      s = VBA.Left(VBA.Right(sX, Len(sX) - (i - 2)), 2)
      If s <> "  " Then
        s = VBA.Left(s, 1)
        If s = "–" Or s = "-" Then
          blnDash = True
        End If
        Exit For
      End If
    Next
    i = i / 2
  Else
    i = 1
  End If
  If i > 9 Then i = 0
End Sub
Function MemoryFastRefDialogXY(blnRead As Boolean, _
     ByRef varFormLeftPosition, ByRef varFormTopPosition) As Boolean
Static V1, V2
  MemoryFastRefDialogXY = True
  If blnRead Then
    If IsEmpty(V1) Then MemoryFastRefDialogXY = False Else varFormLeftPosition = V1
    If IsEmpty(V2) Then MemoryFastRefDialogXY = False Else varFormTopPosition = V2
  Else
    If IsEmpty(varFormLeftPosition) Then MemoryFastRefDialogXY = False Else V1 = varFormLeftPosition
    If IsEmpty(varFormTopPosition) Then MemoryFastRefDialogXY = False Else V2 = varFormTopPosition
  End If
End Function
Function MemoryRefDialogXY(blnRead As Boolean, _
     ByRef varFormLeftPosition, ByRef varFormTopPosition) As Boolean
Static V1, V2
  MemoryRefDialogXY = True
  If blnRead Then
    If IsEmpty(V1) Then MemoryRefDialogXY = False Else varFormLeftPosition = V1
    If IsEmpty(V2) Then MemoryRefDialogXY = False Else varFormTopPosition = V2
  Else
    If IsEmpty(varFormLeftPosition) Then MemoryRefDialogXY = False Else V1 = varFormLeftPosition
    If IsEmpty(varFormTopPosition) Then MemoryRefDialogXY = False Else V2 = varFormTopPosition
  End If
End Function
Sub MemoryRefLists(blnRead As Boolean, _
      lngListIndexHeadings, lngTopIndexHeadings, _
      lngListIndexFigures, lngTopIndexFigures, _
      varListIndexTables, varTopIndexTables, _
      varListIndexEquations, varTopIndexEquations, _
      lngListIndexLiterature, lngTopIndexLiterature, _
      lngListIndexNumberedItem, lngTopIndexNumberedItem, _
      lngListIndexBookmark, lngTopIndexBookmark)
Static V1, V2, V3, V4, V5, V6, V7, V8, V9, V10, V11, V12, V13, V14
  If IsEmpty(V1) Then V1 = -1
  If IsEmpty(V2) Then V2 = -1
  If IsEmpty(V3) Then V3 = -1
  If IsEmpty(V4) Then V4 = -1
  If IsEmpty(V5) Then V5 = -1
  If IsEmpty(V6) Then V6 = -1
  If IsEmpty(V7) Then V7 = -1
  If IsEmpty(V8) Then V8 = -1
  If IsEmpty(V9) Then V9 = -1
  If IsEmpty(V10) Then V10 = -1
  If IsEmpty(V11) Then V11 = -1
  If IsEmpty(V12) Then V12 = -1
  If IsEmpty(V13) Then V13 = -1
  If IsEmpty(V14) Then V14 = -1
  If blnRead Then
    lngListIndexHeadings = V1
    lngTopIndexHeadings = V2
    lngListIndexFigures = V3
    lngTopIndexFigures = V4
    varListIndexTables = V5
    varTopIndexTables = V6
    varListIndexEquations = V7
    varTopIndexEquations = V8
    lngListIndexLiterature = V9
    lngTopIndexLiterature = V10
    lngListIndexNumberedItem = V11
    lngTopIndexNumberedItem = V12
    lngListIndexBookmark = V13
    lngTopIndexBookmark = V14
  Else
    If lngListIndexHeadings <> -1 Then V1 = lngListIndexHeadings
    If lngTopIndexHeadings <> -1 Then V2 = lngTopIndexHeadings
    If lngListIndexFigures <> -1 Then V3 = lngListIndexFigures
    If lngTopIndexFigures <> -1 Then V4 = lngTopIndexFigures
    If varListIndexTables <> -1 Then V5 = varListIndexTables
    If varTopIndexTables <> -1 Then V6 = varTopIndexTables
    If varListIndexEquations <> -1 Then V7 = varListIndexEquations
    If varTopIndexEquations <> -1 Then V8 = varTopIndexEquations
    If lngListIndexLiterature <> -1 Then V9 = lngListIndexLiterature
    If lngTopIndexLiterature <> -1 Then V10 = lngTopIndexLiterature
    If lngListIndexNumberedItem <> -1 Then V11 = lngListIndexNumberedItem
    If lngTopIndexNumberedItem <> -1 Then V12 = lngTopIndexNumberedItem
    If lngListIndexBookmark <> -1 Then V13 = lngListIndexBookmark
    If lngTopIndexBookmark <> -1 Then V14 = lngTopIndexBookmark
  End If
End Sub
Sub MemoryNumberOfFTE(blnRead As Boolean, _
     lngNumFigures1 As Long, _
     lngNumFigures2 As Long, _
     lngNumFigures3 As Long, _
     lngNumTables1 As Long, _
     lngNumTables2 As Long, _
     lngNumTables3 As Long, _
     lngNumEquations1 As Long, _
     lngNumEquations2 As Long, _
     lngNumEquations3 As Long)
Static V1, V2, V3, V4, V5, V6, V7, V8, V9
  If blnRead Then
    lngNumFigures1 = V1
    lngNumFigures2 = V2
    lngNumFigures3 = V3
    lngNumTables1 = V4
    lngNumTables2 = V5
    lngNumTables3 = V6
    lngNumEquations1 = V7
    lngNumEquations2 = V8
    lngNumEquations3 = V9
  Else
    V1 = lngNumFigures1
    V2 = lngNumFigures2
    V3 = lngNumFigures3
    V4 = lngNumTables1
    V5 = lngNumTables2
    V6 = lngNumTables3
    V7 = lngNumEquations1
    V8 = lngNumEquations2
    V9 = lngNumEquations3
  End If
End Sub
Sub MemoryRefDialogPlusOptions(blnRead As Boolean, varInsertSpace, varInsertBracketsForBibl, varInsertBracketsForEq)
  Static V1, V2, V3
  If IsEmpty(V1) Then V1 = True
  If IsEmpty(V2) Then V2 = True
  If IsEmpty(V3) Then V3 = True
  If blnRead Then
    varInsertSpace = V1
    varInsertBracketsForBibl = V2
    varInsertBracketsForEq = V3
  Else
    V1 = varInsertSpace
    V2 = varInsertBracketsForBibl
    V3 = varInsertBracketsForEq
  End If
End Sub
Sub MemoryRefDialogTOC(blnRead As Boolean, varTOC)
  Static V1
  If IsEmpty(V1) Then V1 = False
  If blnRead Then
    varTOC = V1
  Else
    V1 = varTOC
  End If
End Sub
Sub MemoryRefDialogTab(blnRead As Boolean, varMultiPageIndex)
  Static V1
  If IsEmpty(V1) Then V1 = 0
  If blnRead Then
    varMultiPageIndex = V1
  Else
    V1 = varMultiPageIndex
  End If
End Sub
Sub MemoryRefDialogOptionsHP(blnRead As Boolean, _
      varOptHeadingOnlyNumber, varOptHeadingPageNumber, varOptHeadingPosition, _
      varOptHeadingContentText, varOptHeadingNumberNoContext, varOptHeadingNumberFullContext, _
      varOptNumberedItemOnlyNumber, varOptNumberedItemPageNumber, varOptNumberedItemPosition, _
      varOptNumberedItemContentText, varOptNumberedItemNumberNoContext, varOptNumberedItemNumberFullContext)
Static V1, V2, V3, V4, V5, V6, V7, V8, V9, V10, V11, V12
  If IsEmpty(V1) Then
    V1 = True
    V2 = False
    V3 = False
    V4 = False
    V5 = False
    V6 = False
    V7 = True
    V8 = False
    V9 = False
    V10 = False
    V11 = False
    V12 = False
  End If
  If blnRead Then
    varOptHeadingOnlyNumber = V1
    varOptHeadingPageNumber = V2
    varOptHeadingPosition = V3
    varOptHeadingContentText = V4
    varOptHeadingNumberNoContext = V5
    varOptHeadingNumberFullContext = V6
    varOptNumberedItemOnlyNumber = V7
    varOptNumberedItemPageNumber = V8
    varOptNumberedItemPosition = V9
    varOptNumberedItemContentText = V10
    varOptNumberedItemNumberNoContext = V11
    varOptNumberedItemNumberFullContext = V12
  Else
    V1 = varOptHeadingOnlyNumber
    V2 = varOptHeadingPageNumber
    V3 = varOptHeadingPosition
    V4 = varOptHeadingContentText
    V5 = varOptHeadingNumberNoContext
    V6 = varOptHeadingNumberFullContext
    V7 = varOptNumberedItemOnlyNumber
    V8 = varOptNumberedItemPageNumber
    V9 = varOptNumberedItemPosition
    V10 = varOptNumberedItemContentText
    V11 = varOptNumberedItemNumberNoContext
    V12 = varOptNumberedItemNumberFullContext
  End If
End Sub
Sub MemoryLevelHeading(blnRead As Boolean, Level)
Static V1
  If IsEmpty(V1) Then V1 = 9
  If blnRead Then
    Level = V1
  Else
    V1 = Level
  End If
End Sub
Sub MemoryLevelNumberedItem(blnRead As Boolean, Level)
Static V1
  If IsEmpty(V1) Then V1 = 9
  If blnRead Then
    Level = V1
  Else
    V1 = Level
  End If
End Sub
Sub MemoryRefItemsHeading(blnRead As Boolean, m_Items)
Static V1
  If blnRead Then
    m_Items = V1
  Else
    V1 = m_Items
  End If
End Sub
Sub MemoryRefItemsNumberedItem(blnRead As Boolean, m_Items)
Static V1
  If blnRead Then
    m_Items = V1
  Else
    V1 = m_Items
  End If
End Sub
Sub MemoryRefItemsLiterature(blnRead As Boolean, m_Items)
Static V1
  If blnRead Then
    m_Items = V1
  Else
    V1 = m_Items
  End If
End Sub
Sub MemoryPartFTE(blnRead As Boolean, sPart)
Static V1
  If IsEmpty(V1) Then
    If fncFunctions Then V1 = "All" Else V1 = "NoAlt"
  End If
  If blnRead Then
    sPart = V1
  Else
    V1 = sPart
  End If
End Sub
Sub MemoryRefDialogOptionsBookmark(blnRead As Boolean, _
      varOptBookmarkOnlyNumber, varOptBookmarkPageNumber, varOptBookmarkPosition, _
      varOptBookmarkContentText, varOptBookmarkNumberNoContext, varOptBookmarkNumberFullContext)
Static V1, V2, V3, V4, V5, V6
  If IsEmpty(V1) Then
    V1 = False
    V2 = False
    V3 = False
    V4 = True
    V5 = False
    V6 = False
  End If
  If blnRead Then
    varOptBookmarkOnlyNumber = V1
    varOptBookmarkPageNumber = V2
    varOptBookmarkPosition = V3
    varOptBookmarkContentText = V4
    varOptBookmarkNumberNoContext = V5
    varOptBookmarkNumberFullContext = V6
  Else
    V1 = varOptBookmarkOnlyNumber
    V2 = varOptBookmarkPageNumber
    V3 = varOptBookmarkPosition
    V4 = varOptBookmarkContentText
    V5 = varOptBookmarkNumberNoContext
    V6 = varOptBookmarkNumberFullContext
  End If
End Sub
Sub MemoryRefDialogOptionsBibl(blnRead As Boolean, _
     varOptLiteratureOnlyNumber, varOptLiteraturePageNumber, varOptLiteraturePosition, _
     varOptLiteratureEntireCaption, varOptLiteratureOnlyLabelAndNumber, varOptLiteratureOnlyCaptionText)
Static V1, V2, V3, V4, V5, V6
  If IsEmpty(V1) Then
    V1 = True
    V2 = False
    V3 = False
    V4 = False
    V5 = False
    V6 = False
  End If
  If blnRead Then
    varOptLiteratureOnlyNumber = V1
    varOptLiteraturePageNumber = V2
    varOptLiteraturePosition = V3
    varOptLiteratureEntireCaption = V4
    varOptLiteratureOnlyLabelAndNumber = V5
    varOptLiteratureOnlyCaptionText = V6
  Else
    V1 = varOptLiteratureOnlyNumber
    V2 = varOptLiteraturePageNumber
    V3 = varOptLiteraturePosition
    V4 = varOptLiteratureEntireCaption
    V5 = varOptLiteratureOnlyLabelAndNumber
    V6 = varOptLiteratureOnlyCaptionText
  End If
End Sub
Sub MemoryRefDialogOptionsFTE(blnRead As Boolean, _
     varOptFigureOnlyNumber, varOptFigurePageNumber, varOptFigurePosition, _
     varOptFigureEntireCaption, varOptFigureOnlyLabelAndNumber, varOptFigureOnlyCaptionText, _
     varOptTableOnlyNumber, varOptTablePageNumber, varOptTablePosition, _
     varOptTableEntireCaption, varOptTableOnlyLabelAndNumber, varOptTableOnlyCaptionText, _
     varOptEquationOnlyNumber, varOptEquationPageNumber, varOptEquationPosition, _
     varOptEquationEntireCaption, varOptEquationOnlyLabelAndNumber, varOptEquationOnlyCaptionText)
Static V1, V2, V3, V4, V5, V6, V7, V8, V9, V10, V11, V12, V13, V14, V15, V16, V17, V18
  If IsEmpty(V1) Then
    V1 = True
    V2 = False
    V3 = False
    V4 = False
    V5 = False
    V6 = False
    V7 = True
    V8 = False
    V9 = False
    V10 = False
    V11 = False
    V12 = False
    V13 = True
    V14 = False
    V15 = False
    V16 = False
    V17 = False
    V18 = False
  End If
  If blnRead Then
    varOptFigureOnlyNumber = V1
    varOptFigurePageNumber = V2
    varOptFigurePosition = V3
    varOptFigureEntireCaption = V4
    varOptFigureOnlyLabelAndNumber = V5
    varOptFigureOnlyCaptionText = V6
    varOptTableOnlyNumber = V7
    varOptTablePageNumber = V8
    varOptTablePosition = V9
    varOptTableEntireCaption = V10
    varOptTableOnlyLabelAndNumber = V11
    varOptTableOnlyCaptionText = V12
    varOptEquationOnlyNumber = V13
    varOptEquationPageNumber = V14
    varOptEquationPosition = V15
    varOptEquationEntireCaption = V16
    varOptEquationOnlyLabelAndNumber = V17
    varOptEquationOnlyCaptionText = V18
  Else
    V1 = varOptFigureOnlyNumber
    V2 = varOptFigurePageNumber
    V3 = varOptFigurePosition
    V4 = varOptFigureEntireCaption
    V5 = varOptFigureOnlyLabelAndNumber
    V6 = varOptFigureOnlyCaptionText
    V7 = varOptTableOnlyNumber
    V8 = varOptTablePageNumber
    V9 = varOptTablePosition
    V10 = varOptTableEntireCaption
    V11 = varOptTableOnlyLabelAndNumber
    V12 = varOptTableOnlyCaptionText
    V13 = varOptEquationOnlyNumber
    V14 = varOptEquationPageNumber
    V15 = varOptEquationPosition
    V16 = varOptEquationEntireCaption
    V17 = varOptEquationOnlyLabelAndNumber
    V18 = varOptEquationOnlyCaptionText
  End If
End Sub
Function AllowToInsertRef(Optional ByRef x1) As Boolean
  Static V1
  If IsEmpty(V1) Then V1 = False
  If Not (IsMissing(x1)) Then V1 = x1
  AllowToInsertRef = V1
End Function
Sub CheckTextBeforeRefFT(sFT As String)
  Dim rngI As Range
  Set rngI = Selection.Range
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Dim lngEnd As Long
  lngEnd = Selection.Range.Start
  Dim rngB As Range
  On Error Resume Next
  Set rngB = ActiveDocument.Range(lngEnd - 9, lngEnd)
  If Err.Number <> 0 Then
    rngI.Select
    Exit Sub
  End If
  On Error GoTo 0
  Dim A() As String
  Select Case sFT
    Case "Figure"
      ReDim A(3)
      A(1) = "рис"
      A(2) = "fig"
      A(3) = "фиг"
    Case "Table"
      ReDim A(2)
      A(1) = "табл"
      A(2) = "tabl"
    Case Else
      rngI.Select
      Exit Sub
  End Select
  Dim blnError As Boolean
  Dim k As Integer
  For k = 1 To UBound(A)
    With rngB.Find
      .ClearFormatting
      .Text = A(k)
      .Forward = False
      .Wrap = wdFindStop
    End With
    If rngB.Find.Execute Then
      blnError = True
      Exit For
    End If
  Next k
  rngI.Select
  If blnError = True Then
    Selection.TypeText "?"
    Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Selection.Range.HighlightColorIndex = wdRed
    Selection.MoveRight Unit:=wdCharacter, Count:=1
  End If
End Sub
Sub DefineMatrixWordBeforeRefH(iMode As Integer, A0, Ar, A, A3)
  A0(1, 1) = "Раздел"
  A0(2, 1) = "Подраздел"
  A0(3, 1) = "Пункт"
  A0(4, 1) = "Подпункт"
  A0(5, 1) = "Приложени"
  A0(6, 1) = "П"
  A0(1, 2) = "раздел"
  A0(2, 2) = "подраздел"
  A0(3, 2) = "пункт"
  A0(4, 2) = "подпункт"
  A0(5, 2) = "приложени"
  A0(6, 2) = "п"
  Ar(1, -1) = "Раздел"
  Ar(2, -1) = "Подраздел"
  Ar(3, -1) = "Пункт"
  Ar(4, -1) = "Подпункт"
  Ar(5, -1) = "Приложение"
  Ar(1, 1) = "Разделы"
  Ar(2, 1) = "Подразделы"
  Ar(3, 1) = "Пункты"
  Ar(4, 1) = "Подпункты"
  Ar(5, 1) = "Приложения"
  Dim iLevel As Integer
  Dim iVar As Integer
  Select Case iMode
    Case 0
      iVar = 1
      A3(iVar) = "в"
      iLevel = 1
      A(iLevel, -1, iVar) = "разделе"
      A(iLevel, 0, iVar) = "раздел?"
      A(iLevel, 1, iVar) = "разделах"
      iLevel = 2
      A(iLevel, -1, iVar) = "подразделе"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделах"
      iLevel = 3
      A(iLevel, -1, iVar) = "пункте"
      A(iLevel, 0, iVar) = "пункт?"
      A(iLevel, 1, iVar) = "пунктах"
      iLevel = 4
      A(iLevel, -1, iVar) = "подпункте"
      A(iLevel, 0, iVar) = "подпункт?"
      A(iLevel, 1, iVar) = "подпунктах"
      iLevel = 5
      A(iLevel, -1, iVar) = "приложении"
      A(iLevel, 0, iVar) = "приложени?"
      A(iLevel, 1, iVar) = "приложениях"
      iVar = 2
      A3(iVar) = "см."
      iLevel = 1
      A(iLevel, -1, iVar) = "раздел"
      A(iLevel, 0, iVar) = "раздел?"
      A(iLevel, 1, iVar) = "разделы"
      iLevel = 2
      A(iLevel, -1, iVar) = "подраздел"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделы"
      iLevel = 3
      A(iLevel, -1, iVar) = "пункт"
      A(iLevel, 0, iVar) = "пункт?"
      A(iLevel, 1, iVar) = "пункты"
      iLevel = 4
      A(iLevel, -1, iVar) = "подпункт"
      A(iLevel, 0, iVar) = "подпункт?"
      A(iLevel, 1, iVar) = "подпункты"
      iLevel = 5
      A(iLevel, -1, iVar) = "приложение"
      A(iLevel, 0, iVar) = "приложени?"
      A(iLevel, 1, iVar) = "приложения"
      iVar = 3
      A3(iVar) = "соответствии с"
      iLevel = 1
      A(iLevel, -1, iVar) = "разделом"
      A(iLevel, 0, iVar) = "раздел?"
      A(iLevel, 1, iVar) = "разделами"
      iLevel = 2
      A(iLevel, -1, iVar) = "подразделом"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделами"
      iLevel = 3
      A(iLevel, -1, iVar) = "пунктом"
      A(iLevel, 0, iVar) = "пункт?"
      A(iLevel, 1, iVar) = "пунктами"
      iLevel = 4
      A(iLevel, -1, iVar) = "подпунктом"
      A(iLevel, 0, iVar) = "подпункт?"
      A(iLevel, 1, iVar) = "подпунктами"
      iLevel = 5
      A(iLevel, -1, iVar) = "приложением"
      A(iLevel, 0, iVar) = "приложени?"
      A(iLevel, 1, iVar) = "приложениями"
      iVar = 4
      A3(iVar) = "согласно"
      iLevel = 1
      A(iLevel, -1, iVar) = "разделу"
      A(iLevel, 0, iVar) = "раздел?"
      A(iLevel, 1, iVar) = "разделам"
      iLevel = 2
      A(iLevel, -1, iVar) = "подразделу"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделам"
      iLevel = 3
      A(iLevel, -1, iVar) = "пункту"
      A(iLevel, 0, iVar) = "пункт?"
      A(iLevel, 1, iVar) = "пунктам"
      iLevel = 4
      A(iLevel, -1, iVar) = "подпункту"
      A(iLevel, 0, iVar) = "подпункт?"
      A(iLevel, 1, iVar) = "подпунктам"
      iLevel = 5
      A(iLevel, -1, iVar) = "приложению"
      A(iLevel, 0, iVar) = "приложени?"
      A(iLevel, 1, iVar) = "приложениям"
      iVar = 5
      A3(iVar) = "из"
      iLevel = 1
      A(iLevel, -1, iVar) = "раздела"
      A(iLevel, 0, iVar) = "раздел?"
      A(iLevel, 1, iVar) = "разделов"
      iLevel = 2
      A(iLevel, -1, iVar) = "подраздела"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделов"
      iLevel = 3
      A(iLevel, -1, iVar) = "пункта"
      A(iLevel, 0, iVar) = "пункт?"
      A(iLevel, 1, iVar) = "пунктов"
      iLevel = 4
      A(iLevel, -1, iVar) = "подпункта"
      A(iLevel, 0, iVar) = "подпункт?"
      A(iLevel, 1, iVar) = "подпунктов"
      iLevel = 5
      A(iLevel, -1, iVar) = "приложения"
      A(iLevel, 0, iVar) = "приложени?"
      A(iLevel, 1, iVar) = "приложений"
    Case 1
      iVar = 1
      A3(iVar) = "в"
      iLevel = 1
      A(iLevel, -1, iVar) = "разделе"
      A(iLevel, 0, iVar) = "раздел?"
      A(iLevel, 1, iVar) = "разделах"
      iLevel = 2
      A(iLevel, -1, iVar) = "подразделе"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделах?"
      iLevel = 3
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 4
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 5
      A(iLevel, -1, iVar) = "приложении"
      A(iLevel, 0, iVar) = "приложении?"
      A(iLevel, 1, iVar) = "приложениях"
      iVar = 2
      A3(iVar) = "см."
      iLevel = 1
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 2
      A(iLevel, -1, iVar) = "подраздел"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделы"
      iLevel = 3
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 4
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 5
      A(iLevel, -1, iVar) = "приложение"
      A(iLevel, 0, iVar) = "приложение?"
      A(iLevel, 1, iVar) = "приложения"
      iVar = 3
      A3(iVar) = "соответствии с"
      iLevel = 1
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 2
      A(iLevel, -1, iVar) = "подразделом"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделах"
      iLevel = 3
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 4
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 5
      A(iLevel, -1, iVar) = "приложением"
      A(iLevel, 0, iVar) = "приложением?"
      A(iLevel, 1, iVar) = "приложениями"
      iVar = 4
      A3(iVar) = "согласно"
      iLevel = 1
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п."
      A(iLevel, 1, iVar) = "п."
      iLevel = 2
      A(iLevel, -1, iVar) = "подразделу"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделам"
      iLevel = 3
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 4
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 5
      A(iLevel, -1, iVar) = "приложению"
      A(iLevel, 0, iVar) = "приложению?"
      A(iLevel, 1, iVar) = "приложениям"
      iVar = 5
      A3(iVar) = "из"
      iLevel = 1
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 2
      A(iLevel, -1, iVar) = "подраздела"
      A(iLevel, 0, iVar) = "подраздел?"
      A(iLevel, 1, iVar) = "подразделов"
      iLevel = 3
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 4
      A(iLevel, -1, iVar) = "п."
      A(iLevel, 0, iVar) = "п.?"
      A(iLevel, 1, iVar) = "пп."
      iLevel = 5
      A(iLevel, -1, iVar) = "приложения"
      A(iLevel, 0, iVar) = "приложени?"
      A(iLevel, 1, iVar) = "приложений"
  End Select
End Sub
Sub AddDeleteTextBeforeHeadingRef(iMode As Integer, blnDelete As Boolean, Optional blnAddForLevelOne As Boolean)
  Dim A0(1 To 6, 1 To 2) As String
  Dim Ar(1 To 5, -1 To 1) As String
  Dim A(1 To 5, -1 To 1, 1 To 5) As String
  Dim A3(1 To 5) As String
  Call DefineMatrixWordBeforeRefH(iMode, A0, Ar, A, A3)
  If Selection.Range.End - Selection.Range.Start < 2 Then
    Selection.WholeStory
  End If
  Application.ScreenUpdating = False
  Dim rngS As Range
  Set rngS = Selection.Range
  Dim rngF As Range
  Dim sFieldCode As String
  Dim iFieldLength As Integer
  Dim F As Field
  Dim sResult As String
  Dim iLevel As Integer
  Dim i As Integer
  Dim j As Integer
  Dim k As Integer
  Dim iLen As Integer
  Dim iLenPlus As Integer
  Dim s As String
  Dim iPlural As Integer
  Dim blnResume1 As Boolean
  Dim sBookmark As String
  Dim blnSaveLevelOne As Boolean
  For Each F In rngS.Fields
    If F.Type = wdFieldRef Then
      If F.Code Like "*_Ref* \n \h \t *" Then
        sResult = F.result
        iLevel = fncGetHeadingLevel(sResult)
        If (iLevel = 1 Or iLevel = -1) _
        And blnAddForLevelOne = True Then
          blnSaveLevelOne = True
        Else
          blnSaveLevelOne = False
        End If
        Select Case iLevel
          Case 5: iLevel = 3
          Case -1: iLevel = 5
          Case -2: iLevel = 1
          Case -3: iLevel = 2
          Case -4: iLevel = 3
          Case -5: iLevel = 4
        End Select
        If iLevel = 2 _
        Or iLevel = 3 Then
          sBookmark = fncGetBookmark(F.Code)
          Set rngF = ActiveDocument.Bookmarks(sBookmark).Range
          Debug.Print rngF.ParagraphStyle
          Call DefinePrefixPostfix
          If VBA.Left(rngF.ParagraphStyle, Len(g_strPrefixParagraphStyle)) = g_strPrefixParagraphStyle Then
            Select Case iLevel
              Case 2: iLevel = 3
              Case 3: iLevel = 4
            End Select
          End If
        End If
        Select Case iLevel
          Case 1, 2, 3, 4, 5
            Set rngF = ActiveDocument.Range(F.result.Start, F.result.End)
            sFieldCode = F.Code
            iFieldLength = Len(sFieldCode)
            If blnDelete = False _
            Or blnSaveLevelOne = True Then
              iPlural = -1
              If F.result.End + 1 + 4 > ActiveDocument.Range.End Then
                Set rngF = ActiveDocument.Range(F.result.End + 1, ActiveDocument.Range.End)
              Else
                Set rngF = ActiveDocument.Range(F.result.End + 1, F.result.End + 1 + 4)
              End If
              If rngF.Fields.Count > 0 Then
                If rngF.Fields(1).Type = wdFieldRef Then
                  iPlural = 1
                End If
              End If
              blnResume1 = True
              For j = 1 To 2
                For i = 1 To UBound(A0, 1)
                  Select Case i
                    Case 1: k = 2
                    Case 2: k = 1
                    Case 3: k = 4
                    Case 4: k = 3
                    Case 5: k = 5
                    Case 6: k = 6
                  End Select
                  iLen = Len(A0(k, j))
                    iLenPlus = iLen + 2 + 2
                  Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3 - iLenPlus, F.result.Start - iFieldLength - 3)
                  If rngF.Tables.Count = 1 Then
                    If ActiveDocument.Range(rngF.End, rngF.End).Tables.Count = 0 Then
                      Set rngF = ActiveDocument.Range(rngF.Tables(1).Range.End, rngF.End)
                    ElseIf ActiveDocument.Range(rngF.Start, rngF.Start).Tables.Count = 1 _
                    And ActiveDocument.Range(rngF.End, rngF.End).Tables.Count = 1 Then
                      If rngF.Cells.Count > 1 Then
                         Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3, F.result.Start - iFieldLength - 3)
                         Set rngF = ActiveDocument.Range(rngF.Cells(1).Range.Start, F.result.Start - iFieldLength - 3)
                      End If
                    ElseIf ActiveDocument.Range(rngF.Start, rngF.Start).Tables.Count = 0 Then
                      Set rngF = ActiveDocument.Range(rngF.Tables(1).Range.Start, rngF.End)
                      If rngF.Cells.Count > 1 Then
                        Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3, F.result.Start - iFieldLength - 3)
                        Set rngF = ActiveDocument.Range(rngF.Cells(1).Range.Start, F.result.Start - iFieldLength - 3)
                      End If
                    End If
                  End If
                  With rngF.Find
                    .ClearFormatting
                    .Text = A0(k, j)
                    .MatchCase = True
                  End With
                  s = rngF.Text
                  s = Replace(s, VBA.Chr(13), "")
                  If rngF.Find.Execute _
                  And s = rngF.Text Then 'если найдено, то
                    If k < 5 _
                    And iLevel < 5 Then
                      If rngF.Text <> A0(iLevel, j) Then
                        rngF.Delete
                        rngF.InsertAfter A0(iLevel, j)
                      End If
                      blnResume1 = False
                    ElseIf j = 1 Then
                      Set rngF = ActiveDocument.Range(rngF.Start, F.result.Start - iFieldLength - 3)
                      With rngF.Find
                        If rngF.End - rngF.Start > 1 Then
                          .ClearFormatting
                          .Text = "?"
                          .Replacement.Text = ""
                          .MatchWildcards = True
                          .Execute Replace:=wdReplaceAll
                        Else
                          rngF.Delete
                        End If
                      End With
                      If j = 1 Then
                        rngF.InsertAfter Ar(iLevel, iPlural) & VBA.ChrW(160)
                      End If
                      blnResume1 = False
                    ElseIf j = 2 Then
                      Set rngF = ActiveDocument.Range(rngF.Start, F.result.Start - iFieldLength - 3)
                      With rngF.Find
                        If rngF.End - rngF.Start > 1 Then
                          .ClearFormatting
                          .Text = "?"
                          .Replacement.Text = ""
                          .MatchWildcards = True
                          .Execute Replace:=wdReplaceAll
                        Else
                          rngF.Delete
                        End If
                      End With
                      blnResume1 = True
                    End If
                    Exit For
                  End If
                Next i
                If blnResume1 = False Then
                  Exit For
                End If
              Next j
              If blnResume1 Then
                For k = 1 To UBound(A3)
                  iLen = Len(A3(k))
                  iLenPlus = iLen + 2
                  Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3 - iLenPlus, F.result.Start - iFieldLength - 3)
                  s = rngF.Text
                  s = Replace(s, VBA.ChrW(160), " ")
                  s = VBA.RTrim(s)
                  s = VBA.Right(s, iLen)
                  s = VBA.LCase(s)
                  If s = A3(k) Then
                    Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3, F.result.Start - iFieldLength - 3)
                    rngF.InsertAfter A(iLevel, iPlural, k) & VBA.ChrW(160)
                    Exit For
                  End If
                Next k
              End If
            ElseIf blnDelete = True Then
              For i = 1 To UBound(A0, 1)
                Select Case i
                  Case 1: k = 2
                  Case 2: k = 1
                  Case 3: k = 4
                  Case 4: k = 3
                  Case 5: k = 5
                  Case 6: k = 6
                End Select
                iLen = Len(A0(k, 1))
                iLenPlus = iLen + 2 + 2
                Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3 - iLenPlus, F.result.Start - iFieldLength - 3)
                If rngF.Tables.Count = 1 Then
                  If ActiveDocument.Range(rngF.End, rngF.End).Tables.Count = 0 Then
                    Set rngF = ActiveDocument.Range(rngF.Tables(1).Range.End, rngF.End)
                  ElseIf ActiveDocument.Range(rngF.Start, rngF.Start).Tables.Count = 1 _
                  And ActiveDocument.Range(rngF.End, rngF.End).Tables.Count = 1 Then
                    If rngF.Cells.Count > 1 Then
                       Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3, F.result.Start - iFieldLength - 3)
                       Set rngF = ActiveDocument.Range(rngF.Cells(1).Range.Start, F.result.Start - iFieldLength - 3)
                    End If
                  ElseIf ActiveDocument.Range(rngF.Start, rngF.Start).Tables.Count = 0 Then
                    Set rngF = ActiveDocument.Range(rngF.Tables(1).Range.Start, rngF.End)
                    If rngF.Cells.Count > 1 Then
                      Set rngF = ActiveDocument.Range(F.result.Start - iFieldLength - 3, F.result.Start - iFieldLength - 3)
                      Set rngF = ActiveDocument.Range(rngF.Cells(1).Range.Start, F.result.Start - iFieldLength - 3)
                    End If
                  End If
                End If
                Debug.Print rngF.Text
                With rngF.Find
                  .ClearFormatting
                  .Text = A0(k, 2)
                  .MatchCase = True
                End With
                If rngF.Find.Execute Then
                  Set rngF = ActiveDocument.Range(rngF.Start, F.result.Start - iFieldLength - 3)
                  With rngF.Find
                    If rngF.End - rngF.Start > 1 Then
                      .ClearFormatting
                      .Text = "?"
                      .Replacement.Text = ""
                      .MatchWildcards = True
                      .Execute Replace:=wdReplaceAll
                    Else
                      rngF.Delete
                    End If
                  End With
                  Exit For
                End If
              Next i
            End If
        End Select
      End If
    End If
  Next
End Sub
Sub TestRightRange()
  Dim rngF As Range
  Set rngF = Selection.Range
  Set rngF = ActiveDocument.Range(rngF.Start, rngF.Start + 4)
  Debug.Print rngF.Text
  Debug.Print rngF.Fields.Count
  If rngF.Fields.Count > 1 Then
    If rngF.Fields(1).Type = wdFieldRef Then
    End If
  End If
End Sub
Sub TestRangeInTable()
  Dim rngF As Range
  Set rngF = Selection.Range
  Debug.Print "Количество таблиц в rngF: " & rngF.Tables.Count
  Debug.Print "в конце: " & ActiveDocument.Range(rngF.Start, rngF.Start).Tables.Count
  Debug.Print "в конце: " & ActiveDocument.Range(rngF.End, rngF.End).Tables.Count
  Debug.Print rngF.Cells.Count
End Sub
Sub fncGetHeadingLevel_test()
  Dim sResult As String
  sResult = "А)"
  sResult = "А.1"
  sResult = "А.1.1.1.1"
  Debug.Print fncGetHeadingLevel(sResult)
End Sub
Function fncGetHeadingLevel(sResult As String) As Integer
  Dim k As Integer
  Dim iLevel As Integer
  iLevel = 0
  If VBA.Left(sResult, 1) Like "#" _
  And InStr(sResult, ")") = 0 Then
    iLevel = 1
    For k = 1 To Len(sResult)
      If VBA.Mid(sResult, k, 1) = "." Then
        iLevel = iLevel + 1
      End If
    Next k
  ElseIf VBA.Left(sResult, 1) Like "[А-ЯA-Z]" _
  And InStr(sResult, ")") = 0 Then
    iLevel = -1
    For k = 1 To Len(sResult)
      If VBA.Mid(sResult, k, 1) = "." Then
        iLevel = iLevel - 1
      End If
    Next k
  ElseIf VBA.Left(sResult, 1) Like "[а-яa-z]" _
  And VBA.Mid(sResult, 2, 1) = ")" Then
    iLevel = 7
  ElseIf VBA.Left(sResult, 1) Like "#" _
  And InStr(sResult, ")") > 0 Then
    iLevel = 8
  End If
  fncGetHeadingLevel = iLevel
End Function
Sub TestDoLoop()
  Dim k As Integer
  Do While k < 10
    k = k + 1
  Loop
  Debug.Print k
End Sub
Sub TestCodeText()
  Debug.Print Selection.Fields(1).Code
End Sub
Sub TestChangeFieldCode()
  Dim s As String
  s = Selection.Fields(1).Code
  Debug.Print s
  Selection.Fields(1).Code.Text = "dafda"
  Debug.Print Selection.Fields(1).Code
End Sub
Sub TestRnd()
  Debug.Print Round(Rnd * 999999999)
End Sub
Sub AddPrefixToBookmarks(sPrefix As String)
  If Len(sPrefix) > 27 Then
    MsgBox "Длина префикса не должна превышать 27 символов!" _
      & vbCrLf & "Потому что максимальная длина закладки 40 символов." _
      & vbCrLf & "А обычная закладка имеет 13 символов (типа _Ref123456789)."
    Exit Sub
  End If
  Dim blnHiddenBookmarksWereShowed
  If ActiveDocument.Bookmarks.ShowHidden = True Then
    blnHiddenBookmarksWereShowed = True
  End If
  ActiveDocument.Bookmarks.ShowHidden = False
  ActiveDocument.Bookmarks.ShowHidden = True
  Dim A() As String
  A = ActiveDocument.GetCrossReferenceItems(wdRefTypeBookmark)
  Dim lngN As Long
  lngN = UBound(A)
  If lngN = 0 Then
    MsgBox "Перекрестных ссылок нет в документе!"
    ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
    Exit Sub
  End If
  Dim B() As String
  ReDim B(1 To lngN)
  Dim k As Long
  For k = 1 To lngN
    B(k) = fncGetNewBookmark(sPrefix, A(k))
    If B(k) <> "" _
    And B(k) <> A(k) Then 'второе условие важно, т.к. иначе нужная старая закладка будет удалена
      With ActiveDocument
        If ActiveDocument.Bookmarks.Exists(B(k)) Then
          ActiveDocument.Bookmarks(B(k)).Delete
        End If
        .Bookmarks.Add Range:=.Bookmarks(A(k)).Range, Name:=B(k)
        .Bookmarks(A(k)).Delete
      End With
    End If
  Next k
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
          If .Type = wdFieldRef _
          Or .Type = wdFieldPageRef _
          Or .Type = wdFieldHyperlink Then
            sFieldCode = .Code.Text
            sBookmark = fncGetBookmark(sFieldCode)
            For k = 1 To lngN
              If B(k) <> "" Then
                If sBookmark = A(k) Then
                  .Code.Text = Replace(sFieldCode, A(k), B(k))
                  .Update
                  Exit For
                End If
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
                  If .Type = wdFieldRef _
                  Or .Type = wdFieldPageRef _
                  Or .Type = wdFieldHyperlink Then
                    sFieldCode = .Code.Text
                    sBookmark = fncGetBookmark(sFieldCode)
                    For k = 1 To lngN
                      If B(k) <> "" Then
                        If sBookmark = A(k) Then
                          .Code.Text = Replace(sFieldCode, A(k), B(k))
                          .Update
                          Exit For
                        End If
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
  ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
End Sub
Sub fncGetNewBookmark_test()
  Dim sPrefix As String
  sPrefix = "_rss"
  sPrefix = ""
  Dim sOld As String
  sOld = "_Ref196402814"
  sOld = "_Bwt3p2p3_Ref196402814"
  Dim sNew As String
  sNew = fncGetNewBookmark(sPrefix, sOld)
  Debug.Print sNew
End Sub
Function fncGetNewBookmark(sPrefix As String, Optional sOldBookmark As String) As String
  If sOldBookmark = "" Then
    sOldBookmark = "_Ref123456789"
  End If
  Dim i As Integer
  i = InStr(sOldBookmark, "_Ref")
  Dim sNew As String
  If i > 0 Then
    If i = 1 Then
      sNew = sPrefix & sOldBookmark
    Else
      sNew = Replace(sOldBookmark, VBA.Left(sOldBookmark, i - 1), sPrefix)
    End If
    If Len(sNew) > 40 Then
      sNew = VBA.Left(sNew, 40)
    End If
    If ActiveDocument.Bookmarks.Exists(sNew) = True Then
      i = InStr(sNew, "_Ref")
      Dim sTmp As String
      sTmp = VBA.Left(sNew, i + 3)
      Do
        sNew = Round(Rnd * 999999999)
        If Len(sNew) = 9 Then
          sNew = sTmp & sNew
          If Len(sNew) > 40 Then
            sNew = VBA.Left(sNew, 40)
          End If
          If ActiveDocument.Bookmarks.Exists(sNew) = False Then
            Exit Do
          End If
        End If
      Loop
    End If
  End If
  fncGetNewBookmark = sNew
End Function
Function fncGetBookmark(ByVal sFieldCode As String) As String
  Dim i As Integer
  If InStr(sFieldCode, "HYPERLINK \l") > 0 Then
    sFieldCode = Replace(sFieldCode, "HYPERLINK \l """, "")
    sFieldCode = VBA.LTrim(sFieldCode)
    i = InStr(sFieldCode, """")
  Else
    sFieldCode = Replace(sFieldCode, "PAGEREF", "")
    sFieldCode = Replace(sFieldCode, "REF", "")
    sFieldCode = VBA.LTrim(sFieldCode)
    i = InStr(sFieldCode, " ")
  End If
  sFieldCode = VBA.Left(sFieldCode, i - 1)
  fncGetBookmark = sFieldCode
End Function
Sub ProcessFTERefBookmark( _
  blnHideLabel As Boolean, _
  strFTE As String, _
  blnNewBookmark As Boolean, _
  vInitialFontSize, _
  vInitialFontName)
  Dim sPrefix As String
  Call DefineWordVariable(True, wv_BookmarkPrefix, g_sDefaultBookmarkPrefix, sPrefix)
  If Len(sPrefix) > 27 Then
    MsgBox "Длина префикса не должна превышать 27 символов!" _
      & vbCrLf & "Потому что максимальная длина закладки 40 символов." _
      & vbCrLf & "А обычная закладка имеет 13 символов (типа _Ref123456789)."
    Exit Sub
  End If
  Dim blnAutoPrefix As Variant
  Call DefineWordVariable(True, wv_BookmarkAutoPrefix, g_blnDefaultBookmarkAutoPrefix, blnAutoPrefix)
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Dim sFieldCode As String
  sFieldCode = Selection.Fields(1).Code.Text
  Dim sB1 As String
  sB1 = fncGetBookmark(sFieldCode)
  Dim rngR As Range
  Set rngR = ActiveDocument.Bookmarks(sB1).Range
  If blnHideLabel = True Then
    Dim iFieldLength As Integer
    Dim F As Field
    Dim lngStart As Long
    Dim lngEnd As Long
    For Each F In rngR.Fields
      If F.Type = wdFieldSequence Then
        iFieldLength = Len(F.Code)
        lngStart = F.result.Start - iFieldLength - 2
        lngEnd = F.result.End + 1
        Exit For
      End If
    Next F
    For Each F In rngR.Fields
      If F.Type = wdFieldStyleRef Then
        iFieldLength = Len(F.Code)
        lngStart = F.result.Start - iFieldLength - 2
        Exit For
      End If
    Next F
    Set rngR = ActiveDocument.Range(lngStart, lngEnd)
  End If
  Dim Bkm As Bookmark
  Dim sBookmark As String
  sBookmark = ""
  For Each Bkm In rngR.Bookmarks
    If Bkm.Range.Start = rngR.Start _
    And Bkm.Range.End = rngR.End Then
      If Bkm.Name Like "*_Ref*" Then
        sBookmark = Bkm.Name
        Exit For
      End If
    End If
  Next Bkm
  Dim sBNew As String
  If (blnNewBookmark And sBookmark = sB1) _
  Or sBookmark = "" Then
    If blnAutoPrefix Then
      sBNew = fncGetNewBookmark(sPrefix, sB1)
    Else
      sBNew = fncGetNewBookmark("", sB1)
    End If
    sFieldCode = Replace(sFieldCode, sB1, sBNew)
    Selection.Fields(1).Code.Text = sFieldCode
    If ActiveDocument.Bookmarks.Exists(sBNew) Then
      ActiveDocument.Bookmarks(sBNew).Delete
    End If
    ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBNew
  End If
  If sBookmark <> "" _
  And sBookmark <> sB1 Then
    sFieldCode = Replace(sFieldCode, sB1, sBookmark)
    Selection.Fields(1).Code.Text = sFieldCode
  End If
  If blnNewBookmark = True Then
    If sBNew <> sB1 Then
      ActiveDocument.Bookmarks(sB1).Delete
    End If
  End If
  If Not sFieldCode Like "* MERGEFORMAT*" Then
    sFieldCode = sFieldCode & " \* MERGEFORMAT "
    Selection.Fields(1).Code.Text = sFieldCode
  End If
  Selection.Fields.Update
  Selection.ClearFormatting
  Dim blnClearRef As Variant
  Call DefineWordVariable(True, wv_ClearRef, g_blnDefaultClearRef, blnClearRef)
  If blnClearRef = False Then
    Selection.Font.Size = vInitialFontSize
    Selection.Font.Name = vInitialFontName
  End If
  Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub
Sub ProcessHeadingRefBookmark1()
  Dim sPrefix As String
  Call DefineWordVariable(True, wv_BookmarkPrefix, g_sDefaultBookmarkPrefix, sPrefix)
  If Len(sPrefix) > 27 Then
    MsgBox "Длина префикса не должна превышать 27 символов!" _
      & vbCrLf & "Потому что максимальная длина закладки 40 символов." _
      & vbCrLf & "А обычная закладка имеет 13 символов (типа _Ref123456789)."
    Exit Sub
  End If
  Dim blnAutoPrefix As Variant
  Call DefineWordVariable(True, wv_BookmarkAutoPrefix, g_blnDefaultBookmarkAutoPrefix, blnAutoPrefix)
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Dim sFieldCode As String
  sFieldCode = Selection.Fields(1).Code.Text
  Dim sB1 As String
  sB1 = fncGetBookmark(sFieldCode)
  Dim rngR As Range
  Set rngR = ActiveDocument.Bookmarks(sB1).Range
Dim sBookmark As String
  Dim Bkm As Bookmark
  sBookmark = ""
  For Each Bkm In rngR.Bookmarks
    If Bkm.Name <> sB1 Then
      If Bkm.Name Like "*_Ref*" Then
        sBookmark = Bkm.Name
        Exit For
      End If
    End If
  Next Bkm
  If sBookmark <> "" Then
    sFieldCode = Replace(sFieldCode, sB1, sBookmark)
    Selection.Fields(1).Code.Text = sFieldCode
    ActiveDocument.Bookmarks(sB1).Delete
    Set rngR = rngR.Paragraphs(1).Range
    Set rngR = ActiveDocument.Range(Start:=rngR.Start, End:=rngR.End - 1)
    If ActiveDocument.Bookmarks.Exists(sBookmark) Then
      ActiveDocument.Bookmarks(sBookmark).Delete
    End If
    ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
  End If
  If sBookmark = "" Then
    If blnAutoPrefix Then
      sBookmark = fncGetNewBookmark(sPrefix, sB1)
      ActiveDocument.Bookmarks(sB1).Delete
      If ActiveDocument.Bookmarks.Exists(sBookmark) Then
        ActiveDocument.Bookmarks(sBookmark).Delete
      End If
      ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
      sFieldCode = Replace(sFieldCode, sB1, sBookmark)
      Selection.Fields(1).Code.Text = sFieldCode
    End If
  End If
  Selection.Collapse wdCollapseEnd
End Sub
Sub TestExtendRange()
  Dim rngR As Range
  Set rngR = Selection.Paragraphs(1).Range
  On Error Resume Next
  Set rngR = ActiveDocument.Range(rngR.Start, rngR.End + 1)
  On Error GoTo 0
  If Err.Number = 0 Then
    Set rngR = ActiveDocument.Range(rngR.Paragraphs(2).Range.Start, rngR.Paragraphs(2).Range.End)
  End If
  rngR.Select
End Sub
Sub ProcessHeadingRefBookmark2(sB1 As String, ByRef blnResume As Boolean, blnNoListnum As Boolean)
  Dim rngR As Range
  Set rngR = ActiveDocument.Bookmarks(sB1).Range
  Set rngR = rngR.Paragraphs(1).Range
  On Error Resume Next
  Set rngR = ActiveDocument.Range(rngR.Start, rngR.End + 1)
  If Err.Number = 0 Then
    Set rngR = ActiveDocument.Range(rngR.Paragraphs(2).Range.Start, rngR.Paragraphs(2).Range.End - 1)
    blnResume = True
  Else
    blnResume = False
    Exit Sub
  End If
  On Error GoTo 0
  Dim sPrefix As String
  Call DefineWordVariable(True, wv_BookmarkPrefix, g_sDefaultBookmarkPrefix, sPrefix)
  If Len(sPrefix) > 27 Then
    MsgBox "Длина префикса не должна превышать 27 символов!" _
      & vbCrLf & "Потому что максимальная длина закладки 40 символов." _
      & vbCrLf & "А обычная закладка имеет 13 символов (типа _Ref123456789)."
    blnResume = False
    Exit Sub
  End If
  Dim blnAutoPrefix As Variant
  Call DefineWordVariable(True, wv_BookmarkAutoPrefix, g_blnDefaultBookmarkAutoPrefix, blnAutoPrefix)
  Dim sNew As String
  sNew = fncGetNewBookmark(sPrefix)
  ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sNew
    If blnNoListnum = False Then
      Selection.TypeText "  "
    End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldRef, _
    Text:=sNew & " \h", PreserveFormatting:=False
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Dim sFieldCode As String
  sFieldCode = Selection.Fields(1).Code.Text
  sB1 = fncGetBookmark(sFieldCode)
Dim sBookmark As String
  If rngR.Bookmarks.Count > 1 Then
    Dim Bkm As Bookmark
    sBookmark = ""
    For Each Bkm In rngR.Bookmarks
      If Bkm.Name <> sB1 Then
        If Bkm.Name Like "*_Ref*" Then
          sBookmark = Bkm.Name
          Exit For
        End If
      End If
    Next Bkm
    If sBookmark <> "" Then
      sFieldCode = Replace(sFieldCode, sB1, sBookmark)
      Selection.Fields(1).Code.Text = sFieldCode
      ActiveDocument.Bookmarks(sB1).Delete
      Set rngR = rngR.Paragraphs(1).Range
      Set rngR = ActiveDocument.Range(Start:=rngR.Start, End:=rngR.End - 1)
      If ActiveDocument.Bookmarks.Exists(sBookmark) Then
        ActiveDocument.Bookmarks(sBookmark).Delete
      End If
      ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
    End If
  Else
    If blnAutoPrefix Then
      sBookmark = fncGetNewBookmark(sPrefix, sB1)
      ActiveDocument.Bookmarks(sB1).Delete
      If ActiveDocument.Bookmarks.Exists(sBookmark) Then
        ActiveDocument.Bookmarks(sBookmark).Delete
      End If
      ActiveDocument.Bookmarks.Add Range:=rngR, Name:=sBookmark
      sFieldCode = Replace(sFieldCode, sB1, sBookmark)
      Selection.Fields(1).Code.Text = sFieldCode
    End If
  End If
  Selection.Collapse wdCollapseEnd
End Sub
Sub ReplaceH(vInitialFontSize, vInitialFontName, Optional blnOnlyMergeformat As Boolean)
        ActiveWindow.View.ShowFieldCodes = False
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.Fields.ToggleShowCodes
        Selection.Find.ClearFormatting
        With Selection.Find
          .Text = "\h"
          .Forward = True
          .Wrap = wdFindStop
          .MatchWildcards = False
        End With
        If Selection.Find.Execute Then
          If blnOnlyMergeformat = True Then
            Selection.TypeText Text:="\h  \* MERGEFORMAT"
          Else
            Selection.TypeText Text:="\n \h \t  \* MERGEFORMAT"
          End If
        End If
        Selection.Fields.Update
        Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.ClearFormatting
      Dim blnClearRef As Variant
        Call DefineWordVariable(True, wv_ClearRef, g_blnDefaultClearRef, blnClearRef)
        If blnClearRef = False Then
          Selection.Font.Size = vInitialFontSize
          Selection.Font.Name = vInitialFontName
        End If
        Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub
Sub AutoRefFigureTableSeveral(sMode As String)
  Application.ScreenUpdating = False
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim s As String
  Dim sOut As String
  s = rngI.Text
  s = Replace(s, VBA.Chr(30), "-")
  s = Replace(s, VBA.ChrW(8210), "-")
  s = Replace(s, VBA.ChrW(8211), "-")
  s = Replace(s, VBA.ChrW(8212), "-")
  s = Replace(s, VBA.ChrW(8722), "-")
  s = Replace(s, ";", ",")
  s = Replace(s, VBA.ChrW(160), " ")
  sOut = s
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim k As Integer
  rngR.Collapse wdCollapseStart
    Dim sk As String
    s = ""
    For k = 1 To Len(sOut)
      sk = VBA.Mid(sOut, k, 1)
      If sk Like "[0-9.A-ZА-Я]" Then
        s = s & sk
      Else
        If s <> "" Then
          rngR.Find.Text = s
          rngR.Find.Execute
          rngR.Select
          Select Case sMode
            Case "F", "T"
              Call AutoRefFTE(sMode, "", False)
            Case "H"
              Call AutoRefNumberingItem(False, False)
          End Select
          rngR.Start = rngR.End
          rngR.End = rngI.End
          s = ""
        End If
      End If
    Next k
    If s <> "" Then
      rngR.Find.Text = s
      rngR.Find.Execute
      rngR.Select
      Select Case sMode
        Case "F", "T"
          Call AutoRefFTE(sMode, "", False)
        Case "H"
          Call AutoRefNumberingItem(False, False)
      End Select
    End If
End Sub
Sub AutoRefLiteratureSeveral(Optional blnE As Boolean, Optional blnShowMsg As Boolean)
  Application.ScreenUpdating = False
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
Dim vFontHidden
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
  vFontHidden = Selection.Find.Font.Hidden
  With Selection.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Text = ""
    .Replacement.Text = ""
    .Execute
  End With
  Dim blnHiddenBookmarksWereShowed
  If ActiveDocument.Bookmarks.ShowHidden = True Then
    blnHiddenBookmarksWereShowed = True
  End If
  ActiveDocument.Bookmarks.ShowHidden = False
  ActiveDocument.Bookmarks.ShowHidden = True
  Call DefineOptionVariables
  Call DefineRefDialogVariables
  Dim blnRV As Boolean
  If blnE = True Then
    blnRV = False
  Else
    Dim m_NumItemsAll
    m_NumItemsAll = ActiveDocument.GetCrossReferenceItems(wdRefTypeNumberedItem)
    If UBound(m_NumItemsAll) < 1 Then
      MsgBox "В документе нет абзацев, на которые можно вставить перекрестные ссылки!"
      GoTo LineExit
    End If
    Dim k As Integer
    Dim sItem As String
    Dim iLevel As Integer
    Dim blnDash As Boolean
    Dim blnLiteratureExist As Boolean
    For k = 1 To UBound(m_NumItemsAll)
      sItem = m_NumItemsAll(k)
      Call GetRefLevel(sItem, iLevel, blnDash)
      If iLevel = 6 And blnDash = False Then
        blnLiteratureExist = True
        Exit For
      End If
    Next k
    If blnLiteratureExist = False Then
      MsgBox "В документе нет источников, на которые можно вставить перекрестные ссылки!"
      GoTo LineExit
    Else
      If VBA.Left(VBA.LTrim(m_NumItemsAll(k)), 1) = "[" Then
        blnRV = True
      End If
    End If
  End If
  Dim rngEND As Range
  Dim rngL As Range
  Dim rngR As Range
  Dim rngMid As Range
  If Selection.Range.End - Selection.Range.Start < 2 Then
    Selection.Paragraphs(1).Range.Select
  End If
  Set rngEND = ActiveDocument.Range(Selection.Range.End, Selection.Range.End)
  Set rngL = Selection.Range
  Dim lngParNumberL As Long
  Dim lngParNumberR As Long
  Dim lngParNumberPrev As Long
  Dim sBL As String
  Dim sBR As String
  Dim sFindL As String
  Dim blnMatchWildcards
  If blnE = True Then
    blnMatchWildcards = True
    sBL = "("
    sBR = ")"
    sFindL = "\([A-ZА-Я1-9][\).0-9,\-^~–]"
    If VBA.Right(rngL.Text, 1) = ")" Then
      Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      Set rngL = Selection.Range
    End If
  Else
    blnMatchWildcards = False
    sBL = "["
    sBR = "]"
    sFindL = "["
  End If
  With rngL.Find
    .ClearFormatting
    .Text = sFindL
    .Wrap = wdFindStop
    .MatchWildcards = blnMatchWildcards
  End With
  Dim s As String
  Dim sParagraphOut As String
  Dim sk As String
  Dim iAbsentRefs As Integer
  Dim sInfo As String
  Dim blnResume As Boolean
  Dim blnErrorOut As Boolean
  Do
    If rngL.Find.Execute Then
      If rngL.End > rngEND.End Then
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
          If rngR.End > rngEND.End Then
            Exit Do
          Else
            lngParNumberR = ActiveDocument.Range(End:=rngR.End).Paragraphs.Count
            If lngParNumberR = lngParNumberL Then
              Set rngMid = ActiveDocument.Range(Start:=rngL.Start, End:=rngR.End)
              s = ActiveDocument.Range(Start:=rngL.Start, End:=rngR.End).Text
              Call AnalyseSourceRefsInString(s, sParagraphOut, blnE, blnErrorOut)
              If blnErrorOut = True Then
                GoTo LineExit
              End If
              If sParagraphOut <> "" Then
                blnResume = True
              Else
                GoTo Line1
              End If
              sParagraphOut = sParagraphOut & ":"
              rngMid.Select
              Selection.TypeText Text:=VBA.ChrW(160)
              Selection.TypeBackspace
              s = ""
              If blnRV = False Then
                Selection.TypeText Text:=sBL
              End If
              If blnE = False Then
                For k = 1 To Len(sParagraphOut)
                  sk = VBA.Mid(sParagraphOut, k, 1)
                  Select Case sk
                    Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, "."
                      s = s & sk
                    Case ","
                      If blnE = True Then
                        Call AutoRefFTE("E", s)
                      Else
                        Call AutoRefLiteratureOne(s, iAbsentRefs, sInfo)
                      End If
                      Selection.TypeText Text:="," & VBA.ChrW(160)
                      s = ""
                    Case "-"
                      If blnE = True Then
                        Call AutoRefFTE("E", s)
                      Else
                        Call AutoRefLiteratureOne(s, iAbsentRefs, sInfo)
                      End If
                      Selection.TypeText Text:=VBA.Chr(30)
                      s = ""
                    Case ":"
                      If blnE = True Then
                        Call AutoRefFTE("E", s)
                      Else
                        Call AutoRefLiteratureOne(s, iAbsentRefs, sInfo)
                      End If
                  End Select
                Next k
              End If
              If blnE = True Then
                For k = 1 To Len(sParagraphOut)
                  sk = VBA.Mid(sParagraphOut, k, 1)
                  If sk Like "[0-9.A-ZА-Я]" Then
                    s = s & sk
                  ElseIf sk = "," Then
                    If blnE = True Then
                      Call AutoRefFTE("E", s)
                    Else
                      Call AutoRefLiteratureOne(s, iAbsentRefs, sInfo)
                    End If
                    Selection.TypeText Text:="," & VBA.ChrW(160)
                    s = ""
                  ElseIf sk = "-" Then
                    If blnE = True Then
                      Call AutoRefFTE("E", s)
                    Else
                      Call AutoRefLiteratureOne(s, iAbsentRefs, sInfo)
                    End If
                    Selection.TypeText Text:=VBA.Chr(30)
                    s = ""
                  ElseIf sk = ":" Then
                    If blnE = True Then
                      Call AutoRefFTE("E", s)
                    Else
                      Call AutoRefLiteratureOne(s, iAbsentRefs, sInfo)
                    End If
                  End If
                Next k
              End If
              If blnRV = False Then
                Selection.TypeText Text:=sBR
              End If
              Set rngL = ActiveDocument.Range(Selection.Range.Start, Selection.Range.Start)
              With rngL.Find
                .ClearFormatting
                .Text = sFindL
                .Wrap = wdFindStop
                .MatchWildcards = blnMatchWildcards
              End With
            End If
          End If
        End If
Line1:
      End If
    Else
      Exit Do
    End If
  Loop
LineExit:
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
    .Font.Hidden = vFontHidden
  End With
  ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
  Application.Activate
  If blnResume = True Then
    If iAbsentRefs = 1 Then
      MsgBox "В документе отсутствует источник с номером: " & s & "."
    ElseIf iAbsentRefs > 1 Then
      MsgBox "В документе отсутствуют источники с номерами: " & sInfo & "."
    End If
  ElseIf blnShowMsg Then
    If blnE = True Then
      MsgBox "В выделенном тексте ссылки на формулы не обнаружены!"
    Else
      MsgBox "В выделенном тексте ссылки на источники не обнаружены!"
    End If
  End If
End Sub
Sub AutoRefLiteratureOne(s As String, iAbsentRefs As Integer, sInfo As String)
  Dim s_len As Integer
  s_len = Len(s)
  Dim m_NumItemsAll
  m_NumItemsAll = ActiveDocument.GetCrossReferenceItems(wdRefTypeNumberedItem)
  Dim k As Long
  Dim blnResume As Boolean
  Dim sItem As String
  Dim iLevel As Integer
  Dim blnDash As Boolean
  For k = 1 To UBound(m_NumItemsAll)
    sItem = m_NumItemsAll(k)
    Call GetRefLevel(sItem, iLevel, blnDash)
    If iLevel = 6 And blnDash = False Then
      sItem = Replace(sItem, "[", "")
      sItem = Replace(sItem, "]", "")
      If VBA.Left(VBA.Trim(sItem), s_len) = s Then
        blnResume = True
        Exit For
      End If
    End If
  Next
  If blnResume = False Then
    Selection.TypeText Text:=s
    iAbsentRefs = iAbsentRefs + 1
    If iAbsentRefs = 1 Then
      sInfo = s
    Else
      sInfo = sInfo & ", " & s
    End If
    Exit Sub
  End If
  Dim vInitialFontSize, vInitialFontName
  vInitialFontSize = Selection.Characters(1).Font.Size
  vInitialFontName = Selection.Characters(1).Font.Name
  Dim varRefKind
  Dim blnHideLabel As Boolean
  Dim blnAltEscPressed As Boolean
  varRefKind = wdContentText
  blnHideLabel = True
  Dim lngBookmarksCount As Long
  lngBookmarksCount = ActiveDocument.Bookmarks.Count
  On Error Resume Next
  Selection.InsertCrossReference _
    ReferenceType:=wdRefTypeNumberedItem, _
    ReferenceKind:=varRefKind, _
    ReferenceItem:=k, _
    InsertAsHyperlink:=True, _
    IncludePosition:=False, _
    SeparateNumbers:=False, _
    SeparatorString:=" "
  If Err.Number <> 0 Then
    Err.Number = 0
    ActiveDocument.Paragraphs.Add
    Selection.InsertCrossReference _
      ReferenceType:=wdRefTypeNumberedItem, _
      ReferenceKind:=varRefKind, _
      ReferenceItem:=k, _
      InsertAsHyperlink:=True, _
      IncludePosition:=False, _
      SeparateNumbers:=False, _
      SeparatorString:=" "
    ActiveDocument.Paragraphs.Last.Range.Delete
    If Err.Number <> 0 Then
      MsgBox "Нельзя вставить ссылку на пустой абзац или на скрытый текст!"
      Exit Sub
    End If
  End If
  On Error GoTo 0
    If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
      Call ProcessHeadingRefBookmark1
    End If
    If blnHideLabel Then
      Call ReplaceH(vInitialFontSize, vInitialFontName)
    Else
      Call ReplaceH(vInitialFontSize, vInitialFontName, True)
    End If
  Selection.Collapse wdCollapseEnd
End Sub
Sub AutoRefNumberingItem(blnLiterature As Boolean, Optional blnShowMsgBox As Boolean = True)
  Application.ScreenUpdating = False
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
Dim vFontHidden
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
  vFontHidden = Selection.Find.Font.Hidden
  Dim blnHiddenBookmarksWereShowed
  If ActiveDocument.Bookmarks.ShowHidden = True Then
    blnHiddenBookmarksWereShowed = True
  End If
  ActiveDocument.Bookmarks.ShowHidden = False
  ActiveDocument.Bookmarks.ShowHidden = True
  With Selection.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Text = ""
    .Replacement.Text = ""
    .Execute
  End With
  Call DefineOptionVariables
  Call DefineRefDialogVariables
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim s As String
  s = rngR.Text
  If s = "" Then
    MsgBox "Выделите номер, который хотите заменить на перекрестную ссылку!"
    GoTo LineExit
  End If
  s = Replace(s, VBA.Chr(13), "")
  s = VBA.Trim(s)
  If s <> rngR.Text Then
    s = Replace(s, VBA.ChrW(160), " ")
    With rngR.Find
      .Text = s
      .Execute
    End With
    rngR.Select
  End If
  Dim s_len As Integer
  s_len = Len(s)
  Dim m_NumItemsAll
  m_NumItemsAll = ActiveDocument.GetCrossReferenceItems(wdRefTypeNumberedItem)
  Dim k As Long
  Dim blnResume As Boolean
  Dim sItem As String
  Dim iLevel As Integer
  Dim blnDash As Boolean
  If blnLiterature = False Then
    iLevel = fncGetHeadingLevel(s)
    Select Case iLevel
      Case -1
        For k = 1 To UBound(m_NumItemsAll)
          sItem = m_NumItemsAll(k)
          Call GetRefLevel(sItem, iLevel, blnDash)
          If iLevel = 1 Then
            sItem = Replace(sItem, VBA.ChrW(160), " ")
            If sItem Like "ПРИЛОЖЕНИЕ " & s & "*" _
            Or sItem Like "APPENDIX " & s & "*" Then
              blnResume = True
              Exit For
            End If
          End If
        Next
      Case 1
        For k = 1 To UBound(m_NumItemsAll)
          sItem = m_NumItemsAll(k)
          Call GetRefLevel(sItem, iLevel, blnDash)
          If iLevel = 1 Then
            sItem = VBA.UCase(VBA.Trim(sItem))
            sItem = Replace(sItem, VBA.ChrW(160), " ")
            If VBA.Left(sItem, 1) Like "[А-ЯA-Z]" Then
              If sItem Like "ГЛАВА " & s & "*" _
              Or sItem Like "CHAPTER " & s & "*" Then
                blnResume = True
                Exit For
              End If
            Else
              If VBA.Left(sItem, s_len) = s Then
                blnResume = True
                Exit For
              End If
            End If
          End If
        Next
      Case Else
        For k = 1 To UBound(m_NumItemsAll)
          If VBA.Left(VBA.Trim(m_NumItemsAll(k)), s_len) = s Then
            blnResume = True
            Exit For
          End If
        Next
    End Select
  ElseIf blnLiterature = True Then
    For k = 1 To UBound(m_NumItemsAll)
      sItem = m_NumItemsAll(k)
      Call GetRefLevel(sItem, iLevel, blnDash)
      If iLevel = 6 And blnDash = False Then
        If VBA.Left(VBA.Trim(sItem), s_len) = s Then
          blnResume = True
          Exit For
        End If
      End If
    Next
  End If
  If blnResume = False Then
    If blnLiterature = False Then
      If blnShowMsgBox Then
        MsgBox "В документе отсутствует заголовок/абзац с номером: " & s
      End If
    ElseIf blnLiterature = True Then
      If blnShowMsgBox Then
        MsgBox "В документе отсутствует источник с номером: " & s & "." _
          & vbCrLf & "Попробуйте выделить только число (без квадратных скобок)."
      End If
    End If
    GoTo LineExit
  End If
  Dim vInitialFontSize, vInitialFontName
  vInitialFontSize = Selection.Characters(1).Font.Size
  vInitialFontName = Selection.Characters(1).Font.Name
  Dim varRefKind
  Dim blnHideLabel As Boolean
  Dim blnAltEscPressed As Boolean
  varRefKind = wdContentText
  blnHideLabel = True
  Dim lngBookmarksCount As Long
  lngBookmarksCount = ActiveDocument.Bookmarks.Count
  On Error Resume Next
  Selection.InsertCrossReference _
    ReferenceType:=wdRefTypeNumberedItem, _
    ReferenceKind:=varRefKind, _
    ReferenceItem:=k, _
    InsertAsHyperlink:=True, _
    IncludePosition:=False, _
    SeparateNumbers:=False, _
    SeparatorString:=" "
  If Err.Number <> 0 Then
    Err.Number = 0
    ActiveDocument.Paragraphs.Add
    Selection.InsertCrossReference _
      ReferenceType:=wdRefTypeNumberedItem, _
      ReferenceKind:=varRefKind, _
      ReferenceItem:=k, _
      InsertAsHyperlink:=True, _
      IncludePosition:=False, _
      SeparateNumbers:=False, _
      SeparatorString:=" "
    ActiveDocument.Paragraphs.Last.Range.Delete
    If Err.Number <> 0 Then
      MsgBox "Нельзя вставить ссылку на пустой абзац или на скрытый текст!"
      GoTo LineExit
    End If
  End If
  On Error GoTo 0
    If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
      Call ProcessHeadingRefBookmark1
    End If
    If blnHideLabel Then
      Call ReplaceH(vInitialFontSize, vInitialFontName)
    Else
      Call ReplaceH(vInitialFontSize, vInitialFontName, True)
    End If
  Selection.Collapse wdCollapseEnd
LineExit:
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
    .Font.Hidden = vFontHidden
  End With
  ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
  Application.ScreenUpdating = True
  Application.Activate
End Sub
Sub AutoRefFTE(sFTE As String, Optional sIn As String, Optional blnShowMsgBox As Boolean = True)
  Application.ScreenUpdating = False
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
Dim vFontHidden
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
  vFontHidden = Selection.Find.Font.Hidden
  With Selection.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .Text = ""
    .Replacement.Text = ""
    .Execute
  End With
  Dim blnHiddenBookmarksWereShowed
  If ActiveDocument.Bookmarks.ShowHidden = True Then
    blnHiddenBookmarksWereShowed = True
  End If
  ActiveDocument.Bookmarks.ShowHidden = False
  ActiveDocument.Bookmarks.ShowHidden = True
  Dim s As String
  If sIn <> "" Then
    s = sIn
  Else
    Call DefineOptionVariables
    Call DefineRefDialogVariables
    Call DefineOptionVariables
    Dim rngR As Range
    Set rngR = Selection.Range
    s = rngR.Text
    If s = "" Then
      MsgBox "Выделите номер, который хотите заменить на перекрестную ссылку!"
      GoTo LineExit
    End If
    Dim blnRightSpace As Boolean
    If VBA.Right(s, 1) = " " Then
      blnRightSpace = True
      s = VBA.RTrim(s)
    End If
    Dim blnLeft As Boolean
    Dim blnRight As Boolean
    If sFTE = "E" Then
      If VBA.Left(s, 1) = "(" Then
        blnLeft = True
        s = Replace(s, "(", "")
      End If
      If VBA.Right(s, 1) = ")" Then
        blnRight = True
        s = Replace(s, ")", "")
      End If
    End If
  End If
  Dim s_len As Integer
  s_len = Len(s)
  Call DefineOptionVariables
  Call CreateCaptionsForRefDialog
  Call DefineWordVariable(True, wv_TextLabelFigure, g_strDefaultTextLabelFigure, g_strCurrentTextLabelFigure)
  Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, g_strCurrentTextLabelTable)
  Dim strCaptionLabelFTE(1 To 4) As String
  Dim m_RefItemsFTE
  Dim i As Integer
  Dim j As Integer
  Dim k As Long
  Dim blnResume As Boolean
  Dim sItem As String
  Dim sLabel_len
  Select Case sFTE
    Case "F"
      strCaptionLabelFTE(1) = g_strCaptionLabelFigure1
      strCaptionLabelFTE(2) = g_strCaptionLabelFigure2
      strCaptionLabelFTE(3) = g_strCaptionLabelFigure1A
      strCaptionLabelFTE(4) = g_strCaptionLabelFigure2A
      sLabel_len = Len(g_strCurrentTextLabelFigure)
      For i = 1 To 4
        m_RefItemsFTE = ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE(i))
        For k = 1 To UBound(m_RefItemsFTE)
          sItem = m_RefItemsFTE(k)
          sItem = Replace(sItem, VBA.ChrW(160), " ")
          If VBA.Left(sItem, sLabel_len + 1 + s_len) = g_strCurrentTextLabelFigure & " " & s Then
            blnResume = True
            GoTo Line1
          End If
        Next k
      Next i
    Case "T"
      strCaptionLabelFTE(1) = g_strCaptionLabelTable1
      strCaptionLabelFTE(2) = g_strCaptionLabelTable2
      strCaptionLabelFTE(3) = g_strCaptionLabelTable1A
      strCaptionLabelFTE(4) = g_strCaptionLabelTable2A
      sLabel_len = Len(g_strCurrentTextLabelTable)
      For i = 1 To 4
        m_RefItemsFTE = ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE(i))
        For k = 1 To UBound(m_RefItemsFTE)
          sItem = m_RefItemsFTE(k)
          sItem = Replace(sItem, VBA.ChrW(160), " ")
          If VBA.Left(sItem, sLabel_len + 1 + s_len) = g_strCurrentTextLabelTable & " " & s Then
            blnResume = True
            GoTo Line1
          End If
        Next k
      Next i
    Case "E"
      strCaptionLabelFTE(1) = g_strCaptionLabelEquation1
      strCaptionLabelFTE(2) = g_strCaptionLabelEquation2
      strCaptionLabelFTE(3) = g_strCaptionLabelEquation1A
      strCaptionLabelFTE(4) = g_strCaptionLabelEquation2A
      For i = 1 To 4
        m_RefItemsFTE = ActiveDocument.GetCrossReferenceItems(strCaptionLabelFTE(i))
        For k = 1 To UBound(m_RefItemsFTE)
          sItem = m_RefItemsFTE(k)
          For j = 1 To Len(sItem)
            If VBA.Left(VBA.Right(sItem, j), 1) = vbTab Then
              sItem = VBA.Right(sItem, j - 1)
              Exit For
            End If
          Next j
          sItem = Replace(sItem, "(", "")
          If VBA.Left(sItem, s_len) = s Then
            blnResume = True
            GoTo Line1
          End If
        Next k
      Next i
  End Select
Line1:
  If blnResume = False Then
    If sIn = "" And blnShowMsgBox = True Then
      Select Case sFTE
        Case "F"
          MsgBox "В документе отсутствует рисунок с номером: " & s
        Case "T"
          MsgBox "В документе отсутствует таблица с номером: " & s
        Case "E"
          MsgBox "В документе отсутствует формула с номером: " & s
      End Select
    Else
      Selection.TypeText Text:=s
    End If
    GoTo LineExit
  End If
  Dim vInitialFontSize, vInitialFontName
  vInitialFontSize = Selection.Characters(1).Font.Size
  vInitialFontName = Selection.Characters(1).Font.Name
  Dim varRefKind
  Dim blnHideLabel As Boolean
  Dim blnAltEscPressed As Boolean
  varRefKind = wdEntireCaption
  blnHideLabel = True
  Dim lngPageNumber
  lngPageNumber = Selection.Information(wdActiveEndPageNumber)
  Dim vSeek
  Dim R As Range
  Dim rAnchor As Range
  Dim blnMainTextStory
    blnMainTextStory = False
  Set R = Selection.Range
  If Selection.StoryType = wdMainTextStory Then
    blnMainTextStory = True
  ElseIf Selection.StoryType = wdTextFrameStory Then
    Set rAnchor = Selection.ShapeRange.Anchor.Paragraphs(1).Range
    If rAnchor.StoryType = wdMainTextStory Then
      rAnchor.Select
      Selection.Collapse wdCollapseEnd
    Else
      vSeek = wdSeekCurrentPageHeader
      If rAnchor.Information(wdHeaderFooterType) = 1 _
      Or rAnchor.Information(wdHeaderFooterType) = 3 Then
        lngPageNumber = lngPageNumber + 1
      End If
      ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    End If
  Else
    vSeek = wdSeekCurrentPageHeader
    If R.Information(wdHeaderFooterType) = 1 _
    Or R.Information(wdHeaderFooterType) = 3 Then
      lngPageNumber = lngPageNumber + 1
    End If
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  End If
  Dim lngBookmarksCount As Long
  lngBookmarksCount = ActiveDocument.Bookmarks.Count
  If blnLeft Then
    Selection.TypeText Text:="("
  End If
  Selection.InsertCrossReference _
    ReferenceType:=strCaptionLabelFTE(i), _
    ReferenceKind:=varRefKind, _
    ReferenceItem:=k, _
    InsertAsHyperlink:=True, _
    IncludePosition:=False ' IncludePosition это принудительная вставка выше/ниже вместо.
  Dim blnNewBookmark As Boolean
  If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
    blnNewBookmark = True
  End If
  If blnHideLabel = True _
  Or blnNewBookmark Then
    Call ProcessFTERefBookmark(blnHideLabel, sFTE, blnNewBookmark, vInitialFontSize, vInitialFontName)
  End If
  If blnRight Then
    Selection.TypeText Text:=")"
  End If
  If sFTE = "F" _
  Or sFTE = "T" Then
    If blnRightSpace Then
      Selection.TypeText Text:=" "
    End If
  ElseIf sFTE = "E" _
  And blnLeft = False Then
    If blnRightSpace Then
      Selection.TypeText Text:=" "
    End If
  End If
LineExit:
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
    .Font.Hidden = vFontHidden
  End With
  ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
  Application.ScreenUpdating = True
  Application.Activate
End Sub
Sub test_fncGetTextToDisplay()
  Dim s As String
  s = fncGetTextToDisplay("ГЛАВА 1" & VBA.Chr(11) & "Шкалы времени")
  Debug.Print s
End Sub
Function fncGetTextToDisplay(sTextToDisplay As String, Optional blnNoListnum As Boolean) As String
  Select Case sTextToDisplay
    Case "Обязательное", "Справочное", "Рекомендуемое"
      fncGetTextToDisplay = " "
      Exit Function
  End Select
  Dim iLen As Integer
  iLen = Len(sTextToDisplay)
  If blnNoListnum = False Then
    If VBA.UCase(sTextToDisplay) Like "ПРИЛОЖЕНИЕ*" _
    Or VBA.UCase(sTextToDisplay) Like "APPENDIX*" Then
      sTextToDisplay = Replace(sTextToDisplay, "ПРИЛОЖЕНИЕ", "Приложение", 1, 1)
      sTextToDisplay = Replace(sTextToDisplay, "APPENDIX", "Appendix", 1, 1)
      sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "(обязательное)" & VBA.Chr(11), "  ")
      sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "(справочное)" & VBA.Chr(11), "  ")
      sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "(рекомендуемое)" & VBA.Chr(11), "  ")
      sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "Обязательное", "")
      sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "Справочное", "")
      sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "Рекомендуемое", "")
      If Len(sTextToDisplay) = iLen Then
        sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), "  ", 1, 1)
      End If
    ElseIf VBA.UCase(sTextToDisplay) Like "ГЛАВА*" _
    Or VBA.UCase(sTextToDisplay) Like "CHAPTER*" Then
      sTextToDisplay = Replace(sTextToDisplay, "ГЛАВА", "Глава")
      sTextToDisplay = Replace(sTextToDisplay, "CHAPTER", "Chapter")
      sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), "  ", 1, 1)
    End If
  ElseIf blnNoListnum = True Then
    sTextToDisplay = Replace(sTextToDisplay, "ПРИЛОЖЕНИЕ", "Приложение")
    sTextToDisplay = Replace(sTextToDisplay, "APPENDIX", "Appendix")
    sTextToDisplay = Replace(sTextToDisplay, "(обязательное)" & VBA.Chr(11), " ")
    sTextToDisplay = Replace(sTextToDisplay, "(справочное)" & VBA.Chr(11), " ")
    sTextToDisplay = Replace(sTextToDisplay, "(рекомендуемое)" & VBA.Chr(11), " ")
    sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "Обязательное", " ", 1, 1)
    sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "Справочное", " ", 1, 1)
    sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11) & "Рекомендуемое", " ", 1, 1)
  End If
  sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), " ")
  fncGetTextToDisplay = sTextToDisplay
End Function
