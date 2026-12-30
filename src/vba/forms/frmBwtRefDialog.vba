Attribute VB_Name = "frmBwtRefDialog"
Attribute VB_Base = "0{BD52048F-2712-408C-A3AF-A4BDE85CDD0E}{40EACB6C-3343-48AB-B53F-F331DDA76C80}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Выбор объекта для ссылки и управление закладками через основной диалог ссылок.
' Вход — Активный документ, выделение, выбранная категория объекта и способ представления ссылки.
' Обработка — Обрабатывает выбор заголовка, пункта, подписи или закладки и вызывает соответствующие
'   процедуры вставки или настройки.
' Выход — Ссылка в месте вставки, изменения закладок либо сохранённые параметры диалога в
'   зависимости от команды.
Option Explicit
Dim varClickHeadings
Dim varClickFigures
Dim varClickTables
Dim varClickEquations
Dim varClickLiterature
Dim varClickNumberedItem
Dim varClickBookmark
Dim lngNumFigures1 As Long
Dim lngNumFigures2 As Long
Dim lngNumFigures3 As Long
Dim lngNumTables1 As Long
Dim lngNumTables2 As Long
Dim lngNumTables3 As Long
Dim lngNumEquations1 As Long
Dim lngNumEquations2 As Long
Dim lngNumEquations3 As Long
Dim m_Items
Private WithEvents oApp As Application
Attribute oApp.VB_VarHelpID = -1
Private Sub chkBookmarkAutoPrefix_Click()
  Call DefineRefDialogVariables
  Call DefineWordVariable(False, wv_BookmarkAutoPrefix, g_blnDefaultBookmarkAutoPrefix, Me.chkBookmarkAutoPrefix)
End Sub
Private Sub chkDeleteAppendixStatusFromTOC_Click()
  Call DefineRefDialogVariables
  Call DefineWordVariable(False, wv_DeleteAppendixStatusFromTOC, g_blnDefaultDeleteAppendixStatusFromTOC, Me.chkDeleteAppendixStatusFromTOC)
End Sub
Private Sub chkTwoParTOC_Click()
  Call DefineRefDialogVariables
  Call DefineWordVariable(False, wv_TwoParTOC, g_blnDefaultTwoParTOC, Me.chkTwoParTOC)
End Sub
Private Sub chkTOC_Bookmark_Click()
  Me.chkTOC_Heading.Value = Me.chkTOC_Bookmark.Value
  Me.chkTOC_NumberedItem.Value = Me.chkTOC_Bookmark.Value
End Sub
Private Sub chkTOC_Heading_Click()
  Me.chkTOC_NumberedItem.Value = Me.chkTOC_Heading.Value
  Me.chkTOC_Bookmark.Value = Me.chkTOC_Heading.Value
End Sub
Private Sub chkTOC_NumberedItem_Click()
  Me.chkTOC_Heading.Value = Me.chkTOC_NumberedItem.Value
  Me.chkTOC_Bookmark.Value = Me.chkTOC_NumberedItem.Value
End Sub
Private Sub cmdAutoRefNumberingItem_Click()
  Call AutoRefNumberingItem(False)
End Sub
Private Sub cmdAutoRefLiterature_Click()
  Call AutoRefNumberingItem(True)
End Sub
Private Sub cmdBookmarksAddPrefix_Click()
  Call CheckPrefix
  Call AddPrefixToBookmarks(Me.txtBookmarkPrefix)
  Me.chkBookmarkAutoPrefix = True
  Call ReopenRefDialog
End Sub
Private Sub cmdBookmarksDefaultSortingSortByName_Click()
  ActiveDocument.Bookmarks.DefaultSorting = wdSortByName
  Call ReopenRefDialog
End Sub
Private Sub cmdBookmarksDefaultSortingwdSortByLocation_Click()
  ActiveDocument.Bookmarks.DefaultSorting = wdSortByLocation
  Call ReopenRefDialog
End Sub
Private Sub cmdBookmarksDeletePrefix_Click()
  Call CheckPrefix
  Call AddPrefixToBookmarks("")
  Me.chkBookmarkAutoPrefix = False
  Call ReopenRefDialog
End Sub
Private Sub cmdBookmarksShowHiddenFalse_Click()
  ActiveDocument.Bookmarks.ShowHidden = False
  Call ReopenRefDialog
End Sub
Private Sub cmdBookmarksShowHiddenTrue_Click()
  ActiveDocument.Bookmarks.ShowHidden = True
  Call ReopenRefDialog
End Sub
Private Sub cmdCheckPrefix_Click()
  Call CheckPrefix
End Sub
Private Sub CheckPrefix()
  Dim s As String
  s = Me.txtBookmarkPrefix
  s = VBA.Left(s, 27)
  Dim k As Integer
  Dim sOut As String
  For k = 1 To Len(s)
    If VBA.Mid(s, k, 1) Like "[A-Za-zА-ЯЁа-яё0-9_]" Then
      sOut = sOut & VBA.Mid(s, k, 1)
    Else
      sOut = sOut & "_"
    End If
  Next
  Me.txtBookmarkPrefix = sOut
End Sub
Private Sub cmdResetRefDialog_Click()
  Call DefineRefDialogVariables
  frmBwtRefDialog.chkInsertSpace.Value = g_blnDefaultInsertSpace
  frmBwtRefDialog.chkInsertBracketsForBibl.Value = g_blnDefaultInsertBracketsForBibl
  frmBwtRefDialog.chkInsertBracketsForEq.Value = g_blnDefaultInsertBracketsForEq
  frmBwtRefDialog.chkDeleteAppendixStatusFromTOC.Value = g_blnDefaultDeleteAppendixStatusFromTOC
  frmBwtRefDialog.chkTwoParTOC.Value = g_blnDefaultTwoParTOC
  frmBwtRefDialog.chkBookmarkAutoPrefix.Value = g_blnDefaultBookmarkAutoPrefix
  frmBwtRefDialog.txtBookmarkPrefix.Value = g_sDefaultBookmarkPrefix
End Sub
Private Sub lbAllE_Click()
  Call MemoryPartFTE(False, "All")
  Call ReopenRefDialog
End Sub
Private Sub lbAllF_Click()
  Call MemoryPartFTE(False, "All")
  Call ReopenRefDialog
End Sub
Private Sub lbAllT_Click()
  Call MemoryPartFTE(False, "All")
  Call ReopenRefDialog
End Sub
Private Sub lbAltE_Click()
  Call MemoryPartFTE(False, "Alt")
  Call ReopenRefDialog
End Sub
Private Sub lbAltF_Click()
  Call MemoryPartFTE(False, "Alt")
  Call ReopenRefDialog
End Sub
Private Sub lbAltT_Click()
  Call MemoryPartFTE(False, "Alt")
  Call ReopenRefDialog
End Sub
Private Sub cmdDeleteHltBookmarks_Click()
  Call DeleteHltBookmarks
  Call ReopenRefDialog
End Sub
Private Sub lbH1_Click()
  Call MemoryLevelHeading(False, 1)
  Call ReopenRefDialog
End Sub
Private Sub lbH2_Click()
  Call MemoryLevelHeading(False, 2)
  Call ReopenRefDialog
End Sub
Private Sub lbH3_Click()
  Call MemoryLevelHeading(False, 3)
  Call ReopenRefDialog
End Sub
Private Sub lbH4_Click()
  Call MemoryLevelHeading(False, 4)
  Call ReopenRefDialog
End Sub
Private Sub lbH5_Click()
  Call MemoryLevelHeading(False, 5)
  Call ReopenRefDialog
End Sub
Private Sub lbH9_Click()
  Call MemoryLevelHeading(False, 9)
  Call ReopenRefDialog
End Sub
Private Sub lbNoAltE_Click()
  Call MemoryPartFTE(False, "NoAlt")
  Call ReopenRefDialog
End Sub
Private Sub lbNoAltF_Click()
  Call MemoryPartFTE(False, "NoAlt")
  Call ReopenRefDialog
End Sub
Private Sub lbNoAltT_Click()
  Call MemoryPartFTE(False, "NoAlt")
  Call ReopenRefDialog
End Sub
Private Sub lbP1_Click()
  Call MemoryLevelNumberedItem(False, 1)
  Call ReopenRefDialog
End Sub
Private Sub lbP2_Click()
  Call MemoryLevelNumberedItem(False, 2)
  Call ReopenRefDialog
End Sub
Private Sub lbP3_Click()
  Call MemoryLevelNumberedItem(False, 3)
  Call ReopenRefDialog
End Sub
Private Sub lbP4_Click()
  Call MemoryLevelNumberedItem(False, 4)
  Call ReopenRefDialog
End Sub
Private Sub lbP5_Click()
  Call MemoryLevelNumberedItem(False, 5)
  Call ReopenRefDialog
End Sub
Private Sub lbP9_Click()
  Call MemoryLevelNumberedItem(False, 9)
  Call ReopenRefDialog
End Sub
Private Sub cmdBlack_Click()
  Call HighlightRefFields(wdBlack)
End Sub
Private Sub cmdBlue_Click()
  Call HighlightRefFields(wdBlue)
End Sub
Private Sub cmdBrightGreen_Click()
  Call HighlightRefFields(wdBrightGreen)
End Sub
Private Sub cmdDarkBlue_Click()
  Call HighlightRefFields(wdDarkBlue)
End Sub
Private Sub cmdDarkRed_Click()
  Call HighlightRefFields(wdDarkRed)
End Sub
Private Sub cmdDarkYellow_Click()
  Call HighlightRefFields(wdDarkYellow)
End Sub
Private Sub cmdGray25_Click()
  Call HighlightRefFields(wdGray25)
End Sub
Private Sub cmdGray50_Click()
  Call HighlightRefFields(wdGray50)
End Sub
Private Sub cmdGreen_Click()
  Call HighlightRefFields(wdGreen)
End Sub
Private Sub cmdPink_Click()
  Call HighlightRefFields(wdPink)
End Sub
Private Sub cmdRed_Click()
  Call HighlightRefFields(wdRed)
End Sub
Private Sub cmdTeal_Click()
  Call HighlightRefFields(wdTeal)
End Sub
Private Sub cmdTurquoise_Click()
  Call HighlightRefFields(wdTurquoise)
End Sub
Private Sub cmdViolet_Click()
  Call HighlightRefFields(wdViolet)
End Sub
Private Sub cmdYellow_Click()
  Call HighlightRefFields(wdYellow)
End Sub
Private Sub cmdNoHighlight_Click()
  Call HighlightRefFields(wdNoHighlight)
End Sub
Private Sub lblRefTypeBookmark_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeEquation_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeEquationA_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeFigure_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeFigureA_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeHeading_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeLiterature_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeNumberedItem_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeTable_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub lblRefTypeTableA_Click()
  Call UpdateFields2020
  Beep
  Call ReopenRefDialog
End Sub
Private Sub MultiPageRef_Change()
  Select Case Me.MultiPageRef.Value
    Case 0
      Me.ListBoxHeadings.SetFocus
    Case 1
      Me.ListBoxNumberedItem.SetFocus
    Case 2
      Me.ListBoxFigures.SetFocus
    Case 3
      Me.ListBoxTables.SetFocus
    Case 4
      Me.ListBoxEquations.SetFocus
    Case 5
      Me.ListBoxLiterature.SetFocus
    Case 6
      Me.ListBoxBookmark.SetFocus
  End Select
End Sub
Private Sub UserForm_Initialize()
  #If Win64 Then
    EnableMouseScroll Me
  #End If
  Set oApp = Application
End Sub
Private Sub UserForm_Activate()
  If Me.visible Then Call AllowToInsertRef(True)
  oApp.Activate
End Sub
Private Sub InsertReferenceFTE( _
              varRefType As String, _
              varRefKind, _
              varRefItem, _
              varTextLabel, _
              blnHideLabel As Boolean, _
              strFTE As String, _
              vInitialFontSize, _
              vInitialFontName)
  Application.ScreenUpdating = False
  Dim lngBookmarksCount As Long
  lngBookmarksCount = ActiveDocument.Bookmarks.Count
  Selection.InsertCrossReference _
    ReferenceType:=varRefType, _
    ReferenceKind:=varRefKind, _
    ReferenceItem:=varRefItem, _
    InsertAsHyperlink:=True, _
    IncludePosition:=False ' IncludePosition это принудительная вставка выше/ниже вместо.
  Dim blnNewBookmark As Boolean
  If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
    blnNewBookmark = True
  End If
  If blnHideLabel = True _
  Or blnNewBookmark Then
    Call ProcessFTERefBookmark(blnHideLabel, strFTE, blnNewBookmark, vInitialFontSize, vInitialFontName)
  End If
  Application.ScreenUpdating = True
End Sub
Private Sub ListBoxHeadings_Click()
  Dim blnAltEscPressed As Boolean
  Dim blnCtrlPressed As Boolean
  Dim blnShiftPressed As Boolean
  If KeyPressed(VK_MENU) Or KeyPressed(VK_ESCAPE) Then blnAltEscPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
  Application.ScreenUpdating = False
  Dim varRefKind
  Dim blnHideLabel As Boolean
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
    If AllowToInsertRef Then
      Dim sBookmark As String
      Dim sFieldCode As String
      Dim sLeftFieldCode As String
      varClickHeadings = ListBoxHeadings.ListIndex
      Call MemoryRefItemsHeading(True, m_Items)
      Dim blnHiddenBookmarksWereShowed
      If ActiveDocument.Bookmarks.ShowHidden = True Then
        blnHiddenBookmarksWereShowed = True
      End If
      ActiveDocument.Bookmarks.ShowHidden = False
      ActiveDocument.Bookmarks.ShowHidden = True
      Dim lngBookmarksCount As Long
      lngBookmarksCount = ActiveDocument.Bookmarks.Count
      If Me.chkTOC_Heading.Value = True _
      And blnAltEscPressed = False Then
        On Error Resume Next
        Selection.InsertCrossReference _
          ReferenceType:=wdRefTypeHeading, _
          ReferenceKind:=wdContentText, _
          ReferenceItem:=m_Items(varClickHeadings + 1), _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
        If Err.Number <> 0 Then
            MsgBox "Нельзя вставлять ссылки на пустые абзацы!" & _
              vbCrLf & "Используйте спецзаголовок или режим LISTNUM." & _
              vbCrLf & _
              vbCrLf & "Примечание - Закладка вставленная на знак конца абзаца может распространяться на последующие абзацы, что может создать проблемы."
            Application.ScreenUpdating = True
            Exit Sub
        End If
        On Error GoTo 0
        If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
          Call ProcessHeadingRefBookmark1
        End If
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        sFieldCode = Selection.Fields(1).Code.Text
        Dim sTextToDisplay As String
        sTextToDisplay = Selection.Range.Fields(1).result
        Dim sList As String
        sList = VBA.LTrim(ListBoxHeadings.List(varClickHeadings, 0))
        Dim blnNoListnum As Boolean
        If VBA.Left(sList, 10) <> VBA.Left(sTextToDisplay, 10) Then
          blnNoListnum = True
          Selection.Collapse wdCollapseStart
          Selection.InsertCrossReference _
            ReferenceType:=wdRefTypeHeading, _
            ReferenceKind:=wdNumberFullContext, _
            ReferenceItem:=m_Items(varClickHeadings + 1), _
            InsertAsHyperlink:=True, _
            IncludePosition:=False
          Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
          sLeftFieldCode = Selection.Fields(1).Code.Text
          Dim sLeftTextToDisplay As String
          sLeftTextToDisplay = Selection.Range.Fields(1).result
          sBookmark = fncGetBookmark(sLeftFieldCode)
          Selection.Fields(1).Code.Text = " HYPERLINK \l """ & sBookmark & """ "
          sLeftTextToDisplay = fncGetTextToDisplay(sLeftTextToDisplay, blnNoListnum)
          Selection.Range.Hyperlinks(1).TextToDisplay = sLeftTextToDisplay
          Selection.Collapse wdCollapseEnd
          Selection.TypeText " "
          Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        End If
        If InStr(sTextToDisplay, VBA.Chr(11)) > 0 _
        Or sTextToDisplay = "Обязательное" _
        Or sTextToDisplay = "Справочное" _
        Or sTextToDisplay = "Рекомендуемое" Then
          sBookmark = fncGetBookmark(sFieldCode)
          Selection.Fields(1).Code.Text = " HYPERLINK \l """ & sBookmark & """ "
          If Me.chkDeleteAppendixStatusFromTOC = True Then
            sTextToDisplay = fncGetTextToDisplay(sTextToDisplay, blnNoListnum)
          Else
            sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), " ")
          End If
          Selection.Range.Hyperlinks(1).TextToDisplay = sTextToDisplay
        End If
        Selection.Collapse wdCollapseEnd
        If Me.chkTwoParTOC = True _
        And sBookmark <> "" Then 'второе условие нужно, т.к. если нет разрывов раздела, то sBookmark = ""
          Dim blnResume As Boolean
          Call ProcessHeadingRefBookmark2(sBookmark, blnResume, blnNoListnum)
        End If
        Selection.TypeText Text:=vbTab
        sFieldCode = VBA.Trim(sFieldCode)
        sFieldCode = Replace(sFieldCode, "REF", "PAGEREF")
        Call ReopenHeaderFooterDialog
        Dim k As Integer
        k = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
        If k = 0 Then
          Selection.Fields.Add Range:=Selection.Range, _
            Type:=wdFieldEmpty, _
            Text:=VBA.Trim(sFieldCode), _
            PreserveFormatting:=False
        Else
          sFieldCode = "{ = { " & sFieldCode & " }-{ PAGEREF s" & k & " } }"
          Call CreateWordField(sFieldCode)
        End If
        Dim iLevel As Integer
        Dim sListItem As String
        sListItem = Me.ListBoxHeadings.List(varClickHeadings)
        Call GetRefLevel(sListItem, iLevel, False)
        Select Case iLevel
          Case 1, 6, 8
            If sLeftTextToDisplay <> "" Then
              sTextToDisplay = sLeftTextToDisplay
            End If
            If VBA.UCase(sTextToDisplay) Like "ПРИЛОЖЕНИЕ*" Then
              Call ApplyIfExistStyle(g_strStyleBwtTOCA1ru)
            ElseIf VBA.UCase(sTextToDisplay) Like "APPENDIX*" Then
              Call ApplyIfExistStyle(g_strStyleBwtTOCA1en)
            Else
              Call ApplyIfExistStyle(g_strStyleBwtTOC1)
            End If
          Case 2, 7, 9
            Call ApplyIfExistStyle(g_strStyleBwtTOC2)
          Case 3
            Call ApplyIfExistStyle(g_strStyleBwtTOC3)
          Case 4
            Call ApplyIfExistStyle(g_strStyleBwtTOC1)
          Case 5
            Call ApplyIfExistStyle(g_strStyleBwtTOC2)
        End Select
        Selection.Paragraphs(1).Range.Font.Italic = False
        Selection.TypeParagraph
        oApp.Activate
        Application.ScreenUpdating = True
        Exit Sub
      End If
      Dim vInitialFontSize, vInitialFontName
      vInitialFontSize = Selection.Characters(1).Font.Size
      vInitialFontName = Selection.Characters(1).Font.Name
      If (Me.chkInsertSpace.Value And blnCtrlPressed = False) _
      Or (Me.chkInsertSpace.Value = False And blnCtrlPressed = True) Then
        If blnAltEscPressed = False Then Selection.TypeText Text:=" "
      End If
      blnHideLabel = False
      If Me.optHeadingOnlyNumber.Value Then
        varRefKind = wdNumberNoContext
        blnHideLabel = True
      ElseIf Me.optHeadingPageNumber.Value Then
        varRefKind = wdPageNumber
      ElseIf Me.optHeadingPosition.Value Then
        varRefKind = wdPosition
      ElseIf Me.optHeadingContentText.Value Then
        varRefKind = wdContentText
      ElseIf Me.optHeadingNumberNoContext.Value Then
        varRefKind = wdNumberNoContext
      ElseIf Me.optHeadingNumberFullContext.Value Then
        varRefKind = wdNumberFullContext
      End If
      If blnAltEscPressed = False Then
        On Error Resume Next
        Selection.InsertCrossReference _
          ReferenceType:=wdRefTypeHeading, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=m_Items(varClickHeadings + 1), _
          InsertAsHyperlink:=True, _
          IncludePosition:=False ' IncludePosition это принудительная вставка выше/ниже вместо.
        If Err.Number <> 0 Then
            MsgBox "Нельзя вставлять ссылки на пустые абзацы!" & _
              vbCrLf & "Используйте спецзаголовок или режим LISTNUM." & _
              vbCrLf & _
              vbCrLf & "Примечание - Закладка вставленная на знак конца абзаца может распространяться на последующие абзацы, что может создать проблемы."
            Application.ScreenUpdating = True
            Exit Sub
        End If
        On Error GoTo 0
        If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
          Call ProcessHeadingRefBookmark1
        End If
        If blnHideLabel Then
          Call InsertT(vInitialFontSize, vInitialFontName)
        Else
          Call InsertT(vInitialFontSize, vInitialFontName, True)
        End If
        ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
      ElseIf blnAltEscPressed = True Then
        Dim blnShowDocumentMap
        blnShowDocumentMap = ActiveWindow.DocumentMap
        ActiveWindow.DocumentMap = False
        Selection.EndKey Unit:=wdStory
        ActiveDocument.GoTo(wdGoToHeading, wdGoToAbsolute, m_Items(varClickHeadings + 1)).Select
        Selection.MoveEnd WdUnits.wdLine, 1
        Selection.Collapse
        ActiveWindow.DocumentMap = blnShowDocumentMap
      End If
      oApp.Activate
    End If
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
  Application.ScreenUpdating = True
End Sub
Sub ProcessRefBookmark(strFTE As String, blnNewBookmark As Boolean, vInitialFontSize, vInitialFontName)
Dim blnFieldCodesWereShowed As Boolean
  If ActiveWindow.View.ShowFieldCodes = True Then
    blnFieldCodesWereShowed = True
    ActiveWindow.View.ShowFieldCodes = False
  Else
    blnFieldCodesWereShowed = False
  End If
Dim blnInsertCaptionSuffix As Variant
  Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, blnInsertCaptionSuffix)
Dim varCaptionSuffix As Variant
  Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
Dim strBookmarkName
Dim strBookmarkNameOld
Dim lngStart As Long, lngEnd As Long, lngStart2 As Long, lngEnd2 As Long
Dim oRng As Range
Dim k As Long
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.Fields.Update
  Selection.Fields.ToggleShowCodes
  Selection.Find.ClearFormatting
  Selection.Find.Replacement.ClearFormatting
  With Selection.Find
    .Text = "REF * "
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
Dim lngRefStart As Long, lngRefEnd As Long
Dim rngRef As Range
    lngRefStart = Selection.Range.Start + 4
    lngRefEnd = Selection.Range.End
    Set rngRef = ActiveDocument.Range(Start:=lngRefStart, End:=lngRefEnd)
    rngRef.Select
    strBookmarkName = Selection.Text
Dim rngBkMk As Range
    Set rngBkMk = ActiveDocument.Bookmarks(strBookmarkName).Range
    ActiveDocument.Bookmarks.ShowHidden = True
Dim BkMkCount
    BkMkCount = rngBkMk.Bookmarks.Count
Dim blnBookmarkExist
  blnBookmarkExist = False
    rngBkMk.Fields.ToggleShowCodes
    lngEnd2 = rngBkMk.End
    rngBkMk.StartOf Unit:=wdParagraph
    lngStart2 = rngBkMk.Start
    Dim x1, x2
      x1 = lngStart2
      x2 = lngEnd2
    Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2)
    rngBkMk.Find.ClearFormatting
    With rngBkMk.Find
      .Text = "^d SEQ"
      .Replacement.Text = ""
      .Forward = True
      .Wrap = wdFindStop
      .Format = False
      .MatchCase = False
      .MatchWholeWord = False
      .MatchWildcards = False
      .MatchSoundsLike = False
      .MatchAllWordForms = False
    End With
    If rngBkMk.Find.Execute Then
      lngEnd2 = rngBkMk.End
    End If
    Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2)
    rngBkMk.Find.ClearFormatting
    With rngBkMk.Find
      .Text = "^d STYLEREF"
      .Replacement.Text = ""
      .Forward = True
      .Wrap = wdFindStop
      .Format = False
      .MatchCase = False
      .MatchWholeWord = False
      .MatchWildcards = False
      .MatchSoundsLike = False
      .MatchAllWordForms = False
    End With
    If rngBkMk.Find.Execute Then
      Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2)
      rngBkMk.Find.Forward = False
      If strFTE = "F" Or strFTE = "T" Then
        rngBkMk.Find.Text = "^s"
      ElseIf strFTE = "E" Then
        rngBkMk.Find.Text = "("
      End If
      If rngBkMk.Find.Execute Then
        lngStart2 = rngBkMk.End
        Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2)
      Else
      End If
        If BkMkCount = 1 And blnNewBookmark = True Then
          If ActiveDocument.Bookmarks.Exists(strBookmarkName) Then
            ActiveDocument.Bookmarks(strBookmarkName).Delete
          End If
          ActiveDocument.Bookmarks.Add Range:=rngBkMk, Name:=strBookmarkName
        Else
          On Error GoTo LineBookmarkError
          For k = 1 To BkMkCount
            If rngBkMk.Bookmarks(k).Start = lngStart2 And rngBkMk.Bookmarks(k).End = lngEnd2 Then
              strBookmarkNameOld = rngBkMk.Bookmarks(k).Name
              blnBookmarkExist = True
              If blnNewBookmark = True Then
                ActiveDocument.Bookmarks(strBookmarkName).Delete
              End If
              GoTo Line1
            End If
          Next k
LineBookmarkError:
          On Error GoTo 0
          Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2)
          If blnNewBookmark = True Then
            If ActiveDocument.Bookmarks.Exists(strBookmarkName) Then
              ActiveDocument.Bookmarks(strBookmarkName).Delete
            End If
            ActiveDocument.Bookmarks.Add Range:=rngBkMk, Name:=strBookmarkName
          Else
            blnBookmarkExist = True
            strBookmarkNameOld = strBookmarkName & "_2"
            If ActiveDocument.Bookmarks.Exists(strBookmarkNameOld) Then
              ActiveDocument.Bookmarks(strBookmarkNameOld).Delete
            End If
            ActiveDocument.Bookmarks.Add Range:=rngBkMk, Name:=strBookmarkNameOld
          End If
        End If
    Else
      On Error Resume Next
      Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2 + 1)
      If Err.Number <> 0 Then
        Err.Number = 0
      End If
      On Error GoTo 0
      rngBkMk.Find.Text = "^d SEQ"
      If rngBkMk.Find.Execute Then
        lngStart2 = rngBkMk.Start
        lngEnd2 = rngBkMk.End
        Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2)
        If BkMkCount = 1 And blnNewBookmark = True Then
          If ActiveDocument.Bookmarks.Exists(strBookmarkName) Then
            ActiveDocument.Bookmarks(strBookmarkName).Delete
          End If
          ActiveDocument.Bookmarks.Add Range:=rngBkMk, Name:=strBookmarkName
        Else
          For k = 1 To rngBkMk.Bookmarks.Count
              If rngBkMk.Bookmarks(k).Start = lngStart2 And rngBkMk.Bookmarks(k).End = lngEnd2 Then
                strBookmarkNameOld = rngBkMk.Bookmarks(k).Name
              blnBookmarkExist = True
              If blnNewBookmark = True Then
                ActiveDocument.Bookmarks(strBookmarkName).Delete
              End If
              GoTo Line1
            End If
          Next k
          Set rngBkMk = ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2)
          If blnNewBookmark = True Then
            If ActiveDocument.Bookmarks.Exists(strBookmarkName) Then
              ActiveDocument.Bookmarks(strBookmarkName).Delete
            End If
            ActiveDocument.Bookmarks.Add Range:=rngBkMk, Name:=strBookmarkName
          Else
            blnBookmarkExist = True
            strBookmarkNameOld = strBookmarkName & "_2"
            If ActiveDocument.Bookmarks.Exists(strBookmarkNameOld) Then
              ActiveDocument.Bookmarks(strBookmarkNameOld).Delete
            End If
            ActiveDocument.Bookmarks.Add Range:=rngBkMk, Name:=strBookmarkNameOld
          End If
        End If
      End If
    End If
Line1:
  Else
    MsgBox "Странно, в перекрестной ссылке не найдено слово REF. Завершение."
    Exit Sub
  End If
  ActiveDocument.Range(Start:=x1, End:=x2).Fields.ToggleShowCodes
  If blnFieldCodesWereShowed = True Then ActiveWindow.View.ShowFieldCodes = True
  If blnBookmarkExist = False Then
    oRng.Select
  Else
    rngRef.Select
    Selection.TypeText Text:=strBookmarkNameOld
    oRng.Select
  End If
  Selection.TypeBackspace
  Selection.Collapse
  Selection.Delete Unit:=wdCharacter, Count:=1
  If blnBookmarkExist = True Then
    Call InsertField("REF " & strBookmarkNameOld & " \h  \* MERGEFORMAT")
  Else
    Call InsertField("REF " & strBookmarkName & " \h  \* MERGEFORMAT")
  End If
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Characters(1).Select
  Selection.ClearFormatting
Dim blnClearRef As Variant
  Call DefineWordVariable(True, wv_ClearRef, g_blnDefaultClearRef, blnClearRef)
  If blnClearRef = False Then
    Selection.Font.Size = vInitialFontSize
    Selection.Font.Name = vInitialFontName
  End If
  Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub
Private Sub ListBoxFigures_Click()
Application.ScreenUpdating = False
Dim varRefKind
Dim blnHideLabel As Boolean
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
Dim blnAltEscPressed As Boolean
Dim blnCtrlPressed As Boolean
Dim blnShiftPressed As Boolean
  If KeyPressed(VK_MENU) Or KeyPressed(VK_ESCAPE) Then blnAltEscPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
  If AllowToInsertRef Then
    If blnAltEscPressed Then
      Selection.Collapse
    End If
    Dim vInitialFontSize, vInitialFontName
    vInitialFontSize = Selection.Characters(1).Font.Size
    vInitialFontName = Selection.Characters(1).Font.Name
    If (Me.chkInsertSpace.Value And blnCtrlPressed = False) _
    Or (Me.chkInsertSpace.Value = False And blnCtrlPressed = True) Then
      If blnAltEscPressed = False Then Selection.TypeText Text:=" "
    End If
    blnHideLabel = False
    If Me.optFigureOnlyNumber.Value Then
      varRefKind = wdEntireCaption
      blnHideLabel = True
    ElseIf Me.optFigurePageNumber.Value Then
      varRefKind = wdPageNumber
    ElseIf Me.optFigurePosition.Value Then
      varRefKind = wdPosition
    ElseIf Me.optFigureEntireCaption.Value Then
      varRefKind = wdEntireCaption
    ElseIf Me.optFigureOnlyLabelAndNumber.Value Then
      varRefKind = wdOnlyLabelAndNumber
    ElseIf Me.optFigureOnlyCaptionText.Value Then
      varRefKind = wdOnlyCaptionText
    End If
    If blnAltEscPressed Then
      varRefKind = wdEntireCaption
    End If
    Dim blnHiddenBookmarksWereShowed
    If ActiveDocument.Bookmarks.ShowHidden = True Then
      blnHiddenBookmarksWereShowed = True
    End If
    ActiveDocument.Bookmarks.ShowHidden = False
    ActiveDocument.Bookmarks.ShowHidden = True
    Dim lngBookmarksCount As Long
    lngBookmarksCount = ActiveDocument.Bookmarks.Count
    Call MemoryNumberOfFTE(True, _
          lngNumFigures1, _
          lngNumFigures2, _
          lngNumFigures3, _
          lngNumTables1, _
          lngNumTables2, _
          lngNumTables3, _
          lngNumEquations1, _
          lngNumEquations2, _
          lngNumEquations3)
    varClickFigures = ListBoxFigures.ListIndex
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
  Dim lngNumFiguresP2 As Long
  Dim lngNumFiguresP3 As Long
  If lngNumFigures2 > 0 Then
    lngNumFiguresP2 = lngNumFigures2 + 1
  Else
    lngNumFiguresP2 = 0
  End If
  If lngNumFigures3 > 0 Then
    lngNumFiguresP3 = lngNumFigures3 + 1
  Else
    lngNumFiguresP3 = 0
  End If
    If blnAltEscPressed = False Then
      If varClickFigures <= (lngNumFigures1 - 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelFigure1, _
              varRefKind, _
              varClickFigures + 1, _
              g_strCurrentTextLabelFigure, _
              blnHideLabel, _
              "F", _
              vInitialFontSize, _
              vInitialFontName)
      ElseIf varClickFigures >= (lngNumFigures1 + 1) _
      And varClickFigures <= (lngNumFigures1 + lngNumFiguresP2 - 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelFigure2, _
              varRefKind, _
              varClickFigures - lngNumFigures1, _
              g_strCurrentTextLabelFigure, _
              blnHideLabel, _
              "F", _
              vInitialFontSize, _
              vInitialFontName)
      ElseIf varClickFigures >= (lngNumFigures1 + lngNumFiguresP2 + 1) _
      And varClickFigures <= (lngNumFigures1 + lngNumFiguresP2 + lngNumFiguresP3 - 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelFigure1A, _
              varRefKind, _
              varClickFigures - lngNumFigures1 - lngNumFiguresP2, _
              g_strCurrentTextLabelFigure, _
              blnHideLabel, _
              "F", _
              vInitialFontSize, _
              vInitialFontName)
      ElseIf varClickFigures >= (lngNumFigures1 + lngNumFiguresP2 + lngNumFiguresP3 + 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelFigure2A, _
              varRefKind, _
              varClickFigures - lngNumFigures1 - lngNumFiguresP2 - lngNumFiguresP3, _
              g_strCurrentTextLabelFigure, _
              blnHideLabel, _
              "F", _
              vInitialFontSize, _
              vInitialFontName)
      Else
        Application.ScreenUpdating = True
        Exit Sub
      End If
    ElseIf blnAltEscPressed = True Then
      If varClickFigures <= (lngNumFigures1 - 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelFigure1, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickFigures + 1, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      ElseIf varClickFigures >= (lngNumFigures1 + 1) _
      And varClickFigures <= (lngNumFigures1 + lngNumFiguresP2 - 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelFigure2, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickFigures - lngNumFigures1, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      ElseIf varClickFigures >= (lngNumFigures1 + lngNumFiguresP2 + 1) _
      And varClickFigures <= (lngNumFigures1 + lngNumFiguresP2 + lngNumFiguresP3 - 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelFigure1A, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickFigures - lngNumFigures1 - lngNumFiguresP2, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      ElseIf varClickFigures >= (lngNumFigures1 + lngNumFiguresP2 + lngNumFiguresP3 + 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelFigure2A, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickFigures - lngNumFigures1 - lngNumFiguresP2 - lngNumFiguresP3, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      Else
        Application.ScreenUpdating = True
        Exit Sub
      End If
      Call RemoveRef(lngBookmarksCount, "HomeKey")
      Selection.Collapse
    End If
    ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
    oApp.Activate
    If blnMainTextStory = False Then
      Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      Selection.Cut
      Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
      If vSeek = wdSeekCurrentPageHeader Then
        ActiveWindow.ActivePane.View.SeekView = vSeek
      End If
      R.Select
      Selection.Paste
    End If
    Call CheckTextBeforeRefFT("Table")
  End If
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
  Application.ScreenUpdating = True
End Sub
Private Sub ListBoxTables_Click()
  Application.ScreenUpdating = False
  Dim blnAltEscPressed As Boolean
  Dim blnCtrlPressed As Boolean
  Dim blnShiftPressed As Boolean
  If KeyPressed(VK_MENU) Or KeyPressed(VK_ESCAPE) Then blnAltEscPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
  Dim varRefKind
  Dim blnHideLabel As Boolean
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
  If AllowToInsertRef Then
    If blnAltEscPressed Then
      Selection.Collapse
    End If
    Dim vInitialFontSize, vInitialFontName
    vInitialFontSize = Selection.Characters(1).Font.Size
    vInitialFontName = Selection.Characters(1).Font.Name
    If (Me.chkInsertSpace.Value And blnCtrlPressed = False) _
    Or (Me.chkInsertSpace.Value = False And blnCtrlPressed = True) Then
      If blnAltEscPressed = False Then
        Selection.TypeText Text:=" "
      End If
    End If
    blnHideLabel = False
    If Me.optTableOnlyNumber.Value Then
      varRefKind = wdEntireCaption
      blnHideLabel = True
    ElseIf Me.optTablePageNumber.Value Then
      varRefKind = wdPageNumber
    ElseIf Me.optTablePosition.Value Then
      varRefKind = wdPosition
    ElseIf Me.optTableEntireCaption.Value Then
      varRefKind = wdEntireCaption
    ElseIf Me.optTableOnlyLabelAndNumber.Value Then
      varRefKind = wdOnlyLabelAndNumber
    ElseIf Me.optTableOnlyCaptionText.Value Then
      varRefKind = wdOnlyCaptionText
    End If
    If blnAltEscPressed Then
      varRefKind = wdEntireCaption
    End If
    Dim blnHiddenBookmarksWereShowed
    If ActiveDocument.Bookmarks.ShowHidden = True Then
      blnHiddenBookmarksWereShowed = True
    End If
    ActiveDocument.Bookmarks.ShowHidden = False
    ActiveDocument.Bookmarks.ShowHidden = True
    Dim lngBookmarksCount As Long
    lngBookmarksCount = ActiveDocument.Bookmarks.Count
    Call MemoryNumberOfFTE(True, _
          lngNumFigures1, _
          lngNumFigures2, _
          lngNumFigures3, _
          lngNumTables1, _
          lngNumTables2, _
          lngNumTables3, _
          lngNumEquations1, _
          lngNumEquations2, _
          lngNumEquations3)
    varClickTables = ListBoxTables.ListIndex
    Dim lngPageNumber
    lngPageNumber = Selection.Information(wdActiveEndPageNumber)
    Dim vSeek
    Dim rngInitial As Range
    Dim rAnchor As Range
    Dim blnMainTextStory
      blnMainTextStory = False
    Set rngInitial = Selection.Range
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
      If rngInitial.Information(wdHeaderFooterType) = 1 _
      Or rngInitial.Information(wdHeaderFooterType) = 3 Then
        lngPageNumber = lngPageNumber + 1
      End If
      ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    End If
    Dim lngNumTablesP2 As Long
    Dim lngNumTablesP3 As Long
    If lngNumTables2 > 0 Then
      lngNumTablesP2 = lngNumTables2 + 1
    Else
      lngNumTablesP2 = 0
    End If
    If lngNumTables3 > 0 Then
      lngNumTablesP3 = lngNumTables3 + 1
    Else
      lngNumTablesP3 = 0
    End If
    If blnAltEscPressed = False Then
      If varClickTables <= (lngNumTables1 - 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelTable1, _
              varRefKind, _
              varClickTables + 1, _
              g_strCurrentTextLabelTable, _
              blnHideLabel, _
              "T", _
              vInitialFontSize, _
              vInitialFontName)
      ElseIf varClickTables >= (lngNumTables1 + 1) _
      And varClickTables <= (lngNumTables1 + lngNumTablesP2 - 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelTable2, _
              varRefKind, _
              varClickTables - lngNumTables1, _
              g_strCurrentTextLabelTable, _
              blnHideLabel, _
              "T", _
              vInitialFontSize, _
              vInitialFontName)
      ElseIf varClickTables >= (lngNumTables1 + lngNumTablesP2 + 1) _
      And varClickTables <= (lngNumTables1 + lngNumTablesP2 + lngNumTablesP3 - 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelTable1A, _
              varRefKind, _
              varClickTables - lngNumTables1 - lngNumTablesP2, _
              g_strCurrentTextLabelTable, _
              blnHideLabel, _
              "T", _
              vInitialFontSize, _
              vInitialFontName)
      ElseIf varClickTables >= (lngNumTables1 + lngNumTablesP2 + lngNumTablesP3 + 1) Then
        Call InsertReferenceFTE( _
              g_strCaptionLabelTable2A, _
              varRefKind, _
              varClickTables - lngNumTables1 - lngNumTablesP2 - lngNumTablesP3, _
              g_strCurrentTextLabelTable, _
              blnHideLabel, _
              "T", _
              vInitialFontSize, _
              vInitialFontName)
      Else
        Application.ScreenUpdating = True
        Exit Sub
      End If
    ElseIf blnAltEscPressed = True Then
      If varClickTables <= (lngNumTables1 - 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelTable1, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickTables + 1, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      ElseIf varClickTables >= (lngNumTables1 + 1) _
      And varClickTables <= (lngNumTables1 + lngNumTablesP2 - 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelTable2, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickTables - lngNumTables1, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      ElseIf varClickTables >= (lngNumTables1 + lngNumTablesP2 + 1) _
      And varClickTables <= (lngNumTables1 + lngNumTablesP2 + lngNumTablesP3 - 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelTable1A, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickTables - lngNumTables1 - lngNumTablesP2, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      ElseIf varClickTables >= (lngNumTables1 + lngNumTablesP2 + lngNumTablesP3 + 1) Then
        Selection.InsertCrossReference _
          ReferenceType:=g_strCaptionLabelTable2A, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varClickTables - lngNumTables1 - lngNumTablesP2 - lngNumTablesP3, _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
      Else
        Application.ScreenUpdating = True
        Exit Sub
      End If
      Call RemoveRef(lngBookmarksCount)
      Selection.Collapse
    End If
    ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
    oApp.Activate
    If blnMainTextStory = False Then
      Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      Selection.Cut
      Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
      If vSeek = wdSeekCurrentPageHeader Then
        ActiveWindow.ActivePane.View.SeekView = vSeek
      End If
      rngInitial.Select
      Selection.Paste
    End If
    Call CheckTextBeforeRefFT("Figure")
  End If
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
  Application.ScreenUpdating = True
End Sub
Private Sub ListBoxEquations_Click()
Application.ScreenUpdating = False
Dim varRefKind
Dim blnHideLabel As Boolean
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
Dim blnAltEscPressed As Boolean
Dim blnCtrlPressed As Boolean
Dim blnShiftPressed As Boolean
  If KeyPressed(VK_MENU) Or KeyPressed(VK_ESCAPE) Then blnAltEscPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
  If AllowToInsertRef Then
      If blnAltEscPressed Then
        Selection.Collapse
      End If
    Dim vInitialFontSize, vInitialFontName
      vInitialFontSize = Selection.Characters(1).Font.Size
      vInitialFontName = Selection.Characters(1).Font.Name
      If (Me.chkInsertSpace.Value And blnCtrlPressed = False) _
      Or (Me.chkInsertSpace.Value = False And blnCtrlPressed = True) Then
        If blnAltEscPressed = False Then Selection.TypeText Text:=" "
      End If
      blnHideLabel = False
      If Me.optEquationOnlyNumber.Value Then
          varRefKind = wdEntireCaption
          blnHideLabel = True
      ElseIf Me.optEquationPageNumber.Value Then
          varRefKind = wdPageNumber
      ElseIf Me.optEquationPosition.Value Then
          varRefKind = wdPosition
      ElseIf Me.optEquationEntireCaption.Value Then
          varRefKind = wdEntireCaption
      ElseIf Me.optEquationOnlyLabelAndNumber.Value Then
          varRefKind = wdOnlyLabelAndNumber
      ElseIf Me.optEquationOnlyCaptionText.Value Then
          varRefKind = wdOnlyCaptionText
      End If
      If blnHideLabel = True Then
        If (Me.chkInsertBracketsForEq.Value And blnShiftPressed = False) _
        Or (Me.chkInsertBracketsForEq.Value = False And blnShiftPressed = True) Then
          If blnAltEscPressed = False Then Selection.TypeText Text:="("
        End If
      End If
      If blnAltEscPressed Then
        varRefKind = wdEntireCaption
      End If
      Dim blnHiddenBookmarksWereShowed
      If ActiveDocument.Bookmarks.ShowHidden = True Then
        blnHiddenBookmarksWereShowed = True
      End If
      ActiveDocument.Bookmarks.ShowHidden = False
      ActiveDocument.Bookmarks.ShowHidden = True
      Dim lngBookmarksCount As Long
      lngBookmarksCount = ActiveDocument.Bookmarks.Count
      Call MemoryNumberOfFTE(True, _
            lngNumFigures1, _
            lngNumFigures2, _
            lngNumFigures3, _
            lngNumTables1, _
            lngNumTables2, _
            lngNumTables3, _
            lngNumEquations1, _
            lngNumEquations2, _
            lngNumEquations3)
      varClickEquations = ListBoxEquations.ListIndex
    Dim blnSpaceAfterRef
      If Selection.Characters(1) = " " Then
        blnSpaceAfterRef = True
      End If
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
Dim lngNumEquationsP2 As Long
Dim lngNumEquationsP3 As Long
  If lngNumEquations2 > 0 Then
    lngNumEquationsP2 = lngNumEquations2 + 1
  Else
    lngNumEquationsP2 = 0
  End If
  If lngNumEquations3 > 0 Then
    lngNumEquationsP3 = lngNumEquations3 + 1
  Else
    lngNumEquationsP3 = 0
  End If
      If blnAltEscPressed = False Then
        If varClickEquations <= (lngNumEquations1 - 1) Then
          Call InsertReferenceFTE( _
                g_strCaptionLabelEquation1, _
                varRefKind, _
                varClickEquations + 1, _
                VBA.Left(g_strTextLabelEquation, 1), _
                blnHideLabel, _
                "E", _
                vInitialFontSize, _
                vInitialFontName)
        ElseIf varClickEquations >= (lngNumEquations1 + 1) _
        And varClickEquations <= (lngNumEquations1 + lngNumEquationsP2 - 1) Then
          Call InsertReferenceFTE( _
                g_strCaptionLabelEquation2, _
                varRefKind, _
                varClickEquations - lngNumEquations1, _
                VBA.Left(g_strTextLabelEquation, 1), _
                blnHideLabel, _
                "E", _
                vInitialFontSize, _
                vInitialFontName)
        ElseIf varClickEquations >= (lngNumEquations1 + lngNumEquationsP2 + 1) _
        And varClickEquations <= (lngNumEquations1 + lngNumEquationsP2 + lngNumEquationsP3 - 1) Then
          Call InsertReferenceFTE( _
                g_strCaptionLabelEquation1A, _
                varRefKind, _
                varClickEquations - lngNumEquations1 - lngNumEquationsP2, _
                VBA.Left(g_strTextLabelEquation, 1), _
                blnHideLabel, _
                "E", _
                vInitialFontSize, _
                vInitialFontName)
        ElseIf varClickEquations >= (lngNumEquations1 + lngNumEquationsP2 + lngNumEquationsP3 + 1) Then
          Call InsertReferenceFTE( _
                g_strCaptionLabelEquation2A, _
                varRefKind, _
                varClickEquations - lngNumEquations1 - lngNumEquationsP2 - lngNumEquationsP3, _
                VBA.Left(g_strTextLabelEquation, 1), _
                blnHideLabel, _
                "E", _
                vInitialFontSize, _
                vInitialFontName)
        Else
          Application.ScreenUpdating = True
          Exit Sub
        End If
        ElseIf blnAltEscPressed = True Then
          If varClickEquations <= (lngNumEquations1 - 1) Then
            Selection.InsertCrossReference _
              ReferenceType:=g_strCaptionLabelEquation1, _
              ReferenceKind:=varRefKind, _
              ReferenceItem:=varClickEquations + 1, _
              InsertAsHyperlink:=True, _
              IncludePosition:=False
          ElseIf varClickEquations >= (lngNumEquations1 + 1) _
          And varClickEquations <= (lngNumEquations1 + lngNumEquationsP2 - 1) Then
            Selection.InsertCrossReference _
              ReferenceType:=g_strCaptionLabelEquation2, _
              ReferenceKind:=varRefKind, _
              ReferenceItem:=varClickEquations - lngNumEquations1, _
              InsertAsHyperlink:=True, _
              IncludePosition:=False
          ElseIf varClickEquations >= (lngNumEquations1 + lngNumEquationsP2 + 1) _
          And varClickEquations <= (lngNumEquations1 + lngNumEquationsP2 + lngNumEquationsP3 - 1) Then
            Selection.InsertCrossReference _
              ReferenceType:=g_strCaptionLabelEquation1A, _
              ReferenceKind:=varRefKind, _
              ReferenceItem:=varClickEquations - lngNumEquations1 - lngNumEquationsP2, _
              InsertAsHyperlink:=True, _
              IncludePosition:=False
          ElseIf varClickEquations >= (lngNumEquations1 + lngNumEquationsP2 + lngNumEquationsP3 + 1) Then
            Selection.InsertCrossReference _
              ReferenceType:=g_strCaptionLabelEquation2A, _
              ReferenceKind:=varRefKind, _
              ReferenceItem:=varClickEquations - lngNumEquations1 - lngNumEquationsP2 - lngNumEquationsP3, _
              InsertAsHyperlink:=True, _
              IncludePosition:=False
          Else
            Application.ScreenUpdating = True
            Exit Sub
          End If
          Call RemoveRef(lngBookmarksCount)
          Selection.Collapse
        End If
        ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
        oApp.Activate
        If blnMainTextStory = False Then
          Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
          Selection.Cut
          Selection.GoTo What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=lngPageNumber
          If vSeek = wdSeekCurrentPageHeader Then
            ActiveWindow.ActivePane.View.SeekView = vSeek
          End If
          R.Select
          Selection.Paste
        End If
        If blnHideLabel = True Then
          If (Me.chkInsertBracketsForEq.Value And blnShiftPressed = False) _
          Or (Me.chkInsertBracketsForEq.Value = False And blnShiftPressed = True) Then
            If blnAltEscPressed = False Then Selection.TypeText Text:=")"
            If blnSpaceAfterRef Then
              Selection.TypeText Text:=" "
              Selection.MoveLeft Unit:=wdCharacter, Count:=1
            End If
          End If
        End If
    End If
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
Application.ScreenUpdating = True
End Sub
Private Sub ListBoxLiterature_Click()
Application.ScreenUpdating = False
Dim varRefKind
Dim blnHideLabel As Boolean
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
Dim blnAltEscPressed As Boolean
Dim blnCtrlPressed As Boolean
Dim blnShiftPressed As Boolean
  If KeyPressed(VK_MENU) Or KeyPressed(VK_ESCAPE) Then blnAltEscPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
  If AllowToInsertRef Then
    If blnAltEscPressed Then
      Selection.Collapse
    End If
  Dim vInitialFontSize, vInitialFontName
    vInitialFontSize = Selection.Characters(1).Font.Size
    vInitialFontName = Selection.Characters(1).Font.Name
    If (Me.chkInsertSpace.Value And blnCtrlPressed = False) _
    Or (Me.chkInsertSpace.Value = False And blnCtrlPressed = True) Then
      If blnAltEscPressed = False Then Selection.TypeText Text:=" "
    End If
    If (Me.chkInsertBracketsForBibl.Value And blnShiftPressed = False) _
    Or (Me.chkInsertBracketsForBibl.Value = False And blnShiftPressed = True) Then
      If blnAltEscPressed = False Then Selection.TypeText Text:="["
    End If
    blnHideLabel = False
    If Me.optLiteratureOnlyNumber.Value Then
        varRefKind = wdContentText
        blnHideLabel = True
    ElseIf Me.optLiteraturePageNumber.Value Then
        varRefKind = wdPageNumber
    ElseIf Me.optLiteraturePosition.Value Then
        varRefKind = wdPosition
    ElseIf Me.optLiteratureContentText.Value Then
        varRefKind = wdContentText
    ElseIf Me.optLiteratureNumberNoContext.Value Then
        varRefKind = wdNumberNoContext
    ElseIf Me.optLiteratureNumberFullContext.Value Then
        varRefKind = wdNumberFullContext
    End If
    If blnAltEscPressed Then
      varRefKind = wdContentText
    End If
    varClickLiterature = ListBoxLiterature.ListIndex
    Call MemoryRefItemsLiterature(True, m_Items)
    Dim blnHiddenBookmarksWereShowed
    If ActiveDocument.Bookmarks.ShowHidden = True Then
      blnHiddenBookmarksWereShowed = True
    End If
    ActiveDocument.Bookmarks.ShowHidden = False
    ActiveDocument.Bookmarks.ShowHidden = True
    Dim lngBookmarksCount As Long
    lngBookmarksCount = ActiveDocument.Bookmarks.Count
    On Error Resume Next
    Selection.InsertCrossReference _
      ReferenceType:=wdRefTypeNumberedItem, _
      ReferenceKind:=varRefKind, _
      ReferenceItem:=m_Items(varClickLiterature + 1), _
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
        ReferenceItem:=m_Items(varClickLiterature + 1), _
        InsertAsHyperlink:=True, _
        IncludePosition:=False, _
        SeparateNumbers:=False, _
        SeparatorString:=" "
      ActiveDocument.Paragraphs.Last.Range.Delete
      If Err.Number <> 0 Then
          MsgBox "Нельзя вставлять ссылки на пустые абзацы!" & _
            vbCrLf & "Используйте спецзаголовок или режим LISTNUM." & _
            vbCrLf & _
            vbCrLf & "Примечание - Закладка вставленная на знак конца абзаца может распространяться на последующие абзацы, что может создать проблемы."
          Application.ScreenUpdating = True
          Exit Sub
      End If
    End If
    On Error GoTo 0
    If blnAltEscPressed = False Then
      If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
        Call ProcessHeadingRefBookmark1
      End If
      If blnHideLabel Then
        Call ReplaceH(vInitialFontSize, vInitialFontName)
      Else
        Call ReplaceH(vInitialFontSize, vInitialFontName, True)
      End If
    ElseIf blnAltEscPressed = True Then
      Call RemoveRef(lngBookmarksCount)
      Selection.Collapse
    End If
    ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
    oApp.Activate
    If (Me.chkInsertBracketsForBibl.Value And blnShiftPressed = False) _
    Or (Me.chkInsertBracketsForBibl.Value = False And blnShiftPressed = True) Then
      If blnAltEscPressed = False Then Selection.TypeText Text:="]"
    End If
  End If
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
Application.ScreenUpdating = True
End Sub
Private Sub ListBoxNumberedItem_Click()
  Dim blnAltEscPressed As Boolean
  Dim blnCtrlPressed As Boolean
  Dim blnShiftPressed As Boolean
  If KeyPressed(VK_MENU) Or KeyPressed(VK_ESCAPE) Then blnAltEscPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
  Application.ScreenUpdating = False
  Dim varRefKind
  Dim blnHideLabel As Boolean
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
  If AllowToInsertRef Then
    Dim sFieldCode As String
    Dim sBookmark As String
    Dim sLeftFieldCode As String
    varClickNumberedItem = ListBoxNumberedItem.ListIndex
    Call MemoryRefItemsNumberedItem(True, m_Items)
    If Me.chkTOC_Heading.Value = True _
    And blnAltEscPressed = False Then 'флажки синхронны, поэтому проверяю только первый
      Selection.InsertCrossReference _
        ReferenceType:=wdRefTypeNumberedItem, _
        ReferenceKind:=wdContentText, _
        ReferenceItem:=m_Items(varClickNumberedItem + 1), _
        InsertAsHyperlink:=True, _
        IncludePosition:=False
      Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      sFieldCode = Selection.Fields(1).Code.Text
      Dim sTextToDisplay As String
      sTextToDisplay = Selection.Range.Fields(1).result
      Dim sList As String
      sList = VBA.LTrim(ListBoxHeadings.List(varClickHeadings, 0))
      Dim blnNoListnum As Boolean
      If VBA.Left(sList, 10) <> VBA.Left(sTextToDisplay, 10) Then
        blnNoListnum = True
        Selection.Collapse wdCollapseStart
        Selection.InsertCrossReference _
          ReferenceType:=wdRefTypeHeading, _
          ReferenceKind:=wdNumberFullContext, _
          ReferenceItem:=m_Items(varClickHeadings + 1), _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        sLeftFieldCode = Selection.Fields(1).Code.Text
        Dim sLeftTextToDisplay As String
        sLeftTextToDisplay = Selection.Range.Fields(1).result
        sBookmark = fncGetBookmark(sLeftFieldCode)
        Selection.Fields(1).Code.Text = " HYPERLINK \l """ & sBookmark & """ "
        sLeftTextToDisplay = fncGetTextToDisplay(sLeftTextToDisplay, blnNoListnum)
        Selection.Range.Hyperlinks(1).TextToDisplay = sLeftTextToDisplay
        Selection.Collapse wdCollapseEnd
        Selection.TypeText " "
        Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      End If
      If InStr(sTextToDisplay, VBA.Chr(11)) > 0 _
        Or sTextToDisplay = "Обязательное" _
        Or sTextToDisplay = "Справочное" _
        Or sTextToDisplay = "Рекомендуемое" Then
        sBookmark = fncGetBookmark(sFieldCode)
        Selection.Fields(1).Code.Text = " HYPERLINK \l """ & sBookmark & """ "
        If Me.chkDeleteAppendixStatusFromTOC = True Then
          sTextToDisplay = fncGetTextToDisplay(sTextToDisplay, blnNoListnum)
        Else
          sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), " ")
        End If
        Selection.Range.Hyperlinks(1).TextToDisplay = sTextToDisplay
      End If
      Selection.Collapse wdCollapseEnd
      If Me.chkTwoParTOC = True _
      And sBookmark <> "" Then 'второе условие нужно, т.к. если нет разрывов раздела, то sBookmark = ""
        Dim blnResume As Boolean
        Call ProcessHeadingRefBookmark2(sBookmark, blnResume, blnNoListnum)
      End If
      Selection.TypeText Text:=vbTab
      sFieldCode = VBA.Trim(sFieldCode)
      sFieldCode = Replace(sFieldCode, "REF", "PAGEREF")
      Call ReopenHeaderFooterDialog
      Dim k As Integer
      k = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
      If k = 0 Then
        Selection.Fields.Add Range:=Selection.Range, _
          Type:=wdFieldEmpty, _
          Text:=VBA.Trim(sFieldCode), _
          PreserveFormatting:=False
      Else
        sFieldCode = "{ = { " & sFieldCode & " }-{ PAGEREF s" & k & " } }"
        Call CreateWordField(sFieldCode)
      End If
      Dim iLevel As Integer
      Dim sListItem As String
      sListItem = Me.ListBoxNumberedItem.List(varClickNumberedItem)
      Call GetRefLevel(sListItem, iLevel, False)
      Select Case iLevel
        Case 1
          If VBA.UCase(sTextToDisplay) Like "ПРИЛОЖЕНИЕ*" Then
            Call ApplyIfExistStyle(g_strStyleBwtTOCA1ru)
          ElseIf VBA.UCase(sTextToDisplay) Like "APPENDIX*" Then
            Call ApplyIfExistStyle(g_strStyleBwtTOCA1en)
          Else
            Call ApplyIfExistStyle(g_strStyleBwtTOC1)
          End If
        Case 2
          Call ApplyIfExistStyle(g_strStyleBwtTOC2)
        Case 3
          Call ApplyIfExistStyle(g_strStyleBwtTOC3)
        Case 4
          Call ApplyIfExistStyle(g_strStyleBwtTOC4)
        Case 5
          Call ApplyIfExistStyle(g_strStyleBwtTOC5)
        Case 7
          Call ApplyIfExistStyle(g_strStyleBwtTOC1)
        Case 8
          Call ApplyIfExistStyle(g_strStyleBwtTOC2)
        Case 9
          Call ApplyIfExistStyle(g_strStyleBwtTOC3)
      End Select
      Selection.Paragraphs(1).Range.Font.Italic = False
      Selection.TypeParagraph
      oApp.Activate
      Application.ScreenUpdating = True
      Exit Sub
    End If
    If blnAltEscPressed Then
      Selection.Collapse
    End If
    Dim vInitialFontSize, vInitialFontName
    vInitialFontSize = Selection.Characters(1).Font.Size
    vInitialFontName = Selection.Characters(1).Font.Name
    If (Me.chkInsertSpace.Value And blnCtrlPressed = False) _
    Or (Me.chkInsertSpace.Value = False And blnCtrlPressed = True) Then
      If blnAltEscPressed = False Then Selection.TypeText Text:=" "
    End If
    blnHideLabel = False
    If Me.optNumberedItemOnlyNumber.Value Then
      varRefKind = wdContentText
      blnHideLabel = True
    ElseIf Me.optNumberedItemPageNumber.Value Then
      varRefKind = wdPageNumber
    ElseIf Me.optNumberedItemPosition.Value Then
      varRefKind = wdPosition
    ElseIf Me.optNumberedItemContentText.Value Then
      varRefKind = wdContentText
    ElseIf Me.optNumberedItemNumberNoContext.Value Then
      varRefKind = wdNumberNoContext
    ElseIf Me.optNumberedItemNumberFullContext.Value Then
      varRefKind = wdNumberFullContext
    End If
    If blnAltEscPressed Then
      varRefKind = wdContentText
    End If
    Dim blnHiddenBookmarksWereShowed
    If ActiveDocument.Bookmarks.ShowHidden = True Then
      blnHiddenBookmarksWereShowed = True
    End If
    ActiveDocument.Bookmarks.ShowHidden = False
    ActiveDocument.Bookmarks.ShowHidden = True
    Dim lngBookmarksCount As Long
    lngBookmarksCount = ActiveDocument.Bookmarks.Count
    On Error Resume Next
    Selection.InsertCrossReference _
      ReferenceType:=wdRefTypeNumberedItem, _
      ReferenceKind:=varRefKind, _
      ReferenceItem:=m_Items(varClickNumberedItem + 1), _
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
        ReferenceItem:=m_Items(varClickNumberedItem + 1), _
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
    If blnAltEscPressed = False Then
        If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
          Call ProcessHeadingRefBookmark1
        End If
      If blnHideLabel Then
        Call ReplaceH(vInitialFontSize, vInitialFontName)
      Else
        Call ReplaceH(vInitialFontSize, vInitialFontName, True)
      End If
    ElseIf blnAltEscPressed = True Then
      Call RemoveRef(lngBookmarksCount)
      Selection.Collapse
    End If
    ActiveDocument.Bookmarks.ShowHidden = blnHiddenBookmarksWereShowed
    oApp.Activate
  End If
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
  Application.ScreenUpdating = True
End Sub
Private Sub InsertT(vInitialFontSize, vInitialFontName, Optional blnOnlyMergeformat As Boolean)
        ActiveWindow.View.ShowFieldCodes = False
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Selection.Fields.ToggleShowCodes
        Selection.MoveRight Unit:=wdCharacter, Count:=1
        Selection.MoveLeft Unit:=wdCharacter, Count:=1
        If blnOnlyMergeformat = True Then
          Selection.TypeText Text:=" \* MERGEFORMAT "
        Else
          Selection.TypeText Text:="\t  \* MERGEFORMAT "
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
Private Sub RemoveRef(lngBookmarksCount As Long, Optional ByVal vHomeKey)
  ActiveWindow.View.ShowFieldCodes = False
  Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.Fields.ToggleShowCodes
  Selection.Find.ClearFormatting
  Selection.Find.Replacement.ClearFormatting
  With Selection.Find
    .Text = "REF * "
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
Dim lngRefStart As Long, lngRefEnd As Long
Dim rngRef As Range
    lngRefStart = Selection.Range.Start + 4
    lngRefEnd = Selection.Range.End
    Set rngRef = ActiveDocument.Range(Start:=lngRefStart, End:=lngRefEnd)
    rngRef.Select
Dim strBookmarkName As String
    strBookmarkName = Selection.Text
    Selection.Fields.Update
    Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Selection.Delete Unit:=wdCharacter, Count:=1
    If IsMissing(vHomeKey) Then
      Selection.EndKey Unit:=wdStory
    Else
      Selection.HomeKey Unit:=wdStory
    End If
    ActiveDocument.Bookmarks(strBookmarkName).Select
    Selection.Collapse
    Selection.StartOf Unit:=wdParagraph
    Selection.TypeText Text:="?"
    Selection.TypeBackspace
  End If
  If ActiveDocument.Bookmarks.Count > lngBookmarksCount Then
    ActiveDocument.Bookmarks(strBookmarkName).Delete
  End If
End Sub
Private Sub ListBoxBookmark_Click()
Application.ScreenUpdating = False
Dim varRefKind
Dim blnHideLabel As Boolean
Dim varBookmarkItems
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
Dim blnAltEscPressed As Boolean
Dim blnCtrlPressed As Boolean
Dim blnShiftPressed As Boolean
  If KeyPressed(VK_MENU) Or KeyPressed(VK_ESCAPE) Then blnAltEscPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
    If AllowToInsertRef Then
      varClickBookmark = ListBoxBookmark.ListIndex
      varBookmarkItems = ActiveDocument.GetCrossReferenceItems(wdRefTypeBookmark)
      If Me.chkTOC_Heading.Value = True _
      And blnAltEscPressed = False Then 'флажки синхронны, поэтому проверяю только первый
        Selection.InsertCrossReference _
          ReferenceType:=wdRefTypeBookmark, _
          ReferenceKind:=wdContentText, _
          ReferenceItem:=varBookmarkItems(varClickBookmark + 1), _
          InsertAsHyperlink:=True, _
          IncludePosition:=False
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        Dim sFieldCode As String
        sFieldCode = Selection.Fields(1).Code.Text
        Dim sTextToDisplay As String
        sTextToDisplay = Selection.Range.Fields(1).result
        If InStr(sTextToDisplay, VBA.Chr(11)) > 0 Then
          Dim sBookmark As String
          sBookmark = fncGetBookmark(sFieldCode)
          Selection.Fields(1).Code.Text = " HYPERLINK \l """ & sBookmark & """ "
          If Me.chkDeleteAppendixStatusFromTOC = True Then
            sTextToDisplay = fncGetTextToDisplay(sTextToDisplay)
          Else
            sTextToDisplay = Replace(sTextToDisplay, VBA.Chr(11), " ")
          End If
          Selection.Range.Hyperlinks(1).TextToDisplay = sTextToDisplay
        End If
        Selection.Collapse wdCollapseEnd
        Selection.TypeText Text:=vbTab
        sFieldCode = VBA.Trim(sFieldCode)
        sFieldCode = Replace(sFieldCode, "REF", "PAGEREF")
        Call ReopenHeaderFooterDialog
        Dim k As Integer
        k = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
        If k = 0 Then
          Selection.Fields.Add Range:=Selection.Range, _
            Type:=wdFieldEmpty, _
            Text:=VBA.Trim(sFieldCode), _
            PreserveFormatting:=False
        Else
          sFieldCode = "{ = { " & sFieldCode & " }-{ PAGEREF s" & k & " } }"
          Call CreateWordField(sFieldCode)
        End If
        Call ApplyIfExistStyle(g_strStyleBwtTOC1)
        Selection.Paragraphs(1).Range.Font.Italic = False
        Selection.TypeParagraph
        oApp.Activate
        Application.ScreenUpdating = True
        Exit Sub
      End If
      Dim vInitialFontSize, vInitialFontName
      vInitialFontSize = Selection.Characters(1).Font.Size
      vInitialFontName = Selection.Characters(1).Font.Name
      If (Me.chkInsertSpace.Value And blnCtrlPressed = False) _
      Or (Me.chkInsertSpace.Value = False And blnCtrlPressed = True) Then
        If blnAltEscPressed = False Then Selection.TypeText Text:=" "
      End If
      blnHideLabel = False
      If Me.optBookmarkOnlyNumber.Value Then
          varRefKind = wdNumberNoContext
          blnHideLabel = True
      ElseIf Me.optBookmarkPageNumber.Value Then
          varRefKind = wdPageNumber
      ElseIf Me.optBookmarkPosition.Value Then
          varRefKind = wdPosition
      ElseIf Me.optBookmarkContentText.Value Then
          varRefKind = wdContentText
      ElseIf Me.optBookmarkNumberNoContext.Value Then
          varRefKind = wdNumberNoContext
      ElseIf Me.optBookmarkNumberFullContext.Value Then
          varRefKind = wdNumberFullContext
      End If
      If blnAltEscPressed = False Then
        Selection.InsertCrossReference _
          ReferenceType:=wdRefTypeBookmark, _
          ReferenceKind:=varRefKind, _
          ReferenceItem:=varBookmarkItems(varClickBookmark + 1), _
          InsertAsHyperlink:=True, _
          IncludePosition:=False ' IncludePosition это принудительная вставка выше/ниже вместо.
        ActiveWindow.View.ShowFieldCodes = False
      Dim blnClearRef As Variant
        Call DefineWordVariable(True, wv_ClearRef, g_blnDefaultClearRef, blnClearRef)
        With Selection
          .MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
          .ClearFormatting
          .Fields.ToggleShowCodes
          .MoveRight Unit:=wdCharacter, Count:=1
          .MoveLeft Unit:=wdCharacter, Count:=1
          If blnHideLabel Then
            .TypeText Text:="\t  \* MERGEFORMAT "
          Else
            .TypeText Text:=" \* MERGEFORMAT "
          End If
          .Fields.Update
          .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
          .ClearFormatting
          If blnClearRef = False Then
            Selection.Font.Size = vInitialFontSize
            Selection.Font.Name = vInitialFontName
          End If
          .MoveRight Unit:=wdCharacter, Count:=1
        End With
      ElseIf blnAltEscPressed = True Then
        ActiveDocument.Bookmarks(varBookmarkItems(varClickBookmark + 1)).Select
      End If
      oApp.Activate
    End If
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
Application.ScreenUpdating = True
End Sub
#If Win64 Then
#Else
Private Sub ListBoxHeadings_MouseMove( _
                        ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal y As Single)
         HookListBoxScroll Me, Me.ListBoxHeadings
End Sub
#End If
Private Sub ListBoxHeadings_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  If ListBoxHeadings.ListIndex <> -1 Then
    Me.ListBoxHeadings.Selected(ListBoxHeadings.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub ListBoxHeadings_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If ListBoxHeadings.ListIndex <> -1 Then
    Me.ListBoxHeadings.Selected(ListBoxHeadings.ListIndex) = False
  End If
  oApp.Activate
End Sub
#If Win64 Then
#Else
Private Sub ListBoxFigures_MouseMove( _
                        ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal y As Single)
         HookListBoxScroll Me, Me.ListBoxFigures
End Sub
#End If
Private Sub ListBoxFigures_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  If ListBoxFigures.ListIndex <> -1 Then
    Me.ListBoxFigures.Selected(ListBoxFigures.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub ListBoxFigures_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If ListBoxFigures.ListIndex <> -1 Then
    Me.ListBoxFigures.Selected(ListBoxFigures.ListIndex) = False
  End If
  oApp.Activate
End Sub
#If Win64 Then
#Else
Private Sub ListBoxTables_MouseMove( _
                        ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal y As Single)
         HookListBoxScroll Me, Me.ListBoxTables
End Sub
#End If
Private Sub ListBoxTables_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  If ListBoxTables.ListIndex <> -1 Then
    Me.ListBoxTables.Selected(ListBoxTables.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub ListBoxTables_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If ListBoxTables.ListIndex <> -1 Then
    Me.ListBoxTables.Selected(ListBoxTables.ListIndex) = False
  End If
  oApp.Activate
End Sub
#If Win64 Then
#Else
Private Sub ListBoxEquations_MouseMove( _
                        ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal y As Single)
         HookListBoxScroll Me, Me.ListBoxEquations
End Sub
#End If
Private Sub ListBoxEquations_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  If ListBoxEquations.ListIndex <> -1 Then
    Me.ListBoxEquations.Selected(ListBoxEquations.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub ListBoxEquations_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If ListBoxEquations.ListIndex <> -1 Then
    Me.ListBoxEquations.Selected(ListBoxEquations.ListIndex) = False
  End If
  oApp.Activate
End Sub
#If Win64 Then
#Else
Private Sub ListBoxLiterature_MouseMove( _
                        ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal y As Single)
         HookListBoxScroll Me, Me.ListBoxLiterature
End Sub
#End If
Private Sub ListBoxLiterature_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  If ListBoxLiterature.ListIndex <> -1 Then
    Me.ListBoxLiterature.Selected(ListBoxLiterature.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub ListBoxLiterature_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If ListBoxLiterature.ListIndex <> -1 Then
    Me.ListBoxLiterature.Selected(ListBoxLiterature.ListIndex) = False
  End If
  oApp.Activate
End Sub
#If Win64 Then
#Else
Private Sub ListBoxNumberedItem_MouseMove( _
                        ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal y As Single)
         HookListBoxScroll Me, Me.ListBoxNumberedItem
End Sub
#End If
Private Sub ListBoxNumberedItem_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  If ListBoxNumberedItem.ListIndex <> -1 Then
    Me.ListBoxNumberedItem.Selected(ListBoxNumberedItem.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub ListBoxNumberedItem_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If ListBoxNumberedItem.ListIndex <> -1 Then
    Me.ListBoxNumberedItem.Selected(ListBoxNumberedItem.ListIndex) = False
  End If
  oApp.Activate
End Sub
#If Win64 Then
#Else
Private Sub ListBoxBookmark_MouseMove( _
                        ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal y As Single)
         HookListBoxScroll Me, Me.ListBoxBookmark
End Sub
#End If
Private Sub ListBoxBookmark_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  If ListBoxBookmark.ListIndex <> -1 Then
    Me.ListBoxBookmark.Selected(ListBoxBookmark.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub ListBoxBookmark_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If ListBoxBookmark.ListIndex <> -1 Then
    Me.ListBoxBookmark.Selected(ListBoxBookmark.ListIndex) = False
  End If
  oApp.Activate
End Sub
Private Sub optHeadingOnlyNumber_Click()
  Me.lblRefKindHeading.Caption = "Только номер *"
End Sub
Private Sub optHeadingPageNumber_Click()
  Me.lblRefKindHeading.Caption = "Номер страницы"
End Sub
Private Sub optHeadingPosition_Click()
  Me.lblRefKindHeading.Caption = "Выше/ниже"
End Sub
Private Sub optHeadingContentText_Click()
  Me.lblRefKindHeading.Caption = "Текст заголовка"
End Sub
Private Sub optHeadingNumberNoContext_Click()
  Me.lblRefKindHeading.Caption = "Номер заголовка (краткий)"
End Sub
Private Sub optHeadingNumberFullContext_Click()
  Me.lblRefKindHeading.Caption = "Номер заголовка (полный)"
End Sub
Private Sub optFigureOnlyNumber_Click()
  Me.lblRefKindFigure.Caption = "Только номер *"
End Sub
Private Sub optFigurePageNumber_Click()
  Me.lblRefKindFigure.Caption = "Номер страницы"
End Sub
Private Sub optFigurePosition_Click()
  Me.lblRefKindFigure.Caption = "Выше/ниже"
End Sub
Private Sub optFigureEntireCaption_Click()
  Me.lblRefKindFigure.Caption = "Название целиком"
End Sub
Private Sub optFigureOnlyLabelAndNumber_Click()
  Me.lblRefKindFigure.Caption = "Постоянная часть и номер"
End Sub
Private Sub optFigureOnlyCaptionText_Click()
  Me.lblRefKindFigure.Caption = "Только текст названия"
End Sub
Private Sub optTableOnlyNumber_Click()
  Me.lblRefKindTable.Caption = "Только номер *"
End Sub
Private Sub optTablePageNumber_Click()
  Me.lblRefKindTable.Caption = "Номер страницы"
End Sub
Private Sub optTablePosition_Click()
  Me.lblRefKindTable.Caption = "Выше/ниже"
End Sub
Private Sub optTableEntireCaption_Click()
  Me.lblRefKindTable.Caption = "Название целиком"
End Sub
Private Sub optTableOnlyLabelAndNumber_Click()
  Me.lblRefKindTable.Caption = "Постоянная часть и номер"
End Sub
Private Sub optTableOnlyCaptionText_Click()
  Me.lblRefKindTable.Caption = "Только текст названия"
End Sub
Private Sub optEquationOnlyNumber_Click()
  Me.lblRefKindEquation.Caption = "Только номер *"
End Sub
Private Sub optEquationPageNumber_Click()
  Me.lblRefKindEquation.Caption = "Номер страницы"
End Sub
Private Sub optEquationPosition_Click()
  Me.lblRefKindEquation.Caption = "Выше/ниже"
End Sub
Private Sub optEquationEntireCaption_Click()
  Me.lblRefKindEquation.Caption = "Название целиком"
End Sub
Private Sub optEquationOnlyLabelAndNumber_Click()
  Me.lblRefKindEquation.Caption = "Постоянная часть и номер"
End Sub
Private Sub optEquationOnlyCaptionText_Click()
  Me.lblRefKindEquation.Caption = "Только текст названия"
End Sub
Private Sub optLiteratureOnlyNumber_Click()
  Me.lblRefKindLiterature.Caption = "Только номер *"
End Sub
Private Sub optLiteraturePageNumber_Click()
  Me.lblRefKindLiterature.Caption = "Номер страницы"
End Sub
Private Sub optLiteraturePosition_Click()
  Me.lblRefKindLiterature.Caption = "Выше/ниже"
End Sub
Private Sub optLiteratureContentText_Click()
  Me.lblRefKindLiterature.Caption = "Текст абзаца"
End Sub
Private Sub optLiteratureNumberNoContext_Click()
  Me.lblRefKindLiterature.Caption = "Номер абзаца (краткий)"
End Sub
Private Sub optLiteratureNumberFullContext_Click()
  Me.lblRefKindLiterature.Caption = "Номер абзаца (полный)"
End Sub
Private Sub optNumberedItemOnlyNumber_Click()
  Me.lblRefKindNumberedItem.Caption = "Только номер *"
End Sub
Private Sub optNumberedItemPageNumber_Click()
  Me.lblRefKindNumberedItem.Caption = "Номер страницы"
End Sub
Private Sub optNumberedItemPosition_Click()
  Me.lblRefKindNumberedItem.Caption = "Выше/ниже"
End Sub
Private Sub optNumberedItemContentText_Click()
  Me.lblRefKindNumberedItem.Caption = "Текст абзаца"
End Sub
Private Sub optNumberedItemNumberNoContext_Click()
  Me.lblRefKindNumberedItem.Caption = "Номер абзаца (краткий)"
End Sub
Private Sub optNumberedItemNumberFullContext_Click()
  Me.lblRefKindNumberedItem.Caption = "Номер абзаца (полный)"
End Sub
Private Sub optBookmarkOnlyNumber_Click()
  Me.lblRefKindBookmark.Caption = "Только номер"
End Sub
Private Sub optBookmarkPageNumber_Click()
  Me.lblRefKindBookmark.Caption = "Номер страницы"
End Sub
Private Sub optBookmarkPosition_Click()
  Me.lblRefKindBookmark.Caption = "Выше/ниже"
End Sub
Private Sub optBookmarkContentText_Click()
  Me.lblRefKindBookmark.Caption = "Текст закладки *"
End Sub
Private Sub optBookmarkNumberNoContext_Click()
  Me.lblRefKindBookmark.Caption = "Номер абзаца (краткий)"
End Sub
Private Sub optBookmarkNumberFullContext_Click()
  Me.lblRefKindBookmark.Caption = "Номер абзаца (полный)"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
  #If Win64 Then
    DisableMouseScroll Me
  #Else
    UnhookListBoxScroll
  #End If
  Call AllowToInsertRef(False)
  Call MemoryRefDialogXY(False, Me.Left, Me.Top)
  Dim varTopIndexHeadings
  varTopIndexHeadings = Me.ListBoxHeadings.TopIndex
  If Not (IsEmpty(varClickHeadings)) Then
      Me.ListBoxHeadings.Selected(varClickHeadings) = True
  End If
  Me.ListBoxHeadings.TopIndex = varTopIndexHeadings
  Dim lngTopIndexFigures
  lngTopIndexFigures = Me.ListBoxFigures.TopIndex
  If Not (IsEmpty(varClickFigures)) Then
      Me.ListBoxFigures.Selected(varClickFigures) = True
  End If
  Me.ListBoxFigures.TopIndex = lngTopIndexFigures
  Dim varTopIndexTables
  varTopIndexTables = Me.ListBoxTables.TopIndex
  If Not (IsEmpty(varClickTables)) Then
      Me.ListBoxTables.Selected(varClickTables) = True
  End If
  Me.ListBoxTables.TopIndex = varTopIndexTables
  Dim varTopIndexEquations
  varTopIndexEquations = Me.ListBoxEquations.TopIndex
  If Not (IsEmpty(varClickEquations)) Then
      Me.ListBoxEquations.Selected(varClickEquations) = True
  End If
  Me.ListBoxEquations.TopIndex = varTopIndexEquations
  Dim varTopIndexLiterature
  varTopIndexLiterature = Me.ListBoxLiterature.TopIndex
  If Not (IsEmpty(varClickLiterature)) Then
      Me.ListBoxLiterature.Selected(varClickLiterature) = True
  End If
  Me.ListBoxLiterature.TopIndex = varTopIndexLiterature
  Dim varTopIndexNumberedItem
  varTopIndexNumberedItem = Me.ListBoxNumberedItem.TopIndex
  If Not (IsEmpty(varClickNumberedItem)) Then
      Me.ListBoxNumberedItem.Selected(varClickNumberedItem) = True
  End If
  Me.ListBoxNumberedItem.TopIndex = varTopIndexNumberedItem
  Dim varTopIndexBookmark
  varTopIndexBookmark = Me.ListBoxBookmark.TopIndex
  If Not (IsEmpty(varClickBookmark)) Then
      Me.ListBoxBookmark.Selected(varClickBookmark) = True
  End If
  Me.ListBoxBookmark.TopIndex = varTopIndexBookmark
  Call MemoryRefLists(False, _
    Me.ListBoxHeadings.ListIndex, Me.ListBoxHeadings.TopIndex, _
    Me.ListBoxFigures.ListIndex, Me.ListBoxFigures.TopIndex, _
    Me.ListBoxTables.ListIndex, Me.ListBoxTables.TopIndex, _
    Me.ListBoxEquations.ListIndex, Me.ListBoxEquations.TopIndex, _
    Me.ListBoxLiterature.ListIndex, Me.ListBoxLiterature.TopIndex, _
    Me.ListBoxNumberedItem.ListIndex, Me.ListBoxNumberedItem.TopIndex, _
    Me.ListBoxBookmark.ListIndex, Me.ListBoxBookmark.TopIndex)
  Call MemoryRefDialogTab(False, Me.MultiPageRef.Value)
  Call MemoryRefDialogOptionsFTE(False, _
        Me.optFigureOnlyNumber.Value, Me.optFigurePageNumber.Value, Me.optFigurePosition.Value, _
        Me.optFigureEntireCaption.Value, Me.optFigureOnlyLabelAndNumber.Value, Me.optFigureOnlyCaptionText.Value, _
        Me.optTableOnlyNumber.Value, Me.optTablePageNumber.Value, Me.optTablePosition.Value, _
        Me.optTableEntireCaption.Value, Me.optTableOnlyLabelAndNumber.Value, Me.optTableOnlyCaptionText.Value, _
        Me.optEquationOnlyNumber.Value, Me.optEquationPageNumber.Value, Me.optEquationPosition.Value, _
        Me.optEquationEntireCaption.Value, Me.optEquationOnlyLabelAndNumber.Value, Me.optEquationOnlyCaptionText.Value)
  Call MemoryRefDialogOptionsBibl(False, _
        Me.optLiteratureOnlyNumber.Value, Me.optLiteraturePageNumber.Value, Me.optLiteraturePosition.Value, _
        Me.optLiteratureContentText.Value, Me.optLiteratureNumberNoContext.Value, Me.optLiteratureNumberFullContext.Value)
  Call MemoryRefDialogOptionsHP(False, _
        Me.optHeadingOnlyNumber.Value, Me.optHeadingPageNumber.Value, Me.optHeadingPosition.Value, _
        Me.optHeadingContentText.Value, Me.optHeadingNumberNoContext.Value, Me.optHeadingNumberFullContext.Value, _
        Me.optNumberedItemOnlyNumber.Value, Me.optNumberedItemPageNumber.Value, Me.optNumberedItemPosition.Value, _
        Me.optNumberedItemContentText.Value, Me.optNumberedItemNumberNoContext.Value, Me.optNumberedItemNumberFullContext.Value)
  Call MemoryRefDialogOptionsBookmark(False, _
        Me.optBookmarkOnlyNumber.Value, Me.optBookmarkPageNumber.Value, Me.optBookmarkPosition.Value, _
        Me.optBookmarkContentText.Value, Me.optBookmarkNumberNoContext.Value, Me.optBookmarkNumberFullContext.Value)
  Call MemoryRefDialogTOC(False, Me.chkTOC_Heading)
  On Error Resume Next
  Call DefineWordVariable(False, wv_InsertSpace, g_blnDefaultInsertSpace, Me.chkInsertSpace)
  Call DefineWordVariable(False, wv_InsertBracketsForBibl, g_blnDefaultInsertBracketsForBibl, Me.chkInsertBracketsForBibl)
  Call DefineWordVariable(False, wv_InsertBracketsForEq, g_blnDefaultInsertBracketsForEq, Me.chkInsertBracketsForEq)
  Call DefineWordVariable(False, wv_DeleteAppendixStatusFromTOC, g_blnDefaultDeleteAppendixStatusFromTOC, Me.chkDeleteAppendixStatusFromTOC)
  Call DefineWordVariable(False, wv_TwoParTOC, g_blnDefaultTwoParTOC, Me.chkTwoParTOC)
  Call DefineWordVariable(False, wv_BookmarkAutoPrefix, g_blnDefaultBookmarkAutoPrefix, Me.chkBookmarkAutoPrefix)
  If Me.txtBookmarkPrefix = "" Then
    Me.txtBookmarkPrefix = " "
  End If
  Call DefineWordVariable(False, wv_BookmarkPrefix, g_sDefaultBookmarkPrefix, Me.txtBookmarkPrefix)
  On Error GoTo 0
End Sub
