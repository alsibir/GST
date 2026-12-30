Attribute VB_Name = "frmTextProcessingDialog"
Attribute VB_Base = "0{0F798239-91EF-4B0E-A910-79F0FB56EF99}{B6EA1334-A58D-4464-8B43-B2844880A0C3}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Поиск и обработка фрагментов технического текста из одной формы.
' Вход — Строка или режим поиска, параметры формы и текущее выделение Word.
' Обработка — Запускает поиск сокращений, формул и ссылок, обработку полей, преобразование таблиц и
'   применение оформления.
' Выход — Найденный фрагмент выделен либо содержимое документа изменено выбранной операцией.
Option Explicit
Private WithEvents oApp As Application
Attribute oApp.VB_VarHelpID = -1
Private Sub cmdAddSquareBracketsByAnalizeResult_Click()
  Call AddSquareBracketsByAnalizeResult
End Sub
Private Sub cmdAnalyseSourceRefsInSelection_Click()
  Call AnalyseSourceRefsInSelectionForRefFields
End Sub
Private Sub cmdApplyItalicToLat1_Click()
  Call ApplyItalicToLat(1)
End Sub
Private Sub cmdApplyItalicToLat2_Click()
  Call ApplyItalicToLat(2)
End Sub
Private Sub cmdApplySpacingToNote_Click()
  Dim rngI As Range
  Set rngI = Selection.Range
  Call ApplySpacingToNote(True, rngI)
End Sub
Private Sub cmdApplyDefaultFontToNote_Click()
  Dim rngI As Range
  Set rngI = Selection.Range
  Call ApplySpacingToNote(False, rngI)
End Sub
Private Sub cmdAutoRefLiterature_Click()
  Call AutoRefLiteratureSeveral
End Sub
Private Sub cmdAutoRefNumberingItem_Click()
  Call AutoRefNumberingItem(False)
End Sub
Private Sub cmdAutoRefFigure_Click()
  Call AutoRefFTE("F")
End Sub
Private Sub cmdAutoRefTable_Click()
  Call AutoRefFTE("T")
End Sub
Private Sub cmdAutoRefEquation_Click()
  Call AutoRefFTE("E")
End Sub
Private Sub cmdBwtDocCreate_Click()
  Call I_BwtDocCreate
  Beep
End Sub
Private Sub cmdBwtDocFix_Click()
  Call I_RemoveTrash1
  Call I_BwtDocFix
  Call I_RemoveTrashExtra1
  Beep
End Sub
Private Sub cmdConvertTableAbbToText_Click()
  Call ConvertTableAbbToText
End Sub
Private Sub cmdCutBookmark_Click()
  Call RemoveRedundantSourceAltLogic("Cut")
End Sub
Private Sub cmdDeleteNoobSpacesBeforeRef_Click()
  Call DeleteNoobSpacesBeforeRef
End Sub
Private Sub cmdFastRef_Click()
  Call FastRefInsert
End Sub
Private Sub cmdFindAbbBackward2_Click()
  Call FindAbb(False, chkMatchCase.Value, chkMatchWholeWord.Value, chkMatchWildcards.Value)
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindAbbForward2_Click()
  Call FindAbb(True, chkMatchCase.Value, chkMatchWholeWord.Value, chkMatchWildcards.Value)
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindBib_Click()
  FindExecute "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "", True, wdFindContinue, False, False, False, False, False, False
End Sub
Private Sub cmdFindBibBackward_Click()
  Call FindBib(False)
End Sub
Private Sub cmdFindBibForward_Click()
  Call FindBib(True)
End Sub
Private Sub cmdFindEquationARefBackward_Click()
  FindExecute "\([A-ZА-Я].[0-9]", "", False, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindEquationARefForward_Click()
  FindExecute "\([A-ZА-Я].[0-9]", "", True, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindMore_Click()
  Call InvokeTextProcessingSubForm
End Sub
Private Sub cmdMakeTextNonbreaking_Click()
  Call MakeTextNonbreaking
End Sub
Private Sub cmdMdFileTextToTable_Click()
  Call MdFileTextToTable
End Sub
Private Sub cmdMergeformatAdd_Click()
  Call AddMergeformatToRef(True)
End Sub
Private Sub cmdMergeformatDelete_Click()
  Call AddMergeformatToRef(False)
End Sub
Private Sub cmdPasteBookmark_Click()
  Call RemoveRedundantSourceAltLogic("Paste")
End Sub
Private Sub cmdRepairAllBookmarks1_Click()
  Call RepairAllBookmarks1
End Sub
Private Sub cmdRepairAllBookmarks2_Click()
  Call RepairAllBookmarks2
  Beep
End Sub
Private Sub cmdRepairBookmarkInRef_Click()
  Call RepairBookmarkInRef
End Sub
Private Sub cmdBookmarkInRefSelect_Click()
  Call BookmarkInRefOperations("Select")
End Sub
Private Sub cmdBookmarkInRefAdd_Click()
  Call BookmarkInRefOperations("Add")
End Sub
Private Sub cmdBookmarkInRefReturn_Click()
  Call BookmarkInRefOperations("Return")
End Sub
Private Sub cmdCreateBookmark_Click()
  Call InsertBookmarkOnSelection("a_")
  Call ReopenRefDialog
  Application.Activate
End Sub
Private Sub cmdDeleteBookmarks_Click()
  Call DeleteBookmarksInSelection("a_")
  Call ReopenRefDialog
  Application.Activate
End Sub
Private Sub cmdDeleteDotForSpecificStyles_Click()
  Call DeleteDotAtParEnd(ActiveDocument.Range)
End Sub
Private Sub cmdDeleteSquareBracketsByAnalizeResult_Click()
  Call AddSquareBracketsByAnalizeResult(True)
End Sub
Private Sub cmdFindAbbForward_Click()
  Dim lngE As Long
  Select Case Me.txtAbb.Text
    Case VBA.ChrW(9492) & " Рисунок " & VBA.ChrW(9496)
      Call FindBwtFTEField(True, "Figure")
    Case VBA.ChrW(9492) & " Таблица " & VBA.ChrW(9496)
      Call FindBwtFTEField(True, "Table")
    Case VBA.ChrW(9492) & " Формула " & VBA.ChrW(9496)
      Call FindBwtFTEField(True, "Equation")
    Case VBA.ChrW(9492) & " Лист А3 " & VBA.ChrW(9496)
      Call FindPageA3(True)
    Case VBA.ChrW(9492) & " Ссылка на любой заголовок/абзац " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "")
    Case VBA.ChrW(9492) & " Ссылка 0 " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "0")
    Case VBA.ChrW(9492) & " Ссылка на раздел " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "1")
    Case VBA.ChrW(9492) & " Ссылка на подраздел " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "1.1")
    Case VBA.ChrW(9492) & " Ссылка на приложение " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "А")
    Case VBA.ChrW(9492) & " Ссылка на раздел приложения " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "А.1")
    Case VBA.ChrW(9492) & " Ссылка на пункт типа а) " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "а)")
    Case VBA.ChrW(9492) & " Ссылка на пункт типа 1) " & VBA.ChrW(9496)
      Call FindHeadingRefField(True, "1)")
    Case VBA.ChrW(9492) & " Русская буква " & VBA.ChrW(9496)
      FindExecute "[А-ЯЁа-яё]", "", True, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " АБ " & VBA.ChrW(9496)
      lngE = Selection.Range.End
      FindExecute "[A-ZА-Я][A-ZА-Я]", "", True, wdFindStop, False, False, False, False, False, True
      If Selection.Range.End > lngE Then
        Selection.Expand Unit:=wdWord
      End If
    Case VBA.ChrW(9492) & " см. # " & VBA.ChrW(9496)
      FindExecute "[Сс]м.[^s ][0-9]", "", True, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " см. А.# " & VBA.ChrW(9496)
      FindExecute "[Сс]м.[^s ][A-ZА-Я].[0-9]", "", True, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " в # " & VBA.ChrW(9496)
      FindExecute "[Вв][^s ][0-9]", "", True, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " в А.# " & VBA.ChrW(9496)
      FindExecute "[Вв][^s ][A-ZА-Я].[0-9]", "", True, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " Скрытый текст " & VBA.ChrW(9496)
      FindExecute "", "", True, wdFindStop, False, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " Поле " & fncGetErrorWord & " " & VBA.ChrW(9496)
      Call FindFieldError(True, fncGetErrorWord)
    Case Else
      Call FindAbb(True, chkMatchCase.Value, chkMatchWholeWord.Value, chkMatchWildcards.Value)
  End Select
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindAbbBackward_Click()
  Dim lngS As Long
  Select Case Me.txtAbb.Text
    Case VBA.ChrW(9492) & " Рисунок " & VBA.ChrW(9496)
      Call FindBwtFTEField(False, "Figure")
    Case VBA.ChrW(9492) & " Таблица " & VBA.ChrW(9496)
      Call FindBwtFTEField(False, "Table")
    Case VBA.ChrW(9492) & " Формула " & VBA.ChrW(9496)
      Call FindBwtFTEField(False, "Equation")
    Case VBA.ChrW(9492) & " Лист А3 " & VBA.ChrW(9496)
      Call FindPageA3(False)
    Case VBA.ChrW(9492) & " Ссылка на любой заголовок/абзац " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "")
    Case VBA.ChrW(9492) & " Ссылка 0 " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "0")
    Case VBA.ChrW(9492) & " Ссылка на раздел " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "1")
    Case VBA.ChrW(9492) & " Ссылка на подраздел " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "1.1")
    Case VBA.ChrW(9492) & " Ссылка на приложение " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "А")
    Case VBA.ChrW(9492) & " Ссылка на раздел приложения " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "А.1")
    Case VBA.ChrW(9492) & " Ссылка на пункт типа а) " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "а)")
    Case VBA.ChrW(9492) & " Ссылка на пункт типа 1) " & VBA.ChrW(9496)
      Call FindHeadingRefField(False, "1)")
    Case VBA.ChrW(9492) & " Русская буква " & VBA.ChrW(9496)
      FindExecute "[А-ЯЁа-яё]", "", False, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " АБ " & VBA.ChrW(9496)
      lngS = Selection.Range.Start
      FindExecute "[A-ZА-Я][A-ZА-Я]", "", False, wdFindStop, False, False, False, False, False, True
      If Selection.Range.Start < lngS Then
        Selection.Expand Unit:=wdWord
      End If
    Case VBA.ChrW(9492) & " см. # " & VBA.ChrW(9496)
      FindExecute "[Сс]м.[^s ][0-9]", "", False, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " см. А.# " & VBA.ChrW(9496)
      FindExecute "[Сс]м.[^s ][A-ZА-Я].[0-9]", "", False, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " в # " & VBA.ChrW(9496)
      FindExecute "[Вв][^s ][0-9]", "", False, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " в А.# " & VBA.ChrW(9496)
      FindExecute "[Вв][^s ][A-ZА-Я].[0-9]", "", False, wdFindStop, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " Скрытый текст " & VBA.ChrW(9496)
      FindExecute "", "", False, wdFindStop, False, False, False, False, False, False, True
    Case VBA.ChrW(9492) & " Поле " & fncGetErrorWord & " " & VBA.ChrW(9496)
      Call FindFieldError(False, fncGetErrorWord)
    Case Else
      Call FindAbb(False, chkMatchCase.Value, chkMatchWholeWord.Value, chkMatchWildcards.Value)
  End Select
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub FindExecute( _
    strText As String, _
    strReplacementText As String, _
    blnForward As Boolean, _
    varWrap As Variant, _
    blnFormat As Boolean, _
    blnMatchCase As Boolean, _
    blnMatchWholeWord As Boolean, _
    blnMatchAllWordForms As Boolean, _
    blnMatchSoundsLike As Boolean, _
    blnMatchWildcards As Boolean, _
    Optional blnHideText As Boolean)
  Call MemorySelectionFind(False)
  Dim sSelectedText
  sSelectedText = Selection.Text
  If sSelectedText <> strText Then
    If blnForward = True Then
      Selection.Collapse Direction:=wdCollapseEnd
    Else
      Selection.Collapse Direction:=wdCollapseStart
    End If
  End If
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = strText
    .Replacement.Text = strReplacementText
    .Forward = blnForward
    .Wrap = varWrap
    .Format = blnFormat
    .MatchCase = blnMatchCase
    .MatchWholeWord = blnMatchWholeWord
    .MatchAllWordForms = blnMatchAllWordForms
    .MatchSoundsLike = blnMatchSoundsLike
    .MatchWildcards = blnMatchWildcards
    If blnHideText = True Then
      .Font.Hidden = True
      .Format = True
    End If
  End With
  Selection.Find.Execute
  Call MemorySelectionFind(True)
End Sub
Private Sub cmdFindAZBackward_Click()
  FindExecute " \([A-ZА-Я][A-ZА-Я]", "", False, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindAZForward_Click()
  FindExecute " \([A-ZА-Я][A-ZА-Я]", "", True, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindErrorEngBackward_Click()
  FindExecute "Error!", "", False, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindErrorEngForward_Click()
  FindExecute "Error!", "", True, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindErrorBackward_Click()
  FindExecute Me.cmdFindErrorForward.Caption, "", False, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindErrorForward_Click()
  FindExecute Me.cmdFindErrorForward.Caption, "", True, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindHeadingRefFieldBackward_Click()
  Call FindHeadingRefField(False)
End Sub
Private Sub cmdFindHeadingRefFieldForward_Click()
  Call FindHeadingRefField(True)
End Sub
Private Sub cmdFindHideTextBackward_Click()
  FindExecute "", "", False, wdFindStop, False, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindHideTextForward_Click()
  FindExecute "", "", True, wdFindStop, False, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindQuestion2Backward_Click()
  FindExecute "??", "", False, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindQuestion2Forward_Click()
  FindExecute "??", "", True, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindRuTextBackward_Click()
  FindExecute "[А-ЯЁа-яё]", "", False, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindRuTextForward_Click()
  FindExecute "[А-ЯЁа-яё]", "", True, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindZeroRefFieldBackward_Click()
  Call FindHeadingRefField(False, "0")
End Sub
Private Sub cmdFindZeroRefFieldForward_Click()
  Call FindHeadingRefField(True, "0")
End Sub
Private Sub cmdNumberOfAbbs_Click()
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Selection.MoveDown Unit:=wdParagraph, Count:=1
    Call NumberOfAbbs(True)
  Else
    Call NumberOfAbbs
  End If
  frmTextProcessingDialog.chkMatchCase = True
  frmTextProcessingDialog.chkMatchWholeWord = True
  frmTextProcessingDialog.chkMatchWildcards = False
  Application.Activate
End Sub
Private Sub cmdDelete_Click()
  Call SmartRemovingOfAbbs
End Sub
Private Sub cmdFindEquationRefForward_Click()
  FindExecute "\([1-9]", "", True, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindQuestionBackward_Click()
  FindExecute "?", "", False, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdProcessAbbreviations_Click()
  Call ProcessAbbreviations(True)
End Sub
Private Sub cmdProcessSources_Click()
  Call ProcessAbbreviations(False)
End Sub
Private Sub cmdProcessWhereWord_Click()
  If KeyPressed(VK_CONTROL) = False Then
    Call ApplyRemoveStyleC2(False)
  Else
    Call ApplyRemoveStyleC2(True)
  End If
End Sub
Private Sub cmdReplaceDashByHyphen_Click()
  Call ReplaceDashByHyphen
End Sub
Private Sub cmdReplaceDotToComma_Click()
  Call SimpleReplaceAll("([0-9]).([0-9])", "\1,\2", True)
End Sub
Private Sub cmdReplaceCommaToDot_Click()
  Call SimpleReplaceAll("([0-9]),([0-9])", "\1.\2", True)
End Sub
Private Sub cmdReplaceHyphenByDash_Click()
  Call ReplaceHyphenByDash
End Sub
Private Sub cmdReplaceQuotToQuot_Click()
  Call SimpleReplaceAll("""", """")
End Sub
Private Sub cmdReplaceTabByDash_Click()
  Call ReplaceTabByDash
End Sub
Private Sub cmdRevisionsAcceptAll_Click()
  Call RevisionsAcceptAll
End Sub
Private Sub cmdSelectTextOfStyle_Click()
  Dim blnShiftPressed As Boolean
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_SHIFT) Then blnShiftPressed = True
  If KeyPressed(VK_CONTROL) Then blnCtrlPressed = True
  Call SelectTextOfStyleFast(blnShiftPressed, blnCtrlPressed)
  Dim k As Long
  k = Selection.Paragraphs.Count
  If Not IsEmpty(k) Then
    Me.cmdSelectTextOfStyle.Caption = "Выд. (" & CStr(k) & ")"
  End If
  oApp.Activate
  Beep
End Sub
Private Sub cmdSortSelectedSources_Click()
  Call RepairAllBookmarks2
  Call SortSelectedSources
End Sub
Private Sub cmdSourceBookmarkCut_Click()
  Call RemoveRedundantSource("Save")
End Sub
Private Sub cmdSourceBookmarkDelete_Click()
  Call RemoveRedundantSource("Delete")
End Sub
Private Sub cmdTextBeforeHeadingRefAddPP_Click()
  Call AddDeleteTextBeforeHeadingRef(0, True, True)
  Call AddDeleteTextBeforeHeadingRef(1, False)
End Sub
Private Sub cmdTextBeforeHeadingRefAddPunkti_Click()
  Call AddDeleteTextBeforeHeadingRef(0, False)
End Sub
Private Sub cmdTextBeforeHeadingRefDelete_Click()
  Call AddDeleteTextBeforeHeadingRef(0, True, True)
End Sub
Private Sub cmdTextBeforeHeadingRefRepair_Click()
  Call AddDeleteTextBeforeHeadingRef(0, True, True)
End Sub
Private Sub cmdUpdateFieldsInAllBookmarks_Click()
  Call UpdateFieldsInAllBookmarks
  Application.Activate
End Sub
Private Sub cmdUpdateFieldsInSelectedParagraphs_Click()
  Call UpdateFieldsInSelectedParagraphs
End Sub
Private Sub cmdFindSquareBracketForward_Click()
  FindExecute "[", "", True, wdFindStop, False, False, False, False, False, False
  Selection.Paragraphs(1).Range.Fields.Update
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindBiblRefForward_Click()
  Selection.Collapse Direction:=wdCollapseEnd
  FindExecute "\[[1-9]", "", True, wdFindStop, False, False, False, False, False, True
  Selection.Paragraphs(1).Range.Fields.Update
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdGoToPreviousBookmark_Click()
  Call GoToBookmark(False)
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdGoToNextBookmark_Click()
  Call GoToBookmark(True)
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdYellow_Click()
  Call AcceptAndHighlightRevisions(wdYellow)
  Application.Activate
End Sub
Private Sub cmdBrightGreen_Click()
  Call AcceptAndHighlightRevisions(wdBrightGreen)
  Application.Activate
End Sub
Private Sub cmdTurquoise_Click()
  Call AcceptAndHighlightRevisions(wdTurquoise)
  Application.Activate
End Sub
Private Sub cmdPink_Click()
  Call AcceptAndHighlightRevisions(wdPink)
  Application.Activate
End Sub
Private Sub FindRoundBracketForward_Click()
  FindExecute "(", "", True, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindEquationRefBackward_Click()
  FindExecute "\([1-9]", "", False, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindSquareBracketBackward_Click()
  FindExecute "[", "", False, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindBiblRefBackward_Click()
  FindExecute "\[[1-9]", "", False, wdFindStop, False, False, False, False, False, True
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub FindRoundBracketBackward_Click()
  FindExecute "(", "", False, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub cmdFindQuestionForward_Click()
  FindExecute "?", "", True, wdFindStop, False, False, False, False, False, False
  Call ShowPageNumberInTextProcessingDialog
  Application.Activate
End Sub
Private Sub lbAutoRefEquation_Click()
  Call AutoRefLiteratureSeveral(True)
End Sub
Private Sub lbAutoRefFigure_Click()
  Call AutoRefFTE("F")
End Sub
Private Sub lbAutoRefLiterature_Click()
  Call AutoRefLiteratureSeveral
End Sub
Private Sub lbAutoRefNumberingItem_Click()
  Call AutoRefNumberingItem(False)
End Sub
Private Sub lbAutoRefTable_Click()
  Call AutoRefFTE("T")
End Sub
Private Sub lbBwtOptions_Click()
  Call OptionDialog(1)
End Sub
Private Sub lbFindA3_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Лист А3 " & VBA.ChrW(9496)
End Sub
Private Sub lbFindF_Click()
  If KeyPressed(VK_CONTROL) Then
    If KeyPressed(VK_SHIFT) Then
      frmTextProcessingDialog.txtAbb.Text = "Рис."
    Else
      frmTextProcessingDialog.txtAbb.Text = "Рисун"
    End If
    frmTextProcessingDialog.chkMatchCase = False
    frmTextProcessingDialog.chkMatchWholeWord = False
    frmTextProcessingDialog.chkMatchWildcards = False
  Else
    Me.txtAbb.Text = VBA.ChrW(9492) & " Рисунок " & VBA.ChrW(9496)
  End If
End Sub
Private Sub lbFindT_Click()
  If KeyPressed(VK_CONTROL) Then
    If KeyPressed(VK_SHIFT) Then
      frmTextProcessingDialog.txtAbb.Text = "Табл."
    Else
      frmTextProcessingDialog.txtAbb.Text = "Таблиц"
    End If
    frmTextProcessingDialog.chkMatchCase = False
    frmTextProcessingDialog.chkMatchWholeWord = False
    frmTextProcessingDialog.chkMatchWildcards = False
  Else
    Me.txtAbb.Text = VBA.ChrW(9492) & " Таблица " & VBA.ChrW(9496)
  End If
End Sub
Private Sub lbFindE_Click()
  If KeyPressed(VK_CONTROL) Then
    frmTextProcessingDialog.txtAbb.Text = "\([0-9A-ZА-Я][\)0-9.]"
    frmTextProcessingDialog.chkMatchCase = False
    frmTextProcessingDialog.chkMatchWholeWord = False
    frmTextProcessingDialog.chkMatchWildcards = True
  Else
    Me.txtAbb.Text = VBA.ChrW(9492) & " Формула " & VBA.ChrW(9496)
  End If
End Sub
Private Sub lbFindFieldError_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Поле " & fncGetErrorWord & " " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef0_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка 0 " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef1_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на раздел " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef2_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на подраздел " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef7_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на пункт типа а) " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef8_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на пункт типа 1) " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRefA_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на приложение " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRefA2_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на раздел приложения " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRefAnyHAH_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на любой заголовок/абзац " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRuText_Click()
  Me.txtAbb.Text = VBA.ChrW(9492) & " Русская буква " & VBA.ChrW(9496)
End Sub
Private Sub lbShowInfoA3_Click()
  Call ShowInfoA3
End Sub
Private Sub UserForm_Initialize()
  Set oApp = Application
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
  Call fncMemoryTextProcessingDialog(False, Me.Left, Me.Top, Me.MultiPageTextProcessing.Value)
  Dim s, k
  Call MemoryAbb(True, s, k)
  Call MemoryAbb(False, Me.txtAbb, k)
  Call DefineWordVariable(False, wv_MatchCase, g_blnDefaultMatchCase, Me.chkMatchCase)
  Call DefineWordVariable(False, wv_MatchWholeWord, g_blnDefaultMatchWholeWord, Me.chkMatchWholeWord)
  Call DefineWordVariable(False, wv_MatchWildcards, g_blnDefaultMatchWildcards, Me.chkMatchWildcards)
  If frmTextProcessingSubForm.visible Then
    Unload frmTextProcessingSubForm
  End If
End Sub
