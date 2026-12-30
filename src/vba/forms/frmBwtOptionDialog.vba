Attribute VB_Name = "frmBwtOptionDialog"
Attribute VB_Base = "0{32D4C6F1-505C-4404-ACC4-548E59E08199}{ACD0B886-99D2-4F39-92A2-C8DDA2C7E18A}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Настройка оформления документа через диалог параметров ГСТ.
' Вход — Значения переменных документа, выбранные флажки, вкладка и команда пользователя.
' Обработка — Заполняет элементы формы, обрабатывает выбор параметров и вызывает процедуры
'   создания, копирования и исправления стилей и нумерации.
' Выход — Обновлённые настройки и, для команд применения, изменённое оформление документа.
Option Explicit
Private WithEvents oApp As Application
Attribute oApp.VB_VarHelpID = -1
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
Private Sub chkNextStyleBody1_Click()
  If KeyPressed(VK_CONTROL) Then
    Me.chkUseListnumH1.Value = Me.chkNextStyleBody1.Value
    Me.chkProcessListnum.Value = Me.chkNextStyleBody1.Value
    If Me.chkNextStyleBody1.Value Then
      optStyleFileVarListnum.Value = True
    Else
      optStyleFileVarNoListnum.Value = True
    End If
  End If
End Sub
Private Sub chkProcessNumberingHa_Click()
On Error Resume Next
  If Me.txtStartNumberHa.Enabled = False Then
    Me.txtStartNumberHa.Enabled = True
    Me.txtStartNumberHa.SetFocus
  Else
    Me.txtStartNumberHa.Enabled = False
  End If
End Sub
Private Sub chkUseListnumH1_Click()
  If KeyPressed(VK_CONTROL) Then
    Me.chkProcessListnum.Value = Me.chkUseListnumH1.Value
    Me.chkNextStyleBody1.Value = Me.chkUseListnumH1.Value
    If Me.chkUseListnumH1.Value Then
      optStyleFileVarListnum.Value = True
    Else
      optStyleFileVarNoListnum.Value = True
    End If
  End If
  If Me.chkUseListnumH1.Value Then
    Me.FrameProcessAppendices.Caption = "Обрабатывать заголовки, оформленные в режиме ""LISTNUM"""
  Else
    Me.FrameProcessAppendices.Caption = "Обрабатывать заголовки, оформленные в режиме ""без LISTNUM"""
  End If
End Sub
Private Sub cmdCopyStylesFromFile_ESPD_1_14pt_Click()
  Call CopyStylesFromFileVar("ESPD_1_14pt")
End Sub
Private Sub cmdCreateBuildinTOCTabstops_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call CreateBuildinTOCTabstops
  Application.ScreenUpdating = True
  Unload Me
End Sub
Private Sub cmdCreateNumberingFTE_Click()
  Call SaveAllOptions
  Call I_BwtDocCreate
  Unload Me
  Beep
End Sub
Private Sub cmdFixFTE_Click()
  Call SaveAllOptions
  Call I_RemoveTrash1
  Call I_BwtDocFix
  Call I_RemoveTrashExtra1
  Unload Me
  Beep
End Sub
Private Sub cmdMakeNewTables_Click()
  Me.chkOldTables = False
  Call SaveAllOptions
  Call MakeNewTables
  Unload Me
  Beep
End Sub
Private Sub cmdMakeOldTables_Click()
  Me.chkOldTables = True
  Call SaveAllOptions
  Call MakeOldTables
  Unload Me
  Beep
End Sub
Private Sub cmdOpenMathTypeFolder_Click()
  Call A_OpenMathTypeFolder
End Sub
Private Sub cmdOpenNormalFolder_Click()
  Call A_OpenNormalFolder
End Sub
Private Sub cmdOpenStartupFolder_Click()
  Call A_OpenStartupFolder
End Sub
Private Sub cmdReplaceStylesCaptionT_Click()
  Call DefineStylesP
End Sub
Private Sub cmdReplaceStylesCaptionTinTables_Click()
  Call DefineStylesP
End Sub
Private Sub cmdScreenWidth3_Click()
  Call ChangeScreenWidth(3)
  Unload Me
End Sub
Private Sub cmdSetFLI_Click()
  Call SetFLI(True)
End Sub
Private Sub cmdSetHeadingsAsNormal_Click()
  Call SetHeadingsAsNormal
End Sub
Private Sub cmdSetNotFLI_Click()
  Call SetFLI(False)
End Sub
Private Sub cmdSetSpaceBeforeCaptionT_Click()
  Call SetSpaceBeforeCaptionT(True)
End Sub
Private Sub cmdSetNotSpaceBeforeCaptionT_Click()
  Call SetSpaceBeforeCaptionT(False)
End Sub
Private Sub cmdSetPageBreakBeforeH_Click()
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call SetPageBreakBefore(g_strStyleHeading1, True)
  Call SetPageBreakBefore(g_strStyleHI1, False)
  Call SetPageBreakBefore(g_strStyleHIS1, False)
End Sub
Private Sub cmdSetNotPageBreakBeforeH_Click()
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call SetPageBreakBefore(g_strStyleHeading1, False)
  Call SetPageBreakBefore(g_strStyleHI1, False)
  Call SetPageBreakBefore(g_strStyleHIS1, False)
End Sub
Private Sub cmdSetPageBreakBeforeAltH_Click()
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call SetPageBreakBefore(g_strStyleHISA1, True)
  Call SetPageBreakBefore(g_strStyleHHI1, False)
  Call SetPageBreakBefore(g_strStyleHHIS1, False)
End Sub
Private Sub cmdSetNotPageBreakBeforeAltH_Click()
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call SetPageBreakBefore(g_strStyleHISA1, False)
  Call SetPageBreakBefore(g_strStyleHHI1, False)
  Call SetPageBreakBefore(g_strStyleHHIS1, False)
End Sub
Private Sub cmdSetLeftIndentForTOC_Click()
  Call SetLeftIndentFotTOC(False, True)
End Sub
Private Sub cmdSetNotLeftIndentForTOC_Click()
  Call SetLeftIndentFotTOC(False, False)
End Sub
Private Sub cmdSetLeftIndentForBwtTOC_Click()
  Call SetLeftIndentFotTOC(True, True)
End Sub
Private Sub cmdSetNotLeftIndentForBwtTOC_Click()
  Call SetLeftIndentFotTOC(True, False)
End Sub
Private Sub cmdSetBaldHeadings_Click()
  Call SetBoldHeadings(False, True)
End Sub
Private Sub cmdSetNotBaldHeadings_Click()
  Call SetBoldHeadings(False, False)
End Sub
Private Sub cmdSetBaldAltHeadings_Click()
  Call SetBoldHeadings(True, True)
End Sub
Private Sub cmdSetNotBaldAltHeadings_Click()
  Call SetBoldHeadings(True, False)
End Sub
Private Sub cmdSetPlusSizeHeadings_Click()
  Call SetPlusSizeHeadings(True)
End Sub
Private Sub cmdSetNotPlusSizeHeadings_Click()
  Call SetPlusSizeHeadings(False)
End Sub
Private Sub cmdVisioVBAProject_Click()
  Call ProcessTextInCurrentDocumentToFormVBACodeForXMLInVisioProject
  Unload Me
End Sub
Private Sub cmdAddESKDListBWT64_Click()
  Call Create_ESKD_bwt_List_AltHeadings(Me.chkNextStyleBody1.Value)
  Call Create_ESKD_bwt_List_AltAppendices(Me.chkNextStyleBody1.Value)
  Call OptionDialog
End Sub
Private Sub cmdAddEngListBWT64_Click()
  Call Create_Eng_bwt_List_AltHeadings(Me.chkNextStyleBody1.Value)
  Call Create_Eng_bwt_List_AltAppendices(Me.chkNextStyleBody1.Value)
  Call OptionDialog
End Sub
Private Sub cmdAddESPD_A_ListBWT64_Click()
  Call Create_ESPD_bwt_List_AltHeadings(Me.chkNextStyleBody1.Value)
  Call Create_ESPD_bwt_List_AltAppendices(Me.chkNextStyleBody1.Value)
  Call OptionDialog
End Sub
Private Sub cmdAddESPD_1_ListBWT64_Click()
  Call Create_ESPD_bwt_List_AltHeadings(Me.chkNextStyleBody1.Value)
  Call Create_ESPD_bwt_List_AltAppendices(Me.chkNextStyleBody1.Value, True)
  Call OptionDialog
End Sub
Private Sub cmdAddNTOListBWT64_Click()
  Call Create_ESKD_bwt_List_AltHeadings(Me.chkNextStyleBody1.Value)
  Call Create_ESKD_bwt_List_AltAppendices(Me.chkNextStyleBody1.Value, True)
  Call OptionDialog
End Sub
Private Sub cmdApplyHeadings1_Click()
  Application.ScreenUpdating = False
  Call SymbolAfterH
  Call OptionsApplyHeadings("1")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdApplyHeadings15_Click()
  Application.ScreenUpdating = False
  Call SymbolAfterH
  Call OptionsApplyHeadings("1-5")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdApplyHeadings6_Click()
  Application.ScreenUpdating = False
  Call SymbolAfterH
  Call OptionsApplyHeadings("6")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdApplyHeadings16_Click()
  Application.ScreenUpdating = False
  Call SymbolAfterH
  Call OptionsApplyHeadings("1-6")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdApplyLists_Click()
  Application.ScreenUpdating = False
  Call SymbolAfterL
  Call OptionsApplyLists
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub CopyStylesFromFileVar(s As String, Optional blnPersonalStyles As Boolean)
  Dim blnApply As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnApply = True
  Else
    blnApply = False
  End If
  Dim bSFV As Byte
  With Me
    If .optStyleFileVarListnum.Value Then
      bSFV = 1
    ElseIf .optStyleFileVarNoListnum.Value Then
      bSFV = 2
    Else
      bSFV = 1
    End If
  End With
  Call DefineWordVariable(False, wv_StyleFileVar, g_bDefaultStyleFileVar, bSFV)
  Dim blnError As Boolean
  If blnPersonalStyles = True Then
    Call CopyBWTStylesFromFile(s, blnError)
  Else
    Select Case bSFV
      Case 1
        Call CopyBWTStylesFromFile(s & "_LISTNUM", blnError)
      Case 2
        Call CopyBWTStylesFromFile(s, blnError)
    End Select
  End If
  If blnError Then
    Exit Sub
  End If
  If blnApply Then
    Select Case bSFV
      Case 1
        Me.chkUseListnumH1 = True
        Me.chkNextStyleBody1 = True
      Case 2
        Me.chkUseListnumH1 = False
        Me.chkNextStyleBody1 = False
    End Select
    Call DefineWordVariable(False, wv_UseListnumH1, g_blnDefaultUseListnumH1, Me.chkUseListnumH1)
    Call DefineWordVariable(False, wv_NextStyleBody1, g_blnDefaultNextStyleBody1, Me.chkNextStyleBody1)
    Application.ScreenUpdating = False
    Call SymbolAfterH
    Call RepairBookmarksForListnumParagraphs
    Call OptionsApplyHeadings("1-6")
    Call G_UpdateFields2
    Application.ScreenUpdating = True
    Unload Me
  Else
  End If
End Sub
Private Sub cmdClearListnumStartValues_Click()
  Application.ScreenUpdating = False
  Call NumberingHAH
  Call ProcessNumberingHAH("Clear_LISTNUM_start_values")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdDeleteBWT6CharacterStyles_Click()
  Call DeleteBWT6CharacterStyles
End Sub
Private Sub cmdDeleteHeadingAlias_Click()
  Call DeleteHeadingAlias
End Sub
Private Sub cmdDisableFunctions_Click()
  Call ChangeFunctions(0)
  Call OptionDialog
End Sub
Private Sub cmdEnableFunctions_Click()
  Call ChangeFunctions(1)
  Call OptionDialog
End Sub
Private Sub cmdHideBuildinStyleNames_Click()
  ActiveDocument.FormattingShowUserStyleName = True
End Sub
Private Sub cmdPasteStylesFromFile_Click()
  Dim blnApply As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnApply = True
  Else
    blnApply = False
  End If
Dim F As Object
  Set F = Application.FileDialog(msoFileDialogFilePicker)
  Dim varFile As Variant
  On Error Resume Next
  With F
    .InitialFileName = VBA.Environ("appdata") & "\Microsoft\Word\STARTUP\BWT\Styles\User"
    .Show
    .AllowMultiSelect = False
    For Each varFile In .SelectedItems
      ActiveDocument.CopyStylesFromTemplate (varFile)
    Next varFile
  End With
  If Err.Number <> 0 Then
    MsgBox "Выбран неверный файл!"
    Exit Sub
  End If
  On Error GoTo 0
Dim dr
Dim LM, RM, PW
Dim W
Dim nTab
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  W = PW - LM - RM
  Call DefineStylesP
  nTab = ActiveDocument.Styles(g_strStyleEq1L).ParagraphFormat.TabStops(1).Position
  If Abs(nTab - W) > 0.1 Then
    LM = Round(PointsToCentimeters(LM) * 100) / 100
    RM = Round(PointsToCentimeters(RM) * 100) / 100
    dr = MsgBox("Исправить табуляцию в стилях" _
       & vbLf & "текущего файла, чтобы она соответствовала" _
       & vbLf & "боковым полям текущей страницы:" _
       & vbLf & LM & " и " & RM & " см?", vbYesNo, "Проверка стилей")
    If dr = 6 Then
      Call CreateEquationTabstops
    End If
  End If
  Dim bSFV As Byte
  With Me
    If .optStyleFileVarListnum.Value Then
      bSFV = 1
    ElseIf .optStyleFileVarNoListnum.Value Then
      bSFV = 2
    Else
      bSFV = 1
    End If
  End With
  Call DefineWordVariable(False, wv_StyleFileVar, g_bDefaultStyleFileVar, bSFV)
  If blnApply Then
    Select Case bSFV
      Case 1
        Me.chkUseListnumH1 = True
        Me.chkNextStyleBody1 = True
      Case 2
        Me.chkUseListnumH1 = False
        Me.chkNextStyleBody1 = False
    End Select
    Call DefineWordVariable(False, wv_UseListnumH1, g_blnDefaultUseListnumH1, Me.chkUseListnumH1)
    Call DefineWordVariable(False, wv_NextStyleBody1, g_blnDefaultNextStyleBody1, Me.chkNextStyleBody1)
    Application.ScreenUpdating = False
    Call SymbolAfterH
    Call RepairBookmarksForListnumParagraphs
    Call OptionsApplyHeadings("1-6")
    Call G_UpdateFields2
    Application.ScreenUpdating = True
    Unload Me
  Else
  End If
End Sub
Private Sub cmdProcess_LISTNUM_Alt_Click()
  Application.ScreenUpdating = False
  Call StylesTab
  Call NumberingHAH
  Call ProcessNumberingHAH("Process_LISTNUM_Alt")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdProcess_LISTNUM_NoAlt_Click()
  Application.ScreenUpdating = False
  Call StylesTab
  Call NumberingHAH
  Call ProcessNumberingHAH("Process_LISTNUM_NoAlt")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdProcessNumbering_H_Ha_Click()
  Application.ScreenUpdating = False
  Call NumberingHAH
  Call ProcessNumberingHAH("All")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdProcessNumbering_H_Ha_Reset_Click()
  Application.ScreenUpdating = False
  With Me
    .chkDocumentInAppendix = False
    .optNumberingAH3.Value = True
    .txtStartNumberAH.Text = 0
    .chkProcessNumberingH = True
    .txtStartNumberH.Text = 0
    .optNumberingAH3a.Value = True
    .txtStartNumberAHa.Text = 0
    .chkProcessNumberingHa = True
    .txtStartNumberHa.Text = 0
  End With
  Call NumberingHAH
  Call ProcessNumberingHAH("All")
  With Me
    If Me.optStyleFileVarListnum.Value Then
      Me.chkProcessListnum = True
    ElseIf Me.optStyleFileVarNoListnum.Value Then
      Me.chkProcessListnum = False
    End If
    Select Case g_bDefaultNumberingAH
      Case 1
        .optNumberingAH1.Value = True
      Case 2
        .optNumberingAH2.Value = True
      Case 3
        .optNumberingAH3.Value = True
    End Select
    Select Case g_bDefaultNumberingAHa
      Case 1
        .optNumberingAH1a.Value = True
      Case 2
        .optNumberingAH2a.Value = True
      Case 3
        .optNumberingAH3a.Value = True
    End Select
    .chkDocumentInAppendix = g_blnDefaultDocumentInAppendix
    .chkProcessNumberingH = g_blnDefaultNumberingH
    .chkProcessNumberingHa = g_blnDefaultNumberingHa
    .txtStartNumberH.Text = g_intDefaultStartNumberH
    .txtStartNumberHa.Text = g_intDefaultStartNumberHa
    .txtStartNumberAH.Text = g_intDefaultStartNumberAH
    .txtStartNumberAHa.Text = g_intDefaultStartNumberAHa
  End With
  Call NumberingHAH
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdProcessNumberingHa_Click()
  Application.ScreenUpdating = False
  Call NumberingHAH
  Call ProcessNumberingHAH("Alt")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdCopyStylesFromFile_bwt_12pt_Click()
  Call CopyStylesFromFileVar("bwt_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_bwt_14pt_Click()
  Call CopyStylesFromFileVar("bwt_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_PZ_12pt_Click()
  Call CopyStylesFromFileVar("PZ_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_PZ_14pt_Click()
  Call CopyStylesFromFileVar("PZ_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_2001_165mm_12pt_Click()
  Call CopyStylesFromFileVar("report_2001_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_2001_165mm_14pt_Click()
  Call CopyStylesFromFileVar("report_2001_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_732_12pt_Click()
  Call CopyStylesFromFileVar("report_7.32_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_732_14pt_Click()
  Call CopyStylesFromFileVar("report_7.32_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_RV1_12pt_Click()
  Call CopyStylesFromFileVar("report_RV1_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_RV1_14pt_Click()
  Call CopyStylesFromFileVar("report_RV1_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_RV2_12pt_Click()
  Call CopyStylesFromFileVar("report_RV2_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_report_RV2_14pt_Click()
  Call CopyStylesFromFileVar("report_RV2_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_ESPD_2_12pt_Click()
  Call CopyStylesFromFileVar("ESPD_2_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_ESPD_2_14pt_Click()
  Call CopyStylesFromFileVar("ESPD_2_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_ESPD_A_12pt_Click()
  Call CopyStylesFromFileVar("ESPD_A_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_ESPD_A_14pt_Click()
  Call CopyStylesFromFileVar("ESPD_A_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_icd_en_12pt_Click()
  Call CopyStylesFromFileVar("english_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_icd_en_14pt_Click()
  Call CopyStylesFromFileVar("english_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_req_12pt_Click()
  Call CopyStylesFromFileVar("requirements_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_req_14pt_Click()
  Call CopyStylesFromFileVar("requirements_14pt")
End Sub
Private Sub cmdCopyStylesFromFile_compact_12pt_Click()
  Call CopyStylesFromFileVar("compact_12pt")
End Sub
Private Sub cmdCopyStylesFromFile_compact_14pt_Click()
  Call CopyStylesFromFileVar("compact_14pt")
End Sub
Private Sub cmdCopyStylesFromFile1_Click()
  Call CopyStylesFromFileVar("1", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile2_Click()
  Call CopyStylesFromFileVar("2", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile3_Click()
  Call CopyStylesFromFileVar("3", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile4_Click()
  Call CopyStylesFromFileVar("4", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile5_Click()
  Call CopyStylesFromFileVar("5", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile6_Click()
  Call CopyStylesFromFileVar("6", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile7_Click()
Dim blnError As Boolean
  Call CopyStylesFromFileVar("7", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile8_Click()
  Call CopyStylesFromFileVar("8", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub cmdCopyStylesFromFile9_Click()
  Call CopyStylesFromFileVar("9", True)
  If KeyPressed(VK_ESCAPE) Then Unload Me
End Sub
Private Sub UpdateTOCs()
  Call UpdateTOC2020
  Call UpdateBwtTOC
  Beep
End Sub
Private Sub cmdCreateStylesBWT_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesBWT_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesBWT_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesBWT_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesSTO_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesSTO_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesSTO_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesSTO_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesCompact_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25 - 0.5, 0, 2 - 0.5)
  Call CreateStylesCompact_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesCompact_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25 - 0.25, 0, 2 - 0.25)
  Call CreateStylesCompact_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesICD_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesICD_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesICD_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesICD_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesEspdA_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2, 2)
  Call CreateStylesEspdA_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesEspdA_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2, 2)
  Call CreateStylesEspdA_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesRSSNTO_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesNTO2017_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesRSSNTO_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesNTO2017_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesPZ_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesPZ_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesPZ_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesPZ_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesReportRV_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesReportRV_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesReportRV_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2)
  Call CreateStylesReportRV_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesEspd1_12_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2, 2)
  Call CreateStylesEspd1_12
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateStylesEspd1_14_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call BWT7_RepairHeadingAlias
  Call ChangeListTemplateLinkedStyleBWT64(Me.chkNextStyleBody1.Value)
  Call ChangeListTemplateNumberPosition(1.25, 0, 2, 2)
  Call CreateStylesEspd1_14
  Call UpdateTOCs
  Application.ScreenUpdating = True
  Unload Me
  Beep
End Sub
Private Sub cmdCreateEquationTabstops_Click()
  Application.ScreenUpdating = False
  Call DeveloperTab
  Call CreateEquationTabstops
  Application.ScreenUpdating = True
  Unload Me
End Sub
Private Sub cmdFindAZ1_Click()
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = " \([A-Я][A-Я]"
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindContinue
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchAllWordForms = False
    .MatchSoundsLike = False
    .MatchWildcards = True
  End With
  Selection.Find.Execute
End Sub
Private Sub cmdOK_Click()
  Call SaveAllOptions
  Call ReopenRefDialog
  Unload Me
End Sub
Private Sub SaveAllOptions()
  Call NumberingFTE
  Call CaptionSeparatorFTE
  Call TextLabelsFT
  Call SymbolAfterCaptionFT
  Call CaptionPositionFT
  Call NumberingFTEA
  Call CaptionSeparatorFTEA
  Call TextLabelsFTA
  Call SymbolAfterCaptionFTA
  Call SymbolAfterH
  Call SymbolAfterL
  Call BigShiftRule
  Call HeaderFooterTab
  Call StructureTab
  Call NumberingHAH
  Call DeveloperTab
  Call StylesTab
End Sub
Private Sub cmdApply_Click()
  Application.ScreenUpdating = False
  Call SaveAllOptions
  On Error GoTo LineError
  Call DefineStylesP
  Call DefineStylesL
  Call DefineListNumNames
  Dim vSomeVariable
  vSomeVariable = ActiveDocument.Styles(g_strStyleBaseBWT)
  vSomeVariable = ActiveDocument.Styles(g_strStyleBT)
  vSomeVariable = ActiveDocument.Styles(g_strStyleEq1L)
  vSomeVariable = ActiveDocument.Styles(g_strStyleEq1C)
  vSomeVariable = ActiveDocument.Styles("hh3")
  On Error GoTo 0
  Call ApplyAllOptionsFTE
  Call OptionsApplyHeadings("1-6")
  Call OptionsApplyLists
Beep
  If KeyPressed(VK_ESCAPE) Then
    Unload Me
    Exit Sub
  Else
    Call OptionDialog
  End If
  Application.ScreenUpdating = True
  Exit Sub
LineError:
  MsgBox "Сначала надо вставить стили ГСТ 7 в документ."
End Sub
Private Sub cmdCancel_Click()
  Unload Me
End Sub
Private Sub cmdPageParamGostfFrame_Click()
Dim nCor1 As Single
  If chkGostFrameMargin7mm = True Then
    nCor1 = 2
  Else
    nCor1 = 0
  End If
  With Me
    .txtPageMarginLeft.Text = 25 - nCor1 / 2
    .txtPageMarginRight.Text = 10 + nCor1 / 2
    .txtPageMarginTop.Text = 15 + nCor1
    .txtPageMarginBottom.Text = 25 + nCor1
    .txtPageGutter.Text = 0
    .txtHFVerTop.Text = 7
    .txtHFVerBottom.Text = 7
    .txtHFHorTop.Text = 7
    .txtHFHorBottom.Text = 0
  End With
End Sub
Private Sub cmdPageParamProgram_Click()
  With Me
    .txtPageMarginLeft.Text = 20
    .txtPageMarginRight.Text = 10
    .txtPageMarginTop.Text = 25
    .txtPageMarginBottom.Text = 15
    .txtPageGutter.Text = 0
    .txtHFVerTop.Text = "7"
    .txtHFVerBottom.Text = "7"
    .txtHFHorTop.Text = "7"
    .txtHFHorBottom.Text = "0"
  End With
End Sub
Private Sub cmdPageParamReport2001_Click()
  With Me
    .txtPageMarginLeft.Text = 20
    .txtPageMarginRight.Text = 10
    .txtPageMarginTop.Text = 20
    .txtPageMarginBottom.Text = 20
    .txtPageGutter.Text = 0
    .txtHFVerTop.Text = "7"
    .txtHFVerBottom.Text = "7"
    .txtHFHorTop.Text = "7"
    .txtHFHorBottom.Text = "0"
  End With
End Sub
Private Sub cmdPageParamReport2006_Click()
  With Me
    .txtPageMarginLeft.Text = 30
    .txtPageMarginRight.Text = 10
    .txtPageMarginTop.Text = 20
    .txtPageMarginBottom.Text = 20
    .txtPageGutter.Text = 0
    .txtHFVerTop.Text = "7"
    .txtHFVerBottom.Text = "7"
    .txtHFHorTop.Text = "7"
    .txtHFHorBottom.Text = "0"
  End With
End Sub
Private Sub cmdPageParamStandard_Click()
  With Me
    .txtPageMarginLeft.Text = 30
    .txtPageMarginRight.Text = 15
    .txtPageMarginTop.Text = 20
    .txtPageMarginBottom.Text = 20
    .txtPageGutter.Text = 0
    .txtHFVerTop.Text = "12,5"
    .txtHFVerBottom.Text = "12,5"
    .txtHFHorTop.Text = "12,5"
    .txtHFHorBottom.Text = "12,5"
  End With
End Sub
Private Sub cmdProgramDoc201_TZ_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc201_TZ("программы", "программу", "программе", "программой")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc201_TZ("комплекса программ", "комплекс программ", "комплексе программ", "комплексом программ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc201_TZ("ПММ", "ПММ", "ПММ", "ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc201_TZ("ПММ", "ПММ", "ПММ", "ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc202_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType4 = True Then
    Call ProgramDoc202(True)
  Else
    Call ProgramDoc202
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc401_12_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType4 = True Then
    Call ProgramDoc401_12(True)
  Else
    Call ProgramDoc401_12
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc402_13_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc402_13("программы")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc402_13("комплекса программ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc402_13("ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc402_13("ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc301_51_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc301_51("ПРОГРАММЕ", "испытуемой программы")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc301_51("КОМПЛЕКСУ ПРОГРАММ", "испытуемого комплекса программ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc301_51("ПММ", "испытуемой ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc301_51("ПММ", "испытуемой ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc404_81_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc404_81("программы", "программа")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc404_81("комплекса программ", "комплекс программ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc404_81("ПММ", "ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc404_81("ПММ", "ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc501_30_Click()
  cmdProgramDoc501_30.Caption = "Нет макроса"
  Beep
End Sub
Private Sub cmdProgramDoc502_31_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc502_31("программы", "ПРОГРАММЫ")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc502_31("комплекса программ", "КОМПЛЕКСА ПРОГРАММ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc502_31("ПММ", "ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc502_31("ПММ", "ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc503_32_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc503_32("программы", "ПРОГРАММЫ", "программой", "ПРОГРАММЕ")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc503_32("комплекса программ", "КОМПЛЕКСА ПРОГРАММ", "комплексом программ", "КОМПЛЕКСЕ ПРОГРАММ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc503_32("ПММ", "ПММ", "ПММ", "ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc503_32("ПММ", "ПММ", "ПММ", "ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc504_33_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc504_33("программы", "ПРОГРАММЫ", "программой", "ПРОГРАММЕ")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc504_33("комплекса программ", "КОМПЛЕКСА ПРОГРАММ", "комплексом программ", "КОМПЛЕКСУ ПРОГРАММ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc504_33("ПММ", "ПММ", "ПММ", "ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc504_33("ПММ", "ПММ", "ПММ", "ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc505_34_Click()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call SaveAllOptions
  If Me.optProgramDocType1 = True Then
    Call ProgramDoc505_34("программы", "ПРОГРАММЫ")
  ElseIf Me.optProgramDocType2 = True Then
    Call ProgramDoc505_34("комплекса программ", "КОМПЛЕКСА ПРОГРАММ")
  ElseIf Me.optProgramDocType3 = True Then
    Call ProgramDoc505_34("ПММ", "ПММ")
  ElseIf Me.optProgramDocType4 = True Then
    Call ProgramDoc505_34("ПММ", "ПММ", True)
  End If
  R.Select
  Unload Me
End Sub
Private Sub cmdProgramDoc507_20_Click()
  cmdProgramDoc507_20.Caption = "Нет макроса"
  Beep
End Sub
Private Sub cmdRepairBookmarks_Click()
  Call RepairBookmarksForListnumParagraphs
  Beep
End Sub
Private Sub cmdReplace1_Click()
  Call ExecuteReplace(1)
End Sub
Private Sub cmdReplace2_Click()
  Call ExecuteReplace(2)
End Sub
Private Sub cmdReplace3_Click()
  Call ExecuteReplace(3)
End Sub
Private Sub cmdReplace4_Click()
  Call ExecuteReplace(4)
End Sub
Private Sub cmdReplace5_Click()
  Call ExecuteReplace(5)
End Sub
Private Sub cmdReplaceBWT63_Click()
  Call BWT7_RepairHeadingAlias
  Call BWT6ToBWT7("первый раз")
  Beep
End Sub
Private Sub cmdReplaceBWT63_Repeat_Click()
  Call BWT7_RepairHeadingAlias
  Call BWT6ToBWT7("повтор")
  Beep
End Sub
Public Sub ReopenHFDialog()
  If frmBwtHeaderFooterDialog.visible Then
    Unload frmBwtHeaderFooterDialog
    Call InvokeHeaderFooterDialog
  End If
End Sub
Private Sub cmdReset_Click()
Dim blnVisible As Boolean
  If frmBwtHeaderFooterDialog.visible Then
    Unload frmBwtHeaderFooterDialog
    blnVisible = True
  End If
Dim blnRefDialogVisible As Boolean
  If frmBwtRefDialog.visible Then
    Unload frmBwtRefDialog
    blnRefDialogVisible = True
  End If
  Call DeleteAllWordVariables
  Unload Me
  If KeyPressed(VK_ESCAPE) Then
    Exit Sub
  Else
    Call OptionDialog
    If blnVisible = True Then
      Call InvokeHeaderFooterDialog
    End If
    If blnRefDialogVisible = True Then
      Call B_RefDialog
    End If
  End If
End Sub
Private Sub NumberingHAH()
  Call DefineWordVariable(False, wv_ProcessListnum, g_blnDefaultProcessListnum, Me.chkProcessListnum)
  Call DefineWordVariable(False, wv_UseListnumH1, g_blnDefaultUseListnumH1, Me.chkUseListnumH1)
  Call DefineWordVariable(False, wv_DocumentInAppendix, g_blnDefaultDocumentInAppendix, Me.chkDocumentInAppendix)
Dim bAH As Byte
Dim intSNAH As Integer
Dim blnH As Variant
Dim intSNH As Integer
  With Me
    If .optNumberingAH1.Value Then
      bAH = 1
    ElseIf .optNumberingAH2.Value Then
      bAH = 2
    ElseIf .optNumberingAH3.Value Then
      bAH = 3
    End If
  End With
  Call DefineWordVariable(False, wv_NumberingAH, g_bDefaultNumberingAH, bAH)
  Call DefineWordVariable(False, wv_StartNumberAH, g_intDefaultStartNumberAH, Me.txtStartNumberAH.Text)
  Call DefineWordVariable(False, wv_NumberingH, g_blnDefaultNumberingH, Me.chkProcessNumberingH)
  Call DefineWordVariable(False, wv_StartNumberH, g_intDefaultStartNumberH, Me.txtStartNumberH.Text)
Dim bAHa As Byte
Dim intSNAHa As Integer
Dim blnHa As Variant
Dim intSNHa As Integer
  With Me
    If .optNumberingAH1a.Value Then
      bAHa = 1
    ElseIf .optNumberingAH2a.Value Then
      bAHa = 2
    ElseIf .optNumberingAH3a.Value Then
      bAHa = 3
    End If
  End With
  Call DefineWordVariable(False, wv_NumberingAHa, g_bDefaultNumberingAHa, bAHa)
  Call DefineWordVariable(False, wv_StartNumberAHa, g_intDefaultStartNumberAHa, Me.txtStartNumberAHa.Text)
  Call DefineWordVariable(False, wv_NumberingHa, g_blnDefaultNumberingHa, Me.chkProcessNumberingHa)
  Call DefineWordVariable(False, wv_StartNumberHa, g_intDefaultStartNumberHa, Me.txtStartNumberHa.Text)
End Sub
Private Sub chkProcessNumberingH_Click()
On Error Resume Next
  If Me.txtStartNumberH.Enabled = False Then
    Me.txtStartNumberH.Enabled = True
    Me.txtStartNumberH.SetFocus
  Else
    Me.txtStartNumberH.Enabled = False
  End If
End Sub
Private Sub cmdProcessNumberingH_Click()
  Application.ScreenUpdating = False
  Call NumberingHAH
  Call ProcessNumberingHAH("NoAlt")
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub DeveloperTab()
  Call DefineWordVariable(False, wv_BasedOnHAH, g_blnDefaultBasedOnHAH, Me.chkBasedOnHAH)
  Call DefineWordVariable(False, wv_NextStyleBody1, g_blnDefaultNextStyleBody1, Me.chkNextStyleBody1)
End Sub
Private Sub StylesTab()
Dim bSFV As Byte
  With Me
    If .optStyleFileVarListnum.Value Then
      bSFV = 1
    ElseIf .optStyleFileVarNoListnum.Value Then
      bSFV = 2
    End If
  End With
  Call DefineWordVariable(False, wv_StyleFileVar, g_bDefaultStyleFileVar, bSFV)
End Sub
Private Sub BigShiftRule()
Dim bBSR As Byte
Dim bBSRa As Byte
  With Me
    If .optSmartShiftRule1.Value Then
      bBSR = 1
    ElseIf .optSmartShiftRule2.Value Then
      bBSR = 2
    End If
    If .optSmartShiftRule1a.Value Then
      bBSRa = 1
    ElseIf .optSmartShiftRule2a.Value Then
      bBSRa = 2
    End If
  End With
  Call DefineWordVariable(False, wv_SmartShiftRule, g_bDefaultSmartShiftRule, bBSR)
  Call DefineWordVariable(False, wv_SmartShiftRuleA, g_bDefaultSmartShiftRuleA, bBSRa)
End Sub
Private Sub HeaderFooterTab()
  Call DefineWordVariable(False, wv_GostFrameMargin7mm, g_blnDefaultGostFrameMargin7mm, Me.chkGostFrameMargin7mm)
  Call DefineWordVariable(False, wv_GostFrameCopy, g_blnDefaultGostFrameCopy, Me.chkGostFrameCopy)
  Call DefineWordVariable(False, wv_GostFrameFormatA4, g_blnDefaultGostFrameFormatA4, Me.chkGostFrameFormatA4)
  Call DefineWordVariable(False, wv_GostFrameDeleteHF, g_blnDefaultGostFrameDeleteHF, Me.chkGostFrameDeleteHF)
Dim strPageMarginOption As Variant
Dim strPageMarginLeft As Variant
Dim strPageMarginRight As Variant
Dim strPageMarginTop As Variant
Dim strPageMarginBottom As Variant
Dim strPageGutter As Variant
  With Me
    If .optPageMargin1.Value Then
      strPageMarginOption = g_strPageMarginOption3
    ElseIf .optPageMargin2.Value Then
      strPageMarginOption = g_strDefaultPageMarginOption
    ElseIf .optPageMargin3.Value Then
      strPageMarginOption = g_strPageMarginOption2
    End If
    strPageMarginLeft = .txtPageMarginLeft
    strPageMarginRight = .txtPageMarginRight
    strPageMarginTop = .txtPageMarginTop
    strPageMarginBottom = .txtPageMarginBottom
    strPageGutter = .txtPageGutter
  End With
  Call DefineWordVariable(False, wv_PageMarginOption, g_strDefaultPageMarginOption, strPageMarginOption)
  Call DefineWordVariable(False, wv_PageMarginLeft, g_strDefaultPageMarginLeft, strPageMarginLeft)
  Call DefineWordVariable(False, wv_PageMarginRight, g_strDefaultPageMarginRight, strPageMarginRight)
  Call DefineWordVariable(False, wv_PageMarginTop, g_strDefaultPageMarginTop, strPageMarginTop)
  Call DefineWordVariable(False, wv_PageMarginBottom, g_strDefaultPageMarginBottom, strPageMarginBottom)
  Call DefineWordVariable(False, wv_PageGutter, g_strDefaultPageGutter, strPageGutter)
Dim strHFOption As Variant
Dim strHFVerTop As Variant
Dim strHFVerBottom As Variant
Dim strHFHorTop As Variant
Dim strHFHorBottom As Variant
  With Me
    If .optHF1.Value Then
      strHFOption = g_strHFOption3
    ElseIf .optHF2.Value Then
      strHFOption = g_strDefaultHFOption
    ElseIf .optHF3.Value Then
      strHFOption = g_strHFOption2
    End If
    strHFVerTop = .txtHFVerTop
    strHFVerBottom = .txtHFVerBottom
    strHFHorTop = .txtHFHorTop
    strHFHorBottom = .txtHFHorBottom
  End With
  Call DefineWordVariable(False, wv_HFOption, g_strDefaultHFOption, strHFOption)
  Call DefineWordVariable(False, wv_HFVerTop, g_strDefaultHFVerTop, strHFVerTop)
  Call DefineWordVariable(False, wv_HFVerBottom, g_strDefaultHFVerBottom, strHFVerBottom)
  Call DefineWordVariable(False, wv_HFHorTop, g_strDefaultHFHorTop, strHFHorTop)
  Call DefineWordVariable(False, wv_HFHorBottom, g_strDefaultHFHorBottom, strHFHorBottom)
End Sub
Private Sub StructureTab()
Dim bProgStruct As Byte
  With Me
    If .optProgramDocType1.Value Then
      bProgStruct = 1
    ElseIf .optProgramDocType2.Value Then
      bProgStruct = 2
    ElseIf .optProgramDocType3.Value Then
      bProgStruct = 3
    ElseIf .optProgramDocType4.Value Then
      bProgStruct = 4
    End If
  End With
Dim bReportStruct As Byte
  With Me
    If .optReportType2001.Value Then
      bReportStruct = 1
    ElseIf .optReportType2006.Value Then
      bReportStruct = 2
    End If
  End With
  Call DefineWordVariable(False, wv_ProgramDocType, g_bDefaultProgramDocType, bProgStruct)
  Call DefineWordVariable(False, wv_ReportType, g_bDefaultReportType, bReportStruct)
End Sub
Private Sub SymbolAfterL()
Dim bSAL1 As Byte
  With Me
    If .optNoneSymbolAfterL1.Value Then
      bSAL1 = 0
    ElseIf .optSpaceSymbolAfterL1.Value Then
      bSAL1 = 1
    ElseIf .optTabSymbolAfterL1.Value Then
      bSAL1 = 2
    ElseIf .optBreakSymbolAfterL1.Value Then
      bSAL1 = 3
    End If
  End With
  Call DefineWordVariable(False, wv_SymbolAfterL1, g_bDefaultSymbolAfterL1, bSAL1)
Dim bSASpL1 As Byte
Dim bSASpL2 As Byte
Dim bSASpL3 As Byte
  With Me
    If .optNoneSymbolAfterSpL1.Value Then
      bSASpL1 = 0
    ElseIf .optSpaceSymbolAfterSpL1.Value Then
      bSASpL1 = 1
    ElseIf .optTabSymbolAfterSpL1.Value Then
      bSASpL1 = 2
    ElseIf .optBreakSymbolAfterSpL1.Value Then
      bSASpL1 = 3
    End If
    If .optNoneSymbolAfterSpL2.Value Then
      bSASpL2 = 0
    ElseIf .optSpaceSymbolAfterSpL2.Value Then
      bSASpL2 = 1
    ElseIf .optTabSymbolAfterSpL2.Value Then
      bSASpL2 = 2
    ElseIf .optBreakSymbolAfterSpL2.Value Then
      bSASpL2 = 3
    End If
    If .optNoneSymbolAfterSpL3.Value Then
      bSASpL3 = 0
    ElseIf .optSpaceSymbolAfterSpL3.Value Then
      bSASpL3 = 1
    ElseIf .optTabSymbolAfterSpL3.Value Then
      bSASpL3 = 2
    ElseIf .optBreakSymbolAfterSpL3.Value Then
      bSASpL3 = 3
    End If
  End With
  Call DefineWordVariable(False, wv_SymbolAfterSpL1, g_bDefaultSymbolAfterSpL1, bSASpL1)
  Call DefineWordVariable(False, wv_SymbolAfterSpL2, g_bDefaultSymbolAfterSpL2, bSASpL2)
  Call DefineWordVariable(False, wv_SymbolAfterSpL3, g_bDefaultSymbolAfterSpL3, bSASpL3)
  Call DefineWordVariable(False, wv_UseListnumL1, g_blnDefaultUseListnumL1, Me.chkUseListnumL1)
End Sub
Private Sub SymbolAfterH()
Dim bSAH1 As Byte
Dim bSAAH1 As Byte
Dim bSAH2 As Byte
Dim bSAHI2 As Byte
Dim bSAHIS2 As Byte
Dim bSABibl As Byte
Dim bSACtrlShift As Byte
Dim bSACtrlAlt As Byte
Dim bSAAlt As Byte
  With Me
    If .optNoneSymbolAfterH1.Value Then
      bSAH1 = 0
    ElseIf .optSpaceSymbolAfterH1.Value Then
      bSAH1 = 1
    ElseIf .optTabSymbolAfterH1.Value Then
      bSAH1 = 2
    ElseIf .optBreakSymbolAfterH1.Value Then
      bSAH1 = 3
    End If
    If .optNoneSymbolAfterAH1.Value Then
      bSAAH1 = 0
    ElseIf .optSpaceSymbolAfterAH1.Value Then
      bSAAH1 = 1
    ElseIf .optTabSymbolAfterAH1.Value Then
      bSAAH1 = 2
    ElseIf .optBreakSymbolAfterAH1.Value Then
      bSAAH1 = 3
    End If
    If .optNoneSymbolAfterH2.Value Then
      bSAH2 = 0
    ElseIf .optSpaceSymbolAfterH2.Value Then
      bSAH2 = 1
    ElseIf .optTabSymbolAfterH2.Value Then
      bSAH2 = 2
    ElseIf .optBreakSymbolAfterH2.Value Then
      bSAH2 = 3
    End If
    If .optNoneSymbolAfterHI2.Value Then
      bSAHI2 = 0
    ElseIf .optSpaceSymbolAfterHI2.Value Then
      bSAHI2 = 1
    ElseIf .optTabSymbolAfterHI2.Value Then
      bSAHI2 = 2
    ElseIf .optBreakSymbolAfterHI2.Value Then
      bSAHI2 = 3
    End If
    If .optNoneSymbolAfterHIS2.Value Then
      bSAHIS2 = 0
    ElseIf .optSpaceSymbolAfterHIS2.Value Then
      bSAHIS2 = 1
    ElseIf .optTabSymbolAfterHIS2.Value Then
      bSAHIS2 = 2
    ElseIf .optBreakSymbolAfterHIS2.Value Then
      bSAHIS2 = 3
    End If
    If .optNoneSymbolAfterBibl.Value Then
      bSABibl = 0
    ElseIf .optSpaceSymbolAfterBibl.Value Then
      bSABibl = 1
    ElseIf .optTabSymbolAfterBibl.Value Then
      bSABibl = 2
    ElseIf .optBreakSymbolAfterBibl.Value Then
      bSABibl = 3
    End If
    If .optNoneSymbolCtrlShift.Value Then
      bSACtrlShift = 0
    ElseIf .optSpaceSymbolCtrlShift.Value Then
      bSACtrlShift = 1
    ElseIf .optTabSymbolCtrlShift.Value Then
      bSACtrlShift = 2
    ElseIf .optBreakSymbolCtrlShift.Value Then
      bSACtrlShift = 3
    End If
    If .optNoneSymbolAlt.Value Then
      bSAAlt = 0
    ElseIf .optSpaceSymbolAlt.Value Then
      bSAAlt = 1
    ElseIf .optTabSymbolAlt.Value Then
      bSAAlt = 2
    ElseIf .optBreakSymbolAlt.Value Then
      bSAAlt = 3
    End If
    If .optNoneSymbolCtrlAlt.Value Then
      bSACtrlAlt = 0
    ElseIf .optSpaceSymbolCtrlAlt.Value Then
      bSACtrlAlt = 1
    ElseIf .optTabSymbolCtrlAlt.Value Then
      bSACtrlAlt = 2
    ElseIf .optBreakSymbolCtrlAlt.Value Then
      bSACtrlAlt = 3
    End If
  End With
  Call DefineWordVariable(False, wv_SymbolAfterH1, g_bDefaultSymbolAfterH1, bSAH1)
  Call DefineWordVariable(False, wv_SymbolAfterAH1, g_bDefaultSymbolAfterAH1, bSAAH1)
  Call DefineWordVariable(False, wv_SymbolAfterH2, g_bDefaultSymbolAfterH2, bSAH2)
  Call DefineWordVariable(False, wv_SymbolAfterHI2, g_bDefaultSymbolAfterHI2, bSAHI2)
  Call DefineWordVariable(False, wv_SymbolAfterHIS2, g_bDefaultSymbolAfterHIS2, bSAHIS2)
  Call DefineWordVariable(False, wv_SymbolAfterBibl, g_bDefaultSymbolAfterBibl, bSABibl)
  Call DefineWordVariable(False, wv_SymbolAfterCtrlShift, g_bDefaultSymbolAfterCtrlShift, bSACtrlShift)
  Call DefineWordVariable(False, wv_SymbolAfterAlt, g_bDefaultSymbolAfterAlt, bSAAlt)
  Call DefineWordVariable(False, wv_SymbolAfterCtrlAlt, g_bDefaultSymbolAfterCtrlAlt, bSACtrlAlt)
  Call DefineWordVariable(False, wv_UseListnumH1, g_blnDefaultUseListnumH1, Me.chkUseListnumH1)
  Call DefineWordVariable(False, wv_AltApps, g_blnDefaultAltApps, Me.chkAltApps)
  Call DefineWordVariable(False, wv_DirectFormatting, g_blnDefaultDirectFormatting, Me.chkDirectFormatting)
End Sub
Private Sub cmdApplyNumberingFTE_Click()
  Application.ScreenUpdating = False
  Call NumberingFTE
  Call NumberingFTEA
  Call CaptionSeparatorFTE
  Call CaptionSeparatorFTEA
  Call SymbolAfterCaptionFT
  Call SymbolAfterCaptionFTA
  Call TextLabelsFT
  Call TextLabelsFTA
  Call CaptionPositionFT
  Call CreateCaptionsAll
  Call ReopenRefDialog
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdApplyOtherOptionsFTE_Click()
  Application.ScreenUpdating = False
  Call NumberingFTE
  Call NumberingFTEA
  Call CaptionSeparatorFTE
  Call CaptionSeparatorFTEA
  Call SymbolAfterCaptionFT
  Call SymbolAfterCaptionFTA
  Call TextLabelsFT
  Call TextLabelsFTA
  Call CaptionPositionFT
  Call ApplyOtherOptionsFTE
  Call ReopenRefDialog
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub ApplyAllOptionsFTE()
  Call CreateCaptionsAll(1)
  Call NumberingFTE
  Call NumberingFTEA
  Call CaptionSeparatorFTE
  Call CaptionSeparatorFTEA
  Call SymbolAfterCaptionFT
  Call SymbolAfterCaptionFTA
  Call TextLabelsFT
  Call TextLabelsFTA
  Call CaptionPositionFT
  Call CreateCaptionsAll
  Call ApplyOtherOptionsFTE
  Call ReopenRefDialog
End Sub
Private Sub cmdApplyAllOptionsFTE_Click()
  Application.ScreenUpdating = False
  Call ApplyAllOptionsFTE
  If KeyPressed(VK_ESCAPE) Then
    Exit Sub
  Else
    Call OptionDialog
  End If
  Application.ScreenUpdating = True
  Beep
End Sub
Sub SaveOptionsBeforeChangeNumerationFTE()
  Call NumberingFTE
  Call CaptionSeparatorFTE
  Call TextLabelsFT
  Call SymbolAfterCaptionFT
  Call CaptionPositionFT
  Call NumberingFTEA
  Call CaptionSeparatorFTEA
  Call TextLabelsFTA
  Call SymbolAfterCaptionFTA
End Sub
Private Sub NumberingFTE()
Dim bF As Byte
Dim bT As Byte
Dim bE As Byte
Dim bAFTE As Byte
  With Me
    If .optNumberingF1.Value Then
      bF = 0
    ElseIf .optNumberingF2.Value Then
      bF = 1
    ElseIf .optNumberingF3.Value Then
      bF = 2
    ElseIf .optNumberingF4.Value Then
      bF = 3
    End If
    If .optNumberingT1.Value Then
      bT = 0
    ElseIf .optNumberingT2.Value Then
      bT = 1
    ElseIf .optNumberingT3.Value Then
      bT = 2
    ElseIf .optNumberingT4.Value Then
      bT = 3
    End If
    If .optNumberingE1.Value Then
      bE = 0
    ElseIf .optNumberingE2.Value Then
      bE = 1
    ElseIf .optNumberingE3.Value Then
      bE = 2
    ElseIf .optNumberingE4.Value Then
      bE = 3
    End If
    If .optNumberingAFTE1.Value Then
      bAFTE = g_bDefaultNumberingAFTE
    ElseIf .optNumberingAFTE2.Value Then
      bAFTE = g_bDefaultNumberingAFTE + 1
    ElseIf .optNumberingAFTE3.Value Then
      bAFTE = g_bDefaultNumberingAFTE + 2
    ElseIf .optNumberingAFTE4.Value Then
      bAFTE = 99
    End If
  End With
  Call DefineWordVariable(False, wv_NumberingF, g_bDefaultNumberingF, bF)
  Call DefineWordVariable(False, wv_NumberingT, g_bDefaultNumberingT, bT)
  Call DefineWordVariable(False, wv_NumberingE, g_bDefaultNumberingE, bE)
  Call DefineWordVariable(False, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bAFTE)
  Call DefineWordVariable(False, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, Me.chkInsertCaptionSuffix)
  Call DefineWordVariable(False, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, Me.txtCaptionSuffix.Text)
Dim bEqGoToNextPar As Byte
  With Me
    If .optEqGoToNextParAlways.Value Then
      bEqGoToNextPar = 0
    ElseIf .optEqGoToNextParNever.Value Then
      bEqGoToNextPar = 1
    ElseIf .optEqGoToNextParSometimes.Value Then
      bEqGoToNextPar = 2
    End If
  End With
  Call DefineWordVariable(False, wv_EqGoToNextPar, g_bDefaultEqGoToNextPar, bEqGoToNextPar)
  Call DefineWordVariable(False, wv_EqParAbove, g_blnDefaultEqParAbove, Me.chkEqParAbove)
  Call DefineWordVariable(False, wv_EqParBelow, g_blnDefaultEqParBelow, Me.chkEqParBelow)
  Call DefineWordVariable(False, wv_EqWithoutGrid, g_blnDefaultEqWithoutGrid, Me.chkEqWithoutGrid)
  Call DefineWordVariable(False, wv_InsertParEq, g_blnDefaultInsertParEq, Me.chkInsertParEq)
  Call DefineWordVariable(False, wv_UpdateFieldsPP, g_blnDefaultUpdateFieldsPP, Me.chkUpdateFieldsPP)
  Call DefineWordVariable(False, wv_InsertFieldsOnly, g_blnDefaultInsertFieldsOnly, Me.chkInsertFieldsOnly)
  Call DefineWordVariable(False, wv_AlwaysTL, g_blnDefaultAlwaysTL, Me.chkAlwaysTL)
  Call DefineWordVariable(False, wv_NoUpdateFieldsAfterCaptionInsertion, _
    g_blnDefaultNoUpdateFieldsAfterCaptionInsertion, Me.chkNoUpdateFieldsAfterCaptionInsertion)
  Call DefineWordVariable(False, wv_ClearRef, g_blnDefaultClearRef, Me.chkClearRef)
  Call DefineWordVariable(False, wv_BoldTextLabelF, g_blnDefaultBoldTextLabelF, Me.chkBoldTextLabelF)
  Call DefineWordVariable(False, wv_BoldSymbolAfterCaptionF, g_blnDefaultBoldSymbolAfterCaptionF, Me.chkBoldSymbolAfterCaptionF)
  Call DefineWordVariable(False, wv_BoldTextLabelT, g_blnDefaultBoldTextLabelT, Me.chkBoldTextLabelT)
  Call DefineWordVariable(False, wv_BoldSymbolAfterCaptionT, g_blnDefaultBoldSymbolAfterCaptionT, Me.chkBoldSymbolAfterCaptionT)
  Call DefineWordVariable(False, wv_TableNoBottomLine, _
    g_blnDefaultTableNoBottomLine, Me.chkTableNoBottomLine)
  Call DefineWordVariable(False, wv_TableSpacing, _
    g_blnDefaultTableSpacing, Me.chkTableSpacing)
  Call DefineWordVariable(False, wv_OldTables, _
    g_blnDefaultOldTables, Me.chkOldTables)
End Sub
Private Sub CaptionSeparatorFTE()
Dim bCaptionSeparator As Byte
  With Me
    If .optCaptionSeparator1.Value Then
      bCaptionSeparator = g_bDefaultCaptionSeparator
    ElseIf .optCaptionSeparator2.Value Then
      bCaptionSeparator = g_bCaptionSeparator2
    Else
      bCaptionSeparator = g_bDefaultCaptionSeparator
    End If
  End With
  Call DefineWordVariable(False, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
End Sub
Public Sub TextLabelsFT()
Dim strTLF As String
Dim strTLT As String
  With Me
    If .optTextLabelFigure1.Value Then
      strTLF = g_strTextLabelFigure1
    ElseIf .optTextLabelFigure2.Value Then
      strTLF = g_strTextLabelFigure2
    ElseIf .optTextLabelFigure3.Value Then
      strTLF = g_strTextLabelFigure3
    ElseIf .optTextLabelFigure4.Value Then
      strTLF = g_strTextLabelFigure4
    ElseIf .optTextLabelFigure5.Value Then
      strTLF = txtTextLabelFigure.Text
    End If
    If .optTextLabelTable1.Value Then
      strTLT = g_strTextLabelTable1
    ElseIf .optTextLabelTable2.Value Then
      strTLT = g_strTextLabelTable2
    ElseIf .optTextLabelTable3.Value Then
      strTLT = g_strTextLabelTable3
    ElseIf .optTextLabelTable4.Value Then
      strTLT = g_strTextLabelTable4
    ElseIf .optTextLabelTable5.Value Then
      strTLT = txtTextLabelTable.Text
    End If
  End With
  Call DefineWordVariable(False, wv_TextLabelFigure, g_strDefaultTextLabelFigure, strTLF)
  Call DefineWordVariable(False, wv_TextLabelTable, g_strDefaultTextLabelTable, strTLT)
End Sub
Private Sub SymbolAfterCaptionFT()
Dim strSACF As String
Dim strSACT As String
  With Me
    If .optSymbolAfterCaptionF1.Value Then
      strSACF = g_strDefaultSymbolAfterCaptionF
    ElseIf .optSymbolAfterCaptionF2.Value Then
      strSACF = g_strSymbolAfterCaptionF2
    ElseIf .optSymbolAfterCaptionF3.Value Then
      strSACF = g_strSymbolAfterCaptionF3
    ElseIf .optSymbolAfterCaptionF4.Value Then
      strSACF = txtSymbolAfterCaptionF.Text
    End If
  End With
  With Me
    If .optSymbolAfterCaptionT1.Value Then
      strSACT = g_strDefaultSymbolAfterCaptionT
    ElseIf .optSymbolAfterCaptionT2.Value Then
      strSACT = g_strSymbolAfterCaptionT2
    ElseIf .optSymbolAfterCaptionT3.Value Then
      strSACT = g_strSymbolAfterCaptionT3
    ElseIf .optSymbolAfterCaptionT4.Value Then
      strSACT = txtSymbolAfterCaptionT.Text
    End If
  End With
  Call DefineWordVariable(False, wv_SymbolAfterCaptionF, g_strDefaultSymbolAfterCaptionF, strSACF)
  Call DefineWordVariable(False, wv_SymbolAfterCaptionT, g_strDefaultSymbolAfterCaptionT, strSACT)
End Sub
Private Sub CaptionPositionFT()
Dim bCFP As Byte
Dim bCTP As Byte
  With Me
    If .optCaptionFP1.Value Then
      bCFP = wdCaptionPositionAbove
    Else
      bCFP = wdCaptionPositionBelow
    End If
    If .optCaptionTP1.Value Then
      bCTP = wdCaptionPositionAbove
    Else
      bCTP = wdCaptionPositionBelow
    End If
  End With
  Call DefineWordVariable(False, wv_CaptionFigurePosition, g_bDefaultCaptionFigurePosition, bCFP)
  Call DefineWordVariable(False, wv_CaptionTablePosition, g_bDefaultCaptionTablePosition, bCTP)
End Sub
Private Sub NumberingFTEA()
Dim bASL As Byte
Dim bNAFTE As Byte
  If Me.chkNoAltNumbering Then
    bASL = 1
    bNAFTE = g_bDefaultNumberingAFTE
  Else
    bASL = g_bDefaultAltSectionLevel
    bNAFTE = g_bDefaultNumberingAFTEa
  End If
Dim bF As Byte
Dim bT As Byte
Dim bE As Byte
Dim bAFTE As Byte
  With Me
    If .optNumberingF1a.Value Then
      bF = 0
    ElseIf .optNumberingF2a.Value Then
      bF = bASL
    ElseIf .optNumberingF3a.Value Then
      bF = bASL + 1
    End If
    If .optNumberingT1a.Value Then
      bT = 0
    ElseIf .optNumberingT2a.Value Then
      bT = bASL
    ElseIf .optNumberingT3a.Value Then
      bT = bASL + 1
    End If
    If .optNumberingE1a.Value Then
      bE = 0
    ElseIf .optNumberingE2a.Value Then
      bE = bASL
    ElseIf .optNumberingE3a.Value Then
      bE = bASL + 1
    End If
    If .optNumberingAFTE1a.Value Then
      bAFTE = bNAFTE
    ElseIf .optNumberingAFTE2a.Value Then
      bAFTE = bNAFTE + 1
    End If
  End With
  Call DefineWordVariable(False, wv_NumberingFa, g_bDefaultNumberingFa, bF)
  Call DefineWordVariable(False, wv_NumberingTa, g_bDefaultNumberingTa, bT)
  Call DefineWordVariable(False, wv_NumberingEa, g_bDefaultNumberingEa, bE)
  Call DefineWordVariable(False, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bAFTE)
  Call DefineWordVariable(False, wv_NoAltNumbering, g_blnDefaultNoAltNumbering, Me.chkNoAltNumbering)
  Call DefineWordVariable(False, wv_AltSectionLevel, g_bDefaultAltSectionLevel, bASL)
End Sub
Private Sub CaptionSeparatorFTEA()
Dim bCaptionSeparator As Byte
  With Me
    If .optCaptionSeparator1a.Value Then
      bCaptionSeparator = g_bDefaultCaptionSeparator
    ElseIf .optCaptionSeparator2a.Value Then
      bCaptionSeparator = g_bCaptionSeparator2
    Else
      bCaptionSeparator = g_bDefaultCaptionSeparator
    End If
  End With
  Call DefineWordVariable(False, wv_CaptionSeparatorA, g_bDefaultCaptionSeparator, bCaptionSeparator)
End Sub
Private Sub TextLabelsFTA()
Dim strTLF As String
Dim strTLT As String
  With Me
    If .optTextLabelFigure1a.Value Then
      strTLF = g_strTextLabelFigure1
    ElseIf .optTextLabelFigure2a.Value Then
      strTLF = g_strTextLabelFigure2
    ElseIf .optTextLabelFigure3a.Value Then
      strTLF = g_strTextLabelFigure3
    ElseIf .optTextLabelFigure4a.Value Then
      strTLF = g_strTextLabelFigure4
    ElseIf .optTextLabelFigure5a.Value Then
      strTLF = txtTextLabelFigureA.Text
    End If
    If .optTextLabelTable1a.Value Then
      strTLT = g_strTextLabelTable1
    ElseIf .optTextLabelTable2a.Value Then
      strTLT = g_strTextLabelTable2
    ElseIf .optTextLabelTable3a.Value Then
      strTLT = g_strTextLabelTable3
    ElseIf .optTextLabelTable4a.Value Then
      strTLT = g_strTextLabelTable4
    ElseIf .optTextLabelTable5a.Value Then
      strTLT = txtTextLabelTableA.Text
    End If
  End With
  Call DefineWordVariable(False, wv_TextLabelFigureA, g_strDefaultTextLabelFigureA, strTLF)
  Call DefineWordVariable(False, wv_TextLabelTableA, g_strDefaultTextLabelTableA, strTLT)
End Sub
Private Sub SymbolAfterCaptionFTA()
Dim strSACF As String
Dim strSACT As String
  With Me
    If .optSymbolAfterCaptionF1a.Value Then
      strSACF = g_strDefaultSymbolAfterCaptionF
    ElseIf .optSymbolAfterCaptionF2a.Value Then
      strSACF = g_strSymbolAfterCaptionF2
    ElseIf .optSymbolAfterCaptionF3a.Value Then
      strSACF = g_strSymbolAfterCaptionF3
    ElseIf .optSymbolAfterCaptionF4a.Value Then
      strSACF = txtSymbolAfterCaptionFa.Text
    End If
  End With
  With Me
    If .optSymbolAfterCaptionT1a.Value Then
      strSACT = g_strDefaultSymbolAfterCaptionT
    ElseIf .optSymbolAfterCaptionT2a.Value Then
      strSACT = g_strSymbolAfterCaptionT2
    ElseIf .optSymbolAfterCaptionT3a.Value Then
      strSACT = g_strSymbolAfterCaptionT3
    ElseIf .optSymbolAfterCaptionT4a.Value Then
      strSACT = txtSymbolAfterCaptionTa.Text
    End If
  End With
  Call DefineWordVariable(False, wv_SymbolAfterCaptionFa, g_strDefaultSymbolAfterCaptionF, strSACF)
  Call DefineWordVariable(False, wv_SymbolAfterCaptionTa, g_strDefaultSymbolAfterCaptionT, strSACT)
End Sub
Private Sub cmdScreenWidth0_Click()
  Call ChangeScreenWidth(0)
  Unload Me
End Sub
Private Sub cmdScreenWidth1_Click()
  Call ChangeScreenWidth(1)
  Unload Me
End Sub
Private Sub cmdScreenWidth2_Click()
  Call ChangeScreenWidth(2)
  Unload Me
End Sub
Private Sub cmdSetFont11pt_Click()
  Call ChangeNormalStyleFont("Times New Roman", 11)
End Sub
Private Sub cmdSetFont12pt_Click()
  Call ChangeNormalStyleFont("Times New Roman", 12)
End Sub
Private Sub cmdSetFont13pt_Click()
  Call ChangeNormalStyleFont("Times New Roman", 13)
End Sub
Private Sub cmdSetFont14pt_Click()
  Call ChangeNormalStyleFont("Times New Roman", 14)
End Sub
Private Sub cmdSetHeadingsAllias_Click()
  Call BWT7_RepairHeadingAlias
End Sub
Private Sub cmdShowBuildinStyleNames_Click()
  ActiveDocument.FormattingShowUserStyleName = False
End Sub
Private Sub cmdSpec_Click()
Dim nCor1 As Single
  If chkGostFrameMargin7mm = True Then
    nCor1 = 2
  Else
    nCor1 = 0
  End If
  With Me
    .txtPageMarginLeft.Text = 20
    .txtPageMarginRight.Text = 5 + nCor1
    .txtPageMarginTop.Text = 19 + nCor1
    .txtPageMarginBottom.Text = 28 + nCor1
    .txtPageGutter.Text = 0
    .txtHFVerTop.Text = 7
    .txtHFVerBottom.Text = 7
    .txtHFHorTop.Text = 7
    .txtHFHorBottom.Text = 0
  End With
End Sub
Private Sub cmdTransformToH_Click()
  Call SaveOptionsBeforeChangeNumerationFTE
  Call ChangeNumerationFTE("H")
  Beep
End Sub
Private Sub cmdTransformToAH_Click()
  Call SaveOptionsBeforeChangeNumerationFTE
  Call ChangeNumerationFTE("AH")
  Beep
End Sub
Private Sub cmdTransformToHAH_ALT_Click()
  Call SaveOptionsBeforeChangeNumerationFTE
  Call ChangeNumerationFTE("HAH_ALT")
  Beep
End Sub
Private Sub cmdTransformToHAH_Standard_Click()
  Call SaveOptionsBeforeChangeNumerationFTE
  Call ChangeNumerationFTE("HAH_Standard")
  Beep
End Sub
Private Sub cmdUpdateStyles_Click()
  Application.ScreenUpdating = False
  Dim blnCtrlPressed As Boolean
  If KeyPressed(VK_CONTROL) Then
    blnCtrlPressed = True
  End If
  Dim rngR As Range
  Set rngR = Selection.Range
  If blnCtrlPressed Then
    Dim F As Field
    For Each F In ActiveDocument.Fields
      If F.Type = wdFieldListNum Then
        F.Select
        Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
      End If
    Next F
  Else
    Call UpdateHeadingStyles
    Call DefineWordVariable(False, wv_DirectFormatting, g_blnDefaultDirectFormatting, Me.chkDirectFormatting)
  End If
  Application.ScreenUpdating = True
  rngR.Select
  Beep
End Sub
Private Sub cmdCreateAndApplyBody1_Click()
  Call I_CreateAndApplyBody1
End Sub
Private Sub cmdDeleteTrashStyles_Click()
Application.ScreenUpdating = False
  Call DefinePrefixPostfix
  Dim percent As String
  Dim tempP
  percent = ""
  Dim oStyle As Style
  Dim k As Integer
  Dim num As Integer
  k = 0
  num = 0
  On Error Resume Next
  For Each oStyle In ActiveDocument.Styles
    If VBA.Left(oStyle.NameLocal, 4) <> "bwt_" _
    And VBA.Left(oStyle.NameLocal, 1) <> "h" Then
      If oStyle.InUse _
      And oStyle.BuiltIn = False Then
        num = num + 1
        k = k + 1
        If k = 20 Then
          StatusBar = "Обнаружено стилей: " & num
          k = 0
        End If
      End If
    End If
  Next
  Debug.Print num
  k = 0
  For Each oStyle In ActiveDocument.Styles
    If VBA.Left(oStyle.NameLocal, 4) <> "bwt_" _
    And VBA.Left(oStyle.NameLocal, 1) <> "h" Then
      If oStyle.InUse _
      And oStyle.BuiltIn = False Then
        oStyle.Delete
        k = k + 1
        If k = num Then
          Beep
          Exit Sub
        Else
          tempP = VBA.Format(k / num * 100, "0")
          percent = tempP
          StatusBar = "Удалено стилей: " & percent & "%" & " (" & k & " из " & num & ")"
          DoEvents
        End If
      End If
    End If
  Next
  Beep
End Sub
Private Sub cmdDocCreateAndFix_Click()
  Call SaveAllOptions
  Call I_RemoveTrash1
  Call I_BwtDocCreate
  Call I_BwtDocFix
  Call I_RemoveTrashExtra1
  Beep
End Sub
Private Sub lbVisioVBAProject_Click()
  Me.cmdVisioVBAProject.visible = True
End Sub
Private Sub optStyleFileVarNoListnum_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  Me.chkUseListnumH1.Value = False
  Me.chkProcessListnum.Value = False
  Me.chkNextStyleBody1.Value = False
End Sub
Private Sub optStyleFileVarListnum_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
  Me.chkUseListnumH1.Value = True
  Me.chkProcessListnum.Value = True
  Me.chkNextStyleBody1.Value = True
End Sub
Private Sub optSymbolAfterCaptionF1_Click()
  Me.txtSymbolAfterCaptionF.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionF2_Click()
  Me.txtSymbolAfterCaptionF.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionF3_Click()
  Me.txtSymbolAfterCaptionF.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionF4_Click()
On Error Resume Next
  Me.txtSymbolAfterCaptionF.Enabled = True
  Me.txtSymbolAfterCaptionF.SetFocus
End Sub
Private Sub optSymbolAfterCaptionF1a_Click()
  Me.txtSymbolAfterCaptionFa.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionF2a_Click()
  Me.txtSymbolAfterCaptionFa.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionF3a_Click()
  Me.txtSymbolAfterCaptionFa.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionF4a_Click()
On Error Resume Next
  Me.txtSymbolAfterCaptionFa.Enabled = True
  Me.txtSymbolAfterCaptionFa.SetFocus
End Sub
Private Sub optPageMargin1_Click()
  Me.txtPageMarginLeft.Enabled = False
  Me.txtPageMarginRight.Enabled = False
  Me.txtPageMarginTop.Enabled = False
  Me.txtPageMarginBottom.Enabled = False
  Me.txtPageGutter.Enabled = False
End Sub
Private Sub optPageMargin2_Click()
  Me.txtPageMarginLeft.Enabled = False
  Me.txtPageMarginRight.Enabled = False
  Me.txtPageMarginTop.Enabled = False
  Me.txtPageMarginBottom.Enabled = False
  Me.txtPageGutter.Enabled = False
End Sub
Private Sub optPageMargin3_Click()
On Error Resume Next
  Me.txtPageMarginLeft.Enabled = True
  Me.txtPageMarginLeft.SetFocus
  Me.txtPageMarginRight.Enabled = True
  Me.txtPageMarginTop.Enabled = True
  Me.txtPageMarginBottom.Enabled = True
  Me.txtPageGutter.Enabled = True
End Sub
Private Sub optHF1_Click()
  Me.txtHFVerTop.Enabled = False
  Me.txtHFVerBottom.Enabled = False
  Me.txtHFHorTop.Enabled = False
  Me.txtHFHorBottom.Enabled = False
End Sub
Private Sub optHF2_Click()
  Me.txtHFVerTop.Enabled = False
  Me.txtHFVerBottom.Enabled = False
  Me.txtHFHorTop.Enabled = False
  Me.txtHFHorBottom.Enabled = False
End Sub
Private Sub optHF3_Click()
On Error Resume Next
  Me.txtHFVerTop.Enabled = True
  Me.txtHFVerTop.SetFocus
  Me.txtHFVerBottom.Enabled = True
  Me.txtHFHorTop.Enabled = True
  Me.txtHFHorBottom.Enabled = True
End Sub
Private Sub optSymbolAfterCaptionT1_Click()
  Me.txtSymbolAfterCaptionT.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionT2_Click()
  Me.txtSymbolAfterCaptionT.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionT3_Click()
  Me.txtSymbolAfterCaptionT.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionT4_Click()
On Error Resume Next
  Me.txtSymbolAfterCaptionT.Enabled = True
  Me.txtSymbolAfterCaptionT.SetFocus
End Sub
Private Sub optSymbolAfterCaptionT1a_Click()
  Me.txtSymbolAfterCaptionTa.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionT2a_Click()
  Me.txtSymbolAfterCaptionTa.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionT3a_Click()
  Me.txtSymbolAfterCaptionTa.Enabled = False
End Sub
Private Sub optSymbolAfterCaptionT4a_Click()
On Error Resume Next
  Me.txtSymbolAfterCaptionTa.Enabled = True
  Me.txtSymbolAfterCaptionTa.SetFocus
End Sub
Private Sub optTextLabelFigure1_Click()
  Me.txtTextLabelFigure.Enabled = False
End Sub
Private Sub optTextLabelFigure2_Click()
  Me.txtTextLabelFigure.Enabled = False
End Sub
Private Sub optTextLabelFigure3_Click()
  Me.txtTextLabelFigure.Enabled = False
End Sub
Private Sub optTextLabelFigure4_Click()
  Me.txtTextLabelFigure.Enabled = False
End Sub
Private Sub optTextLabelFigure1a_Click()
  Me.txtTextLabelFigureA.Enabled = False
End Sub
Private Sub optTextLabelFigure2a_Click()
  Me.txtTextLabelFigureA.Enabled = False
End Sub
Private Sub optTextLabelFigure3a_Click()
  Me.txtTextLabelFigureA.Enabled = False
End Sub
Private Sub optTextLabelFigure4a_Click()
  Me.txtTextLabelFigureA.Enabled = False
End Sub
Private Sub optTextLabelFigure5_Click()
On Error Resume Next
  Me.txtTextLabelFigure.Enabled = True
  Me.txtTextLabelFigure.SetFocus
End Sub
Private Sub optTextLabelFigure5a_Click()
On Error Resume Next
  Me.txtTextLabelFigureA.Enabled = True
  Me.txtTextLabelFigureA.SetFocus
End Sub
Private Sub optTextLabelTable1_Click()
  Me.txtTextLabelTable.Enabled = False
End Sub
Private Sub optTextLabelTable2_Click()
  Me.txtTextLabelTable.Enabled = False
End Sub
Private Sub optTextLabelTable1a_Click()
  Me.txtTextLabelTableA.Enabled = False
End Sub
Private Sub optTextLabelTable2a_Click()
  Me.txtTextLabelTableA.Enabled = False
End Sub
Private Sub optTextLabelTable3_Click()
  Me.txtTextLabelTable.Enabled = False
End Sub
Private Sub optTextLabelTable3a_Click()
  Me.txtTextLabelTableA.Enabled = False
End Sub
Private Sub optTextLabelTable4_Click()
  Me.txtTextLabelTable.Enabled = False
End Sub
Private Sub optTextLabelTable4a_Click()
  Me.txtTextLabelTableA.Enabled = False
End Sub
Private Sub optTextLabelTable5_Click()
On Error Resume Next
  Me.txtTextLabelTable.Enabled = True
  Me.txtTextLabelTable.SetFocus
End Sub
Private Sub optTextLabelTable5a_Click()
On Error Resume Next
  Me.txtTextLabelTableA.Enabled = True
  Me.txtTextLabelTableA.SetFocus
End Sub
Private Sub chkInsertCaptionSuffix_Click()
On Error Resume Next
  If Me.txtCaptionSuffix.Enabled = False Then
    Me.txtCaptionSuffix.Enabled = True
    Me.txtCaptionSuffix.SetFocus
  Else
    Me.txtCaptionSuffix.Enabled = False
  End If
End Sub
Private Sub sbStartNumberH_SpinDown()
  txtStartNumberH = fncSpinDown(txtStartNumberH, True, 0, 1, -1, 1000)
End Sub
Private Sub sbStartNumberH_SpinUp()
  txtStartNumberH = fncSpinDown(txtStartNumberH, False, 0, 1, -1, 1000)
End Sub
Private Sub sbStartNumberAH_SpinDown()
  txtStartNumberAH = fncSpinDown(txtStartNumberAH, True, 0, 1, -1, 1000)
End Sub
Private Sub sbStartNumberAH_SpinUp()
  txtStartNumberAH = fncSpinDown(txtStartNumberAH, False, 0, 1, -1, 1000)
End Sub
Private Sub sbStartNumberHa_SpinDown()
  txtStartNumberHa = fncSpinDown(txtStartNumberHa, True, 0, 1, -1, 1000)
End Sub
Private Sub sbStartNumberHa_SpinUp()
  txtStartNumberHa = fncSpinDown(txtStartNumberHa, False, 0, 1, -1, 1000)
End Sub
Private Sub sbStartNumberAHa_SpinDown()
  txtStartNumberAHa = fncSpinDown(txtStartNumberAHa, True, 0, 1, -1, 1000)
End Sub
Private Sub sbStartNumberAHa_SpinUp()
  txtStartNumberAHa = fncSpinDown(txtStartNumberAHa, False, 0, 1, -1, 1000)
End Sub
Private Sub UserForm_Initialize()
  Set oApp = Application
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
  Dim s As String
  s = ActiveDocument.ListTemplates.Count
  Me.lblNumberOfListTemplates.Caption = "Шаблонов списка: " & s & " шт."
  Me.lblStatusStyleCreation.Caption = ""
  Me.lblStatusReplace.Caption = ""
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
  Call MemoryOptionDialogXY(False, Me.Left, Me.Top)
  Call MemoryOptionDialogTab(False, Me.MultiPageOption.Value)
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
