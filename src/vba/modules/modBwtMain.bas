Attribute VB_Name = "modBwtMain"
' Назначение — Обработка команд ленты ГСТ.
' Вход — Объект IRibbonControl, переданный Word при выборе команды.
' Обработка — Два обработчика выбирают действие по control.ID и вызывают макрос оформления, работы
'   со ссылками или другую команду.
' Выход — Эффект определяется командой: меняется документ, открывается форма или переключается
'   режим окна Word.
Option Explicit
Option Private Module
Sub MacrosOfStyleGroup_BWT20210103(control As IRibbonControl)
  Select Case control.ID
    Case "__cmd_DocumentMap"
      If ActiveWindow.DocumentMap = False Then
        ActiveWindow.DocumentMap = True
      Else
        ActiveWindow.DocumentMap = False
      End If
    Case "__cmd_DirectFormatKeepWithNext"
      Call DirectFormatKeepWithNext
    Case "__cmd_ApplyTermStyleInParagraphs"
      Call ApplyTermStyleInParagraphs
    Case "__cmd_Style_Char"
      Call C_Char
    Case "__cmd_Style_CharNoKeyPressed"
      Call C_Char("NoKeyPressed")
    Case "__cmd_Style_CharCtrl"
      Call C_Char("Ctrl")
    Case "__cmd_Style_CharShift"
      Call C_Char("Shift")
    Case "__cmd_Style_CharCtrlShift"
      Call C_Char("CtrlShift")
    Case "__cmd_Style_CharAlt"
      Call C_Char("Alt")
    Case "__cmd_Style_CharCtrlAlt"
      Call C_Char("CtrlAlt")
    Case "__cmd_Style_CharEsc"
      Call C_Char("Esc")
    Case "__cmd_Style_Heading_0"
      Application.ScreenUpdating = False
      Call C_Heading0
      Application.ScreenUpdating = True
    Case "__cmd_Style_HNoNumPZ"
      Call C_HNoNumPZ
    Case "__cmd_Style_Heading_NoKeyPressed_0"
      Call FormatHeading(0, "NoKeyPressed")
    Case "__cmd_Style_Heading_Ctrl_0"
      Call FormatHeading(0, "Ctrl")
    Case "__cmd_Style_Heading_Shift_0"
      Call FormatHeading(0, "Shift")
    Case "__cmd_Style_Heading_CtrlShift_0"
      Call FormatHeading(0, "CtrlShift")
    Case "__cmd_Style_Heading_Alt_0"
      Call FormatHeading(0, "Alt")
    Case "__cmd_Style_Heading_CtrlAlt_0"
      Call FormatHeading(0, "CtrlAlt")
    Case "__cmd_Style_Heading_Esc_0"
      Call FormatHeading(0, "Esc")
    Case "__cmd_Style_Heading_1"
      Application.ScreenUpdating = False
      Call C_Heading1
      Application.ScreenUpdating = True
    Case "__cmd_Style_Heading_2"
      Application.ScreenUpdating = False
      Call C_Heading2
      Application.ScreenUpdating = True
    Case "__cmd_Style_Heading_3"
      Application.ScreenUpdating = False
      Call C_Heading3
      Application.ScreenUpdating = True
    Case "__cmd_Style_Heading_4"
      Application.ScreenUpdating = False
      Call C_Heading4
      Application.ScreenUpdating = True
    Case "__cmd_Style_Heading_5"
      Application.ScreenUpdating = False
      Call C_Heading5
      Application.ScreenUpdating = True
    Case "__cmd_Style_Heading_6"
      Application.ScreenUpdating = False
      Call C_Heading6
      Application.ScreenUpdating = True
    Case "__cmd_StyleBodyText"
      Application.ScreenUpdating = False
      Call C_BodyText
      Application.ScreenUpdating = True
    Case "__cmd_StyleBT_NoInd"
      Application.ScreenUpdating = False
      Call C_BT_NoInd
      Application.ScreenUpdating = True
    Case "__cmd_StyleAfterT"
      Application.ScreenUpdating = False
      Call C_StyleAfterT
      Application.ScreenUpdating = True
     Case "__cmd_StyleBeforeT"
      Application.ScreenUpdating = False
      Call C_StyleBeforeT
      Application.ScreenUpdating = True
    Case "__cmd_StyleBase"
      Application.ScreenUpdating = False
      Call C_StyleBase
      Application.ScreenUpdating = True
    Case "__cmd_CaptionF"
      Application.ScreenUpdating = False
      Call A_InsertCaptionFigure
      Application.ScreenUpdating = True
    Case "__cmd_CaptionT"
      Application.ScreenUpdating = False
      Call A_InsertCaptionTable
      Application.ScreenUpdating = True
    Case "cmd_CaptionT_Short"
      Call A_InsertCaptionTable("NoKeyPressed")
    Case "cmd_CaptionT_Long"
      Call A_InsertCaptionTable("Ctrl")
    Case "cmd_CaptionT_3"
      Call A_InsertCaptionTable("Shift")
    Case "cmd_CaptionT_4"
      Call A_InsertCaptionTable("CtrlShift")
    Case "cmd_CaptionT_RepairAny"
      Call A_InsertCaptionTable("Esc")
    Case "__cmd_CaptionEL"
      Application.ScreenUpdating = False
      Call A_InsertCaptionEquation("Left")
      Application.ScreenUpdating = True
    Case "cmd_CaptionEL_Tab"
      Call A_InsertCaptionEquation("Left", "NoKeyPressed")
    Case "cmd_CaptionEL_Grid"
      Call A_InsertCaptionEquation("Left", "Ctrl")
    Case "cmd_CaptionEL_OnlyTab"
      Call A_InsertCaptionEquation("Left", "Shift")
    Case "cmd_CaptionEL_OnlyGrid"
      Call A_InsertCaptionEquation("Left", "CtrlShift")
    Case "cmd_CaptionEL_RepairGrid"
      Call A_InsertCaptionEquation("Left", "Esc")
    Case "__cmd_CaptionEC"
      Application.ScreenUpdating = False
      Call A_InsertCaptionEquation("Center")
      Application.ScreenUpdating = True
    Case "cmd_CaptionEC_Tab"
      Call A_InsertCaptionEquation("Center", "NoKeyPressed")
    Case "cmd_CaptionEC_Grid"
      Call A_InsertCaptionEquation("Center", "Ctrl")
    Case "cmd_CaptionEC_OnlyTab"
      Call A_InsertCaptionEquation("Center", "Shift")
    Case "cmd_CaptionEC_OnlyGrid"
      Call A_InsertCaptionEquation("Center", "CtrlShift")
    Case "cmd_CaptionEC_RepairGrid"
      Call A_InsertCaptionEquation("Center", "Esc")
    Case "__cmd_OptionsBWT", "__cmd_OptionsBWT_replica"
      Call InvokeOptionDialog
    Case "__cmd_Style_Grid"
      Call C_Grid
    Case "__cmd_Style_Grid_NoKeyPressed"
      Call C_Grid("NoKeyPressed")
    Case "__cmd_Style_Grid_Ctrl"
      Call C_Grid("Ctrl")
    Case "__cmd_Style_Grid_Shift"
      Call C_Grid("Shift")
    Case "__cmd_Style_Grid_CtrlShift"
      Call C_Grid("CtrlShift")
    Case "__cmd_Style_Grid_Alt"
      Call C_Grid("Alt")
    Case "__cmd_Style_Grid_CtrlAlt"
      Call C_Grid("CtrlAlt")
    Case "__cmd_Style_Grid_Esc"
      Call C_Grid("Esc")
    Case "__cmd_Style_Grid_ShiftEsc"
      Call C_Grid("ShiftEsc")
    Case "__cmd_Style_L_Hyph"
      Application.ScreenUpdating = False
      Call C_List_Hyph
      Application.ScreenUpdating = True
    Case "__cmd_Style_L_Dash"
      Application.ScreenUpdating = False
      Call C_List_Dash
      Application.ScreenUpdating = True
    Case "__cmd_Style_L_A"
      Application.ScreenUpdating = False
      Call C_List_A
      Application.ScreenUpdating = True
    Case "__cmd_Style_L_One"
      Application.ScreenUpdating = False
      Call C_List_One
      Application.ScreenUpdating = True
    Case "__cmd_Style_L_NoDot"
      Application.ScreenUpdating = False
      Call C_List_NoDot
      Application.ScreenUpdating = True
    Case "__cmd_Style_L_Dot"
      Application.ScreenUpdating = False
      Call C_List_Dot
      Application.ScreenUpdating = True
    Case "__cmd_Style_Bullet"
      Application.ScreenUpdating = False
      Call C_List_Bullet
      Application.ScreenUpdating = True
    Case "__cmd_ShiftToLeft"
      Application.ScreenUpdating = False
      Call E_ShiftList("ShiftToLeft")
      Application.ScreenUpdating = True
    Case "__cmd_ShiftToRight"
      Application.ScreenUpdating = False
      Call E_ShiftList("ShiftToRight")
      Application.ScreenUpdating = True
    Case "__cmd_StyleTable_L"
      Call C_Table_L
    Case "__cmd_StyleTable_C"
      Call C_Table_C
    Case "__cmd_StyleTable_R"
      Call C_Table_R
    Case "__cmd_StyleTable_W"
      Call C_Table_W
    Case "__cmd_StyleTable_I"
      Call C_Table_I
    Case "__cmd_ApplyMemoryFont00pt"
      Call C_ApplyMemoryFont(0)
    Case "__cmd_ApplyMemoryFont08pt"
      Call C_ApplyMemoryFont(8)
    Case "__cmd_ApplyMemoryFont09pt"
      Call C_ApplyMemoryFont(9)
    Case "__cmd_ApplyMemoryFont10pt"
      Call C_ApplyMemoryFont(10)
    Case "__cmd_ApplyMemoryFont11pt"
      Call C_ApplyMemoryFont(11)
    Case "__cmd_ApplyMemoryFont12pt"
      Call C_ApplyMemoryFont(12)
    Case "__cmd_ApplyMemoryFont13pt"
      Call C_ApplyMemoryFont(13)
    Case "__cmd_ApplyMemoryFont14pt"
      Call C_ApplyMemoryFont(14)
    Case "__cmd_StyleFig"
      Call C_Fig
    Case "__cmd_StyleFigNoKeyPressed"
      Call C_Fig("NoKeyPressed")
    Case "__cmd_StyleFigCtrl"
      Call C_Fig("Ctrl")
    Case "__cmd_StyleFigCaption"
      Call C_Caption_Fig
    Case "__cmd_StyleFigCaptionNoKeyPressed"
      Call C_Caption_Fig("NoKeyPressed")
    Case "__cmd_StyleFigCaptionCtrl"
      Call C_Caption_Fig("Ctrl")
    Case "__cmd_StyleFigCaptionShift"
      Call C_Caption_Fig("Shift")
    Case "__cmd_StyleTableCaptionT0"
      Call C_CaptionTable0
    Case "__cmd_StyleTableCaption"
      Call C_Caption_Table
    Case "__cmd_StyleTableCaptionNoKeyPressed"
      Call C_Caption_Table("NoKeyPressed")
    Case "__cmd_StyleTableCaptionCtrl"
      Call C_Caption_Table("Ctrl")
    Case "__cmd_StyleTableCaptionShift"
      Call C_Caption_Table("Shift")
    Case "__cmd_StyleTableCaptionCtrlShift"
      Call C_Caption_Table("CtrlShift")
    Case "__cmd_StyleTableCaption2"
      Call C_CaptionTable2
    Case "__cmd_StyleTableCaption2NoKeyPressed"
      Call C_CaptionTable2("NoKeyPressed")
    Case "__cmd_StyleTableCaption2Ctrl"
      Call C_CaptionTable2("Ctrl")
    Case "__cmd_StyleTableCaption2Shift"
      Call C_CaptionTable2("Shift")
    Case "__cmd_StyleTableCaption2CtrlShift"
      Call C_CaptionTable2("CtrlShift")
    Case "__cmd_StyleTableCaption2Alt"
      Call C_CaptionTable2("Alt")
    Case "__cmd_StyleEqI"
      Call C_EqI
    Case "__cmd_StyleEqL"
      Call C_EqL
    Case "__cmd_StyleEqC"
      Call C_EqC
    Case "__cmd_StyleEqCNoKeyPressed"
      Call C_EqC
    Case "__cmd_StyleEqR"
      Call C_EqR
    Case "__cmd_TestMacro1"
      Call X_TestMacro1
    Case "__cmd_TestMacro2"
      Call X_TestMacro2
    Case "__cmd_TestMacro3"
      Call X_TestMacro3
  End Select
End Sub
Sub MacrosOfOtherGroups_BWT20210103(control As IRibbonControl)
  Select Case control.ID
    Case "__cmd_HeaderFooterDialog"
      Call InvokeHeaderFooterDialog
    Case "__cmd_StampDataDialog"
      Call InvokeStampDataDialog
    Case "__cmd_TextProcessingDialog"
      Call InvokeTextProcessingDialog
    Case "__cmd_FastRefDialog"
      Call FastRefInsert
    Case "__cmd_RefDialog"
      Call InvokeRefDialog
    Case "__cmd_FieldShading"
      Call G_FieldShading
    Case "__cmd_FieldShadingOn"
      ActiveWindow.View.FieldShading = wdFieldShadingAlways
    Case "__cmd_FieldShadingOff"
      ActiveWindow.View.FieldShading = wdFieldShadingWhenSelected
    Case "__cmd_ShowFieldCodesTrue"
      ActiveWindow.View.ShowFieldCodes = True
    Case "__cmd_ShowFieldCodesFalse"
      ActiveWindow.View.ShowFieldCodes = False
    Case "__cmd_ToggleShowCodes"
      Selection.Fields.ToggleShowCodes
    Case "__cmd_ParagraphMarks"
      Call G_ParagraphMarks
    Case "__cmd_ParagraphMarksShow"
      Call G_ParagraphMarksShow
    Case "__cmd_ParagraphMarksWithout"
      Call G_ParagraphMarksWithout
    Case "__cmd_ParagraphMarksHide"
      Call G_ParagraphMarksHide
    Case "__cmd_TransformToH"
      Call ChangeNumerationFTE("H")
    Case "__cmd_TransformToAH"
      Call ChangeNumerationFTE("AH")
    Case "__cmd_TransformToNoAlt"
      Call ChangeNumerationFTE("HAH_Standard")
    Case "__cmd_TransformToAlt"
      Call ChangeNumerationFTE("HAH_ALT")
    Case "__cmd_MdFileTextToTable"
      Call MdFileTextToTable
    Case "__cmd_UpdateFields"
      Application.ScreenUpdating = False
      Call G_UpdateFields
      Application.ScreenUpdating = True
    Case "__cmd_UpdateFields2"
      Application.ScreenUpdating = False
      Call G_UpdateFields2
      Application.ScreenUpdating = True
    Case "__cmd_TransformFields"
      Call G_TransformFieldsDialog
    Case "__cmd_Equation3", "__cmd_Equation3_replica"
      Call G_Equation3
    Case "__cmd_TransformEquations"
      Call TransformSelectedEquations
      Beep
    Case "__cmd_InsertFieldDialog"
      Call G_InsertFieldDialog
    Case "__cmd_Apply01pt"
      Selection.Font.Size = 1
    Case "__cmd_Apply05pt"
      Selection.Font.Size = 5
    Case "__cmd_Apply06pt"
      Selection.Font.Size = 6
    Case "__cmd_Apply07pt"
      Selection.Font.Size = 7
    Case "__cmd_Apply08pt"
      Selection.Font.Size = 8
    Case "__cmd_Apply09pt"
      Selection.Font.Size = 9
    Case "__cmd_Apply10pt"
      Selection.Font.Size = 10
    Case "__cmd_Apply11pt"
      Selection.Font.Size = 11
    Case "__cmd_Apply12pt"
      Selection.Font.Size = 12
    Case "__cmd_Apply13pt"
      Selection.Font.Size = 13
    Case "__cmd_Apply14pt"
      Selection.Font.Size = 14
    Case "__cmd_StyleNE"
      Application.ScreenUpdating = False
      Call C_NoteExample
      Application.ScreenUpdating = True
    Case "__cmd_StyleNote"
      Application.ScreenUpdating = False
      Call C_Note
      Application.ScreenUpdating = True
    Case "__cmd_StyleExample"
      Application.ScreenUpdating = False
      Call C_Example
      Application.ScreenUpdating = True
    Case "__cmdStyleNote1"
      Application.ScreenUpdating = False
      Call C_NoteExample("NoKeyPressed")
      Application.ScreenUpdating = True
    Case "__cmdStyleNote2"
      Application.ScreenUpdating = False
      Call C_NoteExample("Ctrl")
      Application.ScreenUpdating = True
    Case "__cmdStyleExample1"
      Application.ScreenUpdating = False
      Call C_NoteExample("Shift")
      Application.ScreenUpdating = True
    Case "__cmdStyleExample2"
      Application.ScreenUpdating = False
      Call C_NoteExample("CtrlShift")
      Application.ScreenUpdating = True
    Case "__cmd_FootnoteText"
      Application.ScreenUpdating = False
      Call C_StyleFootnoteText
      Application.ScreenUpdating = True
    Case "__cmd_HotkeyToggleBold"
      Call A_HotkeyToggleBold
    Case "__cmd_HotkeyToggleItalic"
      Call A_HotkeyToggleItalic
    Case "__cmd_HotkeyUnderline"
      Call A_HotkeyUnderline
    Case "__cmd_HotkeyStrikethrough"
      Call A_HotkeyStrikethrough
    Case "__cmd_HotkeyToggleSubscript"
      Call A_HotkeyToggleSubscript
    Case "__cmd_HotkeyToggleSuperscript"
      Call A_HotkeyToggleSuperscript
    Case "__cmd_HeaderFooterDialogDeveloper"
      Call InvokeHeaderFooterDialogDeveloper
    Case "__cmd_MsgBoxFieldCode"
      Call MsgBoxFieldCode
    Case "__cmd_MsgBoxCellCoordinates"
      Call MsgBoxCellCoordinates
  End Select
End Sub
