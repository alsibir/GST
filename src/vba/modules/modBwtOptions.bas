Attribute VB_Name = "modBwtOptions"
' Назначение — Инициализация и хранение параметров ГСТ для текущего документа.
' Вход — Имя переменной Word, значение по умолчанию, режим чтения или записи, настройки диалогов.
' Обработка — Определяет переменные, восстанавливает или записывает значения, запоминает вкладки и
'   положение окон, открывает диалог параметров.
' Выход — Вызывающая процедура получает настройку либо обновляются переменные документа и состояние
'   диалога.
Option Explicit
Option Private Module
Public nn As String
Public g_strWVPrefix As String
Public g_strCaptionLabelTable1 As String
Public g_strCaptionLabelFigure1 As String
Public g_strCaptionLabelEquation1 As String
Public g_strCaptionLabelTable2 As String
Public g_strCaptionLabelFigure2 As String
Public g_strCaptionLabelEquation2 As String
Public g_strCaptionLabelTable1A As String
Public g_strCaptionLabelFigure1A As String
Public g_strCaptionLabelEquation1A As String
Public g_strCaptionLabelTable2A As String
Public g_strCaptionLabelFigure2A As String
Public g_strCaptionLabelEquation2A As String
Public g_strCaptionLabelText As String
Public g_strCaptionLabelTextAlt As String
Public wv_NumberingF As String
Public wv_NumberingT As String
Public wv_NumberingE As String
Public wv_NumberingAFTE As String
Public wv_InsertCaptionSuffix As String
Public wv_DefaultCaptionSuffix As String
Public wv_AltSectionLevel As String
Public wv_NumberingFa As String
Public wv_NumberingTa As String
Public wv_NumberingEa As String
Public wv_NumberingAFTEa As String
Public g_bDefaultNumberingF As Byte
Public g_bDefaultNumberingT As Byte
Public g_bDefaultNumberingE As Byte
Public g_bDefaultNumberingAFTE As Byte
Public g_blnDefaultInsertCaptionSuffix As Boolean
Public g_strDefaultCaptionSuffix As String
Public g_bDefaultAltSectionLevel As Byte
Public g_bDefaultNumberingFa As Byte
Public g_bDefaultNumberingTa As Byte
Public g_bDefaultNumberingEa As Byte
Public g_bDefaultNumberingAFTEa As Byte
Public wv_NoAltNumbering As String
Public g_blnDefaultNoAltNumbering As Boolean
Public wv_EqParAbove As String
Public wv_EqParBelow As String
Public wv_EqGoToNextPar As String
Public wv_EqWithoutGrid As String
Public wv_InsertParEq As String
Public g_blnDefaultEqParAbove As Boolean
Public g_blnDefaultEqParBelow As Boolean
Public g_bDefaultEqGoToNextPar As Byte
Public g_blnDefaultEqWithoutGrid As Boolean
Public g_blnDefaultInsertParEq As Boolean
Public wv_UpdateFieldsPP As String
Public g_blnDefaultUpdateFieldsPP As Boolean
Public wv_InsertFieldsOnly As String
Public g_blnDefaultInsertFieldsOnly As Boolean
Public wv_AlwaysTL As String
Public g_blnDefaultAlwaysTL As Boolean
Public wv_NoUpdateFieldsAfterCaptionInsertion As String
Public g_blnDefaultNoUpdateFieldsAfterCaptionInsertion As Boolean
Public wv_ClearRef As String
Public g_blnDefaultClearRef As Boolean
Public wv_BoldTextLabelF As String
Public g_blnDefaultBoldTextLabelF As Boolean
Public wv_BoldTextLabelT As String
Public g_blnDefaultBoldTextLabelT As Boolean
Public wv_BoldSymbolAfterCaptionF As String
Public g_blnDefaultBoldSymbolAfterCaptionF As Boolean
Public wv_BoldSymbolAfterCaptionT As String
Public g_blnDefaultBoldSymbolAfterCaptionT As Boolean
Public wv_TableNoBottomLine As String
Public g_blnDefaultTableNoBottomLine As Boolean
Public wv_TableSpacing As String
Public g_blnDefaultTableSpacing As Boolean
Public wv_OldTables As String
Public g_blnDefaultOldTables As Boolean
Public wv_TextLabelFigure As String
Public wv_TextLabelTable As String
Public wv_TextLabelFigureA As String
Public wv_TextLabelTableA As String
Public g_strDefaultTextLabelFigure As String
Public g_strDefaultTextLabelTable As String
Public g_strDefaultTextLabelFigureA As String
Public g_strDefaultTextLabelTableA As String
Public g_strTextLabelEquation As String
Public g_strTextLabelFigure1 As String
Public g_strTextLabelFigure2 As String
Public g_strTextLabelFigure3 As String
Public g_strTextLabelFigure4 As String
Public g_strTextLabelTable1 As String
Public g_strTextLabelTable2 As String
Public g_strTextLabelTable3 As String
Public g_strTextLabelTable4 As String
Public wv_PageMarginOption As String
Public wv_PageMarginLeft As String
Public wv_PageMarginRight As String
Public wv_PageMarginTop As String
Public wv_PageMarginBottom As String
Public wv_PageGutter As String
Public g_strDefaultPageMarginOption As String
Public g_strPageMarginOption2 As String
Public g_strPageMarginOption3 As String
Public g_strDefaultPageMarginLeft As String
Public g_strDefaultPageMarginRight As String
Public g_strDefaultPageMarginTop As String
Public g_strDefaultPageMarginBottom As String
Public g_strDefaultPageGutter As String
Public wv_HFOption As String
Public wv_HFVerTop As String
Public wv_HFVerBottom As String
Public wv_HFHorTop As String
Public wv_HFHorBottom As String
Public g_strDefaultHFOption As String
Public g_strHFOption2 As String
Public g_strHFOption3 As String
Public g_strDefaultHFVerTop As String
Public g_strDefaultHFVerBottom As String
Public g_strDefaultHFHorTop As String
Public g_strDefaultHFHorBottom As String
Public g_strSpaceFT As String
Public wv_SymbolAfterCaptionF As String
Public wv_SymbolAfterCaptionT As String
Public wv_SymbolAfterCaptionFa As String
Public wv_SymbolAfterCaptionTa As String
Public g_strDefaultSymbolAfterCaptionF As String
Public g_strDefaultSymbolAfterCaptionFa As String
Public g_strSymbolAfterCaptionF2 As String
Public g_strSymbolAfterCaptionF3 As String
Public g_strDefaultSymbolAfterCaptionT As String
Public g_strDefaultSymbolAfterCaptionTa As String
Public g_strSymbolAfterCaptionT2 As String
Public g_strSymbolAfterCaptionT3 As String
Public wv_CaptionSeparator As String
Public wv_CaptionSeparatorA As String
Public g_bDefaultCaptionSeparator As Byte
Public g_bDefaultCaptionSeparatorA As Byte
Public g_bCaptionSeparator1 As Byte
Public g_bCaptionSeparator2 As Byte
Public wv_CaptionFigurePosition As String
Public wv_CaptionTablePosition As String
Public g_bDefaultCaptionFigurePosition As Byte
Public g_bDefaultCaptionTablePosition As Byte
Public g_strCurrentTextLabelFigure As String
Public g_strCurrentTextLabelTable As String
Public wv_SymbolAfterH1 As String
Public wv_SymbolAfterAH1 As String
Public wv_SymbolAfterH2 As String
Public wv_SymbolAfterHI2 As String
Public wv_SymbolAfterHIS2 As String
Public wv_SymbolAfterBibl As String
Public wv_SymbolAfterCtrlShift As String
Public wv_SymbolAfterCtrlAlt As String
Public wv_SymbolAfterAlt As String
Public wv_UseListnumH1 As String
Public g_blnDefaultUseListnumH1 As Boolean
Public wv_AltApps As String
Public g_blnDefaultAltApps As Boolean
Public wv_DirectFormatting As String
Public g_blnDefaultDirectFormatting As Boolean
Public g_bDefaultSymbolAfterH1 As Byte
Public g_bDefaultSymbolAfterAH1 As Byte
Public g_bDefaultSymbolAfterH2 As Byte
Public g_bDefaultSymbolAfterHI2 As Byte
Public g_bDefaultSymbolAfterHIS2 As Byte
Public g_bDefaultSymbolAfterBibl As Byte
Public g_bDefaultSymbolAfterCtrlShift As Byte
Public g_bDefaultSymbolAfterAlt As Byte
Public g_bDefaultSymbolAfterCtrlAlt As Byte
Public wv_SymbolAfterL1 As String
Public g_bDefaultSymbolAfterL1 As Byte
Public wv_SymbolAfterSpL1 As String
Public wv_SymbolAfterSpL2 As String
Public wv_SymbolAfterSpL3 As String
Public g_bDefaultSymbolAfterSpL1 As Byte
Public g_bDefaultSymbolAfterSpL2 As Byte
Public g_bDefaultSymbolAfterSpL3 As Byte
Public wv_UseListnumL1 As String
Public g_blnDefaultUseListnumL1 As Boolean
Public wv_SmartShiftRule As String
Public wv_SmartShiftRuleA As String
Public g_bDefaultSmartShiftRule As Byte
Public g_bDefaultSmartShiftRuleA As Byte
Public wv_ProgramDocType As String
Public g_bDefaultProgramDocType As Byte
Public wv_ReportType As String
Public g_bDefaultReportType As Byte
Public wv_NumberingAH As String
Public wv_StartNumberAH As String
Public wv_NumberingH As String
Public wv_StartNumberH As String
Public wv_NumberingAHa As String
Public wv_StartNumberAHa As String
Public wv_NumberingHa As String
Public wv_StartNumberHa As String
Public g_bDefaultNumberingAH As Byte
Public g_intDefaultStartNumberAH As String
Public g_blnDefaultNumberingH As Boolean
Public g_intDefaultStartNumberH As Integer
Public g_bDefaultNumberingAHa As Byte
Public g_intDefaultStartNumberAHa As String
Public g_blnDefaultNumberingHa As Boolean
Public g_intDefaultStartNumberHa As Integer
Public wv_ProcessListnum As String
Public g_blnDefaultProcessListnum As Boolean
Public wv_DocumentInAppendix As String
Public g_blnDefaultDocumentInAppendix As Boolean
Public wv_BasedOnHAH As String
Public g_blnDefaultBasedOnHAH As Boolean
Public wv_NextStyleBody1 As String
Public g_blnDefaultNextStyleBody1 As Boolean
Public wv_StyleFileVar As String
Public g_bDefaultStyleFileVar As Byte
Public wv_GostFrameMargin7mm As String
Public wv_GostFrameCopy As String
Public wv_GostFrameFormatA4 As String
Public wv_GostFrameDeleteHF As String
Public g_blnDefaultGostFrameMargin7mm As Boolean
Public g_blnDefaultGostFrameCopy As Boolean
Public g_blnDefaultGostFrameFormatA4 As Boolean
Public g_blnDefaultGostFrameDeleteHF As Boolean
Public wv_GostFrame As String
Public g_bDefaultGostFrame As Byte
Public wv_GFLines As String
Public g_bDefaultGFLines As Byte
Public wv_Margin As String
Public g_bDefaultMargin As Byte
Public wv_InsertDecNumber As String
Public g_blnDefaultInsertDecNumber As Boolean
Public wv_InsertLabelRSS As String
Public g_blnDefaultInsertLabelRSS As Boolean
Public wv_InsertAccountNumber As String
Public g_blnDefaultInsertAccountNumber As Boolean
Public wv_StudentForm As String
Public g_blnDefaultStudentForm As Boolean
Public wv_LargeMargins As String
Public g_blnDefaultLargeMargins As Boolean
Public wv_Frame As String
Public g_blnDefaultFrame As Boolean
Public wv_MinusLine As String
Public g_blnDefaultMinusLine As Boolean
Public wv_DocpropertyESKD As String
Public g_blnDefaultDocpropertyESKD As Boolean
Public wv_2bESKD As String
Public g_blnDefault2bESKD As Boolean
Public wv_ThinLineESPD As String
Public g_blnDefaultThinLineESPD As Boolean
Public wv_ThinLineESKD As String
Public g_blnDefaultThinLineESKD As Boolean
Public wv_DocpropertyESPD As String
Public g_blnDefaultDocpropertyESPD As Boolean
Public wv_InsertStamp As String
Public g_blnDefaultInsertStamp As Boolean
Public wv_GoToHF As String
Public g_blnDefaultGoToHF As Boolean
Public wv_MultiPageK As String
Public g_blnDefaultMultiPageK As Boolean
Public wv_InsertUpperPage As String
Public g_blnDefaultInsertUpperPage As Boolean
Public wv_InsertCopySPDS As String
Public g_blnDefaultInsertCopySPDS As Boolean
Public wv_InsertDocproperty As String
Public g_blnDefaultInsertDocproperty As Boolean
Public wv_UseBookmarksSPDS As String
Public g_blnDefaultUseBookmarksSPDS As Boolean
Public wv_Filename As String
Public g_blnDefaultFilename As Boolean
Public wv_SPDS As String
Public g_bDefaultSPDS As Byte
Public wv_FileWithBB As String
Public g_sDefaultFileWithBB As String
Public wv_FacsimileName As String
Public g_sDefaultFacsimileName As String
Public wv_FileWithF As String
Public g_sDefaultFileWithF As String
Public wv_FileVisio As String
Public g_sDefaultFileVisio As String
Public wv_FacsimileNew As String
Public g_blnDefaultFacsimileNew As Boolean
Public wv_InsertInMainTextStory As String
Public g_blnDefaultInsertInMainTextStory As Boolean
Sub DefineOptionVariablesHFDialog()
  g_strWVPrefix = "BWT_"
  wv_GostFrame = g_strWVPrefix & "Gost_Frame"
  g_bDefaultGostFrame = 1
  wv_GFLines = g_strWVPrefix & "GF_Lines"
  g_bDefaultGFLines = 1
  wv_Margin = g_strWVPrefix & "Margin"
  g_bDefaultMargin = 3
  wv_InsertDecNumber = g_strWVPrefix & "Insert_Dec_Number"
  g_blnDefaultInsertDecNumber = True
  wv_InsertLabelRSS = g_strWVPrefix & "Insert_Label_RSS"
  g_blnDefaultInsertLabelRSS = False
  wv_InsertAccountNumber = g_strWVPrefix & "Insert_Account_Number"
  g_blnDefaultInsertAccountNumber = False
  wv_StudentForm = g_strWVPrefix & "Student_Form"
  g_blnDefaultStudentForm = False
  wv_LargeMargins = g_strWVPrefix & "Large_Margins"
  g_blnDefaultLargeMargins = True
  wv_Frame = g_strWVPrefix & "Frame"
  g_blnDefaultFrame = False
  wv_MinusLine = g_strWVPrefix & "Minus_Line"
  g_blnDefaultMinusLine = False
  wv_DocpropertyESKD = g_strWVPrefix & "Docproperty_ESKD"
  g_blnDefaultDocpropertyESKD = True
  wv_2bESKD = g_strWVPrefix & "2b_ESKD"
  g_blnDefault2bESKD = False
  wv_ThinLineESPD = g_strWVPrefix & "Thin_Line_ESPD"
  g_blnDefaultThinLineESPD = True
  wv_ThinLineESKD = g_strWVPrefix & "Thin_Line_ESKD"
  g_blnDefaultThinLineESKD = False
  wv_DocpropertyESPD = g_strWVPrefix & "Docproperty_ESPD"
  g_blnDefaultDocpropertyESPD = True
  wv_InsertStamp = g_strWVPrefix & "InsertStamp"
  g_blnDefaultInsertStamp = False
  wv_GoToHF = g_strWVPrefix & "GoTo_HF"
  g_blnDefaultGoToHF = False
  wv_MultiPageK = g_strWVPrefix & "Multi_Page_K"
  g_blnDefaultMultiPageK = 0
  wv_InsertUpperPage = g_strWVPrefix & "Insert_Upper_Page"
  g_blnDefaultInsertUpperPage = True
  wv_InsertCopySPDS = g_strWVPrefix & "Insert_Copy_SPDS"
  g_blnDefaultInsertCopySPDS = False
  wv_InsertDocproperty = g_strWVPrefix & "Insert_Docproperty"
  g_blnDefaultInsertDocproperty = True
  wv_UseBookmarksSPDS = g_strWVPrefix & "Use_Bookmarks_SPDS"
  g_blnDefaultUseBookmarksSPDS = True
  wv_Filename = g_strWVPrefix & "File_Name"
  g_blnDefaultFilename = False
  wv_SPDS = g_strWVPrefix & "SPDS"
  g_bDefaultSPDS = 1
  wv_FileWithBB = g_strWVPrefix & "File_With_BB"
  g_sDefaultFileWithBB = "не задан"
  wv_FacsimileName = g_strWVPrefix & "Facsimile_Name"
  g_sDefaultFacsimileName = "f1"
  wv_FileWithF = g_strWVPrefix & "File_With_F"
  g_sDefaultFileWithF = "не задан"
  wv_FileVisio = g_strWVPrefix & "File_Visio"
  g_sDefaultFileVisio = "не задан"
  wv_FacsimileNew = g_strWVPrefix & "Facsimile_New"
  g_blnDefaultFacsimileNew = False
  wv_InsertInMainTextStory = g_strWVPrefix & "Insert_In_Main_Text_Story"
  g_blnDefaultInsertInMainTextStory = False
End Sub
Sub DeleteAllWordVariables()
  Dim aVar As Variable
  For Each aVar In ActiveDocument.Variables
    aVar.Delete
  Next aVar
End Sub
Sub DefineOptionVariables()
  g_strWVPrefix = "BWT_"
  g_strCaptionLabelTable1 = "BWT_Table"
  g_strCaptionLabelFigure1 = "BWT_Figure"
  g_strCaptionLabelEquation1 = "BWT_Equation"
  g_strCaptionLabelTable2 = "BWT_Appendix_Table"
  g_strCaptionLabelFigure2 = "BWT_Appendix_Figure"
  g_strCaptionLabelEquation2 = "BWT_Appendix_Equation"
  g_strCaptionLabelTable1A = "BWT_Alt_Table"
  g_strCaptionLabelFigure1A = "BWT_Alt_Figure"
  g_strCaptionLabelEquation1A = "BWT_Alt_Equation"
  g_strCaptionLabelTable2A = "BWT_Alt_Appendix_Table"
  g_strCaptionLabelFigure2A = "BWT_Alt_Appendix_Figure"
  g_strCaptionLabelEquation2A = "BWT_Alt_Appendix_Equation"
  g_strCaptionLabelText = "BWT_"
  g_strCaptionLabelTextAlt = "BWT_Alt_"
  wv_NumberingF = g_strWVPrefix & "Numbering_F"
  wv_NumberingT = g_strWVPrefix & "Numbering_T"
  wv_NumberingE = g_strWVPrefix & "Numbering_E"
  wv_NumberingAFTE = g_strWVPrefix & "Numbering_AFTE"
  wv_AltSectionLevel = g_strWVPrefix & "Alt_Section_Level"
  wv_NumberingFa = g_strWVPrefix & "Numbering_Fa"
  wv_NumberingTa = g_strWVPrefix & "Numbering_Ta"
  wv_NumberingEa = g_strWVPrefix & "Numbering_Ea"
  wv_NumberingAFTEa = g_strWVPrefix & "Numbering_AFTEa"
  wv_InsertCaptionSuffix = g_strWVPrefix & "Insert_Caption_Suffix"
  wv_DefaultCaptionSuffix = g_strWVPrefix & "Default_Caption_Suffix"
  g_bDefaultNumberingF = 0
  g_bDefaultNumberingT = 0
  g_bDefaultNumberingE = 0
  g_bDefaultNumberingAFTE = 6
  g_bDefaultAltSectionLevel = 4
  g_bDefaultNumberingFa = 0
  g_bDefaultNumberingTa = 0
  g_bDefaultNumberingEa = 0
  g_bDefaultNumberingAFTEa = 8
  wv_NoAltNumbering = g_strWVPrefix & "NoAlt_Numbering"
  g_blnDefaultNoAltNumbering = False
  g_blnDefaultInsertCaptionSuffix = False
  g_strDefaultCaptionSuffix = "П"
  wv_EqParAbove = g_strWVPrefix & "Eq_Par_Above"
  wv_EqParBelow = g_strWVPrefix & "Eq_Par_Below"
  wv_EqGoToNextPar = g_strWVPrefix & "Eq_Go_To_Next_Par"
  wv_EqWithoutGrid = g_strWVPrefix & "Eq_Without_Grid"
  wv_InsertParEq = g_strWVPrefix & "Insert_Par_Eq"
  g_blnDefaultEqParAbove = False
  g_blnDefaultEqParBelow = True
  g_bDefaultEqGoToNextPar = 2
  g_blnDefaultEqWithoutGrid = True
  g_blnDefaultInsertParEq = True
  wv_UpdateFieldsPP = g_strWVPrefix & "Update_Fields_PP"
  g_blnDefaultUpdateFieldsPP = True
  wv_InsertFieldsOnly = g_strWVPrefix & "Insert_Fields_Only"
  g_blnDefaultInsertFieldsOnly = False
  wv_AlwaysTL = g_strWVPrefix & "Always_TL"
  g_blnDefaultAlwaysTL = False
  wv_NoUpdateFieldsAfterCaptionInsertion = g_strWVPrefix & "Update_Fields_After_Caption_Insertion"
  g_blnDefaultNoUpdateFieldsAfterCaptionInsertion = True
  wv_ClearRef = g_strWVPrefix & "Clear_Ref"
  g_blnDefaultClearRef = False
  wv_BoldTextLabelF = g_strWVPrefix & "Bold_Text_Label_F"
  g_blnDefaultBoldTextLabelF = False
  wv_BoldTextLabelT = g_strWVPrefix & "Bold_Text_Label_T"
  g_blnDefaultBoldTextLabelT = False
  wv_BoldSymbolAfterCaptionF = g_strWVPrefix & "Bold_Symbol_After_Caption_F"
  g_blnDefaultBoldSymbolAfterCaptionF = False
  wv_BoldSymbolAfterCaptionT = g_strWVPrefix & "Bold_Symbol_After_Caption_T"
  g_blnDefaultBoldSymbolAfterCaptionT = False
  wv_TableNoBottomLine = g_strWVPrefix & "Table_No_Bottom_Line"
  g_blnDefaultTableNoBottomLine = True
  wv_TableSpacing = g_strWVPrefix & "Table_Spacing"
  g_blnDefaultTableSpacing = True
  wv_OldTables = g_strWVPrefix & "Old_Tables"
  g_blnDefaultOldTables = False
  wv_TextLabelFigure = g_strWVPrefix & "Text_Label_Figure"
  wv_TextLabelTable = g_strWVPrefix & "Text_Label_Table"
  wv_TextLabelFigureA = g_strWVPrefix & "Text_Alt_Label_Figure"
  wv_TextLabelTableA = g_strWVPrefix & "Text_Alt_Label_Table"
  g_strDefaultTextLabelFigure = "Рисунок"
  g_strDefaultTextLabelTable = "Таблица"
  g_strDefaultTextLabelFigureA = "Рисунок"
  g_strDefaultTextLabelTableA = "Таблица"
  g_strTextLabelEquation = "()"
  g_strTextLabelFigure1 = "Рисунок"
  g_strTextLabelFigure2 = "Рис."
  g_strTextLabelFigure3 = "Figure"
  g_strTextLabelFigure4 = "Fig."
  g_strTextLabelTable1 = "Таблица"
  g_strTextLabelTable2 = "Table"
  g_strTextLabelTable3 = "Табл."
  g_strTextLabelTable4 = "Т а б л и ц а "
  wv_PageMarginOption = g_strWVPrefix & "Page_Margin_Option"
  wv_PageMarginLeft = g_strWVPrefix & "Page_Margin_Left"
  wv_PageMarginRight = g_strWVPrefix & "Page_Margin_Right"
  wv_PageMarginTop = g_strWVPrefix & "Page_Margin_Top"
  wv_PageMarginBottom = g_strWVPrefix & "Page_Margin_Bottom"
  wv_PageGutter = g_strWVPrefix & "Page_Gutter"
  g_strDefaultPageMarginOption = "auto"
  g_strPageMarginOption2 = "manual"
  g_strPageMarginOption3 = "none"
  g_strDefaultPageMarginLeft = "30"
  g_strDefaultPageMarginRight = "15"
  g_strDefaultPageMarginTop = "20"
  g_strDefaultPageMarginBottom = "20"
  g_strDefaultPageGutter = "0"
  wv_HFOption = g_strWVPrefix & "HF_Option"
  wv_HFVerTop = g_strWVPrefix & "HF_Ver_Top"
  wv_HFVerBottom = g_strWVPrefix & "HF_Ver_Bottom"
  wv_HFHorTop = g_strWVPrefix & "HF_Hor_Top"
  wv_HFHorBottom = g_strWVPrefix & "HF_Hor_Bottom"
  g_strDefaultHFOption = "auto"
  g_strHFOption2 = "manual"
  g_strHFOption3 = "none"
  g_strDefaultHFVerTop = "12,5"
  g_strDefaultHFVerBottom = "12,5"
  g_strDefaultHFHorTop = "12,5"
  g_strDefaultHFHorBottom = "12,5"
  g_strSpaceFT = " "
  wv_SymbolAfterCaptionF = g_strWVPrefix & "Symbol_After_Caption_F"
  wv_SymbolAfterCaptionT = g_strWVPrefix & "Symbol_After_Caption_T"
  wv_SymbolAfterCaptionFa = g_strWVPrefix & "Symbol_After_Caption_Fa"
  wv_SymbolAfterCaptionTa = g_strWVPrefix & "Symbol_After_Caption_Ta"
  g_strDefaultSymbolAfterCaptionF = " – "
  g_strDefaultSymbolAfterCaptionFa = " – "
  g_strSymbolAfterCaptionF2 = ". "
  g_strSymbolAfterCaptionF3 = "none"
  g_strDefaultSymbolAfterCaptionT = " – "
  g_strDefaultSymbolAfterCaptionTa = " – "
  g_strSymbolAfterCaptionT2 = ". "
  g_strSymbolAfterCaptionT3 = "none"
  wv_CaptionSeparator = g_strWVPrefix & "Caption_Separator"
  wv_CaptionSeparatorA = g_strWVPrefix & "Alt_Caption_Separator"
  g_bDefaultCaptionSeparator = wdSeparatorPeriod
  g_bDefaultCaptionSeparatorA = wdSeparatorPeriod
  g_bCaptionSeparator1 = wdSeparatorPeriod
  g_bCaptionSeparator2 = wdSeparatorHyphen
  wv_CaptionFigurePosition = g_strWVPrefix & "Caption_Figure_Position"
  wv_CaptionTablePosition = g_strWVPrefix & "Caption_Table_Position"
  g_bDefaultCaptionFigurePosition = wdCaptionPositionBelow
  g_bDefaultCaptionTablePosition = wdCaptionPositionAbove
  wv_SymbolAfterH1 = g_strWVPrefix & "Symbol_After_H1"
  wv_SymbolAfterAH1 = g_strWVPrefix & "Symbol_After_AH1"
  wv_SymbolAfterH2 = g_strWVPrefix & "Symbol_After_H2"
  wv_SymbolAfterHI2 = g_strWVPrefix & "Symbol_After_HI2"
  wv_SymbolAfterHIS2 = g_strWVPrefix & "Symbol_After_HIS2"
  wv_SymbolAfterBibl = g_strWVPrefix & "Symbol_After_Bibl"
  wv_SymbolAfterCtrlShift = g_strWVPrefix & "Symbol_After_CtrlShift"
  wv_SymbolAfterAlt = g_strWVPrefix & "Symbol_After_Alt"
  wv_SymbolAfterCtrlAlt = g_strWVPrefix & "Symbol_After_CtrlAlt"
  wv_UseListnumH1 = g_strWVPrefix & "No_Listnum_H1"
  wv_AltApps = g_strWVPrefix & "Alt_Apps"
  wv_DirectFormatting = g_strWVPrefix & "Direct_Formatting"
  g_bDefaultSymbolAfterH1 = 0
  g_bDefaultSymbolAfterAH1 = 3
  g_bDefaultSymbolAfterH2 = 0
  g_bDefaultSymbolAfterHI2 = 0
  g_bDefaultSymbolAfterHIS2 = 0
  g_bDefaultSymbolAfterBibl = 0
  g_bDefaultSymbolAfterCtrlShift = 0
  g_bDefaultSymbolAfterCtrlAlt = 2
  g_bDefaultSymbolAfterAlt = 2
  g_blnDefaultUseListnumH1 = True
  g_blnDefaultAltApps = False
  g_blnDefaultDirectFormatting = False
  wv_SymbolAfterL1 = g_strWVPrefix & "Symbol_After_L1"
  g_bDefaultSymbolAfterL1 = 2
  wv_SymbolAfterSpL1 = g_strWVPrefix & "Symbol_After_SpL1"
  wv_SymbolAfterSpL2 = g_strWVPrefix & "Symbol_After_SpL2"
  wv_SymbolAfterSpL3 = g_strWVPrefix & "Symbol_After_SpL3"
  g_bDefaultSymbolAfterSpL1 = 2
  g_bDefaultSymbolAfterSpL2 = 0
  g_bDefaultSymbolAfterSpL3 = 1
  wv_UseListnumL1 = g_strWVPrefix & "Listnum_L1"
  g_blnDefaultUseListnumL1 = True
  wv_SmartShiftRule = g_strWVPrefix & "Big_Shift_Rule"
  wv_SmartShiftRuleA = g_strWVPrefix & "Big_Shift_Rule_A"
  g_bDefaultSmartShiftRule = 1
  g_bDefaultSmartShiftRuleA = 1
  wv_GostFrameMargin7mm = g_strWVPrefix & "Gost_Frame_Margin_7mm"
  g_blnDefaultGostFrameMargin7mm = True
  wv_GostFrameCopy = g_strWVPrefix & "Gost_Frame_Copy"
  g_blnDefaultGostFrameCopy = True
  wv_GostFrameFormatA4 = g_strWVPrefix & "Gost_Frame_Format_A4"
  g_blnDefaultGostFrameFormatA4 = True
  wv_GostFrameDeleteHF = g_strWVPrefix & "Gost_Frame_Delete_HF"
  g_blnDefaultGostFrameDeleteHF = True
  wv_ProgramDocType = g_strWVPrefix & "Program_Doc_Type"
  g_bDefaultProgramDocType = 1
  wv_ReportType = g_strWVPrefix & "Report_Type"
  g_bDefaultReportType = 1
  wv_NumberingAH = g_strWVPrefix & "NumberingAH"
  wv_StartNumberAH = g_strWVPrefix & "StartNumberAH"
  wv_NumberingH = g_strWVPrefix & "ProcessNumberingHAH"
  wv_StartNumberH = g_strWVPrefix & "StartNumberH"
  wv_NumberingAHa = g_strWVPrefix & "NumberingAHa"
  wv_StartNumberAHa = g_strWVPrefix & "StartNumberAHa"
  wv_NumberingHa = g_strWVPrefix & "ProcessNumberingHAHa"
  wv_StartNumberHa = g_strWVPrefix & "StartNumberHa"
  g_bDefaultNumberingAH = 1
  g_intDefaultStartNumberAH = 0
  g_blnDefaultNumberingH = False
  g_intDefaultStartNumberH = 0
  g_bDefaultNumberingAHa = 1
  g_intDefaultStartNumberAHa = 0
  g_blnDefaultNumberingHa = False
  g_intDefaultStartNumberHa = 0
  wv_ProcessListnum = g_strWVPrefix & "Process_Listnum"
  g_blnDefaultProcessListnum = True
  wv_DocumentInAppendix = g_strWVPrefix & "Document_In_Appendix"
  g_blnDefaultDocumentInAppendix = False
  wv_BasedOnHAH = g_strWVPrefix & "Based_On_HAH"
  g_blnDefaultBasedOnHAH = True
  wv_NextStyleBody1 = g_strWVPrefix & "Next_Style_Body1"
  g_blnDefaultNextStyleBody1 = True
  wv_StyleFileVar = g_strWVPrefix & "Style_File_Var"
  g_bDefaultStyleFileVar = 1
End Sub
Public Sub InvokeOptionDialog()
  If KeyPressed(VK_SHIFT) = False Then
    Call OptionDialog
  ElseIf KeyPressed(VK_SHIFT) Then
  End If
End Sub
Public Sub OptionDialog(Optional iMultiPageIndex As Integer = 99)
Dim varFormLeftPosition, varFormTopPosition
  If frmBwtOptionDialog.visible Then Unload frmBwtOptionDialog
  If MemoryOptionDialogXY(True, varFormLeftPosition, varFormTopPosition) Then
    With frmBwtOptionDialog
      .StartUpPosition = 0
      .Left = varFormLeftPosition
      .Top = varFormTopPosition
    End With
  End If
If iMultiPageIndex = 99 Then
  Dim varMultiPageIndex
  Call MemoryOptionDialogTab(True, varMultiPageIndex)
  frmBwtOptionDialog.MultiPageOption.Value = varMultiPageIndex
Else
  frmBwtOptionDialog.MultiPageOption.Value = iMultiPageIndex
End If
  Call DefineOptionVariables
Dim blnProcessListnum As Variant
Dim blnDocumentInAppendix As Variant
Dim bAH As Byte
Dim intSNAH As Integer
Dim blnH As Variant
Dim intSNH As Integer
Dim bAHa As Byte
Dim intSNAHa As Integer
Dim blnHa As Variant
Dim intSNHa As Integer
  Call DefineWordVariable(True, wv_ProcessListnum, g_blnDefaultProcessListnum, blnProcessListnum)
  If blnProcessListnum = "-1" Then blnProcessListnum = True
  frmBwtOptionDialog.chkProcessListnum = blnProcessListnum
  Call DefineWordVariable(True, wv_DocumentInAppendix, g_blnDefaultDocumentInAppendix, blnDocumentInAppendix)
  If blnDocumentInAppendix = "-1" Then blnDocumentInAppendix = True
  frmBwtOptionDialog.chkDocumentInAppendix = blnDocumentInAppendix
  Call DefineWordVariable(True, wv_NumberingAH, g_bDefaultNumberingAH, bAH)
  Call DefineWordVariable(True, wv_StartNumberAH, g_intDefaultStartNumberAH, intSNAH)
  Call DefineWordVariable(True, wv_NumberingH, g_blnDefaultNumberingH, blnH)
  Call DefineWordVariable(True, wv_StartNumberH, g_intDefaultStartNumberH, intSNH)
  Call DefineWordVariable(True, wv_NumberingAHa, g_bDefaultNumberingAHa, bAHa)
  Call DefineWordVariable(True, wv_StartNumberAHa, g_intDefaultStartNumberAHa, intSNAHa)
  Call DefineWordVariable(True, wv_NumberingHa, g_blnDefaultNumberingHa, blnHa)
  Call DefineWordVariable(True, wv_StartNumberHa, g_intDefaultStartNumberHa, intSNHa)
  With frmBwtOptionDialog
    Select Case bAH
      Case 1
        .optNumberingAH1.Value = True
      Case 2
        .optNumberingAH2.Value = True
      Case 3
        .optNumberingAH3.Value = True
    End Select
    Select Case bAHa
      Case 1
        .optNumberingAH1a.Value = True
      Case 2
        .optNumberingAH2a.Value = True
      Case 3
        .optNumberingAH3a.Value = True
    End Select
    .txtStartNumberAH.Text = intSNAH
    .txtStartNumberAHa.Text = intSNAHa
    .chkProcessNumberingH = blnH
    .chkProcessNumberingHa = blnHa
    .txtStartNumberH.Text = intSNH
    .txtStartNumberHa.Text = intSNHa
    If blnH = True Then
      .txtStartNumberH.Enabled = True
    Else
      .txtStartNumberH.Enabled = False
    End If
    If blnHa = True Then
      .txtStartNumberHa.Enabled = True
    Else
      .txtStartNumberHa.Enabled = False
    End If
  End With
Dim blnBasedOnHAH As Variant
  Call DefineWordVariable(True, wv_BasedOnHAH, g_blnDefaultBasedOnHAH, blnBasedOnHAH)
  If blnBasedOnHAH = "-1" Then blnBasedOnHAH = True
  frmBwtOptionDialog.chkBasedOnHAH = blnBasedOnHAH
Dim blnNextStyleBody1 As Variant
  Call DefineWordVariable(True, wv_NextStyleBody1, g_blnDefaultNextStyleBody1, blnNextStyleBody1)
  If blnNextStyleBody1 = "-1" Then blnNextStyleBody1 = True
  frmBwtOptionDialog.chkNextStyleBody1 = blnNextStyleBody1
Dim bSFV As Byte
  Call DefineWordVariable(True, wv_StyleFileVar, g_bDefaultStyleFileVar, bSFV)
  With frmBwtOptionDialog
    Select Case bSFV
      Case 1
        .optStyleFileVarListnum.Value = True
      Case 2
        .optStyleFileVarNoListnum.Value = True
    End Select
  End With
Dim bBSR As Byte
Dim bBSRa As Byte
  Call DefineWordVariable(True, wv_SmartShiftRule, g_bDefaultSmartShiftRule, bBSR)
  Call DefineWordVariable(True, wv_SmartShiftRuleA, g_bDefaultSmartShiftRuleA, bBSRa)
  With frmBwtOptionDialog
    Select Case bBSR
      Case 1
        .optSmartShiftRule1.Value = True
      Case 2
        .optSmartShiftRule2.Value = True
    End Select
    Select Case bBSRa
      Case 1
        .optSmartShiftRule1a.Value = True
      Case 2
        .optSmartShiftRule2a.Value = True
    End Select
  End With
Dim blnGostFrameMargin7mm As Variant
Dim blnGostFrameCopy As Variant
Dim blnGostFrameFormatA4 As Variant
Dim blnGostFrameDeleteHF As Variant
  Call DefineWordVariable(True, wv_GostFrameMargin7mm, g_blnDefaultGostFrameMargin7mm, blnGostFrameMargin7mm)
  Call DefineWordVariable(True, wv_GostFrameCopy, g_blnDefaultGostFrameCopy, blnGostFrameCopy)
  Call DefineWordVariable(True, wv_GostFrameFormatA4, g_blnDefaultGostFrameFormatA4, blnGostFrameFormatA4)
  Call DefineWordVariable(True, wv_GostFrameDeleteHF, g_blnDefaultGostFrameDeleteHF, blnGostFrameDeleteHF)
  If blnGostFrameMargin7mm = "-1" Then blnGostFrameMargin7mm = True
  If blnGostFrameCopy = "-1" Then blnGostFrameCopy = True
  If blnGostFrameFormatA4 = "-1" Then blnGostFrameFormatA4 = True
  If blnGostFrameDeleteHF = "-1" Then blnGostFrameDeleteHF = True
  frmBwtOptionDialog.chkGostFrameMargin7mm = blnGostFrameMargin7mm
  frmBwtOptionDialog.chkGostFrameCopy = blnGostFrameCopy
  frmBwtOptionDialog.chkGostFrameFormatA4 = blnGostFrameFormatA4
  frmBwtOptionDialog.chkGostFrameDeleteHF = blnGostFrameDeleteHF
Dim bProgStruct As Byte
  Call DefineWordVariable(True, wv_ProgramDocType, g_bDefaultProgramDocType, bProgStruct)
  With frmBwtOptionDialog
    Select Case bProgStruct
      Case 1
        .optProgramDocType1.Value = True
      Case 2
        .optProgramDocType2.Value = True
      Case 3
        .optProgramDocType3.Value = True
      Case 4
        .optProgramDocType4.Value = True
    End Select
  End With
Dim bReportStruct As Byte
  Call DefineWordVariable(True, wv_ReportType, g_bDefaultReportType, bReportStruct)
  With frmBwtOptionDialog
    Select Case bReportStruct
      Case 1
        .optReportType2001.Value = True
      Case 2
        .optReportType2006.Value = True
    End Select
  End With
Dim bSAL1 As Byte
  Call DefineWordVariable(True, wv_SymbolAfterL1, g_bDefaultSymbolAfterL1, bSAL1)
  With frmBwtOptionDialog
    Select Case bSAL1
      Case 0
        .optNoneSymbolAfterL1.Value = True
      Case 1
        .optSpaceSymbolAfterL1.Value = True
      Case 2
        .optTabSymbolAfterL1.Value = True
      Case 3
        .optBreakSymbolAfterL1.Value = True
    End Select
  End With
Dim bSASpL1 As Byte
Dim bSASpL2 As Byte
Dim bSASpL3 As Byte
  Call DefineWordVariable(True, wv_SymbolAfterSpL1, g_bDefaultSymbolAfterSpL1, bSASpL1)
  Call DefineWordVariable(True, wv_SymbolAfterSpL2, g_bDefaultSymbolAfterSpL2, bSASpL2)
  Call DefineWordVariable(True, wv_SymbolAfterSpL3, g_bDefaultSymbolAfterSpL3, bSASpL3)
  With frmBwtOptionDialog
    Select Case bSASpL1
      Case 0
        .optNoneSymbolAfterSpL1.Value = True
      Case 1
        .optSpaceSymbolAfterSpL1.Value = True
      Case 2
        .optTabSymbolAfterSpL1.Value = True
      Case 3
        .optBreakSymbolAfterSpL1.Value = True
    End Select
    Select Case bSASpL2
      Case 0
        .optNoneSymbolAfterSpL2.Value = True
      Case 1
        .optSpaceSymbolAfterSpL2.Value = True
      Case 2
        .optTabSymbolAfterSpL2.Value = True
      Case 3
        .optBreakSymbolAfterSpL2.Value = True
    End Select
    Select Case bSASpL3
      Case 0
        .optNoneSymbolAfterSpL3.Value = True
      Case 1
        .optSpaceSymbolAfterSpL3.Value = True
      Case 2
        .optTabSymbolAfterSpL3.Value = True
      Case 3
        .optBreakSymbolAfterSpL3.Value = True
    End Select
  End With
Dim blnUseListnumL1 As Variant
  Call DefineWordVariable(True, wv_UseListnumL1, g_blnDefaultUseListnumL1, blnUseListnumL1)
  If blnUseListnumL1 = "-1" Then blnUseListnumL1 = True
  frmBwtOptionDialog.chkUseListnumL1 = blnUseListnumL1
Dim bSAH1 As Byte
Dim bSAAH1 As Byte
Dim bSAH2 As Byte
Dim bSAHI2 As Byte
Dim bSAHIS2 As Byte
Dim bSABibl As Byte
Dim bSACtrlShift As Byte
Dim bSACtrlAlt As Byte
Dim bSAAlt As Byte
  Call DefineWordVariable(True, wv_SymbolAfterH1, g_bDefaultSymbolAfterH1, bSAH1)
  Call DefineWordVariable(True, wv_SymbolAfterAH1, g_bDefaultSymbolAfterAH1, bSAAH1)
  Call DefineWordVariable(True, wv_SymbolAfterH2, g_bDefaultSymbolAfterH2, bSAH2)
  Call DefineWordVariable(True, wv_SymbolAfterHI2, g_bDefaultSymbolAfterHI2, bSAHI2)
  Call DefineWordVariable(True, wv_SymbolAfterHIS2, g_bDefaultSymbolAfterHIS2, bSAHIS2)
  Call DefineWordVariable(True, wv_SymbolAfterBibl, g_bDefaultSymbolAfterBibl, bSABibl)
  Call DefineWordVariable(True, wv_SymbolAfterCtrlShift, g_bDefaultSymbolAfterCtrlShift, bSACtrlShift)
  Call DefineWordVariable(True, wv_SymbolAfterAlt, g_bDefaultSymbolAfterAlt, bSAAlt)
  Call DefineWordVariable(True, wv_SymbolAfterCtrlAlt, g_bDefaultSymbolAfterCtrlAlt, bSACtrlAlt)
  With frmBwtOptionDialog
    Select Case bSAH1
      Case 0
        .optNoneSymbolAfterH1.Value = True
      Case 1
        .optSpaceSymbolAfterH1.Value = True
      Case 2
        .optTabSymbolAfterH1.Value = True
      Case 3
        .optBreakSymbolAfterH1.Value = True
    End Select
    Select Case bSAAH1
      Case 0
        .optNoneSymbolAfterAH1.Value = True
      Case 1
        .optSpaceSymbolAfterAH1.Value = True
      Case 2
        .optTabSymbolAfterAH1.Value = True
      Case 3
        .optBreakSymbolAfterAH1.Value = True
    End Select
    Select Case bSAH2
      Case 0
        .optNoneSymbolAfterH2.Value = True
      Case 1
        .optSpaceSymbolAfterH2.Value = True
      Case 2
        .optTabSymbolAfterH2.Value = True
      Case 3
        .optBreakSymbolAfterH2.Value = True
    End Select
    Select Case bSAHI2
      Case 0
        .optNoneSymbolAfterHI2.Value = True
      Case 1
        .optSpaceSymbolAfterHI2.Value = True
      Case 2
        .optTabSymbolAfterHI2.Value = True
      Case 3
        .optBreakSymbolAfterHI2.Value = True
    End Select
    Select Case bSAHIS2
      Case 0
        .optNoneSymbolAfterHIS2.Value = True
      Case 1
        .optSpaceSymbolAfterHIS2.Value = True
      Case 2
        .optTabSymbolAfterHIS2.Value = True
      Case 3
        .optBreakSymbolAfterHIS2.Value = True
    End Select
    Select Case bSABibl
      Case 0
        .optNoneSymbolAfterBibl.Value = True
      Case 1
        .optSpaceSymbolAfterBibl.Value = True
      Case 2
        .optTabSymbolAfterBibl.Value = True
      Case 3
        .optBreakSymbolAfterBibl.Value = True
    End Select
    Select Case bSACtrlShift
      Case 0
        .optNoneSymbolCtrlShift.Value = True
      Case 1
        .optSpaceSymbolCtrlShift.Value = True
      Case 2
        .optTabSymbolCtrlShift.Value = True
      Case 3
        .optBreakSymbolCtrlShift.Value = True
    End Select
    Select Case bSACtrlAlt
      Case 0
        .optNoneSymbolCtrlAlt.Value = True
      Case 1
        .optSpaceSymbolCtrlAlt.Value = True
      Case 2
        .optTabSymbolCtrlAlt.Value = True
      Case 3
        .optBreakSymbolCtrlAlt.Value = True
    End Select
    Select Case bSAAlt
      Case 0
        .optNoneSymbolAlt.Value = True
      Case 1
        .optSpaceSymbolAlt.Value = True
      Case 2
        .optTabSymbolAlt.Value = True
      Case 3
        .optBreakSymbolAlt.Value = True
    End Select
  End With
Dim blnUseListnumH1 As Variant
  Call DefineWordVariable(True, wv_UseListnumH1, g_blnDefaultUseListnumH1, blnUseListnumH1)
  If blnUseListnumH1 = "-1" Then blnUseListnumH1 = True
  frmBwtOptionDialog.chkUseListnumH1 = blnUseListnumH1
Dim blnAltApps As Variant
  Call DefineWordVariable(True, wv_AltApps, g_blnDefaultAltApps, blnAltApps)
  If blnAltApps = "-1" Then blnAltApps = True
  frmBwtOptionDialog.chkAltApps = blnAltApps
Dim blnDirectFormatting As Variant
  Call DefineWordVariable(True, wv_DirectFormatting, g_blnDefaultDirectFormatting, blnDirectFormatting)
  If blnDirectFormatting = "-1" Then blnDirectFormatting = True
  frmBwtOptionDialog.chkDirectFormatting = blnDirectFormatting
Dim bF As Byte
Dim bT As Byte
Dim bE As Byte
Dim bAFTE As Byte
  Call DefineWordVariable(True, wv_NumberingF, g_bDefaultNumberingF, bF)
  Call DefineWordVariable(True, wv_NumberingT, g_bDefaultNumberingT, bT)
  Call DefineWordVariable(True, wv_NumberingE, g_bDefaultNumberingE, bE)
  Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bAFTE)
  With frmBwtOptionDialog
    Select Case bF
      Case 0
        .optNumberingF1.Value = True
      Case 1
        .optNumberingF2.Value = True
      Case 2
        .optNumberingF3.Value = True
      Case 3
        .optNumberingF4.Value = True
    End Select
    Select Case bT
      Case 0
        .optNumberingT1.Value = True
      Case 1
        .optNumberingT2.Value = True
      Case 2
        .optNumberingT3.Value = True
      Case 3
        .optNumberingT4.Value = True
    End Select
    Select Case bE
      Case 0
        .optNumberingE1.Value = True
      Case 1
        .optNumberingE2.Value = True
      Case 2
        .optNumberingE3.Value = True
      Case 3
        .optNumberingE4.Value = True
    End Select
    Select Case bAFTE
      Case g_bDefaultNumberingAFTE
        .optNumberingAFTE1.Value = True
      Case g_bDefaultNumberingAFTE + 1
        .optNumberingAFTE2.Value = True
      Case g_bDefaultNumberingAFTE + 2
        .optNumberingAFTE3.Value = True
      Case 99
        .optNumberingAFTE4.Value = True
    End Select
  End With
Dim blnInsertCaptionSuffix As Variant
  Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, blnInsertCaptionSuffix)
  frmBwtOptionDialog.chkInsertCaptionSuffix = blnInsertCaptionSuffix
Dim varCaptionSuffix As Variant
  Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, varCaptionSuffix)
  frmBwtOptionDialog.txtCaptionSuffix.Text = varCaptionSuffix
  If blnInsertCaptionSuffix = True Then
    frmBwtOptionDialog.txtCaptionSuffix.Enabled = True
  Else
    frmBwtOptionDialog.txtCaptionSuffix.Enabled = False
  End If
Dim blnEqParAbove As Variant
Dim blnEqParBelow As Variant
Dim bEqGoToNextPar As Byte
Dim blnEqWithoutGrid As Variant
Dim blnInsertParEq As Variant
  Call DefineWordVariable(True, wv_EqParAbove, g_blnDefaultEqParAbove, blnEqParAbove)
  Call DefineWordVariable(True, wv_EqParBelow, g_blnDefaultEqParBelow, blnEqParBelow)
  Call DefineWordVariable(True, wv_EqGoToNextPar, g_bDefaultEqGoToNextPar, bEqGoToNextPar)
  Call DefineWordVariable(True, wv_EqWithoutGrid, g_blnDefaultEqWithoutGrid, blnEqWithoutGrid)
  Call DefineWordVariable(True, wv_InsertParEq, g_blnDefaultInsertParEq, blnInsertParEq)
  If blnEqParAbove = "-1" Then blnEqParAbove = True
  If blnEqParBelow = "-1" Then blnEqParBelow = True
  If blnEqWithoutGrid = "-1" Then blnEqWithoutGrid = True
  If blnInsertParEq = "-1" Then blnInsertParEq = True
  frmBwtOptionDialog.chkEqParAbove = blnEqParAbove
  frmBwtOptionDialog.chkEqParBelow = blnEqParBelow
  frmBwtOptionDialog.chkEqWithoutGrid = blnEqWithoutGrid
  frmBwtOptionDialog.chkInsertParEq = blnInsertParEq
  With frmBwtOptionDialog
    Select Case bEqGoToNextPar
      Case 0
        .optEqGoToNextParAlways.Value = True
      Case 1
        .optEqGoToNextParNever.Value = True
      Case 2
        .optEqGoToNextParSometimes.Value = True
    End Select
  End With
Dim blnUpdateFieldsPP As Variant
  Call DefineWordVariable(True, wv_UpdateFieldsPP, g_blnDefaultUpdateFieldsPP, blnUpdateFieldsPP)
  If blnUpdateFieldsPP = "-1" Then blnUpdateFieldsPP = True
  frmBwtOptionDialog.chkUpdateFieldsPP = blnUpdateFieldsPP
Dim blnInsertFieldsOnly As Variant
  Call DefineWordVariable(True, wv_InsertFieldsOnly, g_blnDefaultInsertFieldsOnly, blnInsertFieldsOnly)
  If blnInsertFieldsOnly = "-1" Then blnInsertFieldsOnly = True
  frmBwtOptionDialog.chkInsertFieldsOnly = blnInsertFieldsOnly
Dim blnAlwaysTL As Variant
  Call DefineWordVariable(True, wv_AlwaysTL, g_blnDefaultAlwaysTL, blnAlwaysTL)
  If blnAlwaysTL = "-1" Then blnAlwaysTL = True
  frmBwtOptionDialog.chkAlwaysTL = blnAlwaysTL
Dim blnNoUpdateFieldsAfterCaptionInsertion As Variant
  Call DefineWordVariable(True, wv_NoUpdateFieldsAfterCaptionInsertion, _
    g_blnDefaultNoUpdateFieldsAfterCaptionInsertion, blnNoUpdateFieldsAfterCaptionInsertion)
  If blnNoUpdateFieldsAfterCaptionInsertion = "-1" Then blnNoUpdateFieldsAfterCaptionInsertion = True
  frmBwtOptionDialog.chkNoUpdateFieldsAfterCaptionInsertion = blnNoUpdateFieldsAfterCaptionInsertion
Dim blnClearRef As Variant
  Call DefineWordVariable(True, wv_ClearRef, g_blnDefaultClearRef, blnClearRef)
  If blnClearRef = "-1" Then blnClearRef = True
  frmBwtOptionDialog.chkClearRef = blnClearRef
Dim blnBoldTextLabelF As Variant
  Call DefineWordVariable(True, wv_BoldTextLabelF, _
    g_blnDefaultBoldTextLabelF, blnBoldTextLabelF)
  If blnBoldTextLabelF = "-1" Then blnBoldTextLabelF = True
  frmBwtOptionDialog.chkBoldTextLabelF = blnBoldTextLabelF
Dim blnBoldTextLabelT As Variant
  Call DefineWordVariable(True, wv_BoldTextLabelT, _
    g_blnDefaultBoldTextLabelT, blnBoldTextLabelT)
  If blnBoldTextLabelT = "-1" Then blnBoldTextLabelT = True
  frmBwtOptionDialog.chkBoldTextLabelT = blnBoldTextLabelT
Dim blnBoldSymbolAfterCaptionF As Variant
  Call DefineWordVariable(True, wv_BoldSymbolAfterCaptionF, _
    g_blnDefaultBoldSymbolAfterCaptionF, blnBoldSymbolAfterCaptionF)
  If blnBoldSymbolAfterCaptionF = "-1" Then blnBoldSymbolAfterCaptionF = True
  frmBwtOptionDialog.chkBoldSymbolAfterCaptionF = blnBoldSymbolAfterCaptionF
Dim blnBoldSymbolAfterCaptionT As Variant
  Call DefineWordVariable(True, wv_BoldSymbolAfterCaptionT, _
    g_blnDefaultBoldSymbolAfterCaptionT, blnBoldSymbolAfterCaptionT)
  If blnBoldSymbolAfterCaptionT = "-1" Then blnBoldSymbolAfterCaptionT = True
  frmBwtOptionDialog.chkBoldSymbolAfterCaptionT = blnBoldSymbolAfterCaptionT
  Dim blnTableNoBottomLine As Variant
  Call DefineWordVariable(True, wv_TableNoBottomLine, _
    g_blnDefaultTableNoBottomLine, blnTableNoBottomLine)
  If blnTableNoBottomLine = "-1" Then blnTableNoBottomLine = True
  frmBwtOptionDialog.chkTableNoBottomLine = blnTableNoBottomLine
  Dim blnTableSpacing As Variant
  Call DefineWordVariable(True, wv_TableSpacing, _
    g_blnDefaultTableSpacing, blnTableSpacing)
  If blnTableSpacing = "-1" Then blnTableSpacing = True
  frmBwtOptionDialog.chkTableSpacing = blnTableSpacing
  Dim blnOldTables As Variant
  Call DefineWordVariable(True, wv_OldTables, _
    g_blnDefaultOldTables, blnOldTables)
  If blnOldTables = "-1" Then blnOldTables = True
  frmBwtOptionDialog.chkOldTables = blnOldTables
Dim strTLF As Variant
Dim strTLT As Variant
  Call DefineWordVariable(True, wv_TextLabelFigure, g_strDefaultTextLabelFigure, strTLF)
  Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, strTLT)
  With frmBwtOptionDialog
    Select Case strTLF
      Case g_strTextLabelFigure1
        .optTextLabelFigure1.Value = True
      Case g_strTextLabelFigure2
        .optTextLabelFigure2.Value = True
      Case g_strTextLabelFigure3
        .optTextLabelFigure3.Value = True
      Case g_strTextLabelFigure4
        .optTextLabelFigure4.Value = True
      Case Else
        .optTextLabelFigure5.Value = True
    End Select
    Select Case strTLT
      Case g_strTextLabelTable1
        .optTextLabelTable1.Value = True
      Case g_strTextLabelTable2
        .optTextLabelTable2.Value = True
      Case g_strTextLabelTable3
        .optTextLabelTable3.Value = True
      Case g_strTextLabelTable4
        .optTextLabelTable4.Value = True
      Case Else
        .optTextLabelTable5.Value = True
    End Select
    .txtTextLabelFigure.Text = strTLF
    .txtTextLabelTable.Text = strTLT
  End With
Dim strPageMarginOption As Variant
Dim strPageMarginLeft As Variant
Dim strPageMarginRight As Variant
Dim strPageMarginTop As Variant
Dim strPageMarginBottom As Variant
Dim strPageGutter As Variant
  Call DefineWordVariable(True, wv_PageMarginOption, g_strDefaultPageMarginOption, strPageMarginOption)
  Call DefineWordVariable(True, wv_PageMarginLeft, g_strDefaultPageMarginLeft, strPageMarginLeft)
  Call DefineWordVariable(True, wv_PageMarginRight, g_strDefaultPageMarginRight, strPageMarginRight)
  Call DefineWordVariable(True, wv_PageMarginTop, g_strDefaultPageMarginTop, strPageMarginTop)
  Call DefineWordVariable(True, wv_PageMarginBottom, g_strDefaultPageMarginBottom, strPageMarginBottom)
  Call DefineWordVariable(True, wv_PageGutter, g_strDefaultPageGutter, strPageGutter)
  With frmBwtOptionDialog
    Select Case strPageMarginOption
      Case g_strDefaultPageMarginOption
        .optPageMargin2.Value = True
      Case g_strPageMarginOption2
        .optPageMargin3.Value = True
      Case Else
        .optPageMargin1.Value = True
    End Select
    .txtPageMarginLeft.Text = strPageMarginLeft
    .txtPageMarginRight.Text = strPageMarginRight
    .txtPageMarginTop.Text = strPageMarginTop
    .txtPageMarginBottom.Text = strPageMarginBottom
    .txtPageGutter.Text = strPageGutter
  End With
Dim strHFOption As Variant
Dim strHFVerTop As Variant
Dim strHFVerBottom As Variant
Dim strHFHorTop As Variant
Dim strHFHorBottom As Variant
  Call DefineWordVariable(True, wv_HFOption, g_strDefaultHFOption, strHFOption)
  Call DefineWordVariable(True, wv_HFVerTop, g_strDefaultHFVerTop, strHFVerTop)
  Call DefineWordVariable(True, wv_HFVerBottom, g_strDefaultHFVerBottom, strHFVerBottom)
  Call DefineWordVariable(True, wv_HFHorTop, g_strDefaultHFHorTop, strHFHorTop)
  Call DefineWordVariable(True, wv_HFHorBottom, g_strDefaultHFHorBottom, strHFHorBottom)
  With frmBwtOptionDialog
    Select Case strHFOption
      Case g_strDefaultHFOption
        .optHF2.Value = True
      Case g_strHFOption2
        .optHF3.Value = True
      Case Else
        .optHF1.Value = True
    End Select
    .txtHFVerTop.Text = strHFVerTop
    .txtHFVerBottom.Text = strHFVerBottom
    .txtHFHorTop.Text = strHFHorTop
    .txtHFHorBottom.Text = strHFHorBottom
  End With
Dim strSACF As Variant
Dim strSACT As Variant
  Call DefineWordVariable(True, wv_SymbolAfterCaptionF, g_strDefaultSymbolAfterCaptionF, strSACF)
  Call DefineWordVariable(True, wv_SymbolAfterCaptionT, g_strDefaultSymbolAfterCaptionT, strSACT)
  With frmBwtOptionDialog
    Select Case strSACF
      Case g_strDefaultSymbolAfterCaptionF
        .optSymbolAfterCaptionF1.Value = True
      Case g_strSymbolAfterCaptionF2
        .optSymbolAfterCaptionF2.Value = True
      Case g_strSymbolAfterCaptionF3
        .optSymbolAfterCaptionF3.Value = True
      Case Else
        .optSymbolAfterCaptionF4.Value = True
    End Select
    .txtSymbolAfterCaptionF.Text = strSACF
  End With
  With frmBwtOptionDialog
    Select Case strSACT
      Case g_strDefaultSymbolAfterCaptionT
        .optSymbolAfterCaptionT1.Value = True
      Case g_strSymbolAfterCaptionT2
        .optSymbolAfterCaptionT2.Value = True
      Case g_strSymbolAfterCaptionT3
        .optSymbolAfterCaptionT3.Value = True
      Case Else
        .optSymbolAfterCaptionT4.Value = True
    End Select
    .txtSymbolAfterCaptionT.Text = strSACT
  End With
Dim bCaptionSeparator As Variant
  Call DefineWordVariable(True, wv_CaptionSeparator, g_bDefaultCaptionSeparator, bCaptionSeparator)
  With frmBwtOptionDialog
    Select Case bCaptionSeparator
      Case g_bCaptionSeparator1
        .optCaptionSeparator1.Value = True
      Case g_bCaptionSeparator2
        .optCaptionSeparator2.Value = True
      Case Else
        .optCaptionSeparator1.Value = True
    End Select
  End With
Dim bCFP As Variant
Dim bCTP As Variant
  Call DefineWordVariable(True, wv_CaptionFigurePosition, g_bDefaultCaptionFigurePosition, bCFP)
  Call DefineWordVariable(True, wv_CaptionTablePosition, g_bDefaultCaptionTablePosition, bCTP)
  With frmBwtOptionDialog
    Select Case bCFP
      Case g_bDefaultCaptionFigurePosition
        .optCaptionFP2.Value = True
      Case Else
        .optCaptionFP1.Value = True
    End Select
    Select Case bCTP
      Case g_bDefaultCaptionTablePosition
        .optCaptionTP1.Value = True
      Case Else
        .optCaptionTP2.Value = True
    End Select
  End With
Dim bASL As Byte
Dim bFa As Byte
Dim bTa As Byte
Dim bEa As Byte
Dim bAFTEa As Byte
  Call DefineWordVariable(True, wv_AltSectionLevel, g_bDefaultAltSectionLevel, bASL)
  Call DefineWordVariable(True, wv_NumberingFa, g_bDefaultNumberingFa, bFa)
  Call DefineWordVariable(True, wv_NumberingTa, g_bDefaultNumberingTa, bTa)
  Call DefineWordVariable(True, wv_NumberingEa, g_bDefaultNumberingEa, bEa)
  Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bAFTEa)
Dim blnNoAltNumbering As Variant
  Call DefineWordVariable(True, wv_NoAltNumbering, g_blnDefaultNoAltNumbering, blnNoAltNumbering)
  If blnNoAltNumbering = "-1" Then blnNoAltNumbering = True
  frmBwtOptionDialog.chkNoAltNumbering = blnNoAltNumbering
  With frmBwtOptionDialog
    Select Case bFa
      Case 0
        .optNumberingF1a.Value = True
      Case bASL
        .optNumberingF2a.Value = True
      Case bASL + 1
        .optNumberingF3a.Value = True
      End Select
    Select Case bTa
      Case 0
        .optNumberingT1a.Value = True
      Case bASL
        .optNumberingT2a.Value = True
      Case bASL + 1
        .optNumberingT3a.Value = True
    End Select
    Select Case bEa
      Case 0
        .optNumberingE1a.Value = True
      Case bASL
        .optNumberingE2a.Value = True
      Case bASL + 1
        .optNumberingE3a.Value = True
    End Select
    Select Case bAFTEa
      Case g_bDefaultNumberingAFTEa
        .optNumberingAFTE1a.Value = True
      Case g_bDefaultNumberingAFTEa + 1
        .optNumberingAFTE2a.Value = True
    End Select
  End With
Dim strTLFa As Variant
Dim strTLTa As Variant
  Call DefineWordVariable(True, wv_TextLabelFigureA, g_strDefaultTextLabelFigureA, strTLFa)
  Call DefineWordVariable(True, wv_TextLabelTableA, g_strDefaultTextLabelTableA, strTLTa)
  With frmBwtOptionDialog
    Select Case strTLFa
      Case g_strTextLabelFigure1
        .optTextLabelFigure1a.Value = True
      Case g_strTextLabelFigure2
        .optTextLabelFigure2a.Value = True
      Case g_strTextLabelFigure3
        .optTextLabelFigure3a.Value = True
      Case g_strTextLabelFigure4
        .optTextLabelFigure4a.Value = True
      Case Else
        .optTextLabelFigure5a.Value = True
    End Select
    Select Case strTLTa
      Case g_strTextLabelTable1
        .optTextLabelTable1a.Value = True
      Case g_strTextLabelTable2
        .optTextLabelTable2a.Value = True
      Case g_strTextLabelTable3
        .optTextLabelTable3a.Value = True
      Case g_strTextLabelTable4
        .optTextLabelTable4a.Value = True
      Case Else
        .optTextLabelTable5a.Value = True
    End Select
    .txtTextLabelFigureA.Text = strTLFa
    .txtTextLabelTableA.Text = strTLTa
  End With
Dim strSACFa As Variant
Dim strSACTa As Variant
  Call DefineWordVariable(True, wv_SymbolAfterCaptionFa, g_strDefaultSymbolAfterCaptionFa, strSACFa)
  Call DefineWordVariable(True, wv_SymbolAfterCaptionTa, g_strDefaultSymbolAfterCaptionTa, strSACTa)
  With frmBwtOptionDialog
    Select Case strSACFa
      Case g_strDefaultSymbolAfterCaptionFa
        .optSymbolAfterCaptionF1a.Value = True
      Case g_strSymbolAfterCaptionF2
        .optSymbolAfterCaptionF2a.Value = True
      Case g_strSymbolAfterCaptionF3
        .optSymbolAfterCaptionF3a.Value = True
      Case Else
        .optSymbolAfterCaptionF4a.Value = True
    End Select
    .txtSymbolAfterCaptionFa.Text = strSACFa
  End With
  With frmBwtOptionDialog
    Select Case strSACTa
      Case g_strDefaultSymbolAfterCaptionTa
        .optSymbolAfterCaptionT1a.Value = True
      Case g_strSymbolAfterCaptionT2
        .optSymbolAfterCaptionT2a.Value = True
      Case g_strSymbolAfterCaptionT3
        .optSymbolAfterCaptionT3a.Value = True
      Case Else
        .optSymbolAfterCaptionT4a.Value = True
    End Select
    .txtSymbolAfterCaptionTa.Text = strSACTa
  End With
Dim bCaptionSeparatorA As Variant
  Call DefineWordVariable(True, wv_CaptionSeparatorA, g_bDefaultCaptionSeparatorA, bCaptionSeparatorA)
  With frmBwtOptionDialog
    Select Case bCaptionSeparatorA
      Case g_bCaptionSeparator1
        .optCaptionSeparator1a.Value = True
      Case g_bCaptionSeparator2
        .optCaptionSeparator2a.Value = True
      Case Else
        .optCaptionSeparator1a.Value = True
    End Select
  End With
  If frmBwtOptionDialog.chkUseListnumH1.Value Then
    frmBwtOptionDialog.FrameProcessAppendices.Caption = "Обрабатывать заголовки, оформленные в режиме ""LISTNUM"""
  Else
    frmBwtOptionDialog.FrameProcessAppendices.Caption = "Обрабатывать заголовки, оформленные в режиме ""без LISTNUM"""
  End If
  With frmBwtOptionDialog
    .optStyleFileVarNoListnum.Enabled = fncFunctions
    .MultiPageOption.pages(2).visible = fncFunctions
    .frameNumberingHa.visible = fncFunctions
    .frameNumberingAHa.visible = fncFunctions
    .cmdProcessNumberingH.visible = fncFunctions
    .frameSmartShiftRuleA.visible = fncFunctions
    .chkUseListnumL1.Enabled = fncFunctions
    .chkUseListnumH1.Enabled = fncFunctions
    .chkDirectFormatting.Enabled = fncFunctions
    .chkAltApps.Enabled = fncFunctions
  End With
  frmBwtOptionDialog.Show vbModeless
End Sub
Public Sub DefineWordVariable( _
        blnRead As Boolean, _
        strVariableName As String, _
        varDefaultValue As Variant, _
        varValue As Variant)
  If VariableNotExists(strVariableName) Then
    ActiveDocument.Variables.Add Name:=strVariableName, Value:=varDefaultValue
  End If
  If blnRead Then
    varValue = ActiveDocument.Variables.Item(strVariableName).Value
  Else
    ActiveDocument.Variables.Item(strVariableName).Value = varValue
  End If
End Sub
Sub MemoryStampDataDialogTab(blnRead As Boolean, varMultiPageIndex)
  Static V1
  If IsEmpty(V1) Then V1 = 0
  If blnRead Then
    varMultiPageIndex = V1
  Else
    V1 = varMultiPageIndex
  End If
End Sub
Sub MemoryOptionDialogTab(blnRead As Boolean, varMultiPageIndex)
  Static V1
  If IsEmpty(V1) Then V1 = 0
  If blnRead Then
    varMultiPageIndex = V1
  Else
    V1 = varMultiPageIndex
  End If
End Sub
Sub MemoryInsertFieldDialogOptions(blnRead As Boolean, varMultiPageIndex, varAltTOC, varTOCLevels, varCustomField)
  Static V1, V2, V3, V4
  If IsEmpty(V1) Then V1 = 0
  If IsEmpty(V2) Then V2 = 0
  If IsEmpty(V3) Then V3 = 4
  If IsEmpty(V4) Then V4 = ""
  If blnRead Then
    varMultiPageIndex = V1
    varAltTOC = V2
    varTOCLevels = V3
    varCustomField = V4
  Else
    V1 = varMultiPageIndex
    V2 = varAltTOC
    V3 = varTOCLevels
    V4 = varCustomField
  End If
End Sub
Function MemoryOptionDialogXY( _
          blnRead As Boolean, _
          ByRef varFormLeftPosition, _
          ByRef varFormTopPosition) As Boolean
Static V1, V2
    MemoryOptionDialogXY = True
    If blnRead Then
        If IsEmpty(V1) Then MemoryOptionDialogXY = False Else varFormLeftPosition = V1
        If IsEmpty(V2) Then MemoryOptionDialogXY = False Else varFormTopPosition = V2
    Else
        If IsEmpty(varFormLeftPosition) Then MemoryOptionDialogXY = False Else V1 = varFormLeftPosition
        If IsEmpty(varFormTopPosition) Then MemoryOptionDialogXY = False Else V2 = varFormTopPosition
    End If
End Function
