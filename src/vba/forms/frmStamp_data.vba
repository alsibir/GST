Attribute VB_Name = "frmStamp_data"
Attribute VB_Base = "0{BC8FDE32-EBA1-44D6-ADB3-0EBD022AF269}{98F37FCC-6250-424B-8414-A7E6613ABA9E}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Заполнение реквизитов основной надписи и проектного документа.
' Вход — Значения полей формы, свойства активного документа, данные для импорта или выбранное
'   факсимиле.
' Обработка — Связывает команды формы с процедурами чтения и записи свойств, импорта реквизитов из
'   Word и экспорта в CSV.
' Выход — Обновлённые свойства документа, вставленное факсимиле или файл экспорта по выбранной
'   команде.
Option Explicit
Private WithEvents oApp As Application
Attribute oApp.VB_VarHelpID = -1
Private Sub cmdApply_Click()
  Call CustomProperties_CDP
  Call CreateDocPropertiesFacsimile
  Call CreateDocPropertiesProjectDoc
  Call UpdateDocpropertyFields
  Call ReopenHeaderFooterDialog
End Sub
Private Sub cmdDoc1_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc1""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc10_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc10""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc11_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc11""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc12_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc12""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc13_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc13""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc14_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc14""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc15_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc15""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc16_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc16""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc2_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc2""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc3_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc3""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc4_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc4""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc5_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc5""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc6_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc6""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc7_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc7""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc8_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc8""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDoc9_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Doc9""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdEraseCDP_Click()
  Call EraseCDP
  Unload Me
  Call ReopenHeaderFooterDialog
  Call InvokeStampDataDialog
End Sub
Private Sub cmdExportCDPToCSV_Click()
  Call ExportCustomDocumentPropertiesToCSV
End Sub
Private Sub cmdFont10_Click()
  Selection.Font.Size = 10
  Selection.Font.Spacing = 0
End Sub
Private Sub cmdFont9_Click()
  Selection.Font.Size = 9
  Selection.Font.Spacing = -1.1
End Sub
Private Sub cmdImportCDPWord_Click()
  Call ImportCustomDocumentProperties
  Unload Me
  Call InvokeStampDataDialog
End Sub
Private Sub cmdInsertFacsimile1_Click()
  Call InsertFacsimile(Me.txtFacsimile1)
End Sub
Private Sub cmdInsertFacsimile2_Click()
  Call InsertFacsimile(Me.txtFacsimile2)
End Sub
Private Sub cmdInsertFacsimile3_Click()
  Call InsertFacsimile(Me.txtFacsimile3)
End Sub
Private Sub cmdInsertFacsimile4_Click()
  Call InsertFacsimile(Me.txtFacsimile4)
End Sub
Private Sub cmdInsertFacsimile5_Click()
  Call InsertFacsimile(Me.txtFacsimile5)
End Sub
Private Sub cmdInsertFacsimile6_Click()
  Call InsertFacsimile(Me.txtFacsimile6)
End Sub
Private Sub cmdInsertFacsimile7_Click()
  Call InsertFacsimile(Me.txtFacsimile7)
End Sub
Private Sub cmdInsertFacsimile8_Click()
  Call InsertFacsimile(Me.txtFacsimile8)
End Sub
Private Sub cmdInsertFacsimile9_Click()
  Call InsertFacsimile(Me.txtFacsimile9)
End Sub
Private Sub cmdInsertFacsimile10_Click()
  Call InsertFacsimile(Me.txtFacsimile10)
End Sub
Private Sub cmdInsertFacsimile11_Click()
  Call InsertFacsimile(Me.txtFacsimile11)
End Sub
Private Sub cmdInsertFacsimile12_Click()
  Call InsertFacsimile(Me.txtFacsimile12)
End Sub
Private Sub cmdInv_1Data_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""dp_InvNo1Data"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdInvNoDubl_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_DupInvNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdInvNoDublData_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""dp_DupInvNoData"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdNumberOfPages1_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""NumberOfPages1""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdNumberOfPages2_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""NumberOfPages2""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdNumberOfPages3_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""NumberOfPages3""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdNumberOfPages4_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""NumberOfPages4""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdNumberOfPages5_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""NumberOfPages5""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdInitialUse_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_InitialUse"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc1_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc1"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc10_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc10"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc11_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc11"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc12_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc12"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc2_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc2"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc3_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc3"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc4_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc4"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc5_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc5"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc6_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc6"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc7_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc7"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc8_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc8"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProjectDoc9_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""ProjectDoc9"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdReplaceDocpropertyFields_Click()
  Call ReplaceDocpropertyFields
  Call ReopenStampDataDialog
End Sub
Private Sub cmdSheetChange_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_SheetChange"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdAccountNo_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_AccountNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdSection1_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Section1""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdSection2_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Section2""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdSection3_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Section3""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdSection4_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Section4""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdSection5_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Section5""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdSetFirstPageNumberProperty_Click()
  Me.PageCountBefore.Text = Selection.Information(wdActiveEndAdjustedPageNumber)
End Sub
Private Sub cmdSetFirstPageNumber_Click()
  With Selection.Sections(1).Headers(1).PageNumbers
    .NumberStyle = wdPageNumberStyleArabic
    .HeadingLevelForChapter = 0
    .IncludeChapterNumber = False
    .ChapterPageSeparator = wdSeparatorHyphen
    .RestartNumberingAtSection = True
    .StartingNumber = Me.PageCountBefore.Text
  End With
End Sub
Private Sub cmdSPDS_TOC1_Click()
  Call InsertBwtBuildingBlock("BWT_R21.1101_TOC_full")
End Sub
Private Sub cmdRefNo_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_RefNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdTOC1_Click()
  Call InsertBwtBuildingBlock("BWT_R21.1101_TOC1")
End Sub
Private Sub cmdTOC2_Click()
  Call InsertBwtBuildingBlock("BWT_R21.1101_TOC2")
End Sub
Private Sub cmdUpdateFields_Click()
  Call UpdateDocpropertyFields
End Sub
Private Sub cmdVzamInvNo_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_PreInvNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdWordFieldFromExcel_Click()
  Call WordFieldFromExcel
  Unload Me
  Call InvokeStampDataDialog
End Sub
Private Sub Family01_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_1_Designed"" ", PreserveFormatting:=False ' (!) Слово "Разраб."
  oApp.Activate
End Sub
Private Sub Family02_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_2_Verified"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family03_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_3_JobType"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family05_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_5_Inspector"" ", PreserveFormatting:=False ' (!) Слово "Н. контр."
  oApp.Activate
End Sub
Private Sub Family06_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_6_Approved"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub lblShifr_Click()
  Me.Shifr.Text = "АБВГ"
End Sub
Private Sub PageCountBefore_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_PageCountBeforeDoc"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Shifr_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_DocDesignation"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdCode_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_DocDesignation"" ", PreserveFormatting:=False
    Selection.TypeText Text:=" "
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_DocTypeCode"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdDecimal_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_DecimalNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Stady_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Stage"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub TomNumber_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_VolumeNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Inv_1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_InvNo1"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Inv_2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_InvNo2"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub mb_1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_MbNo1"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub mb_2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_MbNo2"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub mb_3_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_MbNo3"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub REM_1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_REM"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub SheetAcad_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_AcadSheetCount"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub NameDoc_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ObjectName"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub NameDocRP_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ObjectNameGenitive"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Adress_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ObjectAddress"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub DataRelease_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_IssueDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family0_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""#ГИП"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_1_LastName"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_2_LastName"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family3_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_3_LastName"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family5_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_5_LastName"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Family6_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_6_LastName"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Org_Ispolnitel_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Contractor"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Org_Zakazchik_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Customer"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Director_podryadchika_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ContractorHead"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub ComposerPost1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_СomposerPosition1"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub ComposerPost2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_СomposerPosition2"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub ComposerName1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_СomposerLastName1"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub ComposerName2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_СomposerLastName2"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub CheckerPost1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_CheckerPosition1"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub CheckerPost2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_CheckerPosition2"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub CheckerName1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_CheckerLastName1"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub CheckerName2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_CheckerLastName2"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Order_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_TaskOrderNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub OrderData_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_TaskOrderDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Kontrakt_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ContractNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub KontraktData_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ContractDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub SRO1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_SROCertificateNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub SRO_vipiska_data_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_SROCertificateDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub SRO_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_SRORegNumber"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN1_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N1""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN2_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N2""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN3_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N3""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN4_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N4""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN5_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N5""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN6_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N6""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN7_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N7""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN8_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N8""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN9_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N9""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN10_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N10""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN11_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N11""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN12_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N12""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN13_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N13""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN14_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N14""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN15_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N15""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdN16_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""N16""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH1_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H1""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH2_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H2""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH3_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H3""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH4_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H4""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH5_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H5""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH6_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H6""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH7_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H7""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH8_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H8""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH9_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H9""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH10_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H10""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH11_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H11""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH12_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H12""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH13_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H13""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH14_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H14""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH15_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H15""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdH16_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""H16""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp1_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop1""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp2_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop2""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp3_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop3""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp4_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop4""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp5_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop5""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp6_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop6""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp7_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop7""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp8_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop8""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp9_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop9""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp10_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop10""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp11_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop11""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp12_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop12""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp13_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop13""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub cmdProp14_Button_Click()
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""Prop14""", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
  Call MemoryStampDataDialog(False, Me.Left, Me.Top)
  Call MemoryStampDataDialogTab(False, Me.MultiPageStampData.Value)
End Sub
Private Sub Uved_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_NotificationNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Uved_data_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_NotificationDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub RazrFKGF_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_StatementNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub RazrFKGF_Data_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_StatementDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub VipiskaFKGF_Button_Click()
Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
    "DOCPROPERTY  ""dp_ExtractNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub VipiskaFKGF_Data_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ExtractDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub AktKontr_data_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_InspectionActDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub AktPriemki_data_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_AcceptanceActDate"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub System_XY_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_CoordSystem"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub System_Z_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_HeightSystem"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub DataSurvey_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_TopoSurveyPeriod"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub GPS_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_GNSSSerialNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Taheometer_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_TotalStationSerialNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Nivelir_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_LvelSerialNo"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Zastr_p_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_PlanFav_bAreaSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Zastr_f_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ActualFav_bAreaSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub neZastr_p_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_PlanFav_ubAreaSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub neZastr_f_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ActualFav_ubAreaSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub neZastr_p_Neblag_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_PlanUnf_ubAreaSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub neZastr_f_Neblag_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ActualUnf_ubAreaSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Aquatory_p_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_PlanFav_AqSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Aquatory_f_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ActualFav_AqSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Aquatory_p_Neblag_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_PlanUnf_AqSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub Aquatory_f_Neblag_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_ActualUnf_AqSurv"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub category_1_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Plan_bAreaCategory"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub category_2_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Actual_bAreaCategory"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub category_3_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Plan_ubAreaCategory"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub category_4_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Actual_ubAreaCategory"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub category_5_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Plan_AqCategory"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub category_6_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_Actual_AqCategory"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub VolumeDrillingPM_Button_Click()
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:= _
        "DOCPROPERTY  ""dp_VolumeDrillingPM"" ", PreserveFormatting:=False
  oApp.Activate
End Sub
Private Sub UserForm_Initialize()
  Set oApp = Application
End Sub
Private Sub OK_BUTTON_Click()
  Call CustomProperties_CDP
  Call CreateDocPropertiesFacsimile
  Call CreateDocPropertiesProjectDoc
  Call ReopenHeaderFooterDialog
  Unload Me
End Sub
Private Sub CANSEL_BUTTON_Click()
  Unload Me
End Sub
