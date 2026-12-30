Attribute VB_Name = "frmInsertFieldDialog"
Attribute VB_Base = "0{33A10A63-7875-432D-BF41-DC5E107BFC28}{BD25CDF1-D6E8-4FBF-955D-3373F054B8FC}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Вставка и проверка полей Word через диалог выбора поля.
' Вход — Положение курсора, тип поля и параметры, выбранные на форме.
' Обработка — Формирует команды вставки PAGE, PAGEREF, LISTNUM, SEQ и других полей. Отдельные
'   кнопки показывают код поля и координаты ячейки.
' Выход — В документе появляется выбранное поле либо на экране выводятся диагностические сведения.
Option Explicit
Private WithEvents oApp As Application
Attribute oApp.VB_VarHelpID = -1
Private Sub cmdCustomField_Click()
  Application.ScreenUpdating = False
  If KeyPressed(VK_CONTROL) Then
    If Selection.Range.End = Selection.Range.Start Then
      Selection.Extend
      Selection.Extend
      If Selection.Range.Fields.Count > 0 Then
        Selection.Fields(1).Delete
      End If
    End If
  End If
  Dim s As String
  s = Me.txtCustomField
  Call CreateWordField(s)
End Sub
Private Sub cmdMsgBoxCellCoordinates_Click()
  Call MsgBoxCellCoordinates
End Sub
Private Sub cmdMsgBoxFieldCode_Click()
  Call MsgBoxFieldCode
End Sub
Private Sub cmdPageMinusPageRef2_Click()
  Application.ScreenUpdating = False
  Dim s As String
  s = InputBox("Введите ""X"" (например, цифру) для закладки ""sX"", которая добавлена к знаку разрыва раздела в начале текущего раздела Word.")
  If s = "" Then
    Exit Sub
  End If
  s = "{ = { PAGE }-{ PAGEREF s" & s & " } }"
  Call CreateWordField(s)
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdUpdateBwtTOC_Click()
  Call UpdateBwtTOC
  Beep
End Sub
Private Sub lbCellCoordinates_Click()
  If Selection.Information(wdWithInTable) Then
    Me.txtCustomField = "строка " & Selection.Information(wdEndOfRangeRowNumber) _
      & ", столбец " & Selection.Information(wdEndOfRangeColumnNumber)
  Else
    Me.txtCustomField = "Таблица не выделена!"
  End If
End Sub
Private Sub lbReadField_Click()
  Call ReadField
End Sub
Private Sub lbReset_Click()
  Me.txtCustomField = ""
  Call ReopenInsertFieldDialog
End Sub
Private Sub UserForm_Initialize()
  Set oApp = Application
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
Dim varMultiPageIndex
Dim varAltTOC
Dim varTOCLevels
  Call MemoryInsertFieldDialogXY(False, Me.Left, Me.Top)
  With Me
    If .optAltTOC1.Value Then
      varAltTOC = 0
    ElseIf .optAltTOC2.Value Then
      varAltTOC = 1
    End If
    If .optTOCLevels1.Value Then
      varTOCLevels = 0
    ElseIf .optTOCLevels2.Value Then
      varTOCLevels = 1
    ElseIf .optTOCLevels3.Value Then
      varTOCLevels = 2
    ElseIf .optTOCLevels4.Value Then
      varTOCLevels = 3
    ElseIf .optTOCLevels5.Value Then
      varTOCLevels = 4
    End If
  End With
  Call MemoryInsertFieldDialogOptions(False, Me.MultiPageInsertField.Value, varAltTOC, varTOCLevels, Me.txtCustomField.Value)
End Sub
Private Sub cmdAppendixCount_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_appendices"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdBibliographyCount_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_sources"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdFigureCount1_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_figures_1"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdFigureCount2_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_figures_2"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdFigureCountTotal_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_figures_Total"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdLISTNUM_AppendicesL1S0_Click()
  Call InsertAltHideSEQ("LISTNUM  BWT_Appendices \l 1 \s 0", "LISTNUM  BWT_AltAppendices \l 1 \s 0", True)
End Sub
Private Sub cmdLISTNUM_Appendices_Click()
  Call DefineStylesP
  Selection.Style = ActiveDocument.Styles(g_strStyleHNoNum5)
  Call InsertField("LISTNUM  BWT_Appendices \l 1")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdLISTNUM_DigitApps_Click()
Dim R As Range
  Call DefineStylesP
  Selection.Style = ActiveDocument.Styles(g_strStyleHNoNum5)
  Call InsertField("LISTNUM  BWT_DigitApps \l 1")
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  Call InsertField("LISTNUM  BWT_Appendices \l 1 \s 0")
  Selection.TypeText Text:=VBA.Chr(11)
  R.Select
  Selection.Characters(1).Select
  Selection.Style = ActiveDocument.Styles(g_strCharacterStyleHideForList)
  Selection.EndOf Unit:=wdParagraph
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPagePlusPageCountBeforeDoc_Click()
  If Selection.Range.Start = Selection.Range.End Then
    Selection.Collapse
  Else
    Selection.Delete
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="="
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGE"
  Selection.MoveRight Unit:=wdCharacter, Count:=2
  Selection.TypeText Text:="+"
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="DOCPROPERTY  """
  Selection.TypeText Text:="dp_PageCountBeforeDoc"
  Selection.TypeText Text:=""""
  Selection.Fields.Update
  With Selection
    If ActiveWindow.View.ShowFieldCodes = True Then
      .MoveRight Unit:=wdCharacter, Count:=4
    Else
      .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      .MoveRight Unit:=wdCharacter, Count:=1
    End If
  End With
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPageMinusOne_Click()
  Selection.Collapse
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="=-2"
  Selection.MoveLeft Unit:=wdCharacter, Count:=2
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGE"
  Selection.Fields.Update
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.MoveRight Unit:=wdCharacter, Count:=1
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPageMinusX_Click()
Dim s As String
  s = InputBox("Введите число, которое надо вычесть из номера страницы.")
  If s = "" Then
    Exit Sub
  End If
  If Selection.Range.Start = Selection.Range.End Then
    Selection.Collapse
  Else
    Selection.Delete
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="=-"
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGE"
  Selection.MoveRight Unit:=wdCharacter, Count:=3
  Selection.TypeText Text:=s
  Selection.Fields.Update
  With Selection
    If ActiveWindow.View.ShowFieldCodes = True Then
      .MoveRight Unit:=wdCharacter, Count:=2
    Else
      .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      .MoveRight Unit:=wdCharacter, Count:=1
    End If
  End With
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPagePlusX_Click()
Dim s As String
  s = InputBox("Введите число, которое надо прибавить к номеру страницы.")
  If s = "" Then
    Exit Sub
  End If
  If Selection.Range.Start = Selection.Range.End Then
    Selection.Collapse
  Else
    Selection.Delete
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="=+"
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGE"
  Selection.MoveRight Unit:=wdCharacter, Count:=3
  Selection.TypeText Text:=s
  Selection.Fields.Update
  With Selection
    If ActiveWindow.View.ShowFieldCodes = True Then
      .MoveRight Unit:=wdCharacter, Count:=2
    Else
      .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      .MoveRight Unit:=wdCharacter, Count:=1
    End If
  End With
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPageRef_Click()
Dim s As String
  s = InputBox("Введите имя закладки, на которую надо вставить перекрестную ссылку на номер страницы.")
  If s = "" Then
    Exit Sub
  End If
  Selection.Delete
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGEREF " & s
  Selection.Fields.Update
  Selection.MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
  Selection.MoveRight Unit:=wdCharacter, Count:=1
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPageS1_Click()
  If Selection.Range.Start = Selection.Range.End Then
    Selection.Collapse
  Else
    Selection.Delete
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="="
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGE"
  Selection.MoveRight Unit:=wdCharacter, Count:=2
  Selection.TypeText Text:="+"
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGEREF s1"
  Selection.Fields.Update
End Sub
Private Sub cmdPageS1S2_Click()
  If Selection.Range.Start = Selection.Range.End Then
    Selection.Collapse
  Else
    Selection.Delete
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="="
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGE"
  Selection.MoveRight Unit:=wdCharacter, Count:=2
  Selection.TypeText Text:="+"
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGEREF s1"
  Selection.MoveRight Unit:=wdCharacter, Count:=2
  Selection.TypeText Text:="+"
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="PAGEREF s2"
  Selection.Fields.Update
End Sub
Private Sub cmdReportRVAbstactString_Click()
  Call TypeReportAbstactString("RV")
  oApp.Activate
End Sub
Private Sub cmdReportAbstactString_Click()
  Call TypeReportAbstactString("7.32")
  oApp.Activate
End Sub
Private Sub cmdSEQ_FTE_r0_Click()
  Call InsertAltHideSEQ("SEQ BWT_Figure \* ARABIC \r 0", "SEQ BWT_Alt_Figure \* ARABIC \r 0")
  Call InsertAltHideSEQ("SEQ BWT_Table \* ARABIC \r 0", "SEQ BWT_Alt_Table \* ARABIC \r 0")
  Call InsertAltHideSEQ("SEQ BWT_Equation \* ARABIC \r 0", "SEQ BWT_Alt_Equation \* ARABIC \r 0", True)
End Sub
Private Sub InsertHideSEQ(s1 As String, s2 As String, Optional blnUnloadMe As Boolean)
  If Me.optAltTOC1.Value Then
    Call DeleteInsertField(s1)
  ElseIf Me.optAltTOC2.Value Then
    Call DeleteInsertField(s2)
  End If
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Characters(1).Select
  Selection.Style = ActiveDocument.Styles(g_strCharacterStyleHideForList)
  Selection.MoveRight Unit:=wdCharacter, Count:=1
  If blnUnloadMe Then
    If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
      Unload Me
    Else
      oApp.Activate
    End If
  End If
End Sub
Private Sub InsertAltHideSEQ(s1 As String, s2 As String, Optional blnUnloadMe As Boolean)
  If KeyPressed(VK_MENU) = False Then
    Call DeleteInsertField(s1)
  ElseIf KeyPressed(VK_MENU) = True Then
    Call DeleteInsertField(s2)
  End If
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Characters(1).Select
  Selection.Style = ActiveDocument.Styles(g_strCharacterStyleHideForList)
  Selection.MoveRight Unit:=wdCharacter, Count:=1
  If blnUnloadMe Then
    If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
      Unload Me
    Else
      oApp.Activate
    End If
  End If
End Sub
Private Sub InsertAltField(s1 As String, s2 As String, s3 As String, Optional blnUnloadMe As Boolean)
  If Me.optAltTOC1.Value Then
    Call DeleteInsertField(s1)
  ElseIf Me.optAltTOC2.Value Then
    Call DeleteInsertField(s2)
  ElseIf Me.optAltTOC3.Value Then
    Call DeleteInsertField(s3)
  End If
  If blnUnloadMe Then
    If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
      Unload Me
    Else
      oApp.Activate
    End If
  End If
End Sub
Private Sub cmdSPDS_TOC1_Click()
  Call InsertBwtBuildingBlock("BWT_R21.1101_TOC_full")
End Sub
Private Sub cmdTableCount1_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_tables_1"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTableCount2_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_tables_2"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTableCountTotal_Click()
  Call InsertField("DOCPROPERTY  ""Number_of_tables_Total"" ")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdUpdateFields_Click()
  Call UpdateDocpropertyFields
End Sub
Private Sub cmdUpdateProperties_Click()
  Call OpenCloseRefDialog
End Sub
Private Sub cmdApply_Click()
  Call OpenCloseRefDialog
  Call UpdateDocpropertyFields
End Sub
Private Sub cmdTOC5_ESKD1_Click()
  Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC5_ESKD2_Click()
  Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh3;3;hh4;4;hh5;5;hh6;1;bwt_HNoNum5;1;bwt_HNoNum6;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC5_ESPD_Click()
  Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1;bwt_H_ALT_1;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC5_U_Click()
  Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;bwt_HNoNum1;1;bwt_HNoNum2;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC_A6_Click()
  Call DeleteInsertField("TOC \h \z \t ""h6;1;h7;2;h8;3;h9;4;h10;5;bwt_HNoNum5;1;bwt_HNoNum6;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC_A7_Click()
  Call DeleteInsertField("TOC \h \z \t ""h7;1;h8;2;h9;3;h10;4;bwt_HNoNum5;1;bwt_HNoNum6;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC3_ESKD1_Click()
  Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC3_ESKD2_Click()
  Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh6;1;bwt_HNoNum5;1;bwt_HNoNum6;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC3_ESPD_Click()
  Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1;bwt_H_ALT_1;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC3_U_Click()
  Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;bwt_HNoNum1;1;bwt_HNoNum2;1""")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC_bwt_Caption_F1_Click()
  Call InsertAltField( _
    "TOC \h \z \t ""bwt_Caption_F1"" \c", _
    "TOC \h \z \t ""bwt_Alt_Cap_F1"" \c", _
    "TOC \h \z \t ""bwt_Caption_F1;1;bwt_Alt_Cap_F1;1"" \c", _
    True)
End Sub
Private Sub cmdTOC_BWT_Figure_Click()
  Call InsertAltField( _
    "TOC \h \z \c ""BWT_Figure""", _
    "TOC \h \z \c ""BWT_Alt_Figure""", _
    "нет возможности", _
    True)
End Sub
Private Sub cmdTOC_BWT_Appendic_Figure_Click()
  Call InsertAltField( _
    "TOC \h \z \c ""BWT_Appendix_Figure""", _
    "TOC \h \z \c ""BWT_Alt_Appendix_Figure""", _
    "нет возможности", _
    True)
End Sub
Private Sub cmdTOC_bwt_Caption_T1_Click()
  Call InsertAltField( _
    "TOC \h \z \t ""bwt_Caption_T0;1;bwt_Caption_T1;1;bwt_Caption_T5;1""", _
    "TOC \h \z \t ""bwt_Alt_Cap_T0;1;bwt_Alt_Cap_T1;1;bwt_Alt_Cap_T5;1""", _
    "TOC \h \z \t ""bwt_Caption_T0;1;bwt_Caption_T1;1;bwt_Caption_T5;1;bwt_Alt_Cap_T0;1;bwt_Alt_Cap_T1;1;bwt_Alt_Cap_T5;1""", _
    True)
End Sub
Private Sub cmdTOC_BWT_Table_Click()
  Call InsertAltField( _
    "TOC \h \z \c ""BWT_Table""", _
    "TOC \h \z \c ""BWT_Alt_Table""", _
    "нет возможности", _
    True)
End Sub
Private Sub cmdTOC_BWT_Appendic_Table_Click()
  Call InsertAltField( _
    "TOC \h \z \c ""BWT_Appendix_Table""", _
    "TOC \h \z \c ""BWT_Alt_Appendix_Table""", _
    "нет возможности", _
    True)
End Sub
Public Sub AddBookmark(s As String, oApp As Application)
  If s = "" Then
    Exit Sub
  End If
  If ActiveDocument.Bookmarks.Exists(s) Then
    ActiveDocument.Bookmarks(s).Delete
  End If
  Selection.Bookmarks.Add Range:=Selection.Range, Name:=s
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Public Sub InsertCrossReferenceBWT(s As String, oApp As Application)
  If s = "" Then
    Exit Sub
  End If
  Call InsertField("REF " & s & " \h  \* MERGEFORMAT")
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Characters(1).Select
  Selection.Font.Reset
  Selection.Range.HighlightColorIndex = wdNoHighlight
  Selection.MoveRight Unit:=wdCharacter, Count:=1
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdAddBookmarkAccNum_Click()
  Call AddBookmark("BWT_account_number", oApp)
End Sub
Private Sub cmdAddBookmarkDecNum_Click()
  Call AddBookmark("BWT_dec_number", oApp)
End Sub
Private Sub cmdAddBookmarkDecExp_Click()
  Call AddBookmark("BWT_dec_expanded", oApp)
End Sub
Private Sub cmdAddBookmarkYear_Click()
  Call AddBookmark("BWT_year", oApp)
End Sub
Private Sub cmdAddBookmarkDate_Click()
  Call AddBookmark("BWT_date", oApp)
End Sub
Private Sub cmdAddBookmarkX_Click()
Dim s As String
  s = InputBox("Введите имя закладки (которая будет добавлена к выделенному фрагменту).")
  Call AddBookmark(s, oApp)
End Sub
Private Sub cmdCrossRefAccNum_Click()
  Call InsertCrossReferenceBWT("BWT_account_number", oApp)
End Sub
Private Sub cmdCrossRefDecNum_Click()
  Call InsertCrossReferenceBWT("BWT_dec_number", oApp)
End Sub
Private Sub cmdCrossRefDecExp_Click()
  Call InsertCrossReferenceBWT("BWT_dec_expanded", oApp)
End Sub
Private Sub cmdCrossRefYear_Click()
  Call InsertCrossReferenceBWT("BWT_year", oApp)
End Sub
Private Sub cmdCrossRefDate_Click()
  Call InsertCrossReferenceBWT("BWT_date", oApp)
End Sub
Private Sub cmdCrossRefX_Click()
Dim s As String
  s = InputBox("Введите имя закладки (на которую будет вставлена ссылка).")
  Call InsertCrossReferenceBWT(s, oApp)
End Sub
Private Sub cmdLISTNUM_Appendix_Click()
  Call InsertAltHideSEQ("LISTNUM  BWT_Appendices \l 1", "LISTNUM  BWT_AltAppendices \l 1", True)
End Sub
Private Sub cmdLISTNUM_HeadingsL1S0_Click()
  Call InsertAltHideSEQ("LISTNUM  BWT_Headings \l 1 \s 0", "LISTNUM  BWT_AltHeadings \l 1 \s 0", True)
End Sub
Private Sub cmdNumpages_Click()
  Call DeleteInsertField("NUMPAGES")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdSectionPages_Click()
  Call DeleteInsertField("SECTIONPAGES")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdNumpagesMinusOne_Click()
  If Selection.Range.Start = Selection.Range.End Then
    Selection.Collapse
  Else
    Selection.Delete
  End If
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="=-1"
  Selection.MoveLeft Unit:=wdCharacter, Count:=2
  Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
  Selection.TypeText Text:="NUMPAGES"
  Selection.Fields.Update
  With Selection
    If ActiveWindow.View.ShowFieldCodes = True Then
      .MoveRight Unit:=wdCharacter, Count:=6
    Else
      .MoveRight Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      .MoveRight Unit:=wdCharacter, Count:=1
    End If
  End With
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPageMinusPageRef1_Click()
  Dim s As String
  s = InputBox("Введите имя закладки, которая добавлена к знаку разрыва раздела в начале текущего раздела Word.")
  If s = "" Then
    Exit Sub
  End If
  s = "{ = { PAGE }-{ PAGEREF " & s & " } }"
  Call CreateWordField(s)
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdPage_Click()
  Call DeleteInsertField("PAGE   \* MERGEFORMAT")
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC_ESKD_Click()
Dim x As Byte
  With Me
    If .optAltTOC1.Value Then
      x = 0
    ElseIf .optAltTOC2.Value Then
      x = 10
    ElseIf .optAltTOC3.Value Then
      x = 0
    End If
    If .optTOCLevels1.Value Then
      x = x + 1
    ElseIf .optTOCLevels2.Value Then
      x = x + 2
    ElseIf .optTOCLevels3.Value Then
      x = x + 3
    ElseIf .optTOCLevels4.Value Then
      x = x + 4
    ElseIf .optTOCLevels5.Value Then
      x = x + 5
    End If
  End With
  Select Case x
    Case 1
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h6;6;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 2
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h6;6;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 3
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h6;6;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 4
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h6;6;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 5
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;6;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 11
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh6;6;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 12
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh6;6;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 13
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh3;3;hh6;6;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 14
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh3;3;hh4;4;hh6;6;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 15
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh3;3;hh4;4;hh5;5;hh6;6;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
  End Select
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC_NoAppendices_Click()
Dim x As Byte
  With Me
    If .optAltTOC1.Value Then
      x = 0
    ElseIf .optAltTOC2.Value Then
      x = 10
    ElseIf .optAltTOC3.Value Then
      x = 0
    End If
    If .optTOCLevels1.Value Then
      x = x + 1
    ElseIf .optTOCLevels2.Value Then
      x = x + 2
    ElseIf .optTOCLevels3.Value Then
      x = x + 3
    ElseIf .optTOCLevels4.Value Then
      x = x + 4
    ElseIf .optTOCLevels5.Value Then
      x = x + 5
    End If
  End With
  Select Case x
    Case 1
      Call DeleteInsertField("TOC \h \z \t ""h1;1;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 2
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 3
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 4
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 5
      Call DeleteInsertField("TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 11
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 12
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 13
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh3;3;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 14
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh3;3;hh4;4;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 15
      Call DeleteInsertField("TOC \h \z \t ""hh1;1;hh2;2;hh3;3;hh4;4;hh5;5;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
  End Select
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
Private Sub cmdTOC_OnlyAppendices_Click()
Dim x As Byte
  With Me
    If .optAltTOC1.Value Then
      x = 0
    ElseIf .optAltTOC2.Value Then
      x = 10
    ElseIf .optAltTOC3.Value Then
      x = 0
    End If
    If .optTOCLevels1.Value Then
      x = x + 1
    ElseIf .optTOCLevels2.Value Then
      x = x + 2
    ElseIf .optTOCLevels3.Value Then
      x = x + 3
    ElseIf .optTOCLevels4.Value Then
      x = x + 4
    ElseIf .optTOCLevels5.Value Then
      x = x + 5
    End If
  End With
  Select Case x
    Case 1
      Call DeleteInsertField("TOC \h \z \t ""h6;6;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 2
      Call DeleteInsertField("TOC \h \z \t ""h6;6;h7;2;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 3
      Call DeleteInsertField("TOC \h \z \t ""h6;6;h7;2;h8;3;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 4
      Call DeleteInsertField("TOC \h \z \t ""h6;6;h7;2;h8;3;h9;4;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 5
      Call DeleteInsertField("TOC \h \z \t ""h6;6;h7;2;h8;3;h9;4;h10;5;bwt_HNoNum0;1;bwt_HNoNum1;1;bwt_HNoNum2;1""")
    Case 11
      Call DeleteInsertField("TOC \h \z \t ""hh6;6;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 12
      Call DeleteInsertField("TOC \h \z \t ""hh6;6;hh7;2;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 13
      Call DeleteInsertField("TOC \h \z \t ""hh6;6;hh7;2;hh8;3;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 14
      Call DeleteInsertField("TOC \h \z \t ""hh6;6;hh7;2;hh8;3;hh9;4;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
    Case 15
      Call DeleteInsertField("TOC \h \z \t ""hh6;6;hh7;2;hh8;3;hh9;4;hh10;5;bwt_Alt_HNN0;1;bwt_Alt_HNN1;1;bwt_Alt_HNN2;1""")
  End Select
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) Then
    Unload Me
  Else
    oApp.Activate
  End If
End Sub
