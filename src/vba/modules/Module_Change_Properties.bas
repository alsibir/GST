Attribute VB_Name = "Module_Change_Properties"
' Назначение — Хранение реквизитов документа в пользовательских свойствах Word.
' Вход — Имена и значения свойств, активный документ и источник реквизитов для выбранной операции.
' Обработка — Создаёт и обновляет свойства, сопоставляет прежние имена с новыми, заменяет ссылки
'   DOCPROPERTY и выполняет импорт или экспорт реквизитов.
' Выход — Свойства и поля документа приведены к выбранному набору имён и значений. При экспорте
'   создаётся CSV.
Option Private Module
Option Explicit
Public CurrentDoc As Document
Public g_Template As Template
Public g_sTemplateName As String
Public g_arrPropertiesOld() As String
Public g_arrPropertiesNew() As String
Public g_PropertiesCount As Integer
Public g_blnModal As Boolean
Sub DefinePropertiesNames()
  g_PropertiesCount = 80
  ReDim g_arrPropertiesOld(1 To g_PropertiesCount)
  ReDim g_arrPropertiesNew(1 To g_PropertiesCount)
  g_arrPropertiesOld(1) = "#Шифр объекта":          g_arrPropertiesNew(1) = "dp_DocDesignation"
  g_arrPropertiesOld(2) = "#Код вида документа":    g_arrPropertiesNew(2) = "dp_DocTypeCode"
  g_arrPropertiesOld(3) = "#Децимальный номер":     g_arrPropertiesNew(3) = "dp_DecimalNo"
  g_arrPropertiesOld(4) = "#Стадия":                g_arrPropertiesNew(4) = "dp_Stage"
  g_arrPropertiesOld(5) = "#Том №":                 g_arrPropertiesNew(5) = "dp_VolumeNo"
  g_arrPropertiesOld(6) = "#Инв. №1":               g_arrPropertiesNew(6) = "dp_InvNo1"
  g_arrPropertiesOld(7) = "#Инв. №2":               g_arrPropertiesNew(7) = "dp_InvNo2"
  g_arrPropertiesOld(8) = "#мб. №1":                g_arrPropertiesNew(8) = "dp_MbNo1"
  g_arrPropertiesOld(9) = "#мб. №2":                g_arrPropertiesNew(9) = "dp_MbNo2"
  g_arrPropertiesOld(10) = "#мб. №3":               g_arrPropertiesNew(10) = "dp_MbNo3"
  g_arrPropertiesOld(11) = "#РЭМ":                  g_arrPropertiesNew(11) = "dp_REM"
  g_arrPropertiesOld(12) = "#Кол-во листов Acad":   g_arrPropertiesNew(12) = "dp_AcadSheetCount"
  g_arrPropertiesOld(13) = "#Название объекта":     g_arrPropertiesNew(13) = "dp_ObjectName"
  g_arrPropertiesOld(14) = "#РП названия объекта":  g_arrPropertiesNew(14) = "dp_ObjectNameGenitive"
  g_arrPropertiesOld(15) = "#Адрес объекта":        g_arrPropertiesNew(15) = "dp_ObjectAddress"
  g_arrPropertiesOld(16) = "#Дата выпуска":         g_arrPropertiesNew(16) = "dp_IssueDate"
  g_arrPropertiesOld(17) = "#1 Разраб. ТЧ":         g_arrPropertiesNew(17) = "dp_1_LastName"
  g_arrPropertiesOld(18) = "#2 Проверил ФИО":       g_arrPropertiesNew(18) = "dp_2_LastName"
  g_arrPropertiesOld(19) = "#2 Проверил":           g_arrPropertiesNew(19) = "dp_2_Verified"
  g_arrPropertiesOld(20) = "#Дата1":                g_arrPropertiesNew(20) = "dp_2_SignDate"
  g_arrPropertiesOld(21) = "#3 Вид работы":         g_arrPropertiesNew(21) = "dp_3_JobType"
  g_arrPropertiesOld(22) = "#3 ФИО":                g_arrPropertiesNew(22) = "dp_3_LastName"
  g_arrPropertiesOld(23) = "#Дата2":                g_arrPropertiesNew(23) = "dp_3_SignDate"
  g_arrPropertiesOld(24) = "#5 Н.контр.":           g_arrPropertiesNew(24) = "dp_5_LastName"
  g_arrPropertiesOld(25) = "#Дата3":                g_arrPropertiesNew(25) = "dp_5_SignDate"
  g_arrPropertiesOld(26) = "#6 Утверждаю ФИО":      g_arrPropertiesNew(26) = "dp_6_LastName"
  g_arrPropertiesOld(27) = "#6 Утверждаю":          g_arrPropertiesNew(27) = "dp_6_Approved"
  g_arrPropertiesOld(28) = "#Дата4":                g_arrPropertiesNew(28) = "dp_6_SignDate"
  g_arrPropertiesOld(29) = "Число страниц перед ПЗ": g_arrPropertiesNew(29) = "dp_PageCountBeforeDoc"
  g_arrPropertiesOld(30) = "#Взам. инв. №":         g_arrPropertiesNew(30) = "dp_PreInvNo"
  g_arrPropertiesOld(31) = "#Инв. № дубл.":         g_arrPropertiesNew(31) = "dp_DupInvNo"
  g_arrPropertiesOld(32) = "#Справ. №":             g_arrPropertiesNew(32) = "dp_RefNo"
  g_arrPropertiesOld(33) = "#Перв. примен.":        g_arrPropertiesNew(33) = "dp_InitialUse"
  g_arrPropertiesOld(34) = "Уч. №":                 g_arrPropertiesNew(34) = "dp_AccountNo"
  g_arrPropertiesOld(35) = "#Заказчик":             g_arrPropertiesNew(35) = "dp_Customer"
  g_arrPropertiesOld(36) = "#Подрядчик":            g_arrPropertiesNew(36) = "dp_Contractor"
  g_arrPropertiesOld(37) = "#Директор подрядчика":  g_arrPropertiesNew(37) = "dp_ContractorHead"
  g_arrPropertiesOld(38) = "#Составил должность":   g_arrPropertiesNew(38) = "dp_СomposerPosition1"
  g_arrPropertiesOld(39) = "#Составил ФИО":         g_arrPropertiesNew(39) = "dp_СomposerLastName1"
  g_arrPropertiesOld(40) = "#Проверил должность":   g_arrPropertiesNew(40) = "dp_CheckerPosition1"
  g_arrPropertiesOld(41) = "#Проверил ФИО":         g_arrPropertiesNew(41) = "dp_CheckerLastName1"
  g_arrPropertiesOld(42) = "#Поручение №":            g_arrPropertiesNew(42) = "dp_TaskOrderNo"
  g_arrPropertiesOld(43) = "#Поручение дата":         g_arrPropertiesNew(43) = "dp_TaskOrderDate"
  g_arrPropertiesOld(44) = "#Контракт №":             g_arrPropertiesNew(44) = "dp_ContractNo"
  g_arrPropertiesOld(45) = "#Контракт дата":          g_arrPropertiesNew(45) = "dp_ContractDate"
  g_arrPropertiesOld(46) = "#Выписка СРО дата":       g_arrPropertiesNew(46) = "dp_SROCertificateDate"
  g_arrPropertiesOld(47) = "#Выписка СРО":            g_arrPropertiesNew(47) = "dp_SROCertificateNo"
  g_arrPropertiesOld(48) = "#СРО №":                  g_arrPropertiesNew(48) = "dp_SRORegNumber"
  g_arrPropertiesOld(49) = "#Уведомление №":          g_arrPropertiesNew(49) = "dp_NotificationNo"
  g_arrPropertiesOld(50) = "#Уведомление дата":       g_arrPropertiesNew(50) = "dp_NotificationDate"
  g_arrPropertiesOld(51) = "#Заявление в ФКГФ дата":  g_arrPropertiesNew(51) = "dp_StatementDate"
  g_arrPropertiesOld(52) = "#Заявление в ФКГФ":       g_arrPropertiesNew(52) = "dp_StatementNo"
  g_arrPropertiesOld(53) = "#Выписка из ФКГФ дата":   g_arrPropertiesNew(53) = "dp_ExtractDate"
  g_arrPropertiesOld(54) = "#Выписка из ФКГФ":        g_arrPropertiesNew(54) = "dp_ExtractNo"
  g_arrPropertiesOld(55) = "#Акт контроля дата":      g_arrPropertiesNew(55) = "dp_InspectionActDate"
  g_arrPropertiesOld(56) = "#Акт приемки дата":       g_arrPropertiesNew(56) = "dp_AcceptanceActDate"
  g_arrPropertiesOld(57) = "#Система_координат":           g_arrPropertiesNew(57) = "dp_CoordSystem"
  g_arrPropertiesOld(58) = "#Система высот":               g_arrPropertiesNew(58) = "dp_HeightSystem"
  g_arrPropertiesOld(59) = "#Съемка выполнена в":          g_arrPropertiesNew(59) = "dp_TopoSurveyPeriod"
  g_arrPropertiesOld(60) = "#GPS":                         g_arrPropertiesNew(60) = "dp_GNSSSerialNo"
  g_arrPropertiesOld(61) = "#Тахеометр":                   g_arrPropertiesNew(61) = "dp_TotalStationSerialNo"
  g_arrPropertiesOld(62) = "#Нивелир":                     g_arrPropertiesNew(62) = "dp_LvelSerialNo"
  g_arrPropertiesOld(63) = "#Застр. план":                 g_arrPropertiesNew(63) = "dp_PlanFav_bAreaSurv"
  g_arrPropertiesOld(64) = "#Застр. факт":                 g_arrPropertiesNew(64) = "dp_ActualFav_bAreaSurv"
  g_arrPropertiesOld(65) = "#Застр. неблаг. план":         g_arrPropertiesNew(65) = "dp_PlanUnf_bAreaSurv"
  g_arrPropertiesOld(66) = "#Застр. неблаг. факт":         g_arrPropertiesNew(66) = "dp_ActualUnf_bAreaSurv"
  g_arrPropertiesOld(67) = "#неЗастр. план":               g_arrPropertiesNew(67) = "dp_PlanFav_ubAreaSurv"
  g_arrPropertiesOld(68) = "#неЗастр. факт":               g_arrPropertiesNew(68) = "dp_ActualFav_ubAreaSurv"
  g_arrPropertiesOld(69) = "#неЗастр. неблаг. план":       g_arrPropertiesNew(69) = "dp_PlanUnf_ubAreaSurv"
  g_arrPropertiesOld(70) = "#неЗастр. неблаг. факт":       g_arrPropertiesNew(70) = "dp_ActualUnf_ubAreaSurv"
  g_arrPropertiesOld(71) = "#Акватория план":              g_arrPropertiesNew(71) = "dp_PlanFav_AqSurv"
  g_arrPropertiesOld(72) = "#Акватория факт":              g_arrPropertiesNew(72) = "dp_ActualFav_AqSurv"
  g_arrPropertiesOld(73) = "#Акватория неблаг. план":      g_arrPropertiesNew(73) = "dp_PlanUnf_AqSurv"
  g_arrPropertiesOld(74) = "#Акватория неблаг. факт":      g_arrPropertiesNew(74) = "dp_ActualUnf_AqSurv"
  g_arrPropertiesOld(75) = "#Кат. сложности застр план":   g_arrPropertiesNew(75) = "dp_Plan_bAreaCategory"
  g_arrPropertiesOld(76) = "#Кат. сложности застр факт":   g_arrPropertiesNew(76) = "dp_Actual_bAreaCategory"
  g_arrPropertiesOld(77) = "#Кат. сложности незастр план": g_arrPropertiesNew(77) = "dp_Plan_ubAreaCategory"
  g_arrPropertiesOld(78) = "#Кат. сложности незастр факт": g_arrPropertiesNew(78) = "dp_Actual_ubAreaCategory"
  g_arrPropertiesOld(79) = "#Кат. сложности аква план":    g_arrPropertiesNew(79) = "dp_Plan_AqCategory"
  g_arrPropertiesOld(80) = "#Кат. сложности аква факт":    g_arrPropertiesNew(80) = "dp_Actual_AqCategory"
End Sub
Function fncGetNewDocpropertyName(sFieldCodeText As String)
  Dim i As Integer
  For i = 1 To g_PropertiesCount
    If sFieldCodeText Like "*" & Replace(g_arrPropertiesOld(i), "#", "") & "*" Then
      fncGetNewDocpropertyName = g_arrPropertiesNew(i)
      fncGetNewDocpropertyName = " DOCPROPERTY  """ & g_arrPropertiesNew(i) & """ "
      Exit Function
    End If
  Next i
  fncGetNewDocpropertyName = ""
End Function
Public Sub ReplaceDocpropertyFields()
  Call DefinePropertiesNames
  Dim i As Integer
  For i = 1 To g_PropertiesCount
    Call ChangeOrCreateCustomProperties(g_arrPropertiesNew(i), fncGetDeleteProperty(ActiveDocument, g_arrPropertiesOld(i)), msoPropertyTypeString)
  Next i
  Dim sCodeText As String
  Dim rngStory As Word.Range
  Dim lngJunk As Long
  Dim oShp As Shape
  Dim F As Field
  lngJunk = ActiveDocument.Sections(1).Headers(1).Range.StoryType
  For Each rngStory In ActiveDocument.StoryRanges
    Do
      On Error Resume Next
      For Each F In rngStory.Fields
        If F.Type = wdFieldDocProperty Then
          sCodeText = fncGetNewDocpropertyName(F.Code.Text)
          If sCodeText <> "" Then
            F.Code.Text = sCodeText
            F.Update
          End If
        End If
      Next
      Select Case rngStory.StoryType
        Case 6, 7, 8, 9, 10, 11
          If rngStory.ShapeRange.Count > 0 Then
            For Each oShp In rngStory.ShapeRange
              If oShp.TextFrame.HasText Then
                For Each F In oShp.TextFrame.TextRange.Fields
                  If F.Type = wdFieldDocProperty Then
                    sCodeText = fncGetNewDocpropertyName(F.Code.Text)
                    If sCodeText <> "" Then
                      F.Code.Text = sCodeText
                      F.Update
                    End If
                  End If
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
End Sub
Sub SetTemplateFacsimile()
  g_sTemplateName = "Факсимиле"
Dim oTmp As Template
  For Each oTmp In Templates
    If VBA.Left(oTmp.Name, Len(g_sTemplateName)) = g_sTemplateName Then
      Set g_Template = oTmp
      Exit For
    End If
  Next oTmp
End Sub
Sub InvokeStampDataDialog(Optional blnCheckProperties As Boolean, Optional iTabNumber As Integer)
  If blnCheckProperties Then
    Set CurrentDoc = ActiveDocument
    If ExistDocumentProperties("dp_DocDesignation") Then
      Exit Sub
    End If
  End If
  If frmStamp_data.visible Then Unload frmStamp_data
  Call SetTemplateFacsimile
  If g_Template Is Nothing Then
    frmStamp_data.frameFacsimileNotFound.visible = True
  Else
    frmStamp_data.frameFacsimileNotFound.visible = False
  End If
  Set CurrentDoc = ActiveDocument
  Application.ScreenUpdating = False
  Dim varFormLeftPosition, varFormTopPosition
  If MemoryStampDataDialog(True, varFormLeftPosition, varFormTopPosition) Then
    With frmStamp_data
      .StartUpPosition = 0
      .Left = varFormLeftPosition
      .Top = varFormTopPosition
    End With
  End If
Dim varMultiPageIndex
  Call MemoryStampDataDialogTab(True, varMultiPageIndex)
  frmStamp_data.MultiPageStampData.Value = varMultiPageIndex
  If iTabNumber > 0 Then
    frmStamp_data.MultiPageStampData.Value = iTabNumber
  End If
  With frmStamp_data.category_1
    .AddItem "I"
    .AddItem "II"
    .AddItem "III"
    .AddItem "IV"
    .AddItem "V"
  End With
  With frmStamp_data.category_2
    .AddItem "I"
    .AddItem "II"
    .AddItem "III"
    .AddItem "IV"
    .AddItem "V"
  End With
  With frmStamp_data.category_3
    .AddItem "I"
    .AddItem "II"
    .AddItem "III"
    .AddItem "IV"
    .AddItem "V"
  End With
  With frmStamp_data.Stady
    .AddItem "И"
    .AddItem "П"
    .AddItem "Р"
  End With
  With frmStamp_data.Family0
    .AddItem "Артюгин"
    .AddItem "Малатин"
  End With
  With frmStamp_data.Taheometer
    .AddItem "Leica TCP 1205 зав." & VBA.Chr(160) & "№" & VBA.Chr(160) & "000000"
    .AddItem "Sokkia SET 530  зав." & VBA.Chr(160) & "№" & VBA.Chr(160) & "111111"
  End With
  With frmStamp_data.Nivelir
    .AddItem "Sokkia C-410 зав." & VBA.Chr(160) & "№" & VBA.Chr(160) & "500000"
    .AddItem "Trimble DiNi 03 зав." & VBA.Chr(160) & "№" & VBA.Chr(160) & "700000"
  End With
  With frmStamp_data.GPS
    .AddItem "Javad"
    .AddItem "Trimble"
  End With
  With frmStamp_data.cbPage1
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage2
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage3
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage4
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage5
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage6
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage7
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage8
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage9
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage10
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage11
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbPage12
    .AddItem "ВЦ"
    .AddItem "ВП"
    .AddItem "НЦ"
    .AddItem "НП"
  End With
  With frmStamp_data.cbTopBottomMargin1
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin2
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin3
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin4
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin5
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin6
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin7
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin8
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin9
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin10
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin11
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  With frmStamp_data.cbTopBottomMargin12
    .AddItem "авто"
    .AddItem "мин"
    .AddItem "макс"
  End With
  Call ApplyProperties
  Call ApplyFacsimileDocProperties
  Call ApplyProjectDocDocProperties
  If blnCheckProperties Then
    g_blnModal = True
    frmStamp_data.Caption = "Ввод данных (В текущем документе отсутствуют свойства. Рекомендуется нажать ОК, чтобы создать их)."
    Beep
    frmStamp_data.Show
  Else
    g_blnModal = False
    frmStamp_data.Show vbModeless
  End If
  Application.ScreenUpdating = True
End Sub
Sub Change_and_Create_CDP(control As IRibbonControl)
  Set CurrentDoc = ActiveDocument
  Application.ScreenUpdating = False
  frmStamp_data.Show
  Application.Run "CustomProperties_CDP"
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  Unload frmStamp_data
  Application.StatusBar = "Работа макроса закончена"
  Application.ScreenUpdating = True
End Sub
Sub InsertFacsimile(sBlockName As String)
  If Selection.Information(wdWithInTable) Then
    With Selection.Tables(1)
      .Cell(2, 2).Select
      Selection.Collapse
      Call InsertBwtBuildingBlock(sBlockName)
    End With
  End If
End Sub
Public Function fncExistProperty(oDoc, sPropName As String) As Boolean
Dim oDocProp As DocumentProperty
  On Error Resume Next
  Set oDocProp = oDoc.CustomDocumentProperties(sPropName)
  If Err.Number > 0 Then
    fncExistProperty = False
  Else
    fncExistProperty = True
  End If
End Function
Function fncGetProperty(oDoc, sPropName As String, Optional vDefault) As Variant
  If fncExistProperty(oDoc, sPropName) Then
    fncGetProperty = oDoc.CustomDocumentProperties(sPropName).Value
  ElseIf Not IsMissing(vDefault) Then
    fncGetProperty = vDefault
  Else
    fncGetProperty = ""
  End If
End Function
Function fncGetDeleteProperty(oDoc, sPropName As String, Optional vDefault) As Variant
  If fncExistProperty(oDoc, sPropName) Then
    fncGetDeleteProperty = oDoc.CustomDocumentProperties(sPropName).Value
    oDoc.CustomDocumentProperties(sPropName).Delete
  ElseIf Not IsMissing(vDefault) Then
    fncGetDeleteProperty = vDefault
  Else
    fncGetDeleteProperty = ""
  End If
End Function
Public Function ExistDocumentProperties(NameProperty As String) As Boolean
On Error Resume Next
    Dim cstmDocProp As DocumentProperty
    Set cstmDocProp = CurrentDoc.CustomDocumentProperties(NameProperty)
If Err.Number > 0 Then
    ExistDocumentProperties = False
Else
    ExistDocumentProperties = True
End If
End Function
Sub ChangeOrCreateCustomProperties(propName As String, PropValue As String, PropType As MsoDocProperties)
Set CurrentDoc = ActiveDocument
    If ExistDocumentProperties(propName) Then
        CurrentDoc.CustomDocumentProperties(propName).Value = PropValue
    Else
        CurrentDoc.CustomDocumentProperties.Add _
        Name:=propName, Type:=PropType, _
        LinkToContent:=False, Value:=PropValue
    End If
End Sub
Sub CreateDocProperty(oDoc, sPropName As String, vPropValue As Variant, PropType As MsoDocProperties)
  If fncExistProperty(oDoc, sPropName) Then
    oDoc.CustomDocumentProperties(sPropName).Value = vPropValue
  Else
    On Error Resume Next
    oDoc.CustomDocumentProperties.Add _
      Name:=sPropName, _
      Type:=PropType, _
      LinkToContent:=False, _
      Value:=vPropValue
  End If
  If oDoc <> ActiveDocument Then
    oDoc.Save
  End If
End Sub
Private Sub ChangeDocumentProperties()
Set CurrentDoc = ActiveDocument
Load frmStamp_data
frmStamp_data.Show
Application.Run "CustomProperties_CDP"
    Unload frmStamp_data
    Application.ScreenUpdating = False
    ActiveDocument.PrintPreview
    ActiveDocument.ClosePrintPreview
    Application.ScreenUpdating = True
End Sub
Public Sub CustomProperties_CDP()
    Call ChangeOrCreateCustomProperties("dp_DocDesignation", frmStamp_data.Shifr.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_DocTypeCode", frmStamp_data.txtCode.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_DecimalNo", frmStamp_data.txtDecimal.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Stage", frmStamp_data.Stady.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_VolumeNo", frmStamp_data.TomNumber.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_InvNo1", frmStamp_data.Inv_1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_InvNo1Data", frmStamp_data.txtInv_1Data.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_InvNo2", frmStamp_data.Inv_2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_MbNo1", frmStamp_data.mb_1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_MbNo2", frmStamp_data.mb_2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_MbNo3", frmStamp_data.mb_3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_REM", frmStamp_data.REM_1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_AcadSheetCount", frmStamp_data.SheetAcad.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ObjectName", frmStamp_data.NameDoc.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ObjectNameGenitive", frmStamp_data.NameDocRP.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ObjectAddress", frmStamp_data.Adress.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_IssueDate", frmStamp_data.DataRelease.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_1_Designed", frmStamp_data.Family01.Value, msoPropertyTypeString)
    If frmStamp_data.Family1.Value = "" Then
      Call ChangeOrCreateCustomProperties("dp_1_LastName", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_1_SignDate", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_1_Sign", "", msoPropertyTypeString)
    ElseIf frmStamp_data.Family1.Value = "-" _
    Or frmStamp_data.Family1.Value = "–" Then ' (!) если вместо ФИО стоит дефис или тире, то дату и подпись записываем тире
      Call ChangeOrCreateCustomProperties("dp_1_LastName", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_1_SignDate", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_1_Sign", "–", msoPropertyTypeString)
    Else
      Call ChangeOrCreateCustomProperties("dp_1_LastName", frmStamp_data.Family1.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_1_SignDate", frmStamp_data.DataRelease.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_1_Sign", "", msoPropertyTypeString)
    End If
    Call ChangeOrCreateCustomProperties("dp_2_Verified", frmStamp_data.Family02.Value, msoPropertyTypeString)
    If frmStamp_data.Family2.Value = "" Then
      Call ChangeOrCreateCustomProperties("dp_2_LastName", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_2_SignDate", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_2_Sign", "", msoPropertyTypeString)
    ElseIf frmStamp_data.Family2.Value = "-" _
    Or frmStamp_data.Family2.Value = "–" Then ' (!) если вместо ФИО стоит дефис или тире, то дату и подпись записываем тире
      Call ChangeOrCreateCustomProperties("dp_2_LastName", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_2_SignDate", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_2_Sign", "–", msoPropertyTypeString)
    Else
      Call ChangeOrCreateCustomProperties("dp_2_LastName", frmStamp_data.Family2.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_2_SignDate", frmStamp_data.DataRelease.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_2_Sign", "", msoPropertyTypeString)
    End If
    Call ChangeOrCreateCustomProperties("dp_3_JobType", frmStamp_data.Family03.Value, msoPropertyTypeString)
    If frmStamp_data.Family3.Value = "" Then
      Call ChangeOrCreateCustomProperties("dp_3_LastName", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_3_SignDate", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_3_Sign", "", msoPropertyTypeString)
    ElseIf frmStamp_data.Family3.Value = "-" _
    Or frmStamp_data.Family3.Value = "–" Then
      Call ChangeOrCreateCustomProperties("dp_3_LastName", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_3_SignDate", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_3_Sign", "–", msoPropertyTypeString)
    Else
      Call ChangeOrCreateCustomProperties("dp_3_LastName", frmStamp_data.Family3.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_3_SignDate", frmStamp_data.DataRelease.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_3_Sign", "", msoPropertyTypeString)
    End If
    Call ChangeOrCreateCustomProperties("dp_5_Inspector", frmStamp_data.Family05.Value, msoPropertyTypeString)
    If frmStamp_data.Family5.Value = "" Then
      Call ChangeOrCreateCustomProperties("dp_5_LastName", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_5_SignDate", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_5_Sign", "", msoPropertyTypeString)
    ElseIf frmStamp_data.Family5.Value = "-" _
    Or frmStamp_data.Family5.Value = "–" Then
      Call ChangeOrCreateCustomProperties("dp_5_LastName", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_5_SignDate", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_5_Sign", "–", msoPropertyTypeString)
    Else
      Call ChangeOrCreateCustomProperties("dp_5_LastName", frmStamp_data.Family5.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_5_SignDate", frmStamp_data.DataRelease.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_5_Sign", "", msoPropertyTypeString)
    End If
    Call ChangeOrCreateCustomProperties("dp_6_Approved", frmStamp_data.Family06.Value, msoPropertyTypeString)
    If frmStamp_data.Family6.Value = "" Then
      Call ChangeOrCreateCustomProperties("dp_6_LastName", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_6_SignDate", "", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_6_Sign", "", msoPropertyTypeString)
    ElseIf frmStamp_data.Family6.Value = "-" _
    Or frmStamp_data.Family6.Value = "–" Then
      Call ChangeOrCreateCustomProperties("dp_6_LastName", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_6_SignDate", "–", msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_6_Sign", "–", msoPropertyTypeString)
    Else
      Call ChangeOrCreateCustomProperties("dp_6_LastName", frmStamp_data.Family6.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_6_SignDate", frmStamp_data.DataRelease.Value, msoPropertyTypeString)
      Call ChangeOrCreateCustomProperties("dp_6_Sign", "", msoPropertyTypeString)
    End If
    Call ChangeOrCreateCustomProperties("dp_PageCountBeforeDoc", frmStamp_data.PageCountBefore.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_PreInvNo", frmStamp_data.txtVzamInvNo.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_DupInvNo", frmStamp_data.txtInvNoDubl.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_DupInvNoData", frmStamp_data.txtInvNoDublData.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_RefNo", frmStamp_data.txtRefNo.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_InitialUse", frmStamp_data.txtInitialUse.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_AccountNo", frmStamp_data.txtAccountNo.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_SheetChange", frmStamp_data.txtSheetChange.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Customer", frmStamp_data.Org_Zakazchik.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Contractor", frmStamp_data.Org_Ispolnitel.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ContractorHead", frmStamp_data.Director_podryadchika.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_СomposerPosition1", frmStamp_data.ComposerPost1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_СomposerPosition2", frmStamp_data.ComposerPost2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_СomposerLastName1", frmStamp_data.ComposerName1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_СomposerLastName2", frmStamp_data.ComposerName2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_CheckerPosition1", frmStamp_data.CheckerPost1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_CheckerPosition2", frmStamp_data.CheckerPost2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_CheckerLastName1", frmStamp_data.CheckerName1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_CheckerLastName2", frmStamp_data.CheckerName2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_TaskOrderNo", frmStamp_data.Order.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_TaskOrderDate", frmStamp_data.OrderData.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ContractNo", frmStamp_data.Kontrakt.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ContractDate", frmStamp_data.KontraktData.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_SROCertificateNo", frmStamp_data.SRO1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_SROCertificateDate", frmStamp_data.SRO_vipiska_data.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_SRORegNumber", frmStamp_data.SRO.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_NotificationNo", frmStamp_data.Uved.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_NotificationDate", frmStamp_data.Uved_data.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_StatementNo", frmStamp_data.RazrFKGF.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_StatementDate", frmStamp_data.RazrFKGF_Data.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ExtractNo", frmStamp_data.VipiskaFKGF.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ExtractDate", frmStamp_data.VipiskaFKGF_Data.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_InspectionActDate", frmStamp_data.AktKontr_data.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_AcceptanceActDate", frmStamp_data.AktPriemki_data.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_CoordSystem", frmStamp_data.System_XY.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_HeightSystem", frmStamp_data.System_Z.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_TopoSurveyPeriod", frmStamp_data.DataSurvey.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_GNSSSerialNo", frmStamp_data.GPS.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_TotalStationSerialNo", frmStamp_data.Taheometer.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_LvelSerialNo", frmStamp_data.Nivelir.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_PlanFav_bAreaSurv", frmStamp_data.Zastr_p.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ActualFav_bAreaSurv", frmStamp_data.Zastr_f.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_PlanUnf_bAreaSurv", frmStamp_data.Zastr_p_Neblag.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ActualUnf_bAreaSurv", frmStamp_data.Zastr_f_Neblag.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_PlanFav_ubAreaSurv", frmStamp_data.neZastr_p.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ActualFav_ubAreaSurv", frmStamp_data.neZastr_f.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_PlanUnf_ubAreaSurv", frmStamp_data.neZastr_p_Neblag.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ActualUnf_ubAreaSurv", frmStamp_data.neZastr_f_Neblag.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_PlanFav_AqSurv", frmStamp_data.Aquatory_p.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ActualFav_AqSurv", frmStamp_data.Aquatory_f.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_PlanUnf_AqSurv", frmStamp_data.Aquatory_p_Neblag.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_ActualUnf_AqSurv", frmStamp_data.Aquatory_f_Neblag.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Plan_bAreaCategory", frmStamp_data.category_1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Actual_bAreaCategory", frmStamp_data.category_1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Plan_ubAreaCategory", frmStamp_data.category_2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Actual_ubAreaCategory", frmStamp_data.category_2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Plan_AqCategory", frmStamp_data.category_3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_Actual_AqCategory", frmStamp_data.category_3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("dp_VolumeDrillingPM", frmStamp_data.VolumeDrillingPM.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("NumberOfPages1", frmStamp_data.txtNumberOfPages1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("NumberOfPages2", frmStamp_data.txtNumberOfPages2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("NumberOfPages3", frmStamp_data.txtNumberOfPages3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("NumberOfPages4", frmStamp_data.txtNumberOfPages4.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("NumberOfPages5", frmStamp_data.txtNumberOfPages5.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Section1", frmStamp_data.txtSection1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Section2", frmStamp_data.txtSection2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Section3", frmStamp_data.txtSection3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Section4", frmStamp_data.txtSection4.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Section5", frmStamp_data.txtSection5.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N1", frmStamp_data.txtN1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N2", frmStamp_data.txtN2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N3", frmStamp_data.txtN3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N4", frmStamp_data.txtN4.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N5", frmStamp_data.txtN5.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N6", frmStamp_data.txtN6.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N7", frmStamp_data.txtN7.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N8", frmStamp_data.txtN8.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N9", frmStamp_data.txtN9.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N10", frmStamp_data.txtN10.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N11", frmStamp_data.txtN11.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N12", frmStamp_data.txtN12.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N13", frmStamp_data.txtN13.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N14", frmStamp_data.txtN14.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N15", frmStamp_data.txtN15.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("N16", frmStamp_data.txtN16.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc1", frmStamp_data.txtDoc1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc2", frmStamp_data.txtDoc2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc3", frmStamp_data.txtDoc3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc4", frmStamp_data.txtDoc4.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc5", frmStamp_data.txtDoc5.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc6", frmStamp_data.txtDoc6.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc7", frmStamp_data.txtDoc7.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc8", frmStamp_data.txtDoc8.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc9", frmStamp_data.txtDoc9.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc10", frmStamp_data.txtDoc10.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc11", frmStamp_data.txtDoc11.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc12", frmStamp_data.txtDoc12.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc13", frmStamp_data.txtDoc13.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc14", frmStamp_data.txtDoc14.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc15", frmStamp_data.txtDoc15.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Doc16", frmStamp_data.txtDoc16.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop1", frmStamp_data.txtProp1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop2", frmStamp_data.txtProp2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop3", frmStamp_data.txtProp3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop4", frmStamp_data.txtProp4.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop5", frmStamp_data.txtProp5.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop6", frmStamp_data.txtProp6.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop7", frmStamp_data.txtProp7.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop8", frmStamp_data.txtProp8.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop9", frmStamp_data.txtProp9.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop10", frmStamp_data.txtProp10.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop11", frmStamp_data.txtProp11.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop12", frmStamp_data.txtProp12.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop13", frmStamp_data.txtProp13.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Prop14", frmStamp_data.txtProp14.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment1", frmStamp_data.txtComment1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment2", frmStamp_data.txtComment2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment3", frmStamp_data.txtComment3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment4", frmStamp_data.txtComment4.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment5", frmStamp_data.txtComment5.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment6", frmStamp_data.txtComment6.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment7", frmStamp_data.txtComment7.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment8", frmStamp_data.txtComment8.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment9", frmStamp_data.txtComment9.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment10", frmStamp_data.txtComment10.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment11", frmStamp_data.txtComment11.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment12", frmStamp_data.txtComment12.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment13", frmStamp_data.txtComment13.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("Comment14", frmStamp_data.txtComment14.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H1", frmStamp_data.txtH1.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H2", frmStamp_data.txtH2.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H3", frmStamp_data.txtH3.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H4", frmStamp_data.txtH4.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H5", frmStamp_data.txtH5.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H6", frmStamp_data.txtH6.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H7", frmStamp_data.txtH7.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H8", frmStamp_data.txtH8.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H9", frmStamp_data.txtH9.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H10", frmStamp_data.txtH10.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H11", frmStamp_data.txtH11.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H12", frmStamp_data.txtH12.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H13", frmStamp_data.txtH13.Value, msoPropertyTypeString)
    Call ChangeOrCreateCustomProperties("H14", frmStamp_data.txtH14.Value, msoPropertyTypeString)
End Sub
Public Sub CreateDocPropertiesFacsimile()
Dim k As Integer
  With frmStamp_data
    If .opt0 Then
      k = 0
    ElseIf .opt1 Then
      k = 1
    ElseIf .opt2 Then
      k = 2
    ElseIf .opt3 Then
      k = 3
    ElseIf .opt4 Then
      k = 4
    ElseIf .opt5 Then
      k = 5
    ElseIf .opt6 Then
      k = 6
    ElseIf .opt7 Then
      k = 7
    ElseIf .opt8 Then
      k = 8
    ElseIf .opt9 Then
      k = 9
    ElseIf .opt10 Then
      k = 10
    ElseIf .opt11 Then
      k = 11
    ElseIf .opt12 Then
      k = 12
    End If
  End With
  Call CreateDocProperty(ActiveDocument, "FacsimileOption", k, msoPropertyTypeNumber)
  Call CreateDocProperty(ActiveDocument, "Facsimile1", frmStamp_data.txtProjectDoc1.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile2", frmStamp_data.txtFacsimile2.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile3", frmStamp_data.txtFacsimile3.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile4", frmStamp_data.txtFacsimile4.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile5", frmStamp_data.txtFacsimile5.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile6", frmStamp_data.txtFacsimile6.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile7", frmStamp_data.txtFacsimile7.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile8", frmStamp_data.txtFacsimile8.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile9", frmStamp_data.txtFacsimile9.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile10", frmStamp_data.txtFacsimile10.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile11", frmStamp_data.txtFacsimile11.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "Facsimile12", frmStamp_data.txtFacsimile12.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment1", frmStamp_data.txtFacsimileComment1.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment2", frmStamp_data.txtFacsimileComment2.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment3", frmStamp_data.txtFacsimileComment3.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment4", frmStamp_data.txtFacsimileComment4.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment5", frmStamp_data.txtFacsimileComment5.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment6", frmStamp_data.txtFacsimileComment6.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment7", frmStamp_data.txtFacsimileComment7.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment8", frmStamp_data.txtFacsimileComment8.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment9", frmStamp_data.txtFacsimileComment9.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment10", frmStamp_data.txtFacsimileComment10.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment11", frmStamp_data.txtFacsimileComment11.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "FacsimileComment12", frmStamp_data.txtFacsimileComment12.Value, msoPropertyTypeString)
End Sub
Public Sub CreateDocPropertiesProjectDoc()
Dim k As Integer
  With frmStamp_data
    If .optP0 Then
      k = 0
    ElseIf .optP1 Then
      k = 1
    ElseIf .optP2 Then
      k = 2
    ElseIf .optP3 Then
      k = 3
    ElseIf .optP4 Then
      k = 4
    ElseIf .optP5 Then
      k = 5
    ElseIf .optP6 Then
      k = 6
    ElseIf .optP7 Then
      k = 7
    ElseIf .optP8 Then
      k = 8
    ElseIf .optP9 Then
      k = 9
    ElseIf .optP10 Then
      k = 10
    ElseIf .optP11 Then
      k = 11
    ElseIf .optP12 Then
      k = 12
    End If
  End With
  Call CreateDocProperty(ActiveDocument, "ProjectDocOption", k, msoPropertyTypeNumber)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc1", frmStamp_data.txtProjectDoc1.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc2", frmStamp_data.txtProjectDoc2.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc3", frmStamp_data.txtProjectDoc3.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc4", frmStamp_data.txtProjectDoc4.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc5", frmStamp_data.txtProjectDoc5.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc6", frmStamp_data.txtProjectDoc6.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc7", frmStamp_data.txtProjectDoc7.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc8", frmStamp_data.txtProjectDoc8.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc9", frmStamp_data.txtProjectDoc9.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc10", frmStamp_data.txtProjectDoc10.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc11", frmStamp_data.txtProjectDoc11.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDoc12", frmStamp_data.txtProjectDoc12.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment1", frmStamp_data.txtProjectDocComment1.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment2", frmStamp_data.txtProjectDocComment2.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment3", frmStamp_data.txtProjectDocComment3.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment4", frmStamp_data.txtProjectDocComment4.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment5", frmStamp_data.txtProjectDocComment5.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment6", frmStamp_data.txtProjectDocComment6.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment7", frmStamp_data.txtProjectDocComment7.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment8", frmStamp_data.txtProjectDocComment8.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment9", frmStamp_data.txtProjectDocComment9.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment10", frmStamp_data.txtProjectDocComment10.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment11", frmStamp_data.txtProjectDocComment11.Value, msoPropertyTypeString)
  Call CreateDocProperty(ActiveDocument, "ProjectDocComment12", frmStamp_data.txtProjectDocComment12.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage1", frmStamp_data.cbPage1.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage2", frmStamp_data.cbPage2.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage3", frmStamp_data.cbPage3.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage4", frmStamp_data.cbPage4.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage5", frmStamp_data.cbPage5.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage6", frmStamp_data.cbPage6.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage7", frmStamp_data.cbPage7.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage8", frmStamp_data.cbPage8.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage9", frmStamp_data.cbPage9.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage10", frmStamp_data.cbPage10.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage11", frmStamp_data.cbPage11.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocPage12", frmStamp_data.cbPage12.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin1", frmStamp_data.cbTopBottomMargin1.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin2", frmStamp_data.cbTopBottomMargin2.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin3", frmStamp_data.cbTopBottomMargin3.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin4", frmStamp_data.cbTopBottomMargin4.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin5", frmStamp_data.cbTopBottomMargin5.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin6", frmStamp_data.cbTopBottomMargin6.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin7", frmStamp_data.cbTopBottomMargin7.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin8", frmStamp_data.cbTopBottomMargin8.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin9", frmStamp_data.cbTopBottomMargin9.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin10", frmStamp_data.cbTopBottomMargin10.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin11", frmStamp_data.cbTopBottomMargin11.Value, msoPropertyTypeString)
  Call ChangeOrCreateCustomProperties("ProjectDocTopBottomMargin12", frmStamp_data.cbTopBottomMargin12.Value, msoPropertyTypeString)
End Sub
Public Sub CreateDocPropertiesHeaderFooter(Optional blnError As Boolean)
  Dim k As Integer
  k = 999
  On Error Resume Next
  k = VBA.RTrim(VBA.Left(frmBwtHeaderFooterDialog.cbProjectDocNumber.Value, 2))
  On Error GoTo 0
  Select Case k
    Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12
      Call CreateDocProperty(ActiveDocument, "ProjectDocOption", k, msoPropertyTypeNumber)
      blnError = False
    Case Else
      MsgBox "В выпадающий список должно быть записано целое число от 0 до 12." _
      & vbCrLf & "Свойство ""ProjectDocOption"" (номер проекта документа) остается без изменений."
      Call ReopenHeaderFooterDialog
      blnError = True
      Exit Sub
  End Select
  Dim iLen As Integer
  iLen = Len(VBA.RTrim(frmBwtHeaderFooterDialog.cbProjectDocNumber.Value))
  Dim sValue As String
  Select Case k
    Case 1, 2, 3, 4, 5, 6, 7, 8, 9
      If iLen > 4 Then sValue = VBA.Trim(VBA.Right(frmBwtHeaderFooterDialog.cbProjectDocNumber.Value, iLen - 4))
    Case 10, 11, 12
      If iLen > 5 Then sValue = VBA.Trim(VBA.Right(frmBwtHeaderFooterDialog.cbProjectDocNumber.Value, iLen - 5))
  End Select
  If sValue <> "" Then
    Call CreateDocProperty(ActiveDocument, "ProjectDocComment" & k, sValue, msoPropertyTypeString)
  End If
End Sub
Sub WordFieldFromExcel()
    Static MyPath As String, MyFile As String
    Dim i As Long, str1 As String, str2 As String
    Dim xlApp As Object, xlBook As Object
    Dim dlgOpen As FileDialog
    Dim docSaved As Boolean
    Dim dataArray As Variant
    Dim LineFromFile As String
    Set xlApp = CreateObject("Excel.Application")
    xlApp.visible = True
    If ActiveDocument.Path = "" Then
        If MsgBox("Документ не сохранен. Хотите сохранить его?", vbYesNo) = vbYes Then
            ActiveDocument.Save
            docSaved = True
        Else
            docSaved = False
        End If
    Else
        MyPath = ActiveDocument.Path & "\"
    End If
    If docSaved Or MyPath <> "" Then
        Set dlgOpen = Application.FileDialog(msoFileDialogOpen)
        dlgOpen.Filters.Clear
        dlgOpen.Filters.Add "CSV Files", "*.csv"
        If MyFile <> "" Then
            dlgOpen.InitialFileName = MyFile
        ElseIf MyPath <> "" Then
            dlgOpen.InitialFileName = MyPath
        End If
        If dlgOpen.Show = -1 Then
            MyFile = dlgOpen.SelectedItems(1)
            MyPath = VBA.Left(MyFile, InStrRev(MyFile, "\"))
        Else
            MsgBox "Файл не выбран"
            Exit Sub
        End If
        Open MyFile For Input As #1
        Line Input #1, LineFromFile
        Do Until EOF(1)
            Line Input #1, LineFromFile
            Debug.Print "Прочитана строка из CSV файла: " & LineFromFile
            dataArray = Split(LineFromFile, ";")
            Debug.Print "Количество элементов в массиве dataArray: " & UBound(dataArray) + 1
            If UBound(dataArray) >= 1 Then
                str1 = dataArray(0)
                str2 = dataArray(1)
                On Error Resume Next
                ActiveDocument.CustomDocumentProperties(str1).Value = str2
                If Err.Number <> 0 Then
                    Debug.Print "Ошибка при импорте свойства: " & str1 & " = " & str2
                    ActiveDocument.CustomDocumentProperties.Add Name:=str1, LinkToContent:=False, Value:=str2, Type:=msoPropertyTypeString
                    Err.Clear
                End If
                On Error GoTo 0
            End If
        Loop
        Close #1
    End If
    xlApp.Quit
    Set xlApp = Nothing
    Set dlgOpen = Nothing
End Sub
Sub EraseCDP()
Dim s1 As String
Dim sNumberOfPages(5) As String
Dim sSection(5) As String
Dim sN(16) As String
Dim sDoc(16) As String
Dim i As Integer
Dim blnEraseAll As Boolean
Dim sMsgBox As String
Dim El
  If KeyPressed(VK_CONTROL) = True Then
    blnEraseAll = True
  End If
  On Error Resume Next
  If blnEraseAll = False Then
    s1 = CurrentDoc.CustomDocumentProperties("dp_PageCountBeforeDoc").Value
    For i = 1 To 5
      sNumberOfPages(i) = CurrentDoc.CustomDocumentProperties("NumberOfPages" & CStr(i)).Value
    Next i
    For i = 1 To 5
      sSection(i) = CurrentDoc.CustomDocumentProperties("Section" & CStr(i)).Value
    Next i
    For i = 1 To 16
      sN(i) = CurrentDoc.CustomDocumentProperties("N" & CStr(i)).Value
    Next i
    For i = 1 To 16
      sDoc(i) = CurrentDoc.CustomDocumentProperties("Doc" & CStr(i)).Value
    Next i
  End If
  If blnEraseAll = True Then
    sMsgBox = "Удалить все пользовательские свойства?"
  Else
    sMsgBox = "Удалить все пользовательские свойства, кроме тех, что на вкладках ""Содержание..."", и кроме свойства ""dp_PageCountBeforeDoc"" (число страниц перед ПЗ)?"
  End If
  Select Case MsgBox(sMsgBox, 33, "Удаление свойств документа")
    Case 1
      For Each El In ActiveDocument.CustomDocumentProperties
        El.Delete
      Next
    Case 2
  End Select
  If blnEraseAll = False Then
    Call ChangeOrCreateCustomProperties("dp_PageCountBeforeDoc", s1, msoPropertyTypeString)
    For i = 1 To 5
      Call ChangeOrCreateCustomProperties("NumberOfPages" & CStr(i), sNumberOfPages(i), msoPropertyTypeString)
    Next i
    For i = 1 To 5
      Call ChangeOrCreateCustomProperties("Section" & CStr(i), sSection(i), msoPropertyTypeString)
    Next i
    For i = 1 To 16
      Call ChangeOrCreateCustomProperties("N" & CStr(i), sN(i), msoPropertyTypeString)
    Next i
    For i = 1 To 16
      Call ChangeOrCreateCustomProperties("Doc" & CStr(i), sDoc(i), msoPropertyTypeString)
    Next i
  End If
End Sub
Sub Erase_CDP(control As IRibbonControl)
  Dim El
  Select Case MsgBox("Удалить все пользовательские свойства?", 33, "Удаление свойств документа")
    Case 1
      For Each El In ActiveDocument.CustomDocumentProperties
        El.Delete
      Next
    Case 2
      End
  End Select
End Sub
Sub ImportCustomDocumentProperties()
    Dim sourceDoc As Document
    Dim targetDoc As Document
    Dim sourceProp As DocumentProperty
    Dim targetProp As DocumentProperty
    Dim propName As String
    Dim sourceFilePath As String
    Dim propExists As Boolean
    Dim importedCount As Integer
    Dim totalCount As Integer
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Выберите исходный файл"
        .Filters.Clear
        .Filters.Add "Word документы", "*.docx"
        .AllowMultiSelect = False
        If .Show = -1 Then
            sourceFilePath = .SelectedItems(1)
        Else
            MsgBox "Исходный файл не выбран.", vbExclamation
            Exit Sub
        End If
    End With
    Set targetDoc = Application.ActiveDocument
    Debug.Print targetDoc.Name
    Set sourceDoc = Application.Documents.Open(sourceFilePath)
    Debug.Print sourceDoc.Name
    totalCount = sourceDoc.CustomDocumentProperties.Count
    For Each sourceProp In sourceDoc.CustomDocumentProperties
        propName = sourceProp.Name
        If IsValidPropertyName(propName) Then
            propExists = False
            For Each targetProp In targetDoc.CustomDocumentProperties
                If targetProp.Name = propName Then
                    targetDoc.CustomDocumentProperties(propName).Delete
                    propExists = True
                    Exit For
                End If
            Next targetProp
            If Not propExists Then
                targetDoc.CustomDocumentProperties.Add Name:=propName, _
                    LinkToContent:=False, _
                    Type:=msoPropertyTypeString, _
                    Value:=sourceProp.Value
                importedCount = importedCount + 1
            End If
        End If
    Next sourceProp
    sourceDoc.Close
    If importedCount > 0 Then
        MsgBox "Импорт пользовательских свойств завершен." & vbCrLf & _
            "Считано свойств: " & totalCount & vbCrLf & _
            "Записано свойств: " & importedCount, vbInformation
    Else
        MsgBox "Импорт пользовательских свойств завершен." & vbCrLf & _
            "Не удалось записать свойства." & vbCrLf & _
            "Попробуйте пожалуйста еще раз.", vbExclamation
    End If
End Sub
Sub ExportCustomDocumentPropertiesToCSV()
    Dim doc As Document
    Dim prop As DocumentProperty
    Dim filePath As String
    Dim fileName As String
    Dim csvFileName As String
    Dim csvFileNum As Integer
    If Documents.Count = 0 Then
        MsgBox "Откройте документ Word, чтобы выполнить этот скрипт.", vbExclamation
        Exit Sub
    End If
    Set doc = ActiveDocument
    MsgBox "Выберите папку для экспорта пользовательских свойств"
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Выберите место для сохранения CSV файла"
        If .Show = -1 Then
            filePath = .SelectedItems(1)
        Else
            Exit Sub
        End If
    End With
    fileName = VBA.Left(doc.Name, InStrRev(doc.Name, ".") - 1)
    csvFileName = filePath & "\" & fileName & " CustomDocProp.csv"
    csvFileNum = FreeFile()
    Open csvFileName For Output As csvFileNum
    Print #csvFileNum, "Имя свойства;Значение свойства"
    For Each prop In doc.CustomDocumentProperties
        Print #csvFileNum, prop.Name & ";" & prop.Value
    Next prop
    Close csvFileNum
    MsgBox "CustomDocumentProperties успешно экспортированы в файл: " & vbCrLf & csvFileName, vbInformation
End Sub
Function IsValidPropertyName(ByVal propName As String) As Boolean
    Dim invalidChars() As String
    invalidChars = Split("\ / : * ? "" < > |", " ")
    Dim i As Integer
    For i = 0 To UBound(invalidChars)
        If InStr(propName, invalidChars(i)) > 0 Then
            IsValidPropertyName = False
            Exit Function
        End If
    Next i
    IsValidPropertyName = True
End Function
Public Sub ReopenStampDataDialog()
  If frmStamp_data.visible Then
    Unload frmStamp_data
    Call InvokeStampDataDialog
  End If
End Sub
Public Sub ApplyFacsimileDocProperties()
Dim k As Integer
  With frmStamp_data
    .txtFacsimile1.Value = fncGetProperty(g_Template, "Facsimile1")
    .txtFacsimile2.Value = fncGetProperty(g_Template, "Facsimile2")
    .txtFacsimile3.Value = fncGetProperty(g_Template, "Facsimile3")
    .txtFacsimile4.Value = fncGetProperty(g_Template, "Facsimile4")
    .txtFacsimile5.Value = fncGetProperty(g_Template, "Facsimile5")
    .txtFacsimile6.Value = fncGetProperty(g_Template, "Facsimile6")
    .txtFacsimile7.Value = fncGetProperty(g_Template, "Facsimile7")
    .txtFacsimile8.Value = fncGetProperty(g_Template, "Facsimile8")
    .txtFacsimile9.Value = fncGetProperty(g_Template, "Facsimile9")
    .txtFacsimile10.Value = fncGetProperty(g_Template, "Facsimile10")
    .txtFacsimile11.Value = fncGetProperty(g_Template, "Facsimile11")
    .txtFacsimile12.Value = fncGetProperty(g_Template, "Facsimile12")
    .txtFacsimileComment1.Value = fncGetProperty(g_Template, "FacsimileComment1")
    .txtFacsimileComment2.Value = fncGetProperty(g_Template, "FacsimileComment2")
    .txtFacsimileComment3.Value = fncGetProperty(g_Template, "FacsimileComment3")
    .txtFacsimileComment4.Value = fncGetProperty(g_Template, "FacsimileComment4")
    .txtFacsimileComment5.Value = fncGetProperty(g_Template, "FacsimileComment5")
    .txtFacsimileComment6.Value = fncGetProperty(g_Template, "FacsimileComment6")
    .txtFacsimileComment7.Value = fncGetProperty(g_Template, "FacsimileComment7")
    .txtFacsimileComment8.Value = fncGetProperty(g_Template, "FacsimileComment8")
    .txtFacsimileComment9.Value = fncGetProperty(g_Template, "FacsimileComment9")
    .txtFacsimileComment10.Value = fncGetProperty(g_Template, "FacsimileComment10")
    .txtFacsimileComment11.Value = fncGetProperty(g_Template, "FacsimileComment11")
    .txtFacsimileComment12.Value = fncGetProperty(g_Template, "FacsimileComment12")
    k = fncGetProperty(ActiveDocument, "FacsimileOption", 1)
    Select Case k
      Case 0
        .opt0.Value = True
      Case 1
        .opt1.Value = True
      Case 2
        .opt2.Value = True
      Case 3
        .opt3.Value = True
      Case 4
        .opt4.Value = True
      Case 5
        .opt5.Value = True
      Case 6
        .opt6.Value = True
      Case 7
        .opt7.Value = True
      Case 8
        .opt8.Value = True
      Case 9
        .opt9.Value = True
      Case 10
        .opt10.Value = True
      Case 11
        .opt11.Value = True
      Case 12
        .opt12.Value = True
    End Select
  End With
End Sub
Public Sub ApplyProjectDocDocProperties()
  Dim k As Integer
  k = fncGetProperty(ActiveDocument, "ProjectDocOption", 0)
  With frmStamp_data
    Select Case k
      Case 0
        .optP0.Value = True
      Case 1
        .optP1.Value = True
      Case 2
        .optP2.Value = True
      Case 3
        .optP3.Value = True
      Case 4
        .optP4.Value = True
      Case 5
        .optP5.Value = True
      Case 6
        .optP6.Value = True
      Case 7
        .optP7.Value = True
      Case 8
        .optP8.Value = True
      Case 9
        .optP9.Value = True
      Case 10
        .optP10.Value = True
      Case 11
        .optP11.Value = True
      Case 12
        .optP12.Value = True
    End Select
    .txtProjectDoc1.Value = fncGetProperty(ActiveDocument, "ProjectDoc1", .txtProjectDoc1)
    .txtProjectDoc2.Value = fncGetProperty(ActiveDocument, "ProjectDoc2", .txtProjectDoc2)
    .txtProjectDoc3.Value = fncGetProperty(ActiveDocument, "ProjectDoc3", .txtProjectDoc3)
    .txtProjectDoc4.Value = fncGetProperty(ActiveDocument, "ProjectDoc4", .txtProjectDoc4)
    .txtProjectDoc5.Value = fncGetProperty(ActiveDocument, "ProjectDoc5", .txtProjectDoc5)
    .txtProjectDoc6.Value = fncGetProperty(ActiveDocument, "ProjectDoc6", .txtProjectDoc6)
    .txtProjectDoc7.Value = fncGetProperty(ActiveDocument, "ProjectDoc7", .txtProjectDoc7)
    .txtProjectDoc8.Value = fncGetProperty(ActiveDocument, "ProjectDoc8", .txtProjectDoc8)
    .txtProjectDoc9.Value = fncGetProperty(ActiveDocument, "ProjectDoc9", .txtProjectDoc9)
    .txtProjectDoc10.Value = fncGetProperty(ActiveDocument, "ProjectDoc10", .txtProjectDoc10)
    .txtProjectDoc11.Value = fncGetProperty(ActiveDocument, "ProjectDoc11", .txtProjectDoc11)
    .txtProjectDoc12.Value = fncGetProperty(ActiveDocument, "ProjectDoc12", .txtProjectDoc12)
    .txtProjectDocComment1.Value = fncGetProperty(ActiveDocument, "ProjectDocComment1", .txtProjectDocComment1)
    .txtProjectDocComment2.Value = fncGetProperty(ActiveDocument, "ProjectDocComment2", .txtProjectDocComment2)
    .txtProjectDocComment3.Value = fncGetProperty(ActiveDocument, "ProjectDocComment3", .txtProjectDocComment3)
    .txtProjectDocComment4.Value = fncGetProperty(ActiveDocument, "ProjectDocComment4", .txtProjectDocComment4)
    .txtProjectDocComment5.Value = fncGetProperty(ActiveDocument, "ProjectDocComment5", .txtProjectDocComment5)
    .txtProjectDocComment6.Value = fncGetProperty(ActiveDocument, "ProjectDocComment6", .txtProjectDocComment6)
    .txtProjectDocComment7.Value = fncGetProperty(ActiveDocument, "ProjectDocComment7", .txtProjectDocComment7)
    .txtProjectDocComment8.Value = fncGetProperty(ActiveDocument, "ProjectDocComment8", .txtProjectDocComment8)
    .txtProjectDocComment9.Value = fncGetProperty(ActiveDocument, "ProjectDocComment9", .txtProjectDocComment9)
    .txtProjectDocComment10.Value = fncGetProperty(ActiveDocument, "ProjectDocComment10", .txtProjectDocComment10)
    .txtProjectDocComment11.Value = fncGetProperty(ActiveDocument, "ProjectDocComment11", .txtProjectDocComment11)
    .txtProjectDocComment12.Value = fncGetProperty(ActiveDocument, "ProjectDocComment12", .txtProjectDocComment12)
    .cbPage1.Value = fncGetProperty(ActiveDocument, "ProjectDocPage1", .cbPage1)
    .cbPage2.Value = fncGetProperty(ActiveDocument, "ProjectDocPage2", .cbPage2)
    .cbPage3.Value = fncGetProperty(ActiveDocument, "ProjectDocPage3", .cbPage3)
    .cbPage4.Value = fncGetProperty(ActiveDocument, "ProjectDocPage4", .cbPage4)
    .cbPage5.Value = fncGetProperty(ActiveDocument, "ProjectDocPage5", .cbPage5)
    .cbPage6.Value = fncGetProperty(ActiveDocument, "ProjectDocPage6", .cbPage6)
    .cbPage7.Value = fncGetProperty(ActiveDocument, "ProjectDocPage7", .cbPage7)
    .cbPage8.Value = fncGetProperty(ActiveDocument, "ProjectDocPage8", .cbPage8)
    .cbPage9.Value = fncGetProperty(ActiveDocument, "ProjectDocPage9", .cbPage9)
    .cbPage10.Value = fncGetProperty(ActiveDocument, "ProjectDocPage10", .cbPage10)
    .cbPage11.Value = fncGetProperty(ActiveDocument, "ProjectDocPage11", .cbPage11)
    .cbPage12.Value = fncGetProperty(ActiveDocument, "ProjectDocPage12", .cbPage12)
    .cbTopBottomMargin1.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin1", .cbTopBottomMargin1)
    .cbTopBottomMargin2.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin2", .cbTopBottomMargin2)
    .cbTopBottomMargin3.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin3", .cbTopBottomMargin3)
    .cbTopBottomMargin4.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin4", .cbTopBottomMargin4)
    .cbTopBottomMargin5.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin5", .cbTopBottomMargin5)
    .cbTopBottomMargin6.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin6", .cbTopBottomMargin6)
    .cbTopBottomMargin7.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin7", .cbTopBottomMargin7)
    .cbTopBottomMargin8.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin8", .cbTopBottomMargin8)
    .cbTopBottomMargin9.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin9", .cbTopBottomMargin9)
    .cbTopBottomMargin10.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin10", .cbTopBottomMargin10)
    .cbTopBottomMargin11.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin11", .cbTopBottomMargin11)
    .cbTopBottomMargin12.Value = fncGetProperty(ActiveDocument, "ProjectDocTopBottomMargin12", .cbTopBottomMargin12)
  End With
End Sub
Public Sub ApplyProperties()
  With frmStamp_data
  If ExistDocumentProperties("dp_DocDesignation") Then _
      .Shifr.Value = CurrentDoc.CustomDocumentProperties("dp_DocDesignation").Value
  If ExistDocumentProperties("dp_DocTypeCode") Then _
      .txtCode.Value = CurrentDoc.CustomDocumentProperties("dp_DocTypeCode").Value
  If ExistDocumentProperties("dp_DecimalNo") Then _
      .txtDecimal.Value = CurrentDoc.CustomDocumentProperties("dp_DecimalNo").Value
  If ExistDocumentProperties("dp_Stage") Then _
      .Stady.Value = CurrentDoc.CustomDocumentProperties("dp_Stage").Value
  If ExistDocumentProperties("dp_VolumeNo") Then _
      .TomNumber.Value = CurrentDoc.CustomDocumentProperties("dp_VolumeNo").Value
  If ExistDocumentProperties("dp_InvNo1") Then _
      .Inv_1.Value = CurrentDoc.CustomDocumentProperties("dp_InvNo1").Value
  If ExistDocumentProperties("dp_InvNo1Data") Then _
      .txtInv_1Data.Value = CurrentDoc.CustomDocumentProperties("dp_InvNo1Data").Value '(!) 2026.09.30
  If ExistDocumentProperties("dp_InvNo2") Then _
      .Inv_2.Value = CurrentDoc.CustomDocumentProperties("dp_InvNo2").Value
  If ExistDocumentProperties("dp_MbNo1") Then _
      .mb_1.Value = CurrentDoc.CustomDocumentProperties("dp_MbNo1").Value
  If ExistDocumentProperties("dp_MbNo2") Then _
      .mb_2.Value = CurrentDoc.CustomDocumentProperties("dp_MbNo2").Value
  If ExistDocumentProperties("dp_MbNo3") Then _
      .mb_3.Value = CurrentDoc.CustomDocumentProperties("dp_MbNo3").Value
  If ExistDocumentProperties("dp_REM") Then _
      .REM_1.Value = CurrentDoc.CustomDocumentProperties("dp_REM").Value
  If ExistDocumentProperties("dp_AcadSheetCount") Then _
      .SheetAcad.Value = CurrentDoc.CustomDocumentProperties("dp_AcadSheetCount").Value
  If ExistDocumentProperties("dp_ObjectName") Then _
      .NameDoc.Value = CurrentDoc.CustomDocumentProperties("dp_ObjectName").Value
  If ExistDocumentProperties("dp_ObjectNameGenitive") Then _
      .NameDocRP.Value = CurrentDoc.CustomDocumentProperties("dp_ObjectNameGenitive").Value
  If ExistDocumentProperties("dp_ObjectAddress") Then _
      .Adress.Value = CurrentDoc.CustomDocumentProperties("dp_ObjectAddress").Value
  If ExistDocumentProperties("dp_IssueDate") Then _
      .DataRelease.Value = CurrentDoc.CustomDocumentProperties("dp_IssueDate").Value
  If ExistDocumentProperties("dp_PreInvNo") Then _
      .txtVzamInvNo.Value = CurrentDoc.CustomDocumentProperties("dp_PreInvNo").Value
  If ExistDocumentProperties("dp_DupInvNo") Then _
      .txtInvNoDubl.Value = CurrentDoc.CustomDocumentProperties("dp_DupInvNo").Value
  If ExistDocumentProperties("dp_DupInvNoData") Then _
      .txtInvNoDublData.Value = CurrentDoc.CustomDocumentProperties("dp_DupInvNoData").Value '(!) 2026.09.30
  If ExistDocumentProperties("dp_RefNo") Then _
      .txtRefNo.Value = CurrentDoc.CustomDocumentProperties("dp_RefNo").Value
  If ExistDocumentProperties("dp_InitialUse") Then _
      .txtInitialUse.Value = CurrentDoc.CustomDocumentProperties("dp_InitialUse").Value
  If ExistDocumentProperties("dp_AccountNo") Then _
      .txtAccountNo.Value = CurrentDoc.CustomDocumentProperties("dp_AccountNo").Value
  If ExistDocumentProperties("dp_SheetChange") Then _
      .txtSheetChange.Value = CurrentDoc.CustomDocumentProperties("dp_SheetChange").Value '(!) 2026.10.06
  If ExistDocumentProperties("dp_1_Designed") Then _
      .Family01.Value = CurrentDoc.CustomDocumentProperties("dp_1_Designed").Value ' (!) слово "Разраб."
  If ExistDocumentProperties("dp_1_LastName") Then _
      .Family1.Value = CurrentDoc.CustomDocumentProperties("dp_1_LastName").Value ' ФИО разработчика
  If ExistDocumentProperties("dp_2_Verified") Then _
      .Family02.Value = CurrentDoc.CustomDocumentProperties("dp_2_Verified").Value
  If ExistDocumentProperties("dp_2_LastName") Then _
      .Family2.Value = CurrentDoc.CustomDocumentProperties("dp_2_LastName").Value ' ФИО того, кто проверил
  If ExistDocumentProperties("dp_3_JobType") Then _
      .Family03.Value = CurrentDoc.CustomDocumentProperties("dp_3_JobType").Value
  If ExistDocumentProperties("dp_3_LastName") Then _
      .Family3.Value = CurrentDoc.CustomDocumentProperties("dp_3_LastName").Value ' ФИО, выполнившего работу 3
  If ExistDocumentProperties("dp_5_Inspector") Then _
      .Family05.Value = CurrentDoc.CustomDocumentProperties("dp_5_Inspector").Value ' (!) слово "Н. контр."
  If ExistDocumentProperties("dp_5_LastName") Then _
      .Family5.Value = CurrentDoc.CustomDocumentProperties("dp_5_LastName").Value ' ФИО нормоконтролера
  If ExistDocumentProperties("dp_6_Approved") Then _
      .Family06.Value = CurrentDoc.CustomDocumentProperties("dp_6_Approved").Value ' утвердил
  If ExistDocumentProperties("dp_6_LastName") Then _
      .Family6.Value = CurrentDoc.CustomDocumentProperties("dp_6_LastName").Value ' ФИО утвердившего
  If ExistDocumentProperties("dp_PageCountBeforeDoc") Then _
      .PageCountBefore.Value = CurrentDoc.CustomDocumentProperties("dp_PageCountBeforeDoc").Value ' кол-во страниц перед ПЗ
  If ExistDocumentProperties("NumberOfPages1") Then _
      .txtNumberOfPages1.Value = CurrentDoc.CustomDocumentProperties("NumberOfPages1").Value
  If ExistDocumentProperties("NumberOfPages2") Then _
      .txtNumberOfPages2.Value = CurrentDoc.CustomDocumentProperties("NumberOfPages2").Value
  If ExistDocumentProperties("NumberOfPages3") Then _
      .txtNumberOfPages3.Value = CurrentDoc.CustomDocumentProperties("NumberOfPages3").Value
  If ExistDocumentProperties("NumberOfPages4") Then _
      .txtNumberOfPages4.Value = CurrentDoc.CustomDocumentProperties("NumberOfPages4").Value
  If ExistDocumentProperties("NumberOfPages5") Then _
      .txtNumberOfPages5.Value = CurrentDoc.CustomDocumentProperties("NumberOfPages5").Value
  If ExistDocumentProperties("Section1") Then _
      .txtSection1.Value = CurrentDoc.CustomDocumentProperties("Section1").Value
  If ExistDocumentProperties("Section2") Then _
      .txtSection2.Value = CurrentDoc.CustomDocumentProperties("Section2").Value
  If ExistDocumentProperties("Section3") Then _
      .txtSection3.Value = CurrentDoc.CustomDocumentProperties("Section3").Value
  If ExistDocumentProperties("Section4") Then _
      .txtSection4.Value = CurrentDoc.CustomDocumentProperties("Section4").Value
  If ExistDocumentProperties("Section5") Then _
      .txtSection5.Value = CurrentDoc.CustomDocumentProperties("Section5").Value
  If ExistDocumentProperties("N1") Then _
      .txtN1.Value = CurrentDoc.CustomDocumentProperties("N1").Value
  If ExistDocumentProperties("N2") Then _
      .txtN2.Value = CurrentDoc.CustomDocumentProperties("N2").Value
  If ExistDocumentProperties("N3") Then _
      .txtN3.Value = CurrentDoc.CustomDocumentProperties("N3").Value
  If ExistDocumentProperties("N4") Then _
      .txtN4.Value = CurrentDoc.CustomDocumentProperties("N4").Value
  If ExistDocumentProperties("N5") Then _
      .txtN5.Value = CurrentDoc.CustomDocumentProperties("N5").Value
  If ExistDocumentProperties("N6") Then _
      .txtN6.Value = CurrentDoc.CustomDocumentProperties("N6").Value
  If ExistDocumentProperties("N7") Then _
      .txtN7.Value = CurrentDoc.CustomDocumentProperties("N7").Value
  If ExistDocumentProperties("N8") Then _
      .txtN8.Value = CurrentDoc.CustomDocumentProperties("N8").Value
  If ExistDocumentProperties("N9") Then _
      .txtN9.Value = CurrentDoc.CustomDocumentProperties("N9").Value
  If ExistDocumentProperties("N10") Then _
      .txtN10.Value = CurrentDoc.CustomDocumentProperties("N10").Value
  If ExistDocumentProperties("N11") Then _
      .txtN11.Value = CurrentDoc.CustomDocumentProperties("N11").Value
  If ExistDocumentProperties("N12") Then _
      .txtN12.Value = CurrentDoc.CustomDocumentProperties("N12").Value
  If ExistDocumentProperties("N13") Then _
      .txtN13.Value = CurrentDoc.CustomDocumentProperties("N13").Value
  If ExistDocumentProperties("N14") Then _
      .txtN14.Value = CurrentDoc.CustomDocumentProperties("N14").Value
  If ExistDocumentProperties("N15") Then _
      .txtN15.Value = CurrentDoc.CustomDocumentProperties("N15").Value
  If ExistDocumentProperties("N16") Then _
      .txtN16.Value = CurrentDoc.CustomDocumentProperties("N16").Value
  If ExistDocumentProperties("H1") Then _
      .txtH1.Value = CurrentDoc.CustomDocumentProperties("H1").Value
  If ExistDocumentProperties("H2") Then _
      .txtH2.Value = CurrentDoc.CustomDocumentProperties("H2").Value
  If ExistDocumentProperties("H3") Then _
      .txtH3.Value = CurrentDoc.CustomDocumentProperties("H3").Value
  If ExistDocumentProperties("H4") Then _
      .txtH4.Value = CurrentDoc.CustomDocumentProperties("H4").Value
  If ExistDocumentProperties("H5") Then _
      .txtH5.Value = CurrentDoc.CustomDocumentProperties("H5").Value
  If ExistDocumentProperties("H6") Then _
      .txtH6.Value = CurrentDoc.CustomDocumentProperties("H6").Value
  If ExistDocumentProperties("H7") Then _
      .txtH7.Value = CurrentDoc.CustomDocumentProperties("H7").Value
  If ExistDocumentProperties("H8") Then _
      .txtH8.Value = CurrentDoc.CustomDocumentProperties("H8").Value
  If ExistDocumentProperties("H9") Then _
      .txtH9.Value = CurrentDoc.CustomDocumentProperties("H9").Value
  If ExistDocumentProperties("H10") Then _
      .txtH10.Value = CurrentDoc.CustomDocumentProperties("H10").Value
  If ExistDocumentProperties("H11") Then _
      .txtH11.Value = CurrentDoc.CustomDocumentProperties("H11").Value
  If ExistDocumentProperties("H12") Then _
      .txtH12.Value = CurrentDoc.CustomDocumentProperties("H12").Value
  If ExistDocumentProperties("H13") Then _
      .txtH13.Value = CurrentDoc.CustomDocumentProperties("H13").Value
  If ExistDocumentProperties("H14") Then _
      .txtH14.Value = CurrentDoc.CustomDocumentProperties("H14").Value
  If ExistDocumentProperties("Doc1") Then _
      .txtDoc1.Value = CurrentDoc.CustomDocumentProperties("Doc1").Value
  If ExistDocumentProperties("Doc2") Then _
      .txtDoc2.Value = CurrentDoc.CustomDocumentProperties("Doc2").Value
  If ExistDocumentProperties("Doc3") Then _
      .txtDoc3.Value = CurrentDoc.CustomDocumentProperties("Doc3").Value
  If ExistDocumentProperties("Doc4") Then _
      .txtDoc4.Value = CurrentDoc.CustomDocumentProperties("Doc4").Value
  If ExistDocumentProperties("Doc5") Then _
      .txtDoc5.Value = CurrentDoc.CustomDocumentProperties("Doc5").Value
  If ExistDocumentProperties("Doc6") Then _
      .txtDoc6.Value = CurrentDoc.CustomDocumentProperties("Doc6").Value
  If ExistDocumentProperties("Doc7") Then _
      .txtDoc7.Value = CurrentDoc.CustomDocumentProperties("Doc7").Value
  If ExistDocumentProperties("Doc8") Then _
      .txtDoc8.Value = CurrentDoc.CustomDocumentProperties("Doc8").Value
  If ExistDocumentProperties("Doc9") Then _
      .txtDoc9.Value = CurrentDoc.CustomDocumentProperties("Doc9").Value
  If ExistDocumentProperties("Doc10") Then _
      .txtDoc10.Value = CurrentDoc.CustomDocumentProperties("Doc10").Value
  If ExistDocumentProperties("Doc11") Then _
      .txtDoc11.Value = CurrentDoc.CustomDocumentProperties("Doc11").Value
  If ExistDocumentProperties("Doc12") Then _
      .txtDoc12.Value = CurrentDoc.CustomDocumentProperties("Doc12").Value
  If ExistDocumentProperties("Doc13") Then _
      .txtDoc13.Value = CurrentDoc.CustomDocumentProperties("Doc13").Value
  If ExistDocumentProperties("Doc14") Then _
      .txtDoc14.Value = CurrentDoc.CustomDocumentProperties("Doc14").Value
  If ExistDocumentProperties("Doc15") Then _
      .txtDoc15.Value = CurrentDoc.CustomDocumentProperties("Doc15").Value
  If ExistDocumentProperties("Doc16") Then _
      .txtDoc16.Value = CurrentDoc.CustomDocumentProperties("Doc16").Value
  If ExistDocumentProperties("Prop1") Then _
      .txtProp1.Value = CurrentDoc.CustomDocumentProperties("Prop1").Value
  If ExistDocumentProperties("Prop2") Then _
      .txtProp2.Value = CurrentDoc.CustomDocumentProperties("Prop2").Value
  If ExistDocumentProperties("Prop3") Then _
      .txtProp3.Value = CurrentDoc.CustomDocumentProperties("Prop3").Value
  If ExistDocumentProperties("Prop4") Then _
      .txtProp4.Value = CurrentDoc.CustomDocumentProperties("Prop4").Value
  If ExistDocumentProperties("Prop5") Then _
      .txtProp5.Value = CurrentDoc.CustomDocumentProperties("Prop5").Value
  If ExistDocumentProperties("Prop6") Then _
      .txtProp6.Value = CurrentDoc.CustomDocumentProperties("Prop6").Value
  If ExistDocumentProperties("Prop7") Then _
      .txtProp7.Value = CurrentDoc.CustomDocumentProperties("Prop7").Value
  If ExistDocumentProperties("Prop8") Then _
      .txtProp8.Value = CurrentDoc.CustomDocumentProperties("Prop8").Value
  If ExistDocumentProperties("Prop9") Then _
      .txtProp9.Value = CurrentDoc.CustomDocumentProperties("Prop9").Value
  If ExistDocumentProperties("Prop10") Then _
      .txtProp10.Value = CurrentDoc.CustomDocumentProperties("Prop10").Value
  If ExistDocumentProperties("Prop11") Then _
      .txtProp11.Value = CurrentDoc.CustomDocumentProperties("Prop11").Value
  If ExistDocumentProperties("Prop12") Then _
      .txtProp12.Value = CurrentDoc.CustomDocumentProperties("Prop12").Value
  If ExistDocumentProperties("Prop13") Then _
      .txtProp13.Value = CurrentDoc.CustomDocumentProperties("Prop13").Value
  If ExistDocumentProperties("Prop14") Then _
      .txtProp14.Value = CurrentDoc.CustomDocumentProperties("Prop14").Value
  If ExistDocumentProperties("Comment1") Then _
      .txtComment1.Value = CurrentDoc.CustomDocumentProperties("Comment1").Value
  If ExistDocumentProperties("Comment2") Then _
      .txtComment2.Value = CurrentDoc.CustomDocumentProperties("Comment2").Value
  If ExistDocumentProperties("Comment3") Then _
      .txtComment3.Value = CurrentDoc.CustomDocumentProperties("Comment3").Value
  If ExistDocumentProperties("Comment4") Then _
      .txtComment4.Value = CurrentDoc.CustomDocumentProperties("Comment4").Value
  If ExistDocumentProperties("Comment5") Then _
      .txtComment5.Value = CurrentDoc.CustomDocumentProperties("Comment5").Value
  If ExistDocumentProperties("Comment6") Then _
      .txtComment6.Value = CurrentDoc.CustomDocumentProperties("Comment6").Value
  If ExistDocumentProperties("Comment7") Then _
      .txtComment7.Value = CurrentDoc.CustomDocumentProperties("Comment7").Value
  If ExistDocumentProperties("Comment8") Then _
      .txtComment8.Value = CurrentDoc.CustomDocumentProperties("Comment8").Value
  If ExistDocumentProperties("Comment9") Then _
      .txtComment9.Value = CurrentDoc.CustomDocumentProperties("Comment9").Value
  If ExistDocumentProperties("Comment10") Then _
      .txtComment10.Value = CurrentDoc.CustomDocumentProperties("Comment10").Value
  If ExistDocumentProperties("Comment11") Then _
      .txtComment11.Value = CurrentDoc.CustomDocumentProperties("Comment11").Value
  If ExistDocumentProperties("Comment12") Then _
      .txtComment12.Value = CurrentDoc.CustomDocumentProperties("Comment12").Value
  If ExistDocumentProperties("Comment13") Then _
      .txtComment13.Value = CurrentDoc.CustomDocumentProperties("Comment13").Value
  If ExistDocumentProperties("Comment14") Then _
      .txtComment14.Value = CurrentDoc.CustomDocumentProperties("Comment14").Value
  If ExistDocumentProperties("dp_Customer") Then _
      .Org_Zakazchik.Value = CurrentDoc.CustomDocumentProperties("dp_Customer").Value
  If ExistDocumentProperties("dp_Contractor") Then _
      .Org_Ispolnitel.Value = CurrentDoc.CustomDocumentProperties("dp_Contractor").Value
  If ExistDocumentProperties("dp_ContractorHead") Then _
      .Director_podryadchika.Value = CurrentDoc.CustomDocumentProperties("dp_ContractorHead").Value
  If ExistDocumentProperties("dp_СomposerPosition1") Then _
      .ComposerPost1.Value = CurrentDoc.CustomDocumentProperties("dp_СomposerPosition1").Value
  If ExistDocumentProperties("dp_СomposerPosition2") Then _
      .ComposerPost2.Value = CurrentDoc.CustomDocumentProperties("dp_СomposerPosition2").Value
  If ExistDocumentProperties("dp_СomposerLastName1") Then _
      .ComposerName1.Value = CurrentDoc.CustomDocumentProperties("dp_СomposerLastName1").Value
  If ExistDocumentProperties("dp_СomposerLastName2") Then _
      .ComposerName2.Value = CurrentDoc.CustomDocumentProperties("dp_СomposerLastName2").Value
  If ExistDocumentProperties("dp_CheckerPosition1") Then _
      .CheckerPost1.Value = CurrentDoc.CustomDocumentProperties("dp_CheckerPosition1").Value
  If ExistDocumentProperties("dp_CheckerPosition2") Then _
      .CheckerPost2.Value = CurrentDoc.CustomDocumentProperties("dp_CheckerPosition2").Value
  If ExistDocumentProperties("dp_CheckerLastName1") Then _
      .CheckerName1.Value = CurrentDoc.CustomDocumentProperties("dp_CheckerLastName1").Value
  If ExistDocumentProperties("dp_CheckerLastName2") Then _
      .CheckerName2.Value = CurrentDoc.CustomDocumentProperties("dp_CheckerLastName2").Value
  If ExistDocumentProperties("dp_TaskOrderNo") Then _
      .Order.Value = CurrentDoc.CustomDocumentProperties("dp_TaskOrderNo").Value
  If ExistDocumentProperties("dp_TaskOrderDate") Then _
      .OrderData.Value = CurrentDoc.CustomDocumentProperties("dp_TaskOrderDate").Value
  If ExistDocumentProperties("dp_ContractNo") Then _
      .Kontrakt.Value = CurrentDoc.CustomDocumentProperties("dp_ContractNo").Value
  If ExistDocumentProperties("dp_ContractDate") Then _
      .KontraktData.Value = CurrentDoc.CustomDocumentProperties("dp_ContractDate").Value
  If ExistDocumentProperties("dp_SROCertificateNo") Then _
      .SRO1.Value = CurrentDoc.CustomDocumentProperties("dp_SROCertificateNo").Value
  If ExistDocumentProperties("dp_SROCertificateDate") Then _
      .SRO_vipiska_data.Value = CurrentDoc.CustomDocumentProperties("dp_SROCertificateDate").Value
  If ExistDocumentProperties("dp_SRORegNumber") Then _
      .SRO.Value = CurrentDoc.CustomDocumentProperties("dp_SRORegNumber").Value
  If ExistDocumentProperties("dp_NotificationNo") Then _
      .Uved.Value = CurrentDoc.CustomDocumentProperties("dp_NotificationNo").Value
  If ExistDocumentProperties("dp_NotificationDate") Then _
      .Uved_data.Value = CurrentDoc.CustomDocumentProperties("dp_NotificationDate").Value
  If ExistDocumentProperties("dp_StatementNo") Then _
      .RazrFKGF.Value = CurrentDoc.CustomDocumentProperties("dp_StatementNo").Value
  If ExistDocumentProperties("dp_StatementDate") Then _
      .RazrFKGF_Data.Value = CurrentDoc.CustomDocumentProperties("dp_StatementDate").Value
  If ExistDocumentProperties("dp_ExtractNo") Then _
      .VipiskaFKGF.Value = CurrentDoc.CustomDocumentProperties("dp_ExtractNo").Value
  If ExistDocumentProperties("dp_ExtractDate") Then _
      .VipiskaFKGF_Data.Value = CurrentDoc.CustomDocumentProperties("dp_ExtractDate").Value
  If ExistDocumentProperties("dp_InspectionActDate") Then _
     .AktKontr_data.Value = CurrentDoc.CustomDocumentProperties("dp_InspectionActDate").Value
  If ExistDocumentProperties("dp_AcceptanceActDate") Then _
     .AktPriemki_data.Value = CurrentDoc.CustomDocumentProperties("dp_AcceptanceActDate").Value
   If ExistDocumentProperties("dp_CoordSystem") Then _
      .System_XY.Value = CurrentDoc.CustomDocumentProperties("dp_CoordSystem").Value
  If ExistDocumentProperties("dp_HeightSystem") Then _
      .System_Z.Value = CurrentDoc.CustomDocumentProperties("dp_HeightSystem").Value
  If ExistDocumentProperties("dp_TopoSurveyPeriod") Then _
      .DataSurvey.Value = CurrentDoc.CustomDocumentProperties("dp_TopoSurveyPeriod").Value
  If ExistDocumentProperties("dp_GNSSSerialNo") Then _
      .GPS.Value = CurrentDoc.CustomDocumentProperties("dp_GNSSSerialNo").Value
  If ExistDocumentProperties("dp_TotalStationSerialNo") Then _
      .Taheometer.Value = CurrentDoc.CustomDocumentProperties("dp_TotalStationSerialNo").Value
  If ExistDocumentProperties("dp_LvelSerialNo") Then _
      .Nivelir.Value = CurrentDoc.CustomDocumentProperties("dp_LvelSerialNo").Value
  If ExistDocumentProperties("dp_PlanFav_bAreaSurv") Then _
      .Zastr_p.Value = CurrentDoc.CustomDocumentProperties("dp_PlanFav_bAreaSurv").Value
  If ExistDocumentProperties("dp_ActualFav_bAreaSurv") Then _
      .Zastr_f.Value = CurrentDoc.CustomDocumentProperties("dp_ActualFav_bAreaSurv").Value
  If ExistDocumentProperties("dp_PlanUnf_bAreaSurv") Then _
      .Zastr_p_Neblag.Value = CurrentDoc.CustomDocumentProperties("dp_PlanUnf_bAreaSurv").Value
  If ExistDocumentProperties("dp_ActualUnf_bAreaSurv") Then _
      .Zastr_f_Neblag.Value = CurrentDoc.CustomDocumentProperties("dp_ActualUnf_bAreaSurv").Value
  If ExistDocumentProperties("dp_PlanFav_ubAreaSurv") Then _
      .neZastr_p.Value = CurrentDoc.CustomDocumentProperties("dp_PlanFav_ubAreaSurv").Value
  If ExistDocumentProperties("dp_ActualFav_ubAreaSurv") Then _
      .neZastr_f.Value = CurrentDoc.CustomDocumentProperties("dp_ActualFav_ubAreaSurv").Value
  If ExistDocumentProperties("dp_PlanUnf_ubAreaSurv") Then _
      .neZastr_p_Neblag.Value = CurrentDoc.CustomDocumentProperties("dp_PlanUnf_ubAreaSurv").Value
  If ExistDocumentProperties("dp_ActualUnf_ubAreaSurv") Then _
      .neZastr_f_Neblag.Value = CurrentDoc.CustomDocumentProperties("dp_ActualUnf_ubAreaSurv").Value
  If ExistDocumentProperties("dp_PlanFav_AqSurv") Then _
      .Aquatory_p.Value = CurrentDoc.CustomDocumentProperties("dp_PlanFav_AqSurv").Value
  If ExistDocumentProperties("dp_ActualFav_AqSurv") Then _
      .Aquatory_f.Value = CurrentDoc.CustomDocumentProperties("dp_ActualFav_AqSurv").Value
  If ExistDocumentProperties("dp_PlanUnf_AqSurv") Then _
      .Aquatory_p_Neblag.Value = CurrentDoc.CustomDocumentProperties("dp_PlanUnf_AqSurv").Value
  If ExistDocumentProperties("dp_ActualUnf_AqSurv") Then _
      .Aquatory_f_Neblag.Value = CurrentDoc.CustomDocumentProperties("dp_ActualUnf_AqSurv").Value
  If ExistDocumentProperties("dp_Plan_bAreaCategory") Then _
      .category_1.Value = CurrentDoc.CustomDocumentProperties("dp_Plan_bAreaCategory").Value
  If ExistDocumentProperties("dp_Actual_bAreaCategory") Then _
      .category_2.Value = CurrentDoc.CustomDocumentProperties("dp_Actual_bAreaCategory").Value
  If ExistDocumentProperties("dp_Plan_ubAreaCategory") Then _
      .category_3.Value = CurrentDoc.CustomDocumentProperties("dp_Plan_ubAreaCategory").Value
  If ExistDocumentProperties("dp_Actual_ubAreaCategory") Then _
      .category_4.Value = CurrentDoc.CustomDocumentProperties("dp_Actual_ubAreaCategory").Value
  If ExistDocumentProperties("dp_Plan_AqCategory") Then _
      .category_5.Value = CurrentDoc.CustomDocumentProperties("dp_Plan_AqCategory").Value
  If ExistDocumentProperties("dp_Actual_AqCategory") Then _
      .category_6.Value = CurrentDoc.CustomDocumentProperties("dp_Actual_AqCategory").Value
  If ExistDocumentProperties("dp_VolumeDrillingPM") Then _
      .VolumeDrillingPM.Value = CurrentDoc.CustomDocumentProperties("dp_VolumeDrillingPM").Value '(!)
  End With
End Sub
