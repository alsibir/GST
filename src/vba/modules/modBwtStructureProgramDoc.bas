Attribute VB_Name = "modBwtStructureProgramDoc"
' Назначение — Формирование заготовок программной документации ЕСПД.
' Вход — Выбранный вид документа, параметры соответствующей процедуры и текущее место вставки в
'   Word.
' Обработка — Вставляет предусмотренные для вида документа заголовки, пояснительный текст, поля
'   оглавления и таблицы.
' Выход — В документе появляется структура выбранного документа, например технического задания.
Option Explicit
Option Private Module
Sub ProgramDoc502_31(s1 As String, s2 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Описание применения (ГОСТ 19.502" & VBA.Chr(30) & "78) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 31 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "31" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Описание применения должно содержать информационную часть:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="аннотация;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="содержание."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="Описание применения должно содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="назначение программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="условия применения;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="описание задачи;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="входные и выходные данные."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документы допускается объединять отдельные " & _
      "разделы или вводить новые (см. п. 2 ГОСТ 19.502" & VBA.Chr(30) & "78). Это дает разработчикам пространство для маневра."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="?В аннотации следует указать назначение документа и кратко изложить его основную часть."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="?В аннотации целесообразно привести следующую фразу: ""Настоящее руководство распространяется исключительно на программу и не заменяет учебную, справочную литературу, руководства от производителя ОС и прочие источники информации, освещающие работу с графическим пользовательским интерфейсом операционной системы""."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.502" & VBA.Chr(30) & "78."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="НАЗНАЧЕНИЕ " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Возможности " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Основные характеристики " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Ограничения, накладываемые на область применения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="УСЛОВИЯ ПРИМЕНИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Условия, необходимые для выполнения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к необходимым техническим средствам"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к другим программам"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Общие характеристики выходной и выходной информации"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования и условия организационного, технического и технологического характера"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ОПИСАНИЕ ЗАДАЧИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Определения задачи и методые ее решения"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="ВХОДНЫЕ И ВЫХОДНЫЕ ДАННЫЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Сведения о входных и выходных данных"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub ProgramDoc503_32(s1 As String, s2 As String, s3 As String, s4 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Руководство системного программиста (ГОСТ 19.503" & VBA.Chr(30) & "79) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 32 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "32" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Руководство системного программиста должно содержать информационную часть:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="аннотация;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="содержание."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="Руководство системного программиста должно содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="общие сведения о программе;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="структура программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="настройка программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="проверка программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="дополнительные возможности;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="сообщения системному программисту."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документы допускается объединять отдельные " & _
      "разделы или вводить новые (см. п. 1.2 ГОСТ 19.503" & VBA.Chr(30) & "79). Это дает разработчикам пространство для маневра."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="?В аннотации следует указать назначение документа и кратко изложить его основную часть."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="?В аннотации целесообразно привести следующую фразу: ""Настоящее руководство распространяется исключительно на программу и не заменяет учебную, справочную литературу, руководства от производителя ОС и прочие источники информации, освещающие работу с графическим пользовательским интерфейсом операционной системы""."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.503" & VBA.Chr(30) & "79."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="ОБЩИЕ СВЕДЕНИЯ О " & s4
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Функции " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Сведения о технических и программных средствах, обеспечивающих выполнение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Вместо этого подраздела можно использовать три последующих."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Минимальный состав технических средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Минимальный состав программных средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к персоналу (системному программисту)"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="СТРУКТУРА " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Сведения о структуре " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Сведения о составных частях " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Сведения о связях между составными частями " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Сведения о связях с другими программами"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="НАСТРОЙКА " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Описание действий по настройке " & s1 & " на условия конкретного применения"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Настройка " & s1 & " на состав технических средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Настройка " & s1 & " на состав программных средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Выбор функций " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Поясняющие примеры (при необходимости)"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ПРОВЕРКА " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Описание способов проверки, позволяющих дать общее заключение о работоспособности " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Контрольные примеры"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Методы прогона " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Результаты проверки " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ДОПОЛНИТЕЛЬНЫЕ ВОЗМОЖНОСТИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Описание дополнительных функциональных возможностей " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание способов выбора дополнительных функциональных возможностей " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="СООБЩЕНИЯ СИСТЕМНОМУ ПРОГРАММИСТУ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Тексты сообщений, выдаваемых в ходе настройки " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание содержания текстов сообщений, выдаваемых в ходе настройки " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Описание действий, которые необходимо предпринять по этим сообщениям"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Тексты сообщений, выдаваемых в ходе проверки " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание содержания текстов сообщений, выдаваемых в ходе проверки " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Описание действий, которые необходимо предпринять по этим сообщениям"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Тексты сообщений, выдаваемых в ходе выполнения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание содержания текстов сообщений, выдаваемых в ходе выполнения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Описание действий, которые необходимо предпринять по этим сообщениям"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub ProgramDoc504_33(s1 As String, s2 As String, s3 As String, s4 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Руководство программиста (ГОСТ 19.504" & VBA.Chr(30) & "79) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 33 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "33" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Руководство программиста должно содержать информационную часть:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="аннотация;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="содержание."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="Руководство программиста должно содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="назначение и условия применения программ;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="характеристика программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="обращение к программе;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="входные и выходные данные;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="сообщения."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документы допускается объединять отдельные " & _
      "разделы или вводить новые (см. п. 1.2 ГОСТ 19.504" & VBA.Chr(30) & "79). Это дает разработчикам пространство для маневра."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="?В аннотации следует указать назначение документа и кратко изложить его основную часть."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="?В аннотации целесообразно привести следующую фразу: ""Настоящее руководство распространяется исключительно на программу и не заменяет учебную, справочную литературу, руководства от производителя ОС и прочие источники информации, освещающие работу с графическим пользовательским интерфейсом операционной системы""."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.504" & VBA.Chr(30) & "79."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="НАЗНАЧЕНИЕ И УСЛОВИЯ ПРИМЕНЕНИЯ " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Функции, выполняемые " & s3
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Условия, необходимые для выполнения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Объем оперативной памяти"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к составу и параметрам переферийных устройств"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к программному обеспечению"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к персоналу (программисту)"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ХАРАКТЕРИСТИКА " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Описание основных характеристик " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Временные характеристики " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Режим работы " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Средства контроля правильности выполнения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Описание основных особенностей " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Самовосстанавливаемость " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="ОБРАЩЕНИЕ К " & s4
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Описание процедур вызова " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Способы передачи управления и параметров данных " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ВХОДНЫЕ И ВЫХОДНЫЕ ДАННЫЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Описание организации входной и выходной информации"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание кодирования информации"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="СООБЩЕНИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Тексты сообщений, выдаваемых программисту или оператору в ходе выполнения программы"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание содержания сообщений"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание действий, которые необходимо предпринять по сообщениям"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub ProgramDoc201_TZ(s1 As String, s2 As String, s3 As String, s4 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Техническое задание (ГОСТ 19.201" & VBA.Chr(30) & "78) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 ТЗ 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "ТЗ" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Составление информационной части (аннотации и содержания) является необязательным."
    .TypeParagraph
    .TypeText Text:="Техническое задание должно содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="введение;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="основания для разработки;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="требования к программе или программному изделию;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="требования к программной документации;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="технико-экономические показатели;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="стадии и этапы разработки;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="порядок контроля и приемки;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="приложения (необязательно)."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документы допускается объединять отдельные " & _
      "разделы или вводить новые (см. п. 1.4 ГОСТ 19.201" & VBA.Chr(30) & "78). Это дает разработчикам пространство для маневра."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Аннотацию лучше удалить, поскольку непонятно, что в ней писать. К тому же, есть введение."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.201" & VBA.Chr(30) & "78."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="ВВЕДЕНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Наименование " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Краткая характеристика области применения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Краткая характеристика объекта, в котором используют " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ОСНОВАНИЯ ДЛЯ РАЗРАБОТКИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Документ (документы), на основании которых ведется разработка"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Организация, утвердившая настоящий документ, и дата его утверждения"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Наименование и (или) условное обозначение темы разработки"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="НАЗНАЧЕНИЕ РАЗРАБОТКИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Функциональное назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Эксплуатационное назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ТРЕБОВАНИЯ К ПРОГРАММЕ ИЛИ ПРОГРАММНОМУ ИЗДЕЛИЮ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Требования к функциональным характеристикам " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требованя к составу выполняемых функций"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к организации входных и выходных данных"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к временным характеристикам"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к надежности"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к обеспечению надежного функционирования " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к обеспечению устойчивого функционирования"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к контролю входной и выходной информации"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования ко времени восстановления после отказа"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Условия эксплуатации " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Условия эксплуатации, при которых должны обеспечиваться заданные характеристики"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Виды обслуживания " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Необходимое количество и квалификация персонала"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к составу и параметрам технических средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к необходимому составу технических средст"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к основным техническим характеристикам"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к информационной и программной совместимости"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к информационным структурам на входе и выходе"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к методам решения"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к исходным кодам"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к языкам программирования"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к программным средствам, используемым " & s4
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к защите информации и программ"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к маркировке и упаковке"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к маркировке программного изделия"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к вариантам и способам упаковки"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к транспортированию и хранению"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к условиям транспортирования"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к месту хранения"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к условиям хранения"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Требования к условиям складирования"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Сроки хранения в различных условиях"
    .Style = ActiveDocument.Styles(g_strStyleHeading3)
    .TypeParagraph
    .TypeText Text:="Специальные требования"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ТРЕБОВАНИЯ К ПРОГРАММНОЙ ДОКУМЕНТАЦИИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Предварительный состав программной документации"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Специальные требования к программной документации"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ТЕХНИКО-ЭКОНОМИЧЕСКИЕ ПОКАЗАТЕЛИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Ориентировочная экономическая эффективность " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Предполагаемая годовая потребность в " & s3
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Экономические преимущества разработки по сравнению с лучшими отечественными" _
      & " и зарубежными образцами или аналогами"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="СТАДИИИ И ЭТАПЫ РАЗРАБОТКИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Стадии разработки"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Содержание работ по этапам"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Перечень программных документов, которые должны быть разработаны, согласованы и утверждены"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Сроки и исполнители разработки"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ПОРЯДОК КОНТРОЛЯ И ПРИЕМКИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Виды испытаний " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Общие требования к приемке работы"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub ProgramDoc404_81(s1 As String, s2 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Пояснительная записка (ГОСТ 19.404" & VBA.Chr(30) & "79) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 81 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "81" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Составление информационной части (аннотации и содержания) является необязательным."
    .TypeParagraph
    .TypeText Text:="Пояснительная записка должна содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="введение;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="назначение и область применения;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="технические характеристики;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="ожидаемые технико-экономические показатели;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="источники, использованные при разработке."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документы допускается объединять отдельные " & _
      "разделы или вводить новые (см. п. 1.2 ГОСТ 19.404" & VBA.Chr(30) & "79). Это дает разработчикам пространство для маневра."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Аннотацию лучше удалить, поскольку непонятно, что в ней писать. К тому же, есть введение."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.404" & VBA.Chr(30) & "79."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="ВВЕДЕНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Наименование " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Условное обозначение темы разработки"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Организация, утвердившая документы, дата утверждения"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="НАЗНАЧЕНИЕ И ОБЛАСТЬ ПРИМЕНЕНИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Краткая характеристика области применения " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ТЕХНИЧЕСКИЕ ХАРАКТЕРИСТИКИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Постановка задачи на разработку " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание применяемых математических методов"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание допущений и ограничений, связанных с выбранным математическим материалом"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание алгоритма и (или) функционирования " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Обоснование выбора схемы алгоритма решения задачи"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Возможные взаимодействия " & s1 & " с другими программами"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание и обоснование выбора метода организации входных и выходных данных"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание и обоснование выбора состава технических и программных средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Проведенные расчеты и (или) анализы"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Распределение носителей данных, которые использует " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ОЖИДАЕМЫЕ ТЕХНИКО-ЭКОНОМИЧЕСКИЕ ПОКАЗАТЕЛИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Технико-экономические показатели, обосновывающие выбранный вариант технического решения"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Ожидаемые оперативные показатели"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ИСТОЧНИКИ, ИСПОЛЬЗОВАННЫЕ ПРИ РАЗРАБОТКЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Перечень научно-технических публикаций и нормативно-технических документов."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub InsertTableRevision()
Dim n25 As Single, n185 As Single
    n25 = 2.4
    n185 = 18.3
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=1, _
    NumColumns:=1, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitWindow 'надо именно так, чтобы левая граница была точно расположена _
      (вариантwdAutoFitFixed не подходит)
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0.05)
    .RightPadding = CentimetersToPoints(0.05)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
  End With
  With Selection
    .InsertRowsBelow 1
    .Cells.Split NumRows:=1, NumColumns:=6
    .Tables(1).Rows(2).Cells(1).Split NumRows:=2, NumColumns:=1
    .Tables(1).Cell(3, 1).Select
    .Tables(1).Cell(3, 1).Split NumRows:=1, NumColumns:=5
    .InsertRowsBelow 1
  End With
  With Selection.Tables(1)
    .Cell(1, 1).Range.Text = "Лист регистрации изменений"
    .Cell(1, 1).HeightRule = wdRowHeightExactly
    .Cell(1, 1).Height = CentimetersToPoints(1)
    .Cell(1, 1).LeftPadding = CentimetersToPoints(0)
    .Cell(1, 1).RightPadding = CentimetersToPoints(0)
    .Cell(2, 1).Range.Text = "Номера листов (страниц)"
    .Cell(2, 1).HeightRule = wdRowHeightExactly
    .Cell(2, 1).Height = CentimetersToPoints(0.5)
    .Cell(2, 1).PreferredWidthType = wdPreferredWidthPoints
    .Cell(2, 1).PreferredWidth = CentimetersToPoints(8.8)
    .Cell(2, 2).Range.Text = "Всего листов (страниц) в докум."
    .Cell(2, 2).PreferredWidthType = wdPreferredWidthPoints
    .Cell(2, 2).PreferredWidth = CentimetersToPoints(2)
    .Cell(2, 3).Range.Text = "№ документа"
    .Cell(2, 3).PreferredWidthType = wdPreferredWidthPoints
    .Cell(2, 3).PreferredWidth = CentimetersToPoints(2.5)
    .Cell(2, 4).Range.Text = "Входящий № сопроводи-тельного докум. и дата"
    .Cell(2, 4).PreferredWidthType = wdPreferredWidthPoints
    .Cell(2, 4).PreferredWidth = CentimetersToPoints(2.5)
    .Cell(2, 5).Range.Text = "Подп."
    .Cell(2, 5).PreferredWidthType = wdPreferredWidthPoints
    .Cell(2, 5).PreferredWidth = CentimetersToPoints(1.5)
    .Cell(2, 6).Range.Text = "Дата"
    .Cell(2, 6).PreferredWidthType = wdPreferredWidthPoints
    .Cell(2, 6).PreferredWidth = CentimetersToPoints(1.2)
    .Cell(3, 1).Range.Text = "Изм."
    .Cell(3, 1).Range.Orientation = wdTextOrientationUpward
    .Cell(3, 1).HeightRule = wdRowHeightExactly
    .Cell(3, 1).Height = CentimetersToPoints(2.5)
    .Cell(3, 1).PreferredWidthType = wdPreferredWidthPoints
    .Cell(3, 1).PreferredWidth = CentimetersToPoints(0.8)
    .Cell(3, 2).Range.Text = "измененных"
    .Cell(3, 2).PreferredWidthType = wdPreferredWidthPoints
    .Cell(3, 2).PreferredWidth = CentimetersToPoints(2)
    .Cell(3, 3).Range.Text = "замененных"
    .Cell(3, 3).PreferredWidthType = wdPreferredWidthPoints
    .Cell(3, 3).PreferredWidth = CentimetersToPoints(2)
    .Cell(3, 4).Range.Text = "новых"
    .Cell(3, 4).PreferredWidthType = wdPreferredWidthPoints
    .Cell(3, 4).PreferredWidth = CentimetersToPoints(2)
    .Cell(3, 5).Range.Text = "аннулиро-ванных"
    .Cell(3, 5).PreferredWidthType = wdPreferredWidthPoints
    .Cell(3, 5).PreferredWidth = CentimetersToPoints(2)
    .Cell(4, 1).PreferredWidth = CentimetersToPoints(0.8)
    .Cell(4, 2).PreferredWidth = CentimetersToPoints(2)
    .Cell(4, 3).PreferredWidth = CentimetersToPoints(2)
    .Cell(4, 4).PreferredWidth = CentimetersToPoints(2)
    .Cell(4, 5).PreferredWidth = CentimetersToPoints(2)
    .Cell(4, 6).PreferredWidth = CentimetersToPoints(2)
    .Cell(4, 7).PreferredWidth = CentimetersToPoints(2.5)
    .Cell(4, 8).PreferredWidth = CentimetersToPoints(2.5)
    .Cell(4, 9).PreferredWidth = CentimetersToPoints(1.5)
    .Cell(4, 10).PreferredWidth = CentimetersToPoints(1.2)
    .Cell(1, 1).Width = CentimetersToPoints(n185)
    .Cell(2, 1).Width = CentimetersToPoints(8.8)
    .Cell(2, 2).Width = CentimetersToPoints(2)
    .Cell(2, 3).Width = CentimetersToPoints(n25)
    .Cell(2, 4).Width = CentimetersToPoints(n25)
    .Cell(2, 5).Width = CentimetersToPoints(1.5)
    .Cell(2, 6).Width = CentimetersToPoints(1.2)
    .Cell(3, 1).Width = CentimetersToPoints(0.8)
    .Cell(3, 2).Width = CentimetersToPoints(2)
    .Cell(3, 3).Width = CentimetersToPoints(2)
    .Cell(3, 4).Width = CentimetersToPoints(2)
    .Cell(3, 5).Width = CentimetersToPoints(2)
    .Cell(3, 6).Width = CentimetersToPoints(2)
    .Cell(3, 7).Width = CentimetersToPoints(n25)
    .Cell(3, 8).Width = CentimetersToPoints(n25)
    .Cell(3, 9).Width = CentimetersToPoints(1.5)
    .Cell(3, 10).Width = CentimetersToPoints(1.2)
    .Cell(4, 1).Width = CentimetersToPoints(0.8)
    .Cell(4, 2).Width = CentimetersToPoints(2)
    .Cell(4, 3).Width = CentimetersToPoints(2)
    .Cell(4, 4).Width = CentimetersToPoints(2)
    .Cell(4, 5).Width = CentimetersToPoints(2)
    .Cell(4, 6).Width = CentimetersToPoints(2)
    .Cell(4, 7).Width = CentimetersToPoints(n25)
    .Cell(4, 8).Width = CentimetersToPoints(n25)
    .Cell(4, 9).Width = CentimetersToPoints(1.5)
    .Cell(4, 10).Width = CentimetersToPoints(1.2)
    .Cell(2, 2).Select
    Selection.MoveDown Unit:=wdLine, Count:=1, Extend:=wdExtend
    Selection.Cells.Merge
    .Cell(2, 3).Select
    Selection.MoveDown Unit:=wdLine, Count:=1, Extend:=wdExtend
    Selection.Cells.Merge
    .Cell(2, 4).Select
    Selection.MoveDown Unit:=wdLine, Count:=1, Extend:=wdExtend
    Selection.Cells.Merge
    .Cell(2, 5).Select
    Selection.MoveDown Unit:=wdLine, Count:=1, Extend:=wdExtend
    Selection.Cells.Merge
    .Cell(2, 6).Select
    Selection.MoveDown Unit:=wdLine, Count:=1, Extend:=wdExtend
    Selection.Cells.Merge
    .Cell(3, 1).HeightRule = wdRowHeightExactly
    .Cell(3, 2).HeightRule = wdRowHeightExactly
    .Cell(3, 3).HeightRule = wdRowHeightExactly
    .Cell(3, 4).HeightRule = wdRowHeightExactly
    .Cell(3, 5).HeightRule = wdRowHeightExactly
    .Cell(3, 1).Height = CentimetersToPoints(2)
    .Cell(3, 2).Height = CentimetersToPoints(2)
    .Cell(3, 3).Height = CentimetersToPoints(2)
    .Cell(3, 4).Height = CentimetersToPoints(2)
    .Cell(3, 5).Height = CentimetersToPoints(2)
    .Cell(2, 1).HeightRule = wdRowHeightExactly
    .Cell(2, 1).Height = CentimetersToPoints(0.5)
    .Cell(4, 1).HeightRule = wdRowHeightExactly
    .Cell(4, 2).HeightRule = wdRowHeightExactly
    .Cell(4, 3).HeightRule = wdRowHeightExactly
    .Cell(4, 4).HeightRule = wdRowHeightExactly
    .Cell(4, 5).HeightRule = wdRowHeightExactly
    .Cell(4, 6).HeightRule = wdRowHeightExactly
    .Cell(4, 7).HeightRule = wdRowHeightExactly
    .Cell(4, 8).HeightRule = wdRowHeightExactly
    .Cell(4, 9).HeightRule = wdRowHeightExactly
    .Cell(4, 10).HeightRule = wdRowHeightExactly
    .Cell(4, 1).Height = CentimetersToPoints(0.5)
    .Cell(4, 2).Height = CentimetersToPoints(0.5)
    .Cell(4, 3).Height = CentimetersToPoints(0.5)
    .Cell(4, 4).Height = CentimetersToPoints(0.5)
    .Cell(4, 5).Height = CentimetersToPoints(0.5)
    .Cell(4, 6).Height = CentimetersToPoints(0.5)
    .Cell(4, 7).Height = CentimetersToPoints(0.5)
    .Cell(4, 8).Height = CentimetersToPoints(0.5)
    .Cell(4, 9).Height = CentimetersToPoints(0.5)
    .Cell(4, 10).Height = CentimetersToPoints(0.5)
  End With
  Selection.Tables(1).Range.Select
  Selection.Style = ActiveDocument.Styles(g_strStyleT2C)
  Selection.Font.Size = 10
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Tables(1).Cell(1, 1).Select
  Selection.Style = ActiveDocument.Styles(g_strStyleT2C)
  Selection.ParagraphFormat.PageBreakBefore = True
  Selection.Tables(1).Cell(4, 1).Select
  Selection.InsertRowsBelow 41
  Selection.Tables(1).PreferredWidthType = wdPreferredWidthPoints
  Selection.Tables(1).PreferredWidth = CentimetersToPoints(18.3)
  Selection.Tables(1).Range.Select
  Selection.Collapse Direction:=wdCollapseEnd
  Selection.Style = ActiveDocument.Styles(g_strStyleAfterT1)
End Sub
Sub InsertTableProgramDoc202()
Dim iNumRows As Integer, iNumColumns As Integer
Dim k
  iNumRows = 2
  iNumColumns = 3
  k = 1
  ActiveDocument.Tables.Add Range:=Selection.Range, _
    NumRows:=iNumRows, _
    NumColumns:=iNumColumns, _
    DefaultTableBehavior:=wdWord9TableBehavior, _
    AutoFitBehavior:=wdAutoFitWindow 'автоподбор по ширине окна (по умолчанию wdAutoFitFixed)
  With Selection.Tables(1)
    .ApplyStyleHeadingRows = True
    .ApplyStyleLastRow = False
    .ApplyStyleFirstColumn = True
    .ApplyStyleLastColumn = False
    .ApplyStyleRowBands = True
    .ApplyStyleColumnBands = False
  End With
  With Selection.Tables(1)
    .TopPadding = CentimetersToPoints(0)
    .BottomPadding = CentimetersToPoints(0)
    .LeftPadding = CentimetersToPoints(0.19)
    .RightPadding = CentimetersToPoints(0.19)
    .Spacing = 0
    .AllowPageBreaks = True
    .AllowAutoFit = False
  End With
  On Error Resume Next
  With Selection.Tables(1)
    .Rows(1).HeightRule = wdRowHeightExactly
    .Rows(1).Height = CentimetersToPoints(1)
    .Rows(2).HeightRule = wdRowHeightExactly
    .Rows(2).Height = CentimetersToPoints(0.7)
    .Cell(1, 1).Range.Text = "Обозначение"
    .Cell(1, 2).Range.Text = "Наименование"
    .Cell(1, 3).Range.Text = "Примечание"
  End With
  If Err.Number <> 0 Then
    MsgBox "Нельзя вставлять таблицу на границе с другими таблицами." & _
      vbCrLf & "Границы столбцов не совпадают, и таблицу нельзя обработать."
    Exit Sub
  End If
  On Error GoTo 0
  Selection.Tables(1).Range.Select
  Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
  Selection.Tables(1).Rows(1).Select
  Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
  Selection.Font.Bold = True
  Selection.Cells(1).LeftPadding = CentimetersToPoints(0)
  Selection.Cells(1).RightPadding = CentimetersToPoints(0)
  Selection.Cells(2).LeftPadding = CentimetersToPoints(0)
  Selection.Cells(2).RightPadding = CentimetersToPoints(0)
  Selection.Cells(3).LeftPadding = CentimetersToPoints(0)
  Selection.Cells(3).RightPadding = CentimetersToPoints(0)
  Selection.Tables(1).AutoFitBehavior (wdAutoFitWindow)
  With Selection.Tables(1)
    .Columns(1).PreferredWidthType = wdPreferredWidthPoints
    .Columns(1).PreferredWidth = CentimetersToPoints(8)
    .Columns(2).PreferredWidthType = wdPreferredWidthPoints
    .Columns(2).PreferredWidth = CentimetersToPoints(7)
    .Columns(3).PreferredWidthType = wdPreferredWidthPoints
    .Columns(3).PreferredWidth = CentimetersToPoints(3)
  End With
  Selection.Tables(1).Rows(2).Select
  Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
  k = 2
  With Selection.Tables(1)
    .Cell(k, 1).Range.Select
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "ДОКУМЕНТАЦИЯ"
    Selection.InsertRowsBelow 2
    .Cell(k, 2).Range.Select
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.Font.Bold = True
    Selection.Font.Underline = True
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 01-ЛУ"
    .Cell(k, 2).Range.Text = "Спецификация"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 12 01"
    .Cell(k, 2).Range.Text = "Текст программы"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 12 01-ЛУ"
    .Cell(k, 2).Range.Text = "Текст программы"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 13 01"
    .Cell(k, 2).Range.Text = "Описание программы"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 13 01-ЛУ"
    .Cell(k, 2).Range.Text = "Описание программы"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 20 01"
    .Cell(k, 2).Range.Text = "Ведомость эксплуатационных"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "документов"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 20 01-ЛУ"
    .Cell(k, 2).Range.Text = "Ведомость эксплуатационных"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "документов"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 30 01"
    .Cell(k, 2).Range.Text = "Формуляр"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 30 01-ЛУ"
    .Cell(k, 2).Range.Text = "Формуляр"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 31 01"
    .Cell(k, 2).Range.Text = "Описание применения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 31 01-ЛУ"
    .Cell(k, 2).Range.Text = "Описание применения"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 32 01"
    .Cell(k, 2).Range.Text = "Руководство системного"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "программиста"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 32 01-ЛУ"
    .Cell(k, 2).Range.Text = "Руководство системного"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "программиста"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 33 01"
    .Cell(k, 2).Range.Text = "Руководство программиста"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 33 01-ЛУ"
    .Cell(k, 2).Range.Text = "Руководство программиста"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 34 01"
    .Cell(k, 2).Range.Text = "Руководство оператора"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 34 01-ЛУ"
    .Cell(k, 2).Range.Text = "Руководство оператора"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 51 01"
    .Cell(k, 2).Range.Text = "Программа и методика"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "испытаний"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 51 01-ЛУ"
    .Cell(k, 2).Range.Text = "Программа и методика"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "испытаний"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 81 01"
    .Cell(k, 2).Range.Text = "Пояснительная записка"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    Selection.TypeText Text:=" 81 01-ЛУ"
    .Cell(k, 2).Range.Text = "Пояснительная записка"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 2).Range.Text = "Лист утверждения"
    Selection.InsertRowsBelow 2
    k = k + 2
    .Cell(k, 2).Range.Text = "Носители данных"
    Selection.InsertRowsBelow 2
    .Cell(k, 2).Range.Select
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.Font.Bold = True
    Selection.Font.Underline = True
    k = k + 2
    .Cell(k, 1).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
    .Cell(k, 2).Range.Text = "Комплекс программ для "
    .Cell(k, 3).Range.Text = "CD-R"
    Selection.InsertRowsBelow 1
    k = k + 1
    .Cell(k, 3).Range.Select
    Selection.Collapse
    Call InsertField("DOCPROPERTY  ""dp_DocDesignation""")
  End With
  Selection.Tables(1).Rows(1).HeadingFormat = True
  Selection.Tables(1).Rows(2).HeadingFormat = True
  Selection.Tables(1).Range.Select
  Selection.Collapse Direction:=wdCollapseEnd
End Sub
Sub TestProgramDoc402()
Dim R As Range
  Set R = ActiveDocument.Range(Start:=Selection.Range.Start, End:=Selection.Range.Start)
  R.Select
End Sub
Sub ProgramDoc202(Optional blnOnlyInfo)
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="Спецификация (ГОСТ 19.202" & VBA.Chr(30) & "78) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 01,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "01" & " – " & "код вида документа (спецификация)."
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .Style = ActiveDocument.Styles(g_strStyleBaseBWT)
  End With
  If Not IsMissing(blnOnlyInfo) Then
    Exit Sub
  End If
  Call InsertTableProgramDoc202
  With Selection
    .Style = ActiveDocument.Styles(g_strStyleAfterT1)
  End With
  Application.ScreenUpdating = True
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
End Sub
Sub ProgramDoc401_12(Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Текст программы (ГОСТ 19.401" & VBA.Chr(30) & "78) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 12 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "12" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Составление информационной части (аннотации и содержания) является необязательным. " & _
      "Для текста программы на исходном языке при наличии аннотации в нее включают краткое описание функций программы."
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.401" & VBA.Chr(30) & "78."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="ТЕКСТ ПРОГРАММЫ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub ProgramDoc505_34(s1 As String, s2 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Руководство оператора (ГОСТ 19.505" & VBA.Chr(30) & "79) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 34 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "34" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Руководство оператора должно содержать информационную часть:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="аннотация;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="содержание."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="Руководство оператора должно содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="назначение программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="условия выполнения программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="выполнение программы;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="сообщения оператору."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документы допускается объединять отдельные " & _
      "разделы или вводить новые (см. п. 1.2 ГОСТ 19.505" & VBA.Chr(30) & "79). Это дает разработчикам пространство для маневра."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="В аннотации следует указать назначение документа и кратко изложить его основную часть."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="В аннотации целесообразно привести следующую фразу: ""Настоящее руководство распространяется исключительно на программу и не заменяет учебную, справочную литературу, руководства от производителя ОС и прочие источники информации, освещающие работу с графическим пользовательским интерфейсом операционной системы""."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.505" & VBA.Chr(30) & "79."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="НАЗНАЧЕНИЕ " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Функциональное назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Эксплуатационное назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Состав функций " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="УСЛОВИЯ ВЫПОЛНЕНИЯ " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Минимальный состав аппаратных средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Минимальный состав программных средств"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Требования к персоналу (пользователю)"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ВЫПОЛНЕНИЕ " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Загрузка и запуск " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Выполнение функции " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Завершение работы " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="СООБЩЕНИЯ ОПЕРАТОРУ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="РЕКОМЕНДАЦИИ ПО ОСВОЕНИЮ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Это необязательный раздел."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub ProgramDoc301_51(s1 As String, s2 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Программа и методика испытаний (ГОСТ 19.301" & VBA.Chr(30) & "79) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 51 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "51" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Составление информационной части (аннотации и содержания) является необязательным."
    .TypeParagraph
    .TypeText Text:="Программа и методика испытаний должна содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="объект испытаний;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="цель испытаний;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="требования к программе;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="требования к программной документации;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="средства и порядок испытаний;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="методы испытаний."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документа допускается вводить дополнительные " & _
      "разделы (см. п. 1.2 ГОСТ 19.301" & VBA.Chr(30) & "79). Это дает разработчикам пространство для маневра. " & _
      "Например, можно добавить раздел ""Результаты эксперимента""."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.301" & VBA.Chr(30) & "79."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="ОБЪЕКТ ИСПЫТАНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Наименование " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Область применения " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Обозначение " & s2
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ЦЕЛЬ ИСПЫТАНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="ТРЕБОВАНИЯ К " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="ТРЕБОВАНИЯ К ПРОГРАММНОЙ ДОКУМЕНТАЦИИ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Состав программной документации, предъявляемой на испытания"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Специальные требования"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Специальные требования указываются, если заданы в ТЗ."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="СРЕДСТВА И ПОРЯДОК ИСПЫТАНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Технические средства, используемые во время испытаний"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Программные средства, используемые во время испытаний"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Порядок проведения испытаний"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="МЕТОДЫ ИСПЫТАНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="РЕЗУЛЬТАТЫ ЭКСПЕРИМЕНТА"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Это необязательный раздел."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
Sub ProgramDoc402_13(s1 As String, Optional blnOnlyInfo)
Dim sTOC As String
  sTOC = "TOC \h \z \t ""h1;1;h2;2;h3;3;h4;4;h5;5;h6;1;bwt_HNoNum1;1;bwt_HNoNum2;1;bwt_HNoNum5;1"""
  Application.ScreenUpdating = False
  Call DefineStylesP
  Call DefineStylesL
  With Selection
    .TypeText Text:="АННОТАЦИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    .TypeText Text:="Описание программы (ГОСТ 19.402" & VBA.Chr(30) & "78) обозначается так:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="A.B.00001-01 13 01-1,"
    .Style = ActiveDocument.Styles(g_strStyleEq1C)
    .TypeParagraph
    .TypeText Text:="где" & vbTab & "13" & " – " & "код вида документа;"
    .Style = ActiveDocument.Styles(g_strStyleBT_NoInd)
    .TypeParagraph
    .TypeText Text:="01-1" & " – " & "номер документа данного вида и номер части документа " & _
      "(не знаю, всегда ли надо это указывать)."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Описание программы должно содержать информационную часть:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="аннотация;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="содержание."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="Описание программы должно содержать следующие разделы:"
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="общие сведения;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="функциональное назначение;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="описание логической структуры;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="используемые технические средства;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="вызов и загрузка;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="входные данные;"
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="выходные данные."
    .Style = ActiveDocument.Styles(g_strStyleL1Bullet7)
    .TypeParagraph
    .TypeText Text:="В зависимости от особенностей документы допускается объединять отдельные " & _
      "разделы или вводить новые (см. п. 3 ГОСТ 19.402" & VBA.Chr(30) & "78). Это дает разработчикам пространство для маневра."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="В аннотации следует указать назначение документа и кратко изложить его основную часть."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    .TypeText Text:="Оформление настоящего документа произведено в соответствии с ГОСТ 19.402" & VBA.Chr(30) & "78."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    If Not IsMissing(blnOnlyInfo) Then
      Exit Sub
    End If
    .TypeParagraph
    .TypeText Text:="СОДЕРЖАНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum3)
    .TypeParagraph
    Call InsertField(sTOC)
    .TypeText Text:="ОБЩИЕ СВЕДЕНИЯ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Обозначение и наименование " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Программное обеспечение, необходимое для функционирования " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Языки программирования"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ФУНКЦИОНАЛЬНОЕ НАЗНАЧЕНИЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Назначение " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Функциональные ограничения на применение"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ОПИСАНИЕ ЛОГИЧЕСКОЙ СТРУКТУРЫ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Структура " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Связи между составными частями " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Описание функций составных частей"
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="Алгоритм " & s1
    .Style = ActiveDocument.Styles(g_strStyleHeading2)
    .TypeParagraph
    .TypeText Text:="ИСПОЛЬЗУЕМЫЕ ТЕХНИЧЕСКИЕ СРЕДСТВА"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="ВЫЗОВ И ЗАГРУЗКА"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="ВХОДНЫЕ ДАННЫЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="ВЫХОДНЫЕ ДАННЫЕ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="РЕКОМЕНДАЦИИ ПО ИСПОЛЬЗОВАНИЮ"
    .Style = ActiveDocument.Styles(g_strStyleHeading1)
    .TypeParagraph
    .TypeText Text:="Это необязательный раздел."
    .Style = ActiveDocument.Styles(g_strStyleBT)
    .TypeParagraph
    Selection.TypeText Text:=VBA.Chr(11) & "(обязательное)" & VBA.Chr(11) & "Название"
    .Style = ActiveDocument.Styles(g_strStyleAppendixHeading1)
    .TypeParagraph
    .TypeText Text:="Слово ""обязательное"" или ""справочное"" обозначает тип приложения и является обязательным для каждого приложения."
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ ТЕРМИНОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="ПЕРЕЧЕНЬ СИМВОЛОВ И ЧИСЛОВЫХ КОЭФФИЦИЕНТОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
    .TypeParagraph
    .TypeText Text:="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    .Style = ActiveDocument.Styles(g_strStyleHNoNum1)
  End With
  If KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL) Then
    Call OptionsApplyHeadings("1-6")
  End If
  Call UpdateAllFieldsOnSteroids(True)
  Application.ScreenUpdating = True
End Sub
