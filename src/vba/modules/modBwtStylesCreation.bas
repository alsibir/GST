Attribute VB_Name = "modBwtStylesCreation"
' Назначение — Создание наборов стилей и шаблонов нумерации для вариантов оформления ГСТ.
' Вход — Выбранный профиль документа, кегль и параметры соответствующей процедуры.
' Обработка — Координирует создание стилей и списков, настраивает позиции номеров и табуляцию,
'   исправляет связи и псевдонимы стилей.
' Выход — В активном документе доступны стили и схемы нумерации выбранного профиля.
Option Explicit
Option Private Module
Public g_blnESPD As Boolean
Public g_blnStrictESPD As Boolean
Public g_blnAllHeadingsBold As Boolean
Public g_blnPageBreakBefore As Boolean
Public g_blnReportRV As Boolean
Public g_blnReport As Boolean
Public g_blnFontSizePlus As Boolean
Public g_blnSTO As Boolean
Sub BWT7_RepairHeadingAlias()
  Call DefineStylesP
  ActiveDocument.Styles(wdStyleHeading1).NameLocal = "h1"
  ActiveDocument.Styles(wdStyleHeading2).NameLocal = "h2"
  ActiveDocument.Styles(wdStyleHeading3).NameLocal = "h3"
  ActiveDocument.Styles(wdStyleHeading4).NameLocal = "hh1"
  ActiveDocument.Styles(wdStyleHeading5).NameLocal = "hh2"
  ActiveDocument.Styles(wdStyleHeading6).NameLocal = "h6"
  ActiveDocument.Styles(wdStyleHeading7).NameLocal = "h7"
  ActiveDocument.Styles(wdStyleHeading8).NameLocal = "hh6"
  ActiveDocument.Styles(wdStyleHeading9).NameLocal = "hh7"
  ActiveDocument.Styles(wdStyleNormal).NameLocal = " "
  ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal = " "
  ActiveDocument.Styles(wdStyleFootnoteText).NameLocal = " "
End Sub
Sub DeleteHeadingAlias()
  On Error Resume Next
  ActiveDocument.Styles(wdStyleHeading1).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading2).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading3).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading4).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading5).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading6).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading7).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading8).NameLocal = " "
  ActiveDocument.Styles(wdStyleHeading9).NameLocal = " "
  ActiveDocument.Styles(wdStyleNormal).NameLocal = " "
  ActiveDocument.Styles(wdStyleDefaultParagraphFont).NameLocal = " "
  ActiveDocument.Styles(wdStyleFootnoteText).NameLocal = " "
  On Error GoTo 0
End Sub
Sub DeleteBWT6CharacterStyles()
  On Error Resume Next
  With ActiveDocument
    .Styles("bwt__Char1").Delete
    .Styles("bwt__Char2").Delete
    .Styles("bwt__Char3").Delete
    .Styles("bwt__Char4").Delete
  End With
End Sub
Sub Create_ESKD_bwt_List_AltHeadings(blnListnum As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltHeadings", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    If blnListnum Then .NumberFormat = "%1  " Else .NumberFormat = "%1 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    With .Font
      .Bold = wdUndefined
      .Italic = wdUndefined
      .StrikeThrough = wdUndefined
      .Subscript = wdUndefined
      .Superscript = wdUndefined
      .Shadow = wdUndefined
      .Outline = wdUndefined
      .Emboss = wdUndefined
      .Engrave = wdUndefined
      .AllCaps = wdUndefined
      .Hidden = wdUndefined
      .Underline = wdUndefined
      .Color = wdUndefined
      .Size = wdUndefined
      .Animation = wdUndefined
      .DoubleStrikeThrough = wdUndefined
      .Name = ""
    End With
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    If blnListnum Then .NumberFormat = "%1.%2  " Else .NumberFormat = "%1.%2 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    If blnListnum Then .NumberFormat = "%1.%2.%3  " Else .NumberFormat = "%1.%2.%3 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4  " Else .NumberFormat = "%1.%2.%3.%4 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    If blnListnum Then .NumberFormat = "%5)  " Else .NumberFormat = "%5) "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleLowercaseRussian
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    If blnListnum Then .NumberFormat = "%6  " Else .NumberFormat = "%6 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "Lvl 7"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "Lvl 8"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "Lvl 9 (AltHeadings)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_AltHeadings"
  ActiveDocument.Styles("bwt_List_AltHeadings").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub Create_ESKD_bwt_List_AltAppendices(blnListnum As Boolean, Optional blnCAPS As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltAppendices", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    If blnCAPS Then .NumberFormat = "ПРИЛОЖЕНИЕ %1" Else .NumberFormat = "Приложение %1"
    .TrailingCharacter = wdTrailingNone
    .NumberStyle = wdListNumberStyleUppercaseRussian
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    If blnListnum Then .NumberFormat = "%1.%2  " Else .NumberFormat = "%1.%2 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    If blnListnum Then .NumberFormat = "%1.%2.%3  " Else .NumberFormat = "%1.%2.%3 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4  " Else .NumberFormat = "%1.%2.%3.%4 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4.%5  " Else .NumberFormat = "%1.%2.%3.%4.%5 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    If blnListnum Then .NumberFormat = "%6  " Else .NumberFormat = "%6 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "Lvl 7"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "Lvl 8"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "Lvl 9 (AltAppendices)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_AltAppendices"
  ActiveDocument.Styles("bwt_List_AltAppendices").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub Create_ESKD_bwt_List_AltMain(blnEnglish As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltMain", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    .NumberFormat = "%1-"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    .NumberFormat = "%2)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    .NumberFormat = "%3)"
    .TrailingCharacter = wdTrailingTab
    If blnEnglish Then
      .NumberStyle = wdListNumberStyleLowercaseLetter
    Else
      .NumberStyle = wdListNumberStyleLowercaseRussian
    End If
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    .NumberFormat = "Lvl 4"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = CentimetersToPoints(5)
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    .NumberFormat = "Lvl 5 (LAltMain)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = CentimetersToPoints(5)
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    .NumberFormat = "Lvl 6"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "-"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 6
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "%8)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "%9)"
    .TrailingCharacter = wdTrailingTab
    If blnEnglish Then
      .NumberStyle = wdListNumberStyleLowercaseLetter
    Else
      .NumberStyle = wdListNumberStyleLowercaseRussian
    End If
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_LAltMain"
  ActiveDocument.Styles("bwt_List_AltMain").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub Create_ESKD_bwt_List_AltX(blnEnglish As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltX", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    .NumberFormat = "Пользовательский"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    .NumberFormat = "–"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    .NumberFormat = "–"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    .NumberFormat = "Lvl 4"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = CentimetersToPoints(5)
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    .NumberFormat = "Lvl 5 (LAltX)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = CentimetersToPoints(5)
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    .NumberFormat = "Lvl 6"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "%7)"
    .TrailingCharacter = wdTrailingTab
    If blnEnglish Then
      .NumberStyle = wdListNumberStyleLowercaseLetter
    Else
      .NumberStyle = wdListNumberStyleLowercaseRussian
    End If
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 6
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "%8)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "-"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_LAltX"
  ActiveDocument.Styles("bwt_List_AltX").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub Create_Eng_bwt_List_AltHeadings(blnListnum As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltHeadings", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    If blnListnum Then .NumberFormat = "%1  " Else .NumberFormat = "%1 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    With .Font
      .Bold = wdUndefined
      .Italic = wdUndefined
      .StrikeThrough = wdUndefined
      .Subscript = wdUndefined
      .Superscript = wdUndefined
      .Shadow = wdUndefined
      .Outline = wdUndefined
      .Emboss = wdUndefined
      .Engrave = wdUndefined
      .AllCaps = wdUndefined
      .Hidden = wdUndefined
      .Underline = wdUndefined
      .Color = wdUndefined
      .Size = wdUndefined
      .Animation = wdUndefined
      .DoubleStrikeThrough = wdUndefined
      .Name = ""
    End With
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    If blnListnum Then .NumberFormat = "%1.%2  " Else .NumberFormat = "%1.%2 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    If blnListnum Then .NumberFormat = "%1.%2.%3  " Else .NumberFormat = "%1.%2.%3 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4  " Else .NumberFormat = "%1.%2.%3.%4 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    If blnListnum Then .NumberFormat = "%5)  " Else .NumberFormat = "%5) "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleLowercaseLetter
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    If blnListnum Then .NumberFormat = "%6  " Else .NumberFormat = "%6 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "Lvl 7"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "Lvl 8"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "Lvl 9 (AltHeadings)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_AltHeadings"
  ActiveDocument.Styles("bwt_List_AltHeadings").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub Create_Eng_bwt_List_AltAppendices(blnListnum As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltAppendices", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    .NumberFormat = "Appendix %1"
    .TrailingCharacter = wdTrailingNone
    .NumberStyle = wdListNumberStyleUppercaseLetter
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    If blnListnum Then .NumberFormat = "%1.%2  " Else .NumberFormat = "%1.%2 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    If blnListnum Then .NumberFormat = "%1.%2.%3  " Else .NumberFormat = "%1.%2.%3 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4  " Else .NumberFormat = "%1.%2.%3.%4 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4.%5  " Else .NumberFormat = "%1.%2.%3.%4.%5 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    If blnListnum Then .NumberFormat = "%6  " Else .NumberFormat = "%6 "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "Lvl 7"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "Lvl 8"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "Lvl 9 (AltAppendices)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_AltAppendices"
  ActiveDocument.Styles("bwt_List_AltAppendices").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub Create_ESPD_bwt_List_AltHeadings(blnListnum As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltHeadings", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    If blnListnum Then .NumberFormat = "%1.  " Else .NumberFormat = "%1. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    With .Font
      .Bold = wdUndefined
      .Italic = wdUndefined
      .StrikeThrough = wdUndefined
      .Subscript = wdUndefined
      .Superscript = wdUndefined
      .Shadow = wdUndefined
      .Outline = wdUndefined
      .Emboss = wdUndefined
      .Engrave = wdUndefined
      .AllCaps = wdUndefined
      .Hidden = wdUndefined
      .Underline = wdUndefined
      .Color = wdUndefined
      .Size = wdUndefined
      .Animation = wdUndefined
      .DoubleStrikeThrough = wdUndefined
      .Name = ""
    End With
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    If blnListnum Then .NumberFormat = "%1.%2.  " Else .NumberFormat = "%1.%2. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    If blnListnum Then .NumberFormat = "%1.%2.%3.  " Else .NumberFormat = "%1.%2.%3. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4.  " Else .NumberFormat = "%1.%2.%3.%4. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    If blnListnum Then .NumberFormat = "%5)  " Else .NumberFormat = "%5) "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    If blnListnum Then .NumberFormat = "%6.  " Else .NumberFormat = "%6. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "Lvl 7"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "Lvl 8"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "Lvl 9 (AltHeadings)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_AltHeadings"
  ActiveDocument.Styles("bwt_List_AltHeadings").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub Create_ESPD_bwt_List_AltAppendices(blnListnum As Boolean, Optional blnArabic As Boolean)
  Selection.ClearParagraphAllFormatting
Dim iNumOfLT As Integer
  ActiveDocument.Styles.Add Name:="bwt_List_AltAppendices", Type:=wdStyleTypeList
  iNumOfLT = ActiveDocument.ListTemplates.Count
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(1)
    .NumberFormat = "ПРИЛОЖЕНИЕ %1"
    .TrailingCharacter = wdTrailingNone
    If blnArabic Then .NumberStyle = wdListNumberStyleArabic Else .NumberStyle = wdListNumberStyleUppercaseRussian
    .NumberPosition = CentimetersToPoints(0)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 0
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(2)
    If blnListnum Then .NumberFormat = "%1.%2.  " Else .NumberFormat = "%1.%2. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(3)
    If blnListnum Then .NumberFormat = "%1.%2.%3.  " Else .NumberFormat = "%1.%2.%3. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 2
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(4)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4.  " Else .NumberFormat = "%1.%2.%3.%4. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 3
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(5)
    If blnListnum Then .NumberFormat = "%1.%2.%3.%4.%5.  " Else .NumberFormat = "%1.%2.%3.%4.%5. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 4
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(6)
    If blnListnum Then .NumberFormat = "%6.  " Else .NumberFormat = "%6. "
    .TrailingCharacter = wdTrailingSpace
    .NumberStyle = wdListNumberStyleArabic
    .NumberPosition = CentimetersToPoints(1.25)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(0)
    .TabPosition = wdUndefined
    .ResetOnHigher = 5
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(7)
    .NumberFormat = "Lvl 7"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 1
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(8)
    .NumberFormat = "Lvl 8"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 7
    .StartAt = 1
    .LinkedStyle = ""
  End With
  With ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT).ListLevels(9)
    .NumberFormat = "Lvl 9 (AltAppendices)"
    .TrailingCharacter = wdTrailingTab
    .NumberStyle = wdListNumberStyleNone
    .NumberPosition = CentimetersToPoints(5)
    .Alignment = wdListLevelAlignLeft
    .TextPosition = CentimetersToPoints(5)
    .TabPosition = wdUndefined
    .ResetOnHigher = 8
    .StartAt = 1
    .LinkedStyle = ""
  End With
  ActiveDocument.ListTemplates(iNumOfLT).Name = "BWT_AltAppendices"
  ActiveDocument.Styles("bwt_List_AltAppendices").LinkToListTemplate ListTemplate:=ListGalleries(wdOutlineNumberGallery).ListTemplates(iNumOfLT)
End Sub
Sub ChangeListTemplateNumberPosition( _
  nNumberPosition As Single, _
  nTextPosition As Single, _
  nTabPosition As Single, _
  Optional iHeadings)
If IsMissing(iHeadings) Then iHeadings = 1
Dim LT As ListTemplate
Dim i As Integer
  For Each LT In ActiveDocument.ListTemplates
    If LT.Name = "BWT_Headings" Or LT.Name = "BWT_AltHeadings" Then
      For i = iHeadings To 6
        With LT.ListLevels(i)
          .NumberPosition = CentimetersToPoints(nNumberPosition)
          .TextPosition = CentimetersToPoints(nTextPosition)
        End With
      Next i
    ElseIf LT.Name = "BWT_Appendices" Or LT.Name = "BWT_AltAppendices" Then
      For i = 2 To 6
        With LT.ListLevels(i)
          .NumberPosition = CentimetersToPoints(nNumberPosition)
          .TextPosition = CentimetersToPoints(nTextPosition)
        End With
      Next i
    ElseIf LT.Name = "BWT_LBullet" Then
      With LT.ListLevels(7)
        .NumberPosition = CentimetersToPoints(nNumberPosition)
        .TextPosition = CentimetersToPoints(nTextPosition)
        .TabPosition = CentimetersToPoints(nTabPosition)
      End With
      With LT.ListLevels(8)
        .NumberPosition = CentimetersToPoints(nTabPosition)
        .TextPosition = CentimetersToPoints(nNumberPosition)
        .TabPosition = CentimetersToPoints(nTabPosition + nTabPosition - nNumberPosition)
      End With
      With LT.ListLevels(9)
        .NumberPosition = CentimetersToPoints(nTabPosition + nTabPosition - nNumberPosition)
        .TextPosition = CentimetersToPoints(nTabPosition)
        .TabPosition = CentimetersToPoints(nTabPosition + nTabPosition - nNumberPosition + nTabPosition - nNumberPosition)
      End With
    End If
  Next
End Sub
Sub DeleteListTemplateLinkedStyleBWT64()
Dim i As Integer
Dim LT As ListTemplate
  For Each LT In ActiveDocument.ListTemplates
    Select Case LT.Name
      Case "BWT_Headings"
        For i = 1 To 9
          LT.ListLevels(i).LinkedStyle = ""
        Next i
      Case "BWT_Appendices"
        For i = 1 To 9
          LT.ListLevels(i).LinkedStyle = ""
        Next i
      Case "BWT_AltHeadings"
        For i = 1 To 9
          LT.ListLevels(i).LinkedStyle = ""
        Next i
      Case "BWT_AltAppendices"
        For i = 1 To 9
          LT.ListLevels(i).LinkedStyle = ""
        Next i
      Case "BWT_LBullet"
        LT.ListLevels(7).LinkedStyle = ""
        LT.ListLevels(8).LinkedStyle = ""
        LT.ListLevels(9).LinkedStyle = ""
    End Select
  Next
End Sub
Sub ChangeListTemplateLinkedStyleBWT64(blnListnum As Boolean)
  Call DefineStylesP
  Call DefineStylesL
Dim i As Integer
Dim LT As ListTemplate
  If blnListnum = True Then
    For Each LT In ActiveDocument.ListTemplates
      Select Case LT.Name
        Case "BWT_Headings"
          For i = 1 To 9
            LT.ListLevels(i).LinkedStyle = ""
          Next i
        Case "BWT_Appendices"
          For i = 1 To 9
            LT.ListLevels(i).LinkedStyle = ""
          Next i
        Case "BWT_AltHeadings"
          For i = 1 To 9
            LT.ListLevels(i).LinkedStyle = ""
          Next i
        Case "BWT_AltAppendices"
          For i = 1 To 9
            LT.ListLevels(i).LinkedStyle = ""
          Next i
        Case "BWT_LBullet"
          LT.ListLevels(7).LinkedStyle = g_strStyleL1Bullet7
          LT.ListLevels(8).LinkedStyle = g_strStyleL1Bullet8
          LT.ListLevels(9).LinkedStyle = g_strStyleL1Bullet9
      End Select
    Next
  Else
    For Each LT In ActiveDocument.ListTemplates
      Select Case LT.Name
        Case "BWT_Headings"
          LT.ListLevels(1).LinkedStyle = g_strStyleHeading1
          LT.ListLevels(2).LinkedStyle = g_strStyleHeading2
          LT.ListLevels(3).LinkedStyle = g_strStyleHeading3
          LT.ListLevels(4).LinkedStyle = g_strStyleHeading4
          LT.ListLevels(5).LinkedStyle = g_strStyleHeading5
          LT.ListLevels(6).LinkedStyle = g_strStyleHeading6
          LT.ListLevels(7).LinkedStyle = ""
          LT.ListLevels(8).LinkedStyle = ""
          LT.ListLevels(9).LinkedStyle = ""
        Case "BWT_Appendices"
          LT.ListLevels(1).LinkedStyle = g_strStyleAppendixHeading1
          LT.ListLevels(2).LinkedStyle = g_strStyleAppendixHeading2
          LT.ListLevels(3).LinkedStyle = g_strStyleAppendixHeading3
          LT.ListLevels(4).LinkedStyle = g_strStyleAppendixHeading4
          LT.ListLevels(5).LinkedStyle = g_strStyleAppendixHeading5
          LT.ListLevels(6).LinkedStyle = g_strStyleAppendixHeading6
          LT.ListLevels(7).LinkedStyle = ""
          LT.ListLevels(8).LinkedStyle = ""
          LT.ListLevels(9).LinkedStyle = ""
        Case "BWT_AltHeadings"
          LT.ListLevels(1).LinkedStyle = g_strStyleHISA1
          LT.ListLevels(2).LinkedStyle = g_strStyleHISA2
          LT.ListLevels(3).LinkedStyle = g_strStyleHISA3
          LT.ListLevels(4).LinkedStyle = g_strStyleHISA4
          LT.ListLevels(5).LinkedStyle = g_strStyleHISA5
          LT.ListLevels(6).LinkedStyle = g_strStyleHISA6
          LT.ListLevels(7).LinkedStyle = ""
          LT.ListLevels(8).LinkedStyle = ""
          LT.ListLevels(9).LinkedStyle = ""
        Case "BWT_AltAppendices"
          LT.ListLevels(1).LinkedStyle = g_strStyleAHISA1
          LT.ListLevels(2).LinkedStyle = g_strStyleAHISA2
          LT.ListLevels(3).LinkedStyle = g_strStyleAHISA3
          LT.ListLevels(4).LinkedStyle = g_strStyleAHISA4
          LT.ListLevels(5).LinkedStyle = g_strStyleAHISA5
          LT.ListLevels(6).LinkedStyle = g_strStyleAHISA6
          LT.ListLevels(7).LinkedStyle = ""
          LT.ListLevels(8).LinkedStyle = ""
          LT.ListLevels(9).LinkedStyle = ""
        Case "BWT_LBullet"
          LT.ListLevels(7).LinkedStyle = g_strStyleL1Bullet7
          LT.ListLevels(8).LinkedStyle = g_strStyleL1Bullet8
          LT.ListLevels(9).LinkedStyle = g_strStyleL1Bullet9
      End Select
    Next
  End If
End Sub
Public Sub ChangeTableStylebwt_Grid_Invisible()
  ActiveDocument.Styles("bwt_Grid_Invisible").Table.AllowBreakAcrossPage = False
End Sub
Public Sub TestTabStops()
  Dim LM, RM, PW
  Dim nTab
  Dim nTabTOC
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  nTab = PointsToCentimeters(PW - LM - RM)
  nTabTOC = nTab - 0.02
  Dim sStyle As String
  sStyle = "_Test"
  Dim iTabCount As Integer
  Dim k As Integer
  iTabCount = ActiveDocument.Styles(sStyle).ParagraphFormat.TabStops.Count
  Debug.Print iTabCount
  For k = iTabCount To 1 Step -1
    If ActiveDocument.Styles(sStyle).ParagraphFormat.TabStops.Item(k).Alignment <> wdAlignTabLeft Then
      ActiveDocument.Styles(sStyle).ParagraphFormat.TabStops.Item(k).Clear
    End If
  Next k
  Call BwtAddTabStop(sStyle, nTabTOC, wdAlignTabRight)
End Sub
Public Sub CreateBuildinTOCTabstops()
  Dim nTab
  Dim nTabTOC
  Dim LM, RM, PW
  Call DefineStylesP
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  nTab = PointsToCentimeters(PW - LM - RM)
  nTabTOC = nTab - 0.02
  Dim iTabCount As Integer
  Dim i As Integer
  Dim j As Integer
  Dim B(1 To 6) As String
  B(1) = ActiveDocument.Styles(wdStyleTOC1).NameLocal
  B(2) = ActiveDocument.Styles(wdStyleTOC2).NameLocal
  B(3) = ActiveDocument.Styles(wdStyleTOC3).NameLocal
  B(4) = ActiveDocument.Styles(wdStyleTOC4).NameLocal
  B(5) = ActiveDocument.Styles(wdStyleTOC5).NameLocal
  B(6) = ActiveDocument.Styles(wdStyleTOC6).NameLocal
  For i = 1 To 6
    iTabCount = ActiveDocument.Styles(B(i)).ParagraphFormat.TabStops.Count
    For j = iTabCount To 1 Step -1
      If ActiveDocument.Styles(B(i)).ParagraphFormat.TabStops.Item(j).Alignment <> wdAlignTabLeft Then
        ActiveDocument.Styles(B(i)).ParagraphFormat.TabStops.Item(j).Clear
      End If
    Next j
    Call BwtAddTabStop(B(i), nTabTOC, wdAlignTabRight, wdTabLeaderDots)
  Next i
End Sub
Public Sub CreateEquationTabstops()
  Dim nTab
  Dim nTabTOC
  Dim LM, RM, PW
  Call DefineStylesP
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  nTab = PointsToCentimeters(PW - LM - RM)
  nTabTOC = nTab - 0.02
  Dim nTabA3h, nTabA3v
  nTabA3h = 42 - PointsToCentimeters(LM + RM)
  nTabA3v = 29.7 - PointsToCentimeters(LM + RM)
  On Error Resume Next
  With ActiveDocument
    .Styles(g_strStyleHF).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleHeader).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleFooter).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleEq1L).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleEq2L).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleEq1C).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleEq2C).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleEq1I).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleEq2I).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleBwtHeaderA3h).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleBwtHeaderA3v).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleBwtHeaderA4v).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleBwtFooterA3h).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleBwtFooterA3v).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStyleBwtFooterA4v).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStylePDHeaderA3h).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStylePDHeaderA3v).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStylePDHeaderA4v).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStylePDFooterA3h).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStylePDFooterA3v).ParagraphFormat.TabStops.ClearAll
    .Styles(g_strStylePDFooterA4v).ParagraphFormat.TabStops.ClearAll
  End With
  Call BwtAddTabStop(g_strStyleHF, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleHeader, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleFooter, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleEq1L, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleEq2L, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleEq1C, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleEq2C, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleEq1I, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleEq2I, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleBwtHeaderA3h, nTabA3h, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleBwtHeaderA3v, nTabA3v, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleBwtHeaderA4v, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleBwtFooterA3h, nTabA3h, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleBwtFooterA3v, nTabA3v, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleBwtFooterA4v, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStylePDHeaderA3h, nTabA3h, wdAlignTabRight)
  Call BwtAddTabStop(g_strStylePDHeaderA3v, nTabA3v, wdAlignTabRight)
  Call BwtAddTabStop(g_strStylePDHeaderA4v, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStylePDFooterA3h, nTabA3h, wdAlignTabRight)
  Call BwtAddTabStop(g_strStylePDFooterA3v, nTabA3v, wdAlignTabRight)
  Call BwtAddTabStop(g_strStylePDFooterA4v, nTab, wdAlignTabRight)
  Call BwtAddTabStop(g_strStyleHF, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleHeader, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleFooter, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleEq1C, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleEq2C, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleBwtHeaderA3h, nTabA3h / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleBwtHeaderA3v, nTabA3v / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleBwtHeaderA4v, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleBwtFooterA3h, nTabA3h / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleBwtFooterA3v, nTabA3v / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleBwtFooterA4v, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStylePDHeaderA3h, nTabA3h / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStylePDHeaderA3v, nTabA3v / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStylePDHeaderA4v, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStylePDFooterA3h, nTabA3h / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStylePDFooterA3v, nTabA3v / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStylePDFooterA4v, nTab / 2, wdAlignTabCenter)
  On Error GoTo 0
  Dim iTabCount As Integer
  Dim i As Integer
  Dim j As Integer
  Dim A(1 To 7) As String
  A(1) = g_strStyleBwtTOC1
  A(2) = g_strStyleBwtTOC2
  A(3) = g_strStyleBwtTOC3
  A(4) = g_strStyleBwtTOC4
  A(5) = g_strStyleBwtTOC5
  A(6) = g_strStyleBwtTOCA1ru
  A(7) = g_strStyleBwtTOCA1en
  For i = 1 To 7
    iTabCount = ActiveDocument.Styles(A(i)).ParagraphFormat.TabStops.Count
    For j = iTabCount To 1 Step -1
      If ActiveDocument.Styles(A(i)).ParagraphFormat.TabStops.Item(j).Alignment <> wdAlignTabLeft Then
        ActiveDocument.Styles(A(i)).ParagraphFormat.TabStops.Item(j).Clear
      End If
    Next j
    Call BwtAddTabStop(A(i), nTabTOC, wdAlignTabRight, wdTabLeaderDots)
  Next i
End Sub
Public Sub CreateStylesCompact_12()
  g_blnFontSizePlus = False
  Call CreateStylesP1_Compact(12, 0.75)
  Call CreateStylesL1_Compact(12, 0.75)
  Call CreateStylesHAH_Compact(12, 0.75)
  g_blnFontSizePlus = False
End Sub
Public Sub CreateStylesCompact_14()
  g_blnFontSizePlus = False
  Call CreateStylesP1_Compact(14, 1)
  Call CreateStylesL1_Compact(14, 1)
  Call CreateStylesHAH_Compact(14, 1)
  g_blnFontSizePlus = False
End Sub
Public Sub CreateStylesBWT_12()
  g_blnFontSizePlus = True
  Call CreateStylesP(12, 1.25)
  Call CreateStylesL(12, 1.25)
  Call CreateStylesHAH_BWT(12, 1.25)
  g_blnFontSizePlus = False
End Sub
Public Sub CreateStylesBWT_14()
  g_blnFontSizePlus = True
  Call CreateStylesP(14, 1.25)
  Call CreateStylesL(14, 1.25)
  Call CreateStylesHAH_BWT(14, 1.25)
  g_blnFontSizePlus = False
End Sub
Public Sub CreateStylesPZ_12()
  g_blnFontSizePlus = True
  g_blnAllHeadingsBold = True
  Call CreateStylesP(12, 1.25)
  Call CreateStylesL(12, 1.25)
  Call CreateStylesHAH_PZ(12, 1.25)
  g_blnFontSizePlus = False
  g_blnAllHeadingsBold = False
End Sub
Public Sub CreateStylesPZ_14()
  g_blnFontSizePlus = True
  g_blnAllHeadingsBold = True
  Call CreateStylesP(14, 1.25)
  Call CreateStylesL(14, 1.25)
  Call CreateStylesHAH_PZ(14, 1.25)
  g_blnFontSizePlus = False
  g_blnAllHeadingsBold = False
End Sub
Public Sub CreateStylesSTO_12()
  g_blnSTO = True
  g_blnFontSizePlus = False
  g_blnAllHeadingsBold = True
  Call CreateStylesP(12, 1.25)
  Call CreateStylesL(12, 1.25)
  Call CreateStylesHAH_PZ(12, 1.25)
  g_blnAllHeadingsBold = False
  g_blnFontSizePlus = False
  g_blnSTO = False
End Sub
Public Sub CreateStylesSTO_14()
  g_blnSTO = True
  g_blnFontSizePlus = False
  g_blnAllHeadingsBold = True
  Call CreateStylesP(14, 1.25)
  Call CreateStylesL(14, 1.25)
  Call CreateStylesHAH_PZ(14, 1.25)
  g_blnAllHeadingsBold = False
  g_blnFontSizePlus = False
  g_blnSTO = False
End Sub
Public Sub CreateStylesNTO2017_12()
  g_blnReport = True
  g_blnFontSizePlus = True
  g_blnAllHeadingsBold = False
  Call CreateStylesP(12, 1.25)
  Call CreateStylesL(12, 1.25)
  Call CreateStylesHAH_NTO(12, 1.25)
  g_blnAllHeadingsBold = False
  g_blnFontSizePlus = False
  g_blnReport = False
End Sub
Public Sub CreateStylesNTO2017_14()
  g_blnReport = True
  g_blnFontSizePlus = True
  g_blnAllHeadingsBold = False
  Call CreateStylesP(14, 1.25)
  Call CreateStylesL(14, 1.25)
  Call CreateStylesHAH_NTO(14, 1.25)
  g_blnAllHeadingsBold = False
  g_blnFontSizePlus = False
  g_blnReport = False
End Sub
Public Sub CreateStylesReportRV_12()
  g_blnFontSizePlus = True
  g_blnReportRV = True
  g_blnAllHeadingsBold = False
  Call CreateStylesP(12, 1.25)
  Call CreateStylesL(12, 1.25)
  Call CreateStylesHAH_NTO(12, 1.25)
  g_blnFontSizePlus = False
  g_blnReportRV = False
  g_blnAllHeadingsBold = False
End Sub
Public Sub CreateStylesReportRV_14()
  g_blnFontSizePlus = True
  g_blnReportRV = True
  g_blnAllHeadingsBold = False
  Call CreateStylesP(14, 1.25)
  Call CreateStylesL(14, 1.25)
  Call CreateStylesHAH_NTO(14, 1.25)
  g_blnFontSizePlus = False
  g_blnReportRV = False
  g_blnAllHeadingsBold = False
End Sub
Public Sub CreateStylesICD_12()
  g_blnFontSizePlus = True
  g_blnAllHeadingsBold = True
  Call CreateStylesP(12, 1.25)
  Call CreateStylesL(12, 1.25)
  Call CreateStylesHAH_PZ(12, 1.25)
  g_blnFontSizePlus = False
  g_blnAllHeadingsBold = False
End Sub
Public Sub CreateStylesICD_14()
  g_blnFontSizePlus = True
  g_blnAllHeadingsBold = True
  Call CreateStylesP(14, 1.25)
  Call CreateStylesL(14, 1.25)
  Call CreateStylesHAH_PZ(14, 1.25)
  g_blnFontSizePlus = False
  g_blnAllHeadingsBold = False
End Sub
Public Sub CreateStylesEspdA_12()
  g_blnFontSizePlus = False
  g_blnESPD = True
  Call CreateStylesP1(12, 1.25)
  Call CreateStylesL1(12, 1.25)
  Call CreateStylesHAH_ESPD(12, 1.25)
  g_blnFontSizePlus = False
  g_blnESPD = False
End Sub
Public Sub CreateStylesEspdA_14()
  g_blnFontSizePlus = False
  g_blnESPD = True
  Call CreateStylesP1(14, 1.25)
  Call CreateStylesL1(14, 1.25)
  Call CreateStylesHAH_ESPD(14, 1.25)
  g_blnFontSizePlus = False
  g_blnESPD = False
End Sub
Public Sub CreateStylesEspd1_12()
  g_blnFontSizePlus = False
  g_blnESPD = True
  g_blnStrictESPD = True
  Call CreateStylesP1(12, 1.25)
  Call CreateStylesL1(12, 1.25)
  Call CreateStylesHAH_ESPD(12, 1.25)
  g_blnFontSizePlus = False
  g_blnESPD = False
  g_blnStrictESPD = False
End Sub
Public Sub CreateStylesEspd1_14()
  g_blnFontSizePlus = False
  g_blnESPD = True
  g_blnStrictESPD = True
  Call CreateStylesP1(14, 1.25)
  Call CreateStylesL1(14, 1.25)
  Call CreateStylesHAH_ESPD(14, 1.25)
  g_blnFontSizePlus = False
  g_blnESPD = False
  g_blnStrictESPD = False
End Sub
Public Sub CreateStyle( _
      strName As String, _
      strBase As String, _
      strNextStyle As String, _
      varLeftIndent, _
      varFirstLineIndent, _
      varTabPosition, _
      varTabAlignment, _
      varRightIndent, _
      sngLines As Single, _
      varAlignment, _
      blnNoSpace As Boolean, _
      varSpaceBefore As Integer, _
      varSpaceAfter As Integer, _
      blnKeepWithNext As Boolean, _
      blnKeepTogether As Boolean, _
      blnPageBreakBefore As Boolean, _
      blnHyphenation As Boolean, _
      varFontName, _
      varSize, _
      blnBold As Boolean, _
      blnItalic As Boolean, _
      blnAllCaps As Boolean, _
      Optional blnTabLeaderDots As Boolean)
  WordBasic.FormatStyle Name:=strName, NewName:="", BasedOn:=strBase, NextStyle _
    :=strNextStyle, Type:=0, fileName:="", Link:=""
  With ActiveDocument.Styles(strName).ParagraphFormat
    .LeftIndent = CentimetersToPoints(varLeftIndent)
    .FirstLineIndent = CentimetersToPoints(varFirstLineIndent)
    .LineSpacing = LinesToPoints(sngLines)
    .Alignment = varAlignment
    .SpaceBefore = varSpaceBefore
    .SpaceAfter = varSpaceAfter
    .KeepWithNext = blnKeepWithNext
    .KeepTogether = blnKeepTogether
    .PageBreakBefore = blnPageBreakBefore
    .RightIndent = CentimetersToPoints(varRightIndent)
    .Hyphenation = blnHyphenation
  End With
  ActiveDocument.Styles(strName).NoSpaceBetweenParagraphsOfSameStyle = blnNoSpace
  ActiveDocument.Styles(strName).ParagraphFormat.TabStops.ClearAll
  If varTabPosition <> 0 Then
    If blnTabLeaderDots Then
      ActiveDocument.Styles(strName).ParagraphFormat.TabStops.Add _
        Position:= _
        CentimetersToPoints(varTabPosition), _
        Alignment:=varTabAlignment, _
        Leader:=wdTabLeaderDots  ' заполнение точками
    Else
      ActiveDocument.Styles(strName).ParagraphFormat.TabStops.Add _
        Position:=CentimetersToPoints(varTabPosition), _
        Alignment:=varTabAlignment, _
        Leader:=wdTabLeaderSpaces ' позиция табуляции, обычно 2 (см)
    End If
  End If
  If varFontName <> "" Then ActiveDocument.Styles(strName).Font.Name = varFontName
  If varSize <> -1 Then ActiveDocument.Styles(strName).Font.Size = varSize
  With ActiveDocument.Styles(strName).Font
    .Bold = blnBold
    .Italic = blnItalic
    .AllCaps = blnAllCaps
  End With
End Sub
Public Sub ChangeNormalStyleFont(sFontName As String, nFontSize As Single)
  With ActiveDocument.Styles(wdStyleNormal).Font
    .Name = sFontName
    .Size = nFontSize
    .Bold = False
    .Italic = False
    .Underline = wdUnderlineNone
    .UnderlineColor = wdColorAutomatic
    .StrikeThrough = False
    .DoubleStrikeThrough = False
    .Outline = False
    .Emboss = False
    .Shadow = False
    .Hidden = False
    .SmallCaps = False
    .AllCaps = False
    .Color = wdColorAutomatic
    .Engrave = False
    .Superscript = False
    .Subscript = False
    .Scaling = 100
    .Kerning = 0
    .Animation = wdAnimationNone
  End With
  With ActiveDocument.Styles(wdStyleNormal).ParagraphFormat
    .LeftIndent = CentimetersToPoints(0)
    .RightIndent = CentimetersToPoints(0)
    .SpaceBefore = 0
    .SpaceBeforeAuto = False
    .SpaceAfter = 0
    .SpaceAfterAuto = False
    .LineSpacingRule = wdLineSpaceSingle
    .Alignment = wdAlignParagraphLeft
    .WidowControl = True
    .KeepWithNext = False
    .KeepTogether = False
    .PageBreakBefore = False
    .NoLineNumber = False
    .Hyphenation = True
    .FirstLineIndent = CentimetersToPoints(0)
    .OutlineLevel = wdOutlineLevelBodyText
    .CharacterUnitLeftIndent = 0
    .CharacterUnitRightIndent = 0
    .CharacterUnitFirstLineIndent = 0
    .LineUnitBefore = 0
    .LineUnitAfter = 0
    .MirrorIndents = False
    .TextboxTightWrap = wdTightNone
  End With
  ActiveDocument.Styles(wdStyleNormal).NoSpaceBetweenParagraphsOfSameStyle = False
  ActiveDocument.Styles(wdStyleNormal).ParagraphFormat.TabStops.ClearAll
  With ActiveDocument.Styles(wdStyleNormal).ParagraphFormat
    With .Shading
      .Texture = wdTextureNone
      .ForegroundPatternColor = wdColorAutomatic
      .BackgroundPatternColor = wdColorAutomatic
    End With
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    With .Borders
      .DistanceFromTop = 1
      .DistanceFromLeft = 4
      .DistanceFromBottom = 1
      .DistanceFromRight = 4
      .Shadow = False
    End With
  End With
  ActiveDocument.Styles(wdStyleNormal).LanguageID = wdRussian
  ActiveDocument.Styles(wdStyleNormal).NoProofing = False
  ActiveDocument.Styles(wdStyleNormal).Frame.Delete
  ActiveDocument.Styles(wdStyleNormal).AutomaticallyUpdate = False
End Sub
Public Sub CreateBaseStyle(sFontName As String, nFontSize As Integer)
Dim oStyle As Style
Dim s As String
  Set oStyle = ActiveDocument.Styles(wdStyleNormal)
  s = oStyle.NameLocal
  If g_strStyleBase <> s Then
    WordBasic.FormatStyle Name:=g_strStyleBase, NewName:="", BasedOn:=s, _
      NextStyle:=g_strStyleBase, Type:=0, fileName:="", Link:=""
    Set oStyle = ActiveDocument.Styles(g_strStyleBase)
    oStyle.BaseStyle = ""
  Else
    WordBasic.FormatStyle Name:=g_strStyleBase, NewName:="", BasedOn:="", _
      NextStyle:=g_strStyleBase, Type:=0, fileName:="", Link:=""
  End If
  With ActiveDocument.Styles(g_strStyleBase).Font
    .Name = sFontName
    .Size = nFontSize
    .Bold = False
    .Italic = False
    .Underline = wdUnderlineNone
    .UnderlineColor = wdColorAutomatic
    .StrikeThrough = False
    .DoubleStrikeThrough = False
    .Outline = False
    .Emboss = False
    .Shadow = False
    .Hidden = False
    .SmallCaps = False
    .AllCaps = False
    .Color = wdColorAutomatic
    .Engrave = False
    .Superscript = False
    .Subscript = False
    .Scaling = 100
    .Kerning = 0
    .Animation = wdAnimationNone
  End With
  With ActiveDocument.Styles(g_strStyleBase).ParagraphFormat
    .LeftIndent = CentimetersToPoints(0)
    .RightIndent = CentimetersToPoints(0)
    .SpaceBefore = 0
    .SpaceBeforeAuto = False
    .SpaceAfter = 0
    .SpaceAfterAuto = False
    .LineSpacingRule = wdLineSpaceSingle
    .Alignment = wdAlignParagraphLeft
    .WidowControl = True
    .KeepWithNext = False
    .KeepTogether = False
    .PageBreakBefore = False
    .NoLineNumber = False
    .Hyphenation = True
    .FirstLineIndent = CentimetersToPoints(0)
    .OutlineLevel = wdOutlineLevelBodyText
    .CharacterUnitLeftIndent = 0
    .CharacterUnitRightIndent = 0
    .CharacterUnitFirstLineIndent = 0
    .LineUnitBefore = 0
    .LineUnitAfter = 0
    .MirrorIndents = False
    .TextboxTightWrap = wdTightNone
  End With
  ActiveDocument.Styles(g_strStyleBase).NoSpaceBetweenParagraphsOfSameStyle = _
    False
  ActiveDocument.Styles(g_strStyleBase).ParagraphFormat.TabStops.ClearAll
  With ActiveDocument.Styles(g_strStyleBase).ParagraphFormat
    With .Shading
      .Texture = wdTextureNone
      .ForegroundPatternColor = wdColorAutomatic
      .BackgroundPatternColor = wdColorAutomatic
    End With
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    With .Borders
      .DistanceFromTop = 1
      .DistanceFromLeft = 4
      .DistanceFromBottom = 1
      .DistanceFromRight = 4
      .Shadow = False
    End With
  End With
  ActiveDocument.Styles(g_strStyleBase).LanguageID = wdRussian
  ActiveDocument.Styles(g_strStyleBase).NoProofing = False
  ActiveDocument.Styles(g_strStyleBase).Frame.Delete
  ActiveDocument.Styles(g_strStyleBase).AutomaticallyUpdate = False
End Sub
Public Sub CreateBodyStyle(sFontName As String, nFontSize As Integer)
Dim oStyle As Style
Dim s As String
  s = ActiveDocument.Styles(wdStyleNormal).NameLocal
  WordBasic.FormatStyle Name:=g_strStyleBT, NewName:="", BasedOn:=s, _
    NextStyle:=g_strStyleBT, Type:=0, fileName:="", Link:=""
  With ActiveDocument.Styles(g_strStyleBT).Font
    .Name = sFontName
    .Size = nFontSize
    .Bold = False
    .Italic = False
    .Underline = wdUnderlineNone
    .UnderlineColor = wdColorAutomatic
    .StrikeThrough = False
    .DoubleStrikeThrough = False
    .Outline = False
    .Emboss = False
    .Shadow = False
    .Hidden = False
    .SmallCaps = False
    .AllCaps = False
    .Color = wdColorAutomatic
    .Engrave = False
    .Superscript = False
    .Subscript = False
    .Scaling = 100
    .Kerning = 0
    .Animation = wdAnimationNone
  End With
  With ActiveDocument.Styles(g_strStyleBT).ParagraphFormat
    .LeftIndent = CentimetersToPoints(0)
    .RightIndent = CentimetersToPoints(0)
    .SpaceBefore = 0
    .SpaceBeforeAuto = False
    .SpaceAfter = 0
    .SpaceAfterAuto = False
    .LineSpacingRule = wdLineSpaceSingle
    .Alignment = wdAlignParagraphLeft
    .WidowControl = True
    .KeepWithNext = False
    .KeepTogether = False
    .PageBreakBefore = False
    .NoLineNumber = False
    .Hyphenation = True
    .FirstLineIndent = CentimetersToPoints(0)
    .OutlineLevel = wdOutlineLevelBodyText
    .CharacterUnitLeftIndent = 0
    .CharacterUnitRightIndent = 0
    .CharacterUnitFirstLineIndent = 0
    .LineUnitBefore = 0
    .LineUnitAfter = 0
    .MirrorIndents = False
    .TextboxTightWrap = wdTightNone
  End With
  ActiveDocument.Styles(g_strStyleBT).NoSpaceBetweenParagraphsOfSameStyle = _
    False
  ActiveDocument.Styles(g_strStyleBT).ParagraphFormat.TabStops.ClearAll
  With ActiveDocument.Styles(g_strStyleBT).ParagraphFormat
    With .Shading
      .Texture = wdTextureNone
      .ForegroundPatternColor = wdColorAutomatic
      .BackgroundPatternColor = wdColorAutomatic
    End With
    .Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    .Borders(wdBorderRight).LineStyle = wdLineStyleNone
    .Borders(wdBorderTop).LineStyle = wdLineStyleNone
    .Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    With .Borders
      .DistanceFromTop = 1
      .DistanceFromLeft = 4
      .DistanceFromBottom = 1
      .DistanceFromRight = 4
      .Shadow = False
    End With
  End With
  ActiveDocument.Styles(g_strStyleBT).LanguageID = wdRussian
  ActiveDocument.Styles(g_strStyleBT).NoProofing = False
  ActiveDocument.Styles(g_strStyleBT).Frame.Delete
  ActiveDocument.Styles(g_strStyleBT).AutomaticallyUpdate = False
End Sub
Public Sub StrandardBlockCreateStyles1(sFontName As String, nFontSize As Integer)
Dim A, B
  A = Selection.Range.Start
  B = Selection.Range.End
  If A <> B Then
    Selection.MoveLeft Unit:=wdCharacter, Count:=1
  End If
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "^p"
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
  Selection.Find.Execute
  Call DefineStylesP
  Call CreateBaseStyle(sFontName, nFontSize)
  WordBasic.FormatStyle Name:=g_strStyleBaseBWT, BasedOn:=g_strStyleBase, NextStyle:=g_strStyleBaseBWT
  ActiveDocument.Styles(g_strStyleBaseBWT).LanguageID = wdRussian
End Sub
Public Sub StrandardBlockCreateStyles2()
  Selection.ClearFormatting
  Selection.MoveLeft Unit:=wdCharacter, Count:=1
  Selection.Style = ActiveDocument.Styles(g_strStyleBase)
End Sub
Public Sub BwtAddTabStop(sStyleName As String, nTab, vAlingnment, Optional vLeader)
  If IsMissing(vLeader) Then
    vLeader = wdTabLeaderSpaces
  End If
  ActiveDocument.Styles(sStyleName).ParagraphFormat.TabStops.Add _
    Position:=CentimetersToPoints(nTab), _
    Alignment:=vAlingnment, _
    Leader:=vLeader 'wdTabLeaderSpaces, wdTabLeaderDots
End Sub
Sub CreateStyleBeforeH(sName As String, sBase As String, sNext As String)
  WordBasic.FormatStyle Name:=sName, BasedOn:=sBase, Type:=0
  ActiveDocument.Styles(sName).NextParagraphStyle = sNext
  With ActiveDocument.Styles(sName).Font
    .Size = 1
    .Hidden = False
    .Color = -603914241
  End With
  With ActiveDocument.Styles(sName).ParagraphFormat
    .PageBreakBefore = ActiveDocument.Styles(sBase).ParagraphFormat.PageBreakBefore
    .SpaceBefore = 0
    .SpaceBeforeAuto = False
    .SpaceAfter = 0
    .SpaceAfterAuto = False
  End With
End Sub
Sub CreateGostTypeStyles()
  WordBasic.FormatStyle Name:=g_strGostType1, BasedOn:=g_strStyleBase, Type:=0
  With ActiveDocument.Styles(g_strGostType1)
    .NextParagraphStyle = g_strGostType1
    .LanguageID = wdRussian
    .Font.Size = ActiveDocument.Styles(g_strStyleBase).Font.Size
    If .Font.Size < 12 Then
      .Font.Size = 12
    End If
    .Font.Italic = False
    .Font.Name = ActiveDocument.Styles(g_strStyleBase).Font.Name
    .ParagraphFormat.Alignment = wdAlignParagraphCenter
  End With
  WordBasic.FormatStyle Name:=g_strGostType1S, BasedOn:=g_strGostType1, Type:=0
  With ActiveDocument.Styles(g_strGostType1S)
    .NextParagraphStyle = g_strGostType1S
    .LanguageID = wdRussian
    .Font.Size = 10
    .Font.Italic = False
    .Font.Name = ActiveDocument.Styles(g_strStyleBase).Font.Name
    .ParagraphFormat.Alignment = wdAlignParagraphCenter
  End With
  WordBasic.FormatStyle Name:=g_strGostType1T, BasedOn:=g_strGostType1, Type:=0
  With ActiveDocument.Styles(g_strGostType1T)
    .NextParagraphStyle = g_strGostType1T
    .LanguageID = wdRussian
    .Font.Size = 14
    .Font.Italic = False
    .Font.Name = ActiveDocument.Styles(g_strStyleBase).Font.Name
    .ParagraphFormat.Alignment = wdAlignParagraphCenter
  End With
  WordBasic.FormatStyle Name:=g_strGostType2, BasedOn:=g_strGostType1, Type:=0
  With ActiveDocument.Styles(g_strGostType2)
    .NextParagraphStyle = g_strGostType2
    .LanguageID = wdRussian
    .Font.Size = 10
  End With
  WordBasic.FormatStyle Name:=g_strGostType2L, BasedOn:=g_strGostType2, Type:=0
  With ActiveDocument.Styles(g_strGostType2L)
    .NextParagraphStyle = g_strGostType2L
    .LanguageID = wdRussian
    .ParagraphFormat.Alignment = wdAlignParagraphLeft
    .Font.Size = 10
  End With
  WordBasic.FormatStyle Name:=g_strGostType3, BasedOn:=g_strGostType2, Type:=0
  With ActiveDocument.Styles(g_strGostType3)
    .NextParagraphStyle = g_strGostType3
    .LanguageID = wdRussian
    .Font.Size = 10
    .Font.Spacing = -1
  End With
  WordBasic.FormatStyle Name:=g_strGostType4, BasedOn:=g_strGostType2, Type:=0
  With ActiveDocument.Styles(g_strGostType4)
    .NextParagraphStyle = g_strGostType4
    .LanguageID = wdRussian
    .Font.Size = 10
    .Font.Spacing = -1.1
  End With
End Sub
Sub SetPageBreakBefore(sStyleName As String, blnSetPageBreakBefore As Boolean)
  On Error Resume Next
  With ActiveDocument.Styles(sStyleName).ParagraphFormat
    .PageBreakBefore = blnSetPageBreakBefore
    If blnSetPageBreakBefore Then
      .SpaceBefore = 0
    Else
      .SpaceBefore = .SpaceAfter
    End If
  End With
End Sub
Sub SetLeftIndentFotTOC(blnBwtTOC As Boolean, blnSetLeftIndent)
  Application.ScreenUpdating = False
  Call DefineStylesP
  On Error Resume Next
  Dim nLeftTOC1 As Single
  Dim nLeftTOC2 As Single
  Dim nLeftTOC3 As Single
  Dim nLeftTOC4 As Single
  Dim nLeftTOC5 As Single
  If blnSetLeftIndent Then
    nLeftTOC1 = CentimetersToPoints(0)
    nLeftTOC2 = CentimetersToPoints(0.5)
    nLeftTOC3 = CentimetersToPoints(1)
    nLeftTOC4 = CentimetersToPoints(1.5)
    nLeftTOC5 = CentimetersToPoints(2)
  Else
    nLeftTOC1 = 0
    nLeftTOC2 = 0
    nLeftTOC3 = 0
    nLeftTOC4 = 0
    nLeftTOC5 = 0
  End If
  With ActiveDocument
    If blnBwtTOC Then
      .Styles(g_strStyleBwtTOC1).ParagraphFormat.LeftIndent = nLeftTOC1
      .Styles(g_strStyleBwtTOC2).ParagraphFormat.LeftIndent = nLeftTOC2
      .Styles(g_strStyleBwtTOC3).ParagraphFormat.LeftIndent = nLeftTOC3
      .Styles(g_strStyleBwtTOC4).ParagraphFormat.LeftIndent = nLeftTOC4
      .Styles(g_strStyleBwtTOC5).ParagraphFormat.LeftIndent = nLeftTOC5
    Else
      .Styles(ActiveDocument.Styles(wdStyleTOC1).NameLocal).ParagraphFormat.LeftIndent = nLeftTOC1
      .Styles(ActiveDocument.Styles(wdStyleTOC2).NameLocal).ParagraphFormat.LeftIndent = nLeftTOC2
      .Styles(ActiveDocument.Styles(wdStyleTOC3).NameLocal).ParagraphFormat.LeftIndent = nLeftTOC3
      .Styles(ActiveDocument.Styles(wdStyleTOC4).NameLocal).ParagraphFormat.LeftIndent = nLeftTOC4
      .Styles(ActiveDocument.Styles(wdStyleTOC5).NameLocal).ParagraphFormat.LeftIndent = nLeftTOC5
    End If
  End With
End Sub
Sub SetBold(sStyleName As String, blnSetBold As Boolean)
  On Error Resume Next
  With ActiveDocument.Styles(sStyleName).Font
    .Bold = blnSetBold
  End With
End Sub
Sub SetHeadingsAsNormal()
  Call DefineStylesP
  Call DefineStylesL
  Call SetNormal(g_strStyleHeading1)
  Call SetNormal(g_strStyleHeading2)
  Call SetNormal(g_strStyleHeading3)
  Call SetNormal(g_strStyleHeading4)
  Call SetNormal(g_strStyleHeading5)
  Call SetNormal(g_strStyleL1Bullet7)
  Call SetNormal(g_strStyleL1Bullet8)
  Call SetNormal(g_strStyleL1Bullet9)
  Call SetNormal(g_strStyleL1Main7)
  Call SetNormal(g_strStyleL1Main8)
  Call SetNormal(g_strStyleL1Main9)
  Call SetNormal(g_strStyleL1X7)
  Call SetNormal(g_strStyleL1X8)
  Call SetNormal(g_strStyleL1X9)
  Call SetNormal(g_strStyleL1One7)
  Call SetNormal(g_strStyleL1One8)
  Call SetNormal(g_strStyleL1One9)
  Call SetNormal(g_strStyleBT)
  Call SetNormal(g_strStyleBT2)
  Call SetNormal(g_strStyleBT_NoInd)
  Call SetNormal(g_strStyleBT_NoInd2)
  Call SetNormal(g_strStyleL1One7)
  Call SetNormal(g_strStyleL1One7)
End Sub
Sub SetNormal(sStyleName As String)
  Dim T As Boolean, F As Boolean
  T = True
  F = False
  On Error Resume Next
  With ActiveDocument.Styles(sStyleName).Font
    .Name = "Times New Roman"
    .Size = ActiveDocument.Styles(g_strStyleBase).Font.Size
    .Bold = False
    .Italic = False
    .Underline = wdUnderlineNone
    .UnderlineColor = wdColorAutomatic
    .StrikeThrough = False
    .DoubleStrikeThrough = False
    .Outline = False
    .Emboss = False
    .Shadow = False
    .Hidden = False
    .SmallCaps = False
    .AllCaps = False
    .Color = wdColorAutomatic
    .Engrave = False
    .Superscript = False
    .Subscript = False
    .Spacing = 0
    .Scaling = 100
    .Position = 0
    .Kerning = 0
    .Animation = wdAnimationNone
    .Ligatures = wdLigaturesNone
    .NumberSpacing = wdNumberSpacingDefault
    .NumberForm = wdNumberFormDefault
    .StylisticSet = wdStylisticSetDefault
    .ContextualAlternates = 0
  End With
  With ActiveDocument.Styles(sStyleName).ParagraphFormat
    .LeftIndent = CentimetersToPoints(0)
    .RightIndent = CentimetersToPoints(0)
    .SpaceBefore = 0
    .SpaceBeforeAuto = False
    .SpaceAfter = 0
    .SpaceAfterAuto = False
    .LineSpacingRule = wdLineSpaceSingle
    .Alignment = wdAlignParagraphLeft
    .WidowControl = True
    .KeepWithNext = False
    .KeepTogether = False
    .PageBreakBefore = False
    .NoLineNumber = False
    .Hyphenation = True
    .FirstLineIndent = CentimetersToPoints(0)
    .OutlineLevel = wdOutlineLevelBodyText
    .CharacterUnitLeftIndent = 0
    .CharacterUnitRightIndent = 0
    .CharacterUnitFirstLineIndent = 0
    .LineUnitBefore = 0
    .LineUnitAfter = 0
    .MirrorIndents = False
    .TextboxTightWrap = wdTightNone
    .CollapsedByDefault = False
  End With
End Sub
Sub SetBoldHeadings(blnAltHeadings As Boolean, blnBold As Boolean)
  Application.ScreenUpdating = False
  Call DefineStylesP
  If blnAltHeadings = False Then
    Call SetBold(g_strStyleHNoNum1, blnBold)
    Call SetBold(g_strStyleHNoNum2, blnBold)
    Call SetBold(g_strStyleHNoNum3, blnBold)
    Call SetBold(g_strStyleHNoNum4, blnBold)
    Call SetBold(g_strStyleHNoNum7, blnBold)
    Call SetBold(g_strStyleHeading1, blnBold)
    Call SetBold(g_strStyleHeading2, blnBold)
    Call SetBold(g_strStyleHeading3, blnBold)
    Call SetBold(g_strStyleHeading4, blnBold)
    Call SetBold(g_strStyleHeading5, blnBold)
    Call SetBold(g_strStyleAppendixHeading1, blnBold)
    Call SetBold(g_strStyleAppendixHeading2, blnBold)
    Call SetBold(g_strStyleAppendixHeading3, blnBold)
    Call SetBold(g_strStyleAppendixHeading4, blnBold)
    Call SetBold(g_strStyleAppendixHeading5, blnBold)
    Call SetBold(g_strStyleHI1, False)
    Call SetBold(g_strStyleHI2, False)
    Call SetBold(g_strStyleHI3, False)
    Call SetBold(g_strStyleHI4, False)
    Call SetBold(g_strStyleHI5, False)
    Call SetBold(g_strStyleHIS1, False)
    Call SetBold(g_strStyleHIS2, False)
    Call SetBold(g_strStyleHIS3, False)
    Call SetBold(g_strStyleHIS4, False)
    Call SetBold(g_strStyleHIS5, False)
    Call SetBold(g_strStyleAHI1, False)
    Call SetBold(g_strStyleAHI2, False)
    Call SetBold(g_strStyleAHI3, False)
    Call SetBold(g_strStyleAHI4, False)
    Call SetBold(g_strStyleAHI5, False)
    Call SetBold(g_strStyleAHIS1, False)
    Call SetBold(g_strStyleAHIS2, False)
    Call SetBold(g_strStyleAHIS3, False)
    Call SetBold(g_strStyleAHIS4, False)
    Call SetBold(g_strStyleAHIS5, False)
  ElseIf blnAltHeadings = True Then
    Call SetBold(g_strStyleHNoNum5, blnBold)
    Call SetBold(g_strStyleHNoNum6, blnBold)
    Call SetBold(g_strStyleHNoNum8, blnBold)
    Call SetBold(g_strStyleHISA1, blnBold)
    Call SetBold(g_strStyleHISA2, blnBold)
    Call SetBold(g_strStyleHISA3, blnBold)
    Call SetBold(g_strStyleHISA4, blnBold)
    Call SetBold(g_strStyleHISA5, blnBold)
    Call SetBold(g_strStyleAHISA1, blnBold)
    Call SetBold(g_strStyleAHISA2, blnBold)
    Call SetBold(g_strStyleAHISA3, blnBold)
    Call SetBold(g_strStyleAHISA4, blnBold)
    Call SetBold(g_strStyleAHISA5, blnBold)
    Call SetBold(g_strStyleHHI1, False)
    Call SetBold(g_strStyleHHI2, False)
    Call SetBold(g_strStyleHHI3, False)
    Call SetBold(g_strStyleHHI4, False)
    Call SetBold(g_strStyleHHI5, False)
    Call SetBold(g_strStyleHHIS1, False)
    Call SetBold(g_strStyleHHIS2, False)
    Call SetBold(g_strStyleHHIS3, False)
    Call SetBold(g_strStyleHHIS4, False)
    Call SetBold(g_strStyleHHIS5, False)
    Call SetBold(g_strStyleAHHI1, False)
    Call SetBold(g_strStyleAHHI2, False)
    Call SetBold(g_strStyleAHHI3, False)
    Call SetBold(g_strStyleAHHI4, False)
    Call SetBold(g_strStyleAHHI5, False)
    Call SetBold(g_strStyleAHHIS1, False)
    Call SetBold(g_strStyleAHHIS2, False)
    Call SetBold(g_strStyleAHHIS3, False)
    Call SetBold(g_strStyleAHHIS4, False)
    Call SetBold(g_strStyleAHHIS5, False)
  End If
End Sub
Sub SetPlusSizeHeadings(blnPlusSize As Boolean)
  Application.ScreenUpdating = False
  Call DefineStylesP
  Dim i As Integer
  i = ActiveDocument.Styles(g_strStyleBase).Font.Size
  On Error Resume Next
  If blnPlusSize = True Then
    ActiveDocument.Styles(g_strStyleHeading1).Font.Size = i + 2
    ActiveDocument.Styles(g_strStyleHISA1).Font.Size = i + 2
  Else
    ActiveDocument.Styles(g_strStyleHeading1).Font.Size = i
    ActiveDocument.Styles(g_strStyleHISA1).Font.Size = i
  End If
  ActiveDocument.Styles(g_strStyleHI1).Font.Size = i
  ActiveDocument.Styles(g_strStyleHIS1).Font.Size = i
  ActiveDocument.Styles(g_strStyleHHI1).Font.Size = i
  ActiveDocument.Styles(g_strStyleHHIS1).Font.Size = i
End Sub
Sub SetSpaceBeforeCaptionT(blnSpaceBefore As Boolean)
  Application.ScreenUpdating = False
  Call DefineStylesP
  Dim nFontSize As Integer
  nFontSize = ActiveDocument.Styles(g_strStyleBase).Font.Size
  Dim nKoef As Single
  nKoef = 24 / 14
  Dim nBefore1 As Integer
  If blnSpaceBefore = True Then
    nBefore1 = Round(nKoef * nFontSize * 1)
  Else
    nBefore1 = 0
  End If
  On Error Resume Next
  ActiveDocument.Styles(g_strStyleCaptionT1).ParagraphFormat.SpaceBefore = nBefore1
  ActiveDocument.Styles(g_strStyleCaptionT1a).ParagraphFormat.SpaceBefore = nBefore1
  ActiveDocument.Styles(g_strStyleCaptionT2).ParagraphFormat.SpaceBefore = nBefore1
End Sub
Sub SetFLI(blnFLI As Boolean)
  Application.ScreenUpdating = False
  Call DefineStylesP
  Dim nFLI As Single
  nFLI = ActiveDocument.Styles(g_strStyleBT).ParagraphFormat.FirstLineIndent
  On Error Resume Next
  Dim A(1 To 20) As String
  A(1) = g_strStyleHeading1
  A(2) = g_strStyleHeading2
  A(3) = g_strStyleHeading3
  A(4) = g_strStyleHeading4
  A(5) = g_strStyleHeading5
  A(6) = g_strStyleHISA1
  A(7) = g_strStyleHISA2
  A(8) = g_strStyleHISA3
  A(9) = g_strStyleHISA4
  A(10) = g_strStyleHISA5
  A(11) = g_strStyleAppendixHeading1
  A(12) = g_strStyleAppendixHeading2
  A(13) = g_strStyleAppendixHeading3
  A(14) = g_strStyleAppendixHeading4
  A(15) = g_strStyleAppendixHeading5
  A(16) = g_strStyleAHISA1
  A(17) = g_strStyleAHISA2
  A(18) = g_strStyleAHISA3
  A(19) = g_strStyleAHISA4
  A(20) = g_strStyleAHISA5
  Dim B(1 To 40) As String
  B(1) = g_strStyleHI1
  B(2) = g_strStyleHI2
  B(3) = g_strStyleHI3
  B(4) = g_strStyleHI4
  B(5) = g_strStyleHI5
  B(6) = g_strStyleHIS1
  B(7) = g_strStyleHIS2
  B(8) = g_strStyleHIS3
  B(9) = g_strStyleHIS4
  B(10) = g_strStyleHIS5
  B(11) = g_strStyleHHI1
  B(12) = g_strStyleHHI2
  B(13) = g_strStyleHHI3
  B(14) = g_strStyleHHI4
  B(15) = g_strStyleHHI5
  B(16) = g_strStyleHHIS1
  B(17) = g_strStyleHHIS2
  B(18) = g_strStyleHHIS3
  B(19) = g_strStyleHHIS4
  B(20) = g_strStyleHHIS5
  B(21) = g_strStyleAHI1
  B(22) = g_strStyleAHI2
  B(23) = g_strStyleAHI3
  B(24) = g_strStyleAHI4
  B(25) = g_strStyleAHI5
  B(26) = g_strStyleAHIS1
  B(27) = g_strStyleAHIS2
  B(28) = g_strStyleAHIS3
  B(29) = g_strStyleAHIS4
  B(30) = g_strStyleAHIS5
  B(31) = g_strStyleAHHI1
  B(32) = g_strStyleAHHI2
  B(33) = g_strStyleAHHI3
  B(34) = g_strStyleAHHI4
  B(35) = g_strStyleAHHI5
  B(36) = g_strStyleAHHIS1
  B(37) = g_strStyleAHHIS2
  B(38) = g_strStyleAHHIS3
  B(39) = g_strStyleAHHIS4
  B(40) = g_strStyleAHHIS5
  Dim k As Integer
  If blnFLI Then
    For k = 1 To 20
      With ActiveDocument.Styles(A(k)).ParagraphFormat
        If Not .Alignment = wdAlignParagraphCenter _
        And Not .Alignment = wdAlignParagraphRight Then
          .Alignment = wdAlignParagraphJustify
          .LeftIndent = 0
          .FirstLineIndent = nFLI
        End If
      End With
    Next k
  Else
    For k = 1 To 20
      With ActiveDocument.Styles(A(k)).ParagraphFormat
        If Not .Alignment = wdAlignParagraphCenter _
        And Not .Alignment = wdAlignParagraphRight Then
          .Alignment = wdAlignParagraphLeft
          .LeftIndent = nFLI
          .FirstLineIndent = 0
        End If
      End With
    Next k
  End If
  For k = 1 To 40
    With ActiveDocument.Styles(B(k)).ParagraphFormat
      If Not .Alignment = wdAlignParagraphCenter _
      And Not .Alignment = wdAlignParagraphRight Then
        .Alignment = wdAlignParagraphJustify
        .LeftIndent = 0
        .FirstLineIndent = nFLI
      End If
    End With
  Next k
End Sub
Function fncGetSpacing(nFontSize As Integer) As Single
  Dim nSpacing As Single
  Select Case nFontSize
    Case 10
      nSpacing = 2.5
    Case 11
      nSpacing = 2.7
    Case 12
      nSpacing = 3
    Case 13
      nSpacing = 3.2
    Case 14
      nSpacing = 3.5
    Case Else
      nSpacing = 4
  End Select
  fncGetSpacing = fncRound(nSpacing * 2 / 3, 1)
End Function
