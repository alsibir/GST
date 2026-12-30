Attribute VB_Name = "modBwtStylesNames"
' Назначение — Согласованное именование стилей и схем LISTNUM в остальных модулях.
' Вход — Настройки префикса и суффикса, типы и уровни заголовков и списков.
' Обработка — Заполняет переменные и массивы имён, строит таблицы соответствий и присоединяет
'   выбранные префиксы и суффиксы.
' Выход — Другие процедуры получают согласованные имена стилей и полей для поиска, создания и
'   применения.
Option Explicit
Option Private Module
Public g_strListNumNamePrefix As String
Public g_strListNumNameH As String
Public g_strListNumNameAH As String
Public g_strListNumNameHAlt As String
Public g_strListNumNameAHAlt As String
Public g_strListNumNameL1A As String
Public g_strListNumNameL2A As String
Public g_strListNumNameL1X As String
Public g_strListNumNameL1AltX As String
Public g_strListNumNameL1T As String
Public g_strListNumNameL1Main As String
Public g_strListNumNameL1AltMain As String
Public g_strListNumNameL1N As String
Public g_strListNumNameL1One As String
Public g_strListNumNameL1Bullet As String
Public g_strPrefixParagraphStyle As String
Public g_strPrefixCharacterStyle As String
Public g_strPrefixListStyle As String
Public g_strPrefixTableStyle As String
Public g_strPostfixParagraphStyle As String
Public g_strPostfixCharacterStyle As String
Public g_strPostfixListStyle As String
Public g_strPostfixTableStyle As String
Public g_strStyleBase As String
Public g_strStyleBaseBWT As String
Public g_strGostType1 As String
Public g_strGostType1S As String
Public g_strGostType1T As String
Public g_strGostType2 As String
Public g_strGostType2L As String
Public g_strGostType2LS As String
Public g_strGostType3 As String
Public g_strGostType4 As String
Public g_strGostType4Date As String
Public g_strStyleHeader As String
Public g_strStyleFooter As String
Public g_strStyleBwtTOC1 As String
Public g_strStyleBwtTOCA1ru As String
Public g_strStyleBwtTOCA1en As String
Public g_strStyleBwtTOC2 As String
Public g_strStyleBwtTOC3 As String
Public g_strStyleBwtTOC4 As String
Public g_strStyleBwtTOC5 As String
Public g_strStyleNote1 As String
Public g_strStyleNote2 As String
Public g_strStyleExample1 As String
Public g_strStyleExample2 As String
Public g_strStyleBT As String
Public g_strStyleBT2 As String
Public g_strStyleBT3 As String
Public g_strStyleBT4 As String
Public g_strStyleBT5 As String
Public g_strStyleBT6 As String
Public g_strStyleBT_NoInd As String
Public g_strStyleBT_NoInd2 As String
Public g_strStyleBT_NoInd3 As String
Public g_strStyleBT_NoInd4 As String
Public g_strStyleBT2_Ind As String
Public g_strStyleBT2_Ind2 As String
Public g_strStyleBT2_Ind3 As String
Public g_strStyleBT2_Ind4 As String
Public g_strStyleBT2_NoInd As String
Public g_strStyleBT2_NoInd2 As String
Public g_strStyleBT2_NoInd3 As String
Public g_strStyleBT2_NoInd4 As String
Public g_strStyleBT3_Ind As String
Public g_strStyleBT3_Ind2 As String
Public g_strStyleBT3_Ind3 As String
Public g_strStyleBT3_Ind4 As String
Public g_strStyleBT3_NoInd As String
Public g_strStyleBT3_NoInd2 As String
Public g_strStyleBT3_NoInd3 As String
Public g_strStyleBT3_NoInd4 As String
Public g_strStyleBT4_Ind As String
Public g_strStyleBT4_Ind2 As String
Public g_strStyleBT4_Ind3 As String
Public g_strStyleBT4_Ind4 As String
Public g_strStyleBT4_NoInd As String
Public g_strStyleBT4_NoInd2 As String
Public g_strStyleBT4_NoInd3 As String
Public g_strStyleBT4_NoInd4 As String
Public g_strStyleAfterT1 As String
Public g_strStyleAfterT2 As String
Public g_strStyleBeforeT1 As String
Public g_strStyleBeforeT2 As String
Public g_strStyleAfterTOC As String
Public g_strStyleAfterT As String
Public g_strStyleBibliography As String
Public g_strStyleBibliographyAH As String
Public g_strStyleBibliographyAlt As String
Public g_strStyleBibliographyAHAlt As String
Public g_strStyleT1L As String
Public g_strStyleT1C As String
Public g_strStyleT1R As String
Public g_strStyleT1W As String
Public g_strStyleT1I As String
Public g_strStyleT2L As String
Public g_strStyleT2C As String
Public g_strStyleT2R As String
Public g_strStyleT2W As String
Public g_strStyleT2I As String
Public g_strStyleT3L As String
Public g_strStyleT3C As String
Public g_strStyleT3R As String
Public g_strStyleT3W As String
Public g_strStyleT3I As String
Public g_strStyleT4L As String
Public g_strStyleT4C As String
Public g_strStyleT4R As String
Public g_strStyleT4W As String
Public g_strStyleT4I As String
Public g_strStyleF1 As String
Public g_strStyleF2 As String
Public g_strStyleF3 As String
Public g_strStyleF4 As String
Public g_strStyleCaptionF1 As String
Public g_strStyleCaptionF1a As String
Public g_strStyleCaptionF2 As String
Public g_strStyleCaptionF3 As String
Public g_strStyleCaptionF4 As String
Public g_strStyleCaptionT0 As String
Public g_strStyleCaptionT0a As String
Public g_strStyleCaptionT1 As String
Public g_strStyleCaptionT1a As String
Public g_strStyleCaptionT2 As String
Public g_strStyleCaptionT3 As String
Public g_strStyleCaptionT4 As String
Public g_strStyleCaptionT5 As String
Public g_strStyleCaptionT5a As String
Public g_strStyleCaptionT6 As String
Public g_strStyleCaptionT7 As String
Public g_strStyleCaptionT8 As String
Public g_strStyleCaptionText As String
Public g_strStyleCaptionTextAlt As String
Public g_strStyleHF As String
Public g_strStyleBwtHeaderA3h As String
Public g_strStyleBwtHeaderA3v As String
Public g_strStyleBwtHeaderA4v As String
Public g_strStyleBwtFooterA3h As String
Public g_strStyleBwtFooterA3v As String
Public g_strStyleBwtFooterA4v As String
Public g_strStylePDHeaderA3h As String
Public g_strStylePDHeaderA3v As String
Public g_strStylePDHeaderA4v As String
Public g_strStylePDFooterA3h As String
Public g_strStylePDFooterA3v As String
Public g_strStylePDFooterA4v As String
Public g_strStyleEq1L As String
Public g_strStyleEq1C As String
Public g_strStyleEq2L As String
Public g_strStyleEq2C As String
Public g_strStyleEq3L As String
Public g_strStyleEq3C As String
Public g_strStyleEq4L As String
Public g_strStyleEq4C As String
Public g_strStyleEqR As String
Public g_strStyleEq1I As String
Public g_strStyleEq2I As String
Public g_strStyleEqExplan As String
Public g_strStyleEqExplan2 As String
Public g_strStyleEqExplan3 As String
Public g_strStyleEqExplan4 As String
Public g_strStyleHNoNum1 As String
Public g_strStyleHNoNum2 As String
Public g_strStyleHNoNum3 As String
Public g_strStyleHNoNum4 As String
Public g_strStyleHNoNum5 As String
Public g_strStyleHNoNum6 As String
Public g_strStyleHNoNum7 As String
Public g_strStyleHNoNum8 As String
Public g_strStyleHNoNumText As String
Public g_strStyleHNoNumTextAlt As String
Public g_strStyleHeading1 As String
Public g_strStyleHeading2 As String
Public g_strStyleHeading3 As String
Public g_strStyleHeading4 As String
Public g_strStyleHeading5 As String
Public g_strStyleHeading6 As String
Public g_strStyleHI1 As String
Public g_strStyleHI2 As String
Public g_strStyleHI3 As String
Public g_strStyleHI4 As String
Public g_strStyleHI5 As String
Public g_strStyleHI6 As String
Public g_strStyleHIS1 As String
Public g_strStyleHIS2 As String
Public g_strStyleHIS3 As String
Public g_strStyleHIS4 As String
Public g_strStyleHIS5 As String
Public g_strStyleHIS6 As String
Public g_strStyleHISA1 As String
Public g_strStyleHISA2 As String
Public g_strStyleHISA3 As String
Public g_strStyleHISA4 As String
Public g_strStyleHISA5 As String
Public g_strStyleHISA6 As String
Public g_strStyleHHI1 As String
Public g_strStyleHHI2 As String
Public g_strStyleHHI3 As String
Public g_strStyleHHI4 As String
Public g_strStyleHHI5 As String
Public g_strStyleHHI6 As String
Public g_strStyleHHIS1 As String
Public g_strStyleHHIS2 As String
Public g_strStyleHHIS3 As String
Public g_strStyleHHIS4 As String
Public g_strStyleHHIS5 As String
Public g_strStyleHHIS6 As String
Public g_strStyleAppendixHeading1 As String
Public g_strStyleAppendixHeading2 As String
Public g_strStyleAppendixHeading3 As String
Public g_strStyleAppendixHeading4 As String
Public g_strStyleAppendixHeading5 As String
Public g_strStyleAppendixHeading6 As String
Public g_strStyleAHI1 As String
Public g_strStyleAHI2 As String
Public g_strStyleAHI3 As String
Public g_strStyleAHI4 As String
Public g_strStyleAHI5 As String
Public g_strStyleAHI6 As String
Public g_strStyleAHIS1 As String
Public g_strStyleAHIS2 As String
Public g_strStyleAHIS3 As String
Public g_strStyleAHIS4 As String
Public g_strStyleAHIS5 As String
Public g_strStyleAHIS6 As String
Public g_strStyleAHISA1 As String
Public g_strStyleAHISA2 As String
Public g_strStyleAHISA3 As String
Public g_strStyleAHISA4 As String
Public g_strStyleAHISA5 As String
Public g_strStyleAHISA6 As String
Public g_strStyleAHHI1 As String
Public g_strStyleAHHI2 As String
Public g_strStyleAHHI3 As String
Public g_strStyleAHHI4 As String
Public g_strStyleAHHI5 As String
Public g_strStyleAHHI6 As String
Public g_strStyleAHHIS1 As String
Public g_strStyleAHHIS2 As String
Public g_strStyleAHHIS3 As String
Public g_strStyleAHHIS4 As String
Public g_strStyleAHHIS5 As String
Public g_strStyleAHHIS6 As String
Public g_strStyleHeadingText1 As String
Public g_strStyleHeadingText2 As String
Public g_strStyleHeadingTextAlt1 As String
Public g_strStyleHeadingTextAlt2 As String
Public g_strStyleBeforeHeading1 As String
Public g_strStyleBeforeAppendixHeading1 As String
Public g_strStyleBeforeHISA1 As String
Public g_strStyleBeforeAHISA1 As String
Public g_strCharacterStyleHideForRef As String
Public g_strCharacterStyleHideForList As String
Public g_strCharacterStyle1 As String
Public g_strCharacterStyle2 As String
Public g_strCharacterStyle3 As String
Public g_strCharacterStyle4 As String
Public g_strCharacterStyleTable As String
Public g_strCharacterStyleNote As String
Public g_strCharacterStyleExample As String
Public g_strCharacterStyleTerm
Public g_strTableStyleEquation As String
Public g_strTableStyle1 As String
Public g_strTableStyle2 As String
Public g_strTableStyle3 As String
Public g_strTableStyle4 As String
Public g_strTableStyleInvisible As String
Public g_strStyleL1A7 As String
Public g_strStyleL1A8 As String
Public g_strStyleL1A9 As String
Public g_strStyleL2A7 As String
Public g_strStyleL2A8 As String
Public g_strStyleL2A9 As String
Public g_strStyleL1X7 As String
Public g_strStyleL1X8 As String
Public g_strStyleL1X9 As String
Public g_strStyleL1AltX7 As String
Public g_strStyleL1AltX8 As String
Public g_strStyleL1AltX9 As String
Public g_strStyleL1T7 As String
Public g_strStyleL1T8 As String
Public g_strStyleL1T9 As String
Public g_strStyleL1Main7 As String
Public g_strStyleL1Main8 As String
Public g_strStyleL1Main9 As String
Public g_strStyleL1AltMain7 As String
Public g_strStyleL1AltMain8 As String
Public g_strStyleL1AltMain9 As String
Public g_strStyleL1N7 As String
Public g_strStyleL1N8 As String
Public g_strStyleL1N9 As String
Public g_strStyleL1One7 As String
Public g_strStyleL1One8 As String
Public g_strStyleL1One9 As String
Public g_strStyleL1Bullet7 As String
Public g_strStyleL1Bullet8 As String
Public g_strStyleL1Bullet9 As String
Public g_strStyleL4Bullet7 As String
Public g_strListStyleA As String
Public g_strListStyleA2 As String
Public g_strListStyleMain As String
Public g_strListStyleAltMain As String
Public g_strListStyleT As String
Public g_strListStyleX As String
Public g_strListStyleAltX As String
Public g_strListStyleN As String
Public g_strListStyleOne As String
Public g_strListStyleBullet As String
Sub DefineListNumNames()
  g_strListNumNamePrefix = "BWT_"
  g_strListNumNameH = "Headings"
  g_strListNumNameAH = "Appendices"
  g_strListNumNameHAlt = "AltHeadings"
  g_strListNumNameAHAlt = "AltAppendices"
  g_strListNumNameL1A = "Список вручную 1"
  g_strListNumNameL2A = "Список вручную с выступом"
  g_strListNumNameL1X = "LX"
  g_strListNumNameL1AltX = "LAltX"
  g_strListNumNameL1T = "LT"
  g_strListNumNameL1Main = "LMain"
  g_strListNumNameL1AltMain = "LAltMain"
  g_strListNumNameL1N = "LN"
  g_strListNumNameL1One = "LOne"
  g_strListNumNameL1Bullet = "LBullet"
End Sub
Sub DefinePrefixPostfix()
  g_strPrefixParagraphStyle = "bwt_"
  g_strPrefixCharacterStyle = "bwt__"
  g_strPostfixParagraphStyle = ""
  g_strPostfixCharacterStyle = ""
End Sub
Public Sub DefineStylesP()
Dim oStyle As Style
  Set oStyle = ActiveDocument.Styles(wdStyleNormal)
  g_strStyleBase = oStyle.NameLocal
  g_strStyleBaseBWT = "Base"
  g_strGostType1 = "GostType1"
  g_strGostType1S = "GostType1S"
  g_strGostType1T = "GostType1T"
  g_strGostType2 = "GostType2"
  g_strGostType2L = "GostType2L"
  g_strGostType2LS = "GostType2LS"
  g_strGostType3 = "GostType3"
  g_strGostType4 = "GostType4"
  Set oStyle = ActiveDocument.Styles(wdStyleHeader)
  g_strStyleHeader = oStyle.NameLocal
  Set oStyle = ActiveDocument.Styles(wdStyleFooter)
  g_strStyleFooter = oStyle.NameLocal
  g_strStyleBwtTOC1 = "TOC1"
  g_strStyleBwtTOCA1ru = "TOC_A1_ru"
  g_strStyleBwtTOCA1en = "TOC_A1_en"
  g_strStyleBwtTOC2 = "TOC2"
  g_strStyleBwtTOC3 = "TOC3"
  g_strStyleBwtTOC4 = "TOC4"
  g_strStyleBwtTOC5 = "TOC5"
  g_strStyleNote1 = "Note1"
  g_strStyleNote2 = "Note2"
  g_strStyleExample1 = "Example1"
  g_strStyleExample2 = "Example2"
  g_strStyleBT = "Body1"
  g_strStyleBT2 = "Body2"
  g_strStyleBT3 = "Body3"
  g_strStyleBT4 = "Body4"
  g_strStyleBT5 = "Body5"
  g_strStyleBT6 = "Body6"
  g_strStyleBT_NoInd = "BodyN1"
  g_strStyleBT_NoInd2 = "BodyN2"
  g_strStyleBT_NoInd3 = "BodyN3"
  g_strStyleBT_NoInd4 = "BodyN4"
  g_strStyleBT2_Ind = "Body_B1"
  g_strStyleBT2_Ind2 = "Body_B2"
  g_strStyleBT2_Ind3 = "Body_B3"
  g_strStyleBT2_Ind4 = "Body_B4"
  g_strStyleBT2_NoInd = "Body_BN1"
  g_strStyleBT2_NoInd2 = "Body_BN2"
  g_strStyleBT2_NoInd3 = "Body_BN3"
  g_strStyleBT2_NoInd4 = "Body_BN4"
  g_strStyleBT3_Ind = "Body_C1"
  g_strStyleBT3_Ind2 = "Body_C2"
  g_strStyleBT3_Ind3 = "Body_C3"
  g_strStyleBT3_Ind4 = "Body_C4"
  g_strStyleBT3_NoInd = "Body_CN1"
  g_strStyleBT3_NoInd2 = "Body_CN2"
  g_strStyleBT3_NoInd3 = "Body_CN3"
  g_strStyleBT3_NoInd4 = "Body_CN4"
  g_strStyleBT4_Ind = "Body_A1"
  g_strStyleBT4_Ind2 = "Body_A2"
  g_strStyleBT4_Ind3 = "Body_A3"
  g_strStyleBT4_Ind4 = "Body_A4"
  g_strStyleBT4_NoInd = "Body_AN1"
  g_strStyleBT4_NoInd2 = "Body_AN2"
  g_strStyleBT4_NoInd3 = "Body_AN3"
  g_strStyleBT4_NoInd4 = "Body_AN4"
  g_strStyleAfterT1 = "AfterT1"
  g_strStyleAfterT2 = "AfterT2"
  g_strStyleBeforeT1 = "BeforeT1"
  g_strStyleBeforeT2 = "BeforeT2"
  g_strStyleAfterTOC = "AfterTOC"
  g_strStyleAfterT = "AfterT"
  g_strStyleBibliography = "Bib"
  g_strStyleBibliographyAH = "BibAH"
  g_strStyleBibliographyAlt = "Alt_Bib"
  g_strStyleBibliographyAHAlt = "Alt_BibAH"
  g_strStyleT1L = "T1_L"
  g_strStyleT1C = "T1_C"
  g_strStyleT1R = "T1_R"
  g_strStyleT1W = "T1_W"
  g_strStyleT1I = "T1_I"
  g_strStyleT2L = "T2_L"
  g_strStyleT2C = "T2_C"
  g_strStyleT2R = "T2_R"
  g_strStyleT2W = "T2_W"
  g_strStyleT2I = "T2_I"
  g_strStyleT3L = "T3_L"
  g_strStyleT3C = "T3_C"
  g_strStyleT3R = "T3_R"
  g_strStyleT3W = "T3_W"
  g_strStyleT3I = "T3_I"
  g_strStyleT4L = "T4_L"
  g_strStyleT4C = "T4_C"
  g_strStyleT4R = "T4_R"
  g_strStyleT4W = "T4_W"
  g_strStyleT4I = "T4_I"
  g_strStyleF1 = "F1"
  g_strStyleF2 = "F2"
  g_strStyleF3 = "F3"
  g_strStyleF4 = "F4"
  g_strStyleCaptionF1 = "Caption_F1"
  g_strStyleCaptionF1a = "Alt_Cap_F1"
  g_strStyleCaptionF2 = "Caption_F2"
  g_strStyleCaptionF3 = "Caption_F3"
  g_strStyleCaptionF4 = "Caption_F4"
  g_strStyleCaptionT0 = "Caption_T0"
  g_strStyleCaptionT0a = "Alt_Cap_T0"
  g_strStyleCaptionT1 = "Caption_T1"
  g_strStyleCaptionT1a = "Alt_Cap_T1"
  g_strStyleCaptionT2 = "Caption_T2"
  g_strStyleCaptionT3 = "Caption_T3"
  g_strStyleCaptionT4 = "Caption_T4"
  g_strStyleCaptionT5 = "Caption_T5"
  g_strStyleCaptionT5a = "Alt_Cap_T5"
  g_strStyleCaptionT6 = "Caption_T6"
  g_strStyleCaptionT7 = "Caption_T7"
  g_strStyleCaptionT8 = "Caption_T8"
  g_strStyleCaptionText = "Caption_"
  g_strStyleCaptionTextAlt = "Alt_Cap_"
  g_strStyleHF = "HF"
  g_strStyleBwtHeaderA4v = "Header"
  g_strStyleBwtHeaderA3h = "HeaderA3h"
  g_strStyleBwtHeaderA3v = "HeaderA3v"
  g_strStyleBwtHeaderA4v = "HeaderA4v"
  g_strStyleBwtFooterA3h = "FooterA3h"
  g_strStyleBwtFooterA3v = "FooterA3v"
  g_strStyleBwtFooterA4v = "FooterA4v"
  g_strStylePDHeaderA3h = "HeaderPA3h"
  g_strStylePDHeaderA3v = "HeaderPA3v"
  g_strStylePDHeaderA4v = "HeaderPA4v"
  g_strStylePDFooterA3h = "FooterPA3h"
  g_strStylePDFooterA3v = "FooterPA3v"
  g_strStylePDFooterA4v = "FooterPA4v"
  g_strStyleEq1L = "Eq1_L"
  g_strStyleEq1C = "Eq1_C"
  g_strStyleEq2L = "Eq2_L"
  g_strStyleEq2C = "Eq2_C"
  g_strStyleEq3L = "Eq3_L"
  g_strStyleEq3C = "Eq3_C"
  g_strStyleEq4L = "Eq4_L"
  g_strStyleEq4C = "Eq4_C"
  g_strStyleEqR = "Eq_R"
  g_strStyleEq1I = "Eq1_I"
  g_strStyleEq2I = "Eq2_I"
  g_strStyleEqExplan = "EqExplan"
  g_strStyleEqExplan2 = "EqExplan2"
  g_strStyleEqExplan3 = "EqExplan3"
  g_strStyleEqExplan4 = "EqExplan4"
  g_strStyleHNoNum1 = "HNoNum1"
  g_strStyleHNoNum2 = "HNoNum2"
  g_strStyleHNoNum3 = "HNoNum3"
  g_strStyleHNoNum4 = "HNoNum4"
  g_strStyleHNoNum5 = "Alt_HNN1"
  g_strStyleHNoNum6 = "Alt_HNN2"
  g_strStyleHNoNum7 = "HNoNum0"
  g_strStyleHNoNum8 = "Alt_HNN0"
  g_strStyleHNoNumText = "HNoNum"
  g_strStyleHNoNumTextAlt = "Alt_HNN"
Dim oStyleH1 As Style
Dim oStyleH2 As Style
Dim oStyleH3 As Style
Dim oStyleH4 As Style
Dim oStyleH5 As Style
Dim oStyleH6 As Style
Dim oStyleH7 As Style
Dim oStyleH8 As Style
Dim oStyleH9 As Style
  Set oStyleH1 = ActiveDocument.Styles(wdStyleHeading1)
  Set oStyleH2 = ActiveDocument.Styles(wdStyleHeading2)
  Set oStyleH3 = ActiveDocument.Styles(wdStyleHeading3)
  Set oStyleH4 = ActiveDocument.Styles(wdStyleHeading4)
  Set oStyleH5 = ActiveDocument.Styles(wdStyleHeading5)
  Set oStyleH6 = ActiveDocument.Styles(wdStyleHeading6)
  Set oStyleH7 = ActiveDocument.Styles(wdStyleHeading7)
  Set oStyleH8 = ActiveDocument.Styles(wdStyleHeading8)
  Set oStyleH9 = ActiveDocument.Styles(wdStyleHeading9)
  g_strStyleHeading1 = oStyleH1.NameLocal
  g_strStyleHeading2 = oStyleH2.NameLocal
  g_strStyleHeading3 = oStyleH3.NameLocal
  g_strStyleHeading4 = "h4"
  g_strStyleHeading5 = "h5"
  g_strStyleHeading6 = g_strStyleBibliography
  g_strStyleHeadingText1 = """h"
  g_strStyleHeadingText2 = ";h"
  g_strStyleHeadingTextAlt1 = """hh"
  g_strStyleHeadingTextAlt2 = ";hh"
  g_strStyleHI1 = "HI_1"
  g_strStyleHI2 = "HI_2"
  g_strStyleHI3 = "HI_3"
  g_strStyleHI4 = "HI_4"
  g_strStyleHI5 = "HI_5"
  g_strStyleHI6 = g_strStyleBibliography
  g_strStyleHIS1 = "H_1"
  g_strStyleHIS2 = "H_2"
  g_strStyleHIS3 = "H_3"
  g_strStyleHIS4 = "H_4"
  g_strStyleHIS5 = "H_5"
  g_strStyleHIS6 = g_strStyleBibliography
  g_strStyleHISA1 = oStyleH4.NameLocal
  g_strStyleHISA2 = oStyleH5.NameLocal
  g_strStyleHISA3 = "hh3"
  g_strStyleHISA4 = "hh4"
  g_strStyleHISA5 = "hh5"
  g_strStyleHISA6 = g_strStyleBibliographyAlt
  g_strStyleHHI1 = "HHI_1"
  g_strStyleHHI2 = "HHI_2"
  g_strStyleHHI3 = "HHI_3"
  g_strStyleHHI4 = "HHI_4"
  g_strStyleHHI5 = "HHI_5"
  g_strStyleHHI6 = g_strStyleBibliographyAlt
  g_strStyleHHIS1 = "HH_1"
  g_strStyleHHIS2 = "HH_2"
  g_strStyleHHIS3 = "HH_3"
  g_strStyleHHIS4 = "HH_4"
  g_strStyleHHIS5 = "HH_5"
  g_strStyleHHIS6 = g_strStyleBibliographyAlt
  g_strStyleAppendixHeading1 = oStyleH6.NameLocal
  g_strStyleAppendixHeading2 = oStyleH7.NameLocal
  g_strStyleAppendixHeading3 = "h8"
  g_strStyleAppendixHeading4 = "h9"
  g_strStyleAppendixHeading5 = "h10"
  g_strStyleAppendixHeading6 = g_strStyleBibliographyAH
  g_strStyleAHI1 = "HI_6"
  g_strStyleAHI2 = "HI_7"
  g_strStyleAHI3 = "HI_8"
  g_strStyleAHI4 = "HI_9"
  g_strStyleAHI5 = "HI_10"
  g_strStyleAHI6 = g_strStyleBibliographyAH
  g_strStyleAHIS1 = "H_6"
  g_strStyleAHIS2 = "H_7"
  g_strStyleAHIS3 = "H_8"
  g_strStyleAHIS4 = "H_9"
  g_strStyleAHIS5 = "H_10"
  g_strStyleAHIS6 = g_strStyleBibliographyAH
  g_strStyleAHISA1 = oStyleH8.NameLocal
  g_strStyleAHISA2 = oStyleH9.NameLocal
  g_strStyleAHISA3 = "hh8"
  g_strStyleAHISA4 = "hh9"
  g_strStyleAHISA5 = "hh10"
  g_strStyleAHISA6 = g_strStyleBibliographyAHAlt
  g_strStyleAHHI1 = "HHI_6"
  g_strStyleAHHI2 = "HHI_7"
  g_strStyleAHHI3 = "HHI_8"
  g_strStyleAHHI4 = "HHI_9"
  g_strStyleAHHI5 = "HHI_10"
  g_strStyleAHHI6 = g_strStyleBibliographyAHAlt
  g_strStyleAHHIS1 = "HH_6"
  g_strStyleAHHIS2 = "HH_7"
  g_strStyleAHHIS3 = "HH_8"
  g_strStyleAHHIS4 = "HH_9"
  g_strStyleAHHIS5 = "HH_10"
  g_strStyleAHHIS6 = g_strStyleBibliographyAHAlt
  g_strStyleBeforeHeading1 = "Before_h1"
  g_strStyleBeforeAppendixHeading1 = "Before_h6"
  g_strStyleBeforeHISA1 = "Before_hh1"
  g_strStyleBeforeAHISA1 = "Before_hh6"
  g_strCharacterStyleHideForRef = "HideRef"
  g_strCharacterStyleHideForList = "HideList"
  g_strCharacterStyle1 = "C1"
  g_strCharacterStyle2 = "C2"
  g_strCharacterStyle3 = "C3"
  g_strCharacterStyle4 = "C4"
  g_strCharacterStyleTable = "cTable"
  g_strCharacterStyleNote = "cNote"
  g_strCharacterStyleExample = "cExample"
  g_strCharacterStyleTerm = "cTerm"
  g_strTableStyleEquation = "bwt_Grid_Eq"
  g_strTableStyle1 = "bwt_Grid1"
  g_strTableStyle2 = "bwt_Grid2"
  g_strTableStyle3 = "bwt_Grid3"
  g_strTableStyle4 = "bwt_Grid4"
  g_strTableStyleInvisible = "bwt_Grid_Invisible"
  Call AddPrefixPostfixP
End Sub
Sub DefineStylesL()
  g_strStyleL1A7 = "L_List_7"
  g_strStyleL1A8 = "L_List_8"
  g_strStyleL1A9 = "L_List_9"
  g_strStyleL1X7 = "L_X_7"
  g_strStyleL1X8 = "L_X_8"
  g_strStyleL1X9 = "L_X_9"
  g_strStyleL1AltX7 = "L_Alt_X_7"
  g_strStyleL1AltX8 = "L_Alt_X_8"
  g_strStyleL1AltX9 = "L_Alt_X_9"
  g_strStyleL1T7 = "L_T_7"
  g_strStyleL1T8 = "L_T_8"
  g_strStyleL1T9 = "L_T_9"
  g_strStyleL1Main7 = "L_Main_7"
  g_strStyleL1Main8 = "L_Main_8"
  g_strStyleL1Main9 = "L_Main_9"
  g_strStyleL1AltMain7 = "L_Alt_M_7"
  g_strStyleL1AltMain8 = "L_Alt_M_8"
  g_strStyleL1AltMain9 = "L_Alt_M_9"
  g_strStyleL1N7 = "L_N_7"
  g_strStyleL1N8 = "L_N_8"
  g_strStyleL1N9 = "L_N_9"
  g_strStyleL1One7 = "L_One_7"
  g_strStyleL1One8 = "L_One_8"
  g_strStyleL1One9 = "L_One_9"
  g_strStyleL1Bullet7 = "L_Bullet_7"
  g_strStyleL1Bullet8 = "L_Bullet_8"
  g_strStyleL1Bullet9 = "L_Bullet_9"
  g_strStyleL2A7 = "L2_List_7"
  g_strStyleL2A8 = "L2_List_8"
  g_strStyleL2A9 = "L2_List_9"
  Call AddPrefixPostfixL
End Sub
Sub DefineListStyles()
  g_strListStyleA = "List_A"
  g_strListStyleA2 = "List_A2"
  g_strListStyleMain = "List_Main"
  g_strListStyleAltMain = "List_AltMain"
  g_strListStyleT = "List_Dot"
  g_strListStyleX = "List_Hyph"
  g_strListStyleAltX = "List_AltHyph"
  g_strListStyleN = "List_N"
  g_strListStyleOne = "List_One"
  g_strListStyleBullet = "List_Bullet"
  Call AddPrefixPostfixListStyles
End Sub
Sub DefineMatrixH(A)
  Call DefineListNumNames
  Call DefineStylesP
  A(1, 1) = g_strStyleHeading1
  A(2, 1) = g_strStyleHeading2
  A(3, 1) = g_strStyleHeading3
  A(4, 1) = g_strStyleHeading4
  A(5, 1) = g_strStyleHeading5
  A(6, 1) = g_strStyleHeading6
  A(1, 2) = g_strStyleHIS1
  A(2, 2) = g_strStyleHIS2
  A(3, 2) = g_strStyleHIS3
  A(4, 2) = g_strStyleHIS4
  A(5, 2) = g_strStyleHIS5
  A(6, 2) = g_strStyleHIS6
  A(1, 3) = g_strStyleHI1
  A(2, 3) = g_strStyleHI2
  A(3, 3) = g_strStyleHI3
  A(4, 3) = g_strStyleHI4
  A(5, 3) = g_strStyleHI5
  A(6, 3) = g_strStyleHI6
  A(1, 4) = g_strStyleHISA1
  A(2, 4) = g_strStyleHISA2
  A(3, 4) = g_strStyleHISA3
  A(4, 4) = g_strStyleHISA4
  A(5, 4) = g_strStyleHISA5
  A(6, 4) = g_strStyleHISA6
  A(1, 5) = g_strStyleHHIS1
  A(2, 5) = g_strStyleHHIS2
  A(3, 5) = g_strStyleHHIS3
  A(4, 5) = g_strStyleHHIS4
  A(5, 5) = g_strStyleHHIS5
  A(6, 5) = g_strStyleHHIS6
  A(1, 6) = g_strStyleHHI1
  A(2, 6) = g_strStyleHHI2
  A(3, 6) = g_strStyleHHI3
  A(4, 6) = g_strStyleHHI4
  A(5, 6) = g_strStyleHHI5
  A(6, 6) = g_strStyleHHI6
End Sub
Sub DefineMatrixAH(A)
  Call DefineListNumNames
  Call DefineStylesP
  A(1, 1) = g_strStyleAppendixHeading1
  A(2, 1) = g_strStyleAppendixHeading2
  A(3, 1) = g_strStyleAppendixHeading3
  A(4, 1) = g_strStyleAppendixHeading4
  A(5, 1) = g_strStyleAppendixHeading5
  A(6, 1) = g_strStyleAppendixHeading6
  A(1, 2) = g_strStyleAHI1
  A(2, 2) = g_strStyleAHI2
  A(3, 2) = g_strStyleAHI3
  A(4, 2) = g_strStyleAHI4
  A(5, 2) = g_strStyleAHI5
  A(6, 2) = g_strStyleAHI6
  A(1, 3) = g_strStyleAHIS1
  A(2, 3) = g_strStyleAHIS2
  A(3, 3) = g_strStyleAHIS3
  A(4, 3) = g_strStyleAHIS4
  A(5, 3) = g_strStyleAHIS5
  A(6, 3) = g_strStyleAHIS6
  A(1, 4) = g_strStyleAHISA1
  A(2, 4) = g_strStyleAHISA2
  A(3, 4) = g_strStyleAHISA3
  A(4, 4) = g_strStyleAHISA4
  A(5, 4) = g_strStyleAHISA5
  A(6, 4) = g_strStyleAHISA6
  A(1, 5) = g_strStyleAHHI1
  A(2, 5) = g_strStyleAHHI2
  A(3, 5) = g_strStyleAHHI3
  A(4, 5) = g_strStyleAHHI4
  A(5, 5) = g_strStyleAHHI5
  A(6, 5) = g_strStyleAHHI6
  A(1, 6) = g_strStyleAHHIS1
  A(2, 6) = g_strStyleAHHIS2
  A(3, 6) = g_strStyleAHHIS3
  A(4, 6) = g_strStyleAHHIS4
  A(5, 6) = g_strStyleAHHIS5
  A(6, 6) = g_strStyleAHHIS6
End Sub
Sub DefineMatrixListnumNames(A)
  Call DefineListNumNames
  A(1) = ""
  A(2) = g_strListNumNameL1X
  A(3) = g_strListNumNameL1AltX
  A(4) = g_strListNumNameL1T
  A(5) = g_strListNumNameL1Main
  A(6) = g_strListNumNameL1AltMain
  A(7) = g_strListNumNameL1N
  A(8) = g_strListNumNameL1One
  A(9) = g_strListNumNameL1Bullet
  A(10) = g_strListNumNameHAlt
  A(11) = g_strListNumNameAHAlt
  A(12) = g_strListNumNameH
  A(13) = g_strListNumNameAH
End Sub
Sub DefineMatrixL(A)
  Call DefineListNumNames
  Call DefineStylesL
  A(1) = ""
  A(2) = g_strStyleL1A7
  A(3) = g_strStyleL1A8
  A(4) = g_strStyleL1A9
  A(5) = g_strListNumNameL1X
  A(6) = g_strStyleL1X7
  A(7) = g_strStyleL1X8
  A(8) = g_strStyleL1X9
  A(9) = g_strListNumNameL1AltX
  A(10) = g_strStyleL1AltX7
  A(11) = g_strStyleL1AltX8
  A(12) = g_strStyleL1AltX9
  A(13) = g_strListNumNameL1T
  A(14) = g_strStyleL1T7
  A(15) = g_strStyleL1T8
  A(16) = g_strStyleL1T9
  A(17) = g_strListNumNameL1Main
  A(18) = g_strStyleL1Main7
  A(19) = g_strStyleL1Main8
  A(20) = g_strStyleL1Main9
  A(21) = g_strListNumNameL1AltMain
  A(22) = g_strStyleL1AltMain7
  A(23) = g_strStyleL1AltMain8
  A(24) = g_strStyleL1AltMain9
  A(25) = g_strListNumNameL1N
  A(26) = g_strStyleL1N7
  A(27) = g_strStyleL1N8
  A(28) = g_strStyleL1N9
  A(29) = g_strListNumNameL1One
  A(30) = g_strStyleL1One7
  A(31) = g_strStyleL1One8
  A(32) = g_strStyleL1One9
  A(33) = g_strListNumNameL1Bullet
  A(34) = g_strStyleL1Bullet7
  A(35) = g_strStyleL1Bullet8
  A(36) = g_strStyleL1Bullet9
  A(37) = ""
  A(38) = g_strStyleL2A7
  A(39) = g_strStyleL2A8
  A(40) = g_strStyleL2A9
End Sub
Sub AddPrefixPostfixP()
  Call DefinePrefixPostfix
Dim oStyle As Style
  Set oStyle = ActiveDocument.Styles(wdStyleNormal)
  If g_strStyleBase <> oStyle.NameLocal Then
    Call AddPP(g_strStyleBase, 1)
  End If
  Call AddPP(g_strStyleBaseBWT, 1)
  Call AddPP(g_strGostType1, 1)
  Call AddPP(g_strGostType1S, 1)
  Call AddPP(g_strGostType1T, 1)
  Call AddPP(g_strGostType2, 1)
  Call AddPP(g_strGostType2L, 1)
  Call AddPP(g_strGostType2LS, 1)
  Call AddPP(g_strGostType3, 1)
  Call AddPP(g_strGostType4, 1)
  Call AddPP(g_strStyleBwtTOC1, 1)
  Call AddPP(g_strStyleBwtTOCA1ru, 1)
  Call AddPP(g_strStyleBwtTOCA1en, 1)
  Call AddPP(g_strStyleBwtTOC2, 1)
  Call AddPP(g_strStyleBwtTOC3, 1)
  Call AddPP(g_strStyleBwtTOC4, 1)
  Call AddPP(g_strStyleBwtTOC5, 1)
  Call AddPP(g_strStyleNote1, 1)
  Call AddPP(g_strStyleNote2, 1)
  Call AddPP(g_strStyleExample1, 1)
  Call AddPP(g_strStyleExample2, 1)
  Call AddPP(g_strStyleBT, 1)
  Call AddPP(g_strStyleBT2, 1)
  Call AddPP(g_strStyleBT3, 1)
  Call AddPP(g_strStyleBT4, 1)
  Call AddPP(g_strStyleBT5, 1)
  Call AddPP(g_strStyleBT6, 1)
  Call AddPP(g_strStyleBT_NoInd, 1)
  Call AddPP(g_strStyleBT_NoInd2, 1)
  Call AddPP(g_strStyleBT_NoInd3, 1)
  Call AddPP(g_strStyleBT_NoInd4, 1)
  Call AddPP(g_strStyleBT2_Ind, 1)
  Call AddPP(g_strStyleBT2_Ind2, 1)
  Call AddPP(g_strStyleBT2_Ind3, 1)
  Call AddPP(g_strStyleBT2_Ind4, 1)
  Call AddPP(g_strStyleBT2_NoInd, 1)
  Call AddPP(g_strStyleBT2_NoInd2, 1)
  Call AddPP(g_strStyleBT2_NoInd3, 1)
  Call AddPP(g_strStyleBT2_NoInd4, 1)
  Call AddPP(g_strStyleBT3_Ind, 1)
  Call AddPP(g_strStyleBT3_Ind2, 1)
  Call AddPP(g_strStyleBT3_Ind3, 1)
  Call AddPP(g_strStyleBT3_Ind4, 1)
  Call AddPP(g_strStyleBT3_NoInd, 1)
  Call AddPP(g_strStyleBT3_NoInd2, 1)
  Call AddPP(g_strStyleBT3_NoInd3, 1)
  Call AddPP(g_strStyleBT3_NoInd4, 1)
  Call AddPP(g_strStyleBT4_Ind, 1)
  Call AddPP(g_strStyleBT4_Ind2, 1)
  Call AddPP(g_strStyleBT4_Ind3, 1)
  Call AddPP(g_strStyleBT4_Ind4, 1)
  Call AddPP(g_strStyleBT4_NoInd, 1)
  Call AddPP(g_strStyleBT4_NoInd2, 1)
  Call AddPP(g_strStyleBT4_NoInd3, 1)
  Call AddPP(g_strStyleBT4_NoInd4, 1)
  Call AddPP(g_strStyleAfterT1, 1)
  Call AddPP(g_strStyleAfterT2, 1)
  Call AddPP(g_strStyleBeforeT1, 1)
  Call AddPP(g_strStyleBeforeT2, 1)
  Call AddPP(g_strStyleAfterTOC, 1)
  Call AddPP(g_strStyleAfterT, 1)
  Call AddPP(g_strStyleBibliography, 1)
  Call AddPP(g_strStyleBibliographyAH, 1)
  Call AddPP(g_strStyleBibliographyAlt, 1)
  Call AddPP(g_strStyleBibliographyAHAlt, 1)
  Call AddPP(g_strStyleT1L, 1)
  Call AddPP(g_strStyleT1C, 1)
  Call AddPP(g_strStyleT1R, 1)
  Call AddPP(g_strStyleT1W, 1)
  Call AddPP(g_strStyleT1I, 1)
  Call AddPP(g_strStyleT2L, 1)
  Call AddPP(g_strStyleT2C, 1)
  Call AddPP(g_strStyleT2R, 1)
  Call AddPP(g_strStyleT2W, 1)
  Call AddPP(g_strStyleT2I, 1)
  Call AddPP(g_strStyleT3L, 1)
  Call AddPP(g_strStyleT3C, 1)
  Call AddPP(g_strStyleT3R, 1)
  Call AddPP(g_strStyleT3W, 1)
  Call AddPP(g_strStyleT3I, 1)
  Call AddPP(g_strStyleT4L, 1)
  Call AddPP(g_strStyleT4C, 1)
  Call AddPP(g_strStyleT4R, 1)
  Call AddPP(g_strStyleT4W, 1)
  Call AddPP(g_strStyleT4I, 1)
  Call AddPP(g_strStyleF1, 1)
  Call AddPP(g_strStyleF2, 1)
  Call AddPP(g_strStyleF3, 1)
  Call AddPP(g_strStyleF4, 1)
  Call AddPP(g_strStyleCaptionF1, 1)
  Call AddPP(g_strStyleCaptionF1a, 1)
  Call AddPP(g_strStyleCaptionF2, 1)
  Call AddPP(g_strStyleCaptionF3, 1)
  Call AddPP(g_strStyleCaptionF4, 1)
  Call AddPP(g_strStyleCaptionT0, 1)
  Call AddPP(g_strStyleCaptionT0a, 1)
  Call AddPP(g_strStyleCaptionT1, 1)
  Call AddPP(g_strStyleCaptionT1a, 1)
  Call AddPP(g_strStyleCaptionT2, 1)
  Call AddPP(g_strStyleCaptionT3, 1)
  Call AddPP(g_strStyleCaptionT4, 1)
  Call AddPP(g_strStyleCaptionT5, 1)
  Call AddPP(g_strStyleCaptionT5a, 1)
  Call AddPP(g_strStyleCaptionT6, 1)
  Call AddPP(g_strStyleCaptionT7, 1)
  Call AddPP(g_strStyleCaptionT8, 1)
  Call AddPP(g_strStyleHF, 1)
  Call AddPP(g_strStyleBwtHeaderA3h, 1)
  Call AddPP(g_strStyleBwtHeaderA3v, 1)
  Call AddPP(g_strStyleBwtHeaderA4v, 1)
  Call AddPP(g_strStyleBwtFooterA3h, 1)
  Call AddPP(g_strStyleBwtFooterA3v, 1)
  Call AddPP(g_strStyleBwtFooterA4v, 1)
  Call AddPP(g_strStylePDHeaderA3h, 1)
  Call AddPP(g_strStylePDHeaderA3v, 1)
  Call AddPP(g_strStylePDHeaderA4v, 1)
  Call AddPP(g_strStylePDFooterA3h, 1)
  Call AddPP(g_strStylePDFooterA3v, 1)
  Call AddPP(g_strStylePDFooterA4v, 1)
  Call AddPP(g_strStyleEq1L, 1)
  Call AddPP(g_strStyleEq1C, 1)
  Call AddPP(g_strStyleEq2L, 1)
  Call AddPP(g_strStyleEq2C, 1)
  Call AddPP(g_strStyleEq3L, 1)
  Call AddPP(g_strStyleEq3C, 1)
  Call AddPP(g_strStyleEq4L, 1)
  Call AddPP(g_strStyleEq4C, 1)
  Call AddPP(g_strStyleEqR, 1)
  Call AddPP(g_strStyleEq1I, 1)
  Call AddPP(g_strStyleEq2I, 1)
  Call AddPP(g_strStyleEqExplan, 1)
  Call AddPP(g_strStyleEqExplan2, 1)
  Call AddPP(g_strStyleEqExplan3, 1)
  Call AddPP(g_strStyleEqExplan4, 1)
  Call AddPP(g_strStyleHNoNum1, 1)
  Call AddPP(g_strStyleHNoNum2, 1)
  Call AddPP(g_strStyleHNoNum3, 1)
  Call AddPP(g_strStyleHNoNum4, 1)
  Call AddPP(g_strStyleHNoNum5, 1)
  Call AddPP(g_strStyleHNoNum6, 1)
  Call AddPP(g_strStyleHNoNum7, 1)
  Call AddPP(g_strStyleHNoNum8, 1)
  Call AddPP(g_strStyleHeading6, 1)
  Call AddPP(g_strStyleHI1, 1)
  Call AddPP(g_strStyleHI2, 1)
  Call AddPP(g_strStyleHI3, 1)
  Call AddPP(g_strStyleHI4, 1)
  Call AddPP(g_strStyleHI5, 1)
  Call AddPP(g_strStyleHI6, 1)
  Call AddPP(g_strStyleHIS1, 1)
  Call AddPP(g_strStyleHIS2, 1)
  Call AddPP(g_strStyleHIS3, 1)
  Call AddPP(g_strStyleHIS4, 1)
  Call AddPP(g_strStyleHIS5, 1)
  Call AddPP(g_strStyleHIS6, 1)
  Call AddPP(g_strStyleHISA6, 1)
  Call AddPP(g_strStyleHHI1, 1)
  Call AddPP(g_strStyleHHI2, 1)
  Call AddPP(g_strStyleHHI3, 1)
  Call AddPP(g_strStyleHHI4, 1)
  Call AddPP(g_strStyleHHI5, 1)
  Call AddPP(g_strStyleHHI6, 1)
  Call AddPP(g_strStyleHHIS1, 1)
  Call AddPP(g_strStyleHHIS2, 1)
  Call AddPP(g_strStyleHHIS3, 1)
  Call AddPP(g_strStyleHHIS4, 1)
  Call AddPP(g_strStyleHHIS5, 1)
  Call AddPP(g_strStyleHHIS6, 1)
  Call AddPP(g_strStyleAppendixHeading6, 1)
  Call AddPP(g_strStyleAHI1, 1)
  Call AddPP(g_strStyleAHI2, 1)
  Call AddPP(g_strStyleAHI3, 1)
  Call AddPP(g_strStyleAHI4, 1)
  Call AddPP(g_strStyleAHI5, 1)
  Call AddPP(g_strStyleAHI6, 1)
  Call AddPP(g_strStyleAHIS1, 1)
  Call AddPP(g_strStyleAHIS2, 1)
  Call AddPP(g_strStyleAHIS3, 1)
  Call AddPP(g_strStyleAHIS4, 1)
  Call AddPP(g_strStyleAHIS5, 1)
  Call AddPP(g_strStyleAHIS6, 1)
  Call AddPP(g_strStyleAHISA6, 1)
  Call AddPP(g_strStyleAHHI1, 1)
  Call AddPP(g_strStyleAHHI2, 1)
  Call AddPP(g_strStyleAHHI3, 1)
  Call AddPP(g_strStyleAHHI4, 1)
  Call AddPP(g_strStyleAHHI5, 1)
  Call AddPP(g_strStyleAHHI6, 1)
  Call AddPP(g_strStyleAHHIS1, 1)
  Call AddPP(g_strStyleAHHIS2, 1)
  Call AddPP(g_strStyleAHHIS3, 1)
  Call AddPP(g_strStyleAHHIS4, 1)
  Call AddPP(g_strStyleAHHIS5, 1)
  Call AddPP(g_strStyleAHHIS6, 1)
  Call AddPP(g_strStyleBeforeHeading1, 1)
  Call AddPP(g_strStyleBeforeAppendixHeading1, 1)
  Call AddPP(g_strStyleBeforeHISA1, 1)
  Call AddPP(g_strStyleBeforeAHISA1, 1)
  Call AddPP(g_strCharacterStyleHideForRef, 2)
  Call AddPP(g_strCharacterStyleHideForList, 2)
  Call AddPP(g_strCharacterStyle1, 2)
  Call AddPP(g_strCharacterStyle2, 2)
  Call AddPP(g_strCharacterStyle3, 2)
  Call AddPP(g_strCharacterStyle4, 2)
  Call AddPP(g_strCharacterStyleTable, 2)
  Call AddPP(g_strCharacterStyleNote, 2)
  Call AddPP(g_strCharacterStyleExample, 2)
  Call AddPP(g_strCharacterStyleTerm, 2)
End Sub
Sub AddPrefixPostfixL()
  Call DefinePrefixPostfix
  Call AddPP(g_strStyleL1A7, 1)
  Call AddPP(g_strStyleL1A8, 1)
  Call AddPP(g_strStyleL1A9, 1)
  Call AddPP(g_strStyleL1X7, 1)
  Call AddPP(g_strStyleL1X8, 1)
  Call AddPP(g_strStyleL1X9, 1)
  Call AddPP(g_strStyleL1AltX7, 1)
  Call AddPP(g_strStyleL1AltX8, 1)
  Call AddPP(g_strStyleL1AltX9, 1)
  Call AddPP(g_strStyleL1T7, 1)
  Call AddPP(g_strStyleL1T8, 1)
  Call AddPP(g_strStyleL1T9, 1)
  Call AddPP(g_strStyleL1Main7, 1)
  Call AddPP(g_strStyleL1Main8, 1)
  Call AddPP(g_strStyleL1Main9, 1)
  Call AddPP(g_strStyleL1AltMain7, 1)
  Call AddPP(g_strStyleL1AltMain8, 1)
  Call AddPP(g_strStyleL1AltMain9, 1)
  Call AddPP(g_strStyleL1N7, 1)
  Call AddPP(g_strStyleL1N8, 1)
  Call AddPP(g_strStyleL1N9, 1)
  Call AddPP(g_strStyleL1One7, 1)
  Call AddPP(g_strStyleL1One8, 1)
  Call AddPP(g_strStyleL1One9, 1)
  Call AddPP(g_strStyleL1Bullet7, 1)
  Call AddPP(g_strStyleL1Bullet8, 1)
  Call AddPP(g_strStyleL1Bullet9, 1)
  Call AddPP(g_strStyleL2A7, 1)
  Call AddPP(g_strStyleL2A8, 1)
  Call AddPP(g_strStyleL2A9, 1)
End Sub
Sub AddPrefixPostfixListStyles()
  Call DefinePrefixPostfix
  Call AddPP(g_strListStyleA, 3)
  Call AddPP(g_strListStyleA2, 3)
  Call AddPP(g_strListStyleMain, 3)
  Call AddPP(g_strListStyleT, 3)
  Call AddPP(g_strListStyleX, 3)
  Call AddPP(g_strListStyleN, 3)
  Call AddPP(g_strListStyleOne, 3)
  Call AddPP(g_strListStyleBullet, 3)
End Sub
Sub AddPP(ByRef strStyleName, intStyleType)
  Select Case intStyleType
    Case 1
      strStyleName = g_strPrefixParagraphStyle & strStyleName & g_strPostfixParagraphStyle
    Case 2
      strStyleName = g_strPrefixCharacterStyle & strStyleName & g_strPostfixCharacterStyle
    Case 3
      strStyleName = g_strPrefixListStyle & strStyleName & g_strPostfixListStyle
    Case 4
      strStyleName = g_strPrefixTableStyle & strStyleName & g_strPostfixTableStyle
  End Select
End Sub
