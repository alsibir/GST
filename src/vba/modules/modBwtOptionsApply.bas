Attribute VB_Name = "modBwtOptionsApply"
' Назначение — Применение настроек нумерации и подписей к оформляемому документу.
' Вход — Параметры ГСТ, стили и существующие заголовки, списки и подписи документа.
' Обработка — Настраивает уровни заголовков и списков, исправляет нумерацию и обрабатывает подписи
'   рисунков, таблиц и формул.
' Выход — Нумерация и оформление обработанных элементов соответствуют выбранным параметрам.
Option Explicit
Option Private Module
Public Sub OptionsApplyLists()
Dim myRange As Range
Dim x1, x2
  x1 = Selection.Range.Start
  x2 = Selection.Range.End
  Set myRange = ActiveDocument.Range(Start:=x1, End:=x2)
  Call DefineStylesL
  Call DefineListNumNames
Dim bSAL1 As Byte
  Call DefineWordVariable(True, wv_SymbolAfterL1, g_bDefaultSymbolAfterL1, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1X7, g_strListNumNameL1X, 7, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1X8, g_strListNumNameL1X, 8, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1X9, g_strListNumNameL1X, 9, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1AltX7, g_strListNumNameL1AltX, 7, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1AltX8, g_strListNumNameL1AltX, 8, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1AltX9, g_strListNumNameL1AltX, 9, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1T7, g_strListNumNameL1T, 7, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1T8, g_strListNumNameL1T, 8, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1T9, g_strListNumNameL1T, 9, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1Main7, g_strListNumNameL1Main, 7, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1Main8, g_strListNumNameL1Main, 8, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1Main9, g_strListNumNameL1Main, 9, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1AltMain7, g_strListNumNameL1AltMain, 7, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1AltMain8, g_strListNumNameL1AltMain, 8, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1AltMain9, g_strListNumNameL1AltMain, 9, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1N7, g_strListNumNameL1N, 7, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1N8, g_strListNumNameL1N, 8, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1N9, g_strListNumNameL1N, 9, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1One7, g_strListNumNameL1One, 7, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1One8, g_strListNumNameL1One, 8, bSAL1)
  Call RepairHeadingsOrLists(g_strStyleL1One9, g_strListNumNameL1One, 9, bSAL1)
  Call ClearFindDialog
  myRange.Select
  Call ReopenRefDialog
End Sub
Public Sub OptionsApplyHeadings(sLevels As String)
  Application.ScreenUpdating = False
  Dim blnP2 As Boolean
  If ActiveWindow.View.ShowAll = False Then
    blnP2 = False
    ActiveWindow.View.ShowAll = True
  Else
    blnP2 = True
  End If
Dim myRange As Range
Dim x1, x2
  x1 = Selection.Range.Start
  x2 = Selection.Range.End
  Set myRange = ActiveDocument.Range(Start:=x1, End:=x2)
  Call DefineStylesP
  Call DefineListNumNames
Dim bSAH1 As Byte
Dim bSAAH1 As Byte
Dim bSAH2 As Byte
Dim bSAHI2 As Byte
Dim bSAHIS2 As Byte
Dim bSABibl As Byte
  Call DefineWordVariable(True, wv_SymbolAfterH1, g_bDefaultSymbolAfterH1, bSAH1)
  Call DefineWordVariable(True, wv_SymbolAfterAH1, g_bDefaultSymbolAfterAH1, bSAAH1)
  Call DefineWordVariable(True, wv_SymbolAfterH2, g_bDefaultSymbolAfterH2, bSAH2)
  Call DefineWordVariable(True, wv_SymbolAfterHI2, g_bDefaultSymbolAfterHI2, bSAHI2)
  Call DefineWordVariable(True, wv_SymbolAfterHIS2, g_bDefaultSymbolAfterHIS2, bSAHIS2)
  Call DefineWordVariable(True, wv_SymbolAfterBibl, g_bDefaultSymbolAfterBibl, bSABibl)
  Selection.WholeStory
  Select Case sLevels
    Case "1"
      Call OptionsApplyHeadings1(bSAH1, bSAAH1, bSAH2)
    Case "1-5"
      Call OptionsApplyHeadings1(bSAH1, bSAAH1, bSAH2)
      Call OptionsApplyHeadings25(bSAH2, bSAHI2, bSAHIS2)
    Case "6"
      Call OptionsApplyHeadings6(bSABibl)
    Case "1-6"
      Call OptionsApplyHeadings1(bSAH1, bSAAH1, bSAH2)
      Call OptionsApplyHeadings25(bSAH2, bSAHI2, bSAHIS2)
      Call OptionsApplyHeadings6(bSABibl)
    Case Else
      MsgBox "какая-то ошибка"
      Exit Sub
  End Select
  Call ClearFindDialog
  myRange.Select
  Call ReopenRefDialog
  If blnP2 = False Then ActiveWindow.View.ShowAll = False
  Application.ScreenUpdating = True
End Sub
Public Sub OptionsApplyHeadings1(bSAH1 As Byte, bSAAH1 As Byte, bSAH2 As Byte)
Dim blnUseListnumH1 As Variant
  Call DefineWordVariable(True, wv_UseListnumH1, g_blnDefaultUseListnumH1, blnUseListnumH1)
Dim blnAltApps As Variant
  Call DefineWordVariable(True, wv_AltApps, g_blnDefaultAltApps, blnAltApps)
Dim blnDirectFormatting As Variant
  Call DefineWordVariable(True, wv_DirectFormatting, g_blnDefaultDirectFormatting, blnDirectFormatting)
  Call RepairHeadingsOrLists(g_strStyleHeading1, g_strListNumNameH, 1, 0)
  Call RepairHeadingsOrLists(g_strStyleHISA1, g_strListNumNameHAlt, 1, 0)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading1, g_strListNumNameAH, 1, 0)
  Call RepairHeadingsOrLists(g_strStyleAHISA1, g_strListNumNameAHAlt, 1, 0)
  If blnUseListnumH1 = False Then
    g_strListNumNameH = ""
    g_strListNumNameAH = ""
    g_strListNumNameHAlt = ""
    g_strListNumNameAHAlt = ""
  End If
  Call RepairHeadingsOrLists(g_strStyleHeading1, g_strListNumNameH, 1, bSAH1)
  Call RepairHeadingsOrLists(g_strStyleHI1, g_strListNumNameH, 1, bSAH1)
  Call RepairHeadingsOrLists(g_strStyleHIS1, g_strListNumNameH, 1, bSAH1)
  Call RepairHeadingsOrLists(g_strStyleHISA1, g_strListNumNameHAlt, 1, bSAH1)
  Call RepairHeadingsOrLists(g_strStyleHHI1, g_strListNumNameHAlt, 1, bSAH1)
  Call RepairHeadingsOrLists(g_strStyleHHIS1, g_strListNumNameHAlt, 1, bSAH1)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading1, g_strListNumNameAH, 1, bSAAH1)
  Call RepairHeadingsOrLists(g_strStyleAHI1, g_strListNumNameAH, 1, bSAAH1)
  Call RepairHeadingsOrLists(g_strStyleAHIS1, g_strListNumNameAH, 1, bSAAH1)
  Call RepairHeadingsOrLists(g_strStyleAHISA1, g_strListNumNameAHAlt, 1, bSAAH1)
  Call RepairHeadingsOrLists(g_strStyleAHHI1, g_strListNumNameAHAlt, 1, bSAAH1)
  Call RepairHeadingsOrLists(g_strStyleAHHIS1, g_strListNumNameAHAlt, 1, bSAAH1)
End Sub
Public Sub OptionsApplyHeadings25(bSAH2 As Byte, bSAHI2 As Byte, bSAHIS2 As Byte)
Dim blnUseListnumH1 As Variant
  Call DefineWordVariable(True, wv_UseListnumH1, g_blnDefaultUseListnumH1, blnUseListnumH1)
  Call RepairHeadingsOrLists(g_strStyleHeading2, g_strListNumNameH, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleHeading3, g_strListNumNameH, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleHeading4, g_strListNumNameH, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleHeading5, g_strListNumNameH, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading2, g_strListNumNameAH, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading3, g_strListNumNameAH, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading4, g_strListNumNameAH, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading5, g_strListNumNameAH, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleHI2, g_strListNumNameH, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleHI3, g_strListNumNameH, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleHI4, g_strListNumNameH, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleHI5, g_strListNumNameH, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleAHI2, g_strListNumNameAH, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleAHI3, g_strListNumNameAH, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleAHI4, g_strListNumNameAH, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleAHI5, g_strListNumNameAH, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleHIS2, g_strListNumNameH, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleHIS3, g_strListNumNameH, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleHIS4, g_strListNumNameH, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleHIS5, g_strListNumNameH, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleAHIS2, g_strListNumNameAH, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleAHIS3, g_strListNumNameAH, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleAHIS4, g_strListNumNameAH, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleAHIS5, g_strListNumNameAH, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleHISA2, g_strListNumNameHAlt, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleHISA3, g_strListNumNameHAlt, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleHISA4, g_strListNumNameHAlt, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleHISA5, g_strListNumNameHAlt, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleAHISA2, g_strListNumNameAHAlt, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleAHISA3, g_strListNumNameAHAlt, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleAHISA4, g_strListNumNameAHAlt, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleAHISA5, g_strListNumNameAHAlt, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleHHI2, g_strListNumNameHAlt, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleHHI3, g_strListNumNameHAlt, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleHHI4, g_strListNumNameHAlt, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleHHI5, g_strListNumNameHAlt, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHI2, g_strListNumNameAHAlt, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHI3, g_strListNumNameAHAlt, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHI4, g_strListNumNameAHAlt, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHI5, g_strListNumNameAHAlt, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleHHIS2, g_strListNumNameHAlt, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleHHIS3, g_strListNumNameHAlt, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleHHIS4, g_strListNumNameHAlt, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleHHIS5, g_strListNumNameHAlt, 5, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHIS2, g_strListNumNameAHAlt, 2, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHIS3, g_strListNumNameAHAlt, 3, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHIS4, g_strListNumNameAHAlt, 4, 0)
  Call RepairHeadingsOrLists(g_strStyleAHHIS5, g_strListNumNameAHAlt, 5, 0)
  If blnUseListnumH1 = False Then
    g_strListNumNameH = ""
    g_strListNumNameAH = ""
    g_strListNumNameHAlt = ""
    g_strListNumNameAHAlt = ""
  End If
  Call RepairHeadingsOrLists(g_strStyleHeading2, g_strListNumNameH, 2, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHeading3, g_strListNumNameH, 3, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHeading4, g_strListNumNameH, 4, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHeading5, g_strListNumNameH, 5, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading2, g_strListNumNameAH, 2, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading3, g_strListNumNameAH, 3, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading4, g_strListNumNameAH, 4, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAppendixHeading5, g_strListNumNameAH, 5, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHISA2, g_strListNumNameHAlt, 2, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHISA3, g_strListNumNameHAlt, 3, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHISA4, g_strListNumNameHAlt, 4, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHISA5, g_strListNumNameHAlt, 5, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAHISA2, g_strListNumNameAHAlt, 2, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAHISA3, g_strListNumNameAHAlt, 3, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAHISA4, g_strListNumNameAHAlt, 4, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleAHISA5, g_strListNumNameAHAlt, 5, bSAH2)
  Call RepairHeadingsOrLists(g_strStyleHI2, g_strListNumNameH, 2, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHI3, g_strListNumNameH, 3, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHI4, g_strListNumNameH, 4, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHI5, g_strListNumNameH, 5, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHI2, g_strListNumNameAH, 2, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHI3, g_strListNumNameAH, 3, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHI4, g_strListNumNameAH, 4, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHI5, g_strListNumNameAH, 5, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHHI2, g_strListNumNameHAlt, 2, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHHI3, g_strListNumNameHAlt, 3, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHHI4, g_strListNumNameHAlt, 4, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHHI5, g_strListNumNameHAlt, 5, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHHI2, g_strListNumNameAHAlt, 2, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHHI3, g_strListNumNameAHAlt, 3, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHHI4, g_strListNumNameAHAlt, 4, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleAHHI5, g_strListNumNameAHAlt, 5, bSAHI2)
  Call RepairHeadingsOrLists(g_strStyleHIS2, g_strListNumNameH, 2, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleHIS3, g_strListNumNameH, 3, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleHIS4, g_strListNumNameH, 4, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleHIS5, g_strListNumNameH, 5, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHIS2, g_strListNumNameAH, 2, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHIS3, g_strListNumNameAH, 3, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHIS4, g_strListNumNameAH, 4, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHIS5, g_strListNumNameAH, 5, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleHHIS2, g_strListNumNameHAlt, 2, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleHHIS3, g_strListNumNameHAlt, 3, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleHHIS4, g_strListNumNameHAlt, 4, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleHHIS5, g_strListNumNameHAlt, 5, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHHIS2, g_strListNumNameAHAlt, 2, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHHIS3, g_strListNumNameAHAlt, 3, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHHIS4, g_strListNumNameAHAlt, 4, bSAHIS2)
  Call RepairHeadingsOrLists(g_strStyleAHHIS5, g_strListNumNameAHAlt, 5, bSAHIS2)
End Sub
Public Sub OptionsApplyHeadings6(bSABibl As Byte)
Dim blnUseListnumH1 As Variant
  Call DefineWordVariable(True, wv_UseListnumH1, g_blnDefaultUseListnumH1, blnUseListnumH1)
  Call RepairHeadingsOrLists(g_strStyleBibliography, g_strListNumNameH, 6, 0)
  Call RepairHeadingsOrLists(g_strStyleBibliographyAH, g_strListNumNameAH, 6, 0)
  Call RepairHeadingsOrLists(g_strStyleBibliographyAlt, g_strListNumNameHAlt, 6, 0)
  Call RepairHeadingsOrLists(g_strStyleBibliographyAHAlt, g_strListNumNameAHAlt, 6, 0)
  If blnUseListnumH1 = False Then
    g_strListNumNameH = ""
    g_strListNumNameAH = ""
    g_strListNumNameHAlt = ""
    g_strListNumNameAHAlt = ""
  End If
  Call RepairHeadingsOrLists(g_strStyleBibliography, g_strListNumNameH, 6, bSABibl)
  Call RepairHeadingsOrLists(g_strStyleBibliographyAH, g_strListNumNameAH, 6, bSABibl)
  Call RepairHeadingsOrLists(g_strStyleBibliographyAlt, g_strListNumNameHAlt, 6, bSABibl)
  Call RepairHeadingsOrLists(g_strStyleBibliographyAHAlt, g_strListNumNameAHAlt, 6, bSABibl)
End Sub
Sub RepairHeadingsOrLists( _
      strStyleName As String, _
      strListnumName As String, _
      bLevel As Byte, _
      bSA As Byte, _
      Optional x)
Dim lngStart As Long, lngEnd As Long
Dim oRng As Range
Dim blnKeepWithNext As Boolean
Dim Par As Paragraph
Dim strSymbol As String
Dim lngNumberOfPar As Long
Dim lngFirstPar As Long
Dim i As Long
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  ActiveDocument.Range(Start:=lngStart, End:=lngStart).Select
  Selection.StartOf Unit:=wdParagraph
  Select Case bSA
    Case 0
      strSymbol = ""
    Case 1
      strSymbol = " "
    Case 2
      strSymbol = vbTab
    Case 3
      strSymbol = VBA.Chr(11)
  End Select
Dim xTmp
  xTmp = 0
  Do
    Selection.Find.ClearFormatting
    Selection.Find.Style = ActiveDocument.Styles(strStyleName)
    Selection.Find.Replacement.ClearFormatting
    With Selection.Find
      .Text = ""
      .Replacement.Text = ""
      .Forward = True
      .Wrap = wdFindStop
      .Format = True
      .MatchCase = False
      .MatchWholeWord = False
      .MatchWildcards = False
      .MatchSoundsLike = False
      .MatchAllWordForms = False
    End With
    If Selection.Find.Execute Then
      If Selection.Range.Start < lngEnd Or IsMissing(x) = True Then
        If Selection.Paragraphs(1).Style = strStyleName Then
          blnKeepWithNext = Selection.Paragraphs(1).Format.KeepWithNext
          Call OneListNumH(g_strListNumNamePrefix, strListnumName, bLevel, strSymbol, strStyleName)
          If Selection.Paragraphs(1).Format.KeepWithNext <> blnKeepWithNext Then
            Selection.Paragraphs(1).Format.KeepWithNext = blnKeepWithNext
          End If
        End If
        Selection.MoveDown Unit:=wdParagraph, Count:=1
        If xTmp = Selection.Range.End Then
          Exit Do
        Else
          xTmp = Selection.Range.End
        End If
        If Not (IsMissing(x)) Then
          If xTmp >= oRng.End Then Exit Do
        End If
      Else
        Exit Do
      End If
    Else
      Exit Do
    End If
  Loop
  oRng.Select
End Sub
Sub ApplyOtherOptionsFTE(Optional bSelected)
Dim bChapterNumberF As Byte
Dim bChapterNumberT As Byte
Dim bChapterNumberE As Byte
Dim bChapterNumberAFTE As Byte
Dim bChapterNumberFa As Byte
Dim bChapterNumberTa As Byte
Dim bChapterNumberEa As Byte
Dim bChapterNumberAFTEa As Byte
Dim strTextLabelFigure As String
Dim strTextLabelTable As String
Dim strTextLabelEquation As String
Dim strTextLabelFigureA As String
Dim strTextLabelTableA As String
Dim strTextLabelEquationA As String
Dim strSymbolF As String
Dim strSymbolT As String
Dim strSymbolFa As String
Dim strSymbolTa As String
Dim blnInsertCaptionSuffixFT As Boolean
Dim strCaptionSuffixFT As String
Dim blnInsertCaptionSuffixAFT As Variant
Dim strCaptionSuffixAFT As String
Dim strCaptionLabelF As String
Dim strCaptionLabelAF As String
Dim strCaptionLabelT As String
Dim strCaptionLabelAT As String
Dim strCaptionLabelE As String
Dim strCaptionLabelAE As String
Dim strCaptionLabelFa As String
Dim strCaptionLabelAFa As String
Dim strCaptionLabelTa As String
Dim strCaptionLabelATa As String
Dim strCaptionLabelEa As String
Dim strCaptionLabelAEa As String
  Call DefineOptionVariables
  Call DefineStylesP
  Call DefineWordVariable(True, wv_NumberingF, g_bDefaultNumberingF, bChapterNumberF)
  Call DefineWordVariable(True, wv_NumberingT, g_bDefaultNumberingT, bChapterNumberT)
  Call DefineWordVariable(True, wv_NumberingE, g_bDefaultNumberingE, bChapterNumberE)
  Call DefineWordVariable(True, wv_NumberingAFTE, g_bDefaultNumberingAFTE, bChapterNumberAFTE)
  Call DefineWordVariable(True, wv_NumberingFa, g_bDefaultNumberingFa, bChapterNumberFa)
  Call DefineWordVariable(True, wv_NumberingTa, g_bDefaultNumberingTa, bChapterNumberTa)
  Call DefineWordVariable(True, wv_NumberingEa, g_bDefaultNumberingEa, bChapterNumberEa)
  Call DefineWordVariable(True, wv_NumberingAFTEa, g_bDefaultNumberingAFTEa, bChapterNumberAFTEa)
  Call DefineWordVariable(True, wv_TextLabelFigure, g_strDefaultTextLabelFigure, strTextLabelFigure)
  Call DefineWordVariable(True, wv_TextLabelTable, g_strDefaultTextLabelTable, strTextLabelTable)
  strTextLabelEquation = "("
  Call DefineWordVariable(True, wv_TextLabelFigureA, g_strDefaultTextLabelFigureA, strTextLabelFigureA)
  Call DefineWordVariable(True, wv_TextLabelTableA, g_strDefaultTextLabelTableA, strTextLabelTableA)
  strTextLabelEquation = "("
  Call DefineWordVariable(True, wv_SymbolAfterCaptionF, g_strDefaultSymbolAfterCaptionF, strSymbolF)
  Call DefineWordVariable(True, wv_SymbolAfterCaptionT, g_strDefaultSymbolAfterCaptionT, strSymbolT)
  Call DefineWordVariable(True, wv_SymbolAfterCaptionFa, g_strDefaultSymbolAfterCaptionFa, strSymbolFa)
  Call DefineWordVariable(True, wv_SymbolAfterCaptionTa, g_strDefaultSymbolAfterCaptionTa, strSymbolTa)
  Dim blnTableSpacing As Variant
  Call DefineWordVariable(True, wv_TableSpacing, g_blnDefaultTableSpacing, blnTableSpacing)
  Dim blnTS As Boolean
  blnTS = blnTableSpacing
  Dim blnBoldTextLabelF As Variant
  Call DefineWordVariable(True, wv_BoldTextLabelF, g_blnDefaultBoldTextLabelF, blnBoldTextLabelF)
  Dim blnBoldTextLabelT As Variant
  Call DefineWordVariable(True, wv_BoldTextLabelT, g_blnDefaultBoldTextLabelT, blnBoldTextLabelT)
  Dim blnBoldSymbolAfterCaptionF As Variant
  Call DefineWordVariable(True, wv_BoldSymbolAfterCaptionF, g_blnDefaultBoldSymbolAfterCaptionF, blnBoldSymbolAfterCaptionF)
  Dim blnBoldSymbolAfterCaptionT As Variant
  Call DefineWordVariable(True, wv_BoldSymbolAfterCaptionT, g_blnDefaultBoldSymbolAfterCaptionT, blnBoldSymbolAfterCaptionT)
  blnInsertCaptionSuffixFT = False
  strCaptionSuffixFT = ""
  Call DefineWordVariable(True, wv_InsertCaptionSuffix, g_blnDefaultInsertCaptionSuffix, blnInsertCaptionSuffixAFT)
  Call DefineWordVariable(True, wv_DefaultCaptionSuffix, g_strDefaultCaptionSuffix, strCaptionSuffixAFT)
  strCaptionLabelF = g_strCaptionLabelFigure1
  strCaptionLabelAF = g_strCaptionLabelFigure2
  strCaptionLabelT = g_strCaptionLabelTable1
  strCaptionLabelAT = g_strCaptionLabelTable2
  strCaptionLabelE = g_strCaptionLabelEquation1
  strCaptionLabelAE = g_strCaptionLabelEquation2
  strCaptionLabelFa = g_strCaptionLabelFigure1A
  strCaptionLabelAFa = g_strCaptionLabelFigure2A
  strCaptionLabelTa = g_strCaptionLabelTable1A
  strCaptionLabelATa = g_strCaptionLabelTable2A
  strCaptionLabelEa = g_strCaptionLabelEquation1A
  strCaptionLabelAEa = g_strCaptionLabelEquation2A
Dim strTextLabel As String
Dim strCaptionLabel As String
Dim blnInsertCaptionSuffix As Boolean
Dim strCaptionSuffix As String
Dim blnFound As Boolean
  ActiveWindow.View.ShowFieldCodes = True
  Dim lngStart As Long
  Dim lngEnd As Long
  Dim oRng As Range
  Dim oRng2 As Range
  lngStart = Selection.Range.Start
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  If Not IsMissing(bSelected) Then
    Set oRng2 = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  Else
    Set oRng2 = ActiveDocument.Range
  End If
  Dim sFTE As String
  strCaptionSuffix = ""
  blnInsertCaptionSuffix = False
  Dim sField As Field
  For Each sField In oRng2.Fields
    If sField.Type = wdFieldSequence Then
      If sField.Code Like "*SEQ BWT*" Then
        blnFound = True
        If sField.Code Like "*" & g_strCaptionLabelFigure1 & "*" Then
          sFTE = "F"
          strTextLabel = strTextLabelFigure
        ElseIf sField.Code Like "*" & g_strCaptionLabelFigure2 & "*" Then
          sFTE = "F"
          strTextLabel = strTextLabelFigure
        ElseIf sField.Code Like "*" & g_strCaptionLabelFigure1A & "*" Then
          sFTE = "F"
          strTextLabel = strTextLabelFigureA
        ElseIf sField.Code Like "*" & g_strCaptionLabelFigure2A & "*" Then
          sFTE = "F"
          strTextLabel = strTextLabelFigureA
        ElseIf sField.Code Like "*" & g_strCaptionLabelTable1 & "*" Then
          sFTE = "T"
          strTextLabel = strTextLabelTable
        ElseIf sField.Code Like "*" & g_strCaptionLabelTable2 & "*" Then
          sFTE = "T"
          strTextLabel = strTextLabelTable
        ElseIf sField.Code Like "*" & g_strCaptionLabelTable1A & "*" Then
          sFTE = "T"
          strTextLabel = strTextLabelTableA
        ElseIf sField.Code Like "*" & g_strCaptionLabelTable2A & "*" Then
          sFTE = "T"
          strTextLabel = strTextLabelTableA
        ElseIf sField.Code Like "*" & g_strCaptionLabelEquation1 & "*" Then
          sFTE = "E"
          strTextLabel = strTextLabelEquation
        ElseIf sField.Code Like "*" & g_strCaptionLabelEquation2 & "*" Then
          sFTE = "E"
          strTextLabel = strTextLabelEquation
        ElseIf sField.Code Like "*" & g_strCaptionLabelEquation1A & "*" Then
          sFTE = "E"
          strTextLabel = strTextLabelEquationA
        ElseIf sField.Code Like "*" & g_strCaptionLabelEquation2A & "*" Then
          sFTE = "E"
          strTextLabel = strTextLabelEquationA
        Else
          blnFound = False
        End If
      End If
      If blnFound = True Then
        sField.Select
        Select Case sFTE
          Case "F"
            Call RepairOneCaptionBWT(strTextLabel, blnInsertCaptionSuffix, strCaptionSuffix, strSymbolF, _
              blnBoldTextLabelF, blnBoldSymbolAfterCaptionF)
          Case "T"
            Call RepairOneCaptionBWT(strTextLabel, blnInsertCaptionSuffix, strCaptionSuffix, strSymbolT, _
              blnBoldTextLabelT, blnBoldSymbolAfterCaptionT, "T", blnTS) '2026.06.25
          Case "E"
            Call RepairOneCaptionEquation(strTextLabel, blnInsertCaptionSuffix, strCaptionSuffix)
        End Select
      End If
    End If
  Next sField
  Call ClearFindDialog
  oRng.Select
  ActiveWindow.View.ShowFieldCodes = False
End Sub
Sub RepairOneCaptionEquation( _
      strTextLabel As String, _
      blnInserCaptionSuffix As Boolean, _
      strCaptionSuffix As String)
Dim lngStart As Long, lngEnd As Long
Dim lngStart2 As Long, lngEnd2 As Long
Dim oRng As Range, oRng2 As Range
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngEnd, End:=lngEnd)
  Selection.StartOf Unit:=wdParagraph
  lngStart = Selection.Range.Start
  ActiveDocument.Range(Start:=lngStart, End:=lngEnd).Select
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "("
    .Replacement.Text = ""
    .Forward = False
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Selection.Find.Execute
  lngStart2 = Selection.Range.End
  lngStart = Selection.Range.Start
  ActiveDocument.Range(Start:=lngStart, End:=lngEnd).Select
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "^d"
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
  If Selection.Find.Execute Then
    lngEnd2 = Selection.Range.Start
    ActiveDocument.Range(Start:=lngStart2, End:=lngEnd2).Select
    If Selection.Range.Start <> Selection.Range.End Then
      Selection.Delete Unit:=wdCharacter, Count:=1
    End If
    If blnInserCaptionSuffix = True Then
      Selection.TypeText Text:=strCaptionSuffix
    End If
  End If
End Sub
Sub RepairOneCaptionBWT( _
      strTextLabel As String, _
      blnInserCaptionSuffix As Boolean, _
      strCaptionSuffix As String, _
      strSymbol As String, _
      blnBoldTextLabelFT, blnBoldSymbolAfterCaptionFT, _
      Optional sFT As String, Optional blnTableSpacing As Boolean)
Dim lngStart As Long, lngEnd As Long
Dim lngStart2 As Long, lngEnd2 As Long
Dim oRng As Range, oRng2 As Range
Dim r1 As Range
  lngEnd = Selection.Range.End
  Set oRng = ActiveDocument.Range(Start:=lngEnd, End:=lngEnd)
  Selection.StartOf Unit:=wdParagraph
  lngStart = Selection.Range.Start
  Set r1 = ActiveDocument.Range(Start:=lngStart, End:=lngEnd)
  r1.Select
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "^s"
    .Replacement.Text = ""
    .Forward = False
    .Wrap = wdFindStop
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  If Selection.Find.Execute = False Then
    GoTo Line1
  Else
    lngStart2 = Selection.Range.Start
    lngEnd2 = Selection.Range.End
    Set oRng2 = ActiveDocument.Range(Start:=lngStart2, End:=lngStart2)
    Selection.StartOf Unit:=wdParagraph
    If Selection.Range.Start = lngStart2 Then
      GoTo Line1
    End If
    ActiveDocument.Range(Start:=lngStart2, End:=lngEnd).Select
    With Selection.Find
      .Text = "^d"
      .Forward = True
    End With
    Selection.Find.Execute
    Selection.Fields.Update
    ActiveDocument.Range(Start:=lngEnd2, End:=Selection.Range.Start).Select
    If Selection.Range.Start <> Selection.Range.End Then
      If Selection.Text = " " Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      Else
        Selection.Delete Unit:=wdCharacter, Count:=2
      End If
    End If
    If blnInserCaptionSuffix = True Then
      Selection.TypeText Text:=strCaptionSuffix
    End If
    oRng2.Select
    Selection.MoveRight Extend:=wdExtend
    Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
    Selection.MoveLeft
    Selection.MoveUp Unit:=wdParagraph, Count:=1, Extend:=wdExtend
    Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
    If strTextLabel = "none" Then
      Selection.TypeText Text:="x"
      Selection.TypeBackspace
      Selection.Delete Unit:=wdCharacter, Count:=1
    Else
      Selection.TypeText Text:=strTextLabel
    End If
Line1:
    If sFT = "T" _
    And blnTableSpacing = True Then
      If VBA.Right(strTextLabel, 1) = "." Then
        Selection.MoveLeft
        Selection.MoveLeft
      End If
      Selection.MoveUp Unit:=wdParagraph, Count:=1, Extend:=wdExtend
      Call ApplyIfExistStyle(g_strCharacterStyleTable)
      oRng.Select
    End If
    oRng.Select
    Selection.TypeText Text:="x"
    r1.Select
    If blnBoldTextLabelFT = True And strSymbol <> "none" Then
      Selection.Font.Bold = True
    Else
      Selection.Font.Bold = False
    End If
    Selection.MoveRight Unit:=wdCharacter, Count:=1
    Selection.Delete Unit:=wdCharacter, Count:=1
    lngStart = Selection.Range.Start
    If strSymbol = g_strSymbolAfterCaptionF3 Then
      Exit Sub
    End If
    Dim sTmp As String
    sTmp = Selection.Range.Characters.First
    If sTmp = " " Or sTmp = " " Then
      Selection.Delete Unit:=wdCharacter, Count:=1
    End If
    If Selection.Information(wdWithInTable) = True Then
      Selection.EndOf Unit:=wdCell
      Dim lngEndTmp As Long
      lngEndTmp = Selection.Range.Start
      If lngEndTmp = lngStart Then
        oRng.Select
        GoTo LineEndTmp
      ElseIf (lngEndTmp - lngStart) = 1 Then
        oRng.Select
        If sTmp = " " Or sTmp = " " Then
          Selection.Delete Unit:=wdCharacter, Count:=1
        End If
        GoTo LineEndTmp
      End If
      ActiveDocument.Range(Start:=lngStart, End:=lngEndTmp).Select
    Else
      Selection.MoveDown Unit:=wdParagraph, Count:=1, Extend:=wdExtend
    End If
    With Selection.Find
      .Text = " "
      .Forward = True
    End With
    If Selection.Find.Execute Then
      ActiveDocument.Range(Start:=lngStart, End:=Selection.Range.End).Select
      Selection.Delete Unit:=wdCharacter, Count:=1
      If Selection.Text = " " Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      End If
    Else
      Selection.MoveLeft Unit:=wdCharacter, Count:=1
    End If
LineEndTmp:
    lngStart = Selection.Range.Start
    If strSymbol = g_strSymbolAfterCaptionF3 Then
      Selection.MoveDown Unit:=wdParagraph, Count:=1, Extend:=wdExtend
      Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
      If Selection.Range.Start <> Selection.Range.End Then
        Selection.Delete Unit:=wdCharacter, Count:=1
      End If
      If Selection.Text = " " Then Selection.Delete Unit:=wdCharacter, Count:=1
    Else
      Selection.TypeText Text:=strSymbol
      ActiveDocument.Range(Start:=lngStart, End:=Selection.Range.End).Select
      Selection.Font.Bold = False
      If blnBoldSymbolAfterCaptionFT = True Then
        ActiveDocument.Range(Start:=lngStart, End:=Selection.Range.End - 1).Select
        Selection.Font.Bold = True
      End If
    End If
  End If
End Sub
