Attribute VB_Name = "modBwtStylesCreationP"
' Назначение — Создание стилей текста, примечаний и подписей для основного профиля.
' Вход — Кегль nFontSize и отступ nIndent. Готовые варианты используют 12 или 14 пт.
' Обработка — Рассчитывает размеры шрифта, интервалы и отступы по типу абзаца. Передаёт параметры
'   процедурам создания стилей и обновляет индикатор выполнения формы.
' Выход — В активном документе созданы или настроены стили текста, примечаний и подписей.
Option Explicit
Option Private Module
Public Sub CreateStylesP_12()
  Call CreateStylesP(12, 1.25)
End Sub
Public Sub CreateStylesP_14()
  Call CreateStylesP(14, 1.5)
End Sub
Public Sub CreateStylesP(nFontSize As Integer, nIndent As Single)
  frmBwtOptionDialog.lblStatusStyleCreation.Caption = "Выполнено: 0 %"
  frmBwtOptionDialog.Repaint
Dim sFontName As String
  sFontName = "Times New Roman"
Dim nD As Single
  If nFontSize <= 12 Then nD = 0 Else nD = 0.1
Dim nFontSizeFootnote As Integer
  Select Case nFontSize
    Case 14
      nFontSizeFootnote = 12
    Case 13, 12
      nFontSizeFootnote = 11
  End Select
Dim nKoef
  nKoef = 24 / 14
Dim T As Boolean, F As Boolean
  T = True
  F = False
Dim L, C, R, j
  L = wdAlignParagraphLeft
  C = wdAlignParagraphCenter
  R = wdAlignParagraphRight
  j = wdAlignParagraphJustify
Dim bHypenationT As Boolean, bHypenationF As Boolean
  bHypenationT = True
  bHypenationF = False
Dim bBoldT As Boolean, bBoldF As Boolean
  bBoldT = True
  bBoldF = False
Dim bItalicT As Boolean, bItalicF As Boolean
  bItalicT = True
  bItalicF = False
Dim bAllCapsT As Boolean, bAllCapsF As Boolean
  bAllCapsT = True
  bAllCapsF = False
Dim bKeepWithNextT As Boolean
Dim bKeepWithNextF As Boolean
  bKeepWithNextT = True
  bKeepWithNextF = False
Dim blnKeepTogetherT As Boolean, blnKeepTogetherF As Boolean
  blnKeepTogetherT = True
  blnKeepTogetherF = False
Dim nSpace1 As Single
Dim nSpace15 As Single
  nSpace1 = 1
  nSpace15 = 1.5
Dim nBefore0 As Integer, nAfter0 As Integer
Dim nBefore025 As Integer, nAfter025 As Integer
Dim nBefore05 As Integer, nAfter05 As Integer
Dim nBefore1 As Integer, nAfter1 As Integer
Dim nBefore125 As Integer, nAfter125 As Integer
Dim nBefore15 As Integer, nAfter15 As Integer
Dim nAfterT As Integer
Dim nBeforeT As Integer
Dim nBefore2 As Integer, nAfter2 As Integer
Dim nBefore25 As Integer, nAfter25 As Integer
Dim nBefore3 As Integer, nAfter3 As Integer
  nBefore0 = 0
  nAfter0 = 0
  nBefore025 = Round(nFontSize * 0.25)
  nAfter025 = Round(nFontSize * 0.25)
  nBefore05 = Round(nFontSize * 0.5)
  nAfter05 = Round(nFontSize * 0.5)
  nBefore1 = Round(nKoef * nFontSize * 1)
  nAfter1 = Round(nKoef * nFontSize * 1)
  nBefore125 = Round(nKoef * nFontSize * 1 + nFontSize * 0.25)
  nAfter125 = Round(nKoef * nFontSize * 1 + nFontSize * 0.25)
  nBefore15 = Round(nKoef * nFontSize + nFontSize * 0.5)
  nAfter15 = Round(nKoef * nFontSize + nFontSize * 0.5)
  nAfterT = Round(nKoef * nFontSize * 1.5)
  nBeforeT = nAfterT
  nBefore2 = Round(nKoef * nFontSize * 2)
  nAfter2 = Round(nKoef * nFontSize * 2)
  nBefore25 = Round(nKoef * nFontSize * 2 + nFontSize * 0.5)
  nAfter25 = Round(nKoef * nFontSize * 2 + nFontSize * 0.5)
  nBefore3 = Round(nKoef * nFontSize * 3)
  nAfter3 = Round(nKoef * nFontSize * 3)
  Dim nBeforeT2 As Integer
  Select Case nFontSize
    Case 13, 14
      nBeforeT2 = 6
    Case 11, 12
      nBeforeT2 = 5
    Case 10
      nBeforeT2 = 4
    Case Else
      nBeforeT2 = 6
  End Select
  Dim nBeforeNote As Integer
  Select Case nFontSize
    Case 13, 14
      nBeforeNote = 6
    Case 11, 12
      nBeforeNote = 5
    Case 10
      nBeforeNote = 4
    Case Else
      nBeforeNote = 6
  End Select
Dim oStyle As Style
Dim s As String
  Set oStyle = ActiveDocument.Styles(wdStyleNormal)
  s = oStyle.NameLocal
  With ActiveDocument.Styles(s).Font
    .Name = sFontName
    .Size = nFontSize
  End With
  Call StrandardBlockCreateStyles1(sFontName, nFontSize)
  Call CreateGostTypeStyles
Dim sBase As String
  sBase = g_strStyleBase
Dim sNextBT As String
  sNextBT = g_strStyleBT
Dim nFli0 As Single, nFLI As Single, nFli075 As Single
  nFli0 = 0
  nFLI = nIndent
  nFli075 = 0.75
Dim nFliEqExplan As Single
  If nFontSize <= 12 Then nFliEqExplan = nFLI Else nFliEqExplan = nFLI
Dim nTabAlignL
  nTabAlignL = wdAlignParagraphLeft
Dim nTab
Dim LM, RM, PW
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  nTab = PointsToCentimeters(PW - LM - RM)
  Dim nTabA3h, nTabA3v
  nTabA3h = 42 - PointsToCentimeters(LM + RM)
  nTabA3v = 29.7 - PointsToCentimeters(LM + RM)
Dim nTabBT, nTab2, nTabTI
  nTabBT = nFLI
  nTab2 = nFLI + 0.75 + nD
  nTabTI = nFli075 + 0.75 + nD
  Call CreateStyle(g_strStyleT1L, sBase, g_strStyleT1L, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT1C, sBase, g_strStyleT1C, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT1R, sBase, g_strStyleT1R, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    R, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT1W, sBase, g_strStyleT1W, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT1I, sBase, g_strStyleT1I, 0, nFli075, 0, nTabAlignL, 0, nSpace1, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT2L, sBase, g_strStyleT2L, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT2C, sBase, g_strStyleT2C, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT2R, sBase, g_strStyleT2R, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    R, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT2W, sBase, g_strStyleT2W, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    j, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleT2I, sBase, g_strStyleT2I, 0, nFli075, 0, nTabAlignL, 0, nSpace1, _
    j, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleT1I, nTabTI, wdAlignTabLeft)
  Call BwtAddTabStop(g_strStyleT2I, nTabTI, wdAlignTabLeft)
  Dim bBoldX As Boolean, bItalicX As Boolean
  If g_blnReport = True _
  Or g_blnReportRV = True Then
    bBoldX = False
    bItalicX = T
  Else
    bBoldX = True
    bItalicX = True
  End If
  Dim nBeforeX As Integer, nAfterX As Integer
  Dim blnNoSpace As Boolean
  If g_blnSTO Then
    bBoldX = False
    bItalicX = False
    nBeforeX = nBeforeNote
    nAfterX = nBeforeNote
    blnNoSpace = True
  Else
    nBeforeX = nBeforeNote + 1
    nAfterX = nBeforeNote + 1
    blnNoSpace = T
  End If
  Call CreateStyle(g_strStyleNote1, sBase, g_strStyleNote1, 0, nFLI, 0, nTabAlignL, 0, nSpace15, _
    j, blnNoSpace, nBeforeX, nAfterX, bKeepWithNextF, blnKeepTogetherT, False, True, _
    sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleNote2, g_strStyleNote1, g_strStyleNote1, 0, nFLI, 0, nTabAlignL, 0, nSpace15, _
    j, blnNoSpace, nBeforeX, nAfterX, bKeepWithNextT, blnKeepTogetherT, False, True, _
    sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleExample1, g_strStyleNote1, g_strStyleExample1, 0, nFLI, 0, nTabAlignL, 0, nSpace15, _
    j, blnNoSpace, nBeforeX, nAfterX, bKeepWithNextF, blnKeepTogetherT, False, True, _
    sFontName, nFontSizeFootnote, bBoldX, bItalicX, bAllCapsF)
  Call CreateStyle(g_strStyleExample2, g_strStyleExample1, g_strStyleExample1, 0, nFLI, 0, nTabAlignL, 0, nSpace15, _
    j, blnNoSpace, nBeforeX, nAfterX, bKeepWithNextT, blnKeepTogetherT, False, True, _
    sFontName, nFontSizeFootnote, bBoldX, bItalicX, bAllCapsF)
  Call BwtAddTabStop(g_strStyleNote1, nTab2, wdAlignTabLeft)
  Call BwtAddTabStop(g_strStyleNote2, nTab2, wdAlignTabLeft)
  Call BwtAddTabStop(g_strStyleExample1, nTab2, wdAlignTabLeft)
  Call BwtAddTabStop(g_strStyleExample2, nTab2, wdAlignTabLeft)
  Call CreateStyle(g_strStyleBT, sBase, g_strStyleBT, 0, nFLI, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBT2, sBase, g_strStyleBT, 0, nFLI, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBT3, sBase, g_strStyleBT, nTab2, nFli075 + nD, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBT4, sBase, g_strStyleBT, nTab2, nFli075 + nD, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBT, nTab2, wdAlignTabLeft)
  Call BwtAddTabStop(g_strStyleBT2, nTab2, wdAlignTabLeft)
  Call CreateStyle(g_strStyleBT_NoInd, sBase, g_strStyleBT, 0, nFli0, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBT_NoInd2, sBase, g_strStyleBT, 0, nFli0, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBT_NoInd3, sBase, g_strStyleBT, nTab2, 0, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBT_NoInd4, sBase, g_strStyleBT, nTab2, 0, 0, nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBT_NoInd, nTabBT, wdAlignTabLeft)
  Call BwtAddTabStop(g_strStyleBT_NoInd2, nTabBT, wdAlignTabLeft)
  Call CreateStyle(g_strStyleBeforeT1, sBase, g_strStyleBT_NoInd, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore1 - 1, nAfter0, bKeepWithNextT, blnKeepTogetherT, False, True, sFontName, _
    1, bBoldF, bItalicF, bAllCapsF) 'раньше интервал перед был nBefore125
  Call CreateStyle(g_strStyleBeforeT2, sBase, g_strStyleBT_NoInd, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBeforeNote, nAfter0, bKeepWithNextT, blnKeepTogetherT, False, True, sFontName, _
    1, bBoldF, bItalicF, bAllCapsF) ' было nBefore1
  Call CreateStyle(g_strStyleAfterT1, sBase, g_strStyleBT, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfterT, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, _
    1, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleAfterT2, sBase, g_strStyleBT, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, Round(nFontSize * 12 / 14), bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, _
    1, bBoldF, bItalicF, bAllCapsF) ' было nAfter125
  Call CreateStyle(g_strStyleAfterTOC, sBase, sBase, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherF, True, True, sFontName, _
    1, bBoldF, bItalicF, bAllCapsF) 'c новой страницы
  Call CreateStyle(g_strStyleAfterT, sBase, sBase, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBeforeT, nAfter0, bKeepWithNextT, blnKeepTogetherF, False, True, sFontName, _
    1, bBoldF, bItalicF, bAllCapsF) 'в произвольном месте страницы, интервал перед как у таблицы (nBeforeT)
  Call CreateStyle(g_strStyleCaptionF1, sBase, sNextBT, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore0, nAfter15, bKeepWithNextF, blnKeepTogetherT, False, True, _
    sFontName, nFontSize, bBoldF, False, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionF1a, sBase, sNextBT, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore0, nAfter15, bKeepWithNextF, blnKeepTogetherT, False, True, _
    sFontName, nFontSize, bBoldF, False, bAllCapsF)
  Dim nAfterTmp As Integer
  Dim bKeepWithNextTmp As Boolean
  If g_blnESPD = True Then
    nAfterTmp = nAfter0
    bKeepWithNextTmp = bKeepWithNextT
  Else
    nAfterTmp = nAfter15
    bKeepWithNextTmp = bKeepWithNextF
  End If
  Call CreateStyle(g_strStyleCaptionF2, sBase, sNextBT, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore0, nAfterTmp, bKeepWithNextTmp, blnKeepTogetherT, False, True, _
    sFontName, nFontSize, bBoldF, False, bAllCapsF)
  Call CreateStyle(g_strStyleF1, sBase, g_strStyleCaptionF2, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore125, nAfter05, bKeepWithNextT, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleF2, sBase, g_strStyleCaptionF2, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore0, nAfter05, bKeepWithNextT, blnKeepTogetherF, False, True, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionF3, sBase, g_strStyleF2, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    C, False, nBefore125, nAfter05, bKeepWithNextT, blnKeepTogetherT, False, True, _
    sFontName, nFontSize, bBoldF, False, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT0, sBase, g_strStyleCaptionT0, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT0a, sBase, g_strStyleCaptionT0a, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT1, sBase, g_strStyleCaptionT1, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore1, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT1a, sBase, g_strStyleCaptionT1a, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore1, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT2, sBase, g_strStyleCaptionT2, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore1, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT3, sBase, g_strStyleCaptionT3, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT4, sBase, g_strStyleCaptionT4, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    R, False, nBefore0, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT5, sBase, g_strStyleCaptionT5, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, 1, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT5a, sBase, g_strStyleCaptionT5a, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, 1, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT6, sBase, g_strStyleCaptionT6, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, 1, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT7, sBase, g_strStyleCaptionT7, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleCaptionT8, sBase, g_strStyleCaptionT8, 0, nFli0, 0, nTabAlignL, 0, nSpace1, _
    L, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherT, _
    False, True, sFontName, Round(nFontSize * 0.5), bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleHF, sBase, g_strStyleHF, 0, 0, nTab, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleHF, nTab / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleBwtHeaderA3h, sBase, g_strStyleBwtHeaderA3h, 0, 0, nTabA3h, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBwtHeaderA3h, nTabA3h / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleBwtHeaderA3v, sBase, g_strStyleBwtHeaderA3v, 0, 0, nTabA3v, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBwtHeaderA3v, nTabA3v / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleBwtHeaderA4v, sBase, g_strStyleBwtHeaderA4v, 0, 0, nTab, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBwtHeaderA4v, nTab / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleBwtFooterA3h, sBase, g_strStyleBwtFooterA3h, 0, 0, nTabA3h, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBwtFooterA3h, nTabA3h / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleBwtFooterA3v, sBase, g_strStyleBwtFooterA3v, 0, 0, nTabA3v, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBwtFooterA3v, nTabA3v / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleBwtFooterA4v, sBase, g_strStyleBwtFooterA4v, 0, 0, nTab, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleBwtFooterA4v, nTab / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStylePDHeaderA3h, sBase, g_strStylePDHeaderA3h, 0, 0, nTabA3h, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStylePDHeaderA3h, nTabA3h / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStylePDHeaderA3v, sBase, g_strStylePDHeaderA3v, 0, 0, nTabA3v, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStylePDHeaderA3v, nTabA3v / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStylePDHeaderA4v, sBase, g_strStylePDHeaderA4v, 0, 0, nTab, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStylePDHeaderA4v, nTab / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStylePDFooterA3h, sBase, g_strStylePDFooterA3h, 0, 0, nTabA3h, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStylePDFooterA3h, nTabA3h / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStylePDFooterA3v, sBase, g_strStylePDFooterA3v, 0, 0, nTabA3v, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStylePDFooterA3v, nTabA3v / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStylePDFooterA4v, sBase, g_strStylePDFooterA4v, 0, 0, nTab, R, 0, nSpace1, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStylePDFooterA4v, nTab / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleEq1I, sBase, g_strStyleEq1I, 0, nFLI, nTab, R, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleEq2I, sBase, g_strStyleEq2I, 0, nFLI, nTab, R, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleEq1L, sBase, g_strStyleEq1L, nFLI, 0, nTab, R, 0, nSpace15, _
    L, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleEq2L, sBase, g_strStyleEq2L, nFLI, 0, nTab, R, 0, nSpace15, _
    L, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleEq1C, sBase, g_strStyleEq1C, 0, 0, nTab, R, 0, nSpace15, _
    C, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleEq2C, sBase, g_strStyleEq2C, 0, 0, nTab, R, 0, nSpace15, _
    C, False, nBefore0, nAfter0, bKeepWithNextT, blnKeepTogetherT, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call BwtAddTabStop(g_strStyleEq1C, nTab / 2, wdAlignTabCenter)
  Call BwtAddTabStop(g_strStyleEq2C, nTab / 2, wdAlignTabCenter)
  Call CreateStyle(g_strStyleEqR, sBase, g_strStyleEqR, 0, 0, 0, nTabAlignL, 0, nSpace15, _
    R, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBibliography, sBase, g_strStyleBibliography, 0, nFLI, nFLI + 0.75 + nD, _
    nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBibliographyAH, sBase, g_strStyleBibliographyAH, 0, nFLI, nFLI + 0.75 + nD, _
    nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBibliographyAlt, sBase, g_strStyleBibliographyAlt, 0, nFLI, nFLI + 0.75 + nD, _
    nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBibliographyAHAlt, sBase, g_strStyleBibliographyAHAlt, 0, nFLI, nFLI + 0.75 + nD, _
    nTabAlignL, 0, nSpace15, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherF, False, True, sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Dim strStyleFootnoteText As String
  Set oStyle = ActiveDocument.Styles(wdStyleFootnoteText)
  strStyleFootnoteText = oStyle.NameLocal
  Dim nSpaceX As Single
  If g_blnReportRV = True Then
    nSpaceX = nSpace15
  Else
    nSpaceX = nSpace1
  End If
  Call CreateStyle(strStyleFootnoteText, sBase, strStyleFootnoteText, 0, nFLI, 0, nTabAlignL, 0, nSpaceX, _
    j, False, nBefore0, nAfter0, bKeepWithNextF, blnKeepTogetherT, False, True, _
    sFontName, nFontSizeFootnote, bBoldF, bItalicF, bAllCapsF) 'не разрывать абзац
  Call BwtAddTabStop(strStyleFootnoteText, nTab2, wdAlignTabLeft)
  Dim strStyleBase
  Set oStyle = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
  strStyleBase = oStyle.NameLocal
  WordBasic.FormatStyle Name:=g_strCharacterStyleHideForRef, BasedOn:=strStyleBase, Type:=1
  ActiveDocument.Styles(g_strCharacterStyleHideForRef).Font.Hidden = True
  WordBasic.FormatStyle Name:=g_strCharacterStyleHideForList, BasedOn:=strStyleBase, Type:=1
  ActiveDocument.Styles(g_strCharacterStyleHideForList).Font.Hidden = True
  On Error Resume Next
  ActiveDocument.Styles(g_strCharacterStyle1).Delete
  ActiveDocument.Styles(g_strCharacterStyle2).Delete
  ActiveDocument.Styles(g_strCharacterStyleTable).Delete
  ActiveDocument.Styles(g_strCharacterStyleNote).Delete
  ActiveDocument.Styles(g_strCharacterStyleExample).Delete
  ActiveDocument.Styles(g_strCharacterStyleTerm).Delete
  On Error GoTo 0
  Dim nSpacing As Single
  Selection.Style = ActiveDocument.Styles(strStyleBase)
  WordBasic.FormatStyle Name:=g_strCharacterStyle1, BasedOn:=strStyleBase, Type:=1
  nSpacing = fncGetSpacing(nFontSize)
  ActiveDocument.Styles(g_strCharacterStyle1).Font.Spacing = nSpacing
  Selection.Style = ActiveDocument.Styles(strStyleBase)
  WordBasic.FormatStyle Name:=g_strCharacterStyleTable, BasedOn:=strStyleBase, Type:=1
  nSpacing = fncGetSpacing(nFontSize)
  ActiveDocument.Styles(g_strCharacterStyleTable).Font.Spacing = nSpacing
  Selection.Style = ActiveDocument.Styles(strStyleBase)
  WordBasic.FormatStyle Name:=g_strCharacterStyleNote, BasedOn:=strStyleBase, Type:=1
  If g_blnSTO Then
    ActiveDocument.Styles(g_strCharacterStyleNote).Font.Bold = True
  Else
    nSpacing = fncGetSpacing(nFontSizeFootnote)
    ActiveDocument.Styles(g_strCharacterStyleNote).Font.Spacing = nSpacing
  End If
  Select Case nFontSize
    Case 10, 11, 12
      nSpacing = 0
    Case 13
      nSpacing = -0.3
    Case 14
      nSpacing = -0.5
  End Select
  Selection.Style = ActiveDocument.Styles(strStyleBase)
  WordBasic.FormatStyle Name:=g_strCharacterStyle2, BasedOn:=strStyleBase, Type:=1
  ActiveDocument.Styles(g_strCharacterStyle2).Font.Spacing = nSpacing
  Selection.Style = ActiveDocument.Styles(strStyleBase)
  WordBasic.FormatStyle Name:=g_strCharacterStyleExample, BasedOn:=strStyleBase, Type:=1
  If g_blnSTO Then
    With ActiveDocument.Styles(g_strCharacterStyleExample).Font
      .Bold = True
    End With
  End If
  Selection.Style = ActiveDocument.Styles(strStyleBase)
  WordBasic.FormatStyle Name:=g_strCharacterStyleTerm, BasedOn:=strStyleBase, Type:=1
  ActiveDocument.Styles(g_strCharacterStyleTerm).Font.Bold = True
  Call StrandardBlockCreateStyles2
  frmBwtOptionDialog.lblStatusStyleCreation.Caption = "Выполнено: 33 %"
  frmBwtOptionDialog.Repaint
End Sub
