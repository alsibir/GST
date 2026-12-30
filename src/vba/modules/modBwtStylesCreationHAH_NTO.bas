Attribute VB_Name = "modBwtStylesCreationHAH_NTO"
' Назначение — Оформление заголовков и оглавления для научно-технического отчёта.
' Вход — Кегль nFontSize, величина отступа nIndent и настройки базового и следующего стилей.
' Обработка — Рассчитывает интервалы и отступы для каждого уровня, связывает стили заголовков и
'   приложений и настраивает позиции табуляции оглавления.
' Выход — В активном документе определены стили заголовков, приложений и уровней оглавления для
'   научно-технического отчёта.
Option Explicit
Option Private Module
Public Sub CreateStylesHAH_NTO_12()
  Call CreateStylesHAH_NTO(12, 1.25)
End Sub
Public Sub CreateStylesHAH_NTO_14()
  Call CreateStylesHAH_NTO(14, 1.5)
End Sub
Public Sub CreateStylesHAH_NTO(nFontSize As Integer, nIndent As Single)
Dim blnBasedOnHAH As Variant
Dim blnNextStyleBody1 As Variant
  Call DefineWordVariable(True, wv_BasedOnHAH, g_blnDefaultBasedOnHAH, blnBasedOnHAH)
  Call DefineWordVariable(True, wv_NextStyleBody1, g_blnDefaultNextStyleBody1, blnNextStyleBody1)
Dim sFontName As String
  sFontName = "Times New Roman"
Dim nKoef
  nKoef = 24 / 14
Dim k As Integer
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
Dim bKeepTogetherT As Boolean, bKeepTogetherF As Boolean
  bKeepTogetherT = True
  bKeepTogetherF = False
  Call StrandardBlockCreateStyles1(sFontName, nFontSize)
  Call DefineStylesP
Dim vNNH(8) As String
Dim vH(5) As String
Dim vHI(5) As String
Dim vHIS(5) As String
Dim vHISA(5) As String
Dim vHHI(5) As String
Dim vHHIS(5) As String
Dim vAH(5) As String
Dim vAHI(5) As String
Dim vAHIS(5) As String
Dim vAHISA(5) As String
Dim vAHHI(5) As String
Dim vAHHIS(5) As String
  vNNH(1) = g_strStyleHNoNum1
  vNNH(2) = g_strStyleHNoNum2
  vNNH(3) = g_strStyleHNoNum3
  vNNH(4) = g_strStyleHNoNum4
  vNNH(5) = g_strStyleHNoNum5
  vNNH(6) = g_strStyleHNoNum6
  vNNH(7) = g_strStyleHNoNum7
  vNNH(8) = g_strStyleHNoNum8
  vH(1) = g_strStyleHeading1
  vH(2) = g_strStyleHeading2
  vH(3) = g_strStyleHeading3
  vH(4) = g_strStyleHeading4
  vH(5) = g_strStyleHeading5
  vHI(1) = g_strStyleHI1
  vHI(2) = g_strStyleHI2
  vHI(3) = g_strStyleHI3
  vHI(4) = g_strStyleHI4
  vHI(5) = g_strStyleHI5
  vHIS(1) = g_strStyleHIS1
  vHIS(2) = g_strStyleHIS2
  vHIS(3) = g_strStyleHIS3
  vHIS(4) = g_strStyleHIS4
  vHIS(5) = g_strStyleHIS5
  vHISA(1) = g_strStyleHISA1
  vHISA(2) = g_strStyleHISA2
  vHISA(3) = g_strStyleHISA3
  vHISA(4) = g_strStyleHISA4
  vHISA(5) = g_strStyleHISA5
  vHHI(1) = g_strStyleHHI1
  vHHI(2) = g_strStyleHHI2
  vHHI(3) = g_strStyleHHI3
  vHHI(4) = g_strStyleHHI4
  vHHI(5) = g_strStyleHHI5
  vHHIS(1) = g_strStyleHHIS1
  vHHIS(2) = g_strStyleHHIS2
  vHHIS(3) = g_strStyleHHIS3
  vHHIS(4) = g_strStyleHHIS4
  vHHIS(5) = g_strStyleHHIS5
  vAH(1) = g_strStyleAppendixHeading1
  vAH(2) = g_strStyleAppendixHeading2
  vAH(3) = g_strStyleAppendixHeading3
  vAH(4) = g_strStyleAppendixHeading4
  vAH(5) = g_strStyleAppendixHeading5
  vAHI(1) = g_strStyleAHI1
  vAHI(2) = g_strStyleAHI2
  vAHI(3) = g_strStyleAHI3
  vAHI(4) = g_strStyleAHI4
  vAHI(5) = g_strStyleAHI5
  vAHIS(1) = g_strStyleAHIS1
  vAHIS(2) = g_strStyleAHIS2
  vAHIS(3) = g_strStyleAHIS3
  vAHIS(4) = g_strStyleAHIS4
  vAHIS(5) = g_strStyleAHIS5
  vAHISA(1) = g_strStyleAHISA1
  vAHISA(2) = g_strStyleAHISA2
  vAHISA(3) = g_strStyleAHISA3
  vAHISA(4) = g_strStyleAHISA4
  vAHISA(5) = g_strStyleAHISA5
  vAHHI(1) = g_strStyleAHHI1
  vAHHI(2) = g_strStyleAHHI2
  vAHHI(3) = g_strStyleAHHI3
  vAHHI(4) = g_strStyleAHHI4
  vAHHI(5) = g_strStyleAHHI5
  vAHHIS(1) = g_strStyleAHHIS1
  vAHHIS(2) = g_strStyleAHHIS2
  vAHHIS(3) = g_strStyleAHHIS3
  vAHHIS(4) = g_strStyleAHHIS4
  vAHHIS(5) = g_strStyleAHHIS5
Dim sBase As String
Dim sNext As String
  sBase = g_strStyleBase
  sNext = g_strStyleBT
Dim nLeftH As Single, nLeft As Single
Dim nFliH As Single, nFLI As Single
Dim nLineSpacing As Single
  nLeftH = 0
  nLeft = 0
  nFliH = nIndent
  nFLI = nIndent
  nLineSpacing = 1.5
Dim vFliNNH(8) As Single
  vFliNNH(1) = 0
  vFliNNH(2) = 0
  vFliNNH(3) = 0
  vFliNNH(4) = 0
  vFliNNH(5) = 0
  vFliNNH(6) = 0
  vFliNNH(7) = nFliH
  vFliNNH(8) = nFliH
Dim vAlignNNH(8)
  vAlignNNH(1) = C
  vAlignNNH(2) = C
  vAlignNNH(3) = C
  vAlignNNH(4) = C
  vAlignNNH(5) = C
  vAlignNNH(6) = C
  vAlignNNH(7) = j
  vAlignNNH(8) = j
Dim vBeforeNNH(8) As Integer
  vBeforeNNH(1) = 0
  vBeforeNNH(2) = Round(nKoef * nFontSize * 1)
  vBeforeNNH(3) = 0
  vBeforeNNH(4) = Round(nKoef * nFontSize * 1)
  vBeforeNNH(5) = 0
  vBeforeNNH(6) = Round(nKoef * nFontSize * 1)
  vBeforeNNH(7) = 0
  vBeforeNNH(8) = 0
Dim vAfterNNH(8) As Integer
  vAfterNNH(1) = Round(nKoef * nFontSize * 1)
  vAfterNNH(2) = Round(nKoef * nFontSize * 1)
  vAfterNNH(3) = Round(nKoef * nFontSize * 1)
  vAfterNNH(4) = Round(nKoef * nFontSize * 1)
  vAfterNNH(5) = Round(nKoef * nFontSize * 1)
  vAfterNNH(6) = Round(nKoef * nFontSize * 1)
  vAfterNNH(7) = Round(nKoef * nFontSize * 1)
  vAfterNNH(8) = Round(nKoef * nFontSize * 1)
Dim vKeepWithNextNNH(8) As Boolean
  vKeepWithNextNNH(1) = T
  vKeepWithNextNNH(2) = T
  vKeepWithNextNNH(3) = T
  vKeepWithNextNNH(4) = T
  vKeepWithNextNNH(5) = T
  vKeepWithNextNNH(6) = T
  vKeepWithNextNNH(7) = T
  vKeepWithNextNNH(8) = T
Dim vBreakNNH(8) As Boolean
  vBreakNNH(1) = True
  vBreakNNH(2) = F
  vBreakNNH(3) = True
  vBreakNNH(4) = F
  vBreakNNH(5) = True
  vBreakNNH(6) = F
  vBreakNNH(7) = True
  vBreakNNH(8) = True
Dim vBoldNNH(8) As Boolean
  If g_blnAllHeadingsBold = True Then
    vBoldNNH(1) = T
    vBoldNNH(2) = T
    vBoldNNH(3) = T
    vBoldNNH(4) = T
    vBoldNNH(5) = T
    vBoldNNH(6) = T
    vBoldNNH(7) = T
    vBoldNNH(8) = T
  Else
    If g_blnReportRV = True Then
      vBoldNNH(1) = F
      vBoldNNH(2) = F
      vBoldNNH(3) = F
      vBoldNNH(4) = F
      vBoldNNH(5) = T
      vBoldNNH(6) = T
      vBoldNNH(7) = F
      vBoldNNH(8) = F
    Else
      vBoldNNH(1) = T
      vBoldNNH(2) = T
      vBoldNNH(3) = T
      vBoldNNH(4) = T
      vBoldNNH(5) = T
      vBoldNNH(6) = T
      vBoldNNH(7) = T
      vBoldNNH(8) = T
    End If
  End If
Dim vItalicNNH(8) As Boolean
  vItalicNNH(1) = F
  vItalicNNH(2) = F
  vItalicNNH(3) = F
  vItalicNNH(4) = F
  vItalicNNH(5) = F
  vItalicNNH(6) = F
  vItalicNNH(7) = F
  vItalicNNH(8) = F
Dim vAllCapsNNH(8) As Boolean
  vAllCapsNNH(1) = T
  vAllCapsNNH(2) = F
  vAllCapsNNH(3) = T
  vAllCapsNNH(4) = F
  vAllCapsNNH(5) = F
  vAllCapsNNH(6) = F
  vAllCapsNNH(7) = F
  vAllCapsNNH(8) = F
  For k = 1 To UBound(vNNH)
    Call CreateStyle(vNNH(k), sBase, sNext, 0, vFliNNH(k), 0, wdAlignTabLeft, 0, _
      nLineSpacing, vAlignNNH(k), False, vBeforeNNH(k), vAfterNNH(k), _
      vKeepWithNextNNH(k), bKeepTogetherT, vBreakNNH(k), _
      bHypenationF, sFontName, nFontSize, vBoldNNH(k), vItalicNNH(k), vAllCapsNNH(k))
    ActiveDocument.Styles(vNNH(k)).ParagraphFormat.OutlineLevel = 1
  Next k
Dim vAlignH(5)
  vAlignH(1) = j
  vAlignH(2) = j
  vAlignH(3) = j
  vAlignH(4) = j
  vAlignH(5) = j
Dim dH(5) As Single
  dH(1) = 1
  dH(2) = 1.25
  dH(3) = 1.75
  dH(4) = 2
  dH(5) = 2.25
Dim vLeftH(5) As Single
Dim vFliH(5) As Single
Dim vTabH(5) As Single
  For k = 1 To UBound(dH)
    vLeftH(k) = nLeftH
    vFliH(k) = nFliH
    vTabH(k) = 0
  Next k
  If vAlignH(1) = C Then vFliH(1) = 0
Dim vBeforeH(5) As Integer
  vBeforeH(1) = 0
  vBeforeH(2) = Round(nKoef * nFontSize * 1)
  vBeforeH(3) = Round(nKoef * nFontSize * 1)
  vBeforeH(4) = Round(nKoef * nFontSize * 1)
  vBeforeH(5) = Round(nKoef * nFontSize * 1)
Dim vAfterH(5) As Integer
  vAfterH(1) = Round(nKoef * nFontSize * 1)
  vAfterH(2) = Round(nKoef * nFontSize * 1)
  vAfterH(3) = Round(nKoef * nFontSize * 1)
  vAfterH(4) = Round(nKoef * nFontSize * 1)
  vAfterH(5) = Round(nKoef * nFontSize * 1)
Dim vKeepWithNextH(5) As Boolean
  vKeepWithNextH(1) = T
  vKeepWithNextH(2) = T
  vKeepWithNextH(3) = T
  vKeepWithNextH(4) = T
  vKeepWithNextH(5) = T
Dim vBreakH(5) As Boolean
  vBreakH(1) = True
  vBreakH(2) = F
  vBreakH(3) = F
  vBreakH(4) = F
  vBreakH(5) = F
Dim vBoldH(5) As Boolean
  If g_blnAllHeadingsBold = True Then
    vBoldH(1) = T
    vBoldH(2) = T
    vBoldH(3) = T
    vBoldH(4) = T
    vBoldH(5) = T
  Else
    If g_blnReportRV Then
      vBoldH(1) = T
      vBoldH(2) = F
    Else
      vBoldH(1) = T
      vBoldH(2) = T
    End If
    vBoldH(3) = F
    vBoldH(4) = F
    vBoldH(5) = F
  End If
Dim vItalicH(5) As Boolean
  vItalicH(1) = F
  vItalicH(2) = F
  vItalicH(3) = F
  vItalicH(4) = F
  vItalicH(5) = F
Dim vAllCapsH(5) As Boolean
  vAllCapsH(1) = F
  vAllCapsH(2) = F
  vAllCapsH(3) = F
  vAllCapsH(4) = F
  vAllCapsH(5) = F
Dim vFontSize(5) As Integer
  If g_blnFontSizePlus = True Then
    vFontSize(1) = nFontSize + 2
  Else
    vFontSize(1) = nFontSize
  End If
  vFontSize(2) = nFontSize
  vFontSize(3) = nFontSize
  vFontSize(4) = nFontSize
  vFontSize(5) = nFontSize
  For k = 1 To UBound(dH)
    Call CreateStyle(vH(k), sBase, sNext, vLeftH(k), vFliH(k), vTabH(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignH(k), False, vBeforeH(k), vAfterH(k), _
      vKeepWithNextH(k), bKeepTogetherT, vBreakH(k), _
      bHypenationF, sFontName, vFontSize(k), vBoldH(k), vItalicH(k), vAllCapsH(k))
  Next k
Dim vBaseHISA(5) As String
  If blnBasedOnHAH = True Then
    vBaseHISA(1) = vH(1)
    vBaseHISA(2) = vH(2)
    vBaseHISA(3) = vH(3)
    vBaseHISA(4) = vH(4)
    vBaseHISA(5) = vH(5)
  Else
    vBaseHISA(1) = sBase
    vBaseHISA(2) = sBase
    vBaseHISA(3) = sBase
    vBaseHISA(4) = sBase
    vBaseHISA(5) = sBase
  End If
Dim vAlignHISA(5)
  vAlignHISA(1) = j
  vAlignHISA(2) = j
  vAlignHISA(3) = j
  vAlignHISA(4) = j
  vAlignHISA(5) = j
Dim dHISA(5) As Single
  dHISA(1) = 1
  dHISA(2) = 1.25
  dHISA(3) = 1.75
  dHISA(4) = 2
  dHISA(5) = 2.25
Dim vLeftHISA(5) As Single
Dim vFliHISA(5) As Single
Dim vTabHISA(5) As Single
  For k = 1 To UBound(dHISA)
    vLeftHISA(k) = nLeftH
    vFliHISA(k) = nFliH
    vTabHISA(k) = 0
  Next k
  If vAlignHISA(1) = C Then vFliHISA(1) = 0
Dim vBeforeHISA(5) As Integer
  vBeforeHISA(1) = 0
  vBeforeHISA(2) = Round(nKoef * nFontSize * 1)
  vBeforeHISA(3) = Round(nKoef * nFontSize * 1)
  vBeforeHISA(4) = Round(nKoef * nFontSize * 1)
  vBeforeHISA(5) = Round(nKoef * nFontSize * 1)
Dim vAfterHISA(5) As Integer
  vAfterHISA(1) = Round(nKoef * nFontSize * 1)
  vAfterHISA(2) = Round(nKoef * nFontSize * 1)
  vAfterHISA(3) = Round(nKoef * nFontSize * 1)
  vAfterHISA(4) = Round(nKoef * nFontSize * 1)
  vAfterHISA(5) = Round(nKoef * nFontSize * 1)
Dim vKeepWithNextHISA(5) As Boolean
  vKeepWithNextHISA(1) = T
  vKeepWithNextHISA(2) = T
  vKeepWithNextHISA(3) = T
  vKeepWithNextHISA(4) = T
  vKeepWithNextHISA(5) = T
Dim vBreakHISA(5) As Boolean
  vBreakHISA(1) = True
  vBreakHISA(2) = F
  vBreakHISA(3) = F
  vBreakHISA(4) = F
  vBreakHISA(5) = F
Dim vBoldHISA(5) As Boolean
  If g_blnAllHeadingsBold = True Then
    vBoldHISA(1) = T
    vBoldHISA(2) = T
    vBoldHISA(3) = T
    vBoldHISA(4) = T
    vBoldHISA(5) = T
  Else
    vBoldHISA(1) = T
    vBoldHISA(2) = T
    vBoldHISA(3) = T
    vBoldHISA(4) = T
    vBoldHISA(5) = T
  End If
Dim vItalicHISA(5) As Boolean
  vItalicHISA(1) = F
  vItalicHISA(2) = F
  vItalicHISA(3) = F
  vItalicHISA(4) = F
  vItalicHISA(5) = F
Dim vAllCapsHISA(5) As Boolean
  vAllCapsHISA(1) = F
  vAllCapsHISA(2) = F
  vAllCapsHISA(3) = F
  vAllCapsHISA(4) = F
  vAllCapsHISA(5) = F
  For k = 1 To UBound(dHISA)
    Call CreateStyle(vHISA(k), sBase, sNext, vLeftHISA(k), vFliHISA(k), vTabHISA(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignHISA(k), False, vBeforeHISA(k), vAfterHISA(k), vKeepWithNextHISA(k), True, vBreakHISA(k), _
      bHypenationF, sFontName, vFontSize(k), vBoldHISA(k), vItalicHISA(k), vAllCapsHISA(k))
  Next k
Dim vBaseHI(5) As String
  If blnBasedOnHAH = True Then
    vBaseHI(1) = vH(1)
    vBaseHI(2) = vH(2)
    vBaseHI(3) = vH(3)
    vBaseHI(4) = vH(4)
    vBaseHI(5) = vH(5)
  Else
    vBaseHI(1) = sBase
    vBaseHI(2) = sBase
    vBaseHI(3) = sBase
    vBaseHI(4) = sBase
    vBaseHI(5) = sBase
  End If
Dim vNextHI(5) As String
  If blnNextStyleBody1 = True Then
    vNextHI(1) = sNext
    vNextHI(2) = sNext
    vNextHI(3) = sNext
    vNextHI(4) = sNext
    vNextHI(5) = sNext
  Else
    vNextHI(1) = vHI(1)
    vNextHI(2) = vHI(2)
    vNextHI(3) = vHI(3)
    vNextHI(4) = vHI(4)
    vNextHI(5) = vHI(5)
  End If
Dim vAlignHI(5)
  vAlignHI(1) = j
  vAlignHI(2) = j
  vAlignHI(3) = j
  vAlignHI(4) = j
  vAlignHI(5) = j
Dim dHI(5) As Single
  dHI(1) = 1
  dHI(2) = 1.25
  dHI(3) = 1.75
  dHI(4) = 2
  dHI(5) = 2.25
Dim vLeftHI(5) As Single
Dim vFliHI(5) As Single
Dim vTabHI(5) As Single
  For k = 1 To UBound(dHI)
    vLeftHI(k) = 0
    vFliHI(k) = nFLI
    vTabHI(k) = 0
  Next k
  If vAlignHI(1) = C Then vFliHI(1) = 0
Dim vBeforeHI(5) As Integer
  vBeforeHI(1) = 0
  vBeforeHI(2) = 0
  vBeforeHI(3) = 0
  vBeforeHI(4) = 0
  vBeforeHI(5) = 0
Dim vAfterHI(5) As Integer
  vAfterHI(1) = 0
  vAfterHI(2) = 0
  vAfterHI(3) = 0
  vAfterHI(4) = 0
  vAfterHI(5) = 0
Dim vKeepWithNextHI(5) As Boolean
  vKeepWithNextHI(1) = F
  vKeepWithNextHI(2) = F
  vKeepWithNextHI(3) = F
  vKeepWithNextHI(4) = F
  vKeepWithNextHI(5) = F
Dim vBreakHI(5) As Boolean
  vBreakHI(1) = F
  vBreakHI(2) = F
  vBreakHI(3) = F
  vBreakHI(4) = F
  vBreakHI(5) = F
Dim vBoldHI(5) As Boolean
  vBoldHI(1) = F
  vBoldHI(2) = F
  vBoldHI(3) = F
  vBoldHI(4) = F
  vBoldHI(5) = F
Dim vItalicHI(5) As Boolean
  vItalicHI(1) = F
  vItalicHI(2) = F
  vItalicHI(3) = F
  vItalicHI(4) = F
  vItalicHI(5) = F
Dim vAllCapsHI(5) As Boolean
  vAllCapsHI(1) = F
  vAllCapsHI(2) = F
  vAllCapsHI(3) = F
  vAllCapsHI(4) = F
  vAllCapsHI(5) = F
  For k = 1 To UBound(dHI)
    Call CreateStyle(vHI(k), vBaseHI(k), vNextHI(k), vLeftHI(k), vFliHI(k), vTabHI(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignHI(k), False, vBeforeHI(k), vAfterHI(k), _
      vKeepWithNextHI(k), bKeepTogetherF, vBreakHI(k), _
      bHypenationT, sFontName, nFontSize, vBoldHI(k), vItalicHI(k), vAllCapsHI(k))
  Next k
Dim vBaseHHI(5) As String
  If blnBasedOnHAH = True Then
    vBaseHHI(1) = vHISA(1)
    vBaseHHI(2) = vHISA(2)
    vBaseHHI(3) = vHISA(3)
    vBaseHHI(4) = vHISA(4)
    vBaseHHI(5) = vHISA(5)
  Else
    vBaseHHI(1) = sBase
    vBaseHHI(2) = sBase
    vBaseHHI(3) = sBase
    vBaseHHI(4) = sBase
    vBaseHHI(5) = sBase
  End If
Dim vNextHHI(5) As String
  If blnNextStyleBody1 = True Then
    vNextHHI(1) = sNext
    vNextHHI(2) = sNext
    vNextHHI(3) = sNext
    vNextHHI(4) = sNext
    vNextHHI(5) = sNext
  Else
    vNextHHI(1) = vHHI(1)
    vNextHHI(2) = vHHI(2)
    vNextHHI(3) = vHHI(3)
    vNextHHI(4) = vHHI(4)
    vNextHHI(5) = vHHI(5)
  End If
  For k = 1 To UBound(dHI)
    Call CreateStyle(vHHI(k), vBaseHHI(k), vNextHHI(k), vLeftHI(k), vFliHI(k), vTabHI(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignHI(k), False, vBeforeHI(k), vAfterHI(k), _
      vKeepWithNextHI(k), bKeepTogetherF, vBreakHI(k), _
      bHypenationT, sFontName, nFontSize, vBoldHI(k), vItalicHI(k), vAllCapsHI(k))
  Next k
Dim vBaseHIS(5) As String
  If blnBasedOnHAH = True Then
    vBaseHIS(1) = vHI(1)
    vBaseHIS(2) = vHI(2)
    vBaseHIS(3) = vHI(3)
    vBaseHIS(4) = vHI(4)
    vBaseHIS(5) = vHI(5)
  Else
    vBaseHIS(1) = sBase
    vBaseHIS(2) = sBase
    vBaseHIS(3) = sBase
    vBaseHIS(4) = sBase
    vBaseHIS(5) = sBase
  End If
Dim vNextHIS(5) As String
  If blnNextStyleBody1 = True Then
    vNextHIS(1) = sNext
    vNextHIS(2) = sNext
    vNextHIS(3) = sNext
    vNextHIS(4) = sNext
    vNextHIS(5) = sNext
  Else
    vNextHIS(1) = vHI(1)
    vNextHIS(2) = vHI(2)
    vNextHIS(3) = vHI(3)
    vNextHIS(4) = vHI(4)
    vNextHIS(5) = vHI(5)
  End If
Dim vAlignHIS(5)
  vAlignHIS(1) = j
  vAlignHIS(2) = j
  vAlignHIS(3) = j
  vAlignHIS(4) = j
  vAlignHIS(5) = j
Dim dHIS(5) As Single
  dHIS(1) = 1
  dHIS(2) = 1.25
  dHIS(3) = 1.75
  dHIS(4) = 2
  dHIS(5) = 2.25
Dim vLeftHIS(5) As Single
Dim vFliHIS(5) As Single
Dim vTabHIS(5) As Single
  For k = 1 To UBound(dHIS)
    vLeftHIS(k) = 0
    vFliHIS(k) = nFLI
    vTabHIS(k) = 0
  Next k
  If vAlignHIS(1) = C Then vFliHIS(1) = 0
Dim vBeforeHIS(5) As Integer
  vBeforeHIS(1) = 0
  vBeforeHIS(2) = 0
  vBeforeHIS(3) = 0
  vBeforeHIS(4) = 0
  vBeforeHIS(5) = 0
Dim vAfterHIS(5) As Integer
  vAfterHIS(1) = 0
  vAfterHIS(2) = 0
  vAfterHIS(3) = 0
  vAfterHIS(4) = 0
  vAfterHIS(5) = 0
Dim vKeepWithNextHIS(5) As Boolean
  vKeepWithNextHIS(1) = T
  vKeepWithNextHIS(2) = T
  vKeepWithNextHIS(3) = T
  vKeepWithNextHIS(4) = T
  vKeepWithNextHIS(5) = T
Dim vBreakHIS(5) As Boolean
  vBreakHIS(1) = F
  vBreakHIS(2) = F
  vBreakHIS(3) = F
  vBreakHIS(4) = F
  vBreakHIS(5) = F
Dim vBoldHIS(5) As Boolean
  vBoldHIS(1) = F
  vBoldHIS(2) = F
  vBoldHIS(3) = F
  vBoldHIS(4) = F
  vBoldHIS(5) = F
Dim vItalicHIS(5) As Boolean
  vItalicHIS(1) = F
  vItalicHIS(2) = F
  vItalicHIS(3) = F
  vItalicHIS(4) = F
  vItalicHIS(5) = F
Dim vAllCapsHIS(5) As Boolean
  vAllCapsHIS(1) = F
  vAllCapsHIS(2) = F
  vAllCapsHIS(3) = F
  vAllCapsHIS(4) = F
  vAllCapsHIS(5) = F
  For k = 1 To UBound(dHIS)
    Call CreateStyle(vHIS(k), vBaseHIS(k), vNextHIS(k), vLeftHIS(k), vFliHIS(k), vTabHIS(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignHIS(k), False, vBeforeHIS(k), vAfterHIS(k), _
      vKeepWithNextHIS(k), bKeepTogetherT, vBreakHIS(k), _
      bHypenationT, sFontName, nFontSize, vBoldHIS(k), vItalicHIS(k), vAllCapsHIS(k))
  Next k
Dim vBaseHHIS(5) As String
  If blnBasedOnHAH = True Then
    vBaseHHIS(1) = vHHI(1)
    vBaseHHIS(2) = vHHI(2)
    vBaseHHIS(3) = vHHI(3)
    vBaseHHIS(4) = vHHI(4)
    vBaseHHIS(5) = vHHI(5)
  Else
    vBaseHHIS(1) = sBase
    vBaseHHIS(2) = sBase
    vBaseHHIS(3) = sBase
    vBaseHHIS(4) = sBase
    vBaseHHIS(5) = sBase
  End If
Dim vNextHHIS(5) As String
  If blnNextStyleBody1 = True Then
    vNextHHIS(1) = sNext
    vNextHHIS(2) = sNext
    vNextHHIS(3) = sNext
    vNextHHIS(4) = sNext
    vNextHHIS(5) = sNext
  Else
    vNextHHIS(1) = vHHI(1)
    vNextHHIS(2) = vHHI(2)
    vNextHHIS(3) = vHHI(3)
    vNextHHIS(4) = vHHI(4)
    vNextHHIS(5) = vHHI(5)
  End If
  For k = 1 To UBound(dHIS)
    Call CreateStyle(vHHIS(k), vBaseHHIS(k), vNextHHIS(k), vLeftHIS(k), vFliHIS(k), vTabHIS(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignHIS(k), False, vBeforeHIS(k), vAfterHIS(k), _
      vKeepWithNextHIS(k), bKeepTogetherT, vBreakHIS(k), _
      bHypenationT, sFontName, nFontSize, vBoldHIS(k), vItalicHIS(k), vAllCapsHIS(k))
  Next k
Dim vAlignAH(5)
  vAlignAH(1) = C
  vAlignAH(2) = j
  vAlignAH(3) = j
  vAlignAH(4) = j
  vAlignAH(5) = j
Dim dAH(5) As Single
  dAH(1) = 0
  dAH(2) = 1
  dAH(3) = 1.5
  dAH(4) = 1.75
  dAH(5) = dH(5)
Dim vLeftAH(5) As Single
Dim vFliAH(5) As Single
Dim vTabAH(5) As Single
  For k = 1 To UBound(dAH)
    vLeftAH(k) = nLeftH
    vFliAH(k) = nFliH
    vTabAH(k) = 0
  Next k
  If vAlignAH(1) = C Then
    vFliAH(1) = 0
    vLeftAH(1) = 0
  End If
Dim vBeforeAH(5) As Integer
  vBeforeAH(1) = 0
  vBeforeAH(2) = Round(nKoef * nFontSize * 1)
  vBeforeAH(3) = Round(nKoef * nFontSize * 1)
  vBeforeAH(4) = Round(nKoef * nFontSize * 1)
  vBeforeAH(5) = Round(nKoef * nFontSize * 1)
Dim vAfterAH(5) As Integer
  vAfterAH(1) = Round(nKoef * nFontSize * 1)
  vAfterAH(2) = Round(nKoef * nFontSize * 1)
  vAfterAH(3) = Round(nKoef * nFontSize * 1)
  vAfterAH(4) = Round(nKoef * nFontSize * 1)
  vAfterAH(5) = Round(nKoef * nFontSize * 1)
Dim vKeepWithNextAH(5) As Boolean
  vKeepWithNextAH(1) = T
  vKeepWithNextAH(2) = T
  vKeepWithNextAH(3) = T
  vKeepWithNextAH(4) = T
  vKeepWithNextAH(5) = T
Dim vBreakAH(5) As Boolean
  vBreakAH(1) = True
  vBreakAH(2) = F
  vBreakAH(3) = F
  vBreakAH(4) = F
  vBreakAH(5) = F
Dim vBoldAH(5) As Boolean
  If g_blnAllHeadingsBold = True Then
    vBoldAH(1) = T
    vBoldAH(2) = T
    vBoldAH(3) = T
    vBoldAH(4) = T
    vBoldAH(5) = T
  Else
    vBoldAH(1) = F
    vBoldAH(2) = F
    vBoldAH(3) = F
    vBoldAH(4) = F
    vBoldAH(5) = F
  End If
Dim vItalicAH(5) As Boolean
  vItalicAH(1) = F
  vItalicAH(2) = F
  vItalicAH(3) = F
  vItalicAH(4) = F
  vItalicAH(5) = F
Dim vAllCapsAH(5) As Boolean
  vAllCapsAH(1) = F
  vAllCapsAH(2) = F
  vAllCapsAH(3) = F
  vAllCapsAH(4) = F
  vAllCapsAH(5) = F
  For k = 1 To UBound(dAH)
    Call CreateStyle(vAH(k), sBase, sNext, vLeftAH(k), vFliAH(k), vTabAH(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignAH(k), False, vBeforeAH(k), vAfterAH(k), _
      vKeepWithNextAH(k), bKeepTogetherT, vBreakAH(k), _
      bHypenationF, sFontName, nFontSize, vBoldAH(k), vItalicAH(k), vAllCapsAH(k))
  Next k
Dim vBaseAHISA(5) As String
  If blnBasedOnHAH = True Then
    vBaseAHISA(1) = vAH(1)
    vBaseAHISA(2) = vAH(2)
    vBaseAHISA(3) = vAH(3)
    vBaseAHISA(4) = vAH(4)
    vBaseAHISA(5) = vAH(5)
  Else
    vBaseAHISA(1) = sBase
    vBaseAHISA(2) = sBase
    vBaseAHISA(3) = sBase
    vBaseAHISA(4) = sBase
    vBaseAHISA(5) = sBase
  End If
Dim vAlignAHISA(5)
  vAlignAHISA(1) = C
  vAlignAHISA(2) = j
  vAlignAHISA(3) = j
  vAlignAHISA(4) = j
  vAlignAHISA(5) = j
Dim dAHISA(5) As Single
  dAHISA(1) = 0
  dAHISA(2) = 1
  dAHISA(3) = 1.5
  dAHISA(4) = 1.75
  dAHISA(5) = dHISA(5)
Dim vLeftAHISA(5) As Single
Dim vFliAHISA(5) As Single
Dim vTabAHISA(5) As Single
  For k = 1 To UBound(dAHISA)
    vLeftAHISA(k) = nLeftH
    vFliAHISA(k) = nFliH
    vTabAHISA(k) = 0
  Next k
  If vAlignAHISA(1) = C Then
    vFliAHISA(1) = 0
    vLeftAHISA(1) = 0
  End If
Dim vBeforeAHISA(5) As Integer
  vBeforeAHISA(1) = 0
  vBeforeAHISA(2) = Round(nKoef * nFontSize * 1)
  vBeforeAHISA(3) = Round(nKoef * nFontSize * 1)
  vBeforeAHISA(4) = Round(nKoef * nFontSize * 1)
  vBeforeAHISA(5) = Round(nKoef * nFontSize * 1)
Dim vAfterAHISA(5) As Integer
  vAfterAHISA(1) = Round(nKoef * nFontSize * 1)
  vAfterAHISA(2) = Round(nKoef * nFontSize * 1)
  vAfterAHISA(3) = Round(nKoef * nFontSize * 1)
  vAfterAHISA(4) = Round(nKoef * nFontSize * 1)
  vAfterAHISA(5) = Round(nKoef * nFontSize * 1)
Dim vKeepWithNextAHISA(5) As Boolean
  vKeepWithNextAHISA(1) = T
  vKeepWithNextAHISA(2) = T
  vKeepWithNextAHISA(3) = T
  vKeepWithNextAHISA(4) = T
  vKeepWithNextAHISA(5) = T
Dim vBreakAHISA(5) As Boolean
  vBreakAHISA(1) = True
  vBreakAHISA(2) = F
  vBreakAHISA(3) = F
  vBreakAHISA(4) = F
  vBreakAHISA(5) = F
Dim vBoldAHISA(5) As Boolean
  If g_blnAllHeadingsBold = True Then
    vBoldAHISA(1) = T
    vBoldAHISA(2) = T
    vBoldAHISA(3) = T
    vBoldAHISA(4) = T
    vBoldAHISA(5) = T
  Else
    vBoldAHISA(1) = T
    vBoldAHISA(2) = T
    vBoldAHISA(3) = T
    vBoldAHISA(4) = T
    vBoldAHISA(5) = T
  End If
Dim vItalicAHISA(5) As Boolean
  vItalicAHISA(1) = F
  vItalicAHISA(2) = F
  vItalicAHISA(3) = F
  vItalicAHISA(4) = F
  vItalicAHISA(5) = F
Dim vAllCapsAHISA(5) As Boolean
  vAllCapsAHISA(1) = F
  vAllCapsAHISA(2) = F
  vAllCapsAHISA(3) = F
  vAllCapsAHISA(4) = F
  vAllCapsAHISA(5) = F
  For k = 1 To UBound(dAHISA)
    Call CreateStyle(vAHISA(k), sBase, sNext, vLeftAHISA(k), vFliAHISA(k), vTabAHISA(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignAHISA(k), False, vBeforeAHISA(k), vAfterAHISA(k), _
      vKeepWithNextAHISA(k), bKeepTogetherT, vBreakAHISA(k), _
      bHypenationF, sFontName, nFontSize, vBoldAHISA(k), vItalicAHISA(k), vAllCapsAHISA(k))
  Next k
Dim vBaseAHI(5) As String
  If blnBasedOnHAH = True Then
    vBaseAHI(1) = vAH(1)
    vBaseAHI(2) = vAH(2)
    vBaseAHI(3) = vAH(3)
    vBaseAHI(4) = vAH(4)
    vBaseAHI(5) = vAH(5)
  Else
    vBaseAHI(1) = sBase
    vBaseAHI(2) = sBase
    vBaseAHI(3) = sBase
    vBaseAHI(4) = sBase
    vBaseAHI(5) = sBase
  End If
Dim vNextAHI(5) As String
  If blnNextStyleBody1 = True Then
    vNextAHI(1) = sNext
    vNextAHI(2) = sNext
    vNextAHI(3) = sNext
    vNextAHI(4) = sNext
    vNextAHI(5) = sNext
  Else
    vNextAHI(1) = vAHI(1)
    vNextAHI(2) = vAHI(2)
    vNextAHI(3) = vAHI(3)
    vNextAHI(4) = vAHI(4)
    vNextAHI(5) = vAHI(5)
  End If
Dim vAlignAHI(5)
  vAlignAHI(1) = C
  vAlignAHI(2) = j
  vAlignAHI(3) = j
  vAlignAHI(4) = j
  vAlignAHI(5) = j
Dim dAHI(5) As Single
  dAHI(1) = 0
  dAHI(2) = 1
  dAHI(3) = 1.5
  dAHI(4) = 1.75
  dAHI(5) = 2.25
Dim vLeftAHI(5) As Single
Dim vFliAHI(5) As Single
Dim vTabAHI(5) As Single
  For k = 1 To UBound(dAHI)
    vLeftAHI(k) = 0
    vFliAHI(k) = nFLI
    vTabAHI(k) = 0
  Next k
  If vAlignAHI(1) = C Then vFliAHI(1) = 0
Dim vBeforeAHI(5) As Integer
  vBeforeAHI(1) = 0
  vBeforeAHI(2) = 0
  vBeforeAHI(3) = 0
  vBeforeAHI(4) = 0
  vBeforeAHI(5) = 0
Dim vAfterAHI(5) As Integer
  vAfterAHI(1) = 0
  vAfterAHI(2) = 0
  vAfterAHI(3) = 0
  vAfterAHI(4) = 0
  vAfterAHI(5) = 0
Dim vKeepWithNextAHI(5) As Boolean
  vKeepWithNextAHI(1) = F
  vKeepWithNextAHI(2) = F
  vKeepWithNextAHI(3) = F
  vKeepWithNextAHI(4) = F
  vKeepWithNextAHI(5) = F
Dim vBreakAHI(5) As Boolean
  vBreakAHI(1) = F
  vBreakAHI(2) = F
  vBreakAHI(3) = F
  vBreakAHI(4) = F
  vBreakAHI(5) = F
Dim vBoldAHI(5) As Boolean
  vBoldAHI(1) = F
  vBoldAHI(2) = F
  vBoldAHI(3) = F
  vBoldAHI(4) = F
  vBoldAHI(5) = F
Dim vItalicAHI(5) As Boolean
  vItalicAHI(1) = F
  vItalicAHI(2) = F
  vItalicAHI(3) = F
  vItalicAHI(4) = F
  vItalicAHI(5) = F
Dim vAllCapsAHI(5) As Boolean
  vAllCapsAHI(1) = F
  vAllCapsAHI(2) = F
  vAllCapsAHI(3) = F
  vAllCapsAHI(4) = F
  vAllCapsAHI(5) = F
  For k = 1 To UBound(dAHI)
    Call CreateStyle(vAHI(k), vBaseAHI(k), vNextAHI(k), vLeftAHI(k), vFliAHI(k), vTabAHI(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignAHI(k), False, vBeforeAHI(k), vAfterAHI(k), _
      vItalicAHI(k), bKeepTogetherF, vBreakAHI(k), _
      bHypenationT, sFontName, nFontSize, vBoldAHI(k), vItalicAHI(k), vAllCapsAHI(k))
  Next k
Dim vBaseAHHI(5) As String
  If blnBasedOnHAH = True Then
    vBaseAHHI(1) = vAHISA(1)
    vBaseAHHI(2) = vAHISA(2)
    vBaseAHHI(3) = vAHISA(3)
    vBaseAHHI(4) = vAHISA(4)
    vBaseAHHI(5) = vAHISA(5)
  Else
    vBaseAHHI(1) = sBase
    vBaseAHHI(2) = sBase
    vBaseAHHI(3) = sBase
    vBaseAHHI(4) = sBase
    vBaseAHHI(5) = sBase
  End If
Dim vNextAHHI(5) As String
  If blnNextStyleBody1 = True Then
    vNextAHHI(1) = sNext
    vNextAHHI(2) = sNext
    vNextAHHI(3) = sNext
    vNextAHHI(4) = sNext
    vNextAHHI(5) = sNext
  Else
    vNextAHHI(1) = vAHHI(1)
    vNextAHHI(2) = vAHHI(2)
    vNextAHHI(3) = vAHHI(3)
    vNextAHHI(4) = vAHHI(4)
    vNextAHHI(5) = vAHHI(5)
  End If
  For k = 1 To UBound(dAHI)
    Call CreateStyle(vAHHI(k), vBaseAHHI(k), vNextAHHI(k), vLeftAHI(k), vFliAHI(k), vTabAHI(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignAHI(k), False, vBeforeAHI(k), vAfterAHI(k), _
      vItalicAHI(k), bKeepTogetherF, vBreakAHI(k), _
      bHypenationT, sFontName, nFontSize, vBoldAHI(k), vItalicAHI(k), vAllCapsAHI(k))
  Next k
Dim vBaseAHIS(5) As String
  If blnBasedOnHAH = True Then
    vBaseAHIS(1) = vAHI(1)
    vBaseAHIS(2) = vAHI(2)
    vBaseAHIS(3) = vAHI(3)
    vBaseAHIS(4) = vAHI(4)
    vBaseAHIS(5) = vAHI(5)
  Else
    vBaseAHIS(1) = sBase
    vBaseAHIS(2) = sBase
    vBaseAHIS(3) = sBase
    vBaseAHIS(4) = sBase
    vBaseAHIS(5) = sBase
  End If
Dim vNextAHIS(5) As String
  If blnNextStyleBody1 = True Then
    vNextAHIS(1) = sNext
    vNextAHIS(2) = sNext
    vNextAHIS(3) = sNext
    vNextAHIS(4) = sNext
    vNextAHIS(5) = sNext
  Else
    vNextAHIS(1) = vAHI(1)
    vNextAHIS(2) = vAHI(2)
    vNextAHIS(3) = vAHI(3)
    vNextAHIS(4) = vAHI(4)
    vNextAHIS(5) = vAHI(5)
  End If
Dim vAlignAHIS(5)
  vAlignAHIS(1) = C
  vAlignAHIS(2) = j
  vAlignAHIS(3) = j
  vAlignAHIS(4) = j
  vAlignAHIS(5) = j
Dim dAHIS(5) As Single
  dAHIS(1) = 0
  dAHIS(2) = 1
  dAHIS(3) = 1.5
  dAHIS(4) = 1.75
  dAHIS(5) = 2.25
Dim vLeftAHIS(5) As Single
Dim vFliAHIS(5) As Single
Dim vTabAHIS(5) As Single
  For k = 1 To UBound(dAHIS)
    vLeftAHIS(k) = 0
    vFliAHIS(k) = nFLI
    vTabAHIS(k) = 0
  Next k
  If vAlignAHIS(1) = C Then vFliAHIS(1) = 0
Dim vBeforeAHIS(5) As Integer
  vBeforeAHIS(1) = 0
  vBeforeAHIS(2) = 0
  vBeforeAHIS(3) = 0
  vBeforeAHIS(4) = 0
  vBeforeAHIS(5) = 0
Dim vAfterAHIS(5) As Integer
  vAfterAHIS(1) = 0
  vAfterAHIS(2) = 0
  vAfterAHIS(3) = 0
  vAfterAHIS(4) = 0
  vAfterAHIS(5) = 0
Dim vKeepWithNextAHIS(5) As Boolean
  vKeepWithNextAHIS(1) = T
  vKeepWithNextAHIS(2) = T
  vKeepWithNextAHIS(3) = T
  vKeepWithNextAHIS(4) = T
  vKeepWithNextAHIS(5) = T
Dim vBreakAHIS(5) As Boolean
  vBreakAHIS(1) = F
  vBreakAHIS(2) = F
  vBreakAHIS(3) = F
  vBreakAHIS(4) = F
  vBreakAHIS(5) = F
Dim vBoldAHIS(5) As Boolean
  vBoldAHIS(1) = F
  vBoldAHIS(2) = F
  vBoldAHIS(3) = F
  vBoldAHIS(4) = F
  vBoldAHIS(5) = F
Dim vItalicAHIS(5) As Boolean
  vItalicAHIS(1) = F
  vItalicAHIS(2) = F
  vItalicAHIS(3) = F
  vItalicAHIS(4) = F
  vItalicAHIS(5) = F
Dim vAllCapsAHIS(5) As Boolean
  vAllCapsAHIS(1) = F
  vAllCapsAHIS(2) = F
  vAllCapsAHIS(3) = F
  vAllCapsAHIS(4) = F
  vAllCapsAHIS(5) = F
  For k = 1 To UBound(dAHIS)
    Call CreateStyle(vAHIS(k), vBaseAHIS(k), vNextAHIS(k), vLeftAHIS(k), vFliAHIS(k), vTabAHIS(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignAHIS(k), False, vBeforeAHIS(k), vAfterAHIS(k), _
      vKeepWithNextAHIS(k), bKeepTogetherT, vBreakAHIS(k), _
      bHypenationT, sFontName, nFontSize, vBoldAHIS(k), vItalicAHIS(k), vAllCapsAHIS(k))
  Next k
Dim vBaseAHHIS(5) As String
  If blnBasedOnHAH = True Then
    vBaseAHHIS(1) = vAHHI(1)
    vBaseAHHIS(2) = vAHHI(2)
    vBaseAHHIS(3) = vAHHI(3)
    vBaseAHHIS(4) = vAHHI(4)
    vBaseAHHIS(5) = vAHHI(5)
  Else
    vBaseAHHIS(1) = sBase
    vBaseAHHIS(2) = sBase
    vBaseAHHIS(3) = sBase
    vBaseAHHIS(4) = sBase
    vBaseAHHIS(5) = sBase
  End If
Dim vNextAHHIS(5) As String
  If blnNextStyleBody1 = True Then
    vNextAHHIS(1) = sNext
    vNextAHHIS(2) = sNext
    vNextAHHIS(3) = sNext
    vNextAHHIS(4) = sNext
    vNextAHHIS(5) = sNext
  Else
    vNextAHHIS(1) = vAHHI(1)
    vNextAHHIS(2) = vAHHI(2)
    vNextAHHIS(3) = vAHHI(3)
    vNextAHHIS(4) = vAHHI(4)
    vNextAHHIS(5) = vAHHI(5)
  End If
  For k = 1 To UBound(dAHIS)
    Call CreateStyle(vAHHIS(k), vBaseAHHIS(k), vNextAHHIS(k), vLeftAHIS(k), vFliAHIS(k), vTabAHIS(k), wdAlignTabLeft, 0, _
      nLineSpacing, vAlignAHIS(k), False, vBeforeAHIS(k), vAfterAHIS(k), _
      vKeepWithNextAHIS(k), bKeepTogetherT, vBreakAHIS(k), _
      bHypenationT, sFontName, nFontSize, vBoldAHIS(k), vItalicAHIS(k), vAllCapsAHIS(k))
  Next k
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
Dim nBefore05 As Integer, nAfter05 As Integer
Dim nBefore1 As Integer, nAfter1 As Integer
  nBefore0 = 0
  nAfter0 = 0
  nBefore05 = Round(nFontSize * 0.5)
  nAfter05 = Round(nFontSize * 0.5)
  nBefore1 = Round(nFontSize * 1)
  nAfter1 = Round(nFontSize * 1)
Dim nTab
Dim LM, RM, PW
  LM = Selection.PageSetup.LeftMargin
  RM = Selection.PageSetup.RightMargin
  PW = Selection.PageSetup.PageWidth
  nTab = PointsToCentimeters(PW - LM - RM) - 0.02
Dim strStyleTOC1 As String
Dim strStyleTOC2 As String
Dim strStyleTOC3 As String
Dim strStyleTOC4 As String
Dim strStyleTOC5 As String
Dim strStyleTOC6 As String
  strStyleTOC1 = ActiveDocument.Styles(wdStyleTOC1).NameLocal
  strStyleTOC2 = ActiveDocument.Styles(wdStyleTOC2).NameLocal
  strStyleTOC3 = ActiveDocument.Styles(wdStyleTOC3).NameLocal
  strStyleTOC4 = ActiveDocument.Styles(wdStyleTOC4).NameLocal
  strStyleTOC5 = ActiveDocument.Styles(wdStyleTOC5).NameLocal
  strStyleTOC6 = ActiveDocument.Styles(wdStyleTOC6).NameLocal
Dim strStyleTOF As String
  strStyleTOF = ActiveDocument.Styles(wdStyleTableOfFigures).NameLocal
On Error Resume Next
With ActiveDocument
  .Styles(strStyleTOC1).Delete
  .Styles(strStyleTOC2).Delete
  .Styles(strStyleTOC3).Delete
  .Styles(strStyleTOC4).Delete
  .Styles(strStyleTOC5).Delete
  .Styles(strStyleTOC6).Delete
  .Styles(strStyleTOF).Delete
  .Styles("bwt_H_ALT_1").Delete
  .Styles("bwt_H_ALT_2").Delete
  .Styles("bwt_H_ALT_3").Delete
  .Styles("bwt_H_ALT_4").Delete
  .Styles("bwt_H_ALT_5").Delete
  .Styles("bwt_H_ALT_6").Delete
  .Styles("bwt_H_ALT_7").Delete
  .Styles("bwt_H_ALT_8").Delete
  .Styles("bwt_H_ALT_9").Delete
  .Styles("bwt_H_ALT_10").Delete
End With
On Error GoTo 0
  Dim nLeftBwtTOC1 As Single
  Dim nLeftBwtTOC2 As Single
  Dim nLeftBwtTOC3 As Single
  Dim nLeftBwtTOC4 As Single
  Dim nLeftBwtTOC5 As Single
  Dim nLeftBwtTOC6 As Single
  Dim nLeftTOF As Single
  Dim nLeftTOC1 As Single
  Dim nLeftTOC2 As Single
  Dim nLeftTOC3 As Single
  Dim nLeftTOC4 As Single
  Dim nLeftTOC5 As Single
  Dim nLeftTOC6 As Single
  nLeftBwtTOC1 = 0
  nLeftBwtTOC2 = 0.5
  nLeftBwtTOC3 = 1
  nLeftBwtTOC4 = 1.5
  nLeftBwtTOC5 = 2
  nLeftBwtTOC6 = 0
  nLeftTOF = 0
  Dim nLeftTOCA1ru
  Select Case nFontSize
    Case 11
      nLeftTOCA1ru = 2.19
    Case 12
      nLeftTOCA1ru = 2.39
    Case 13
      nLeftTOCA1ru = 2.59
    Case 14
      nLeftTOCA1ru = 2.79
  End Select
  Dim nLeftTOCA1en
  Select Case nFontSize
    Case 11
      nLeftTOCA1en = 1.62
    Case 12
      nLeftTOCA1en = 1.77
    Case 13
      nLeftTOCA1en = 1.92
    Case 14
      nLeftTOCA1en = 2.07
  End Select
  If g_blnReportRV = True Then
    nLeftTOC1 = 0
    nLeftTOC2 = 0
    nLeftTOC3 = 0
    nLeftTOC4 = 0
    nLeftTOC5 = 0
    nLeftTOC6 = 0
  Else
    nLeftTOC1 = nLeftBwtTOC1
    nLeftTOC2 = nLeftBwtTOC2
    nLeftTOC3 = nLeftBwtTOC3
    nLeftTOC4 = nLeftBwtTOC4
    nLeftTOC5 = nLeftBwtTOC5
    nLeftTOC6 = nLeftBwtTOC6
  End If
  Call CreateStyle(strStyleTOC1, sBase, strStyleTOC1, nLeftTOC1, 0, 0, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBwtTOC1, strStyleTOC1, g_strStyleBwtTOC1, nLeftBwtTOC1, 0, nTab, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF, True)
  Call CreateStyle(g_strStyleBwtTOCA1ru, strStyleTOC1, g_strStyleBwtTOCA1ru, nLeftTOCA1ru, -nLeftTOCA1ru, nTab, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF, True)
  Call CreateStyle(g_strStyleBwtTOCA1en, strStyleTOC1, g_strStyleBwtTOCA1en, nLeftTOCA1en, -nLeftTOCA1en, nTab, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF, True)
  Call CreateStyle(strStyleTOC2, sBase, strStyleTOC2, nLeftTOC2, 0, 0, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBwtTOC2, strStyleTOC2, g_strStyleBwtTOC2, nLeftBwtTOC2, 0, nTab, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF, True)
  Call CreateStyle(strStyleTOC3, sBase, strStyleTOC3, nLeftTOC3, 0, 0, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBwtTOC3, strStyleTOC3, g_strStyleBwtTOC3, nLeftBwtTOC3, 0, nTab, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF, True)
  Call CreateStyle(strStyleTOC4, sBase, strStyleTOC4, nLeftTOC4, 0, 0, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBwtTOC4, strStyleTOC4, g_strStyleBwtTOC4, nLeftBwtTOC4, 0, nTab, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF, True)
  Call CreateStyle(strStyleTOC5, sBase, strStyleTOC5, nLeftTOC5, 0, 0, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(g_strStyleBwtTOC5, strStyleTOC5, g_strStyleBwtTOC5, nLeftBwtTOC5, 0, nTab, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF, True)
  Call CreateStyle(strStyleTOC6, sBase, strStyleTOC6, nLeftTOC6, 0, 0, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, _
    sFontName, nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyle(strStyleTOF, sBase, strStyleTOF, nLeftTOF, 0, 0, R, 0, nSpace1, _
    L, False, nBefore0, nAfter05, bKeepWithNextF, blnKeepTogetherT, False, False, sFontName, _
    nFontSize, bBoldF, bItalicF, bAllCapsF)
  Call CreateStyleBeforeH(g_strStyleBeforeHeading1, g_strStyleHeading1, g_strStyleBase)
  Call CreateStyleBeforeH(g_strStyleBeforeAppendixHeading1, g_strStyleAppendixHeading1, g_strStyleBase)
  Call CreateStyleBeforeH(g_strStyleBeforeHISA1, g_strStyleHISA1, g_strStyleBase)
  Call CreateStyleBeforeH(g_strStyleBeforeAHISA1, g_strStyleAHISA1, g_strStyleBase)
  Call StrandardBlockCreateStyles2
  Call UpdateHeadingStyles
End Sub
