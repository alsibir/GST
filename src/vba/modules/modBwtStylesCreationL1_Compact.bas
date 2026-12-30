Attribute VB_Name = "modBwtStylesCreationL1_Compact"
' Назначение — Создание стилей пунктов списка для компактного профиля.
' Вход — Кегль nFontSize и отступ nIndent. Готовые варианты используют 12 или 14 пт. Для них заданы
'   отступы 0,75 и 1 см соответственно.
' Обработка — Рассчитывает отступы, табуляцию и межстрочные интервалы для разновидностей списка,
'   задаёт базовый и следующий стили.
' Выход — В активном документе созданы или настроены стили пунктов списка.
Option Explicit
Option Private Module
Public Sub CreateStylesL1_Compact_12()
  Call CreateStylesL1_Compact(12, 0.75)
End Sub
Public Sub CreateStylesL1_Compact_14()
  Call CreateStylesL1_Compact(14, 1)
End Sub
Public Sub CreateStylesL1_Compact(nFontSize As Integer, nIndent As Single)
Dim sFontName As String
  sFontName = "Times New Roman"
Dim nD As Single
  If nFontSize <= 12 Then
    nD = 0
  Else
    nD = -0.1
  End If
  Call StrandardBlockCreateStyles1(sFontName, nFontSize)
Dim k As Integer
  Call DefineStylesL
Dim vL1A(3) As String
Dim vL2A(3) As String
Dim vL1Dash(3) As String
Dim vL1AltDash(3) As String
Dim vL1Dot(3) As String
Dim vL1Hyph(3) As String
Dim vL1AltHyph(3) As String
Dim vL1NoDot(3) As String
Dim vL1One(3) As String
Dim vL1Bullet(3) As String
  vL1A(1) = g_strStyleL1A7
  vL1A(2) = g_strStyleL1A8
  vL1A(3) = g_strStyleL1A9
  vL2A(1) = g_strStyleL2A7
  vL2A(2) = g_strStyleL2A8
  vL2A(3) = g_strStyleL2A9
  vL1Dash(1) = g_strStyleL1X7
  vL1Dash(2) = g_strStyleL1X8
  vL1Dash(3) = g_strStyleL1X9
  vL1AltDash(1) = g_strStyleL1AltX7
  vL1AltDash(2) = g_strStyleL1AltX8
  vL1AltDash(3) = g_strStyleL1AltX9
  vL1Dot(1) = g_strStyleL1T7
  vL1Dot(2) = g_strStyleL1T8
  vL1Dot(3) = g_strStyleL1T9
  vL1Hyph(1) = g_strStyleL1Main7
  vL1Hyph(2) = g_strStyleL1Main8
  vL1Hyph(3) = g_strStyleL1Main9
  vL1AltHyph(1) = g_strStyleL1AltMain7
  vL1AltHyph(2) = g_strStyleL1AltMain8
  vL1AltHyph(3) = g_strStyleL1AltMain9
  vL1NoDot(1) = g_strStyleL1N7
  vL1NoDot(2) = g_strStyleL1N8
  vL1NoDot(3) = g_strStyleL1N9
  vL1One(1) = g_strStyleL1One7
  vL1One(2) = g_strStyleL1One8
  vL1One(3) = g_strStyleL1One9
  vL1Bullet(1) = g_strStyleL1Bullet7
  vL1Bullet(2) = g_strStyleL1Bullet8
  vL1Bullet(3) = g_strStyleL1Bullet9
Dim sBase As String
Dim sNext As String
  sBase = g_strStyleBase
  sNext = g_strStyleBT
Dim bBold As Boolean
  bBold = False
Dim bAllCapsT As Boolean, bAllCapsF As Boolean
  bAllCapsT = True
  bAllCapsF = False
Dim bKeepWithNext As Boolean
  bKeepWithNext = False
Dim bKeepWithNextT As Boolean
Dim bKeepWithNextF As Boolean
  bKeepWithNextT = True
  bKeepWithNextF = False
Dim nBefore As Integer
Dim nAfter As Integer
  nBefore = 0
  nAfter = 0
Dim nFLI As Single, nFli075 As Single
Dim nLineSpacing As Single
Dim nLineSpacing1 As Single
  nFLI = nIndent
  nFli075 = nIndent
  nLineSpacing = 1
  nLineSpacing1 = 1
Dim nAlign
  nAlign = wdAlignParagraphJustify
Dim nTmp As Single
Dim nTmp2 As Single
Dim vFli1(3) As Single
Dim vLeft1(3) As Single
Dim vTab1(3) As Single
  vFli1(1) = nFLI
  vFli1(2) = 0.75 - nD
  vFli1(3) = 0.75 - nD
  vLeft1(1) = 0
  vLeft1(2) = nFLI
  vLeft1(3) = nFLI + vFli1(2)
  vTab1(1) = vLeft1(1) + vFli1(1) + vFli1(2)
  vTab1(2) = vLeft1(2) + vFli1(2) + vFli1(2)
  vTab1(3) = vLeft1(3) + vFli1(3) + vFli1(2)
Dim vFli2(3) As Single
Dim vLeft2(3) As Single
Dim vTab2(3) As Single
  vFli2(1) = -0.75 + nD
  vFli2(2) = -0.75 + nD
  vFli2(3) = -0.75 + nD
  vLeft2(1) = nFLI - vFli2(1)
  vLeft2(2) = nFLI - vFli2(1) - vFli2(2)
  vLeft2(3) = nFLI - vFli2(1) - vFli2(2) - vFli2(3)
  vTab2(1) = 0
  vTab2(2) = 0
  vTab2(3) = 0
Dim vNextL1A(3) As String
Dim vNextL2A(3) As String
  vNextL1A(1) = sNext
  vNextL1A(2) = vL1A(2)
  vNextL1A(3) = vL1A(3)
  vNextL2A(1) = vL2A(1)
  vNextL2A(2) = vL2A(2)
  vNextL2A(3) = vL2A(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1A(k), sBase, vNextL1A(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL2A(k), sBase, vNextL2A(k), vLeft2(k), vFli2(k), vTab2(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNext, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1Dash(3) As String
  vNextL1Dash(1) = sNext
  vNextL1Dash(2) = vL1Dash(2)
  vNextL1Dash(3) = vL1Dash(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1Dash(k), sBase, vNextL1Dash(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1AltDash(3) As String
  vNextL1AltDash(1) = sNext
  vNextL1AltDash(2) = vL1AltDash(2)
  vNextL1AltDash(3) = vL1AltDash(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1AltDash(k), sBase, vNextL1AltDash(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1Dot(3) As String
  vNextL1Dot(1) = sNext
  vNextL1Dot(2) = vL1Dot(2)
  vNextL1Dot(3) = vL1Dot(3)
Dim vLeftDot(3) As Single
Dim vFliDot(3) As Single
Dim vTabDot(3) As Single
  vFliDot(1) = nFli075
  vFliDot(2) = 0.75 - nD
  vFliDot(3) = 0.75 - nD
  vLeftDot(1) = 0
  vLeftDot(2) = nFli075
  vLeftDot(3) = nFli075 + vFliDot(2)
  vTabDot(1) = vLeftDot(1) + vFliDot(1) + vFliDot(2)
  vTabDot(2) = vLeftDot(2) + vFliDot(2) + vFliDot(2)
  vTabDot(3) = vLeftDot(3) + vFliDot(3) + vFliDot(2)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1Dot(k), sBase, vNextL1Dot(k), vLeftDot(k), vFliDot(k), vTabDot(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1Hyph(3) As String
  vNextL1Hyph(1) = sNext
  vNextL1Hyph(2) = vL1Hyph(2)
  vNextL1Hyph(3) = vL1Hyph(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1Hyph(k), sBase, vNextL1Hyph(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1AltHyph(3) As String
  vNextL1AltHyph(1) = sNext
  vNextL1AltHyph(2) = vL1AltHyph(2)
  vNextL1AltHyph(3) = vL1AltHyph(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1AltHyph(k), sBase, vNextL1AltHyph(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1NoDot(3) As String
  vNextL1NoDot(1) = sNext
  vNextL1NoDot(2) = vL1NoDot(2)
  vNextL1NoDot(3) = vL1NoDot(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1NoDot(k), sBase, vNextL1NoDot(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1One(3) As String
  vNextL1One(1) = sNext
  vNextL1One(2) = vL1One(2)
  vNextL1One(3) = vL1One(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1One(k), sBase, vNextL1One(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
Dim vNextL1Bullet(3) As String
  vNextL1Bullet(1) = vL1Bullet(1)
  vNextL1Bullet(2) = vL1Bullet(2)
  vNextL1Bullet(3) = vL1Bullet(3)
  For k = 1 To UBound(vLeft1)
    Call CreateStyle(vL1Bullet(k), sBase, vNextL1Bullet(k), vLeft1(k), vFli1(k), vTab1(k), wdAlignTabLeft, 0, nLineSpacing, _
      nAlign, False, nBefore, nAfter, bKeepWithNextF, False, False, True, sFontName, nFontSize, bBold, False, bAllCapsF)
  Next k
On Error Resume Next
With ActiveDocument
  .Styles("bwt_Bullet1").Delete
  .Styles("bwt_Bullet2").Delete
  .Styles("bwt_Bullet3").Delete
  .Styles("bwt_Bullet4").Delete
End With
On Error GoTo 0
  Call StrandardBlockCreateStyles2
  frmBwtOptionDialog.lblStatusStyleCreation.Caption = "Выполнено: 66 %"
  frmBwtOptionDialog.Repaint
End Sub
