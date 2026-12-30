Attribute VB_Name = "modBwt_C_ApplyStyles"
' Назначение — Применение стилей ГСТ и прямого форматирования к выделению.
' Вход — Текущее выделение Word, команда оформления, уровень заголовка или списка и модификаторы
'   команды.
' Обработка — Выбирает стиль для заголовка, пункта, примечания, формулы, таблицы или символов и
'   применяет нужные свойства форматирования.
' Выход — Выделенный фрагмент получает выбранный стиль или изменённые свойства оформления.
Option Explicit
Option Private Module
Public Sub DirectFormatKeepWithNext()
  If (KeyPressed(VK_ESCAPE) Or KeyPressed(VK_CONTROL)) And KeyPressed(VK_SHIFT) = False Then
    Selection.ParagraphFormat.KeepWithNext = True
    Selection.ParagraphFormat.KeepTogether = False
  ElseIf KeyPressed(VK_CONTROL) = False And KeyPressed(VK_SHIFT) = True Then
    Selection.ParagraphFormat.KeepWithNext = False
    Selection.ParagraphFormat.KeepTogether = True
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) Then
    Selection.ParagraphFormat.KeepWithNext = True
    Selection.ParagraphFormat.KeepTogether = True
  Else
    Selection.ParagraphFormat.KeepWithNext = False
    Selection.ParagraphFormat.KeepTogether = False
  End If
End Sub
Public Sub FormatHeading(bLevel As Byte, Optional x As Variant)
  Application.ScreenUpdating = False
Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
Dim bIniLevel As Byte
  bIniLevel = bLevel
Dim strListnumName As String
Dim strSymbol As String
Dim strStyleName As String
  Call DefineStylesP
  Call DefineListNumNames
  Call DefineOptionVariables
  If (blnMissing And blnEsc) _
  Or x = "Esc" Then
    Call SeveralListNumsH("", "", 0, "", "")
    Exit Sub
  End If
Dim varHAH
  Call MemoryHAH(True, varHAH)
Dim varAlt
  Call MemoryAlt(True, varAlt)
Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    Select Case bLevel
      Case 0
        Selection.ParagraphFormat.OutlineLevel = wdOutlineLevelBodyText
      Case Else
        Selection.ParagraphFormat.OutlineLevel = bLevel
    End Select
    If blnCtrl And blnShift = False Then
      With Selection.ParagraphFormat
        .KeepWithNext = True
        .KeepTogether = True
      End With
    ElseIf blnCtrl = False And blnShift Then
      With Selection.ParagraphFormat
        .KeepWithNext = False
        .KeepTogether = False
      End With
    End If
    Exit Sub
  End If
Dim bSAH1 As Byte
Dim bSAAH1 As Byte
Dim bSAH2 As Byte
Dim bSAHI2 As Byte
Dim bSAHIS2 As Byte
Dim bSABibl As Byte
Dim bSACtrlShift As Byte
Dim bSACtrlAlt As Byte
Dim bSAAlt As Byte
Dim blnUseListnumH1 As Variant
Dim blnAltApps As Variant
  Call DefineWordVariable(True, wv_SymbolAfterH1, g_bDefaultSymbolAfterH1, bSAH1)
  Call DefineWordVariable(True, wv_SymbolAfterAH1, g_bDefaultSymbolAfterAH1, bSAAH1)
  Call DefineWordVariable(True, wv_SymbolAfterH2, g_bDefaultSymbolAfterH2, bSAH2)
  Call DefineWordVariable(True, wv_SymbolAfterHI2, g_bDefaultSymbolAfterHI2, bSAHI2)
  Call DefineWordVariable(True, wv_SymbolAfterHIS2, g_bDefaultSymbolAfterHIS2, bSAHIS2)
  Call DefineWordVariable(True, wv_SymbolAfterBibl, g_bDefaultSymbolAfterBibl, bSABibl)
  Call DefineWordVariable(True, wv_SymbolAfterCtrlShift, g_bDefaultSymbolAfterCtrlShift, bSACtrlShift)
  Call DefineWordVariable(True, wv_SymbolAfterAlt, g_bDefaultSymbolAfterAlt, bSAAlt)
  Call DefineWordVariable(True, wv_SymbolAfterCtrlAlt, g_bDefaultSymbolAfterCtrlAlt, bSACtrlAlt)
  Call DefineWordVariable(True, wv_UseListnumH1, g_blnDefaultUseListnumH1, blnUseListnumH1)
  Call DefineWordVariable(True, wv_AltApps, g_blnDefaultAltApps, blnAltApps)
Dim bSym As Byte
Dim blnSpecial As Boolean
  blnSpecial = False
  If varHAH = "H" Then
    If varAlt = "NoAlt" Then
      strListnumName = g_strListNumNameH
    ElseIf varAlt = "Alt" Then
      strListnumName = g_strListNumNameHAlt
    End If
    If (blnMissing And blnCtrl = False And blnShift = False And blnAlt = False) _
    Or x = "NoKeyPressed" Then
      If varAlt = "NoAlt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum1
          Case 1
            strStyleName = g_strStyleHeading1
            bSym = bSAH1
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            strStyleName = g_strStyleHeading2
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            strStyleName = g_strStyleHeading3
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            strStyleName = g_strStyleHeading4
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            strStyleName = g_strStyleHeading5
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleHeading6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      ElseIf varAlt = "Alt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum5
          Case 1
            strStyleName = g_strStyleHISA1
            bSym = bSAH1
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            strStyleName = g_strStyleHISA2
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            strStyleName = g_strStyleHISA3
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            strStyleName = g_strStyleHISA4
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            strStyleName = g_strStyleHISA5
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleHISA6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      End If
    ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
    Or x = "Shift" Then
      If varAlt = "NoAlt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum3
          Case 1
            strStyleName = g_strStyleHI1
            bSym = bSAH1
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            strStyleName = g_strStyleHI2
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            strStyleName = g_strStyleHI3
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            strStyleName = g_strStyleHI4
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            strStyleName = g_strStyleHI5
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleHI6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      ElseIf varAlt = "Alt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum3
          Case 1
            strStyleName = g_strStyleHHI1
            bSym = bSAH1
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            strStyleName = g_strStyleHHI2
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            strStyleName = g_strStyleHHI3
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            strStyleName = g_strStyleHHI4
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            strStyleName = g_strStyleHHI5
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleHHI6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      End If
    ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
    Or x = "Ctrl" Then
      If varAlt = "NoAlt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum2
          Case 1
            strStyleName = g_strStyleHIS1
            bSym = bSAH1
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            strStyleName = g_strStyleHIS2
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            strStyleName = g_strStyleHIS3
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            strStyleName = g_strStyleHIS4
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            strStyleName = g_strStyleHIS5
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleHIS6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      ElseIf varAlt = "Alt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum6
          Case 1
            strStyleName = g_strStyleHHIS1
            bSym = bSAH1
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            strStyleName = g_strStyleHHIS2
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            strStyleName = g_strStyleHHIS3
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            strStyleName = g_strStyleHHIS4
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            strStyleName = g_strStyleHHIS5
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleHHIS6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      End If
    ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
    Or x = "CtrlShift" Then
      Select Case bLevel
        Case 0
          strStyleName = g_strStyleHNoNum4
        Case Else
          strStyleName = ""
          bSym = bSACtrlShift
          blnSpecial = True
      End Select
    ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt) _
    Or x = "Alt" Then
      Select Case bLevel
        Case 0
          strStyleName = g_strStyleHNoNum5
        Case 1
          strStyleName = g_strStyleHISA1
          bSym = bSAH1
          If blnUseListnumH1 = False Then bLevel = 0
        Case 2
          strStyleName = g_strStyleHISA2
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 3
          strStyleName = g_strStyleHISA3
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 4
          strStyleName = g_strStyleHISA4
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 5
          strStyleName = g_strStyleHISA5
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 6
          strStyleName = g_strStyleHISA6
          bSym = bSABibl
          If blnUseListnumH1 = False Then bLevel = 0
      End Select
    ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt) _
    Or x = "CtrlAlt" Then
      Select Case bLevel
        Case 0
          strStyleName = g_strStyleHNoNum6
        Case Else
          strStyleName = ""
          bSym = bSACtrlAlt
          blnSpecial = True
      End Select
    End If
  ElseIf varHAH = "AH" Then
    If varAlt = "NoAlt" Then
      strListnumName = g_strListNumNameAH
    ElseIf varAlt = "Alt" Then
      strListnumName = g_strListNumNameAHAlt
    End If
    If (blnMissing And blnCtrl = False And blnShift = False And blnAlt = False) _
    Or x = "NoKeyPressed" Then
      If varAlt = "NoAlt" Then
        Select Case bLevel
          Case 0
            If blnAltApps = True Then
              strStyleName = g_strStyleAppendixHeading1
              bSym = bSAAH1
              bLevel = bLevel + 1
              If blnUseListnumH1 = False Then bLevel = 0
            Else
              strStyleName = g_strStyleHNoNum1
            End If
          Case 1
            If blnAltApps = True Then
              strStyleName = g_strStyleAppendixHeading2
              bSym = bSAH2
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAppendixHeading1
              bSym = bSAAH1
            End If
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            If blnAltApps = True Then
              strStyleName = g_strStyleAppendixHeading3
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAppendixHeading2
            End If
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            If blnAltApps = True Then
              strStyleName = g_strStyleAppendixHeading4
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAppendixHeading3
            End If
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            If blnAltApps = True Then
              strStyleName = g_strStyleAppendixHeading5
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAppendixHeading4
            End If
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            If blnAltApps = True Then
              bLevel = 0
              strStyleName = g_strStyleHNoNum1
            Else
              strStyleName = g_strStyleAppendixHeading5
            End If
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleAppendixHeading6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      ElseIf varAlt = "Alt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum5
          Case 1
            strStyleName = g_strStyleAHISA1
            bSym = bSAAH1
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            strStyleName = g_strStyleAHISA2
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            strStyleName = g_strStyleAHISA3
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            strStyleName = g_strStyleAHISA4
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            strStyleName = g_strStyleAHISA5
            bSym = bSAH2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleAHISA6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      End If
    ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
    Or x = "Shift" Then
      If varAlt = "NoAlt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum3
          Case 1
            If blnAltApps = True Then
              strStyleName = g_strStyleAHI2
              bSym = bSAHI2
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHI1
              bSym = bSAAH1
            End If
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            If blnAltApps = True Then
              strStyleName = g_strStyleAHI3
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHI2
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            If blnAltApps = True Then
              strStyleName = g_strStyleAHI4
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHI3
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            If blnAltApps = True Then
              strStyleName = g_strStyleAHI5
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHI4
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            If blnAltApps = True Then
              Beep
              Exit Sub
            Else
              strStyleName = g_strStyleAHI5
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleAHI6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      ElseIf varAlt = "Alt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum3
          Case 1
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHI2
              bSym = bSAHI2
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHI1
              bSym = bSAAH1
            End If
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHI3
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHI2
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHI4
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHI3
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHI5
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHI4
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            If blnAltApps = True Then
              Beep
              Exit Sub
            Else
              strStyleName = g_strStyleAHHI5
            End If
            bSym = bSAHI2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleAHHI6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      End If
    ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
    Or x = "Ctrl" Then
      If varAlt = "NoAlt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum2
          Case 1
            If blnAltApps = True Then
              strStyleName = g_strStyleAHIS2
              bSym = bSAHIS2
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHIS1
              bSym = bSAAH1
            End If
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            If blnAltApps = True Then
              strStyleName = g_strStyleAHIS3
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHIS2
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            If blnAltApps = True Then
              strStyleName = g_strStyleAHIS4
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHIS3
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            If blnAltApps = True Then
              strStyleName = g_strStyleAHIS5
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHIS4
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            If blnAltApps = True Then
              Beep
              Exit Sub
            Else
              strStyleName = g_strStyleAHIS5
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleAHIS6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      ElseIf varAlt = "Alt" Then
        Select Case bLevel
          Case 0
            strStyleName = g_strStyleHNoNum6
          Case 1
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHIS2
              bSym = bSAHIS2
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHIS1
              bSym = bSAAH1
            End If
            If blnUseListnumH1 = False Then bLevel = 0
          Case 2
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHIS3
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHIS2
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 3
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHIS4
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHIS3
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 4
            If blnAltApps = True Then
              strStyleName = g_strStyleAHHIS5
              bLevel = bLevel + 1
            Else
              strStyleName = g_strStyleAHHIS4
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 5
            If blnAltApps = True Then
              Beep
              Exit Sub
            Else
              strStyleName = g_strStyleAHHIS5
            End If
            bSym = bSAHIS2
            If blnUseListnumH1 = False Then bLevel = 0
          Case 6
            strStyleName = g_strStyleAHHIS6
            bSym = bSABibl
            If blnUseListnumH1 = False Then bLevel = 0
        End Select
      End If
    ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
    Or x = "CtrlShift" Then
      Select Case bLevel
        Case 0
          strStyleName = g_strStyleHNoNum4
        Case 1, 2, 3, 4
          strStyleName = ""
          bSym = bSACtrlShift
          blnSpecial = True
          If blnAltApps = True Then
            bLevel = bLevel + 1
          End If
        Case 5
          strStyleName = ""
          bSym = bSACtrlShift
          blnSpecial = True
          If blnAltApps = True Then
            Beep
            Exit Sub
          End If
      End Select
    ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt) _
    Or x = "Alt" Then
      Select Case bLevel
        Case 0
          strStyleName = g_strStyleHNoNum5
        Case 1
          strStyleName = g_strStyleAHISA1
          bSym = bSAAH1
          If blnUseListnumH1 = False Then bLevel = 0
        Case 2
          strStyleName = g_strStyleAHISA2
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 3
          strStyleName = g_strStyleAHISA3
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 4
          strStyleName = g_strStyleAHISA4
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 5
          strStyleName = g_strStyleAHISA5
          bSym = bSAH2
          If blnUseListnumH1 = False Then bLevel = 0
        Case 6
          strStyleName = g_strStyleAHISA6
          bSym = bSABibl
          If blnUseListnumH1 = False Then bLevel = 0
      End Select
    ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt) _
    Or x = "CtrlAlt" Then
      Select Case bLevel
        Case 0
          strStyleName = g_strStyleHNoNum6
        Case 1, 2, 3, 4
          strStyleName = ""
          bSym = bSACtrlAlt
          blnSpecial = True
          If blnAltApps = True Then
            bLevel = bLevel + 1
          End If
        Case 5
          strStyleName = ""
          bSym = bSACtrlAlt
          blnSpecial = True
          If blnAltApps = True Then
            Beep
            Exit Sub
          End If
      End Select
    End If
  End If
  Select Case bSym
    Case 0
      strSymbol = ""
    Case 1
      strSymbol = " "
    Case 2
      strSymbol = vbTab
    Case 3
      strSymbol = VBA.Chr(11)
  End Select
  If blnUseListnumH1 = False _
  And bIniLevel = 0 _
  And blnAltApps = False Then
    Call ApplyBwtStyle(strStyleName)
    Call RemoveTrashP
  Else
    Call SeveralListNumsH(g_strListNumNamePrefix, strListnumName, bLevel, strSymbol, strStyleName)
  End If
Dim blnDirectFormatting As Variant
  If (blnMissing And blnCtrl = False And blnShift = False And blnAlt = False And bIniLevel >= 1 And bIniLevel <= 5) _
  Or (x = "NoKeyPressed" And bIniLevel >= 1 And bIniLevel <= 5) Then
    Call DefineWordVariable(True, wv_DirectFormatting, g_blnDefaultDirectFormatting, blnDirectFormatting)
  Else
    blnDirectFormatting = False
  End If
  With Selection.ParagraphFormat
    If blnUseListnumH1 = False _
    And blnDirectFormatting = True _
    And (.Alignment = wdAlignParagraphLeft Or .Alignment = wdAlignParagraphJustify) Then
      .Alignment = wdAlignParagraphLeft
      .FirstLineIndent = CentimetersToPoints(0)
      .LeftIndent = ActiveDocument.Styles(g_strStyleBT).ParagraphFormat.FirstLineIndent
    End If
  End With
  Call GoToNext
  Call ReopenRefDialog
End Sub
Sub C_Heading0()
  Call FormatHeading(0)
End Sub
Sub C_Heading1()
  Call FormatHeading(1)
End Sub
Sub C_Heading2()
  Call FormatHeading(2)
End Sub
Sub C_Heading3()
  Call FormatHeading(3)
End Sub
Sub C_Heading4()
  Call FormatHeading(4)
End Sub
Sub C_Heading5()
  Call FormatHeading(5)
End Sub
Sub C_Heading6()
  Call FormatHeading(6)
End Sub
Private Sub FormatList2(strListStyle)
  Application.ScreenUpdating = False
  If KeyPressed(VK_ESCAPE) Then
    Call ListnumToText
    Exit Sub
  End If
Dim strSymbol As String
Dim bSym As Byte
  Call DefineOptionVariables
Dim bSAL1 As Byte
  Call DefineWordVariable(True, wv_SymbolAfterL1, g_bDefaultSymbolAfterL1, bSAL1)
Dim bSASpL1 As Byte
Dim bSASpL2 As Byte
Dim bSASpL3 As Byte
  Call DefineWordVariable(True, wv_SymbolAfterSpL1, g_bDefaultSymbolAfterSpL1, bSASpL1)
  Call DefineWordVariable(True, wv_SymbolAfterSpL2, g_bDefaultSymbolAfterSpL2, bSASpL2)
  Call DefineWordVariable(True, wv_SymbolAfterSpL3, g_bDefaultSymbolAfterSpL3, bSASpL3)
Dim A(40)
  Call DefineMatrixL(A)
Dim i As Integer
Dim j As Integer
  Select Case strListStyle
    Case g_strListStyleA
      i = 1
    Case g_strListStyleA2
      i = 37
    Case g_strListStyleMain
      i = 17
    Case g_strListStyleAltMain
      i = 21
    Case g_strListStyleT
      i = 13
    Case g_strListStyleX
      i = 5
    Case g_strListStyleAltX
      i = 9
    Case g_strListStyleN
      i = 25
    Case g_strListStyleOne
      i = 29
    Case g_strListStyleBullet
      i = 33
  End Select
Dim blnSpecial As Boolean
  blnSpecial = False
Dim blnKeepWithNext As Boolean
  blnKeepWithNext = False
Dim blnSeverelParagraphsSelected As Boolean
  If Selection.Paragraphs.Count > 1 Then
    blnSeverelParagraphsSelected = True
  Else
    blnSeverelParagraphsSelected = False
  End If
  If KeyPressed(VK_SHIFT) = False And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
    j = 1
    bSym = bSAL1
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
    blnKeepWithNext = True
    j = 1
    bSym = bSAL1
  ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
    If strListStyle = g_strListStyleA2 Then
      j = 1
      bSym = bSAL1
    Else
      j = 1
      bSym = bSASpL1
      blnSpecial = True
    End If
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
    If strListStyle = g_strListStyleA2 Then
      blnKeepWithNext = True
      j = 1
      bSym = bSAL1
    Else
      j = 1
      bSym = bSASpL2
      blnSpecial = True
    End If
  ElseIf KeyPressed(VK_MENU) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_CONTROL) = False Then
    j = 1
    bSym = bSASpL3
    blnSpecial = True
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_MENU) And KeyPressed(VK_SHIFT) = False Then
    j = 1
    bSym = bSASpL3
    blnSpecial = True
  End If
  Select Case bSym
    Case 0
      strSymbol = ""
    Case 1
      strSymbol = " "
    Case 2
      strSymbol = vbTab
    Case 3
      strSymbol = VBA.Chr(11)
  End Select
  Call SeveralListNumsL(g_strListNumNamePrefix, A, i, j, strSymbol, blnSpecial, blnKeepWithNext, blnSeverelParagraphsSelected)
  Call GoToNext
  Call ReopenRefDialog
End Sub
Sub C_List_A()
  Call DefineListStyles
  If KeyPressed(VK_SHIFT) Then
    Call FormatList2(g_strListStyleA2)
  Else
    Call FormatList2(g_strListStyleA)
  End If
End Sub
Sub C_List_Dash()
Dim varAlt
  Call MemoryAlt(True, varAlt)
  Call DefineListStyles
  If varAlt = "NoAlt" Then
    Call FormatList2(g_strListStyleX)
  ElseIf varAlt = "Alt" Then
    Call FormatList2(g_strListStyleAltX)
  End If
End Sub
Sub C_List_Dot()
  Call DefineListStyles
  Call FormatList2(g_strListStyleT)
End Sub
Sub C_List_Hyph()
Dim varAlt
  Call MemoryAlt(True, varAlt)
Dim blnUseListnumL1 As Variant
  Call DefineOptionVariables
  Call DefineWordVariable(True, wv_UseListnumL1, g_blnDefaultUseListnumL1, blnUseListnumL1)
  Call DefineListStyles
  If blnUseListnumL1 = False Then
    Call C_List_Bullet
  Else
    If varAlt = "NoAlt" Then
      Call FormatList2(g_strListStyleMain)
    ElseIf varAlt = "Alt" Then
      Call FormatList2(g_strListStyleAltMain)
    End If
  End If
End Sub
Sub C_List_NoDot()
  Call DefineListStyles
  Call FormatList2(g_strListStyleN)
End Sub
Sub C_List_One()
  Call DefineListStyles
  Call FormatList2(g_strListStyleOne)
End Sub
Sub C_List_Bullet()
  If KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
    Call DefineStylesL
    Call ApplyBwtStyle(g_strStyleL4Bullet7)
    Call SeveralListNumsH("", "", 0, "", "")
  Else
    Call DefineListStyles
    Call FormatList2(g_strListStyleBullet)
  End If
End Sub
Sub C_List_Table()
  MsgBox "Эта кнопка для красоты тут висит"
End Sub
Sub ApplyBwtStyle(s, Optional blnKeepWithNext)
  On Error Resume Next
  Selection.Style = ActiveDocument.Styles(s)
  If Err.Number <> 0 Then
    MsgBox "Отсутствует стиль """ & s & """"
  End If
  On Error GoTo 0
  If Not IsMissing(blnKeepWithNext) Then
    Selection.ParagraphFormat.KeepWithNext = blnKeepWithNext
  End If
End Sub
Sub ApplyIfExistStyle(s)
  On Error Resume Next
  Selection.Style = ActiveDocument.Styles(s)
  On Error GoTo 0
End Sub
Sub C_Char(Optional x As Variant)
Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
Dim strStyleBase
Dim oStyle As Style
  Call DefineStylesP
  If (blnMissing And blnEsc) _
  Or x = "Esc" Then
    On Error Resume Next
    Selection.ClearCharacterStyle
    On Error GoTo 0
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
  Or x = "Ctrl" Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strCharacterStyle2)
    If Err.Number <> 0 Then
      MsgBox "Создайте стиль знака """ & g_strCharacterStyle2 & """ самостоятельно, и вы сможете применять его!"
    End If
  ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
  Or x = "Shift" Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strCharacterStyle3)
    If Err.Number <> 0 Then
      MsgBox "Создайте стиль знака """ & g_strCharacterStyle3 & """ самостоятельно, и вы сможете применять его!"
    End If
  ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
  Or x = "CtrlShift" Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strCharacterStyle4)
    If Err.Number <> 0 Then
      MsgBox "Создайте стиль знака """ & g_strCharacterStyle4 & """ самостоятельно, и вы сможете применять его!"
    End If
  ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt) _
  Or x = "Alt" Then
    Call ApplyBwtStyle(g_strCharacterStyleHideForList)
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt) _
  Or x = "CtrlAlt" Then
    Call ApplyBwtStyle(g_strCharacterStyleHideForRef)
  ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt = False) _
  Or x = "NoKeyPressed" Then
    Call ApplyBwtStyle(g_strCharacterStyle1)
  End If
End Sub
Sub C_Table_L()
  Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    With Selection.ParagraphFormat
      .LeftIndent = CentimetersToPoints(0)
      .RightIndent = CentimetersToPoints(0)
      .Alignment = wdAlignParagraphLeft
      If KeyPressed(VK_CONTROL) Then
        .KeepWithNext = True
      Else
        .KeepWithNext = False
      End If
      .FirstLineIndent = CentimetersToPoints(0)
      .TabStops.ClearAll
    End With
  Else
    Call DefineStylesP
    If KeyPressed(VK_MENU) Then
      Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleT2L)
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT3L)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT4L)
    Else
      Call ApplyBwtStyle(g_strStyleT1L)
    End If
  End If
  Call ReadApplyMemoryFont
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_Table_C()
  Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    With Selection.ParagraphFormat
      .LeftIndent = CentimetersToPoints(0)
      .RightIndent = CentimetersToPoints(0)
      .Alignment = wdAlignParagraphCenter
      If KeyPressed(VK_CONTROL) Then
        .KeepWithNext = True
      Else
        .KeepWithNext = False
      End If
      .FirstLineIndent = CentimetersToPoints(0)
      .TabStops.ClearAll
    End With
  Else
    Call DefineStylesP
    If KeyPressed(VK_MENU) Then
      Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleT2C)
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT3C)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT4C)
    Else
      Call ApplyBwtStyle(g_strStyleT1C)
    End If
  End If
  Call ReadApplyMemoryFont
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_Table_R()
  Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    With Selection.ParagraphFormat
      .LeftIndent = CentimetersToPoints(0)
      .RightIndent = CentimetersToPoints(0)
      .Alignment = wdAlignParagraphRight
      If KeyPressed(VK_CONTROL) Then
        .KeepWithNext = True
      Else
        .KeepWithNext = False
      End If
      .FirstLineIndent = CentimetersToPoints(0)
      .TabStops.ClearAll
    End With
  Else
    Call DefineStylesP
    If KeyPressed(VK_MENU) Then
      Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleT2R)
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT3R)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT4R)
    Else
      Call ApplyBwtStyle(g_strStyleT1R)
    End If
  End If
  Call ReadApplyMemoryFont
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_Table_W()
  Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    With Selection.ParagraphFormat
      .LeftIndent = CentimetersToPoints(0)
      .RightIndent = CentimetersToPoints(0)
      .Alignment = wdAlignParagraphJustify
      If KeyPressed(VK_CONTROL) Then
        .KeepWithNext = True
      Else
        .KeepWithNext = False
      End If
      .FirstLineIndent = CentimetersToPoints(0)
      .TabStops.ClearAll
      .TabStops.Add _
        Position:=CentimetersToPoints(1.25), _
        Alignment:=wdLeft, _
        Leader:=wdTabLeaderSpaces 'позиция табуляции, надо делать равной отступу первой строки основного текста
    End With
  Else
    Call DefineStylesP
    If KeyPressed(VK_MENU) Then
      Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleT2W)
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT3W)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT4W)
    Else
      Call ApplyBwtStyle(g_strStyleT1W)
    End If
  End If
  Call ReadApplyMemoryFont
  Call RemoveTrashP
  Call ProcessNote
  Call GoToNext
End Sub
Sub C_Table_I()
  Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    With Selection.ParagraphFormat
      .LeftIndent = CentimetersToPoints(0)
      .RightIndent = CentimetersToPoints(0)
      .Alignment = wdAlignParagraphJustify
      If KeyPressed(VK_CONTROL) Then
        .KeepWithNext = True
      Else
        .KeepWithNext = False
      End If
      .FirstLineIndent = CentimetersToPoints(1.25)
      .TabStops.ClearAll
      .TabStops.Add _
        Position:=CentimetersToPoints(2.1), _
        Alignment:=wdLeft, _
        Leader:=wdTabLeaderSpaces 'позиция табуляции, рекомендуется 2 см для шрифта 12 пт или 2.1 для 14 пт.
    End With
  Else
    Call DefineStylesP
    If KeyPressed(VK_MENU) Then
      Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
      Selection.ParagraphFormat.FirstLineIndent = CentimetersToPoints(1.25)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleT2I)
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT3I)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleT4I)
    Else
      Call ApplyBwtStyle(g_strStyleT1I)
    End If
  End If
  Call ReadApplyMemoryFont
  Call RemoveTrashP
  Call ProcessNote
  Call GoToNext
End Sub
Sub ProcessNote(Optional blnDirectFormat As Boolean)
  If Selection.StoryType <> wdMainTextStory Then
    Exit Sub
  End If
  Call DefineStylesP
  Dim sNote As String
  sNote = "Примечани"
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngR As Range
  Dim parP As Paragraph
  For Each parP In rngI.Paragraphs
    Set rngR = parP.Range
    If rngR.Text Like sNote & "*" Then
      If Not Selection.Information(wdWithInTable) Then
        rngR.Select
        If rngR.Text Like sNote & "я" & "*" Then
          If blnDirectFormat Then
            parP.KeepWithNext = True
          Else
            Call ApplyIfExistStyle(g_strStyleT2I)
          End If
        End If
      End If
      Dim nFontSize As Single
      nFontSize = Selection.Range.Font.Size
      Dim blnPlusOne As Boolean
      If rngR.Text Like sNote & "е" & "*" _
      Or rngR.Text Like sNote & "я" & "*" Then
        ActiveDocument.Range(rngR.Start, rngR.Start + Len(sNote) + 1).Select
        blnPlusOne = True
      Else
        ActiveDocument.Range(rngR.Start, rngR.Start + Len(sNote)).Select
        blnPlusOne = False
      End If
      Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
      On Error Resume Next
        Debug.Print ActiveDocument.Styles(g_strCharacterStyleNote).Font.Spacing
        If Err.Number > 0 Then
          rngI.Select
          Exit Sub
        End If
      On Error GoTo 0
      If ActiveDocument.Styles(g_strCharacterStyleNote).Font.Spacing > 0 Then
        ActiveDocument.Range(rngR.Start, rngR.Start + Len(sNote)).Select
      Else
      End If
      Call ApplyIfExistStyle(g_strCharacterStyleNote)
      If blnPlusOne Then
        ActiveDocument.Range(rngR.Start, rngR.Start + Len(sNote) + 1).Select
      End If
      If Selection.Range.Font.Size <> nFontSize Then
        Selection.Font.Size = nFontSize
      End If
    End If
  Next parP
  rngI.Select
End Sub
Sub ProcessNoteExample(Optional blnDirectFormat As Boolean, Optional blnKeepWithNext As Boolean)
  If Selection.StoryType <> wdMainTextStory Then
    Exit Sub
  End If
  Call DefineStylesP
  Dim nStyleNoteSpacing As Single
  Dim nStyleExampleSpacing As Single
  Dim blnStyleExampleBold As Boolean
  On Error Resume Next
  nStyleNoteSpacing = ActiveDocument.Styles(g_strCharacterStyleNote).Font.Spacing
  nStyleExampleSpacing = ActiveDocument.Styles(g_strCharacterStyleExample).Font.Spacing
  blnStyleExampleBold = ActiveDocument.Styles(g_strCharacterStyleExample).Font.Bold
  On Error GoTo 0
  Dim s As String
  Dim rngI As Range
  Set rngI = Selection.Range
  Dim rngR As Range
  Dim parP As Paragraph
  Dim nFontSize As Single
  Dim blnPlural As Boolean
  For Each parP In rngI.Paragraphs
    Set rngR = parP.Range
    If rngR.Text Like "Примечани*" Then
      If Not Selection.Information(wdWithInTable) Then
        rngR.Select
        If rngR.Text Like "Примечания*" Then
          If blnDirectFormat Then
            parP.KeepWithNext = True
          Else
            Call ApplyIfExistStyle(g_strStyleNote2)
          End If
        End If
      End If
      nFontSize = Selection.Range.Font.Size
      If rngR.Text Like "Примечание*" _
      Or rngR.Text Like "Примечания*" Then
        ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примечание")).Select
        Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
      End If
      If nStyleNoteSpacing > 0 Then
        ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примечани")).Select
      End If
      Call ApplyIfExistStyle(g_strCharacterStyleNote)
      If nStyleNoteSpacing > 0 Then
        ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примечание")).Select
      End If
      If Selection.Range.Font.Size <> nFontSize Then
        Selection.Font.Size = nFontSize
      End If
    ElseIf rngR.Text Like "Пример*" Then
      If Not Selection.Information(wdWithInTable) Then
        rngR.Select
        If rngR.Text Like "Примеры*" Then
          If blnDirectFormat Then
            Call ApplyIfExistStyle(g_strStyleExample1)
            parP.KeepWithNext = True
          Else
            Call ApplyIfExistStyle(g_strStyleExample2)
          End If
        Else
          If blnDirectFormat Then
            Call ApplyIfExistStyle(g_strStyleExample1)
            If blnKeepWithNext Then
              parP.KeepWithNext = True
            End If
          Else
            If blnKeepWithNext Then
              Call ApplyIfExistStyle(g_strStyleExample2)
            Else
              Call ApplyIfExistStyle(g_strStyleExample1)
            End If
          End If
        End If
      End If
      nFontSize = Selection.Range.Font.Size
      If rngR.Text Like "Примеры*" Then
        ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примеры")).Select
        blnPlural = True
      Else
        ActiveDocument.Range(rngR.Start, rngR.Start + Len("Пример")).Select
        blnPlural = False
      End If
      Selection.Style = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
      If nStyleExampleSpacing > 0 Then
        If blnPlural Then
          ActiveDocument.Range(rngR.Start, rngR.Start + Len("Пример")).Select
        Else
          ActiveDocument.Range(rngR.Start, rngR.Start + Len("Приме")).Select
        End If
      End If
      If blnStyleExampleBold Then
        If Selection.Font.Bold = False Then
          Call ApplyIfExistStyle(g_strCharacterStyleExample)
        End If
      ElseIf nStyleExampleSpacing > 0 Then
        Call ApplyIfExistStyle(g_strCharacterStyleExample)
      Else
      End If
      If nStyleExampleSpacing > 0 Then
        If blnPlural Then
          ActiveDocument.Range(rngR.Start, rngR.Start + Len("Примеры")).Select
        Else
          ActiveDocument.Range(rngR.Start, rngR.Start + Len("Пример")).Select
        End If
      End If
      If Selection.Range.Font.Size <> nFontSize Then
        Selection.Font.Size = nFontSize
      End If
    End If
  Next parP
  rngI.Select
End Sub
Sub ApplyFontSizeOfStyle(sStyle As String)
  Dim iFontSize As Integer
  iFontSize = ActiveDocument.Styles(sStyle).Font.Size
  Dim Par As Paragraph
  For Each Par In Selection.Paragraphs
    Par.Range.Font.Size = iFontSize
  Next Par
End Sub
Sub C_NoteExample(Optional x As Variant)
  Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
  Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
  Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
  Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
  Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
  Call DefineStylesP
  Dim blnDirectFormat As Boolean
  With ActiveDocument.Styles(g_strStyleNote1).ParagraphFormat
    If .SpaceBefore > 0 And .SpaceAfter > 0 Then
      blnDirectFormat = True
    Else
      blnDirectFormat = False
    End If
  End With
  Dim blnKeepWithNext As Boolean
  Dim parP As Paragraph
  If (blnMissing And blnEsc) _
  Or x = "Esc" Then 'И зачем это?
    Call SeveralListNumsH("", "", 0, "", "")
    Call ApplyBwtStyle(g_strStyleNote1)
    Call ApplyFontSizeOfStyle(g_strStyleNote1)
    Call ReopenRefDialog
  ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt = False) _
  Or x = "NoKeyPressed" Then
    Call ListnumToText
    Call ApplyBwtStyle(g_strStyleNote1)
    Call ApplyFontSizeOfStyle(g_strStyleNote1)
    Call RemoveTrashP
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
  Or x = "Ctrl" Then
    blnKeepWithNext = True
    Call ListnumToText
    If blnDirectFormat Then
      Call ApplyBwtStyle(g_strStyleNote1)
      Call ApplyFontSizeOfStyle(g_strStyleNote1)
      For Each parP In Selection.Paragraphs
        parP.KeepWithNext = True
      Next
    Else
      Call ApplyBwtStyle(g_strStyleNote2)
      Call ApplyFontSizeOfStyle(g_strStyleNote2)
    End If
    Call RemoveTrashP
  ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
  Or x = "Shift" Then
    Call ListnumToText
    Call ApplyBwtStyle(g_strStyleExample1)
    Call ApplyFontSizeOfStyle(g_strStyleExample1)
    Call RemoveTrashP
  ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
  Or x = "CtrlShift" Then
    blnKeepWithNext = True
    Call ListnumToText
    If blnDirectFormat Then
      Call ApplyBwtStyle(g_strStyleExample1)
      Call ApplyFontSizeOfStyle(g_strStyleExample1)
      For Each parP In Selection.Paragraphs
        parP.KeepWithNext = True
      Next
    Else
      Call ApplyBwtStyle(g_strStyleExample2)
      Call ApplyFontSizeOfStyle(g_strStyleExample2)
    End If
    Call RemoveTrashP
  End If
  Call ProcessNoteExample(blnDirectFormat, blnKeepWithNext)
  Call GoToNext
End Sub
Sub C_StyleFootnoteText()
  Call ApplyBwtStyle(ActiveDocument.Styles(wdStyleFootnoteText).NameLocal)
End Sub
Sub C_Note(Optional x As Variant)
Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
  Call DefineStylesP
  If (blnMissing And blnEsc) _
  Or x = "Esc" Then
    Call SeveralListNumsH("", "", 0, "", "")
    Call ApplyBwtStyle(g_strStyleNote1)
    Call ReopenRefDialog
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
  Or x = "Ctrl" Then
    Call ListnumToText
    Call ApplyBwtStyle(g_strStyleNote2)
    Call RemoveTrashP
  ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt = False) _
  Or x = "NoKeyPressed" Then
    Call ListnumToText
    Call ApplyBwtStyle(g_strStyleNote1)
    Call RemoveTrashP
  End If
  Call GoToNext
End Sub
Sub C_Example()
  Call DefineStylesP
  If KeyPressed(VK_ESCAPE) Then
    Call SeveralListNumsH("", "", 0, "", "")
    Call ApplyBwtStyle(g_strStyleExample1)
    Call ReopenRefDialog
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
    Call ListnumToText
    Call ApplyBwtStyle(g_strStyleExample2)
    Call RemoveTrashP
  Else
    Call ListnumToText
    Call ApplyBwtStyle(g_strStyleExample1)
    Call RemoveTrashP
  End If
  Call GoToNext
End Sub
Sub C_BodyText()
  Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    With Selection.ParagraphFormat
      .LeftIndent = CentimetersToPoints(0)
      .RightIndent = CentimetersToPoints(0)
      .Alignment = wdAlignParagraphJustify
      If KeyPressed(VK_CONTROL) Then
        .KeepWithNext = True
      Else
        .KeepWithNext = False
      End If
      .FirstLineIndent = CentimetersToPoints(1.25)
      .TabStops.ClearAll
      .TabStops.Add _
        Position:=CentimetersToPoints(2.1), _
        Alignment:=wdLeft, _
        Leader:=wdTabLeaderSpaces 'позиция табуляции, рекомендуется 2 см для шрифта 12 пт или 2.1 для 14 пт.
    End With
  Else
    Call DefineStylesP
    If KeyPressed(VK_ESCAPE) Then
      Call SeveralListNumsH("", "", 0, "", "")
      Call ApplyBwtStyle(g_strStyleBT)
      Call ReopenRefDialog
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleBT2)
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleBT3)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleBT4)
    ElseIf KeyPressed(VK_CONTROL) = False And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = True Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleBT5)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = True Then
      On Error Resume Next
      Selection.Style = ActiveDocument.Styles(g_strStyleBT6)
    Else
      Call ApplyBwtStyle(g_strStyleBT)
    End If
  End If
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_BT_NoInd()
  Dim varApplyLevel
  Call MemoryApplyLevel(True, varApplyLevel)
  If varApplyLevel = "Apply" Then
    With Selection.ParagraphFormat
      .LeftIndent = CentimetersToPoints(0)
      .RightIndent = CentimetersToPoints(0)
      .Alignment = wdAlignParagraphJustify
      If KeyPressed(VK_CONTROL) Then
        .KeepWithNext = True
      Else
        .KeepWithNext = False
      End If
      .FirstLineIndent = CentimetersToPoints(0)
      .TabStops.ClearAll
      .TabStops.Add _
        Position:=CentimetersToPoints(1.25), _
        Alignment:=wdLeft, _
        Leader:=wdTabLeaderSpaces 'позиция табуляции, надо делать равной отступу первой строки основного текста
    End With
  Else
    Call DefineStylesP
    If KeyPressed(VK_ESCAPE) Then
      Call SeveralListNumsH("", "", 0, "", "")
      Call ApplyBwtStyle(g_strStyleBT_NoInd)
      Call ReopenRefDialog
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleBT_NoInd2)
    ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleBT_NoInd3)
    ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
      Call ApplyBwtStyle(g_strStyleBT_NoInd4)
    Else
      Call ApplyBwtStyle(g_strStyleBT_NoInd)
    End If
  End If
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_StyleAfterT()
Dim n
Dim sStyle As String
  Call DefineStylesP
  If KeyPressed(VK_MENU) Then
    sStyle = g_strStyleAfterT
  ElseIf KeyPressed(VK_SHIFT) = False And KeyPressed(VK_CONTROL) = True And KeyPressed(VK_MENU) = False Then
    sStyle = g_strStyleAfterTOC
  ElseIf KeyPressed(VK_SHIFT) = True And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
    sStyle = g_strStyleAfterT2
  ElseIf KeyPressed(VK_SHIFT) = True And KeyPressed(VK_CONTROL) = True And KeyPressed(VK_MENU) = False Then
  Else
    sStyle = g_strStyleAfterT1
  End If
  Dim rngR As Range
  Set rngR = Selection.Range
  Select Case Selection.Style
    Case g_strStyleBeforeHeading1, g_strStyleBeforeAppendixHeading1, g_strStyleBeforeHISA1, g_strStyleBeforeAHISA1
    Case Else
      Selection.Paragraphs(1).Range.Select
      Selection.ClearFormatting
      Call ApplyBwtStyle(sStyle)
      rngR.Select
  End Select
  Select Case sStyle
    Case g_strStyleAfterT, g_strStyleAfterTOC
      Selection.Paragraphs(1).Range.Select
      n = ActiveDocument.Range(0, Selection.End).Paragraphs.Count
      On Error Resume Next
      ActiveDocument.Paragraphs(n + 1).Range.Select
      If Err.Number <> 0 Then Exit Sub
      With Selection.ParagraphFormat
        If .SpaceBefore <> 0 Then .SpaceBefore = 0
        If .SpaceBeforeAuto = True Then .SpaceBeforeAuto = False
        If .PageBreakBefore = True Then .PageBreakBefore = False
      End With
      ActiveDocument.Paragraphs(n).Range.Select
  End Select
  Call GoToNext
End Sub
Sub C_StyleBeforeT()
  Dim n
  Dim sStyle As String
  Call DefineStylesP
  If KeyPressed(VK_SHIFT) = True And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
    sStyle = g_strStyleBeforeT2
  Else
    sStyle = g_strStyleBeforeT1
  End If
  Dim rngR As Range
  Set rngR = Selection.Range
  Dim lngStart As Long
  lngStart = rngR.Start
  If rngR.Paragraphs.Count > 1 Then
    With rngR.Find
      .Text = "^w^p"
      .Replacement.Text = "^p"
      .Execute Replace:=wdReplaceAll
    End With
    Dim Par As Paragraph
    For Each Par In rngR.Paragraphs
      If Par.Range.End - Par.Range.Start = 1 Then
        Par.Range.Select
        If Selection.Information(wdWithInTable) = False Then
          Selection.ClearFormatting
          Call ApplyBwtStyle(g_strStyleBeforeT1)
        End If
      End If
    Next Par
    ActiveDocument.Range(lngStart, rngR.End).Select
    Exit Sub
  End If
  Select Case Selection.Style
    Case g_strStyleBeforeHeading1, g_strStyleBeforeAppendixHeading1, g_strStyleBeforeHISA1, g_strStyleBeforeAHISA1
      Selection.Paragraphs(1).Range.Select
      n = ActiveDocument.Range(0, Selection.End).Paragraphs.Count
      On Error Resume Next
      ActiveDocument.Paragraphs(n + 1).Range.Select
      If Err.Number <> 0 Then Exit Sub
      With Selection.ParagraphFormat
        If .SpaceBefore <> 0 Then .SpaceBefore = 0
        If .SpaceBeforeAuto = True Then .SpaceBeforeAuto = False
        If .PageBreakBefore = True Then .PageBreakBefore = False
      End With
      ActiveDocument.Paragraphs(n).Range.Select
    Case Else
      Selection.Paragraphs(1).Range.Select
      Selection.ClearFormatting
      Call ApplyBwtStyle(sStyle)
      rngR.Select
  End Select
  Call GoToNext
End Sub
Sub C_CaptionTable2(Optional x As Variant)
  Application.ScreenUpdating = False
Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
  Call DefineStylesP
  Dim varAlt
  Call MemoryAlt(True, varAlt)
  Dim sStyleNameT5 As String
  If varAlt = "NoAlt" Then
    sStyleNameT5 = g_strStyleCaptionT5
  ElseIf varAlt = "Alt" Then
    sStyleNameT5 = g_strStyleCaptionT5a
  End If
  If (blnMissing And blnCtrl = False And blnShift = False And blnAlt) _
  Or x = "Alt" Then
    Call ApplyBwtStyle(g_strStyleCaptionT6)
    Selection.Paragraphs(1).Range.Select
    Call ApplyBwtStyle(g_strCharacterStyleHideForList)
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
  Or x = "Ctrl" Then
    Call ApplyBwtStyle(g_strStyleCaptionT6)
  ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
  Or x = "Shift" Then
    Call ApplyBwtStyle(g_strStyleCaptionT7)
  ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
  Or x = "CtrlShift" Then
    Call ApplyBwtStyle(g_strStyleCaptionT8)
  ElseIf blnMissing Or x = "NoKeyPressed" Then
    Call ApplyBwtStyle(sStyleNameT5)
  End If
  Call GoToNext
  Application.ScreenUpdating = True
End Sub
Sub C_StyleBase()
  Call DefineStylesP
  If KeyPressed(VK_ESCAPE) Then
    Call SeveralListNumsH("", "", 0, "", "")
    Call ApplyBwtStyle(g_strStyleBaseBWT)
    Call ReopenRefDialog
  ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False Then
    Call ApplyBwtStyle(g_strStyleBaseBWT)
    Call RemoveTrashP
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False Then
    Selection.ClearFormatting
    Call RemoveTrashP
  Else
    Selection.ClearFormatting
    Call ApplyBwtStyle(g_strStyleBaseBWT)
    Call RemoveTrashP
  End If
  Call GoToNext
End Sub
Sub C_CaptionTable0()
  Dim varAlt
  Call MemoryAlt(True, varAlt)
  Call DefineStylesP
  If varAlt = "NoAlt" Then
    Call ApplyBwtStyle(g_strStyleCaptionT0)
  ElseIf varAlt = "Alt" Then
    Call ApplyBwtStyle(g_strStyleCaptionT0a)
  End If
End Sub
Sub C_Caption_Table(Optional x As Variant)
Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
  Call DefineStylesP
  Dim varAlt
  Call MemoryAlt(True, varAlt)
  Call DefineOptionVariables
  Dim blnOldTables As Variant
  Call DefineWordVariable(True, wv_OldTables, g_blnDefaultOldTables, blnOldTables)
  If blnOldTables = "-1" Then blnOldTables = True
  Dim sStyleNameT1 As String
  If varAlt = "NoAlt" Then
    sStyleNameT1 = g_strStyleCaptionT1
  ElseIf varAlt = "Alt" Then
    sStyleNameT1 = g_strStyleCaptionT1a
  End If
  If (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
  Or x = "Ctrl" Then
    Call ApplyBwtStyle(g_strStyleCaptionT2)
  ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
  Or x = "Shift" Then
    Call ApplyBwtStyle(g_strStyleCaptionT3)
  ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
  Or x = "CtrlShift" Then
    Call ApplyBwtStyle(g_strStyleCaptionT4)
  ElseIf blnMissing _
  Or x = "NoKeyPressed" Then
    Call ApplyBwtStyle(sStyleNameT1)
  End If
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_Fig(Optional x As Variant)
Dim blnMissing As Boolean, blnCtrl As Boolean, blnShift As Boolean
  If IsMissing(x) Then blnMissing = True: x = ""
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
  If KeyPressed(VK_SHIFT) Then blnShift = True
  Call DefineStylesP
  If (blnMissing And blnCtrl And blnShift = False) _
  Or x = "Ctrl" Then
    Call ApplyBwtStyle(g_strStyleF2)
  ElseIf (blnMissing And blnCtrl = False And blnShift) _
  Or x = "Shift" Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strStyleF3)
  ElseIf (blnMissing And blnCtrl And blnShift) _
  Or x = "CtrlShift" Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strStyleF4)
  ElseIf blnMissing _
  Or x = "NoKeyPressed" Then
    Call ApplyBwtStyle(g_strStyleF1)
  End If
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_Caption_Fig(Optional x As Variant)
Dim blnMissing As Boolean, blnCtrl As Boolean, blnShift As Boolean
  If IsMissing(x) Then blnMissing = True: x = ""
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
  If KeyPressed(VK_SHIFT) Then blnShift = True
  Call DefineStylesP
  Dim varAlt
  Call MemoryAlt(True, varAlt)
  Dim sStyleNameF1 As String
  If varAlt = "NoAlt" Then
    sStyleNameF1 = g_strStyleCaptionF1
  ElseIf varAlt = "Alt" Then
    sStyleNameF1 = g_strStyleCaptionF1a
  End If
  If (blnMissing And blnCtrl And blnShift = False) _
  Or x = "Ctrl" Then
    Call ApplyBwtStyle(g_strStyleCaptionF2)
  ElseIf (blnMissing And blnCtrl = False And blnShift) _
  Or x = "Shift" Then
    Call ApplyBwtStyle(g_strStyleCaptionF3)
  ElseIf (blnMissing And blnCtrl And blnShift) _
  Or x = "CtrlShift" Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strStyleCaptionF4)
  ElseIf blnMissing _
  Or x = "NoKeyPressed" Then
    Call ApplyBwtStyle(sStyleNameF1)
  End If
  Call RemoveTrashP
  Call GoToNext
End Sub
Sub C_EqI()
  Call DefineStylesP
  If KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
    Call ApplyBwtStyle(g_strStyleEq2I)
  Else
    Call ApplyBwtStyle(g_strStyleEq1I)
  End If
  Call RemoveTrashPE
  Call TransformParagraphEquations
  Call GoToNext
End Sub
Sub C_EqL()
  Call DefineStylesP
  If KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
    Call ApplyBwtStyle(g_strStyleEq2L)
  ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strStyleEq3L)
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strStyleEq4L)
  Else
    Call ApplyBwtStyle(g_strStyleEq1L)
  End If
  Call RemoveTrashPE
  Call TransformParagraphEquations
  Call GoToNext
End Sub
Sub C_EqC()
  Call DefineStylesP
  If KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) = False And KeyPressed(VK_MENU) = False Then
    Call ApplyBwtStyle(g_strStyleEq2C)
  ElseIf KeyPressed(VK_SHIFT) And KeyPressed(VK_CONTROL) = False And KeyPressed(VK_MENU) = False Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strStyleEq3C)
  ElseIf KeyPressed(VK_CONTROL) And KeyPressed(VK_SHIFT) And KeyPressed(VK_MENU) = False Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles(g_strStyleEq4C)
  Else
    Call ApplyBwtStyle(g_strStyleEq1C)
  End If
  Call RemoveTrashPE
  Call TransformParagraphEquations
  Call GoToNext
End Sub
Sub C_EqR()
  Call DefineStylesP
  Call ApplyBwtStyle(g_strStyleEqR)
  Call RemoveTrashPE
  Call GoToNext
End Sub
Sub C_Grid(Optional x As Variant)
Dim blnMissing As Boolean
  If IsMissing(x) Then
    blnMissing = True
    x = ""
  End If
Dim blnEsc As Boolean
  If KeyPressed(VK_ESCAPE) Then blnEsc = True
Dim blnCtrl As Boolean
  If KeyPressed(VK_CONTROL) Then blnCtrl = True
Dim blnShift As Boolean
  If KeyPressed(VK_SHIFT) Then blnShift = True
Dim blnAlt As Boolean
  If KeyPressed(VK_MENU) Then blnAlt = True
  Call DefineStylesP
Dim strStyle As String
Dim oStyle As Style
  If (blnMissing And blnShift And blnEsc) _
  Or x = "ShiftEsc" Then
    Set oStyle = ActiveDocument.Styles(wdStyleNormalTable)
    strStyle = oStyle.NameLocal
    Call ApplyBwtStyle(strStyle)
  ElseIf (blnMissing And blnCtrl = False And blnEsc) _
  Or x = "Esc" Then
    On Error Resume Next
    Selection.Style = ActiveDocument.Styles("Сетка таблицы")
    Selection.Style = ActiveDocument.Styles("Table Grid")
    On Error GoTo 0
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt) _
  Or x = "CtrlAlt" Then
    Call ApplyBwtStyle(g_strTableStyleEquation)
  ElseIf (blnMissing And blnCtrl = False And blnShift = False And blnAlt) _
  Or x = "Alt" Then
    Call ApplyBwtStyle(g_strTableStyleInvisible)
  ElseIf (blnMissing And blnCtrl And blnShift = False And blnAlt = False) _
  Or x = "Ctrl" Then
    Call ApplyBwtStyle(g_strTableStyle2)
  ElseIf (blnMissing And blnCtrl = False And blnShift And blnAlt = False) _
  Or x = "Shift" Then
    Call ApplyBwtStyle(g_strTableStyle3)
  ElseIf (blnMissing And blnCtrl And blnShift And blnAlt = False) _
  Or x = "CtrlShift" Then
    Call ApplyBwtStyle(g_strTableStyle4)
  ElseIf blnMissing _
  Or x = "NoKeyPressed" Then
    Call ApplyBwtStyle(g_strTableStyle1)
  End If
End Sub
Sub C_ApplyMemoryFont(iFontSize As Integer)
  Call MemoryApplyMemoryFont(False, iFontSize)
  Dim s As String
  Dim oStyle As Style
    Set oStyle = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
    s = oStyle.NameLocal
  If iFontSize = 0 Then
    Selection.Style = ActiveDocument.Styles(s)
  Else
    Selection.Font.Size = iFontSize
  End If
End Sub
Sub ReadApplyMemoryFont()
  Dim iFontSize As Integer
  Call MemoryApplyMemoryFont(True, iFontSize)
  Dim Par As Paragraph
  Dim s As String
  Dim oStyle As Style
    Set oStyle = ActiveDocument.Styles(wdStyleDefaultParagraphFont)
    s = oStyle.NameLocal
  If iFontSize = 0 Then
  Else
    For Each Par In Selection.Paragraphs
      Par.Range.Font.Size = iFontSize
    Next Par
  End If
End Sub
Sub MemoryApplyMemoryFont(blnRead As Boolean, varMultiPageIndex)
  Static V1
  If IsEmpty(V1) Then V1 = 0
  If blnRead Then
    varMultiPageIndex = V1
  Else
    V1 = varMultiPageIndex
  End If
End Sub
Sub C_HNoNumPZ()
  Call DefineStylesP
  Dim varAlt
  Call MemoryAlt(True, varAlt)
  If varAlt = "NoAlt" Then
    Call ApplyBwtStyle(g_strStyleHNoNum7)
  ElseIf varAlt = "Alt" Then
    Call ApplyBwtStyle(g_strStyleHNoNum8)
  End If
End Sub
