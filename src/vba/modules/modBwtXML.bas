Attribute VB_Name = "modBwtXML"
' Назначение — Управление видимостью групп и состоянием переключателей на ленте.
' Вход — Объекты IRibbonUI и IRibbonControl, режим ширины экрана и состояния переключателей.
' Обработка — Сохраняет ссылку на ленту, по ID вычисляет видимость групп и обрабатывает
'   переключение флажков.
' Выход — Word получает visible или pressed по ссылке и обновляет отображение элементов ленты.
Option Explicit: Option Base 0: Option Compare Binary
Private Const id_CB_1$ = "CB_1"
Private Const id_CB_2$ = "CB_2"
Private Const id_CB_ShowPicturePlaceHolders$ = "CB_ShowPicturePlaceHolders"
Private Const id_TB_1$ = "TB_1"
Private Const id_TB_2$ = "TB_2"
Private Const id_TB_3$ = "TB_3"
Private Const id_TB_4$ = "TB_4"
Private Const id_TB_5$ = "TB_5"
Private Const id_GroupStyle$ = "__GroupStyle"
Private Const id_GroupLink$ = "__GroupLink"
Private Const id_GroupClipboard$ = "__GroupClipboard"
Private Const id_GroupParagraph$ = "__GroupParagraph"
Private Const id_GroupFont$ = "__GroupFont"
Private Const id_GroupEditing$ = "__GroupEditing"
Private Const id_GroupTable$ = "__GroupTable"
Private Const id_GroupMacros$ = "__GroupMacros"
Private Const id_GroupStyles$ = "GroupStyles"
Private MyRibbon As IRibbonUI
Private iScreenWidth As Integer
Private CB1 As Boolean
Private CB2 As Boolean
Private CB_ShowPicturePlaceHolders As Boolean
Private TB1 As Boolean
Private TB2 As Boolean
Private TB3 As Boolean
Private TB4 As Boolean
Private TB5 As Boolean
Sub ControlVisibilityOfGroupsBWT2021(ribbon As IRibbonUI)
    Set MyRibbon = ribbon
    Call GetNumberOfGroups(iScreenWidth)
    CB1 = False
    CB2 = False
    On Error Resume Next
    CB_ShowPicturePlaceHolders = ActiveWindow.View.ShowPicturePlaceHolders
    If Err.Number <> 0 Then
      CB_ShowPicturePlaceHolders = True
    End If
    On Error GoTo 0
    TB1 = False
    TB2 = False
    TB3 = False
    TB4 = False
    TB5 = False
End Sub
Sub group_GetVisible2021(control As IRibbonControl, ByRef visible)
    Select Case iScreenWidth
      Case 0, 1, 2
        Select Case control.ID
            Case id_GroupStyle: visible = CB1 Or (Not CB2)
            Case id_GroupLink: visible = CB1 Or (Not CB2)
            Case id_GroupClipboard: visible = CB2 Or (Not CB1) Or iScreenWidth = 2
            Case id_GroupParagraph: visible = CB2 Or (Not CB1) Or iScreenWidth <> 0
            Case id_GroupFont: visible = CB2 Or (Not CB1) Or iScreenWidth <> 0
            Case id_GroupEditing: visible = CB2 Or (Not CB1)
            Case id_GroupTable: visible = CB2 Or (Not CB1)
            Case id_GroupMacros: visible = CB2 Or (Not CB1)
        End Select
      Case 3
        Select Case control.ID
            Case id_GroupStyle: visible = CB1 Or (Not CB2)
            Case id_GroupLink: visible = CB1 Or (Not CB2)
            Case id_GroupClipboard: visible = CB1
            Case id_GroupParagraph: visible = CB1
            Case id_GroupFont: visible = CB1
            Case id_GroupEditing: visible = False
            Case id_GroupTable: visible = CB2 Or (Not CB1)
            Case id_GroupMacros: visible = CB2 Or (Not CB1)
        End Select
    End Select
End Sub
Sub group_GetVisible2025(control As IRibbonControl, ByRef visible)
  Select Case iScreenWidth
    Case 0, 1, 2
      visible = False
    Case 3
      visible = CB2 Or (Not CB1)
  End Select
End Sub
Sub checkBox_getPressed2021(control As IRibbonControl, ByRef pressed)
    Select Case control.ID
        Case id_CB_1: pressed = CB1
        Case id_CB_2: pressed = CB2
        Case id_CB_ShowPicturePlaceHolders: pressed = CB_ShowPicturePlaceHolders
        Case id_TB_1: pressed = TB1
        Case id_TB_2: pressed = TB2
        Case id_TB_3: pressed = TB3
        Case id_TB_4: pressed = TB4
        Case id_TB_5: pressed = TB5
    End Select
End Sub
Sub checkBox_onAction2021(control As IRibbonControl, pressed As Boolean)
    Select Case control.ID
        Case id_CB_1
            Call GetNumberOfGroups(iScreenWidth)
            CB1 = pressed
            CB2 = False
        Case id_CB_2
            Call GetNumberOfGroups(iScreenWidth)
            CB1 = False
            CB2 = pressed
        Case id_CB_ShowPicturePlaceHolders
          On Error Resume Next
          If CB_ShowPicturePlaceHolders = True _
          And ActiveWindow.View.ShowPicturePlaceHolders = False Then
            ActiveWindow.View.ShowPicturePlaceHolders = True
          Else
            CB_ShowPicturePlaceHolders = pressed
            If pressed Then
              ActiveWindow.View.ShowPicturePlaceHolders = True
            Else
              ActiveWindow.View.ShowPicturePlaceHolders = False
            End If
          End If
          On Error GoTo 0
        Case id_TB_1
          If pressed Then
            Call MemoryHAH(False, "AH")
            TB1 = True
          Else
            Call MemoryHAH(False, "H")
            TB1 = False
          End If
        Case id_TB_2
          If pressed Then
            Call MemoryRemoveTrash(False, "Remove")
            TB2 = True
          Else
            Call MemoryRemoveTrash(False, "DontRemove")
            TB2 = False
          End If
        Case id_TB_3
          If pressed Then
            Call MemoryGoToNext(False, "Go")
            TB3 = True
          Else
            Call MemoryGoToNext(False, "DontGo")
            TB3 = False
          End If
        Case id_TB_4
          If pressed Then
            If fncFunctions = True Then
              Call MemoryAlt(False, "Alt")
            Else
              Call MemoryAlt(False, "NoAlt")
              MsgBox "Чтобы сделать доступным режим ""Альтернативная нумерация"", нажмите кнопку ""Включить все функциии ГСТ"" на вкладке ""Разработчик"" в настройках ГСТ"
            End If
            TB4 = True
          Else
            Call MemoryAlt(False, "NoAlt")
            TB4 = False
          End If
        Case id_TB_5
          If pressed Then
            Call MemoryApplyLevel(False, "Apply")
            TB5 = True
          Else
            Call MemoryApplyLevel(False, "DontApply")
            TB5 = False
          End If
        Case Else: Exit Sub
    End Select
    On Error Resume Next
    MyRibbon.InvalidateControl id_CB_1
    MyRibbon.InvalidateControl id_CB_2
    MyRibbon.InvalidateControl id_CB_ShowPicturePlaceHolders
    MyRibbon.InvalidateControl id_TB_1
    MyRibbon.InvalidateControl id_TB_2
    MyRibbon.InvalidateControl id_TB_3
    MyRibbon.InvalidateControl id_TB_4
    MyRibbon.InvalidateControl id_TB_5
    MyRibbon.InvalidateControl id_GroupStyle
    MyRibbon.InvalidateControl id_GroupLink
    MyRibbon.InvalidateControl id_GroupClipboard
    MyRibbon.InvalidateControl id_GroupParagraph
    MyRibbon.InvalidateControl id_GroupFont
    MyRibbon.InvalidateControl id_GroupEditing
    MyRibbon.InvalidateControl id_GroupTable
    MyRibbon.InvalidateControl id_GroupMacros
    MyRibbon.Invalidate
    On Error GoTo 0
End Sub
