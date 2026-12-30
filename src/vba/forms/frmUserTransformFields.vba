Attribute VB_Name = "frmUserTransformFields"
Attribute VB_Base = "0{9B206CBE-458A-401F-A96E-B24B93AA8422}{D2AD7B4B-53AC-4869-BC34-DA8974641EDF}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Замена полей Word их текущим текстовым результатом по выбору пользователя.
' Вход — Типы полей, цвет выделения и диапазон Selection.
' Обработка — По длине выделения определяет область обработки и передаёт тип и цвет процедурам
'   разрыва связи полей.
' Выход — Результаты обработанных полей становятся обычным текстом с заданной подсветкой. Исходное
'   выделение восстанавливается.
Private Sub TransformFieldsToHardText(varColor)
  Application.ScreenUpdating = False
  Dim rngInitial As Range
  Set rngInitial = Selection.Range
  Dim blnAny As Boolean
  If rngInitial.Characters.Count < 2 Then
    blnAny = True
  Else
    blnAny = False
  End If
  If Me.optTransformFieldsOnlyRef.Value = True Then
    If blnAny Then
      Call UnlinkFieldsAnywhere(1, varColor)
    Else
      Call UnlinkFieldsMainBody(1, varColor)
    End If
  ElseIf Me.optTransformFieldsCaptionAndRef.Value = True Then
    If blnAny Then
      Call UnlinkFieldsAnywhere(2, varColor)
    Else
      Call UnlinkFieldsMainBody(2, varColor)
    End If
  ElseIf Me.optTransformFieldsListnumAndRef.Value = True Then
    If blnAny Then
      Call UnlinkFieldsAnywhere(3, varColor)
    Else
      Call UnlinkFieldsMainBody(3, varColor)
    End If
  ElseIf Me.optTransformFieldsAll.Value = True Then
    If blnAny Then
      Call UnlinkFieldsAnywhere(4, varColor)
    Else
      Call UnlinkFieldsMainBody(4, varColor)
    End If
  ElseIf Me.optTransformFieldsOnlyEmbed.Value = True Then
    If blnAny Then
      Call UnlinkFieldsAnywhere(5, varColor)
    Else
      Call UnlinkFieldsMainBody(5, varColor)
    End If
  ElseIf Me.optTransformFieldsOnlyDocproperty.Value = True Then
    If blnAny Then
      Call UnlinkFieldsAnywhere(6, varColor)
    Else
      Call UnlinkFieldsMainBody(6, varColor)
    End If
  End If
  Call DeleteHltBookmarks
  rngInitial.Select
  Application.ScreenUpdating = True
  Beep
End Sub
Private Sub cmdNoHighlight_Click()
  Call TransformFieldsToHardText(wdNoHighlight)
End Sub
Private Sub cmdBlack_Click()
  Call TransformFieldsToHardText(wdBlack)
End Sub
Private Sub cmdBlue_Click()
  Call TransformFieldsToHardText(wdBlue)
End Sub
Private Sub cmdBrightGreen_Click()
  Call TransformFieldsToHardText(wdBrightGreen)
End Sub
Private Sub cmdDarkBlue_Click()
  Call TransformFieldsToHardText(wdDarkBlue)
End Sub
Private Sub cmdDarkRed_Click()
  Call TransformFieldsToHardText(wdDarkRed)
End Sub
Private Sub cmdDarkYellow_Click()
  Call TransformFieldsToHardText(wdDarkYellow)
End Sub
Private Sub cmdGray25_Click()
  Call TransformFieldsToHardText(wdGray25)
End Sub
Private Sub cmdGray50_Click()
  Call TransformFieldsToHardText(wdGray50)
End Sub
Private Sub cmdGreen_Click()
  Call TransformFieldsToHardText(wdGreen)
End Sub
Private Sub cmdPink_Click()
  Call TransformFieldsToHardText(wdPink)
End Sub
Private Sub cmdRed_Click()
  Call TransformFieldsToHardText(wdRed)
End Sub
Private Sub cmdTeal_Click()
  Call TransformFieldsToHardText(wdTeal)
End Sub
Private Sub cmdTurquoise_Click()
  Call TransformFieldsToHardText(wdTurquoise)
End Sub
Private Sub cmdViolet_Click()
  Call TransformFieldsToHardText(wdViolet)
End Sub
Private Sub cmdYellow_Click()
  Call TransformFieldsToHardText(wdYellow)
End Sub
