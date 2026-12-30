Attribute VB_Name = "frmTextProcessingSubForm"
Attribute VB_Base = "0{628881A2-6C95-4D30-8D36-1D7D663188CF}{C5A3B079-77D0-4104-B65C-55B66A439F25}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Подготовка поискового выражения для основного диалога обработки текста.
' Вход — Кнопка вспомогательной формы и, для ряда кнопок, состояние клавиши Ctrl.
' Обработка — Подставляет в поле txtAbb выражение для сокращения, ссылки или ошибки поля и при
'   необходимости включает поиск по шаблону.
' Выход — В форме frmTextProcessingDialog подготовлены параметры следующего поиска.
Private Sub cmdInNo1_Click()
  If KeyPressed(VK_CONTROL) Then
    frmTextProcessingDialog.txtAbb.Text = "[Вв][^s ][0-9]"
    frmTextProcessingDialog.chkMatchWildcards = True
  Else
    frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " в # " & VBA.ChrW(9496)
  End If
End Sub
Private Sub cmdInNoA_Click()
  If KeyPressed(VK_CONTROL) Then
    frmTextProcessingDialog.txtAbb.Text = "[Вв][^s ][A-ZА-Я].[0-9]"
    frmTextProcessingDialog.chkMatchWildcards = True
  Else
    frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " в А.# " & VBA.ChrW(9496)
  End If
End Sub
Private Sub cmdSeeNo1_Click()
  If KeyPressed(VK_CONTROL) Then
    frmTextProcessingDialog.txtAbb.Text = "[Сс]м.[^s ][0-9]"
    frmTextProcessingDialog.chkMatchWildcards = True
  Else
    frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " см. # " & VBA.ChrW(9496)
  End If
End Sub
Private Sub cmdSeeNoA_Click()
  If KeyPressed(VK_CONTROL) Then
    frmTextProcessingDialog.txtAbb.Text = "[Сс]м.[^s ][A-ZА-Я].[0-9]"
    frmTextProcessingDialog.chkMatchWildcards = True
  Else
    frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " см. А.# " & VBA.ChrW(9496)
  End If
End Sub
Private Sub lbFindAbb_Click()
  If KeyPressed(VK_CONTROL) Then
    frmTextProcessingDialog.txtAbb.Text = "[A-ZА-ЯЁ][A-ZА-ЯЁ]"
    frmTextProcessingDialog.chkMatchWildcards = True
  Else
    frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " АБ " & VBA.ChrW(9496)
  End If
End Sub
Private Sub lbFindFieldError_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Поле " & fncGetErrorWord & " " & VBA.ChrW(9496)
End Sub
Private Sub lbFindHideText_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Скрытый текст " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef0_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка 0 " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef1_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на раздел " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef2_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на подраздел " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef7_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на пункт типа а) " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRef8_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на пункт типа 1) " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRefA_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на приложение " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRefA2_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на раздел приложения " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRefAnyHAH_Click()
  frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Ссылка на любой заголовок/абзац " & VBA.ChrW(9496)
End Sub
Private Sub lbFindRuText_Click()
  If KeyPressed(VK_CONTROL) Then
    frmTextProcessingDialog.txtAbb.Text = "[А-ЯЁа-яё]"
    frmTextProcessingDialog.chkMatchWildcards = True
  Else
    frmTextProcessingDialog.txtAbb.Text = VBA.ChrW(9492) & " Русская буква " & VBA.ChrW(9496)
  End If
End Sub
