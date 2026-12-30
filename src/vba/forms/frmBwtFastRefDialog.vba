Attribute VB_Name = "frmBwtFastRefDialog"
Attribute VB_Base = "0{8876569F-862B-418A-8D82-5B8001BCF99E}{FB74CBB8-4C85-47FD-AF8D-BB02F6671D09}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Назначение — Быстрая вставка перекрёстной ссылки из небольшой формы выбора.
' Вход — Нажатая кнопка, текущее выделение и доступные объекты документа.
' Обработка — Передаёт выбранный тип ссылки процедурам AutoRefNumberingItem, AutoRefFTE или
'   AutoRefLiteratureSeveral. При закрытии запоминает положение формы.
' Выход — При успешном вызове в документ вставляется ссылка выбранного типа.
Option Explicit
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
  Call MemoryFastRefDialogXY(False, Me.Left, Me.Top)
End Sub
Private Sub cmdAutoRefNumberingItem_Click()
  Call AutoRefNumberingItem(False)
End Sub
Private Sub cmdAutoRefFigure_Click()
  Call AutoRefFTE("F")
End Sub
Private Sub cmdAutoRefTable_Click()
  Call AutoRefFTE("T")
End Sub
Private Sub cmdAutoRefEquation_Click()
  Call AutoRefLiteratureSeveral(True)
End Sub
Private Sub cmdAutoRefLiterature_Click()
  Call AutoRefLiteratureSeveral
End Sub
