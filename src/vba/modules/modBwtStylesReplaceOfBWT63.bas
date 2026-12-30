Attribute VB_Name = "modBwtStylesReplaceOfBWT63"
' Назначение — Перевод документов со старыми стилями BWT 6.x на стили версии 7.
' Вход — Документ со старыми именами стилей и альтернативными оглавлениями.
' Обработка — Сопоставляет и заменяет прежние стили, удаляет устаревшие определения и исправляет
'   альтернативное оглавление.
' Выход — Документ использует новые имена и определения стилей в обработанных элементах.
Option Explicit
Option Private Module
Public Sub ReplaceStylesOfBWT63(s As String)
On Error Resume Next
Dim blnP As Boolean
  If ActiveWindow.View.ShowFieldCodes = False Then
    blnP = False
    ActiveWindow.View.ShowFieldCodes = True
  Else
    blnP = True
  End If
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
  Selection.HomeKey Unit:=wdStory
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
  frmBwtOptionDialog.lblStatusReplace.Caption = "0 %"
  frmBwtOptionDialog.Repaint
  If s = "первый раз" Then
    Call ReplaceParagraphStylesInDocument(oStyleH4.NameLocal, g_strStyleHeading4)
    Call ReplaceParagraphStylesInDocument(oStyleH5.NameLocal, g_strStyleHeading5)
    Call ReplaceParagraphStylesInDocument(oStyleH8.NameLocal, g_strStyleAppendixHeading3)
    Call ReplaceParagraphStylesInDocument(oStyleH9.NameLocal, g_strStyleAppendixHeading4)
  End If
  frmBwtOptionDialog.lblStatusReplace.Caption = "5 %"
  frmBwtOptionDialog.Repaint
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_1", g_strStyleHISA1)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_2", g_strStyleHISA2)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_3", g_strStyleHISA3)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_4", g_strStyleHISA4)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_5", g_strStyleHISA5)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_6", g_strStyleAHISA1)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_7", g_strStyleAHISA2)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_8", g_strStyleAHISA3)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_9", g_strStyleAHISA4)
  Call ReplaceParagraphStylesInDocument("bwt_H_ALT_10", g_strStyleAHISA5)
  Call ReplaceParagraphStylesInDocument("bwt_HNoNum5", g_strStyleHNoNum5)
  Call ReplaceParagraphStylesInDocument("bwt_HNoNum6", g_strStyleHNoNum6)
  frmBwtOptionDialog.lblStatusReplace.Caption = "15 %"
  frmBwtOptionDialog.Repaint
  Call ReplaceParagraphStylesInDocument("bwt_L1_A_7", g_strStyleL1A7)
  Call ReplaceParagraphStylesInDocument("bwt_L1_A_8", g_strStyleL1A8)
  Call ReplaceParagraphStylesInDocument("bwt_L1_A_9", g_strStyleL1A9)
  Call ReplaceParagraphStylesInDocument("bwt_L1_X_7", g_strStyleL1X7)
  Call ReplaceParagraphStylesInDocument("bwt_L1_X_8", g_strStyleL1X8)
  Call ReplaceParagraphStylesInDocument("bwt_L1_X_9", g_strStyleL1X9)
  Call ReplaceParagraphStylesInDocument("bwt_L1_T_7", g_strStyleL1T7)
  Call ReplaceParagraphStylesInDocument("bwt_L1_T_8", g_strStyleL1T8)
  Call ReplaceParagraphStylesInDocument("bwt_L1_T_9", g_strStyleL1T9)
  Call ReplaceParagraphStylesInDocument("bwt_L1_Main_7", g_strStyleL1Main7)
  Call ReplaceParagraphStylesInDocument("bwt_L1_Main_8", g_strStyleL1Main8)
  Call ReplaceParagraphStylesInDocument("bwt_L1_Main_9", g_strStyleL1Main9)
  Call ReplaceParagraphStylesInDocument("bwt_L1_N_7", g_strStyleL1N7)
  Call ReplaceParagraphStylesInDocument("bwt_L1_N_8", g_strStyleL1N8)
  Call ReplaceParagraphStylesInDocument("bwt_L1_N_9", g_strStyleL1N9)
  Call ReplaceParagraphStylesInDocument("bwt_L1_One_7", g_strStyleL1One7)
  Call ReplaceParagraphStylesInDocument("bwt_L1_One_8", g_strStyleL1One8)
  Call ReplaceParagraphStylesInDocument("bwt_L1_One_9", g_strStyleL1One9)
  Call ReplaceParagraphStylesInDocument("bwt_L1_Bullet_7", g_strStyleL1Bullet7)
  Call ReplaceParagraphStylesInDocument("bwt_L1_Bullet_8", g_strStyleL1Bullet8)
  Call ReplaceParagraphStylesInDocument("bwt_L1_Bullet_9", g_strStyleL1Bullet9)
  frmBwtOptionDialog.lblStatusReplace.Caption = "40 %"
  frmBwtOptionDialog.Repaint
  Call ReplaceParagraphStylesInDocument("bwt_L2_A_7", g_strStyleL1A7, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_A_8", g_strStyleL1A8, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_A_9", g_strStyleL1A9, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_X_7", g_strStyleL1X7, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_X_8", g_strStyleL1X8, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_X_9", g_strStyleL1X9, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_T_7", g_strStyleL1T7, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_T_8", g_strStyleL1T8, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_T_9", g_strStyleL1T9, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_Main_7", g_strStyleL1Main7, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_Main_8", g_strStyleL1Main8, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_Main_9", g_strStyleL1Main9, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_N_7", g_strStyleL1N7, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_N_8", g_strStyleL1N8, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_N_9", g_strStyleL1N9, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_One_7", g_strStyleL1One7, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_One_8", g_strStyleL1One8, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_One_9", g_strStyleL1One9, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_Bullet_7", g_strStyleL1Bullet7, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_Bullet_8", g_strStyleL1Bullet8, True)
  Call ReplaceParagraphStylesInDocument("bwt_L2_Bullet_9", g_strStyleL1Bullet9, True)
  frmBwtOptionDialog.lblStatusReplace.Caption = "70 %"
  frmBwtOptionDialog.Repaint
  Call ReplaceParagraphStylesInDocument("bwt_L3_A_7", g_strStyleL2A7)
  Call ReplaceParagraphStylesInDocument("bwt_L3_A_8", g_strStyleL2A8)
  Call ReplaceParagraphStylesInDocument("bwt_L3_A_9", g_strStyleL2A9)
  Call ReplaceParagraphStylesInDocument("bwt_L3_X_7", g_strStyleL1X7)
  Call ReplaceParagraphStylesInDocument("bwt_L3_X_8", g_strStyleL1X8)
  Call ReplaceParagraphStylesInDocument("bwt_L3_X_9", g_strStyleL1X9)
  Call ReplaceParagraphStylesInDocument("bwt_L3_T_7", g_strStyleL1T7)
  Call ReplaceParagraphStylesInDocument("bwt_L3_T_8", g_strStyleL1T8)
  Call ReplaceParagraphStylesInDocument("bwt_L3_T_9", g_strStyleL1T9)
  Call ReplaceParagraphStylesInDocument("bwt_L3_Main_7", g_strStyleL1Main7)
  Call ReplaceParagraphStylesInDocument("bwt_L3_Main_8", g_strStyleL1Main8)
  Call ReplaceParagraphStylesInDocument("bwt_L3_Main_9", g_strStyleL1Main9)
  Call ReplaceParagraphStylesInDocument("bwt_L3_N_7", g_strStyleL1N7)
  Call ReplaceParagraphStylesInDocument("bwt_L3_N_8", g_strStyleL1N8)
  Call ReplaceParagraphStylesInDocument("bwt_L3_N_9", g_strStyleL1N9)
  Call ReplaceParagraphStylesInDocument("bwt_L3_One_7", g_strStyleL1One7)
  Call ReplaceParagraphStylesInDocument("bwt_L3_One_8", g_strStyleL1One8)
  Call ReplaceParagraphStylesInDocument("bwt_L3_One_9", g_strStyleL1One9)
  Call ReplaceParagraphStylesInDocument("bwt_L3_Bullet_7", g_strStyleL1Bullet7)
  Call ReplaceParagraphStylesInDocument("bwt_L3_Bullet_8", g_strStyleL1Bullet8)
  Call ReplaceParagraphStylesInDocument("bwt_L3_Bullet_9", g_strStyleL1Bullet9)
  frmBwtOptionDialog.lblStatusReplace.Caption = "95 %"
  frmBwtOptionDialog.Repaint
  Call BWT64_FindAndReplaceAltTOC
  Call ReopenRefDialog
  Call ClearFindDialog
  myRange.Select
  If blnP = False Then ActiveWindow.View.ShowFieldCodes = False
  If blnP2 = False Then ActiveWindow.View.ShowAll = False
End Sub
Public Sub DeleteStylesOfBWT63()
On Error Resume Next
  With ActiveDocument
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
    .Styles("bwt_HNoNum5").Delete
    .Styles("bwt_HNoNum6").Delete
    .Styles("bwt_L1_A_7").Delete
    .Styles("bwt_L1_A_8").Delete
    .Styles("bwt_L1_A_9").Delete
    .Styles("bwt_L1_X_7").Delete
    .Styles("bwt_L1_X_8").Delete
    .Styles("bwt_L1_X_9").Delete
    .Styles("bwt_L1_T_7").Delete
    .Styles("bwt_L1_T_8").Delete
    .Styles("bwt_L1_T_9").Delete
    .Styles("bwt_L1_Main_7").Delete
    .Styles("bwt_L1_Main_8").Delete
    .Styles("bwt_L1_Main_9").Delete
    .Styles("bwt_L1_N_7").Delete
    .Styles("bwt_L1_N_8").Delete
    .Styles("bwt_L1_N_9").Delete
    .Styles("bwt_L1_One_7").Delete
    .Styles("bwt_L1_One_8").Delete
    .Styles("bwt_L1_One_9").Delete
    .Styles("bwt_L1_Bullet_7").Delete
    .Styles("bwt_L1_Bullet_8").Delete
    .Styles("bwt_L1_Bullet_9").Delete
    .Styles("bwt_L2_A_7").Delete
    .Styles("bwt_L2_A_8").Delete
    .Styles("bwt_L2_A_9").Delete
    .Styles("bwt_L2_X_7").Delete
    .Styles("bwt_L2_X_8").Delete
    .Styles("bwt_L2_X_9").Delete
    .Styles("bwt_L2_T_7").Delete
    .Styles("bwt_L2_T_8").Delete
    .Styles("bwt_L2_T_9").Delete
    .Styles("bwt_L2_Main_7").Delete
    .Styles("bwt_L2_Main_8").Delete
    .Styles("bwt_L2_Main_9").Delete
    .Styles("bwt_L2_N_7").Delete
    .Styles("bwt_L2_N_8").Delete
    .Styles("bwt_L2_N_9").Delete
    .Styles("bwt_L2_One_7").Delete
    .Styles("bwt_L2_One_8").Delete
    .Styles("bwt_L2_One_9").Delete
    .Styles("bwt_L2_Bullet_7").Delete
    .Styles("bwt_L2_Bullet_8").Delete
    .Styles("bwt_L2_Bullet_9").Delete
    .Styles("bwt_L3_A_7").Delete
    .Styles("bwt_L3_A_8").Delete
    .Styles("bwt_L3_A_9").Delete
    .Styles("bwt_L3_X_7").Delete
    .Styles("bwt_L3_X_8").Delete
    .Styles("bwt_L3_X_9").Delete
    .Styles("bwt_L3_T_7").Delete
    .Styles("bwt_L3_T_8").Delete
    .Styles("bwt_L3_T_9").Delete
    .Styles("bwt_L3_Main_7").Delete
    .Styles("bwt_L3_Main_8").Delete
    .Styles("bwt_L3_Main_9").Delete
    .Styles("bwt_L3_N_7").Delete
    .Styles("bwt_L3_N_8").Delete
    .Styles("bwt_L3_N_9").Delete
    .Styles("bwt_L3_One_7").Delete
    .Styles("bwt_L3_One_8").Delete
    .Styles("bwt_L3_One_9").Delete
    .Styles("bwt_L3_Bullet_7").Delete
    .Styles("bwt_L3_Bullet_8").Delete
    .Styles("bwt_L3_Bullet_9").Delete
    .Styles("bwt_L4_Bullet_7").Delete
  End With
End Sub
Public Sub BWT6ToBWT7(s As String)
  On Error GoTo LineError
  Call DefineStylesP
  Call DefineStylesL
  Call DefineListNumNames
  Dim vSomeVariable
  vSomeVariable = ActiveDocument.Styles(g_strStyleBaseBWT)
  vSomeVariable = ActiveDocument.Styles(g_strStyleBT)
  vSomeVariable = ActiveDocument.Styles(g_strStyleEq1L)
  vSomeVariable = ActiveDocument.Styles(g_strStyleEq1C)
  vSomeVariable = ActiveDocument.Styles("hh3")
  On Error GoTo 0
Application.ScreenUpdating = False
  Call ReplaceStylesOfBWT63(s)
  Call DeleteStylesOfBWT63
Application.ScreenUpdating = True
  frmBwtOptionDialog.lblStatusReplace.Caption = ""
  frmBwtOptionDialog.Repaint
  Exit Sub
LineError:
  MsgBox "Сначала надо вставить стили ГСТ 7 в документ, иначе старые стили заменить не на что."
End Sub
Public Sub BWT64_FindAndReplaceAltTOC()
Dim oTOC As TableOfContents
  With ActiveDocument
    For Each oTOC In .TablesOfContents
      oTOC.Range.Select
      Selection.Find.ClearFormatting
      Selection.Find.Replacement.ClearFormatting
      With Selection.Find
        .Text = "bwt_H_ALT_"
        .Replacement.Text = "hh"
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
      End With
      Selection.Find.Execute Replace:=wdReplaceAll
      With Selection.Find
        .Text = "bwt_HNoNum5"
        .Replacement.Text = "bwt_AltHNN1"
        .Execute Replace:=wdReplaceAll
      End With
      With Selection.Find
        .Text = "bwt_HNoNum6"
        .Replacement.Text = "bwt_AltHNN2"
        .Execute Replace:=wdReplaceAll
      End With
      oTOC.Update
    Next
  End With
End Sub
