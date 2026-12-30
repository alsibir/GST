Attribute VB_Name = "modBwt_F_RepairAppendices"
' Назначение — Исправление последовательности номеров заголовков и приложений.
' Вход — Заголовки, поля LISTNUM и текущие параметры нумерации документа.
' Обработка — Находит точки начала нумерации, очищает заданные стартовые значения или вставляет
'   управляющее поле перед абзацем.
' Выход — Изменённые поля задают исправленную последовательность номеров заголовков и приложений.
Option Explicit
Option Private Module
Sub ProcessNumberingHAH(sAlt As String)
  If frmBwtOptionDialog.chkUseListnumH1.Value = True _
  And (sAlt = "NoAlt" Or sAlt = "Alt" Or sAlt = "All") Then
    Dim dr
    dr = MsgBox("Операция может занять длительное время." _
       & vbLf & "В режиме ""LISTNUM"" лучше нажать кнопку ""Обработать LISTNUM""." _
       & vbLf & "Продолжить? (рекомендуется нажать ""Нет"")", vbYesNo, "Проверка режима ""LISTNUM/без LISTNUM""")
    If dr = 7 Then
      Exit Sub
    End If
  End If
  If frmBwtOptionDialog.chkUseListnumH1.Value = False _
  And (sAlt = "Process_LISTNUM_NoAlt" Or sAlt = "Process_LISTNUM_Alt") Then
    MsgBox "Это имеет смысл только в режиме ""LISTNUM"""
    Exit Sub
  End If
  Call DefineListNumNames
  Call DefineStylesP
Dim sFirstParagraphStyle As String
  sFirstParagraphStyle = ActiveDocument.Paragraphs(1).Style
  Select Case sFirstParagraphStyle
    Case g_strStyleAppendixHeading1, g_strStyleHeading1, g_strStyleAHISA1, g_strStyleHISA1
      MsgBox "Отмена выполнения обработки. " _
        & vbCrLf _
        & vbCrLf _
        & "Невозможно обработать самый первый заголовок в документе, имеющий стиль " _
        & """" & sFirstParagraphStyle & """." _
        & vbCrLf _
        & vbCrLf _
        & "Аккуратно (!) вставьте абзац в самом начале документа, перед первым заголовком. "
      Unload frmBwtOptionDialog
      Exit Sub
  End Select
Dim lngVerticalScroll
Dim k As Long, nk As Long
  k = 0
  nk = 0
  lngVerticalScroll = ActiveWindow.VerticalPercentScrolled
  If lngVerticalScroll < 100 Then
    Do
      ActiveWindow.ActivePane.SmallScroll Down:=1
      k = k + 1
      If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
        nk = k
        Exit Do
      End If
    Loop
  ElseIf lngVerticalScroll = 100 Then
    Do
      ActiveWindow.ActivePane.SmallScroll Down:=-1
      k = k + 1
      If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Or k >= 9999 Then
        nk = k
        Exit Do
      End If
    Loop
  End If
Dim blnP As Boolean
  If ActiveWindow.View.ShowFieldCodes = False Then
    blnP = False
    ActiveWindow.View.ShowFieldCodes = True
  Else
    blnP = True
  End If
Dim myRange As Range
  Set myRange = ActiveDocument.Range(Selection.Range.Start, Selection.Range.End)
Dim blnProcessListnum As Boolean
  If frmBwtOptionDialog.chkProcessListnum Then blnProcessListnum = True
Dim blnUseListnumH1 As Boolean
  If frmBwtOptionDialog.chkUseListnumH1 Then blnUseListnumH1 = True
Dim blnDocumentInAppendix As Boolean
  If frmBwtOptionDialog.chkDocumentInAppendix Then blnDocumentInAppendix = True
Dim blnDirectFormatting As Boolean
  If frmBwtOptionDialog.chkDirectFormatting Then blnDirectFormatting = True
  Call DefineWordVariable(False, wv_DirectFormatting, g_blnDefaultDirectFormatting, frmBwtOptionDialog.chkDirectFormatting)
Dim sText As String
Dim sReplacement As String
Dim bForward As Boolean
Dim vWrap
Dim bFormat As Boolean
Dim bMatchCase As Boolean
Dim bMatchWholeWord As Boolean
Dim bMatchWildcards As Boolean
Dim bMatchSoundsLike As Boolean
Dim bMatchAllWordForms As Boolean
Dim varRemoveTrash
  Call MemoryRemoveTrash(True, varRemoveTrash)
  If varRemoveTrash = "Remove" Then
    sText = Selection.Find.Text
    sReplacement = Selection.Find.Replacement.Text
    bForward = Selection.Find.Forward
    vWrap = Selection.Find.Wrap
    bFormat = Selection.Find.Format
    bMatchCase = Selection.Find.MatchCase
    bMatchWholeWord = Selection.Find.MatchWholeWord
    bMatchWildcards = Selection.Find.MatchWildcards
    bMatchSoundsLike = Selection.Find.MatchSoundsLike
    bMatchAllWordForms = Selection.Find.MatchAllWordForms
    With Selection.Find
      .ClearFormatting
      .Replacement.ClearFormatting
      .Text = ""
      .Replacement.Text = ""
      .Wrap = wdFindStop
      .Execute
    End With
  End If
Dim m_H() As Long
Dim m_AH() As Long
Dim m_HAlt() As Long
Dim m_AHAlt() As Long
ReDim m_H(0)
ReDim m_AH(0)
ReDim m_HAlt(0)
ReDim m_AHAlt(0)
  Dim bAH As Byte
  Dim intSNAH As Integer
  Dim blnH As Variant
  Dim intSNH As Integer
  Call DefineWordVariable(True, wv_NumberingAH, g_bDefaultNumberingAH, bAH)
  Call DefineWordVariable(True, wv_StartNumberAH, g_intDefaultStartNumberAH, intSNAH)
  Call DefineWordVariable(True, wv_NumberingH, g_blnDefaultNumberingH, blnH)
  Call DefineWordVariable(True, wv_StartNumberH, g_intDefaultStartNumberH, intSNH)
  Dim bAHa As Byte
  Dim intSNAHa As Integer
  Dim blnHa As Variant
  Dim intSNHa As Integer
  Call DefineWordVariable(True, wv_NumberingAHa, g_bDefaultNumberingAHa, bAHa)
  Call DefineWordVariable(True, wv_StartNumberAHa, g_intDefaultStartNumberAHa, intSNAHa)
  Call DefineWordVariable(True, wv_NumberingHa, g_blnDefaultNumberingHa, blnHa)
  Call DefineWordVariable(True, wv_StartNumberHa, g_intDefaultStartNumberHa, intSNHa)
  If sAlt = "NoAlt" Or sAlt = "All" Then
    If blnH = True Then
      Call ProcessNumberingAH( _
        blnUseListnumH1, _
        3, _
        intSNH, _
        g_strListNumNameH, _
        g_strStyleHeading1, _
        g_strStyleBeforeHeading1, _
        m_H, _
        blnDirectFormatting, _
        g_strStyleBT) 'второй параметр тройка, т.к. для разделов не нужно пропускать номера
    End If
    Call ProcessNumberingAH( _
      blnUseListnumH1, _
      bAH, _
      intSNAH, _
      g_strListNumNameAH, _
      g_strStyleAppendixHeading1, _
      g_strStyleBeforeAppendixHeading1, _
      m_AH, _
      blnDirectFormatting, _
      g_strStyleBT)
  End If
  If sAlt = "Alt" Or sAlt = "All" Then
    If sAlt = "Alt" _
    And blnDocumentInAppendix Then
      Call ProcessNumberingAH2(g_strStyleAppendixHeading1, m_AH)
    End If
    If blnHa = True _
    Or blnDocumentInAppendix = True Then 'второе условие для игнора опций
      Call ProcessNumberingAH( _
        blnUseListnumH1, _
        3, _
        intSNHa, _
        g_strListNumNameHAlt, _
        g_strStyleHISA1, _
        g_strStyleBeforeHISA1, _
        m_HAlt, _
        blnDirectFormatting, _
        g_strStyleBT, _
        m_AH, _
        blnDocumentInAppendix, _
        g_strListNumNameAHAlt, _
        "SEQ BWT_Alt_Figure \* ARABIC \r 0", _
        "SEQ BWT_Alt_Table \* ARABIC \r 0", _
        "SEQ BWT_Alt_Equation \* ARABIC \r 0") 'второй параметр тройка, т.к. для разделов не нужно пропускать номера
    End If
    Call ProcessNumberingAH( _
      blnUseListnumH1, _
      bAHa, _
      intSNAHa, _
      g_strListNumNameAHAlt, _
      g_strStyleAHISA1, _
      g_strStyleBeforeAHISA1, _
      m_AHAlt, _
      blnDirectFormatting, _
      g_strStyleBT, _
      m_AH, _
      blnDocumentInAppendix, _
      g_strListNumNameAHAlt, _
      "SEQ BWT_Alt_Appendix_Figure \* ARABIC \r 0", _
      "SEQ BWT_Alt_Appendix_Table \* ARABIC \r 0", _
      "SEQ BWT_Alt_Appendix_Equation \* ARABIC \r 0")
  End If
If sAlt = "Clear_LISTNUM_start_values" Then
  Call ClearListnumStartValues(3, -1, g_strListNumNameH)
  Call ClearListnumStartValues(3, -1, g_strListNumNameAH)
  Call ClearListnumStartValues(3, -1, g_strListNumNameHAlt)
  Call ClearListnumStartValues(3, -1, g_strListNumNameAHAlt)
End If
If sAlt = "Process_LISTNUM_NoAlt" Then
    If blnH = True Then
      Call ClearListnumStartValues(3, intSNH, g_strListNumNameH)
    End If
    Call ClearListnumStartValues(bAH, intSNAH, g_strListNumNameAH)
End If
If sAlt = "Process_LISTNUM_Alt" Then
    If blnHa = True Then
      Call ClearListnumStartValues(3, intSNHa, g_strListNumNameHAlt)
    End If
    Call ClearListnumStartValues(bAHa, intSNAHa, g_strListNumNameAHAlt)
End If
  If varRemoveTrash = "Remove" Then
    Selection.Find.ClearFormatting
    With Selection.Find
      .Text = sText
      .Replacement.Text = sReplacement
      .Forward = bForward
      .Wrap = vWrap
      .Format = bFormat
      .MatchCase = bMatchCase
      .MatchWholeWord = bMatchWholeWord
      .MatchWildcards = bMatchWildcards
      .MatchSoundsLike = bMatchSoundsLike
      .MatchAllWordForms = bMatchAllWordForms
    End With
  End If
  If blnP = False Then ActiveWindow.View.ShowFieldCodes = False
  myRange.Select
  ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
  ActiveWindow.VerticalPercentScrolled = lngVerticalScroll
  k = 0
  If lngVerticalScroll < 100 And nk < 9999 Then
    Do
      ActiveWindow.ActivePane.SmallScroll Down:=1
      k = k + 1
      If ActiveWindow.VerticalPercentScrolled > lngVerticalScroll Or k >= 9999 Then
        ActiveWindow.ActivePane.SmallScroll Down:=-nk
        Exit Do
      End If
    Loop
  ElseIf lngVerticalScroll = 100 And nk < 9999 Then
    Do
      ActiveWindow.ActivePane.SmallScroll Down:=-1
      k = k + 1
      If ActiveWindow.VerticalPercentScrolled < lngVerticalScroll Then
        ActiveWindow.ActivePane.SmallScroll Down:=nk
        Exit Do
      End If
    Loop
  End If
  Call ReopenRefDialog
End Sub
Sub ClearListnumStartValues( _
  bAH As Byte, _
  intSNAH As Integer, _
  strListnumName As String)
Dim i As Integer
Dim myRange2 As Range
Dim x3, x4
Dim num As Integer
Dim blnFirstLevel
Dim blnInsertStyleBefore As Boolean
Dim sFieldCode As String
Dim sCurrentStyleBefore As String
  Selection.HomeKey Unit:=wdStory
  Selection.Find.ClearFormatting
  With Selection.Find
    .Text = "^d LISTNUM"
    .Format = False
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindStop
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  If intSNAH >= 1 Then
    i = intSNAH - 1
  Else
    i = 0
  End If
Dim k As Integer
  k = 0
  Do Until Selection.Find.Execute = False
    k = k + 1
    With Selection.Find
      .Text = "LISTNUM*" & g_strListNumNamePrefix & strListnumName & "*[0-9]"
      .Forward = False
      .MatchWildcards = True
    End With
    If Selection.Find.Execute = True Then
      Selection.Find.Text = " \\s*[0-9]"
      If Selection.Find.Execute Then
        x3 = Selection.Range.Start
        x4 = Selection.Range.End
        Set myRange2 = ActiveDocument.Range(Start:=x3, End:=x4)
        Selection.MoveLeft Unit:=wdCharacter, Count:=1
        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
        blnFirstLevel = False
        If Selection.Text = "1" Then
          blnFirstLevel = True
          i = i + 1
          Call RepairHeadingNumbering(i, num, bAH, intSNAH)
        End If
        myRange2.Select
        If num <> -1 And blnFirstLevel = True Then
          Selection.TypeText Text:=" \s " & num
        Else
          Selection.Delete Unit:=wdCharacter, Count:=1
        End If
      Else
        If VBA.Right(Selection.Text, 1) = "1" Then
          blnFirstLevel = True
          i = i + 1
          Call RepairHeadingNumbering(i, num, bAH, intSNAH)
        Else
          blnFirstLevel = False
        End If
        If num <> -1 And blnFirstLevel = True Then
          Selection.MoveRight Unit:=wdCharacter, Count:=1
          Selection.TypeText Text:=" \s " & num
        End If
      End If
      Selection.MoveRight Unit:=wdCharacter, Count:=1
    End If
    With Selection.Find
      .Text = "^d LISTNUM"
      .Forward = True
      .MatchWildcards = False
    End With
  Loop
End Sub
Sub ProcessNumberingAH2(sTargetStyle As String, Optional ByRef m_Out)
Dim iOut As Integer
  iOut = 0
  Selection.HomeKey Unit:=wdStory
  Selection.Find.ClearFormatting
  With Selection.Find
    .Style = ActiveDocument.Styles(sTargetStyle)
    .Text = ""
    .Format = True
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindStop
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  Do Until Selection.Find.Execute = False
    iOut = iOut + 1
    ReDim Preserve m_Out(iOut)
    m_Out(iOut) = ActiveDocument.Range(0, Selection.End).Paragraphs.Count
  Loop
  iOut = iOut + 1
  ReDim Preserve m_Out(iOut)
  m_Out(iOut) = ActiveDocument.Paragraphs.Count
End Sub
Sub ProcessNumberingAH( _
  blnUseListnumH1 As Boolean, _
  bAH As Byte, _
  intSNAH As Integer, _
  strListnumName As String, _
  sTargetStyle As String, _
  sStyleBefore As String, _
  Optional ByRef m_Out, _
  Optional blnDirectFormatting, _
  Optional sSampleStyleName, _
  Optional ByRef m_In, _
  Optional blnDocumentInAppendix As Boolean, _
  Optional sListNumNameAHAlt As String, _
  Optional sFieldF As String, _
  Optional sFieldT As String, _
  Optional sFieldE As String)
Dim lngParagraphsCount As Long
Dim m As Integer
Dim iOut As Integer
Dim jj As Integer
Dim jjmax As Integer
  iOut = 0
  jj = 0
  If blnDocumentInAppendix Then
    If UBound(m_In) = 0 Then
      MsgBox "Отсутствуют обычные приложения! " _
      & "Альтернативные разделы и приложения в пределах обычного приложения не могут быть обработаны!"
      Exit Sub
    End If
    jjmax = UBound(m_In)
    jj = 1
    intSNAH = 1
  End If
Dim i As Integer
Dim num As Integer
Dim blnInsertStyleBefore As Boolean
Dim sFieldCode As String
Dim sCurrentStyleBefore As String
  Selection.HomeKey Unit:=wdStory
  Selection.Find.ClearFormatting
  With Selection.Find
    .Style = ActiveDocument.Styles(sTargetStyle)
    .Text = ""
    .Format = True
    .Replacement.Text = ""
    .Forward = True
    .Wrap = wdFindStop
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
  End With
  If intSNAH >= 1 Then
    i = intSNAH - 1
  Else
    i = 0
  End If
Dim k As Integer
  k = 0
Dim kk As Integer
Dim blnResetFTE As Boolean
Dim iDocumentNumber As Integer
  iDocumentNumber = 0
  Do Until Selection.Find.Execute = False
    If blnDocumentInAppendix Then
      If ActiveDocument.Range(0, Selection.End).Paragraphs.Count >= m_In(jj) Then
        For kk = jj + 1 To jjmax - 1
          If ActiveDocument.Range(0, Selection.End).Paragraphs.Count >= m_In(kk) Then
            jj = jj + 1
          Else
            Exit For
          End If
        Next kk
        If intSNAH >= 1 Then i = intSNAH - 1 Else i = 0
        k = 0
        If jj < jjmax Then jj = jj + 1
      End If
    End If
    k = k + 1
    i = i + 1
    Call RepairHeadingNumbering(i, num, bAH, intSNAH)
    If num <> -1 Then
      blnInsertStyleBefore = True
    Else
      blnInsertStyleBefore = False
    End If
    If num >= 1 And k = 1 Then
      sFieldCode = "LISTNUM  " & g_strListNumNamePrefix & strListnumName & " \l 1 \s " & num - 1
    Else
      If blnUseListnumH1 Then
        sFieldCode = "LISTNUM  " & g_strListNumNamePrefix & strListnumName & " \l 1"
      Else
        sFieldCode = ""
      End If
    End If
    lngParagraphsCount = ActiveDocument.Paragraphs.Count
    If blnDocumentInAppendix Then
      If k = 1 Then
        blnResetFTE = True
        iDocumentNumber = iDocumentNumber + 1
      Else
        blnResetFTE = False
      End If
      Call InsertFieldBeforeParagraph( _
        sTargetStyle, _
        blnInsertStyleBefore, _
        sStyleBefore, _
        sFieldCode, _
        blnDirectFormatting, _
        sSampleStyleName, _
        sCurrentStyleBefore, _
        blnResetFTE, _
        sFieldF, _
        sFieldT, _
        sFieldE, _
        iDocumentNumber)
    Else
      Call InsertFieldBeforeParagraph( _
        sTargetStyle, _
        blnInsertStyleBefore, _
        sStyleBefore, _
        sFieldCode, _
        blnDirectFormatting, _
        sSampleStyleName, _
        sCurrentStyleBefore)
    End If
    If blnDocumentInAppendix Then
      For m = jj To jjmax
        m_In(m) = m_In(m) + ActiveDocument.Paragraphs.Count - lngParagraphsCount
      Next m
    End If
    iOut = iOut + 1
    ReDim Preserve m_Out(iOut)
    m_Out(iOut) = ActiveDocument.Range(0, Selection.End).Paragraphs.Count
  Loop
  iOut = iOut + 1
  ReDim Preserve m_Out(iOut)
  m_Out(iOut) = ActiveDocument.Paragraphs.Count
End Sub
Public Sub RepairHeadingNumbering(ByVal x As Integer, ByRef num As Integer, bAH As Byte, intSNAH As Integer)
Dim A
Dim n As Integer
Dim i As Integer
  Select Case bAH
    Case 1
      ReDim A(4) As Integer
      A(1) = 8
      A(2) = 14
      A(3) = 23
      A(4) = 26
    Case 2
      ReDim A(2) As Integer
      A(1) = 9
      A(2) = 15
    Case 3
      ReDim A(0) As Integer
    Case Else
      MsgBox "неверно значение правила выбора начальных значений"
  End Select
  If x = intSNAH Then
    num = intSNAH
    GoTo Line1
  End If
  n = UBound(A)
  If n = 0 Then
    num = -1
    GoTo Line1
  End If
  num = -1
  For i = 0 To n - 1
    If x = A(i + 1) - i Then
      num = A(i + 1) + 1
      GoTo Line1
    End If
  Next i
Line1:
End Sub
Public Sub InsertFieldBeforeParagraph( _
  sTargetStyle As String, _
  blnInsertStyleBefore As Boolean, _
  sStyleBefore As String, _
  Optional sFieldCode As String, _
  Optional blnDirectFormatting, _
  Optional sSampleStyleName, _
  Optional ByRef sCurrentStyleBefore As String, _
  Optional blnResetFTE As Boolean, _
  Optional sFieldF As String, _
  Optional sFieldT As String, _
  Optional sFieldE As String, _
  Optional iDocumentNumber As Integer)
Dim n
Dim sStyleName As String
Dim blnApplyNoPageBreakBefore As Boolean
Dim nSpaceBefore As Single
Dim blnPageBreakBefore As Boolean
  sStyleName = Selection.Paragraphs(1).Style
  Selection.Paragraphs(1).Range.Select
  If sStyleName = sTargetStyle Then
    n = ActiveDocument.Range(0, Selection.End).Paragraphs.Count
    On Error Resume Next
    ActiveDocument.Paragraphs(n - 1).Range.Select
    If Err.Number <> 0 Then
      MsgBox "Не удалось обработать самый первый заголовок. Чтобы можно было его обработать, аккуратно (!) вставьте абзац перед ним."
      On Error GoTo 0
      Exit Sub
    End If
    sStyleName = Selection.Paragraphs(1).Style
    If sStyleName <> sStyleBefore _
    And ActiveDocument.Styles(sStyleName).ParagraphFormat.PageBreakBefore _
    And ActiveDocument.Styles(sStyleName).Font.Size = 1 Then
      blnApplyNoPageBreakBefore = True
    ElseIf sStyleName = sStyleBefore _
    And ActiveDocument.Styles(sStyleBefore).ParagraphFormat.PageBreakBefore _
    And Selection.ParagraphFormat.PageBreakBefore = False Then
      blnApplyNoPageBreakBefore = True
    Else
      blnApplyNoPageBreakBefore = False
    End If
    If sStyleName = sStyleBefore Then
      Selection.Paragraphs(1).Range.Delete
      If blnInsertStyleBefore Then
        ActiveDocument.Paragraphs(n - 2).Range.Select
        Selection.EndKey Unit:=wdLine
        Selection.TypeParagraph
        Selection.ClearFormatting
        If blnResetFTE = True Then
          Selection.TypeText Text:="----  "
          Call DeleteInsertField(sFieldF, , False)
          Selection.TypeText Text:="  "
          Call DeleteInsertField(sFieldT, , False)
          Selection.TypeText Text:="  "
          Call DeleteInsertField(sFieldE, , False)
          Selection.TypeText Text:="  "
        End If
        If sFieldCode <> "" Then
          Call DeleteInsertField(sFieldCode)
        End If
        Selection.TypeText Text:="----"
        If blnResetFTE = True Then
          Selection.TypeText Text:="  док. " & iDocumentNumber
        End If
        Call ApplyBwtStyle(sStyleBefore)
        If blnApplyNoPageBreakBefore Then
          Selection.ParagraphFormat.PageBreakBefore = False
        End If
        ActiveDocument.Paragraphs(n).Range.Select
      Else
        ActiveDocument.Paragraphs(n - 1).Range.Select
      End If
    Else
      If blnInsertStyleBefore Then
        ActiveDocument.Paragraphs(n - 1).Range.Select
        Selection.EndKey Unit:=wdLine
        Selection.TypeParagraph
        Selection.ClearFormatting
        If blnResetFTE = True Then
          Selection.TypeText Text:="----  "
          Call DeleteInsertField(sFieldF, , False)
          Selection.TypeText Text:="  "
          Call DeleteInsertField(sFieldT, , False)
          Selection.TypeText Text:="  "
          Call DeleteInsertField(sFieldE, , False)
          Selection.TypeText Text:="  "
        End If
        If sFieldCode <> "" Then
          Call DeleteInsertField(sFieldCode)
        End If
        Selection.TypeText Text:="----"
        If blnResetFTE = True Then
          Selection.TypeText Text:="  док. " & iDocumentNumber
        End If
        Call ApplyBwtStyle(sStyleBefore)
        If blnApplyNoPageBreakBefore Then
          Selection.ParagraphFormat.PageBreakBefore = False
        End If
        ActiveDocument.Paragraphs(n + 1).Range.Select
      Else
        ActiveDocument.Paragraphs(n).Range.Select
      End If
    End If
    With Selection.ParagraphFormat
      nSpaceBefore = .SpaceBefore
      blnPageBreakBefore = .PageBreakBefore
      Call ApplyBwtStyle(sTargetStyle)
      If blnInsertStyleBefore Then
        .SpaceBefore = 0
        .PageBreakBefore = False
      Else
        If blnApplyNoPageBreakBefore Then
          If ActiveDocument.Styles(sTargetStyle).ParagraphFormat.SpaceBefore <> nSpaceBefore Then
            .SpaceBefore = nSpaceBefore
          End If
          If ActiveDocument.Styles(sTargetStyle).ParagraphFormat.PageBreakBefore <> blnPageBreakBefore Then
            .PageBreakBefore = blnPageBreakBefore
          End If
        End If
      End If
      If Not IsMissing(blnDirectFormatting) _
      And Not IsMissing(sSampleStyleName) Then
        If blnDirectFormatting = True _
        And (.Alignment = wdAlignParagraphLeft Or .Alignment = wdAlignParagraphJustify) Then
          .Alignment = wdAlignParagraphLeft
          .FirstLineIndent = CentimetersToPoints(0)
          .LeftIndent = ActiveDocument.Styles(sSampleStyleName).ParagraphFormat.FirstLineIndent
        End If
      End If
    End With
  Else
    MsgBox "Не удалось обработать абзац, имеющий стиль """ & sTargetStyle _
      & """ (предположительно, этот абзац находится сразу после автособираемого оглавления)"
    Selection.EndKey Unit:=wdLine
  End If
End Sub
Public Function fncSpinDown(s, blnDown As Boolean, vDefault, _
  Optional sStep, Optional sMin, Optional sMax, _
  Optional n)
  If IsMissing(sStep) Then sStep = 1
  If IsMissing(sMin) Then sMin = 0
  If IsMissing(sMax) Then sMax = 100
  On Error Resume Next
  s = CInt(s)
  If blnDown Then
    If s > sMin Then
      fncSpinDown = Round(s - sStep)
    Else
      fncSpinDown = sMin
    End If
  Else
    If s < sMax Then
      fncSpinDown = Round(s + sStep)
    Else
      fncSpinDown = sMax
    End If
  End If
  If Not IsMissing(n) Then
    If Len(fncSpinDown) < n Then
      fncSpinDown = "0" & fncSpinDown
    End If
  End If
  If Err.Number > 0 Then
    fncSpinDown = vDefault
  End If
End Function
