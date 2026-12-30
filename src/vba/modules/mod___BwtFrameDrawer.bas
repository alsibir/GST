Attribute VB_Name = "mod___BwtFrameDrawer"
' Назначение — Построение рамки Word по чертежу Visio.
' Вход — Файл Visio, выбранный пользователем или по имени из BWT\\Visio, и параметр поворота.
' Обработка — Читает фигуры чертежа, преобразует координаты, создаёт линии и надписи Word и
'   заполняет текстовые блоки.
' Выход — Набор фигур в документе или колонтитуле Word воспроизводит элементы рамки.
Option Explicit
Option Private Module
Sub test_String1()
  Dim s As String
  s = "<S100><F> { = { PAGE }-{ DOCPROPERTY  ""dp_PageCountBeforeDoc"" } } "
  Dim n As Integer
  If s Like "*<S#>*" Then
    n = 4
  ElseIf s Like "*<S##>*" Then
    n = 5
  ElseIf s Like "*<S###>*" Then
    n = 6
  End If
  Dim i As Integer
  Dim s2 As String
  If n >= 4 Then
    i = InStr(s, "<S")
    s2 = VBA.Mid(s, i, n)
    s2 = Replace(s2, "<S", "")
    s2 = Replace(s2, ">", "")
    Debug.Print s2
  End If
End Sub
Sub test_String2()
  Dim s As String
  s = "<F10> { = { PAGE }-{ DOCPROPERTY  ""dp_PageCountBeforeDoc"" } } "
  Dim n As Integer
  If s Like "*<F#>*" Then
    n = 4
  ElseIf s Like "*<F##>*" Then
    n = 5
  ElseIf s Like "*<F###>*" Then
    n = 6
  End If
  Dim i As Integer
  Dim s2 As String
  If n >= 4 Then
    i = InStr(s, "<F")
    s2 = VBA.Mid(s, i, n)
    s2 = Replace(s2, "<F", "")
    s2 = Replace(s2, ">", "")
    Debug.Print s2
    s = Replace(s, "<F" & s2 & ">", "<F>")
    Debug.Print s
  End If
End Sub
Sub PlotFromVisio(sRotated As String, Optional sFileVisio)
  Application.ScreenUpdating = False
  Call SetHFLinkToPrevious(False, True, True)
  Call SetHFDifferentFirstPage(False)
  Call SetHFOddAndEvenPages(False)
  Call DeleteCurrentHeadersFooters
  Dim blnInsertInMainTextStory As Boolean
  If frmBwtHeaderFooterDialog.chkInsertInMainTextStory = True Then
    blnInsertInMainTextStory = True
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  Else
    blnInsertInMainTextStory = False
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  End If
  Call DefineStylesP
  If IsMissing(sFileVisio) Then
    Dim sFullPath As String
    Dim varFile As Variant
    Dim F As Object
    Set F = Application.FileDialog(msoFileDialogFilePicker)
    With F
      .InitialFileName = ActiveDocument.Path
      .Filters.Clear
      .Filters.Add "Visio документы", "*.vsd*"
      .Show
      .AllowMultiSelect = False
      For Each varFile In .SelectedItems
        sFullPath = varFile
      Next varFile
    End With
    If sFullPath = "" Then
      Exit Sub
    End If
  Else
    Dim sStartUp As String
    sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
    sFullPath = sStartUp & "\BWT\Visio\" & sFileVisio
  End If
  Dim vsoApp As Object
  Set vsoApp = CreateObject("Visio.Application")
  vsoApp.visible = True
  On Error Resume Next
  vsoApp.Documents.Open sFullPath
  If Err.Number <> 0 Then
    vsoApp.Quit
    Set vsoApp = Nothing
    MsgBox "Закройте этот файл Visio!" & vbCrLf & "Или проверьте наличие файла!"
    Err.Number = 0
    Exit Sub
  End If
  On Error GoTo 0
  Dim vResult
  vResult = visPoints
  Dim nPW As Single
  Dim nPH As Single
  Dim nLM As Single
  Dim nRM As Single
  Dim nTM As Single
  Dim nBM As Single
  Dim nHD As Single, nFD As Single
  Dim nL As Single
  Dim nB As Single
  Dim nW As Single
  Dim nH As Single
  Dim nLW As Single
  Dim nSize As Single
  Dim vAlign
  Dim iAngle As Integer
  nPW = vsoApp.ActivePage.PageSheet.CellsSRC(visSectionObject, visRowPage, visPageWidth).result(vResult)
  nPH = vsoApp.ActivePage.PageSheet.CellsSRC(visSectionObject, visRowPage, visPageHeight).result(vResult)
  Dim shp As Visio.Shape
  For Each shp In vsoApp.ActivePage.Shapes
    If shp.Text = "<LM>" Then
      nLM = shp.Cells("PinX").result(vResult)
    ElseIf shp.Text = "<RM>" Then
      nRM = nPW - shp.Cells("PinX").result(vResult)
    ElseIf shp.Text = "<BM>" Then
      nBM = shp.Cells("PinY").result(vResult)
    ElseIf shp.Text = "<TM>" Then
      nTM = nPH - shp.Cells("PinY").result(vResult)
    ElseIf shp.Text = "<HD>" Then
      nHD = nPH - shp.Cells("PinY").result(vResult)
    ElseIf shp.Text = "<FD>" Then
      nFD = shp.Cells("PinY").result(vResult)
    ElseIf shp.Cells("LineColor").FormulaU Like "*RGB(0,0,0)*" _
    Or shp.Cells("LineColor").FormulaU = "THEMEVAL()" Then
      If shp.OneD = 0 Then
        nW = shp.Cells("Width").result(vResult)
        nH = shp.Cells("Height").result(vResult)
        nL = shp.Cells("PinX").result(vResult) - shp.Cells("LocPinX").result(vResult)
        nB = shp.Cells("PinY").result(vResult) - shp.Cells("LocPinY").result(vResult)
        If shp.Cells("LinePattern").result(vResult) = 0 Then
          nLW = 0
        Else
          nLW = shp.Cells("LineWeight").result(vResult)
        End If
        iAngle = shp.Cells("Angle").result(visDegrees)
        Dim s As String
        s = shp.Text
        Dim n As Integer
        If s Like "*<F>*" Then
          n = 3
        ElseIf s Like "*<F#>*" Then
          n = 4
        ElseIf s Like "*<F##>*" Then
          n = 5
        ElseIf s Like "*<F###>*" Then
          n = 6
        Else
          n = 0
        End If
        Dim i As Integer
        Dim s2 As String
        If n = 3 Then
          nSize = 0
        ElseIf n >= 4 Then
          i = InStr(s, "<F")
          s2 = VBA.Mid(s, i, n)
          s2 = Replace(s2, "<F", "")
          s2 = Replace(s2, ">", "")
          nSize = s2
          s = Replace(s, "<F" & s2 & ">", "<F>")
        Else
          nSize = shp.Cells("Char.Size").result(visPoints)
        End If
        vAlign = shp.Cells("Para.HorzAlign").result("")
        Call AddTextBoxFD(s, iAngle, nPW, nPH, nL, nB, nW, nH, shp.TextStyle, nLW, vAlign, nSize, 0, sRotated, blnInsertInMainTextStory)
      ElseIf shp.OneD = -1 Then
        nL = shp.Cells("BeginX").result(vResult)
        nB = shp.Cells("BeginY").result(vResult)
        nW = shp.Cells("EndX").result(vResult) - shp.Cells("BeginX").result(vResult)
        nH = shp.Cells("EndY").result(vResult) - shp.Cells("BeginY").result(vResult)
        If shp.Cells("LinePattern").result(vResult) = 0 Then
          nLW = 0
        Else
          nLW = shp.Cells("LineWeight").result(vResult)
        End If
        Call AddLineFD(nPW, nPH, nL, nB, nW, nH, nLW, sRotated, blnInsertInMainTextStory)
      End If
    End If
  Next
  vsoApp.Quit
  Set vsoApp = Nothing
  Dim lng1 As Long
  lng1 = Selection.Information(wdActiveEndSectionNumber)
  With ActiveDocument.Sections(lng1).PageSetup
    Select Case sRotated
      Case ""
        .Orientation = wdOrientPortrait
        .PageWidth = nPW
        .PageHeight = nPH
        .LeftMargin = nLM
        .RightMargin = nRM
        .TopMargin = nTM
        .BottomMargin = nBM
        .HeaderDistance = nHD
        .FooterDistance = nFD
      Case "-"
        .Orientation = wdOrientLandscape
        .PageWidth = nPH
        .PageHeight = nPW
        .LeftMargin = nBM
        .RightMargin = nTM
        .TopMargin = nLM
        .BottomMargin = nRM
        .HeaderDistance = 0
        .FooterDistance = 0
      Case "+"
        .Orientation = wdOrientLandscape
        .PageWidth = nPH
        .PageHeight = nPW
        .LeftMargin = nTM
        .RightMargin = nBM
        .TopMargin = nRM
        .BottomMargin = nLM
        .HeaderDistance = 0
        .FooterDistance = 0
    End Select
  End With
  Application.ScreenUpdating = True
End Sub
Public Function fncGetVisioFileName()
  Dim F As Object
  Set F = Application.FileDialog(msoFileDialogFilePicker)
  Dim varFile As Variant
  Dim sFile As String
  With F
    .Title = "Выбор файла со стандартными блоками для колонтитулов"
    .InitialFileName = ActiveDocument.Path
    Dim sStartUp As String, s As String
    sStartUp = Application.Options.DefaultFilePath(wdStartupPath)
    s = sStartUp & "\BWT\Visio"
    .InitialFileName = s
    .Filters.Clear
    .Filters.Add "Visio files", "*.vsd*"
    .Show
    .AllowMultiSelect = False
    For Each varFile In .SelectedItems
       sFile = varFile
    Next varFile
  End With
  Dim i As Integer
  For i = 1 To Len(sFile)
    If VBA.Left(VBA.Right(sFile, i), 1) = "\" Then
      sFile = VBA.Right(sFile, i - 1)
    End If
  Next i
  fncGetVisioFileName = sFile
End Function
Sub test_AddLineFD()
  Dim nPW As Single, nPH As Single, nL As Single, nB As Single, nW As Single, nH As Single, nLW As Single
  nPW = Selection.PageSetup.PageWidth
  nPH = Selection.PageSetup.PageHeight
  nL = CentimetersToPoints(2)
  nB = CentimetersToPoints(0.5)
  nW = CentimetersToPoints(0)
  nH = CentimetersToPoints(28.7)
  nLW = 1.5
  Dim shp As Shape
  Call AddLineFD(nPW, nPH, nL, nB, nW, nH, nLW, "", True, shp)
End Sub
Sub AddLineFD( _
  nPageWidth As Single, _
  nPageHeight As Single, _
  nLeft As Single, _
  nBottom As Single, _
  nWidth As Single, _
  nHeight As Single, _
  nLineWeight As Single, _
  sRotated As String, _
  blnInsertInMainTextStory As Boolean, _
  Optional shp)
  If blnInsertInMainTextStory Then
    Set shp = ActiveDocument.Shapes.AddConnector(msoConnectorStraight, 10, 10, 100, 50)
  Else
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    Set shp = Selection.HeaderFooter.Shapes.AddConnector(msoConnectorStraight, 10, 10, 100, 50)
  End If
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    .Line.ForeColor = wdBlack
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    .WidthRelative = wdShapeSizeRelativeNone
    .HeightRelative = wdShapeSizeRelativeNone
    If sRotated = "" Then
      .Left = nLeft
      .Top = nPageHeight - nBottom - nHeight
      .Width = nWidth
      .Height = nHeight
    ElseIf sRotated = "-" Then
      .Left = nBottom
      .Top = nLeft
      .Width = nHeight
      .Height = nWidth
    ElseIf sRotated = "+" Then
      .Left = nPageHeight - nBottom - nHeight
      .Top = nPageWidth - nLeft
      .Width = nHeight
      .Height = nWidth
    End If
  End With
End Sub
Sub test_AddTextBoxFD()
  Dim nPW As Single, nPH As Single, nL As Single, nB As Single, nW As Single, nH As Single, nLW As Single
  nPW = Selection.PageSetup.PageWidth
  nPH = Selection.PageSetup.PageHeight
  nL = CentimetersToPoints(1)
  nB = CentimetersToPoints(0.5)
  nW = CentimetersToPoints(1)
  nH = CentimetersToPoints(2.5)
  nLW = 1.5
  Dim shp As Shape
  Call AddTextBoxFD("@", False, nPW, nPH, nL, nB, nW, nH, "bwt_Base", nLW, wdAlignParagraphCenter, 0, 0, "+", True, shp)
End Sub
Sub AddTextBoxFD( _
  sText As String, _
  iAngle As Integer, _
  nPageWidth As Single, _
  nPageHeight As Single, _
  nLeft As Single, _
  nBottom As Single, _
  nWidth As Single, _
  nHeight As Single, _
  sStyleName As String, _
  nLineWeight As Single, _
  vAlign, _
  nSize As Single, _
  nCor1 As Single, _
  sRotated As String, _
  blnInsertInMainTextStory As Boolean, _
  Optional shp)
  If blnInsertInMainTextStory Then
    Set shp = ActiveDocument.Shapes.AddTextbox(msoConnectorStraight, 10, 10, 100, 50)
  Else
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
    ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
    Set shp = Selection.HeaderFooter.Shapes.AddTextbox(msoConnectorStraight, 10, 10, 100, 50)
  End If
  With shp
    .Fill.visible = msoFalse
    .Line.visible = msoTrue
    .Line.Weight = nLineWeight
    If nLineWeight = 0 Then
      .Line.visible = msoFalse
    End If
  End With
  shp.Select
  With Selection.ShapeRange
    .LockAnchor = True
    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
    Dim vX
    If iAngle = 90 Or iAngle = -90 Then
      vX = nHeight
      nHeight = nWidth
      nWidth = vX
      vX = nLeft
      nLeft = nLeft + (nHeight - nWidth) / 2
      nBottom = nBottom + (nWidth - nHeight) / 2
    End If
    If sRotated = "" Then
      .Left = nLeft
      .Top = nPageHeight - nBottom - nHeight
      .Width = nWidth
      .Height = nHeight
    ElseIf sRotated = "-" Then
      .Left = nBottom
      .Top = nLeft
      .Width = nHeight
      .Height = nWidth
    ElseIf sRotated = "+" Then
      .Left = nPageHeight - nBottom - nHeight
      .Top = nPageWidth - nLeft - nWidth
      .Width = nHeight
      .Height = nWidth
    Else
      MsgBox "Надо задать плюс или минус"
      Exit Sub
    End If
  End With
  Select Case iAngle
    Case 0
      If sRotated = "" Then
        Selection.Orientation = wdTextOrientationHorizontal
      ElseIf sRotated = "-" Then
        Selection.Orientation = wdTextOrientationDownward
      ElseIf sRotated = "+" Then
        Selection.Orientation = wdTextOrientationUpward
      End If
    Case 90
      If sRotated = "" Then
        Selection.Orientation = wdTextOrientationUpward
      ElseIf sRotated = "-" Then
        Selection.Orientation = wdTextOrientationHorizontal
      ElseIf sRotated = "+" Then
        Selection.Orientation = wdTextOrientationHorizontal
      End If
    Case 180
      If sRotated = "" Then
        Selection.Orientation = wdTextOrientationHorizontal
      ElseIf sRotated = "-" Then
        Selection.Orientation = wdTextOrientationUpward
      ElseIf sRotated = "+" Then
        Selection.Orientation = wdTextOrientationDownward
      End If
    Case -90
      If sRotated = "" Then
        Selection.Orientation = wdTextOrientationDownward
      ElseIf sRotated = "-" Then
        Selection.Orientation = wdTextOrientationHorizontal
      ElseIf sRotated = "+" Then
        Selection.Orientation = wdTextOrientationHorizontal
      End If
    Case Else
      MsgBox "Фигуры Visio должны быть повернуты на величину, кратную 90 градусов"
      Exit Sub
  End Select
  Selection.ShapeRange.TextFrame.MarginLeft = 0
  Selection.ShapeRange.TextFrame.MarginRight = 0
  Selection.ShapeRange.TextFrame.MarginTop = 0
  Selection.ShapeRange.TextFrame.MarginBottom = 0
  Selection.ShapeRange.TextFrame.VerticalAnchor = msoAnchorMiddle
  shp.TextFrame.TextRange.Select
  On Error Resume Next
  Selection.Style = ActiveDocument.Styles(g_strStyleBaseBWT)
  Selection.Style = ActiveDocument.Styles(sStyleName)
  On Error GoTo 0
  If nSize <> 0 Then
    Selection.Font.Size = nSize
  End If
    Selection.ParagraphFormat.Alignment = vAlign
  Call FillTextBoxFD(sText)
End Sub
Private Sub ShowProperties()
  Dim vResult
  vResult = visMillimeters
  Dim shp As Visio.Shape
  For Each shp In ActivePage.Shapes
    If shp.OneD = 0 Then
      Debug.Print "Rect"
      Debug.Print Replace(shp.Cells("Width").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("Height").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("Angle").result(visDegrees), ",", ".")
      Debug.Print Replace(shp.Cells("PinX").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("PinY").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("LocPinX").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("LocPinY").result(vResult), ",", ".")
    ElseIf shp.OneD = -1 Then
      Debug.Print "Line"
      Debug.Print Replace(shp.Cells("BeginX").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("BeginY").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("EndX").result(vResult), ",", ".")
      Debug.Print Replace(shp.Cells("EndY").result(vResult), ",", ".")
    End If
  Next
End Sub
Sub CloseAllVisioDocuments()
  Dim appVisio As Object
  Set appVisio = CreateObject("Visio.Application")
  Dim vsoDoc
  For Each vsoDoc In Visio.Application.Documents
    vsoDoc.Close
  Next
End Sub
Sub test_FieldReader1()
  Selection.Paragraphs(1).Range.Select
  Dim s As String
  s = Selection.Text
  Selection.MoveRight Unit:=wdCharacter, Count:=1
  Dim k As Integer
  Debug.Print Len(s)
  For k = 1 To Len(s)
    Select Case VBA.Mid(s, k, 1)
      Case "{"
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
        Selection.TypeBackspace
        Selection.Delete Unit:=wdCharacter, Count:=1
      Case "}"
        Selection.MoveRight Unit:=wdCharacter, Count:=1
      Case Else
        Selection.TypeText Text:=VBA.Mid(s, k, 1)
    End Select
  Next k
End Sub
Sub test1_FillTextBoxFD()
  Dim s As String
  s = "Поле {{ PAGE }}: { PAGE }. Поле {{ PAGE }}: { PAGE }."
  s = Replace(s, "{{", VBA.ChrW(9492))
  Debug.Print s
End Sub
Sub FillTextBoxFD(s As String)
  If s Like "*<F>*" Then
    s = VBA.Trim(Replace(s, "<F>", ""))
    s = Replace(s, "{{", VBA.ChrW(9492))
    s = Replace(s, "}}", VBA.ChrW(9496))
    Dim k As Integer
    For k = 1 To Len(s)
      Select Case VBA.Mid(s, k, 1)
        Case VBA.ChrW(9492)
          Selection.TypeText Text:="{"
        Case VBA.ChrW(9496)
          Selection.TypeText Text:="}"
        Case "{"
          Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
          Selection.TypeBackspace
          Selection.Delete Unit:=wdCharacter, Count:=1
        Case "}"
          Selection.MoveRight Unit:=wdCharacter, Count:=1
        Case Else
          Selection.TypeText Text:=VBA.Mid(s, k, 1)
      End Select
    Next k
  Else
    Selection.TypeText Text:=VBA.Trim(s)
  End If
End Sub
