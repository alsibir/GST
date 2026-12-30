Attribute VB_Name = "MouseScroll"
' Назначение — Прокрутка элементов пользовательских форм колесом мыши.
' Вход — Зарегистрированная форма, элемент под указателем и сообщение мыши.
' Обработка — Устанавливает и снимает обработчик Windows, определяет адресата события и величину
'   прокрутки с учётом типа элемента и клавиш.
' Выход — Изменяется положение прокрутки или масштаб поддерживаемого объекта.
Option Explicit
Option Private Module
#If Mac Then
    Public Function EnableMouseScroll(ByVal uForm As MSForms.UserForm _
                                    , Optional ByVal passScrollToParentAtMargins As Boolean = True _
                                    , Optional ByVal useShiftForPerpendicularScroll As Boolean = True _
                                    , Optional ByVal useCtrlToZoom As Boolean = True) As Boolean
    End Function
    Public Sub DisableMouseScroll(ByVal uForm As MSForms.UserForm): End Sub
    Public Sub SetHoveredControl(ByVal moCtrl As MouseOverControl): End Sub
    Public Sub ProcessMouseData(): End Sub
#Else
Private Type POINTAPI
    x As Long
    y As Long
End Type
#If VBA7 Then
    Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hHook As LongPtr, ByVal ncode As Long, ByVal wParam As LongPtr, lParam As Any) As LongPtr
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As LongPtr)
    Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hwnd As LongPtr, ByVal lpString As String, ByVal cch As Long) As Long
    Private Declare PtrSafe Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthA" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function IsChild Lib "user32" (ByVal hWndParent As LongPtr, ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function IsWindowEnabled Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
    Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
    Private Declare PtrSafe Function ShowWindowAsync Lib "user32" (ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
    Private Declare PtrSafe Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
    Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As LongPtr) As Long
    #If Win64 Then
        Private Declare PtrSafe Function WindowFromPoint Lib "user32" (ByVal Point As LongLong) As LongPtr
    #Else
        Private Declare PtrSafe Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As LongPtr
    #End If
#Else
    Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal ncode As Long, ByVal wParam As Long, lParam As Any) As Long
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
    Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare Function GetForegroundWindow Lib "user32" () As Long
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hwnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
    Private Declare Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthA" (ByVal hwnd As Long) As Long
    Private Declare Function IsChild Lib "user32" (ByVal hWndParent As Long, ByVal hwnd As Long) As Long
    Private Declare Function IsWindow Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function IsWindowEnabled Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByVal hwnd As Long) As Long
    Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
    Private Declare Function ShowWindowAsync Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
    Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
    Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
    Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
#End If
#If VBA7 = 0 Then
    Private Enum LongPtr
        [_]
    End Enum
#End If
#If Win64 Then
    Private Const PTR_SIZE As Long = 8
    Private Type LLTemplate
        ll As LongLong
    End Type
    Private Const vbLongPtr As Long = vbLongLong
#Else
    Private Const PTR_SIZE As Long = 4
    Private Const vbLongLong As Long = 20
    Private Const vbLongPtr As Long = vbLong
#End If
Private Const WH_MOUSE As Long = 7
Private Type MOUSEHOOKSTRUCT
    pt As POINTAPI
    hwnd As LongPtr
    wHitTestCode As Long
    dwExtraInfo As LongPtr
End Type
Private Const HC_ACTION As Long = 0
Private Const HC_NOREMOVE As Long = 3
Private Const WM_MOUSEMOVE As Long = &H200
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const WM_LBUTTONDBLCLK = &H203
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_RBUTTONDBLCLK = &H206
Private Const WM_MBUTTONDOWN = &H207
Private Const WM_MBUTTONUP = &H208
Private Const WM_MBUTTONDBLCLK = &H209
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WM_XBUTTONDOWN As Long = &H20B
Private Const WM_XBUTTONUP As Long = &H20C
Private Const WM_XBUTTONDBLCLK As Long = &H20D
Private Const WM_MOUSEHWHEEL As Long = &H20E
Private Type MOUSEHOOKSTRUCTEX
    tagMOUSEHOOKSTRUCT As MOUSEHOOKSTRUCT
    mouseData As Long
End Type
Private Const WHEEL_DELTA As Long = 120
Private Const SPI_GETWHEELSCROLLLINES As Long = &H68
Private Type SCROLL_AMOUNT
    lines As Single
    pages As Single
End Type
Private m_hHookMouse As LongPtr
Private m_hWndAllForms As New Collection
Private m_controls As New Collection
Private m_options As New Collection
Private m_lastHoveredControl As MouseOverControl
Private m_needsActivation As Boolean
Private m_needsHooking As Boolean
Private m_lastCombo As MSForms.ComboBox
Private m_isLastComboOn As Boolean
Private Enum CONTROL_TYPE
    ctNone = 0
    ctCombo = 1
    ctList = 2
    ctFrame = 3
    ctPage = 4
    ctMulti = 5
    ctForm = 6
    ctText = 7
    ctOther = 8
End Enum
Private Enum SCROLL_ACTION
    saScrollY = 1
    saScrollX = 2
    saZoom = 3
End Enum
Private Enum SCROLL_OPTIONS
    soNone = 0
    soPassScrollToParentAtMargins = 1
    soUseShiftForPerpendicularScroll = 2
    soUseCtrlToZoom = 4
End Enum
Private m_lastSO As SCROLL_OPTIONS
Private m_ncode As Long
Private m_wParam As Long
Private m_lParam As MOUSEHOOKSTRUCTEX
Public Function EnableMouseScroll(ByVal uForm As MSForms.UserForm _
                                , Optional ByVal passScrollToParentAtMargins As Boolean = True _
                                , Optional ByVal useShiftForPerpendicularScroll As Boolean = True _
                                , Optional ByVal useCtrlToZoom As Boolean = True) As Boolean
    If uForm Is Nothing Then Exit Function
    If Not HookMouse Then Exit Function
    AddForm uForm, passScrollToParentAtMargins _
                 , useShiftForPerpendicularScroll _
                 , useCtrlToZoom
    ResetLast
    EnableMouseScroll = True
End Function
Public Sub DisableMouseScroll(ByVal uForm As MSForms.UserForm)
    RemoveForm GetFormHandle(uForm)
    ResetLast
End Sub
Private Sub ResetLast()
    Set m_lastHoveredControl = Nothing
    Set m_lastCombo = Nothing
End Sub
Private Function HookMouse() As Boolean
    If m_hHookMouse <> 0 Then
        HookMouse = True
        Exit Function
    End If
    m_hHookMouse = SetWindowsHookEx(WH_MOUSE, GetCallbackPtr(), 0, GetCurrentThreadId())
    HookMouse = (m_hHookMouse <> 0)
End Function
Private Function GetCallbackPtr() As LongPtr
    sIn 0
    GetCallbackPtr = VBA.Int(AddressOf MouseProc)
    #If Win64 Then
        Const asmRetOffset As Long = 89
        CopyMemory ByVal GetCallbackPtr + asmRetOffset, 0, 1
    #End If
End Function
Private Sub UnHookMouse()
    If m_hHookMouse <> 0 Then
        UnhookWindowsHookEx m_hHookMouse
        m_hHookMouse = 0
        Set m_hWndAllForms = Nothing
        Set m_controls = Nothing
        Set m_options = Nothing
        Set m_lastHoveredControl = Nothing
        Set m_lastCombo = Nothing
    End If
End Sub
Private Function MouseProc(ByVal ncode As Long _
                         , ByVal wParam As Long _
                         , ByRef lParam As MOUSEHOOKSTRUCTEX) As LongPtr
    Dim asyncClass As MouseOverControl: Set asyncClass = New MouseOverControl
    asyncClass.IsAsyncCallback = True
    m_ncode = ncode
    m_wParam = wParam
    m_lParam = lParam
    UnhookWindowsHookEx m_hHookMouse
    m_hHookMouse = 0
    MouseProc = CallNextHookEx(0, ncode, wParam, ByVal lParam)
End Function
Private Sub AddForm(ByVal uForm As MSForms.UserForm _
                  , ByVal passScrollAtMargins As Boolean _
                  , ByVal useShiftForPerpendicularScroll As Boolean _
                  , ByVal useCtrlToZoom As Boolean)
    Dim hWndForm As LongPtr
    Dim keyValue As String
    Dim so As SCROLL_OPTIONS
    hWndForm = GetFormHandle(uForm)
    keyValue = CStr(hWndForm)
    If CollectionHasKey(m_hWndAllForms, keyValue) Then
        m_controls.Remove keyValue
        m_options.Remove keyValue
    Else
        m_hWndAllForms.Add hWndForm, keyValue
    End If
    If passScrollAtMargins Then so = so Or soPassScrollToParentAtMargins
    If useShiftForPerpendicularScroll Then so = so Or soUseShiftForPerpendicularScroll
    If useCtrlToZoom Then so = so Or soUseCtrlToZoom
    m_options.Add so, keyValue
    Dim subControls As Collection
    Set subControls = New Collection
    m_controls.Add subControls, keyValue
    Dim frmCtrl As MSForms.control
    For Each frmCtrl In uForm.Controls
        subControls.Add MouseOverControl.CreateFromControl(frmCtrl, hWndForm)
    Next frmCtrl
    subControls.Add MouseOverControl.CreateFromForm(uForm, hWndForm), keyValue
End Sub
Private Function MouseOverControl() As MouseOverControl
    Static moc As MouseOverControl
    If moc Is Nothing Then Set moc = New MouseOverControl
    Set MouseOverControl = moc
End Function
Private Sub RemoveForm(ByVal hWndForm As LongPtr)
    If CollectionHasKey(m_hWndAllForms, hWndForm) Then
        Dim keyValue As String: keyValue = CStr(hWndForm)
        m_hWndAllForms.Remove keyValue
        m_controls.Remove keyValue
        m_options.Remove keyValue
    End If
    If m_hWndAllForms.Count = 0 Then UnHookMouse
End Sub
Private Sub RemoveDestroyedForms()
    Dim v As Variant
    For Each v In m_hWndAllForms
        If CBool(IsWindow(v)) Then
            Dim s As String:      s = CStr(v)
            Dim iUnk As IUnknown: Set iUnk = m_controls(s)(s).GetControl
            Dim ptr As LongPtr:   ptr = ObjPtr(iUnk)
            Dim refCount As Long
            Static memValue As Variant
            Static remoteVT As Variant
            Const VT_BYREF As Long = &H4000
            Set iUnk = Nothing
            If IsEmpty(memValue) Then
                remoteVT = VarPtr(memValue)
                CopyMemory remoteVT, vbInteger + VT_BYREF, 2
            End If
            memValue = ptr + PTR_SIZE
            RemoteAssign remoteVT, vbLong + VT_BYREF, refCount, memValue
            If refCount = 2 Then RemoveForm v
        Else
            RemoveForm v
        End If
    Next v
End Sub
Private Sub RemoteAssign(ByRef remoteVT As Variant, _
                         ByVal newVT As VbVarType, _
                         ByRef targetVariable As Variant, _
                         ByRef newValue As Variant)
    remoteVT = newVT
    targetVariable = newValue
    remoteVT = vbLongPtr
End Sub
Private Function CollectionHasKey(ByVal coll As Collection _
                                , ByVal keyValue As String) As Boolean
    On Error Resume Next
    coll.Item keyValue
    CollectionHasKey = (Err.Number = 0)
    On Error GoTo 0
End Function
Public Sub SetHoveredControl(ByVal moCtrl As MouseOverControl)
    Set m_lastHoveredControl = moCtrl
    On Error Resume Next
    m_lastSO = m_options(CStr(moCtrl.FormHandle))
    On Error GoTo 0
    If m_needsActivation Then
        Const SW_SHOW As Long = 5
        ShowWindowAsync moCtrl.FormHandle, SW_SHOW
        m_needsActivation = False
        m_needsHooking = True
    End If
    If m_needsHooking Then
        HookMouse
        m_needsHooking = False
    End If
End Sub
Private Sub UpdateLastCombo()
    On Error Resume Next
    Set m_lastCombo = m_lastHoveredControl.GetControl
    On Error GoTo 0
    If Not m_lastCombo Is Nothing Then
        m_isLastComboOn = (m_lastCombo.TopIndex >= 0)
    End If
End Sub
Public Sub ProcessMouseData()
    RemoveDestroyedForms
    If m_hWndAllForms.Count = 0 Then
        UnHookMouse
        Exit Sub
    End If
    If m_lastHoveredControl Is Nothing Then GoTo DelayHookAsync
    Dim fHWnd As LongPtr: fHWnd = m_lastHoveredControl.FormHandle
    If Not CBool(IsWindowEnabled(fHWnd)) Then GoTo DelayHookAsync
    UpdateLastCombo
    If Not m_isLastComboOn Then
        Dim pHWnd As LongPtr: pHWnd = GetWindowUnderCursor()
        Dim className As String: className = VBA.Space(&HFF)
        If IsChild(fHWnd, pHWnd) = 0 Then GoTo DelayHookAsync
        className = VBA.Left(className, GetClassName(pHWnd, className, Len(className)))
        If Not (className Like "F3 Server*") Then GoTo DelayHookAsync
    End If
    If m_wParam = WM_MOUSEWHEEL Or m_wParam = WM_MOUSEHWHEEL Then
        Dim scrollAmount As SCROLL_AMOUNT
        Dim scrollAction As SCROLL_ACTION
        scrollAmount = GetScrollAmount(GetWheelDelta(m_lParam.mouseData))
        scrollAction = GetScrollAction(yWheel:=(m_wParam = WM_MOUSEWHEEL))
        If m_isLastComboOn Then
            m_lastSO = m_lastSO And Not soPassScrollToParentAtMargins
            Call ScrollY(m_lastCombo, scrollAmount)
        Else
            Select Case scrollAction
            Case saScrollY
                Call ScrollY(m_lastHoveredControl.GetControl, scrollAmount)
            Case saScrollX
                If m_isLastComboOn Then GoTo DelayHookAsync
                Call ScrollX(m_lastHoveredControl.GetControl, scrollAmount)
            Case saZoom
                If m_isLastComboOn Then GoTo DelayHookAsync
                Call Zoom(m_lastHoveredControl.GetControl, scrollAmount)
            End Select
        End If
    Else
        Static lastX As Single
        Static lastY As Single
        Const sLines As Long = 3
        Const VK_MBUTTON As Long = &H4
        If m_wParam = WM_MBUTTONDOWN Then
            lastX = m_lParam.tagMOUSEHOOKSTRUCT.pt.x
            lastY = m_lParam.tagMOUSEHOOKSTRUCT.pt.y
        End If
        If GetKeyState(VK_MBUTTON) And &H8000 Then
            If IsShiftKeyDown() Then
                scrollAmount.lines = sLines * Sgn(lastX - m_lParam.tagMOUSEHOOKSTRUCT.pt.x)
                If m_isLastComboOn Then GoTo DelayHookAsync
                Call ScrollX(m_lastHoveredControl.GetControl, scrollAmount)
            Else
                scrollAmount.lines = sLines * Sgn(lastY - m_lParam.tagMOUSEHOOKSTRUCT.pt.y)
                Call ScrollY(m_lastHoveredControl.GetControl, scrollAmount)
            End If
            lastX = m_lParam.tagMOUSEHOOKSTRUCT.pt.x
            lastY = m_lParam.tagMOUSEHOOKSTRUCT.pt.y
        End If
        If m_wParam = WM_XBUTTONDOWN Then
            Const HIGH_VALUE  As Single = 10000000
            If m_lParam.mouseData = &H20000 Then
                scrollAmount.lines = HIGH_VALUE
                ScrollY m_lastHoveredControl.GetControl, scrollAmount
            ElseIf m_lParam.mouseData = &H10000 Then
                scrollAmount.lines = -HIGH_VALUE
                ScrollY m_lastHoveredControl.GetControl, scrollAmount
            End If
        End If
    End If
    DoEvents
    Const VBELabel As String = "Microsoft Visual Basic for Applications*"
    Dim foreHWnd As LongPtr: foreHWnd = GetForegroundWindow()
    If foreHWnd <> fHWnd Then
        m_needsActivation = GetWindowCaption(foreHWnd) Like VBELabel
    End If
    If Not m_needsActivation Then HookMouse
Exit Sub
DelayHookAsync:
    m_needsHooking = True
End Sub
Private Function GetWindowCaption(ByVal hwnd As LongPtr) As String
    Dim bufferLength As Long: bufferLength = GetWindowTextLength(hwnd)
    GetWindowCaption = VBA.Space(bufferLength)
    GetWindowText hwnd, GetWindowCaption, bufferLength + 1
End Function
Private Function GetScrollAction(ByVal yWheel As Boolean) As SCROLL_ACTION
    If yWheel Then
        If IsShiftKeyDown() And CBool(m_lastSO And soUseShiftForPerpendicularScroll) Then
            GetScrollAction = saScrollX
        ElseIf IsControlKeyDown() And CBool(m_lastSO And soUseCtrlToZoom) Then
            GetScrollAction = saZoom
        Else
            GetScrollAction = saScrollY
        End If
    Else
        If IsShiftKeyDown() And CBool(m_lastSO And soUseShiftForPerpendicularScroll) Then
            GetScrollAction = saScrollY
        ElseIf IsControlKeyDown() And CBool(m_lastSO And soUseCtrlToZoom) Then
            GetScrollAction = saZoom
        Else
            GetScrollAction = saScrollX
        End If
    End If
End Function
Private Function GetWheelDelta(ByVal dwMouseData As Long) As Integer
    GetWheelDelta = HiWord(dwMouseData)
End Function
Private Function HiWord(ByVal dWord As Long) As Integer
    HiWord = VBA.Int(dWord / &H10000)
End Function
Private Function GetScrollAmount(ByVal scrollValue As Integer) As SCROLL_AMOUNT
    Dim systemScrollLines As Long: systemScrollLines = GetUserScrollLines()
    Dim scrollAmount As SCROLL_AMOUNT
    If systemScrollLines = -1 Then
        scrollAmount.pages = scrollValue / WHEEL_DELTA
    Else
        scrollAmount.lines = scrollValue / WHEEL_DELTA * systemScrollLines
    End If
    GetScrollAmount = scrollAmount
End Function
Private Function GetUserScrollLines() As Long
    Dim result As Long: result = 3
    SystemParametersInfo SPI_GETWHEELSCROLLLINES, 0, result, 0
    GetUserScrollLines = result
End Function
Private Sub ScrollY(ByVal ctrl As Object, ByRef scrollAmount As SCROLL_AMOUNT)
    Const scrollPointsPerLine As Single = 6
    Dim ctrlType As CONTROL_TYPE: ctrlType = GetControlType(ctrl)
    Select Case ctrlType
        Case ctNone
            Exit Sub
        Case ctCombo, ctList
            Call ListScrollY(ctrl, scrollAmount, ctrlType)
        Case ctFrame, ctPage, ctMulti, ctForm
            If ctrlType = ctMulti Then
                Set ctrl = ctrl.SelectedItem
                ctrlType = ctPage
            End If
            Dim lastScrollTop As Single
            Dim newScrollTop As Single
            Dim maxScroll As Single
            On Error Resume Next
            lastScrollTop = ctrl.ScrollTop
            If Err.Number <> 0 Then
                Err.Clear
                Exit Sub
            End If
            On Error GoTo 0
            newScrollTop = lastScrollTop _
                - scrollAmount.lines * scrollPointsPerLine _
                - scrollAmount.pages * ctrl.InsideHeight
            maxScroll = ctrl.ScrollHeight - ctrl.InsideHeight
            If newScrollTop > maxScroll Then newScrollTop = maxScroll
            If newScrollTop < 0 Then newScrollTop = 0
            If ctrl.ScrollTop <> newScrollTop Then
                ctrl.ScrollTop = newScrollTop
                If ctrlType = ctForm Then ctrl.Repaint
            End If
            If m_lastSO And soPassScrollToParentAtMargins Then
                If ctrl.ScrollTop = lastScrollTop And ctrlType <> ctForm Then
                    If ctrlType = ctPage Then Set ctrl = ctrl.Parent
                    Call ScrollY(ctrl.Parent, scrollAmount)
                End If
            End If
        Case ctText
            Call TBoxScrollY(ctrl, scrollAmount)
        Case Else
            Dim parentCtrlType As CONTROL_TYPE
            On Error Resume Next
            parentCtrlType = GetControlType(ctrl.Parent)
            On Error GoTo 0
            If parentCtrlType <> ctNone Then ScrollY ctrl.Parent, scrollAmount
    End Select
End Sub
Private Sub ListScrollY(ByVal ctrl As Object _
                      , ByRef scrollAmount As SCROLL_AMOUNT _
                      , ByVal ctrlType As CONTROL_TYPE)
    Dim lastTopIndex As Long: lastTopIndex = ctrl.TopIndex
    Dim newTopIndex As Long
    If scrollAmount.lines <> 0 Then
        newTopIndex = lastTopIndex - scrollAmount.lines
    Else
        Dim linesPerPage As Long
        If ctrlType = ctCombo Then
            linesPerPage = ctrl.ListRows
        Else
            ctrl.TopIndex = ctrl.ListCount - 1
            linesPerPage = VBA.Int(ctrl.ListCount - ctrl.TopIndex)
            ctrl.TopIndex = lastTopIndex
        End If
        newTopIndex = lastTopIndex - scrollAmount.pages * linesPerPage
    End If
    If newTopIndex < 0 Then
        newTopIndex = 0
    ElseIf newTopIndex >= ctrl.ListCount Then
        newTopIndex = ctrl.ListCount - 1
    End If
    On Error Resume Next
    If lastTopIndex <> newTopIndex Then ctrl.TopIndex = newTopIndex
    If Err.Number <> 0 Then
        Err.Clear
        Call ScrollY(ctrl.Parent, scrollAmount)
        Exit Sub
    End If
    On Error GoTo 0
    If m_lastSO And soPassScrollToParentAtMargins Then
        If ctrl.TopIndex = lastTopIndex Then
            Call ScrollY(ctrl.Parent, scrollAmount)
        End If
    End If
End Sub
Private Sub TBoxScrollY(ByVal tbox As MSForms.TextBox _
                      , ByRef scrollAmount As SCROLL_AMOUNT)
    If Not tbox.MultiLine Then
        ScrollY tbox.Parent, scrollAmount
        Exit Sub
    End If
    tbox.SetFocus
    Dim selectionStart As Long:  selectionStart = tbox.SelStart
    Dim selectionLength As Long: selectionLength = tbox.SelLength
    Dim startY As Long:          startY = tbox.CurY
    Dim startLine As Long:       startLine = tbox.CurLine
    With tbox
        .CurLine = 0
        .CurY = 0
        Dim minY As Long:  minY = .CurY
        Dim currY As Long: currY = minY
        Dim lastY As Long
        Dim i As Long
        For i = 1 To .LineCount - 1
            lastY = currY
            .CurLine = i
            currY = .CurY
            If currY = lastY Then Exit For
        Next i
        Dim linesPerPage As Long: linesPerPage = i - 1
        If (linesPerPage = 0) Or (linesPerPage = .LineCount - 1) Then
            tbox.SelStart = selectionStart
            tbox.SelLength = selectionLength
            ScrollY tbox.Parent, scrollAmount
            Exit Sub
        End If
        .CurLine = .LineCount - 1
        Dim lastSelStart As Long: lastSelStart = .SelStart
        .CurLine = 0
        .visible = False
        .SelStart = lastSelStart
        .SelLength = 0
        .visible = True
        .SetFocus
        Dim bottomY As Long: bottomY = .CurY
        Dim hmPerLine As Single
        Dim topAdjust As Long
        .CurLine = .LineCount - 1
        .visible = False
        .SelStart = 0
        .SelLength = 0
        .visible = True
        .SetFocus
        If bottomY > minY Then
            hmPerLine = (bottomY - minY) / (.LineCount - 1)
        Else
            hmPerLine = (minY - .CurY) / (.LineCount - linesPerPage - 1)
            minY = VBA.Int(bottomY - hmPerLine * (.LineCount - 1))
        End If
        If hmPerLine = 0 Then Exit Sub
        topAdjust = .CurY - minY + (.LineCount - linesPerPage - 1) * hmPerLine
        If Abs(topAdjust) = 1 Then topAdjust = 0
    End With
    If startY > tbox.LineCount * hmPerLine Then startY = startY - topAdjust
    Dim deltaLines As Long
    If scrollAmount.lines <> 0 Then
        deltaLines = -scrollAmount.lines
    Else
        deltaLines = -scrollAmount.pages * VBA.Int(linesPerPage)
    End If
    Dim topLine As Long: topLine = startLine - (startY - minY) / hmPerLine
    Dim newline As Long: newline = topLine + deltaLines
    If newline < 0 Then
        newline = 0
    ElseIf newline >= tbox.LineCount Then
        newline = tbox.LineCount - 1
    End If
    tbox.CurLine = newline
    tbox.visible = False
    tbox.SelStart = selectionStart
    tbox.SelLength = selectionLength
    tbox.visible = True
    If Abs(startLine - newline - linesPerPage) < 2 Then GetParent(tbox).Repaint
    tbox.SetFocus
    If m_lastSO And soPassScrollToParentAtMargins Then
        currY = tbox.CurY
        If currY > tbox.LineCount * hmPerLine Then currY = currY - topAdjust
        If Abs(currY - startY) < 2 Then ScrollY tbox.Parent, scrollAmount
    End If
End Sub
Private Function GetParent(ByVal tbox As MSForms.TextBox) As Object
    Dim P As Object: Set P = tbox.Parent
    Dim o As Object
    On Error Resume Next
    Do
        Set o = Nothing
        Set o = P.Parent
        If Not o Is Nothing Then Set P = o
    Loop Until o Is Nothing
    On Error GoTo 0
    Set GetParent = P
End Function
Private Sub ScrollX(ByVal ctrl As Object, ByRef scrollAmount As SCROLL_AMOUNT)
    Const scrollPointsPerColumn As Single = 15
    Dim ctrlType As CONTROL_TYPE: ctrlType = GetControlType(ctrl)
    Select Case ctrlType
        Case ctNone
            Exit Sub
        Case ctList
            Call ListScrollX(ctrl, scrollAmount)
        Case ctFrame, ctPage, ctMulti, ctForm
            If ctrlType = ctMulti Then
                Set ctrl = ctrl.SelectedItem
                ctrlType = ctPage
            End If
            Dim lastScrollLeft As Single
            Dim newScrollLeft As Single
            Dim maxScroll As Single
            On Error Resume Next
            lastScrollLeft = ctrl.ScrollLeft
            If Err.Number <> 0 Then
                Err.Clear
                Exit Sub
            End If
            On Error GoTo 0
            newScrollLeft = lastScrollLeft _
                - scrollAmount.lines * scrollPointsPerColumn _
                - scrollAmount.pages * ctrl.InsideWidth
            maxScroll = ctrl.ScrollWidth - ctrl.InsideWidth
            If newScrollLeft > maxScroll Then newScrollLeft = maxScroll
            If newScrollLeft < 0 Then newScrollLeft = 0
            If ctrl.ScrollLeft <> newScrollLeft Then
                ctrl.ScrollLeft = newScrollLeft
                If ctrlType = ctForm Then ctrl.Repaint
            End If
            If m_lastSO And soPassScrollToParentAtMargins Then
                If ctrl.ScrollLeft = lastScrollLeft And ctrlType <> ctForm Then
                    If ctrlType = ctPage Then Set ctrl = ctrl.Parent
                    ScrollX ctrl.Parent, scrollAmount
                End If
            End If
        Case Else
            Dim parentCtrlType As CONTROL_TYPE
            On Error Resume Next
            parentCtrlType = GetControlType(ctrl.Parent)
            On Error GoTo 0
            If parentCtrlType <> ctNone Then ScrollX ctrl.Parent, scrollAmount
    End Select
End Sub
Private Sub ListScrollX(ByVal lbox As MSForms.control _
                      , ByRef scrollAmount As SCROLL_AMOUNT)
    Const WM_KEYDOWN As Long = &H100
    Const VK_LEFT = &H25
    Const VK_RIGHT = &H27
    Const colsPerPage As Long = 15
    Dim msgCount As Long
    msgCount = scrollAmount.lines + scrollAmount.pages * colsPerPage
    lbox.SetFocus
    If msgCount > 0 Then
        PostMessage lbox.[_GethWnd], WM_KEYDOWN, VK_LEFT, 0
    Else
        Dim i As Long
        For i = 1 To Math.Abs(msgCount)
            PostMessage lbox.[_GethWnd], WM_KEYDOWN, VK_RIGHT, 0
        Next i
    End If
End Sub
Private Sub Zoom(ByVal ctrl As Object, ByRef scrollAmount As SCROLL_AMOUNT)
    Const minZoom As Integer = 10
    Const maxZoom As Integer = 400
    Dim ctrlType As CONTROL_TYPE: ctrlType = GetControlType(ctrl)
    Select Case ctrlType
        Case ctNone
            Exit Sub
        Case ctFrame, ctPage, ctMulti, ctForm
            If ctrlType = ctMulti Then
                Set ctrl = ctrl.SelectedItem
                ctrlType = ctPage
            End If
            Dim lastZoom As Single
            Dim newZoom As Single
            lastZoom = ctrl.Zoom
            newZoom = lastZoom + scrollAmount.lines * 5 + scrollAmount.pages * 25
            If newZoom > maxZoom Then newZoom = maxZoom
            If newZoom < minZoom Then newZoom = minZoom
            If lastZoom <> newZoom Then
                ctrl.Zoom = newZoom
                If ctrlType = ctForm Then ctrl.Repaint
            End If
            If m_lastSO And soPassScrollToParentAtMargins Then
                If ctrl.Zoom = lastZoom And ctrlType <> ctForm Then
                    If ctrlType = ctPage Then Set ctrl = ctrl.Parent
                    Zoom ctrl.Parent, scrollAmount
                End If
            End If
        Case Else
            Dim parentCtrlType As CONTROL_TYPE
            On Error Resume Next
            parentCtrlType = GetControlType(ctrl.Parent)
            On Error GoTo 0
            If parentCtrlType <> ctNone Then Zoom ctrl.Parent, scrollAmount
    End Select
End Sub
Private Function GetControlType(ByVal objControl As Object) As CONTROL_TYPE
    If objControl Is Nothing Then
        GetControlType = ctNone
        Exit Function
    End If
    Select Case TypeName(objControl)
        Case "ComboBox"
            GetControlType = ctCombo
        Case "Frame"
            GetControlType = ctFrame
        Case "ListBox"
            GetControlType = ctList
        Case "MultiPage"
            GetControlType = ctMulti
        Case "Page"
            GetControlType = ctPage
        Case "TextBox"
            GetControlType = ctText
        Case Else
            If TypeOf objControl Is MSForms.UserForm Then
                GetControlType = ctForm
            Else
                GetControlType = ctOther
            End If
    End Select
End Function
Private Function GetFormHandle(ByVal objForm As MSForms.UserForm) As LongPtr
    IUnknown_GetWindow objForm, VarPtr(GetFormHandle)
End Function
Private Function IsShiftKeyDown() As Boolean
    Const VK_SHIFT As Long = &H10
    IsShiftKeyDown = CBool(GetKeyState(VK_SHIFT) And &H8000)
End Function
Private Function IsControlKeyDown() As Boolean
    Const VK_CONTROL As Long = &H11
    IsControlKeyDown = CBool(GetKeyState(VK_CONTROL) And &H8000)
End Function
Private Function GetWindowUnderCursor() As LongPtr
    Dim pt As POINTAPI: GetCursorPos pt
    #If Win64 Then
        Dim llt As LLTemplate
        LSet llt = pt
        GetWindowUnderCursor = WindowFromPoint(llt.ll)
    #Else
        GetWindowUnderCursor = WindowFromPoint(pt.x, pt.y)
    #End If
End Function
#End If
