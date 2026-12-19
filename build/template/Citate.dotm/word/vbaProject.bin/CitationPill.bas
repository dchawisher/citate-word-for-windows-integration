Attribute VB_Name = "CitationPill"
Option Explicit
Option Private Module

#If VBA7 Then

' A Word-thread dialog with a native single-line EDIT. The Windows dialog
' manager handles input, selection, clipboard, IME, Enter and Esc. No hooks,
' keyboard translation, polling or asynchronous character forwarding.
Private Type DialogTemplate
    style As Long
    exStyle As Long
    controlCount As Integer
    x As Integer
    y As Integer
    cx As Integer
    cy As Integer
    menu As Integer
    windowClass As Integer
    title As Integer
End Type

Private Type Rect
    left As Long
    top As Long
    right As Long
    bottom As Long
End Type

Private Type MonitorInfo
    size As Long
    monitor As Rect
    work As Rect
    flags As Long
End Type

Private Declare PtrSafe Function DialogBoxIndirectParamW Lib "user32" (ByVal instance As LongPtr, _
    template As DialogTemplate, ByVal parent As LongPtr, ByVal callback As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function EndDialog Lib "user32" (ByVal hwnd As LongPtr, ByVal result As LongPtr) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function MonitorFromRect Lib "user32" (bounds As Rect, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoW Lib "user32" (ByVal monitor As LongPtr, info As MonitorInfo) As Long
#If Win64 Then
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" (ByVal hwnd As LongPtr, ByVal index As Long, _
    ByVal value As LongPtr) As LongPtr
#Else
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" Alias "SetWindowLongW" (ByVal hwnd As LongPtr, _
    ByVal index As Long, ByVal value As LongPtr) As LongPtr
#End If
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal after As LongPtr, _
    ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function CreateWindowExW Lib "user32" (ByVal exStyle As Long, ByVal className As LongPtr, _
    ByVal title As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal w As Long, _
    ByVal h As Long, ByVal parent As LongPtr, ByVal controlID As LongPtr, ByVal instance As LongPtr, _
    ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function SetFocus Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDlgItemTextW Lib "user32" (ByVal hwnd As LongPtr, ByVal controlID As Long, _
    ByVal buffer As LongPtr, ByVal capacity As Long) As Long
Private Declare PtrSafe Function GetSysColorBrush Lib "user32" (ByVal index As Long) As LongPtr
Private Declare PtrSafe Function GetSysColor Lib "user32" (ByVal index As Long) As Long
Private Declare PtrSafe Function SetTextColor Lib "gdi32" (ByVal dc As LongPtr, ByVal color As Long) As Long
Private Declare PtrSafe Function SetBkColor Lib "gdi32" (ByVal dc As LongPtr, ByVal color As Long) As Long
Private Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, _
    ByVal x2 As Long, ByVal y2 As Long, ByVal rx As Long, ByVal ry As Long) As LongPtr
Private Declare PtrSafe Function SetWindowRgn Lib "user32" (ByVal hwnd As LongPtr, ByVal region As LongPtr, _
    ByVal redraw As Long) As Long
Private Declare PtrSafe Function FillRgn Lib "gdi32" (ByVal dc As LongPtr, ByVal region As LongPtr, _
    ByVal brush As LongPtr) As Long
Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal height As Long, ByVal width As Long, _
    ByVal escapement As Long, ByVal orientation As Long, ByVal weight As Long, ByVal italic As Long, _
    ByVal underline As Long, ByVal strikeout As Long, ByVal charset As Long, ByVal precision As Long, _
    ByVal clipPrecision As Long, ByVal quality As Long, ByVal pitch As Long, ByVal face As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal obj As LongPtr) As Long
Private Declare PtrSafe Function OpenEventW Lib "kernel32" (ByVal access As Long, ByVal inherit As Long, _
    ByVal name As LongPtr) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal handle As LongPtr) As Long

Private Const WM_INITDIALOG = &H110
Private Const WM_COMMAND = &H111
Private Const WM_ACTIVATE = &H6
Private Const WM_CLOSE = &H10
Private Const WM_SETFONT = &H30
Private Const WM_CTLCOLORSTATIC = &H138
Private Const WM_CTLCOLORDLG = &H136
Private Const WM_ERASEBKGND = &H14
Private Const EN_CHANGE = &H300
Private Const ID_EDIT = 101
Private Const ID_OK = 1
Private Const ID_CANCEL = 2
Private Const COLOR_WINDOW = 5
Private Const COLOR_HOTLIGHT = 26
Private Const MAX_INPUT = 7999

' These values exist only for the synchronous lifetime of DialogBox.
Private Type PillState
    owner As LongPtr
    bounds As Rect
    dpiScale As Double
    font As LongPtr
    outline As LongPtr
    interior As LongPtr
    result As String
    closing As Boolean
End Type
Private pill As PillState

Public Function PillAvailable(ByVal processID As Long) As Boolean
    Dim handle As LongPtr
    handle = OpenEventW(&H100000, 0, StrPtr("Local\Citate.MacroPill.1." & processID))
    If handle <> 0 Then
        Call CloseHandle(handle)
        PillAvailable = True
    End If
End Function

' The connector stores canonical XML (v3) or JSON (v4), in numbered chunks.
' Stop before potentially large hereinafter/authority lists.
Public Function DocumentAllowsPill(ByVal doc As Document) As Boolean
    Dim data As String, part As String, i As Long
    On Error GoTo NoMoreChunks
    For i = 1 To 100
        part = doc.CustomDocumentProperties("ZOTERO_PREF_" & i).Value
        data = data & part
        If InStr(data, "</prefs>") Or InStr(data, """hereinafters"":") Then Exit For
    Next i
NoMoreChunks:
    DocumentAllowsPill = InStr(data, "<pref name=""inlineMacroCapture"" value=""false""") = 0 _
        And InStr(data, """inlineMacroCapture"":false") = 0 _
        And InStr(data, "<pref name=""fieldType"" value=""Bookmark""") = 0 _
        And InStr(data, """fieldType"":""Bookmark""") = 0
End Function

Private Function Px(ByVal value As Long) As Long
    Px = CLng(value * pill.dpiScale)
End Function

Private Sub PositionPill(ByVal hwnd As LongPtr)
    Dim info As MonitorInfo, x As Long, y As Long, w As Long, h As Long
    w = Px(284)
    h = Px(34)
    x = pill.bounds.left
    y = pill.bounds.bottom + Px(3)
    info.size = LenB(info)
    If GetMonitorInfoW(MonitorFromRect(pill.bounds, 2), info) Then
        If x + w > info.work.right Then x = info.work.right - w
        If x < info.work.left Then x = info.work.left
        If y + h > info.work.bottom Then y = pill.bounds.top - h - Px(3)
        If y < info.work.top Then y = info.work.top
    End If
    Call SetWindowPos(hwnd, 0, x, y, w, h, &H14) ' SWP_NOZORDER | SWP_NOACTIVATE
    pill.outline = CreateRoundRectRgn(0, 0, w + 1, h + 1, h, h)
    pill.interior = CreateRoundRectRgn(1, 1, w, h, h - 2, h - 2)
    Dim clip As LongPtr
    clip = CreateRoundRectRgn(0, 0, w + 1, h + 1, h, h)
    If SetWindowRgn(hwnd, clip, 0) = 0 Then Call DeleteObject(clip)
End Sub

Private Function DialogProc(ByVal hwnd As LongPtr, ByVal msg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim editor As LongPtr, prefix As LongPtr, hint As LongPtr
    Dim buffer As String, n As Long
    On Error GoTo Failed
    ' EndDialog sends WA_INACTIVE synchronously. A second EndDialog would
    ' overwrite the result of Enter or the literal backslash shortcut.
    If pill.closing Then Exit Function
    Select Case msg
        Case WM_INITDIALOG
            ' Assign Word as owner here so the dialog manager leaves it enabled.
            ' Clicking the document can then deactivate and dismiss the pill.
            Call SetWindowLongPtrW(hwnd, -8, pill.owner) ' GWLP_HWNDPARENT
            Call PositionPill(hwnd)
            pill.font = CreateFontW(-Px(16), 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, StrPtr("Consolas"))
            Const child As Long = &H50000000 ' WS_CHILD | WS_VISIBLE
            prefix = CreateWindowExW(0, StrPtr("STATIC"), StrPtr("\"), child, _
                Px(12), Px(8), Px(11), Px(21), hwnd, 102, 0, 0)
            editor = CreateWindowExW(0, StrPtr("EDIT"), 0, child Or &H10080, _
                Px(24), Px(8), Px(228), Px(21), hwnd, ID_EDIT, 0, 0) ' tab stop, auto-scroll
            hint = CreateWindowExW(0, StrPtr("STATIC"), StrPtr(ChrW(&H21B5)), child, _
                Px(258), Px(8), Px(16), Px(21), hwnd, 103, 0, 0)
            If editor = 0 Then GoTo Failed
            Call SendMessageW(prefix, WM_SETFONT, pill.font, 0)
            Call SendMessageW(hint, WM_SETFONT, pill.font, 0)
            Call SendMessageW(editor, WM_SETFONT, pill.font, 0)
            Call SendMessageW(editor, &HC5, MAX_INPUT, 0) ' EM_SETLIMITTEXT
            Call SendMessageW(editor, &H1501, 1, StrPtr("Citation macro")) ' EM_SETCUEBANNER
            Call SetFocus(editor)
            Exit Function ' FALSE: focus was set explicitly
        Case WM_CTLCOLORSTATIC
            Call SetTextColor(wParam, GetSysColor(COLOR_HOTLIGHT))
            Call SetBkColor(wParam, GetSysColor(COLOR_WINDOW))
            DialogProc = GetSysColorBrush(COLOR_WINDOW)
            Exit Function
        Case WM_ERASEBKGND
            If pill.interior = 0 Or pill.outline = 0 Then Exit Function
            Call FillRgn(wParam, pill.outline, GetSysColorBrush(COLOR_HOTLIGHT))
            Call FillRgn(wParam, pill.interior, GetSysColorBrush(COLOR_WINDOW))
        Case WM_CTLCOLORDLG
            DialogProc = GetSysColorBrush(COLOR_WINDOW)
            Exit Function
        Case WM_ACTIVATE
            If (wParam And &HFFFF&) <> 0 Then Exit Function
            pill.closing = True
            Call EndDialog(hwnd, ID_CANCEL)
        Case WM_CLOSE
            pill.closing = True
            Call EndDialog(hwnd, ID_CANCEL)
        Case WM_COMMAND
            Select Case wParam And &HFFFF&
                Case ID_EDIT
                    If (wParam \ 65536) <> EN_CHANGE Then Exit Function
                    buffer = String$(3, vbNullChar)
                    n = GetDlgItemTextW(hwnd, ID_EDIT, StrPtr(buffer), 3)
                    If n <> 1 Or Left$(buffer, 1) <> "\" Then Exit Function
                    pill.result = "\"
                    pill.closing = True
                    Call EndDialog(hwnd, ID_OK)
                Case ID_OK
                    buffer = String$(MAX_INPUT + 1, vbNullChar)
                    n = GetDlgItemTextW(hwnd, ID_EDIT, StrPtr(buffer), Len(buffer))
                    If n > 0 Then pill.result = "\" & Left$(buffer, n)
                    pill.closing = True
                    Call EndDialog(hwnd, ID_OK)
                Case ID_CANCEL
                    pill.closing = True
                    Call EndDialog(hwnd, ID_CANCEL)
                Case Else
                    Exit Function
            End Select
        Case Else
            Exit Function
    End Select
    DialogProc = 1
    Exit Function
Failed:
    pill.closing = True
    Call EndDialog(hwnd, -1)
End Function

Public Function ReadCitationPill(ByVal owner As LongPtr, ByVal x As Long, ByVal y As Long, ByVal h As Long) As String
    Dim template As DialogTemplate, result As LongPtr, emptyState As PillState
    If pill.owner <> 0 Then Exit Function
    On Error GoTo CleanUp
    ReadCitationPill = "\" ' Failed creation leaves ordinary typing intact
    pill.owner = owner
    If pill.owner = 0 Then GoTo CleanUp
    pill.dpiScale = GetDpiForWindow(pill.owner) / 96
    If pill.dpiScale <= 0 Then pill.dpiScale = 1
    pill.bounds.left = x
    pill.bounds.right = x + 1
    pill.bounds.top = y
    pill.bounds.bottom = y + h
    template.style = &H80000000 ' WS_POPUP
    template.exStyle = &H80 ' WS_EX_TOOLWINDOW
    result = DialogBoxIndirectParamW(0, template, 0, AddressOf DialogProc, 0)
    If result = ID_OK Then ReadCitationPill = pill.result
    If result = ID_CANCEL Then ReadCitationPill = ""
CleanUp:
    On Error Resume Next
    If pill.font <> 0 Then Call DeleteObject(pill.font)
    If pill.interior <> 0 Then Call DeleteObject(pill.interior)
    If pill.outline <> 0 Then Call DeleteObject(pill.outline)
    pill = emptyState
End Function
#End If
