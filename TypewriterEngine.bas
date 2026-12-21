Attribute VB_Name = "TypewriterEngine"
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function SetWindowsHookExA Lib "user32" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hhk As LongPtr) As Long
Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hHook As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private hHook As LongPtr
#Else
Private Declare Function SetWindowsHookExA Lib "user32" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hhk As Long) As Long
Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private hHook As Long
#End If

Private Const WH_KEYBOARD As Long = 2
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12

Public ActiveEssayText As String
Public ActiveEssayName As String
Public CharIndex As Long
Public IsTypingActive As Boolean
Public EventHandler As AppEventHandler
Private InCallback As Boolean

#If VBA7 Then
Public Function KeyboardProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
#Else
Public Function KeyboardProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#End If
    If nCode < 0 Then
        KeyboardProc = CallNextHookEx(hHook, nCode, wParam, lParam)
        Exit Function
    End If

    If Not IsTypingActive Or InCallback Then
        KeyboardProc = CallNextHookEx(hHook, nCode, wParam, lParam)
        Exit Function
    End If

    If (GetAsyncKeyState(VK_CONTROL) And &H8000) <> 0 Then
        KeyboardProc = CallNextHookEx(hHook, nCode, wParam, lParam)
        Exit Function
    End If
    If (GetAsyncKeyState(VK_MENU) And &H8000) <> 0 Then
        KeyboardProc = CallNextHookEx(hHook, nCode, wParam, lParam)
        Exit Function
    End If

    Dim vk As Long
    vk = CLng(wParam)

    If Not IsTypingKey(vk) Then
        KeyboardProc = CallNextHookEx(hHook, nCode, wParam, lParam)
        Exit Function
    End If

    If (GetAsyncKeyState(vk) And &H8000) <> 0 Then
        InCallback = True
        On Error Resume Next
        TypeNextChunk
        On Error GoTo 0
        InCallback = False
    End If

    KeyboardProc = 1
End Function

Private Function IsTypingKey(vk As Long) As Boolean
    Select Case vk
        Case &H41 To &H5A: IsTypingKey = True
        Case &H30 To &H39: IsTypingKey = True
        Case &H20: IsTypingKey = True
        Case &HD: IsTypingKey = True
        Case &H8: IsTypingKey = True
        Case &HBE: IsTypingKey = True
        Case &HBC: IsTypingKey = True
        Case &HDE: IsTypingKey = True
        Case &HBA: IsTypingKey = True
        Case &HBD: IsTypingKey = True
        Case Else: IsTypingKey = False
    End Select
End Function

Public Sub AutoExec()
    Set EventHandler = New AppEventHandler
    Set EventHandler.App = Application

    ScrubStaleBindings
    hHook = 0
    InCallback = False

    CustomizationContext = ThisDocument
    KeyBindings.Add KeyCode:=BuildKeyCode(wdKeyControl, wdKeyShift, wdKey1), _
                     KeyCategory:=wdKeyCategoryMacro, Command:="StartEssay1"
    KeyBindings.Add KeyCode:=BuildKeyCode(wdKeyControl, wdKeyShift, wdKey2), _
                     KeyCategory:=wdKeyCategoryMacro, Command:="StartEssay2"
    KeyBindings.Add KeyCode:=BuildKeyCode(wdKeyControl, wdKeyShift, wdKey3), _
                     KeyCategory:=wdKeyCategoryMacro, Command:="StartEssay3"

    IsTypingActive = False
    Application.StatusBar = ""
    ThisDocument.Saved = True
End Sub

Public Sub StartEssay1()
    LoadEssay "Essay1"
End Sub

Public Sub StartEssay2()
    LoadEssay "Essay2"
End Sub

Public Sub StartEssay3()
    LoadEssay "Essay3"
End Sub

Private Sub LoadEssay(entryName As String)
    On Error GoTo ErrHandler

    If IsTypingActive Then
        StopFakeTyping
        Exit Sub
    End If

    If entryName <> ActiveEssayName Then
        ActiveEssayText = ThisDocument.Variables(entryName).Value
        ActiveEssayText = Replace(ActiveEssayText, vbCrLf, vbCr)
        ActiveEssayText = Replace(ActiveEssayText, vbLf, vbCr)
        ActiveEssayName = entryName
        CharIndex = 1
    End If

    IsTypingActive = True
    InstallHook

    If hHook = 0 Then
        IsTypingActive = False
        Application.StatusBar = ""
        Exit Sub
    End If

    Application.StatusBar = ""
    Exit Sub

ErrHandler:
    MsgBox "Could not load " & entryName & ".", vbExclamation, "Typewriter"
End Sub

Public Sub TypeNextChunk()
    If Not IsTypingActive Then Exit Sub
    If CharIndex > Len(ActiveEssayText) Then
        StopFakeTyping
        Exit Sub
    End If

    Dim ch As String
    ch = Mid$(ActiveEssayText, CharIndex, 1)
    CharIndex = CharIndex + 1

    If ch = vbCr Then
        Selection.TypeParagraph
    Else
        Selection.TypeText Text:=ch
    End If

    If CharIndex > Len(ActiveEssayText) Then
        StopFakeTyping
    End If
End Sub

Public Sub StopFakeTyping()
    IsTypingActive = False
    RemoveHook
    Application.StatusBar = ""
    ThisDocument.Saved = True
End Sub

Private Sub InstallHook()
    If hHook <> 0 Then Exit Sub
    hHook = SetWindowsHookExA(WH_KEYBOARD, AddressOf KeyboardProc, 0, GetCurrentThreadId())
End Sub

Private Sub RemoveHook()
    If hHook <> 0 Then
        UnhookWindowsHookEx hHook
        hHook = 0
    End If
End Sub

Private Sub ScrubStaleBindings()
    On Error Resume Next
    Dim found As Boolean
    Dim kb As KeyBinding

    CustomizationContext = ThisDocument
    KeyBindings.ClearAll
    ThisDocument.Saved = True

    CustomizationContext = NormalTemplate
    Do
        found = False
        For Each kb In KeyBindings
            If kb.Command = "TypeNextChunk" Then
                kb.Clear
                found = True
                Exit For
            End If
        Next kb
    Loop While found
    NormalTemplate.Save
    On Error GoTo 0
End Sub

Public Sub AutoExit()
    On Error Resume Next
    IsTypingActive = False
    RemoveHook
    CustomizationContext = ThisDocument
    KeyBindings.ClearAll
    Set EventHandler = Nothing
    ThisDocument.Saved = True
    On Error GoTo 0
End Sub
