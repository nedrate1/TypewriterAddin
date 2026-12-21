VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AppEventHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents App As Word.Application

Private Sub App_NewDocument(ByVal Doc As Document)
    ResetOnNewDoc
End Sub

Private Sub App_DocumentOpen(ByVal Doc As Document)
    ResetOnNewDoc
End Sub

Private Sub ResetOnNewDoc()
    On Error Resume Next
    TypewriterEngine.StopFakeTyping
    TypewriterEngine.CharIndex = 1
    TypewriterEngine.ActiveEssayText = ""
    On Error GoTo 0
End Sub
