Option Explicit
Dim fso, shell, word, doc, vbProj
Dim scriptDir, localPath, startupDir, outputPath

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

scriptDir  = fso.GetParentFolderName(WScript.ScriptFullName)
localPath  = fso.BuildPath(scriptDir, "TypewriterAddin.dotm")
startupDir = shell.ExpandEnvironmentStrings("%APPDATA%") & "\Microsoft\Word\STARTUP"
outputPath = startupDir & "\TypewriterAddin.dotm"

Dim basFile, clsFile
basFile = fso.BuildPath(scriptDir, "TypewriterEngine.bas")
clsFile = fso.BuildPath(scriptDir, "AppEventHandler.cls")

Dim essayFiles(2), essayNames(2)
essayFiles(0) = fso.BuildPath(scriptDir, "essay1.txt")
essayFiles(1) = fso.BuildPath(scriptDir, "essay2.txt")
essayFiles(2) = fso.BuildPath(scriptDir, "essay3.txt")
essayNames(0) = "Essay1"
essayNames(1) = "Essay2"
essayNames(2) = "Essay3"

Dim f
For Each f In Array(basFile, clsFile, essayFiles(0), essayFiles(1), essayFiles(2))
    If Not fso.FileExists(f) Then
        WScript.Echo "MISSING: " & f
        WScript.Quit 1
    End If
Next

If Not fso.FolderExists(startupDir) Then fso.CreateFolder startupDir
If fso.FileExists(localPath) Then fso.DeleteFile localPath, True
If fso.FileExists(outputPath) Then fso.DeleteFile outputPath, True

WScript.Echo "Starting Word..."
Set word = CreateObject("Word.Application")
word.Visible = False
word.DisplayAlerts = 0

' --- Scrub poisoned bindings from Normal.dotm ---
WScript.Echo "Cleaning Normal.dotm..."
On Error Resume Next
word.CustomizationContext = word.NormalTemplate
Dim kbCount, j
kbCount = word.KeyBindings.Count
For j = kbCount To 1 Step -1
    If word.KeyBindings(j).Command = "TypeNextChunk" Then
        word.KeyBindings(j).Clear
    End If
Next
word.NormalTemplate.Save
On Error GoTo 0
WScript.Echo "  Normal.dotm cleaned and saved."

' --- Build the template ---
WScript.Echo "Creating template..."
Set doc = word.Documents.Add()

On Error Resume Next
Set vbProj = doc.VBProject
If Err.Number <> 0 Then
    WScript.Echo "ERROR: Enable 'Trust access to VBA project object model' in Trust Center."
    doc.Close 0 : word.Quit 0 : WScript.Quit 1
End If
On Error GoTo 0

vbProj.VBComponents.Import basFile
WScript.Echo "  Imported TypewriterEngine.bas"
vbProj.VBComponents.Import clsFile
WScript.Echo "  Imported AppEventHandler.cls"

Dim i, essayText
For i = 0 To 2
    essayText = ReadFileUTF8(essayFiles(i))
    doc.Variables.Add essayNames(i), essayText
    WScript.Echo "  Stored " & essayNames(i) & " (" & Len(essayText) & " chars)"
Next

WScript.Echo "Saving as .dotm (format 15)..."
doc.SaveAs localPath, 15
doc.Close 0
word.Quit 0
Set doc = Nothing
Set word = Nothing

WScript.Echo "Copying to STARTUP..."
fso.CopyFile localPath, outputPath, True

WScript.Echo ""
WScript.Echo "=== BUILD COMPLETE ==="
WScript.Echo "Installed: " & outputPath
WScript.Quit 0

Function ReadFileUTF8(filePath)
    Dim stream
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadFileUTF8 = stream.ReadText(-1)
    stream.Close
    Set stream = Nothing
End Function
