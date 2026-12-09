Option Explicit
Const READ_TEXT = 1
Const INITIALIZATION_FAILURE = 1

Sub Main()
    Dim fs, libraryPath, reader, source
    Set fs = CreateObject("Scripting.FileSystemObject")
    libraryPath = fs.BuildPath(fs.GetParentFolderName(WScript.ScriptFullName), "tools\launcher-runtime.vbs")
    If Not fs.FileExists(libraryPath) Then
        WScript.Echo "ERROR: Missing shared launcher runtime: " & libraryPath
        WScript.Quit INITIALIZATION_FAILURE
    End If
    Set reader = fs.OpenTextFile(libraryPath, READ_TEXT)
    source = reader.ReadAll
    reader.Close
    ExecuteGlobal source
    LaunchMain False
End Sub

Main
