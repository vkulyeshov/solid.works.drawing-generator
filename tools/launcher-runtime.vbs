Option Explicit

Const CONSOLE_HOST = "cscript.exe"
Const ASCII_QUOTE = 34
Const EXIT_ARGUMENTS = 1
Const POLL_MILLISECONDS = 250
Const PROGRESS_CHUNK_CHARACTERS = 2048
Const STREAM_TEXT = 2
Const STREAM_READ_ALL = -1
Const STREAM_OVERWRITE = 2
Const TEMP_FOLDER = 2
Const RUNTIME_PREFIX = "SemanticDrawings_"
Const API_RELATIVE_PATH = "api\redist\SolidWorks.Interop.sldworks.dll"
Const CACHE_RELATIVE_PATH = "build\runtime"
Const EXECUTABLE_NAME = "generator.exe"
Const API_FILE_NAME = "SolidWorks.Interop.sldworks.dll"
Const CACHE_MANIFEST = "generator.signature"

Sub LaunchMain(ByVal exportOnly)
    Dim fs, shell, runtimeFolder, exitCode, failure
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set shell = CreateObject("WScript.Shell")
    If LCase(fs.GetFileName(WScript.FullName)) <> CONSOLE_HOST Then
        WScript.Echo "Run this script with cscript //nologo " & fs.GetFileName(WScript.ScriptFullName) & "."
        WScript.Quit EXIT_ARGUMENTS
    End If
    runtimeFolder = ""
    exitCode = EXIT_ARGUMENTS
    On Error Resume Next
    exitCode = RunLauncher(fs, shell, runtimeFolder, exportOnly)
    failure = Err.Description
    Err.Clear
    On Error GoTo 0
    If Len(failure) > 0 Then
        WScript.Echo "ERROR: " & failure
        exitCode = EXIT_ARGUMENTS
    End If
    CleanRuntime fs, runtimeFolder
    If Len(runtimeFolder) > 0 Then
        WScript.Echo "Exit code: " & exitCode
    End If
    WScript.Quit exitCode
End Sub

Function RunLauncher(ByVal fs, ByVal shell, ByRef runtimeFolder, ByVal exportOnly)
    Dim args, key, sourceFolder, api, code
    Dim command, child, text, progressPath, shownLength, executable, cacheFolder, cached
    Set args = WScript.Arguments.Named
    RunLauncher = EXIT_ARGUMENTS
    If args.Exists("help") Or args.Exists("?") Then
        If exportOnly Then
            WScript.Echo "cscript //nologo export-pdf.vbs /input:FOLDER /out:FOLDER [/timeout:SECONDS]"
            WScript.Echo "cscript //nologo export-pdf.vbs /compileonly"
        Else
            WScript.Echo "cscript //nologo launcher.vbs /input:MODEL_OR_FOLDER [/out:FOLDER] [/paper:auto|A4|A3|A2|A1] [/templates:FOLDER] [/filter:TEXT] [/designationpattern:REGEX] [/timeout:SECONDS] [/pdf] [/retryfailed] [/reset]"
            WScript.Echo "cscript //nologo launcher.vbs /compileonly"
        End If
        RunLauncher = 0
        Exit Function
    End If
    If WScript.Arguments.Unnamed.Count > 0 Then
        WScript.Echo "Unexpected positional argument. Use /input:MODEL_OR_FOLDER."
        Exit Function
    End If
    If Not args.Exists("input") And Not args.Exists("compileonly") Then
        If exportOnly Then
            WScript.Echo "Input drawing folder is required. Use /help."
        Else
            WScript.Echo "Input model or folder is required. Use /help."
        End If
        Exit Function
    End If
    If exportOnly And Not args.Exists("out") And Not args.Exists("compileonly") Then
        WScript.Echo "Output folder is required. Use /out:FOLDER."
        Exit Function
    End If
    For Each key In args
        If Not SupportedOption(key, exportOnly) Then
            WScript.Echo "Unknown option: /" & key
            Exit Function
        End If
        If FlagOption(key) And Len(args(key)) > 0 Then
            WScript.Echo "Option /" & key & " does not accept a value."
            Exit Function
        End If
        ' Validate quoting before creating the temporary runtime.
        text = Quote(args(key))
    Next

    sourceFolder = fs.GetParentFolderName(WScript.ScriptFullName)
    api = FindApi(fs, shell)
    runtimeFolder = fs.BuildPath(fs.GetSpecialFolder(TEMP_FOLDER), RUNTIME_PREFIX & fs.GetTempName)
    fs.CreateFolder runtimeFolder
    cacheFolder = fs.BuildPath(sourceFolder, CACHE_RELATIVE_PATH)
    executable = fs.BuildPath(cacheFolder, EXECUTABLE_NAME)
    cached = CacheIsCurrent(fs, shell, executable, sourceFolder, api)
    If cached Then
        If exportOnly Then
            WScript.Echo "Using compiled PDF exporter"
        Else
            WScript.Echo "Using compiled drawing generator"
        End If
    Else
        code = CompileRuntime(fs, shell, sourceFolder, api, runtimeFolder)
        If code <> 0 Then
            RunLauncher = code
            Exit Function
        End If
        executable = fs.BuildPath(runtimeFolder, EXECUTABLE_NAME)
        fs.CopyFile api, fs.BuildPath(runtimeFolder, API_FILE_NAME), True
        command = Quote(executable) & " " & Quote("/source:" & sourceFolder) & " " & Quote("/api:" & api) & " /cachewrite"
        If RunSilent(shell, command, text) <> 0 Then
            Err.Raise vbObjectError + EXIT_ARGUMENTS, , "Cannot prepare the compiled runtime. " & text
        End If
        If PublishCache(fs, runtimeFolder, cacheFolder) Then
            executable = fs.BuildPath(cacheFolder, EXECUTABLE_NAME)
        Else
            WScript.Echo "Compiled cache is busy or not writable; using the temporary runtime."
        End If
    End If

    progressPath = fs.BuildPath(runtimeFolder, "progress.log")
    command = Quote(executable) & " " & Quote("/source:" & sourceFolder) & " " & Quote("/progress:" & progressPath)
    If exportOnly Then
        command = command & " /exportpdf"
    End If
    For Each key In args
        Select Case LCase(key)
            Case "pdf", "retryfailed", "reset", "compileonly"
                command = command & " " & Quote("/" & LCase(key))
            Case Else
                command = command & " " & Quote("/" & LCase(key) & ":" & args(key))
        End Select
    Next
    shownLength = 0
    Set child = shell.Exec(command)
    Do
        PrintProgress progressPath, shownLength
        If child.Status <> 0 Then
            Exit Do
        End If
        WScript.Sleep POLL_MILLISECONDS
    Loop
    PrintProgress progressPath, shownLength
    text = child.StdOut.ReadAll
    If Len(text) > 0 Then
        WScript.Echo text
    End If
    text = child.StdErr.ReadAll
    If Len(text) > 0 Then
        WScript.Echo text
    End If
    RunLauncher = child.ExitCode
End Function

Function SupportedOption(ByVal key, ByVal exportOnly)
    SupportedOption = False
    Select Case LCase(key)
        Case "input", "out", "timeout", "compileonly"
            SupportedOption = True
        Case "paper", "templates", "filter", "designationpattern", "pdf", "retryfailed", "reset"
            SupportedOption = Not exportOnly
    End Select
End Function

Function FlagOption(ByVal key)
    FlagOption = False
    Select Case LCase(key)
        Case "pdf", "retryfailed", "reset", "compileonly"
            FlagOption = True
    End Select
End Function

Function CompileRuntime(ByVal fs, ByVal shell, ByVal sourceFolder, ByVal api, ByVal runtimeFolder)
    Dim compiler, response, file, path, text, code
    compiler = FindCompiler(fs, shell)
    response = "/nologo" & vbCrLf & "/target:exe" & vbCrLf & "/platform:x64" & vbCrLf & "/optimize+" & vbCrLf
    response = response & "/codepage:65001" & vbCrLf & "/main:SemanticDrawings.RuntimeEntry" & vbCrLf
    response = response & "/out:" & Quote(fs.BuildPath(runtimeFolder, EXECUTABLE_NAME)) & vbCrLf
    response = response & "/reference:" & Quote(api) & vbCrLf
    response = response & "/reference:System.Core.dll" & vbCrLf & "/reference:System.Web.Extensions.dll" & vbCrLf
    For Each file In fs.GetFolder(fs.BuildPath(sourceFolder, "modules")).Files
        If LCase(fs.GetExtensionName(file.Name)) = "cs" Then
            response = response & Quote(file.Path) & vbCrLf
        End If
    Next
    path = fs.BuildPath(runtimeFolder, "compile.rsp")
    WriteUtf8 path, response
    WScript.Echo "Compiling drawing generator"
    code = RunSilent(shell, Quote(compiler) & " @" & Quote(path), text)
    If Len(text) > 0 Then
        WScript.Echo text
    End If
    If code <> 0 Then
        WScript.Echo "Compilation failed."
    End If
    CompileRuntime = code
End Function

Function RunSilent(ByVal shell, ByVal command, ByRef text)
    Dim child
    Set child = shell.Exec(command)
    text = child.StdOut.ReadAll & child.StdErr.ReadAll
    Do While child.Status = 0
        WScript.Sleep POLL_MILLISECONDS
    Loop
    RunSilent = child.ExitCode
End Function

Function CacheIsCurrent(ByVal fs, ByVal shell, ByVal executable, ByVal sourceFolder, ByVal api)
    Dim folder, command, text, code
    CacheIsCurrent = False
    folder = fs.GetParentFolderName(executable)
    If Not fs.FileExists(executable) Or Not fs.FileExists(fs.BuildPath(folder, API_FILE_NAME)) Or Not fs.FileExists(fs.BuildPath(folder, CACHE_MANIFEST)) Then
        Exit Function
    End If
    command = Quote(executable) & " " & Quote("/source:" & sourceFolder) & " " & Quote("/api:" & api) & " /cachecheck"
    On Error Resume Next
    code = RunSilent(shell, command, text)
    If Err.Number = 0 Then
        CacheIsCurrent = (code = 0)
    End If
    Err.Clear
    On Error GoTo 0
End Function

Sub EnsureFolder(ByVal fs, ByVal folder)
    If Not fs.FolderExists(folder) Then
        EnsureFolder fs, fs.GetParentFolderName(folder)
        fs.CreateFolder folder
    End If
End Sub

Function PublishCache(ByVal fs, ByVal runtimeFolder, ByVal cacheFolder)
    PublishCache = False
    ' A running executable may lock the cache. The fresh temporary build is usable.
    On Error Resume Next
    EnsureFolder fs, cacheFolder
    If Err.Number = 0 Then
        fs.CopyFile fs.BuildPath(runtimeFolder, EXECUTABLE_NAME), fs.BuildPath(cacheFolder, EXECUTABLE_NAME), True
    End If
    If Err.Number = 0 Then
        fs.CopyFile fs.BuildPath(runtimeFolder, API_FILE_NAME), fs.BuildPath(cacheFolder, API_FILE_NAME), True
    End If
    If Err.Number = 0 Then
        fs.CopyFile fs.BuildPath(runtimeFolder, CACHE_MANIFEST), fs.BuildPath(cacheFolder, CACHE_MANIFEST), True
    End If
    PublishCache = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Function FindCompiler(ByVal fs, ByVal shell)
    Dim runtime, candidate
    For Each runtime In Array("Framework64", "Framework")
        candidate = shell.ExpandEnvironmentStrings("%WINDIR%") & "\Microsoft.NET\" & runtime & "\v4.0.30319\csc.exe"
        If fs.FileExists(candidate) Then
            FindCompiler = candidate
            Exit Function
        End If
    Next
    Err.Raise vbObjectError + EXIT_ARGUMENTS, , ".NET Framework C# compiler was not found."
End Function

Function FindApi(ByVal fs, ByVal shell)
    Dim classId, server, candidate, folder
    On Error Resume Next
    classId = shell.RegRead("HKCR\SldWorks.Application\CLSID\")
    server = shell.RegRead("HKCR\CLSID\" & classId & "\LocalServer32\")
    Err.Clear
    On Error GoTo 0
    If Len(server) > 0 Then
        If Left(server, 1) = Chr(ASCII_QUOTE) Then
            server = Mid(server, 2, InStr(2, server, Chr(ASCII_QUOTE)) - 2)
        ElseIf InStr(1, server, ".exe", vbTextCompare) > 0 Then
            server = Left(server, InStr(1, server, ".exe", vbTextCompare) + 3)
        End If
        candidate = fs.BuildPath(fs.GetParentFolderName(server), API_RELATIVE_PATH)
        If fs.FileExists(candidate) Then
            FindApi = candidate
            Exit Function
        End If
    End If
    For Each folder In Array("%ProgramW6432%", "%ProgramFiles%")
        candidate = shell.ExpandEnvironmentStrings(folder) & "\SOLIDWORKS Corp\SOLIDWORKS\" & API_RELATIVE_PATH
        If fs.FileExists(candidate) Then
            FindApi = candidate
            Exit Function
        End If
    Next
    Err.Raise vbObjectError + EXIT_ARGUMENTS, , "The installed SolidWorks API assembly was not found."
End Function

Sub WriteUtf8(ByVal path, ByVal content)
    Dim writer
    Set writer = CreateObject("ADODB.Stream")
    writer.Type = STREAM_TEXT
    writer.Charset = "utf-8"
    writer.Open
    writer.WriteText content
    writer.SaveToFile path, STREAM_OVERWRITE
    writer.Close
End Sub

Sub CleanRuntime(ByVal fs, ByVal folder)
    Dim tempRoot, absolute
    If Len(folder) = 0 Then
        Exit Sub
    End If
    tempRoot = fs.GetAbsolutePathName(fs.GetSpecialFolder(TEMP_FOLDER))
    absolute = fs.GetAbsolutePathName(folder)
    If StrComp(fs.GetParentFolderName(absolute), tempRoot, vbTextCompare) <> 0 Or Left(fs.GetFileName(absolute), Len(RUNTIME_PREFIX)) <> RUNTIME_PREFIX Then
        WScript.Echo "Temporary runtime cleanup rejected an unexpected path."
        Exit Sub
    End If
    On Error Resume Next
    fs.DeleteFolder absolute, True
    If Err.Number <> 0 Then
        WScript.Echo "Temporary runtime retained: " & absolute
        Err.Clear
    End If
    On Error GoTo 0
End Sub

Sub PrintProgress(ByVal path, ByRef shownLength)
    Dim reader, content, pending, lastLine, chunk
    On Error Resume Next
    Set reader = CreateObject("ADODB.Stream")
    reader.Type = STREAM_TEXT
    reader.Charset = "utf-8"
    reader.Open
    reader.LoadFromFile path
    content = reader.ReadText(STREAM_READ_ALL)
    reader.Close
    If Err.Number <> 0 Then
        Err.Clear
        Exit Sub
    End If
    If IsNull(content) Or IsEmpty(content) Then
        Exit Sub
    End If
    If Len(content) <= shownLength Then
        Exit Sub
    End If
    pending = Mid(content, shownLength + 1)
    lastLine = InStrRev(pending, vbLf)
    If lastLine > 0 Then
        pending = Left(pending, lastLine)
        Do While Len(pending) > 0
            chunk = Left(pending, PROGRESS_CHUNK_CHARACTERS)
            WScript.StdOut.Write chunk
            If Err.Number <> 0 Then
                ' A progress sink failure must not abandon the running generator.
                Err.Clear
                Exit Sub
            End If
            shownLength = shownLength + Len(chunk)
            pending = Mid(pending, Len(chunk) + 1)
        Loop
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Function Quote(ByVal value)
    Dim trailing, index
    value = CStr(value)
    If InStr(value, Chr(ASCII_QUOTE)) > 0 Then
        Err.Raise vbObjectError + EXIT_ARGUMENTS, , "Quotation marks are not allowed inside arguments."
    End If
    trailing = 0
    For index = Len(value) To 1 Step -1
        If Mid(value, index, 1) <> "\" Then
            Exit For
        End If
        trailing = trailing + 1
    Next
    Quote = Chr(ASCII_QUOTE) & value & String(trailing, "\") & Chr(ASCII_QUOTE)
End Function

