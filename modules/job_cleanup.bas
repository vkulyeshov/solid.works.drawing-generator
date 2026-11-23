Attribute VB_Name = "job_cleanup"
Option Explicit

' A drawing title can change with the active sheet. Read it before local
' handles leave scope, but defer CloseDoc until after that scope has ended.
Private Sub CacheCleanupDrawingTitle(ByVal drawing As SldWorks.ModelDoc2)
    Dim title As String
    On Error Resume Next
    Err.Clear
    If Not drawing Is Nothing Then
        title = drawing.GetTitle
        If Err.Number = 0 And Len(title) > 0 Then
            cleanupDrawingTitle = title
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Sub

' Release drawing/model COM handles before asking SolidWorks to close them.
' This routine deliberately retains plain-data split requests and font metrics.
Private Sub ReleaseJobReferences()
    Set currentDrawing = Nothing
    Set flatBody = Nothing
    Set memoryReferenceLabels = Nothing
    Set profilePageInitialView = Nothing
    Set coordinateSourceView = Nothing
    Set coordinateSelection = Nothing
    Set coordinateAssignedRequests = Nothing
    Set coordinateSourceX = Nothing
    Set coordinateSourceY = Nothing
    coordinateRegion = Empty
    coordinateSourceOrigin = Empty
    Set dimensionKeys = Nothing
    Set featurePatternGraphics = Nothing
    Set featureDimensionLanes = Nothing
    Set featureDimensionPlacement = Nothing
    Set featureDimensionOwners = Nothing
    Set featureDimensionRepeatedKeys = Nothing
    Set featureDimensionViewPriorities = Nothing
    Set featureDimensionOccurrenceCounts = Nothing
    Set featureCircleClassifications = Nothing
    Set profilePanelOpenings = Nothing
    Set profilePanelFrame = Nothing
    Set profilePanelFeatures = Nothing
    Set profilePageRegions = Nothing
    Set profilePageCrops = Nothing
    Set profilePageViews = Nothing
    Set profilePageSheets = Nothing
    Set profilePagePlan = Nothing
    Set profilePageGroups = Nothing
    Set profileRawLoops = Nothing
    Set profileGeometryViews = Nothing
    Set profileDimensionRequests = Nothing
    Set profileSheetContours = Nothing
    Set planarDimensionRequests = Nothing
    Set planarContourPoints = Nothing
    Set planarDetailLabelBoxes = Nothing
    Set planarDetailLabels = Nothing
    Set planarCandidateResume = Nothing
    Set planarLayoutCompatibility = Nothing
    Set planarLayoutMaterial = Nothing
    Set planarLayoutVisibleMaterial = Nothing
    Set planarLayoutOutlines = Nothing
    Set planarLayoutRejections = Nothing
    Set semanticLayoutObstacles = Nothing
    Set semanticLayoutGeometry = Nothing
End Sub

Private Sub CloseCleanupDocument(ByVal title As String, ByVal kind As String)
    Dim started As Double, errorNumber As Long, errorText As String
    If Len(title) = 0 Then
        Exit Sub
    End If
    started = Timer
    If cleanupDetailsActive Then
        Log CLEANUP_STEP_PREFIX & "close " & kind & ": " & title
    End If
    On Error Resume Next
    Err.Clear
    sw.CloseDoc title
    errorNumber = Err.Number: errorText = Err.Description
    Err.Clear
    On Error GoTo 0
    If errorNumber <> 0 Then
        Warn "Cleanup close failed: " & title & "; error=" & errorNumber & "; " & errorText
    End If
    If cleanupDetailsActive Then
        Log CLEANUP_STEP_PREFIX & "closed " & kind & "; seconds=" & Format$(PlanarElapsedSeconds(started), CLEANUP_SECONDS_FORMAT)
    End If
End Sub

Private Sub CollectSnapshotTitle(ByVal doc As SldWorks.ModelDoc2, ByVal assemblies As Collection, ByVal parts As Collection)
    Dim path As String, title As String, kind As Long, errorNumber As Long, errorText As String
    On Error Resume Next
    Err.Clear
    path = doc.GetPathName
    If Err.Number = 0 Then
        If InStr(1, path, runDir & MODELS_RELATIVE_DIRECTORY, vbTextCompare) = 1 Then
            kind = doc.GetType
            title = doc.GetTitle
            If Err.Number = 0 Then
                Select Case kind
                    Case SW_DOC_ASSEMBLY
                        assemblies.Add title
                    Case SW_DOC_PART
                        parts.Add title
                End Select
            End If
        End If
    End If
    errorNumber = Err.Number: errorText = Err.Description
    Err.Clear
    On Error GoTo 0
    If errorNumber <> 0 Then
        Warn "Cleanup cannot inspect document: " & errorNumber & "; " & errorText
    End If
End Sub

Private Sub CloseSnapshots()
    Dim documents As Variant, item As Variant
    Dim assemblies As New Collection, parts As New Collection, title As Variant
    Dim started As Double, errorNumber As Long, errorText As String
    started = Timer
    On Error Resume Next
    Err.Clear
    documents = sw.GetDocuments
    errorNumber = Err.Number: errorText = Err.Description
    Err.Clear
    On Error GoTo 0
    If errorNumber <> 0 Then
        Warn "Cleanup cannot enumerate documents: " & errorNumber & "; " & errorText
        Exit Sub
    End If
    If IsEmpty(documents) Then
        Exit Sub
    End If
    ' Enumerate once, retain only titles, then release enumeration handles.
    ' Closing an assembly may invalidate component document COM wrappers.
    For Each item In documents
        CollectSnapshotTitle item, assemblies, parts
    Next item
    Set item = Nothing
    documents = Empty
    Log CLEANUP_STEP_PREFIX & "snapshot titles captured; assemblies=" & assemblies.Count & "; parts=" & parts.Count & "; seconds=" & Format$(PlanarElapsedSeconds(started), CLEANUP_SECONDS_FORMAT)
    For Each title In assemblies
        CloseCleanupDocument CStr(title), "snapshot assembly"
    Next title
    For Each title In parts
        CloseCleanupDocument CStr(title), "snapshot part"
    Next title
    Log CLEANUP_STEP_PREFIX & "snapshot closure complete; seconds=" & Format$(PlanarElapsedSeconds(started), CLEANUP_SECONDS_FORMAT)
End Sub

Private Sub FinishJobCleanup(ByVal job As Object)
    Dim started As Double, released As Double, title As String
    started = Timer
    cleanupDetailsActive = True
    Log CLEANUP_BEGIN_PREFIX & CStr(job("out"))
    Log CLEANUP_STEP_PREFIX & "release references"
    title = cleanupDrawingTitle
    cleanupDrawingTitle = ""
    released = Timer
    ReleaseJobReferences
    Log CLEANUP_STEP_PREFIX & "references released; seconds=" & Format$(PlanarElapsedSeconds(released), CLEANUP_SECONDS_FORMAT)
    CloseCleanupDocument title, "drawing"
    CloseSnapshots
    cleanupDetailsActive = False
    Log CLEANUP_END_PREFIX & CStr(job("out")) & "; seconds=" & Format$(PlanarElapsedSeconds(started), CLEANUP_SECONDS_FORMAT)
End Sub
