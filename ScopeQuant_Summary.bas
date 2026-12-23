Attribute VB_Name = "ScopeQuant_Summary"

Option Explicit

' =====================================================================================
'  ScopeQuant Summary  -  v1.0.1 (December 2026) 
'
'  DETECTED DATA TYPES (all optional, per selected folder):
'    - Weka 2D           : GlobalTable.xlsx (legacy tableauGlobal.xlsx)
'                          -> "Object detection" detail sheet; since v1.0.1
'                          the Summary carries a fixed "Manual ROI" column
'                          (inserted only when at least one image has a
'                          traced cell):
'                          image rows are labelled "All ROI" (several traced
'                          cells) or with the cell number (single cell),
'                          and multi-cell images get one extra ventilation
'                          row per cell (per-cell objects, areas, intensity
'                          and density); Total/Average ignore these rows
'    - Weka 3D           : GlobalTable3D.xlsx (legacy tableauGlobal3D.xlsx)
'                          -> "Weka 3D" detail sheet
'    - Manual ROI drawing: table.xlsx (legacy tableau.xlsx) in the
'                          ManualROIDrawing_<Channel>/ subfolders
'                          -> "Manual ROI Drawing" detail sheet
'    - Size measurement  : Measurements_Recap.xlsx (File, Roi, Length, Unit)
'                          -> "Size measurement" detail sheet + summary
'                             columns (Measured lines, Mean/Min/Max length,
'                             Unit)
'    - Image review      : ImageReview_Observations.xlsx +
'                          ImageReview_BC.xlsx -> ONE merged "Image review"
'                          sheet (Date, File, Device, Objective, Channel,
'                          Intensity, AcqTime, Observation, B/C Min, B/C Max)
'  Previous_runs/ archive folders are skipped during the recursive scans;
'  selecting such a folder directly still scans it normally.
'
''  FEATURES
'    - one or several workflow output folders can be combined in a single
'      summary (folders selected one after the other, Cancel to finish)
'    - data detection then choice: "Parameters" sheet in THIS workbook
'      (Include = Yes/No, Order = column position, detail sheets,
'      synthesis rows, cell merging), or direct generation with defaults
'      (the defaults follow the detected data)
'    - one detail sheet per available data type (see the list above)
'    - dynamic columns: any line "<source>: <column>" with <source> =
'      Weka, Manual ROI Drawing, Size measurement, Weka 3D or Image
'      review (mean by default; modifiers (sum), (first), (min), (max);
'      French (somme), (première) and legacy "Detourage:" also accepted)
'    - optional Sum (total) and Mean (average) rows at the bottom of the summary
'    - parameter templates: saved after a generation, listed and reloaded
'      at launch (folder Settings_Templates next to this workbook;
'      legacy Reglages_Bilan also read)
'    - sorting/filtering (AutoFilter) on the header row of every sheet
'    - optional merging of identical consecutive Input_folder cells
'    - zip archiving of every selected data folder (cascade tar, 7-Zip,
'      PowerShell, Windows Shell), no file is ever overwritten (unique
'      names with seconds and counter on conflict)
' =====================================================================================

' ---- shared state, filled by the scan then read by the generation
Private mFolders As Collection       ' paths of the selected folders
Private mEmptyFolders As Collection  ' folders without GlobalTable.xlsx
Private mWeka As Collection          ' per folder: Array(rng, headerRow, dictCols, names, folder)
Private mRoiDrawing As Collection           ' per manual ROI drawing file: same structure
Private mWeka3D As Collection         ' per folder: Weka 3D batch table (GlobalTable3D.xlsx)
Private mWekaCells As Object          ' v1.0.1: key folder|base|cell -> Array(nb, areaSum, areaNb, meanSum, meanNb, minInt, maxInt)
Private mWekaCellKeys As Collection   ' v1.0.1: ordered keys of mWekaCells
Private mRoiCellArea As Object        ' v1.0.1: key folder|drawingBase|cell -> area of that traced ROI
Private mSize As Collection           ' per folder: size measurement recap (Measurements_Recap.xlsx)
Private mReview As Collection        ' per folder: image review observations
Private mReviewBC As Collection      ' per folder: image review B/C
Private mImageKeys As Collection        ' image keys (order of appearance)
Private mImages As Object               ' key -> dictionary of counters/statistics
Private mAreas As Object             ' image key -> cell area (manual ROI drawing)
Private mCellSum As Object         ' image key -> sum of Mean (ROI x planes)
Private mCellCount As Object            ' image key -> number of Mean values
Private mAreasPerFolder As Collection ' folder index -> dictionary base -> area
Private mFolderNames As Object           ' folder path -> folder name
Private mDynValues As Object        ' dynamic key -> (image key -> value)
Private mDynNames As Object           ' dynamic key -> display name
Private mMergeCells As Boolean   ' merge Input_folder cells

Sub ScopeQuant_Summary()

    Dim saveFolder As String
    Dim wsParams As Worksheet
    Dim wsParamsUsed As Worksheet
    Dim answer As VbMsgBoxResult
    Dim paramsFromSheet As Boolean
    Dim objectsSheet As Boolean, roiDrawingSheet As Boolean
    Dim sheet3D As Boolean, sizeSheet As Boolean, reviewSheet As Boolean
    Dim totalRow As Boolean, averageRow As Boolean
    Dim columns As Collection
    Dim summaryPath As String
    Dim d As Variant
    Dim msgText As String
    Dim templateName As String
    Dim folderIdx As Long

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False

    ' ---------- 1. Data folder selection ----------
    If Not ChooseDataFolders() Then GoTo Done

    ' ---------- 2. Scan and aggregation ----------
    ScanAllFolders
    If mImageKeys.Count = 0 Then
        MsgBox "No usable data: none of the known data files was found " & _
               "(GlobalTable.xlsx, GlobalTable3D.xlsx, table.xlsx, " & vbCr & _
               "Measurements_Recap.xlsx, ImageReview_Observations.xlsx) " & _
               "in the selected folders.", _
               vbExclamation, "ScopeQuant Summary"
        GoTo Done
    End If
    If mEmptyFolders.Count > 0 Then
        msgText = ""
        For Each d In mEmptyFolders
            msgText = msgText & "- " & CStr(d) & vbCr
        Next d
        MsgBox "Folders ignored (no known data found):" & vbCr & msgText, _
               vbExclamation, "ScopeQuant Summary"
    End If

    ' ---------- 3. Output folder ----------
    saveFolder = ChooseFolder("Output folder for the summary (GlobalResultsTable_...)")
    If saveFolder = "" Then saveFolder = CStr(mFolders(1))

    ' ---------- 4. Parameters ----------
    Set wsParams = GetParametersSheet()
    If Not wsParams Is Nothing Then
        answer = MsgBox("Use the current Parameters sheet?", _
                         vbYesNo + vbQuestion, "ScopeQuant Summary")
        If answer = vbYes Then
            If Not ReadParameters(wsParams, objectsSheet, roiDrawingSheet, sheet3D, sizeSheet, reviewSheet, totalRow, averageRow, columns) Then
                Application.ScreenUpdating = True
                MsgBox "The Parameters sheet is unreadable, comes from an older version" & vbCr & _
                       "or includes no column. It will be recreated with the current data.", _
                       vbExclamation, "ScopeQuant Summary"
                BuildParametersSheet
                GoTo Done
            End If
            paramsFromSheet = True
            Set wsParamsUsed = wsParams
        Else
            answer = MsgBox("Load a saved parameter template?", _
                             vbYesNo + vbQuestion, "ScopeQuant Summary")
            If answer = vbYes Then
                If ChooseAndLoadTemplate(wsParams, objectsSheet, roiDrawingSheet, sheet3D, sizeSheet, reviewSheet, totalRow, averageRow, columns) Then
                    paramsFromSheet = True
                    Set wsParamsUsed = wsParams
                Else
                    Application.ScreenUpdating = True
                    MsgBox "Template loading cancelled or failed." & vbCr & _
                           "Run the macro again to use the Parameters sheet " & _
                           "or recreate it.", _
                           vbExclamation, "ScopeQuant Summary"
                    GoTo Done
                End If
            Else
                BuildParametersSheet
                Application.ScreenUpdating = True
                MsgBox "Parameters sheet recreated with the detected data." & vbCr & _
                       "Adjust it (Include, Order, detail sheets, synthesis) then run the macro again.", _
                       vbInformation, "ScopeQuant Summary"
                GoTo Done
            End If
        End If
    Else
        answer = MsgBox("Customize the summary columns?" & vbCr & vbCr & _
                         "Yes = create the Parameters sheet to adjust then run again" & vbCr & _
                         "No = generate directly with the default columns", _
                         vbYesNo + vbQuestion, "ScopeQuant Summary")
        If answer = vbYes Then
            BuildParametersSheet
            Application.ScreenUpdating = True
            MsgBox "Parameters sheet created in this workbook." & vbCr & _
                   "Adjust it (Include, Order, detail sheets, synthesis) then run the macro again.", _
                   vbInformation, "ScopeQuant Summary"
            GoTo Done
        End If
        DefaultParameters objectsSheet, roiDrawingSheet, sheet3D, sizeSheet, reviewSheet, totalRow, averageRow, columns
    End If

    If columns Is Nothing Then GoTo Done
    If columns.Count = 0 Then
        MsgBox "No column selected: nothing to generate.", vbExclamation, "ScopeQuant Summary"
        GoTo Done
    End If

    ' ---------- 5. Generation ----------
    summaryPath = GenerateWorkbook(columns, objectsSheet, roiDrawingSheet, sheet3D, sizeSheet, reviewSheet, totalRow, averageRow, saveFolder)

    Application.ScreenUpdating = True

    ' ---------- 5 bis. Optional save of the parameters as a template ----------
    If paramsFromSheet Then
        If MsgBox("Save these parameters as a template (reusable later)?", _
                  vbYesNo + vbQuestion, "ScopeQuant Summary") = vbYes Then
            templateName = InputBox("Template name:", "ScopeQuant Summary")
            If Trim$(templateName) <> "" Then
                SaveTemplate wsParamsUsed, templateName
                MsgBox "Template saved: " & CleanName(templateName) & vbCr & _
                       "(folder Settings_Templates, next to this workbook)", _
                       vbInformation, "ScopeQuant Summary"
            End If
        End If
    End If

    ' ---------- 6. Archiving (one archive per selected folder) ----------
    If MsgBox("Summary saved:" & vbCr & summaryPath & vbCr & vbCr & _
              "Create a zip archive " & IIf(mFolders.Count = 1, "of the data folder?", _
              "of the " & mFolders.Count & " data folders?"), _
              vbYesNo + vbQuestion, "ScopeQuant Summary") = vbYes Then
        For folderIdx = 1 To mFolders.Count
            CreateZip CStr(mFolders(folderIdx)), saveFolder
        Next folderIdx
    End If

    MsgBox "Number of images processed: " & mImageKeys.Count & _
           " (" & mFolders.Count & " folder(s))" & vbCr & _
           "Detected data: " & DetectedDataText(), vbInformation, "ScopeQuant Summary"
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "An error occurred:" & vbCr & _
           "error #" & Err.Number & ": " & Err.Description, _
           vbExclamation, "ScopeQuant Summary"
Done:
    Application.ScreenUpdating = True
End Sub

' -------------------------------------------------------------------------------------
'  Data folder selection: successive dialogs, Cancel to finish.
'  Returns False if no folder selected.
' -------------------------------------------------------------------------------------
Private Function ChooseDataFolders() As Boolean
    Dim d As String, n As Long, e As Variant
    Set mFolders = New Collection
    Do
        n = mFolders.Count + 1
        d = ChooseFolder("Data folder #" & n & _
                         " (contains workflow data) - CANCEL to finish the selection")
        If d = "" Then Exit Do
        Dim alreadyThere As Boolean
        alreadyThere = False
        For Each e In mFolders
            If StrComp(CStr(e), d, vbTextCompare) = 0 Then alreadyThere = True
        Next e
        If Not alreadyThere Then mFolders.Add d
    Loop
    ChooseDataFolders = (mFolders.Count > 0)
End Function

' -------------------------------------------------------------------------------------
'  Folder selection dialog. Returns "" if cancelled.
' -------------------------------------------------------------------------------------
Private Function ChooseFolder(title As String) As String
    Dim dlg As FileDialog
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    dlg.Title = title
    If dlg.Show = -1 Then
        ChooseFolder = dlg.SelectedItems(1)
    Else
        ChooseFolder = ""
    End If
    Set dlg = Nothing
End Function

' -------------------------------------------------------------------------------------
'  Recursive search of a file by name. Returns the full path or "".
' -------------------------------------------------------------------------------------
Private Function FindFile(folder As String, fileName As String) As String
    Dim fs As Object, f As Object, s As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(folder) Then Exit Function
    For Each f In fs.GetFolder(folder).Files
        If StrComp(f.Name, fileName, vbTextCompare) = 0 Then
            FindFile = f.Path
            Exit Function
        End If
    Next f
    ' Previous_runs/ archive folders are skipped during the recursion
    ' (selecting such a folder directly still scans it)
    For Each s In fs.GetFolder(folder).SubFolders
        If StrComp(s.Name, "Previous_runs", vbTextCompare) <> 0 Then
            FindFile = FindFile(s.Path, fileName)
            If FindFile <> "" Then Exit Function
        End If
    Next s
End Function

' -------------------------------------------------------------------------------------
'  Scan of all the selected folders: in-memory reading + aggregation.
' -------------------------------------------------------------------------------------
Private Sub ScanAllFolders()
    Dim i As Long
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set mWeka = New Collection
    Set mRoiDrawing = New Collection
    Set mWeka3D = New Collection
    Set mWekaCells = CreateObject("Scripting.Dictionary")
    Set mWekaCellKeys = New Collection
    Set mRoiCellArea = CreateObject("Scripting.Dictionary")
    Set mSize = New Collection
    Set mReview = New Collection
    Set mReviewBC = New Collection
    Set mImageKeys = New Collection
    Set mImages = CreateObject("Scripting.Dictionary")
    Set mAreas = CreateObject("Scripting.Dictionary")
    Set mCellSum = CreateObject("Scripting.Dictionary")
    Set mCellCount = CreateObject("Scripting.Dictionary")
    Set mAreasPerFolder = New Collection
    Set mFolderNames = CreateObject("Scripting.Dictionary")
    Set mEmptyFolders = New Collection
    Set mDynNames = CreateObject("Scripting.Dictionary")
    mMergeCells = True
    For i = 1 To mFolders.Count
        mFolderNames.Add CStr(mFolders(i)), fs.GetFolder(CStr(mFolders(i))).Name
        ScanOneFolder CStr(mFolders(i)), i
    Next i
End Sub

' -------------------------------------------------------------------------------------
'  Scan of one folder: every KNOWN data type is detected and read
'  (all optional). The folder is "empty" only if none is found.
' -------------------------------------------------------------------------------------
Private Sub ScanOneFolder(folder As String, folderIdx As Long)
    Dim path As String
    Dim batch As Variant
    Dim dictSeenRois As Object
    Dim dictAreas As Object
    Dim k As Variant
    Dim before As Long
    Dim foundAny As Boolean
    Dim rangeX As Variant, headerRowX As Long
    Dim dictColsX As Object
    Dim imagesBefore As Long

    Set dictSeenRois = CreateObject("Scripting.Dictionary")
    Set dictAreas = CreateObject("Scripting.Dictionary")
    foundAny = False
    imagesBefore = mImageKeys.Count

    ' ---- Weka 2D: GlobalTable.xlsx (legacy tableauGlobal.xlsx) ----
    before = mWeka.Count
    path = FindFile(folder, "GlobalTable.xlsx")
    If path = "" Then path = FindFile(folder, "tableauGlobal.xlsx")   ' legacy French name (runs before workflow v1.6)
    If path <> "" Then
        batch = OpenTable(path)
        If Not IsEmpty(batch) Then
            mWeka.Add Array(batch(0), batch(1), batch(2), batch(3), folder)
            rangeX = batch(0)
            headerRowX = CLng(batch(1))
            Set dictColsX = batch(2)
            AggregateWeka rangeX, headerRowX, dictColsX, folderIdx
        End If
    End If
    If mWeka.Count > before Then foundAny = True

    ' ---- Weka 3D: GlobalTable3D.xlsx (legacy tableauGlobal3D.xlsx) ----
    before = mWeka3D.Count
    path = FindFile(folder, "GlobalTable3D.xlsx")
    If path = "" Then path = FindFile(folder, "tableauGlobal3D.xlsx")   ' legacy French name
    If path <> "" Then
        batch = OpenTable(path)
        If Not IsEmpty(batch) Then
            mWeka3D.Add Array(batch(0), batch(1), batch(2), batch(3), folder)
            rangeX = batch(0)
            headerRowX = CLng(batch(1))
            Set dictColsX = batch(2)
            AggregateWeka3D rangeX, headerRowX, dictColsX, folderIdx
        End If
    End If
    If mWeka3D.Count > before Then foundAny = True

    ' ---- Size measurement: Measurements_Recap.xlsx ----
    before = mSize.Count
    path = FindFile(folder, "Measurements_Recap.xlsx")
    If path <> "" Then
        batch = OpenTable(path)
        If Not IsEmpty(batch) Then
            mSize.Add Array(batch(0), batch(1), batch(2), batch(3), folder)
            rangeX = batch(0)
            headerRowX = CLng(batch(1))
            Set dictColsX = batch(2)
            AggregateSize rangeX, headerRowX, dictColsX, folderIdx
        End If
    End If
    If mSize.Count > before Then foundAny = True

    ' ---- Image review: ImageReview_Observations.xlsx + ImageReview_BC.xlsx ----
    ' (pre-processing: no image registration here, the merged detail sheet
    ' is built from the raw tables; fallback at the end of the scan if the
    ' folder has no quantification data)
    before = mReview.Count
    path = FindFile(folder, "ImageReview_Observations.xlsx")
    If path <> "" Then
        batch = OpenTable(path)
        If Not IsEmpty(batch) Then mReview.Add Array(batch(0), batch(1), batch(2), batch(3), folder)
    End If
    If mReview.Count > before Then foundAny = True
    path = FindFile(folder, "ImageReview_BC.xlsx")
    If path <> "" Then
        batch = OpenTable(path)
        If Not IsEmpty(batch) Then mReviewBC.Add Array(batch(0), batch(1), batch(2), batch(3), folder)
    End If

    ' ---- manual ROI drawing tables (recursive) ----
    before = mRoiDrawing.Count
    ScanRoiDrawingTables folder, folderIdx, dictSeenRois, dictAreas
    mAreasPerFolder.Add dictAreas
    If dictAreas.Count > 0 Then
        For Each k In dictAreas.Keys
            mAreas.Add folderIdx & "|" & CStr(k), dictAreas(k)
        Next k
    End If
    If mRoiDrawing.Count > before Then foundAny = True

    ' pre-processing-only folder: no image came from the quantification
    ' sources (Weka / Weka 3D / size measurement): fall back on the manual
    ' ROI drawing tables, then on the review observations, so its images
    ' still appear in the summary
    If mImageKeys.Count = imagesBefore Then RegisterFallbackImages folderIdx

    If Not foundAny Then mEmptyFolders.Add folder
End Sub

' -------------------------------------------------------------------------------------
'  Recursive scan: every "table.xlsx" file (legacy "tableau.xlsx" also
'  accepted) is a manual ROI drawing table.
' -------------------------------------------------------------------------------------
Private Sub ScanRoiDrawingTables(folder As String, folderIdx As Long, _
                                      dictSeenRois As Object, dictAreas As Object)
    Dim fs As Object, f As Object, s As Object
    Dim batch As Variant
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(folder) Then Exit Sub
    For Each f In fs.GetFolder(folder).Files
        If StrComp(f.Name, "table.xlsx", vbTextCompare) = 0 _
           Or StrComp(f.Name, "tableau.xlsx", vbTextCompare) = 0 Then   ' legacy French name
            batch = OpenTable(f.Path)
            If Not IsEmpty(batch) Then
                mRoiDrawing.Add Array(batch(0), batch(1), batch(2), batch(3), folder)
                Dim rangeD As Variant, headerRowD As Long
                Dim dictColsD As Object
                rangeD = batch(0)
                headerRowD = CLng(batch(1))
                Set dictColsD = batch(2)
                AggregateRoiDrawing rangeD, headerRowD, dictColsD, folderIdx, dictSeenRois, dictAreas
            End If
        End If
    Next f
    ' Previous_runs/ archive folders, ManualROIDrawing_<Channel>/ and legacy
    ' Detourage_<Canal>/ subfolders are skipped during the recursion: their
    ' per-channel table.xlsx only duplicates the ROOT recap table, which
    ' already contains every ROI of every channel (Channel column included)
    For Each s In fs.GetFolder(folder).SubFolders
        If StrComp(s.Name, "Previous_runs", vbTextCompare) <> 0 _
           And StrComp(Left$(s.Name, 17), "ManualROIDrawing_", vbTextCompare) <> 0 _
           And StrComp(Left$(s.Name, 10), "Detourage_", vbTextCompare) <> 0 Then
            ScanRoiDrawingTables s.Path, folderIdx, dictSeenRois, dictAreas
        End If
    Next s
End Sub

' -------------------------------------------------------------------------------------
'  Opens a workbook read-only. Returns:
'    Array(rng, header row, dictCols, names) or Empty on failure
'  rng    : all the values (UsedRange)
'  headerRow   : row containing "File" (0 if absent)
'  dictCols : column name in lowercase -> index
'  names     : column names in order (index 1..N)
' -------------------------------------------------------------------------------------
Private Function OpenTable(path As String) As Variant
    Dim wb As Workbook, ws As Worksheet
    Dim rng As Variant
    Dim r As Long, c As Long, rmax As Long, cmax As Long
    Dim headerRow As Long
    Dim dictCols As Object
    Dim names() As String
    Dim alreadyOpen As Boolean

    On Error GoTo Failed
    OpenTable = Empty

    alreadyOpen = False
    For Each wb In Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then alreadyOpen = True
    Next wb
    If Not alreadyOpen Then
        Application.DisplayAlerts = False
        Set wb = Workbooks.Open(Filename:=path, ReadOnly:=True)
        Application.DisplayAlerts = True
    End If
    Set ws = wb.Worksheets(1)
    rng = ws.UsedRange.Value
    If Not alreadyOpen Then wb.Close SaveChanges:=False

    If Not IsArray(rng) Then OpenTable = Empty: Exit Function

    cmax = UBound(rng, 2)
    ReDim names(1 To cmax)

    ' header row search ("File" cell within the first 10 rows)
    headerRow = 0
    rmax = UBound(rng, 1): If rmax > 10 Then rmax = 10
    For r = 1 To rmax
        For c = 1 To cmax
            If StrComp(Trim(CStr(rng(r, c))), "File", vbTextCompare) = 0 Then
                headerRow = r
                Exit For
            End If
        Next c
        If headerRow > 0 Then Exit For
    Next r

    Set dictCols = CreateObject("Scripting.Dictionary")
    If headerRow > 0 Then
        For c = 1 To cmax
            names(c) = Trim(CStr(rng(headerRow, c)))
            If names(c) <> "" And Not dictCols.Exists(LCase$(names(c))) Then
                dictCols.Add LCase$(names(c)), c
            End If
        Next c
    Else
        For c = 1 To cmax
            names(c) = "Col" & c
        Next c
    End If

    OpenTable = Array(rng, headerRow, dictCols, names)
    Exit Function

Failed:
    On Error Resume Next
    If Not alreadyOpen And Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    OpenTable = Empty
End Function

' -------------------------------------------------------------------------------------
'  Aggregation of GlobalTable (Weka): one row per detected object.
'  "No object detected" (Roi without number) creates the image but
'  counts as zero object.
' -------------------------------------------------------------------------------------
Private Sub AggregateWeka(rng As Variant, headerRow As Long, dictCols As Object, folderIdx As Long)
    Dim r As Long
    Dim fileName As String, base As String, key As String
    Dim d As Object
    Dim v As Variant
    Dim roiText As String
    Dim cellIdx As Long, cellKey As String
    Dim cellArr As Variant

    If Not IsArray(rng) Then Exit Sub
    If Not dictCols.Exists("file") Then Exit Sub

    For r = headerRow + 1 To UBound(rng, 1)
        fileName = Trim(CStr(CellValue(rng, r, dictCols, "file")))
        If fileName <> "" Then
            base = BaseName(fileName)
            If base <> "" Then
                Set d = RegisterImage(folderIdx, base)

                If dictCols.Exists("roi") Then
                    roiText = Trim(CStr(rng(r, dictCols("roi"))))
                Else
                    roiText = "1"
                End If
                If RoiNumber(roiText) >= 1 Then
                    d("count") = d("count") + 1
                    ' v1.0.1: Manual ROI column (index of the traced cell, 0 = none)
                    cellIdx = 0
                    If dictCols.Exists("manual roi") Then
                        v = CellValue(rng, r, dictCols, "manual roi")
                        If IsNumeric(v) Then cellIdx = CLng(v)
                        If cellIdx < 0 Then cellIdx = 0
                    End If
                    cellKey = folderIdx & "|" & base & "|" & cellIdx
                    If mWekaCells.Exists(cellKey) Then
                        cellArr = mWekaCells(cellKey)
                    Else
                        ReDim cellArr(0 To 6)
                        cellArr(0) = 0#: cellArr(1) = 0#: cellArr(2) = 0
                        cellArr(3) = 0#: cellArr(4) = 0
                        cellArr(5) = Empty: cellArr(6) = Empty
                        mWekaCells.Add cellKey, cellArr
                        mWekaCellKeys.Add cellKey
                    End If
                    cellArr(0) = cellArr(0) + 1
                    mWekaCells(cellKey) = cellArr
                    If dictCols.Exists("area") Then
                        v = rng(r, dictCols("area"))
                        If IsNumeric(v) Then
                            d("sumArea") = d("sumArea") + CDbl(v)
                            d("countArea") = d("countArea") + 1
                            cellArr = mWekaCells(cellKey)
                            cellArr(1) = cellArr(1) + CDbl(v)
                            cellArr(2) = cellArr(2) + 1
                            mWekaCells(cellKey) = cellArr
                        End If
                    End If
                    If dictCols.Exists("mean") Then
                        v = rng(r, dictCols("mean"))
                        If IsNumeric(v) Then
                            d("sumMean") = d("sumMean") + CDbl(v)
                            d("countMean") = d("countMean") + 1
                            cellArr = mWekaCells(cellKey)
                            cellArr(3) = cellArr(3) + CDbl(v)
                            cellArr(4) = cellArr(4) + 1
                            mWekaCells(cellKey) = cellArr
                        End If
                    End If
                    If dictCols.Exists("min") Then
                        v = rng(r, dictCols("min"))
                        If IsNumeric(v) Then
                            If IsEmpty(d("minInt")) Then
                                d("minInt") = CDbl(v)
                            ElseIf CDbl(v) < CDbl(d("minInt")) Then
                                d("minInt") = CDbl(v)
                            End If
                            cellArr = mWekaCells(cellKey)
                            If IsEmpty(cellArr(5)) Then
                                cellArr(5) = CDbl(v)
                            ElseIf CDbl(v) < CDbl(cellArr(5)) Then
                                cellArr(5) = CDbl(v)
                            End If
                            mWekaCells(cellKey) = cellArr
                        End If
                    End If
                    If dictCols.Exists("max") Then
                        v = rng(r, dictCols("max"))
                        If IsNumeric(v) Then
                            If IsEmpty(d("maxInt")) Then
                                d("maxInt") = CDbl(v)
                            ElseIf CDbl(v) > CDbl(d("maxInt")) Then
                                d("maxInt") = CDbl(v)
                            End If
                            cellArr = mWekaCells(cellKey)
                            If IsEmpty(cellArr(6)) Then
                                cellArr(6) = CDbl(v)
                            ElseIf CDbl(v) > CDbl(cellArr(6)) Then
                                cellArr(6) = CDbl(v)
                            End If
                            mWekaCells(cellKey) = cellArr
                        End If
                    End If
                End If

                FirstVal d, "thrMethod", rng, r, dictCols, "thr method"
                FirstVal d, "thrMin", rng, r, dictCols, "thr min"
                FirstVal d, "thrMax", rng, r, dictCols, "thr max"
                FirstVal d, "wekaPair", rng, r, dictCols, "weka pair"
                FirstVal d, "wekaModel", rng, r, dictCols, "weka model"
                FirstVal d, "wekaData", rng, r, dictCols, "weka data"
                FirstVal d, "wekaVersion", rng, r, dictCols, "weka version"
            End If
        End If
    Next r
End Sub

' -------------------------------------------------------------------------------------
'  Aggregation of a manual ROI drawing table: cell area (unique ROIs) and mean
'  cell intensity (all ROI x plane rows). Does NOT register the images:
'  the quantification sources drive the summary universe, and a folder
'  with pre-processing data only uses the fallback at the end of its scan.
' -------------------------------------------------------------------------------------
Private Sub AggregateRoiDrawing(rng As Variant, headerRow As Long, dictCols As Object, _
                              folderIdx As Long, dictSeenRois As Object, dictAreas As Object)
    Dim r As Long
    Dim fileName As String, base As String, key As String
    Dim roi As String, roiKey As String
    Dim v As Variant
    Dim areaVal As Double
    Dim roiCellKey As String

    If Not IsArray(rng) Then Exit Sub
    If Not dictCols.Exists("file") Then Exit Sub

    For r = headerRow + 1 To UBound(rng, 1)
        fileName = Trim(CStr(CellValue(rng, r, dictCols, "file")))
        If fileName <> "" Then
            base = BaseName(fileName)
            If base <> "" Then
                ' area: each unique ROI counted only once
                If dictCols.Exists("roi") And dictCols.Exists("area") Then
                    roi = Trim(CStr(CellValue(rng, r, dictCols, "roi")))
                    roiKey = folderIdx & "|" & base & "|" & roi
                    If Not dictSeenRois.Exists(roiKey) Then
                        dictSeenRois.Add roiKey, 1
                        v = CellValue(rng, r, dictCols, "area")
                        If IsNumeric(v) Then areaVal = CDbl(v) Else areaVal = 0
                        ' v1.0.1: per-ROI area (per-cell ventilation rows of the
                        ' summary); keyed by the drawing source base
                        roiCellKey = folderIdx & "|" & base & "|" & CLng(RoiNumber(roi))
                        If Not mRoiCellArea.Exists(roiCellKey) Then
                            mRoiCellArea.Add roiCellKey, areaVal
                        End If
                        If dictAreas.Exists(base) Then
                            dictAreas(base) = dictAreas(base) + areaVal
                        Else
                            dictAreas.Add base, areaVal
                        End If
                    End If
                End If
                ' mean intensity: all ROI x plane rows
                If dictCols.Exists("mean") Then
                    v = CellValue(rng, r, dictCols, "mean")
                    If IsNumeric(v) Then
                        key = folderIdx & "|" & base
                        If mCellSum.Exists(key) Then
                            mCellSum(key) = mCellSum(key) + CDbl(v)
                            mCellCount(key) = mCellCount(key) + 1
                        Else
                            mCellSum.Add key, CDbl(v)
                            mCellCount.Add key, 1
                        End If
                    End If
                End If
            End If
        End If
    Next r
End Sub

' -------------------------------------------------------------------------------------
'  Registers an image (key = folderIdx|base) in the summary universe,
'  driven by the QUANTIFICATION sources (Weka, Weka 3D, size
'  measurement). Creates the default statistics dictionary if needed
'  and returns it. A folder with pre-processing data only (manual ROI
'  drawing / image review) gets its images registered by the fallback
'  at the end of its scan.
' -------------------------------------------------------------------------------------
Private Function RegisterImage(folderIdx As Long, base As String) As Object
    Dim key As String
    Dim d As Object
    key = folderIdx & "|" & base
    If mImages.Exists(key) Then
        Set d = mImages(key)
    Else
        Set d = CreateObject("Scripting.Dictionary")
        d("count") = 0
        d("sumArea") = 0#: d("countArea") = 0
        d("sumMean") = 0#: d("countMean") = 0
        d("minInt") = Empty
        d("maxInt") = Empty
        d("sizeNb") = 0#: d("sizeSum") = 0#
        d("sizeUnit") = Empty
        d("t3Nb") = 0#: d("t3VolSum") = 0#
        d("t3NnSum") = 0#: d("t3NnNb") = 0#
        mImages.Add key, d
        mImageKeys.Add key
    End If
    Set RegisterImage = d
End Function

' -------------------------------------------------------------------------------------
'  v1.0.1: columns ignored by the Sum/Mean synthesis rows: Series #, Manual ROI
' (labels), Objects Mean/Min/Max Intensity and Thr Min/Max (averaging or
' summing them has no meaning).
' -------------------------------------------------------------------------------------
Private Function SynthSkip(colKey As String) As Boolean
    Select Case LCase$(colKey)
        Case "series", "manualroi", "objmeanint", "objminint", "objmaxint", "thrmin", "thrmax"
            SynthSkip = True
        Case Else
            SynthSkip = False
    End Select
End Function

' -------------------------------------------------------------------------------------
'  v1.0.1: value of one Summary column on a per-cell ventilation row.
'  Identity and image-level Weka info are inherited from the image row;
'  the per-cell columns come from the Weka "Manual ROI" accumulation and
'  from the per-ROI areas of the manual ROI drawing table; every other
'  column (B/C, size measurement, image review...) stays empty.
' -------------------------------------------------------------------------------------
Private Function VentValue(colKey As String, key As String, folderIdx As Long, cellIdx As Long) As Variant
    Dim base As String, sourceBase As String
    Dim ck As String
    Dim areaVal As Variant
    ck = LCase$(colKey)
    VentValue = Empty
    base = Mid$(key, InStr(key, "|") + 1)
    Select Case ck
        Case "manualroi"
            VentValue = CStr(cellIdx)
        Case "inputfolder"
            VentValue = mFolderNames(CStr(mFolders(folderIdx)))
        Case "file"
            FindArea base, mAreasPerFolder(folderIdx), sourceBase
            VentValue = sourceBase
        Case "objectcount"
            VentValue = WekaCellStat(folderIdx, base, cellIdx, "count")
        Case "objtotalarea"
            VentValue = WekaCellStat(folderIdx, base, cellIdx, "areasum")
        Case "objmeanarea"
            VentValue = WekaCellStat(folderIdx, base, cellIdx, "areamean")
        Case "objmeanint"
            VentValue = WekaCellStat(folderIdx, base, cellIdx, "meanint")
        Case "objminint"
            VentValue = WekaCellStat(folderIdx, base, cellIdx, "minint")
        Case "objmaxint"
            VentValue = WekaCellStat(folderIdx, base, cellIdx, "maxint")
        Case "cellarea", "density"
            areaVal = CellAreaFor(folderIdx, base, cellIdx)
            If ck = "cellarea" Then
                VentValue = areaVal
            ElseIf IsNumeric(areaVal) And CDbl(areaVal) > 0 Then
                VentValue = WekaCellStat(folderIdx, base, cellIdx, "count") / CDbl(areaVal) * 1000
            End If
        Case "thrmethod", "thrmin", "thrmax", "wekapair", "wekamodel", "wekadata", "wekaversion"
            VentValue = SummaryValue(colKey, key, mImages(key), folderIdx, 0)
    End Select
End Function

' -------------------------------------------------------------------------------------
'  v1.0.1: one Weka statistic of one cell of one image.
' -------------------------------------------------------------------------------------
Private Function WekaCellStat(folderIdx As Long, base As String, cellIdx As Long, stat As String) As Variant
    Dim k As String
    Dim a As Variant
    WekaCellStat = Empty
    k = folderIdx & "|" & base & "|" & cellIdx
    If stat = "count" Then
        If mWekaCells.Exists(k) Then WekaCellStat = mWekaCells(k)(0) Else WekaCellStat = 0
        Exit Function
    End If
    If Not mWekaCells.Exists(k) Then Exit Function
    a = mWekaCells(k)
    Select Case stat
        Case "areasum"
            If a(2) > 0 Then WekaCellStat = a(1)
        Case "areamean"
            If a(2) > 0 Then WekaCellStat = a(1) / a(2)
        Case "meanint"
            If a(4) > 0 Then WekaCellStat = a(3) / a(4)
        Case "minint"
            If Not IsEmpty(a(5)) Then WekaCellStat = a(5)
        Case "maxint"
            If Not IsEmpty(a(6)) Then WekaCellStat = a(6)
    End Select
End Function

' -------------------------------------------------------------------------------------
'  v1.0.1: area of one traced cell, from the per-ROI areas of the manual
'  ROI drawing table (resolved through the source base of the image).
' -------------------------------------------------------------------------------------
Private Function CellAreaFor(folderIdx As Long, base As String, cellIdx As Long) As Variant
    Dim sourceBase As String
    CellAreaFor = Empty
    FindArea base, mAreasPerFolder(folderIdx), sourceBase
    If mRoiCellArea.Exists(folderIdx & "|" & sourceBase & "|" & cellIdx) Then
        CellAreaFor = mRoiCellArea(folderIdx & "|" & sourceBase & "|" & cellIdx)
    End If
End Function

' -------------------------------------------------------------------------------------
'  v1.0.1: traced cells of one image = union of the cell indices seen in the
'  Weka "Manual ROI" accumulation and of the unique ROIs of the manual ROI
'  drawing table (through the source base). Returns the count and fills
'  arrCells() sorted ascending.
' -------------------------------------------------------------------------------------
Private Function CellsForImage(folderIdx As Long, base As String, ByRef arrCells() As Long) As Long
    Dim dict As Object
    Dim kv As Variant
    Dim k As String
    Dim p1 As Long, p2 As Long
    Dim cellIdx As Long
    Dim sourceBase As String
    Dim n As Long, i As Long, j As Long, tmpc As Long
    Set dict = CreateObject("Scripting.Dictionary")
    For Each kv In mWekaCells.Keys
        k = CStr(kv)
        If Left$(k, InStr(k, "|")) = folderIdx & "|" Then
            p1 = InStr(k, "|") + 1
            p2 = InStrRev(k, "|")
            If Mid$(k, p1, p2 - p1) = base Then
                cellIdx = CLng(Mid$(k, p2 + 1))
                If cellIdx >= 1 Then
                    If Not dict.Exists(cellIdx) Then dict.Add cellIdx, 1
                End If
            End If
        End If
    Next kv
    FindArea base, mAreasPerFolder(folderIdx), sourceBase
    For Each kv In mRoiCellArea.Keys
        k = CStr(kv)
        If Left$(k, InStr(k, "|")) = folderIdx & "|" Then
            p1 = InStr(k, "|") + 1
            p2 = InStrRev(k, "|")
            If Mid$(k, p1, p2 - p1) = sourceBase Then
                cellIdx = CLng(Mid$(k, p2 + 1))
                If cellIdx >= 1 Then
                    If Not dict.Exists(cellIdx) Then dict.Add cellIdx, 1
                End If
            End If
        End If
    Next kv
    n = dict.Count
    CellsForImage = n
    If n = 0 Then Exit Function
    ReDim arrCells(1 To n)
    i = 0
    For Each kv In dict.Keys
        i = i + 1
        arrCells(i) = CLng(kv)
    Next kv
    For i = 2 To n
        tmpc = arrCells(i)
        j = i - 1
        Do While j >= 1
            If arrCells(j) > tmpc Then
                arrCells(j + 1) = arrCells(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        arrCells(j + 1) = tmpc
    Next i
End Function

' -------------------------------------------------------------------------------------
'  Pre-processing-only folder (no image from the quantification sources):
'  registers its images from the manual ROI drawing tables first, then
'  from the image review observations, so they still appear in the summary.
' -------------------------------------------------------------------------------------
Private Sub RegisterFallbackImages(folderIdx As Long)
    Dim n0 As Long
    n0 = mImageKeys.Count
    RegisterFallbackFrom mRoiDrawing, folderIdx
    If mImageKeys.Count = n0 Then RegisterFallbackFrom mReview, folderIdx
End Sub

' -------------------------------------------------------------------------------------
'  Registers the images (File column) of the tables of one folder.
' -------------------------------------------------------------------------------------
Private Sub RegisterFallbackFrom(src As Collection, folderIdx As Long)
    Dim batch As Variant
    Dim rng As Variant, headerRow As Long
    Dim dictCols As Object
    Dim r As Long
    Dim fileName As String, base As String
    For Each batch In src
        If FolderIndex(CStr(batch(4))) = folderIdx Then
            rng = batch(0): headerRow = CLng(batch(1)): Set dictCols = batch(2)
            If IsArray(rng) Then
                If dictCols.Exists("file") Then
                    For r = headerRow + 1 To UBound(rng, 1)
                        fileName = Trim(CStr(rng(r, dictCols("file"))))
                        If fileName <> "" Then
                            base = BaseName(fileName)
                            If base <> "" Then RegisterImage folderIdx, base
                        End If
                    Next r
                End If
            End If
        End If
    Next batch
End Sub
' -------------------------------------------------------------------------------------
'  Aggregation of the Weka 3D batch table: one row per 3D object
'  ("No object detected" counts as zero).
' -------------------------------------------------------------------------------------
Private Sub AggregateWeka3D(rng As Variant, headerRow As Long, dictCols As Object, folderIdx As Long)
    Dim r As Long
    Dim fileName As String, base As String
    Dim d As Object
    Dim v As Variant
    Dim objText As String

    If Not IsArray(rng) Then Exit Sub
    If Not dictCols.Exists("file") Then Exit Sub

    For r = headerRow + 1 To UBound(rng, 1)
        fileName = Trim(CStr(CellValue(rng, r, dictCols, "file")))
        If fileName <> "" Then
            base = BaseName(fileName)
            If base <> "" Then
                Set d = RegisterImage(folderIdx, base)
                If dictCols.Exists("object") Then
                    objText = Trim(CStr(CellValue(rng, r, dictCols, "object")))
                Else
                    objText = "1"
                End If
                If RoiNumber(objText) >= 1 Then
                    d("t3Nb") = CDbl(d("t3Nb")) + 1
                    If dictCols.Exists("volume") Then
                        v = CellValue(rng, r, dictCols, "volume")
                        If IsNumeric(v) And Not IsEmpty(v) Then d("t3VolSum") = CDbl(d("t3VolSum")) + CDbl(v)
                    End If
                    If dictCols.Exists("nn distance") Then
                        v = CellValue(rng, r, dictCols, "nn distance")
                        If IsNumeric(v) And Not IsEmpty(v) Then
                            d("t3NnSum") = CDbl(d("t3NnSum")) + CDbl(v)
                            d("t3NnNb") = CDbl(d("t3NnNb")) + 1
                        End If
                    End If
                End If
            End If
        End If
    Next r
End Sub

' -------------------------------------------------------------------------------------
'  Aggregation of the size measurement recap: number of measured lines,
'  mean/min/max length and unit, per image.
' -------------------------------------------------------------------------------------
Private Sub AggregateSize(rng As Variant, headerRow As Long, dictCols As Object, folderIdx As Long)
    Dim r As Long
    Dim fileName As String, base As String
    Dim d As Object
    Dim v As Variant
    Dim lenVal As Double

    If Not IsArray(rng) Then Exit Sub
    If Not dictCols.Exists("file") Then Exit Sub

    For r = headerRow + 1 To UBound(rng, 1)
        fileName = Trim(CStr(CellValue(rng, r, dictCols, "file")))
        If fileName <> "" Then
            base = BaseName(fileName)
            If base <> "" Then
                Set d = RegisterImage(folderIdx, base)
                If dictCols.Exists("length") Then
                    v = CellValue(rng, r, dictCols, "length")
                    If Not IsEmpty(v) Then
                        If IsNumeric(v) And Trim(CStr(v)) <> "" Then
                            lenVal = CDbl(v)
                            d("sizeNb") = CDbl(d("sizeNb")) + 1
                            d("sizeSum") = CDbl(d("sizeSum")) + lenVal
                            ' (v1.8: the per-image min/max lengths are not used anymore)
                        End If
                    End If
                End If
                If dictCols.Exists("unit") Then
                    If IsEmpty(d("sizeUnit")) Then FirstVal d, "sizeUnit", rng, r, dictCols, "unit"
                End If
            End If
        End If
    Next r
End Sub

' -------------------------------------------------------------------------------------
'  True if the data type is present in the scan (source = catalog column).
' -------------------------------------------------------------------------------------
Private Function TypeAvailable(source As String) As Boolean
    Select Case source
        Case "Weka": TypeAvailable = (mWeka.Count > 0)
        Case "Weka 3D": TypeAvailable = (mWeka3D.Count > 0)
        Case "Manual ROI Drawing": TypeAvailable = (mRoiDrawing.Count > 0)
        Case "Size measurement": TypeAvailable = (mSize.Count > 0)
        Case "Image review": TypeAvailable = (mReview.Count > 0 Or mReviewBC.Count > 0)
        Case "B/C": TypeAvailable = (mReviewBC.Count > 0)
        Case "Weka+Manual ROI Drawing": TypeAvailable = (mWeka.Count > 0 And mRoiDrawing.Count > 0)
        Case Else: TypeAvailable = True
    End Select
End Function

' -------------------------------------------------------------------------------------
'  Names of the data types detected in the scan (for the messages).
' -------------------------------------------------------------------------------------
Private Function DetectedDataText() As String
    Dim s As String
    If mWeka.Count > 0 Then s = s & "Weka, "
    If mWeka3D.Count > 0 Then s = s & "Weka 3D, "
    If mRoiDrawing.Count > 0 Then s = s & "Manual ROI Drawing, "
    If mSize.Count > 0 Then s = s & "Size measurement, "
    If mReview.Count > 0 Or mReviewBC.Count > 0 Then s = s & "Image review, "
    If mReviewBC.Count > 0 Then s = s & "B/C, "
    If Len(s) > 2 Then s = Left$(s, Len(s) - 2)
    If s = "" Then s = "none"
    DetectedDataText = s
End Function

' -------------------------------------------------------------------------------------
'  Value of a column (by lowercase name) in a row of a range.
' -------------------------------------------------------------------------------------
Private Function CellValue(rng As Variant, r As Long, dictCols As Object, colName As String) As Variant
    If dictCols.Exists(colName) Then
        CellValue = rng(r, dictCols(colName))
    Else
        CellValue = Empty
    End If
End Function

' -------------------------------------------------------------------------------------
'  Stores the first non-empty value of a column for an image.
' -------------------------------------------------------------------------------------
Private Sub FirstVal(d As Object, storageKey As String, rng As Variant, _
                        r As Long, dictCols As Object, colName As String)
    Dim v As Variant
    If dictCols.Exists(colName) Then
        v = rng(r, dictCols(colName))
        If Not IsEmpty(v) Then
            If Trim(CStr(v)) <> "" Then
                If IsEmpty(d(storageKey)) Then d(storageKey) = v
            End If
        End If
    End If
End Sub

' -------------------------------------------------------------------------------------
'  Object number contained in the Roi column ("Roi1", "Roi2"... or a plain
'  number); a value without a number (e.g. "No object detected") returns 0.
' -------------------------------------------------------------------------------------
Private Function RoiNumber(value As String) As Double
    Dim s As String, i As Long, ch As String
    value = Trim$(value)
    If IsNumeric(value) Then
        RoiNumber = CDbl(value)
        Exit Function
    End If
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If ch >= "0" And ch <= "9" Then s = s & ch
    Next i
    If s = "" Then
        RoiNumber = 0
    Else
        RoiNumber = CDbl(s)
    End If
End Function

' -------------------------------------------------------------------------------------
'  Base name of a file: path and extension removed, legacy "-Modif"
'  suffix (old versions) removed.
' -------------------------------------------------------------------------------------
Private Function BaseName(name As String) As String
    Dim s As String, p As Long
    s = name
    p = InStrRev(s, "\"): If p > 0 Then s = Mid$(s, p + 1)
    p = InStrRev(s, "/"): If p > 0 Then s = Mid$(s, p + 1)
    p = InStrRev(s, ".")
    If p > 1 Then s = Left$(s, p - 1)
    If Len(s) > 6 Then
        If Right$(s, 6) = "-Modif" Then s = Left$(s, Len(s) - 6)
    End If
    BaseName = Trim$(s)
End Function

' -------------------------------------------------------------------------------------
'  Finds the area matching a Weka image: if the full base (e.g.
'  "Snap-3456_EGFP") is not in the manual ROI drawing table, the last "_xxx"
'  segment is removed until the source file name is found.
' -------------------------------------------------------------------------------------
Private Function FindArea(base As String, dictAreas As Object, ByRef sourceBase As String) As Variant
    Dim s As String, p As Long
    s = base
    Do While Len(s) > 0
        If dictAreas.Exists(s) Then
            sourceBase = s
            FindArea = dictAreas(s)
            Exit Function
        End If
        p = InStrRev(s, "_")
        If p <= 1 Then Exit Do
        s = Left$(s, p - 1)
    Loop
    sourceBase = base
    FindArea = Empty
End Function

' -------------------------------------------------------------------------------------
'  Catalog of the possible summary columns:
'  Array(key, display name, source, default, info)
' -------------------------------------------------------------------------------------
Private Function ColumnCatalog() As Collection
    ' One c.Add line per entry: NO line continuation (the former
    ' single Array(...) of 26 entries exceeded the VBA limit of
    ' 25 " _" continuations per statement and broke the import)
    Dim c As Collection
    Set c = New Collection
    c.Add Array("series", "Series #", "-", "Yes", "Row number (1, 2, 3...)")
    c.Add Array("file", "File", "-", "Yes", "Source image file of the row (all data types)")
    c.Add Array("inputFolder", "Input_folder", "-", "No", "Source data folder (multi-folder)")
    c.Add Array("cellArea", "Area", "Manual ROI Drawing", "Yes", "Cell area (sum of unique ROIs)")
    c.Add Array("cellMeanInt", "Mean Intensity", "Manual ROI Drawing", "No", "Mean intensity (ROI x slices)")
    c.Add Array("objectCount", "Number of Objects", "Weka", "Yes", "Number of detected objects (0 if none)")
    c.Add Array("objMeanArea", "Objects Mean Area", "Weka", "No", "Mean area of the objects")
    c.Add Array("objTotalArea", "Objects Total Area", "Weka", "No", "Sum of the object areas")
    c.Add Array("objMeanInt", "Objects Mean Intensity", "Weka", "No", "Mean intensity (Mean) of the objects")
    c.Add Array("objMinInt", "Objects Min Intensity", "Weka", "No", "Minimum intensity of the objects")
    c.Add Array("objMaxInt", "Objects Max Intensity", "Weka", "No", "Maximum intensity of the objects")
    c.Add Array("thrMethod", "Thr Method", "Weka", "No", "Thresholding method")
    c.Add Array("thrMin", "Thr Min", "Weka", "No", "Lower threshold bound")
    c.Add Array("thrMax", "Thr Max", "Weka", "No", "Upper threshold bound")
    c.Add Array("wekaPair", "Weka Pair", "Weka", "No", "Model/data pair used")
    c.Add Array("wekaModel", "Weka Model", "Weka", "No", "Model file .model")
    c.Add Array("wekaData", "Weka Data", "Weka", "No", "Data file .arff")
    c.Add Array("wekaVersion", "Weka Version", "Weka", "No", "TWS plugin version")
    c.Add Array("density", "Objects per 1000 µm²", "Weka+Manual ROI Drawing", "Yes", "Objects per 1000 µm²: Objects / Area x 1000")
    c.Add Array("sizeNb", "Measured lines", "Size measurement", "Yes", "Number of measured lines per image")
    c.Add Array("sizeMean", "Length", "Size measurement", "Yes", "Measured length (mean if several lines per image)")
    c.Add Array("sizeUnit", "Unit", "Size measurement", "No", "Length unit of the images")
    c.Add Array("DYN|B|b/c min|first", "B/C Min (first)", "B/C", "No", "Brightness/Contrast minimum of the first channel")
    c.Add Array("DYN|B|b/c max|first", "B/C Max (first)", "B/C", "No", "Brightness/Contrast maximum of the first channel")
    c.Add Array("DYN|R|observation|first", "Observation", "Image review", "No", "Free observation written during the image review (first value per image)")
    Set ColumnCatalog = c
End Function

' -------------------------------------------------------------------------------------
'  Display name of a catalog column from its key.
' -------------------------------------------------------------------------------------
Private Function DisplayName(key As String) As String
    Dim cat As Variant, e As Variant
    If Not mDynNames Is Nothing Then
        If mDynNames.Exists(key) Then
            DisplayName = CStr(mDynNames(key))
            Exit Function
        End If
    End If
    Set cat = ColumnCatalog()
    For Each e In cat
        If CStr(e(0)) = key Then
            DisplayName = CStr(e(1))
            Exit Function
        End If
    Next e
    DisplayName = key
End Function

' -------------------------------------------------------------------------------------
'  Key of a catalog column from its display name ("" if unknown).
' -------------------------------------------------------------------------------------
Private Function KeyOfName(colName As String) As String
    Dim cat As Variant, e As Variant
    KeyOfName = ""
    Set cat = ColumnCatalog()
    For Each e In cat
        If StrComp(CStr(e(1)), colName, vbTextCompare) = 0 Then
            KeyOfName = CStr(e(0))
            Exit Function
        End If
    Next e
End Function

' -------------------------------------------------------------------------------------
'  Key of a DYNAMIC column written in the Parameters sheet:
'    <source>: <column>        -> mean per image (first value if text column)
'    <source>: <column> (sum) / (first) / (min) / (max)
'    <source> = Weka / Manual ROI Drawing / Size measurement / Weka 3D /
'               Image review (observations)
'    statistics over the detected-object rows for Weka and Weka 3D, over
'    all the rows for the other sources
'  French equivalents ("Detourage:", (somme), (première)) are also accepted.
'  Returns "" if the line does not follow this syntax.
' -------------------------------------------------------------------------------------
Private Function DynamicKey(colName As String) As String
    Dim s As String, sNoSpaces As String, source As String, mode As String
    Dim p As Long
    Dim modifier As String

    DynamicKey = ""
    s = Trim$(colName)
    If s = "" Then Exit Function
    sNoSpaces = Replace(s, " ", "")          ' spaces are tolerated

    If InStr(1, sNoSpaces, "manualroidrawing:", vbTextCompare) = 1 Then
        source = "D"
    ElseIf InStr(1, sNoSpaces, "détourage:", vbTextCompare) = 1 Then
        source = "D"
    ElseIf InStr(1, sNoSpaces, "detourage:", vbTextCompare) = 1 Then
        source = "D"
    ElseIf InStr(1, sNoSpaces, "weka:", vbTextCompare) = 1 Then
        source = "W"
    ElseIf InStr(1, sNoSpaces, "sizemeasurement:", vbTextCompare) = 1 Then
        source = "S"
    ElseIf InStr(1, sNoSpaces, "weka3d:", vbTextCompare) = 1 Then
        source = "3"
    ElseIf InStr(1, sNoSpaces, "imagereview:", vbTextCompare) = 1 Then
        source = "R"
    ElseIf InStr(1, sNoSpaces, "b/c:", vbTextCompare) = 1 Then
        source = "B"
    Else
        Exit Function
    End If

    ' column name: text after the first ":"
    s = Trim$(Mid$(s, InStr(s, ":") + 1))

    mode = "mean"
    p = InStrRev(s, "(")
    If p > 0 Then
        modifier = LCase$(Trim$(Replace(Replace(Mid$(s, p), "(", ""), ")", "")))
        Select Case modifier
            Case "somme", "sum": mode = "sum"
            Case "première", "premiere", "first": mode = "first"
            Case "min": mode = "min"
            Case "max": mode = "max"
        End Select
        s = Trim$(Left$(s, p - 1))
    End If

    If s = "" Then Exit Function
    DynamicKey = "DYN|" & source & "|" & LCase$(s) & "|" & mode
End Function

' -------------------------------------------------------------------------------------
'  Index of the selected folder CONTAINING this path (0 if not found).
'  A manual ROI drawing table may sit in a ManualROIDrawing_<Channel>/ subfolder: what
'  counts is the selected root folder.
' -------------------------------------------------------------------------------------
Private Function FolderIndex(path As String) As Long
    Dim i As Long, root As String
    For i = 1 To mFolders.Count
        root = CStr(mFolders(i))
        If StrComp(Left$(path, Len(root)), root, vbTextCompare) = 0 Then
            If Len(path) = Len(root) Then
                FolderIndex = i
                Exit Function
            ElseIf Mid$(path, Len(root) + 1, 1) = Application.PathSeparator Then
                FolderIndex = i
                Exit Function
            End If
        End If
    Next i
    FolderIndex = 0
End Function

' -------------------------------------------------------------------------------------
'  Name of the selected folder containing this path (root folder, even if
'  the table comes from a ManualROIDrawing_<Channel>/ subfolder).
' -------------------------------------------------------------------------------------
Private Function SourceFolderName(path As String) As String
    Dim i As Long
    i = FolderIndex(path)
    If i > 0 Then
        SourceFolderName = CStr(mFolderNames(CStr(mFolders(i))))
    Else
        SourceFolderName = ""
    End If
End Function

' -------------------------------------------------------------------------------------
'  Computes the values of a dynamic column for all the images:
'  one pass over the source tables, aggregated per image by mode.
' -------------------------------------------------------------------------------------
Private Function PrepareDynamic(dynKey As String) As Boolean
    Dim parts() As String
    Dim source As String, colLower As String, mode As String
    Dim batches As Collection
    Dim batch As Variant
    Dim rng As Variant, headerRow As Long
    Dim dictCols As Object
    Dim r As Long
    Dim fileName As String, base As String, key As String
    Dim v As Variant, x As Double
    Dim st As Variant
    Dim roiOk As Boolean
    Dim dictOut As Object, res As Object
    Dim k As Variant

    On Error GoTo Failed
    PrepareDynamic = False

    parts = Split(dynKey, "|")            ' DYN, source, column, mode
    If UBound(parts) < 3 Then Exit Function
    source = parts(1): colLower = parts(2): mode = parts(3)

    Select Case source
        Case "W": Set batches = mWeka
        Case "D": Set batches = mRoiDrawing
        Case "S": Set batches = mSize
        Case "3": Set batches = mWeka3D
        Case "R": Set batches = mReview
        Case "B": Set batches = mReviewBC
        Case Else: Exit Function
    End Select

    Set dictOut = CreateObject("Scripting.Dictionary")

    For Each batch In batches
        rng = batch(0): headerRow = CLng(batch(1)): Set dictCols = batch(2)
        If IsArray(rng) Then
            If dictCols.Exists("file") And dictCols.Exists(colLower) Then
                For r = headerRow + 1 To UBound(rng, 1)
                    fileName = Trim(CStr(rng(r, dictCols("file"))))
                    If fileName <> "" Then
                        base = BaseName(fileName)
                        If base <> "" Then
                            key = FolderIndex(CStr(batch(4))) & "|" & base
                            v = rng(r, dictCols(colLower))
                            If Not IsEmpty(v) Then
                                If Trim(CStr(v)) <> "" Then
                                    If dictOut.Exists(key) Then
                                        st = dictOut(key)
                                    Else
                                        st = Array(0#, 0#, Empty, Empty, False, Empty)
                                    End If
                                    ' first non-empty value (all rows)
                                    If Not st(4) Then
                                        st(4) = True
                                        st(5) = v
                                    End If
                                    ' numeric statistics: detected objects for
                                    ' Weka, all rows for manual ROI drawing
                                    If source = "W" And dictCols.Exists("roi") Then
                                        roiOk = (RoiNumber(Trim(CStr(rng(r, dictCols("roi"))))) >= 1)
                                    ElseIf source = "3" And dictCols.Exists("object") Then
                                        roiOk = (RoiNumber(Trim(CStr(rng(r, dictCols("object"))))) >= 1)
                                    Else
                                        roiOk = True
                                    End If
                                    If roiOk And IsNumeric(v) Then
                                        x = CDbl(v)
                                        st(0) = st(0) + x
                                        st(1) = st(1) + 1
                                        If IsEmpty(st(2)) Then
                                            st(2) = x
                                        ElseIf x < st(2) Then
                                            st(2) = x
                                        End If
                                        If IsEmpty(st(3)) Then
                                            st(3) = x
                                        ElseIf x > st(3) Then
                                            st(3) = x
                                        End If
                                    End If
                                    dictOut(key) = st
                                End If
                            End If
                        End If
                    End If
                Next r
            End If
        End If
    Next batch

    If dictOut.Count = 0 Then Exit Function

    Set res = CreateObject("Scripting.Dictionary")
    For Each k In dictOut.Keys
        st = dictOut(k)
        Select Case mode
            Case "first"
                res(k) = st(5)
            Case "sum"
                If st(1) > 0 Then res(k) = st(0)
            Case "min"
                If st(1) > 0 Then res(k) = st(2)
            Case "max"
                If st(1) > 0 Then res(k) = st(3)
            Case Else                        ' mean, or first value if text
                If st(1) > 0 Then
                    res(k) = st(0) / st(1)
                Else
                    res(k) = st(5)
                End If
        End Select
    Next k

    If mDynValues.Exists(dynKey) Then mDynValues.Remove dynKey
    mDynValues.Add dynKey, res
    PrepareDynamic = True
    Exit Function

Failed:
    PrepareDynamic = False
End Function

' -------------------------------------------------------------------------------------
'  "Parameters" sheet of this workbook, if it exists.
' -------------------------------------------------------------------------------------
Private Function GetParametersSheet() As Worksheet
    On Error Resume Next
    Set GetParametersSheet = ThisWorkbook.Worksheets("Parameters")
    On Error GoTo 0
End Function

' -------------------------------------------------------------------------------------
'  Creation of the "Parameters" sheet (in this workbook) with the detected
'  data and the default values. The workbook is saved.
' -------------------------------------------------------------------------------------
Private Sub BuildParametersSheet()
    Dim ws As Worksheet
    Dim cat As Variant, e As Variant
    Dim r As Long, i As Long

    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Parameters").Delete
    ThisWorkbook.Worksheets("Parametres").Delete   ' legacy French sheet of the former versions
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set ws = ThisWorkbook.Worksheets.Add
    On Error Resume Next
    ws.Name = "Parameters"
    On Error GoTo 0

    ws.Range("A1").Value = "SUMMARY PARAMETERS - ScopeQuant Summary"
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Change the cells then run the macro again: it will offer to use these parameters."
    ws.Range("A3").Value = "Include = Yes or No; Order = position of the column in the summary."
    ws.Range("A4").Value = "Dynamic columns allowed: 'Weka:', 'Manual ROI Drawing:',"
    ws.Range("A5").Value = "   'Size measurement:', 'Weka 3D:', 'Image review:', 'B/C:' + <column> (mean; (sum), (first), (min), (max))"
    ws.Range("A6").Value = "Detected data: " & mFolders.Count & " folder(s), " & _
                           mImageKeys.Count & " image(s)" & _
                           ": " & DetectedDataText()
    ws.Range("A7").Value = "Sheet layout: v1.0"

    ws.Range("A8").Value = "'Object detection' sheet (Weka, per object):"
    ws.Range("B8").Value = IIf(mWeka.Count > 0, "Yes", "No")
    ws.Range("A9").Value = "'Manual ROI Drawing' sheet (per ROI x channel x plane):"
    ws.Range("B9").Value = IIf(mRoiDrawing.Count > 0, "Yes", "No")
    ws.Range("A10").Value = "'Weka 3D' sheet (per 3D object):"
    ws.Range("B10").Value = IIf(mWeka3D.Count > 0, "Yes", "No")
    ws.Range("A11").Value = "'Size measurement' sheet (per measured line):"
    ws.Range("B11").Value = IIf(mSize.Count > 0, "Yes", "No")
    ws.Range("A12").Value = "'Image review' + 'B-C' sheets (observations + brightness/contrast):"
    ws.Range("B12").Value = IIf(mReview.Count > 0 Or mReviewBC.Count > 0, "Yes", "No")
    ws.Range("A13").Value = "Sum row (total) at the bottom of the summary:"
    ws.Range("B13").Value = "Yes"
    ws.Range("A14").Value = "Mean row (average) at the bottom of the summary:"
    ws.Range("B14").Value = "Yes"
    ws.Range("A15").Value = "Merge Input_folder cells (No = easier sorting/filtering):"
    ws.Range("B15").Value = "Yes"

    ws.Range("A16").Value = "Order"
    ws.Range("B16").Value = "Include"
    ws.Range("C16").Value = "Column"
    ws.Range("D16").Value = "Source"
    ws.Range("E16").Value = "Info"
    ws.Range("F16").Value = "Detected data"
    ws.Range("A16:F16").Font.Bold = True

    Set cat = ColumnCatalog()
    r = 16
    i = 0
    For Each e In cat
        r = r + 1
        i = i + 1
        ws.Cells(r, 1).Value = i
        ' v1.9: the Include value is ADAPTIVE, exactly like the detail
        ' sheet options: EVERY line whose source is detected -> "Yes",
        ' a source that is not detected -> "No" (the "Detected data"
        ' column already says "not available")
        If TypeAvailable(CStr(e(2))) Then
            ws.Cells(r, 2).Value = "Yes"
            ws.Cells(r, 6).Value = "available"
        Else
            ws.Cells(r, 2).Value = "No"
            ws.Cells(r, 6).Value = "not available"
        End If
        ws.Cells(r, 3).Value = CStr(e(1))
        ws.Cells(r, 4).Value = CStr(e(2))
        ws.Cells(r, 5).Value = CStr(e(4))
    Next e

    ' columns detected in the source files (to copy for the dynamic lines)
    WriteDetectedColumns ws

    ws.Columns("A:F").AutoFit
    ThisWorkbook.Activate
    ws.Activate
    ThisWorkbook.Save

    ' trap: if the macro is installed in PERSONAL.XLSB, the sheet is created
    ' in a hidden workbook and remains invisible
    If StrComp(ThisWorkbook.Name, "PERSONAL.XLSB", vbTextCompare) = 0 Then
        MsgBox "WARNING: the macro is installed in PERSONAL.XLSB (hidden workbook)." & vbCr & _
               "The Parameters sheet was just created there, but that workbook is invisible." & vbCr & vbCr & _
               "Move the module to ScopeQuant_Summary.xlsm:" & vbCr & _
               "1. Alt+F11 then Ctrl+R" & vbCr & _
               "2. right-click the module under PERSONAL.XLSB > Remove" & vbCr & _
               "3. select VBAProject (ScopeQuant_Summary.xlsm) > File > Import File > .bas", _
               vbExclamation, "ScopeQuant Summary"
    End If
End Sub

' -------------------------------------------------------------------------------------
'  Reads the "Parameters" sheet. Returns False if unreadable or empty.
'  "Yes"/"No" values are expected; French "Oui"/"Non" also accepted.
' -------------------------------------------------------------------------------------
Private Function ReadParameters(ws As Worksheet, ByRef objectsSheet As Boolean, _
                                 ByRef roiDrawingSheet As Boolean, ByRef sheet3D As Boolean, _
                                 ByRef sizeSheet As Boolean, ByRef reviewSheet As Boolean, _
                                 ByRef totalRow As Boolean, ByRef averageRow As Boolean, _
                                 ByRef columns As Collection) As Boolean
    Dim r As Long
    Dim colName As String, colKey As String
    Dim tmp As Collection
    Dim aOrder() As Long, aKey() As String
    Dim i As Long, j As Long
    Dim tmpOrder As Long, tmpKey As String
    Dim n As Long

    On Error GoTo Failed
    ReadParameters = False

    ' layout marker: a sheet (or a template) written by another layout
    ' cannot be read safely with the current layout
    If StrComp(CStr(ws.Range("A7").Value), "Sheet layout: v1.0", vbTextCompare) <> 0 Then Exit Function

    objectsSheet = IsYes(ws.Range("B8").Value)
    roiDrawingSheet = IsYes(ws.Range("B9").Value)
    sheet3D = IsYes(ws.Range("B10").Value)
    sizeSheet = IsYes(ws.Range("B11").Value)
    reviewSheet = IsYes(ws.Range("B12").Value)
    totalRow = IsYes(ws.Range("B13").Value)
    averageRow = IsYes(ws.Range("B14").Value)
    mMergeCells = Not (IsNo(ws.Range("B15").Value))

    Set columns = New Collection
    Set tmp = New Collection
    Set mDynNames = CreateObject("Scripting.Dictionary")
    r = 17
    Do While Trim(CStr(ws.Cells(r, 3).Value)) <> ""
        If IsYes(ws.Cells(r, 2).Value) Then
            colName = Trim(CStr(ws.Cells(r, 3).Value))
            colKey = KeyOfName(colName)
            If colKey = "" Then colKey = DynamicKey(colName)
            If colKey <> "" Then
                If Left$(colKey, 4) = "DYN|" Then
                    If Not mDynNames.Exists(colKey) Then mDynNames.Add colKey, colName
                End If
                If IsNumeric(ws.Cells(r, 1).Value) Then
                    tmpOrder = CLng(ws.Cells(r, 1).Value)
                Else
                    tmpOrder = 9999
                End If
                tmp.Add Array(tmpOrder, colKey)
            End If
        End If
        r = r + 1
    Loop

    n = tmp.Count
    If n = 0 Then Exit Function

    ReDim aOrder(1 To n): ReDim aKey(1 To n)
    For i = 1 To n
        aOrder(i) = CLng(tmp(i)(0))
        aKey(i) = CStr(tmp(i)(1))
    Next i

    ' bubble sort by Order
    For i = 1 To n - 1
        For j = i + 1 To n
            If aOrder(j) < aOrder(i) Then
                tmpOrder = aOrder(i): aOrder(i) = aOrder(j): aOrder(j) = tmpOrder
                tmpKey = aKey(i): aKey(i) = aKey(j): aKey(j) = tmpKey
            End If
        Next j
    Next i
    For i = 1 To n
        columns.Add aKey(i)
    Next i

    ReadParameters = (columns.Count > 0)
    Exit Function

Failed:
    ReadParameters = False
End Function

' -------------------------------------------------------------------------------------
'  True if a cell contains Yes (or the French Oui).
' -------------------------------------------------------------------------------------
Private Function IsYes(v As Variant) As Boolean
    Dim s As String
    s = UCase(Trim(CStr(v)))
    IsYes = (s = "OUI" Or s = "YES")
End Function

' -------------------------------------------------------------------------------------
'  True if a cell contains No (or the French Non).
' -------------------------------------------------------------------------------------
Private Function IsNo(v As Variant) As Boolean
    Dim s As String
    s = UCase(Trim(CStr(v)))
    IsNo = (s = "NON" Or s = "NO")
End Function

' -------------------------------------------------------------------------------------
'  Default parameters (without a Parameters sheet).
' -------------------------------------------------------------------------------------
Private Sub DefaultParameters(ByRef objectsSheet As Boolean, ByRef roiDrawingSheet As Boolean, _
                                 ByRef sheet3D As Boolean, ByRef sizeSheet As Boolean, _
                                 ByRef reviewSheet As Boolean, _
                                 ByRef totalRow As Boolean, ByRef averageRow As Boolean, _
                                 ByRef columns As Collection)
    Dim cat As Variant, e As Variant
    Set columns = New Collection
    objectsSheet = (mWeka.Count > 0)
    roiDrawingSheet = (mRoiDrawing.Count > 0)
    sheet3D = (mWeka3D.Count > 0)
    sizeSheet = (mSize.Count > 0)
    reviewSheet = (mReview.Count > 0 Or mReviewBC.Count > 0)
    totalRow = True
    averageRow = True
    mMergeCells = True
    Set cat = ColumnCatalog()
    ' v1.9: consistent with the Parameters sheet: every DETECTED source
    ' is included (the catalog defaults are not used as filters anymore)
    For Each e In cat
        If TypeAvailable(CStr(e(2))) Then columns.Add CStr(e(0))
    Next e
End Sub

' -------------------------------------------------------------------------------------
'  Generates the final workbook: "Summary" + one detail sheet per
'  available data type ("Object detection", "Manual ROI Drawing",
'  "Weka 3D", "Size measurement", "Image review", "B-C"), formatting and
'  save. Returns the created path.
' -------------------------------------------------------------------------------------
Private Function GenerateWorkbook(columns As Collection, objectsSheet As Boolean, _
                                  roiDrawingSheet As Boolean, sheet3D As Boolean, _
                                  sizeSheet As Boolean, reviewSheet As Boolean, _
                                  totalRow As Boolean, averageRow As Boolean, _
                                  saveFolder As String) As String
    Dim wb As Workbook
    Dim wsSummary As Worksheet
    Dim rowCount As Long, colCount As Long
    Dim tbl As Variant
    Dim colKeys() As String
    Dim i As Long, j As Long
    Dim key As String
    Dim d As Object
    Dim folderIdx As Long
    Dim path As String
    Dim sumVal As Double, numCount As Long
    Dim y As Long
    Dim baseName As String, k As Long
    Dim ck As String, insPos As Long
    Dim hasCells As Boolean
    Dim nc As Long, cellTot As Long, rr As Long
    Dim imgCellNb() As Long
    Dim imgCellArr As Variant
    Dim arrTmp() As Long
    Dim ventRow() As Boolean

    Set wb = Workbooks.Add(xlWBATWorksheet)      ' new workbook with one sheet
    Set wsSummary = wb.Worksheets(1)
    wsSummary.Name = "Summary"

    ' ---------- v1.0.1: per-cell ventilation plan (Manual ROI) ----------
    ' Cells of each image = union of the "Manual ROI" indices seen in the
    ' Weka table and of the unique ROIs of the manual ROI drawing table.
    ' Images with >= 2 cells get one ventilation row per cell under their
    ' image row; images with exactly 1 cell are labelled with its number.
    ReDim imgCellNb(1 To mImageKeys.Count)
    ReDim imgCellArr(1 To mImageKeys.Count)
    cellTot = 0
    For i = 1 To mImageKeys.Count
        key = CStr(mImageKeys(i))
        folderIdx = CLng(Left$(key, InStr(key, "|") - 1))
        baseName = Mid$(key, InStr(key, "|") + 1)
        nc = CellsForImage(folderIdx, baseName, arrTmp)
        imgCellNb(i) = nc
        If nc > 0 Then
            imgCellArr(i) = arrTmp
            If nc >= 2 Then cellTot = cellTot + nc
        Else
            imgCellArr(i) = Empty
        End If
    Next i

    rowCount = mImageKeys.Count + cellTot
    ' v1.0.1: the fixed "Manual ROI" column is only inserted when at least
    ' one image has a traced cell (an Image review / size measurement only
    ' dataset keeps its original column set)
    hasCells = False
    For i = 1 To mImageKeys.Count
        If imgCellNb(i) >= 1 Then hasCells = True
    Next i
    If hasCells Then colCount = columns.Count + 1 Else colCount = columns.Count
    ReDim colKeys(1 To colCount)
    ReDim ventRow(1 To rowCount)
    ReDim tbl(1 To rowCount, 1 To colCount)

    ' forced insertion of the "Manual ROI" column after "File" (or first)
    insPos = 0
    For j = 1 To columns.Count
        ck = LCase$(CStr(columns(j)))
        If ck = "file" Then
            insPos = j + 1
        ElseIf ck = "inputfolder" And insPos = 0 Then
            insPos = j + 1
        End If
    Next j
    If insPos = 0 Then insPos = 1
    For j = 1 To colCount
        If hasCells And j = insPos Then
            colKeys(j) = "manualroi"
        ElseIf hasCells And j > insPos Then
            colKeys(j) = CStr(columns(j - 1))
        Else
            colKeys(j) = CStr(columns(j))
        End If
    Next j

    For j = 1 To colCount
        If colKeys(j) = "manualroi" Then
            wsSummary.Cells(1, j).Value = "Manual ROI"
        Else
            wsSummary.Cells(1, j).Value = DisplayName(colKeys(j))
        End If
    Next j

    ' preparation of the dynamic columns (one pass per column)
    Set mDynValues = CreateObject("Scripting.Dictionary")
    For j = 1 To colCount
        If Left$(colKeys(j), 4) = "DYN|" Then PrepareDynamic colKeys(j)
    Next j

    rr = 0
    For i = 1 To mImageKeys.Count
        key = CStr(mImageKeys(i))
        folderIdx = CLng(Left$(key, InStr(key, "|") - 1))
        Set d = mImages(key)
        rr = rr + 1
        For j = 1 To colCount
            If colKeys(j) = "manualroi" Then
                If imgCellNb(i) = 1 Then
                    tbl(rr, j) = CStr(imgCellArr(i)(1))
                ElseIf imgCellNb(i) >= 2 Then
                    tbl(rr, j) = "All ROI"
                Else
                    tbl(rr, j) = Empty
                End If
            Else
                tbl(rr, j) = SummaryValue(colKeys(j), key, d, folderIdx, i)
            End If
        Next j
        ' v1.0.1: one ventilation row per cell under multi-cell images
        If imgCellNb(i) >= 2 Then
            For k = 1 To imgCellNb(i)
                rr = rr + 1
                ventRow(rr) = True
                For j = 1 To colCount
                    tbl(rr, j) = VentValue(colKeys(j), key, folderIdx, CLng(imgCellArr(i)(k)))
                Next j
            Next k
        End If
    Next i

    wsSummary.Range(wsSummary.Cells(2, 1), wsSummary.Cells(rowCount + 1, colCount)).Value = tbl

    ' ---------- synthesis rows (Sum / Mean) ----------
    ' only numeric columns are summed (Series # excluded); v1.0.1: the
    ' per-cell ventilation rows are skipped (no double counting)
    If totalRow Then
        y = rowCount + 2
        For j = 1 To colCount
            If Not SynthSkip(colKeys(j)) Then
                sumVal = 0: numCount = 0
                For i = 1 To rowCount
                    If Not ventRow(i) Then
                        If IsNumeric(tbl(i, j)) And Not IsEmpty(tbl(i, j)) Then
                            sumVal = sumVal + CDbl(tbl(i, j))
                            numCount = numCount + 1
                        End If
                    End If
                Next i
                If numCount > 0 Then wsSummary.Cells(y, j).Value = sumVal
            End If
        Next j
        wsSummary.Cells(y, 1).Value = "Sum"
        wsSummary.Range(wsSummary.Cells(y, 1), wsSummary.Cells(y, colCount)).Font.Bold = True
    End If
    If averageRow Then
        y = rowCount + 2 + IIf(totalRow, 1, 0)
        For j = 1 To colCount
            If Not SynthSkip(colKeys(j)) Then
                sumVal = 0: numCount = 0
                For i = 1 To rowCount
                    If Not ventRow(i) Then
                        If IsNumeric(tbl(i, j)) And Not IsEmpty(tbl(i, j)) Then
                            sumVal = sumVal + CDbl(tbl(i, j))
                            numCount = numCount + 1
                        End If
                    End If
                Next i
                If numCount > 0 Then wsSummary.Cells(y, j).Value = sumVal / numCount
            End If
        Next j
        wsSummary.Cells(y, 1).Value = "Mean"
        wsSummary.Range(wsSummary.Cells(y, 1), wsSummary.Cells(y, colCount)).Font.Bold = True
    End If

    ' ---------- detail sheets (one per available data type) ----------
    If objectsSheet Then DetailSheet "Object detection", "Input_folder", wb, mWeka
    If roiDrawingSheet Then DetailSheet "Manual ROI Drawing", "Input_folder", wb, mRoiDrawing
    If sheet3D Then DetailSheet "Weka 3D", "Input_folder", wb, mWeka3D
    If sizeSheet Then DetailSheet "Size measurement", "Input_folder", wb, mSize
    If reviewSheet Then BuildReviewSheet "Image review", "Input_folder", wb, mReview
    If reviewSheet Then DetailSheet "B-C", "Input_folder", wb, mReviewBC

    ' ---------- summary formatting ----------
    With wsSummary
        With .Range(.Cells(1, 1), .Cells(1, colCount))
            .Font.Bold = True
            With .Interior
                .Pattern = xlSolid
                .PatternColorIndex = xlAutomatic
                .Color = 65280
            End With
            With .Borders(xlEdgeBottom)
                .LineStyle = xlDouble
                .Weight = xlThick
            End With
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        With .Range(.Cells(2, 1), .Cells(rowCount + 1, colCount))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        For j = 1 To colCount
            Select Case colKeys(j)
                Case "cellArea", "objectCount", "sizeNb"
                    .Columns(j).NumberFormat = "#,##0"
                Case "density"
                    .Columns(j).NumberFormat = "#,##0.00000"
                Case "objMeanArea", "objTotalArea", "objMeanInt", "objMinInt", _
                     "objMaxInt", "cellMeanInt", "sizeMean"
                    .Columns(j).NumberFormat = "#,##0.000"
            End Select
        Next j
        .Cells.EntireColumn.AutoFit
    End With

    ' ---------- merging of identical Input_folder cells ----------
    If mMergeCells Then
        For j = 1 To colCount
            If colKeys(j) = "inputFolder" Then
                MergeColumn wsSummary, j, 2, rowCount + 1
            End If
        Next j
    End If

    ' ---------- sorting/filtering on the headers ----------
    wsSummary.Range(wsSummary.Cells(1, 1), wsSummary.Cells(1, colCount)).AutoFilter

    ' ---------- save (unique name: no summary is ever overwritten) ----------
    baseName = saveFolder & Application.PathSeparator & _
              "GlobalResultsTable_" & Format(Now, "yyyy-mm-dd~h\hmm")
    path = baseName & ".xlsx"
    k = 0
    Do While Len(Dir(path)) > 0 And k <= 50
        k = k + 1
        If k = 1 Then
            path = baseName & "_" & Format(Now, "ss") & ".xlsx"
        Else
            path = baseName & "_" & Format(Now, "ss") & "_" & k & ".xlsx"
        End If
    Loop
    Application.DisplayAlerts = False
    wb.SaveAs Filename:=path, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    GenerateWorkbook = path
End Function

' -------------------------------------------------------------------------------------
'  List of the column names of the first table of a batch collection.
' -------------------------------------------------------------------------------------
Private Function ColumnNamesList(batches As Collection) As String
    Dim batch As Variant, names As Variant
    Dim c As Long, s As String
    If batches.Count = 0 Then
        ColumnNamesList = "(none)"
        Exit Function
    End If
    batch = batches(1)
    names = batch(3)
    For c = LBound(names) To UBound(names)
        If Trim(CStr(names(c))) <> "" Then
            If s <> "" Then s = s & ", "
            s = s & CStr(names(c))
        End If
    Next c
    ColumnNamesList = s
End Function

' -------------------------------------------------------------------------------------
'  Lists, in column G of the Parameters sheet, the columns detected in the
'  files of EVERY available data type (to copy for the dynamic column lines).
'  Future data types: add one WriteOneDetectedLine call below.
' -------------------------------------------------------------------------------------
Private Sub WriteDetectedColumns(ws As Worksheet)
    Dim r As Long
    Dim src As Collection
    ws.Range("G13").Value = "Detected columns (for dynamic lines)"
    ws.Range("G13").Font.Bold = True
    r = 13
    Set src = mWeka
    WriteOneDetectedLine ws, r, "Weka", src
    Set src = mRoiDrawing
    WriteOneDetectedLine ws, r, "Manual ROI Drawing", src
    Set src = mWeka3D
    WriteOneDetectedLine ws, r, "Weka 3D", src
    Set src = mSize
    WriteOneDetectedLine ws, r, "Size measurement", src
    Set src = mReview
    WriteOneDetectedLine ws, r, "Image review", src
    Set src = mReviewBC
    WriteOneDetectedLine ws, r, "B/C", src
    If r = 13 Then ws.Range("G14").Value = "(no data)"
End Sub

Private Sub WriteOneDetectedLine(ws As Worksheet, ByRef r As Long, srcLabel As String, src As Collection)
    If src.Count > 0 Then
        r = r + 1
        ws.Cells(r, 7).Value = srcLabel & ": " & ColumnNamesList(src)
    End If
End Sub

' -------------------------------------------------------------------------------------
'  PARAMETER TEMPLATES: the whole Parameters sheet is stored in a unicode
'  text file (TSV) in the Settings_Templates folder next to this workbook.
' -------------------------------------------------------------------------------------
Private Function SettingsFolder() As String
    Dim fs As Object, d As String
    d = ThisWorkbook.Path & Application.PathSeparator & "Settings_Templates"
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(d) Then
        On Error Resume Next
        fs.CreateFolder d
        On Error GoTo 0
    End If
    SettingsFolder = d
End Function

' -------------------------------------------------------------------------------------
'  Cleaned file name (Windows-forbidden characters removed).
' -------------------------------------------------------------------------------------
Private Function CleanName(name As String) As String
    Dim s As String, i As Long, ch As String
    Dim forbiddenChars As String
    forbiddenChars = "\/:*?" & Chr$(34) & "<>|"
    s = Trim$(name)
    CleanName = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(forbiddenChars, ch) = 0 Then CleanName = CleanName & ch
    Next i
End Function

' -------------------------------------------------------------------------------------
'  Names of the saved templates (without extension).
' -------------------------------------------------------------------------------------
Private Function ListTemplates() As Collection
    Dim fs As Object, f As Object
    Dim legacyDir As String, e As Variant, alreadyListed As Boolean
    Set ListTemplates = New Collection
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.FolderExists(SettingsFolder()) Then
        For Each f In fs.GetFolder(SettingsFolder()).Files
            If LCase$(fs.GetExtensionName(f.Name)) = "txt" Then
                ListTemplates.Add fs.GetBaseName(f.Name)
            End If
        Next f
    End If
    ' legacy: the templates saved by the former versions (folder Reglages_Bilan) are still listed
    legacyDir = ThisWorkbook.Path & Application.PathSeparator & "Reglages_Bilan"
    If StrComp(legacyDir, SettingsFolder(), vbTextCompare) <> 0 And fs.FolderExists(legacyDir) Then
        For Each f In fs.GetFolder(legacyDir).Files
            If LCase$(fs.GetExtensionName(f.Name)) = "txt" Then
                alreadyListed = False
                For Each e In ListTemplates
                    If StrComp(CStr(e), fs.GetBaseName(f.Name), vbTextCompare) = 0 Then alreadyListed = True
                Next e
                If Not alreadyListed Then ListTemplates.Add fs.GetBaseName(f.Name)
            End If
        Next f
    End If
End Function

' -------------------------------------------------------------------------------------
'  Saves the Parameters sheet under a template name.
' -------------------------------------------------------------------------------------
Private Sub SaveTemplate(ws As Worksheet, templateName As String)
    Dim fs As Object, fileName As Object
    Dim rng As Variant
    Dim r As Long, c As Long, lineText As String
    Dim templatePath As String

    On Error GoTo Failed

    Set fs = CreateObject("Scripting.FileSystemObject")
    templatePath = SettingsFolder() & Application.PathSeparator & _
                   CleanName(templateName) & ".txt"

    rng = ws.UsedRange.Value
    If Not IsArray(rng) Then Exit Sub

    Set fileName = fs.CreateTextFile(templatePath, True, True)   ' overwrite, unicode
    For r = 1 To UBound(rng, 1)
        lineText = ""
        For c = 1 To UBound(rng, 2)
            If c > 1 Then lineText = lineText & vbTab
            lineText = lineText & CStr(rng(r, c))
        Next c
        fileName.WriteLine lineText
    Next r
    fileName.Close
    Exit Sub

Failed:
    MsgBox "Could not save the template: " & Err.Description, _
           vbExclamation, "ScopeQuant Summary"
End Sub

' -------------------------------------------------------------------------------------
'  Writes a template into the Parameters sheet (unicode TSV).
' -------------------------------------------------------------------------------------
Private Function LoadTemplate(ws As Worksheet, templateName As String) As Boolean
    Dim fs As Object, ts As Object
    Dim textAll As String
    Dim lines() As String, cells() As String
    Dim r As Long, c As Long
    Dim templatePath As String

    On Error GoTo Failed
    LoadTemplate = False

    Set fs = CreateObject("Scripting.FileSystemObject")
    templatePath = SettingsFolder() & Application.PathSeparator & _
                   CleanName(templateName) & ".txt"
    If Not fs.FileExists(templatePath) Then Exit Function

    Set ts = fs.OpenTextFile(templatePath, 1, False, -1)   ' read, unicode
    textAll = ts.ReadAll
    ts.Close
    lines = Split(textAll, vbCrLf)

    ws.Cells.Clear
    For r = 0 To UBound(lines)
        If r < 100 Then                       ' safety limit
            cells = Split(lines(r), vbTab)
            For c = 0 To UBound(cells)
                If cells(c) <> "" Then
                    If IsNumeric(cells(c)) Then
                        ws.Cells(r + 1, c + 1).Value = CDbl(cells(c))
                    Else
                        ws.Cells(r + 1, c + 1).Value = cells(c)
                    End If
                End If
            Next c
        End If
    Next r

    ' minimal formatting back (Cells.Clear removes the bold)
    ws.Range("A1").Font.Bold = True
    ws.Range("A13:E13").Font.Bold = True
    ws.Range("G13").Font.Bold = True
    ws.Columns("A:F").AutoFit

    LoadTemplate = True
    Exit Function

Failed:
    LoadTemplate = False
End Function

' -------------------------------------------------------------------------------------
'  Full template choice and loading: lists the templates, recreates the
'  Parameters sheet in the current layout, writes the template, updates
'  the data-dependent information, reads the parameters.
'  Returns False if cancelled or failed.
' -------------------------------------------------------------------------------------
Private Function ChooseAndLoadTemplate(ByRef wsParams As Worksheet, ByRef objectsSheet As Boolean, _
                                  ByRef roiDrawingSheet As Boolean, ByRef sheet3D As Boolean, _
                                  ByRef sizeSheet As Boolean, ByRef reviewSheet As Boolean, _
                                  ByRef totalRow As Boolean, ByRef averageRow As Boolean, _
                                  ByRef columns As Collection) As Boolean
    Dim templates As Collection, m As Variant
    Dim listText As String, iM As Long
    Dim reply As String, templateName As String

    ChooseAndLoadTemplate = False

    Set templates = ListTemplates()
    If templates.Count = 0 Then
        MsgBox "No template saved yet." & vbCr & _
               "Templates are created with the question ""Save these " & _
               "parameters as a template?"" after a generation.", _
               vbInformation, "ScopeQuant Summary"
        Exit Function
    End If

    listText = ""
    iM = 0
    For Each m In templates
        iM = iM + 1
        listText = listText & iM & ") " & CStr(m) & vbCr
    Next m

    reply = InputBox("Available templates:" & vbCr & listText & vbCr & _
                   "Name or number of the template to load:", "ScopeQuant Summary")
    If Trim$(reply) = "" Then Exit Function          ' cancelled

    templateName = ""
    If IsNumeric(Trim$(reply)) Then
        If CLng(Trim$(reply)) >= 1 And CLng(Trim$(reply)) <= templates.Count Then
            templateName = CStr(templates(CLng(Trim$(reply))))
        End If
    End If
    If templateName = "" Then templateName = Trim$(reply)

    ' recreate the sheet in the current layout then load the template into it
    BuildParametersSheet
    Set wsParams = GetParametersSheet()
    If wsParams Is Nothing Then Exit Function

    If Not LoadTemplate(wsParams, templateName) Then
        MsgBox "Template not found: " & templateName, vbExclamation, "ScopeQuant Summary"
        Exit Function
    End If

    ' a template written with an older layout would corrupt the new rows
    If StrComp(CStr(wsParams.Range("A7").Value), "Sheet layout: v1.0", vbTextCompare) <> 0 Then
        MsgBox "This template was saved with an older sheet layout." & vbCr & _
               "It cannot be used as is (the Parameters sheet kept its new layout)." & vbCr & _
               "Adjust the parameters and save a new template.", _
               vbExclamation, "ScopeQuant Summary"
        Exit Function
    End If

    ' update the information depending on the current data
    wsParams.Range("A6").Value = "Detected data: " & mFolders.Count & " folder(s), " & _
                                mImageKeys.Count & " image(s)" & _
                                ": " & DetectedDataText()
    WriteDetectedColumns wsParams

    ChooseAndLoadTemplate = ReadParameters(wsParams, objectsSheet, roiDrawingSheet, sheet3D, _
                                     sizeSheet, reviewSheet, totalRow, averageRow, columns)
End Function

' -------------------------------------------------------------------------------------
'  Value of a summary column for an image.
' -------------------------------------------------------------------------------------
' -------------------------------------------------------------------------------------
'  Value of a dynamic column for an image key, stripping the "_<Channel>"
'  suffix of a transferred image until the raw-image key is found (same
'  stripping logic as FindArea: review/B-C data is registered under the
'  RAW image name, rows often come from <base>_<Channel> images).
' -------------------------------------------------------------------------------------
Private Function DynValue(mDyn As Object, key As String) As Variant
    Dim s As String, p As Long
    DynValue = Empty
    s = key
    Do While Len(s) > 0
        If mDyn.Exists(s) Then
            DynValue = mDyn(s)
            Exit Function
        End If
        p = InStrRev(s, "_")
        If p <= 1 Then Exit Do
        s = Left$(s, p - 1)
    Loop
End Function

Private Function SummaryValue(colKey As String, key As String, d As Object, _
                              folderIdx As Long, rowNum As Long) As Variant
    Dim base As String, sourceBase As String
    Dim dictAreasFolder As Object
    Dim areaVal As Variant, countVal As Variant

    ' dynamic column (freely added in the Parameters sheet); the "_<Channel>"
    ' suffix of a transferred image is stripped until the raw-image key is
    ' found (review/B-C data is registered under the RAW image name)
    If Left$(colKey, 4) = "DYN|" Then
        If mDynValues.Exists(colKey) Then SummaryValue = DynValue(mDynValues(colKey), key)
        Exit Function
    End If

    Select Case colKey
        Case "series": SummaryValue = rowNum
        Case "inputFolder": SummaryValue = mFolderNames(CStr(mFolders(folderIdx)))
        Case "file"
            base = Mid$(key, InStr(key, "|") + 1)
            Set dictAreasFolder = mAreasPerFolder(folderIdx)
            FindArea base, dictAreasFolder, sourceBase
            SummaryValue = sourceBase
        Case "cellArea"
            ' areas are stored under the source file name:
            ' the "_Channel" suffix of the image key is removed to find them
            SummaryValue = FindArea(key, mAreas, sourceBase)
        Case "objectCount"
            SummaryValue = d("count")
        Case "density"
            areaVal = FindArea(key, mAreas, sourceBase)
            If Not IsEmpty(areaVal) Then
                If CDbl(areaVal) > 0 Then
                    SummaryValue = CDbl(d("count")) / CDbl(areaVal) * 1000
                End If
            End If
        Case "objMeanArea"
            If d("countArea") > 0 Then SummaryValue = d("sumArea") / d("countArea")
        Case "objTotalArea"
            If d("countArea") > 0 Then SummaryValue = d("sumArea")
        Case "objMeanInt"
            If d("countMean") > 0 Then SummaryValue = d("sumMean") / d("countMean")
        Case "objMinInt": SummaryValue = d("minInt")
        Case "objMaxInt": SummaryValue = d("maxInt")
        Case "thrMethod": SummaryValue = d("thrMethod")
        Case "thrMin": SummaryValue = d("thrMin")
        Case "thrMax": SummaryValue = d("thrMax")
        Case "wekaPair": SummaryValue = d("wekaPair")
        Case "wekaModel": SummaryValue = d("wekaModel")
        Case "wekaData": SummaryValue = d("wekaData")
        Case "wekaVersion": SummaryValue = d("wekaVersion")
        Case "cellMeanInt"
            countVal = FindArea(key, mCellCount, sourceBase)
            If Not IsEmpty(countVal) Then
                If CDbl(countVal) > 0 Then
                    SummaryValue = CDbl(FindArea(key, mCellSum, sourceBase)) / CDbl(countVal)
                End If
            End If
        Case "sizeNb": SummaryValue = d("sizeNb")
        Case "sizeMean"
            If CDbl(d("sizeNb")) > 0 Then SummaryValue = CDbl(d("sizeSum")) / CDbl(d("sizeNb"))
        Case "sizeUnit": SummaryValue = d("sizeUnit")
    End Select
End Function

' -------------------------------------------------------------------------------------
'  Detail sheet: raw copy of all the tables (all the detected columns; if
'  folderColName is not empty, a folder column is added in first position
'  under that name).
' -------------------------------------------------------------------------------------
Private Sub DetailSheet(sheetName As String, folderColName As String, wb As Workbook, batches As Collection)
    Dim ws As Worksheet
    Dim batch As Variant, refBatch As Variant
    Dim refNames As Variant
    Dim cmaxRef As Long
    Dim refLower() As String
    Dim dictCols As Object
    Dim total As Long, rr As Long
    Dim r As Long, c As Long
    Dim rng As Variant, headerRow As Long
    Dim tbl() As Variant
    Dim folderName As String
    Dim withFolderCol As Boolean, offset As Long, totalCols As Long

    If batches.Count = 0 Then Exit Sub
    refBatch = batches(1)
    refNames = refBatch(3)
    cmaxRef = UBound(refNames)

    ReDim refLower(1 To cmaxRef)
    For c = 1 To cmaxRef
        refLower(c) = LCase$(CStr(refNames(c)))
    Next c

    ' folder column in first position only if a name is provided
    withFolderCol = (folderColName <> "")
    If withFolderCol Then offset = 1 Else offset = 0
    totalCols = cmaxRef + offset

    ' count the non-empty rows
    total = 0
    For Each batch In batches
        rng = batch(0): headerRow = CLng(batch(1)): Set dictCols = batch(2)
        If IsArray(rng) Then
            For r = headerRow + 1 To UBound(rng, 1)
                If Not IsEmptyRow(rng, r, dictCols, refLower) Then total = total + 1
            Next r
        End If
    Next batch
    If total = 0 Then Exit Sub

    ' data copy
    ReDim tbl(1 To total, 1 To totalCols)
    rr = 0
    For Each batch In batches
        rng = batch(0): headerRow = CLng(batch(1)): Set dictCols = batch(2)
        If IsArray(rng) Then
            folderName = SourceFolderName(CStr(batch(4)))
            For r = headerRow + 1 To UBound(rng, 1)
                If Not IsEmptyRow(rng, r, dictCols, refLower) Then
                    rr = rr + 1
                    If withFolderCol Then tbl(rr, 1) = folderName
                    For c = 1 To cmaxRef
                        If refLower(c) <> "" Then
                            If dictCols.Exists(refLower(c)) Then
                                tbl(rr, c + offset) = rng(r, dictCols(refLower(c)))
                            End If
                        End If
                    Next c
                End If
            Next r
        End If
    Next batch

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    On Error Resume Next
    ws.Name = sheetName
    On Error GoTo 0
    If withFolderCol Then ws.Cells(1, 1).Value = folderColName
    For c = 1 To cmaxRef
        ws.Cells(1, c + offset).Value = refNames(c)
    Next c
    ws.Range(ws.Cells(2, 1), ws.Cells(1 + total, totalCols)).Value = tbl
    ws.Rows(1).Font.Bold = True
    ws.Cells.EntireColumn.AutoFit

    ' merging of identical Input_folder cells (first column)
    If withFolderCol And mMergeCells Then MergeColumn ws, 1, 2, 1 + total

    ' sorting/filtering on the headers
    ws.Range(ws.Cells(1, 1), ws.Cells(1, totalCols)).AutoFilter
End Sub

' -------------------------------------------------------------------------------------
'  "Image review" detail sheet: one row per observation (File x Channel)
'  from ImageReview_Observations.xlsx. Since v1.3 the B/C values are NOT
'  merged here anymore: they have their own "B/C" detail sheet and they
'  are available in the summary via the dynamic columns 'B/C: <column>'.
' -------------------------------------------------------------------------------------
Private Sub BuildReviewSheet(sheetName As String, folderColName As String, wb As Workbook, _
                             obs As Collection)
    Dim ws As Worksheet
    Dim batch As Variant
    Dim rng As Variant, headerRow As Long
    Dim dictCols As Object
    Dim r As Long
    Dim fileName As String
    Dim folderName As String
    Dim deviceVal As Variant
    Dim tbl() As Variant
    Dim withFolderCol As Boolean, offset As Long, totalCols As Long
    Dim rr As Long, total As Long


    ' count the observation rows
    total = 0
    For Each batch In obs
        rng = batch(0): headerRow = CLng(batch(1)): Set dictCols = batch(2)
        If IsArray(rng) Then
            If dictCols.Exists("file") Then
                For r = headerRow + 1 To UBound(rng, 1)
                    If Trim(CStr(rng(r, dictCols("file")))) <> "" Then total = total + 1
                Next r
            End If
        End If
    Next batch
    If total = 0 Then Exit Sub

    withFolderCol = (folderColName <> "")
    If withFolderCol Then offset = 1 Else offset = 0
    totalCols = offset + 8

    ' data copy
    ReDim tbl(1 To total, 1 To totalCols)
    rr = 0
    For Each batch In obs
        rng = batch(0): headerRow = CLng(batch(1)): Set dictCols = batch(2)
        If IsArray(rng) Then
            If dictCols.Exists("file") Then
                folderName = SourceFolderName(CStr(batch(4)))
                For r = headerRow + 1 To UBound(rng, 1)
                    fileName = Trim(CStr(rng(r, dictCols("file"))))
                    If fileName <> "" Then
                        rr = rr + 1
                        If withFolderCol Then tbl(rr, 1) = folderName
                        tbl(rr, offset + 1) = CellValue(rng, r, dictCols, "date")
                        tbl(rr, offset + 2) = fileName
                        ' Device column: "Device" (ScopeQuant Workflow v1.8.1+),
                        ' legacy files still write "Model"
                        deviceVal = CellValue(rng, r, dictCols, "device")
                        If IsEmpty(deviceVal) Then deviceVal = CellValue(rng, r, dictCols, "model")
                        tbl(rr, offset + 3) = deviceVal
                        tbl(rr, offset + 4) = CellValue(rng, r, dictCols, "objective")
                        tbl(rr, offset + 5) = CellValue(rng, r, dictCols, "channel")
                        tbl(rr, offset + 6) = CellValue(rng, r, dictCols, "intensity")
                        tbl(rr, offset + 7) = CellValue(rng, r, dictCols, "acqtime")
                        tbl(rr, offset + 8) = CellValue(rng, r, dictCols, "observation")
                    End If
                Next r
            End If
        End If
    Next batch

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    On Error Resume Next
    ws.Name = sheetName
    On Error GoTo 0
    If withFolderCol Then ws.Cells(1, 1).Value = folderColName
    ws.Cells(1, offset + 1).Value = "Date"
    ws.Cells(1, offset + 2).Value = "File"
    ws.Cells(1, offset + 3).Value = "Device"
    ws.Cells(1, offset + 4).Value = "Objective"
    ws.Cells(1, offset + 5).Value = "Channel"
    ws.Cells(1, offset + 6).Value = "Intensity"
    ws.Cells(1, offset + 7).Value = "AcqTime"
    ws.Cells(1, offset + 8).Value = "Observation"
    ws.Range(ws.Cells(2, 1), ws.Cells(1 + total, totalCols)).Value = tbl
    ws.Rows(1).Font.Bold = True
    ws.Cells.EntireColumn.AutoFit

    ' merging of identical Input_folder cells (first column)
    If withFolderCol And mMergeCells Then MergeColumn ws, 1, 2, 1 + total

    ' sorting/filtering on the headers
    ws.Range(ws.Cells(1, 1), ws.Cells(1, totalCols)).AutoFilter
End Sub

' -------------------------------------------------------------------------------------
'  True if all the reference columns are empty for that row.
' -------------------------------------------------------------------------------------
Private Function IsEmptyRow(rng As Variant, r As Long, dictCols As Object, _
                           refLower() As String) As Boolean
    Dim c As Long, v As Variant
    IsEmptyRow = True
    For c = LBound(refLower) To UBound(refLower)
        If refLower(c) <> "" Then
            If dictCols.Exists(refLower(c)) Then
                v = rng(r, dictCols(refLower(c)))
                If Not IsEmpty(v) Then
                    If Trim(CStr(v)) <> "" Then
                        IsEmptyRow = False
                        Exit Function
                    End If
                End If
            End If
        End If
    Next c
End Function

' -------------------------------------------------------------------------------------
'  Merges consecutive cells of identical content in a column (used for
'  Input_folder: one single block per folder).
' -------------------------------------------------------------------------------------
Private Sub MergeColumn(ws As Worksheet, column As Long, rowFirst As Long, rowLast As Long)
    Dim r As Long, startRow As Long, endRow As Long
    Dim v As String
    If rowLast <= rowFirst Then Exit Sub
    Application.DisplayAlerts = False          ' suppresses the merge alert
    startRow = rowFirst
    Do While startRow <= rowLast
        v = CStr(ws.Cells(startRow, column).Value)
        endRow = startRow
        Do While endRow < rowLast
            If CStr(ws.Cells(endRow + 1, column).Value) = v Then
                endRow = endRow + 1
            Else
                Exit Do
            End If
        Loop
        If endRow > startRow And Trim$(v) <> "" Then
            ws.Range(ws.Cells(startRow, column), ws.Cells(endRow, column)).Merge
            ws.Cells(startRow, column).VerticalAlignment = xlCenter
        End If
        startRow = endRow + 1
    Loop
    Application.DisplayAlerts = True
End Sub

' -------------------------------------------------------------------------------------
'  Zip archive of a data folder (feature inherited from the original macro):
'  saves the complete results folder at summary time.
'  The zip is created OUTSIDE the archived folder (parent folder if needed).
'  Cascade of methods: tar, then WinRAR, then 7-Zip, then PowerShell, then
'  Windows Shell. Every created archive is validated: it must contain the
'  source files (an incomplete archive is rejected).
' -------------------------------------------------------------------------------------
' -------------------------------------------------------------------------------------
'  Deletes a partial archive left by a failed cascade method, so the next
'  method never updates a corrupt zip. The zip name is unique per run, so
'  an older archive can never be touched here.
' -------------------------------------------------------------------------------------
Private Sub DeletePartialZip(zipPath As String)
    On Error Resume Next
    If Len(Dir(zipPath)) > 0 Then Kill zipPath
    On Error GoTo 0
End Sub

Private Sub CreateZip(dataFolder As String, saveFolder As String)
    Dim fs As Object
    Dim zipPath As String, targetFolder As String
    Dim archiveOk As Boolean
    Dim report As String
    Dim baseName As String, k As Long

    On Error GoTo ZipError

    Set fs = CreateObject("Scripting.FileSystemObject")

    targetFolder = saveFolder
    If StrComp(saveFolder, dataFolder, vbTextCompare) = 0 Then
        targetFolder = fs.GetFolder(dataFolder).ParentFolder.Path
    End If

    ' unique name: if an archive already exists for the same minute, the
    ' seconds then a counter are added (no archive is ever overwritten)
    baseName = targetFolder & Application.PathSeparator & _
              fs.GetFolder(dataFolder).Name & "_" & _
              Format(Now, "yyyy-mm-dd~h\hmm")
    zipPath = baseName & ".zip"
    k = 0
    Do While Len(Dir(zipPath)) > 0 And k <= 50
        k = k + 1
        If k = 1 Then
            zipPath = baseName & "_" & Format(Now, "ss") & ".zip"
        Else
            zipPath = baseName & "_" & Format(Now, "ss") & "_" & k & ".zip"
        End If
    Loop

    report = ""
    archiveOk = ZipByTar(dataFolder, zipPath, report)
    If Not archiveOk Then DeletePartialZip zipPath: archiveOk = ZipByWinRAR(dataFolder, zipPath, report)
    If Not archiveOk Then DeletePartialZip zipPath: archiveOk = ZipBy7Zip(dataFolder, zipPath, report)
    If Not archiveOk Then DeletePartialZip zipPath: archiveOk = ZipByPowerShell(dataFolder, zipPath, report)
    If Not archiveOk Then DeletePartialZip zipPath: archiveOk = ZipByShell(dataFolder, zipPath, report)

    If archiveOk Then
        If Len(report) > 0 Then
            MsgBox "Archive created:" & vbCr & zipPath & vbCr & vbCr & _
                   "Warnings:" & vbCr & report, vbInformation, "ScopeQuant Summary"
        Else
            MsgBox "Archive created:" & vbCr & zipPath, vbInformation, "ScopeQuant Summary"
        End If
    Else
        MsgBox "The archive could not be created automatically." & vbCr & vbCr & _
               "Details per method:" & vbCr & report & vbCr & _
               "If the antivirus blocked the attempts (check its blocked" & vbCr & _
               "events / protection history), add an exclusion for Excel or" & vbCr & _
               "this workbook and retry, or compress the folder manually." & vbCr & vbCr & _
               "Folder to archive: " & dataFolder & vbCr & _
               "Target archive: " & zipPath & vbCr & vbCr & _
               "Manual test: press the Windows key, type cmd, Enter, then:" & vbCr & _
               "tar -a -c -f """ & zipPath & """ """ & dataFolder & """", _
               vbExclamation, "ScopeQuant Summary"
    End If
    Exit Sub

ZipError:
    MsgBox "The zip archive could not be created:" & vbCr & _
           "error #" & Err.Number & ": " & Err.Description, _
           vbExclamation, "ScopeQuant Summary"
End Sub

' -------------------------------------------------------------------------------------
'  Method 1: tar.exe shipped with Windows 10/11 (System32), zip format
'  through the -a option (deduced from the .zip name).
'  tar is launched DIRECTLY (WScript.Shell Exec): no cmd.exe, no %TEMP%
'  log file - the Excel -> cmd -> tar chain was blocked as suspicious by
'  some antivirus programs. The messages are read directly from the
'  process (StdErr/StdOut). A console window may flash briefly. Exit
'  code 1 (warning, e.g. "file changed as we read it") is accepted if
'  the archive is valid.
' -------------------------------------------------------------------------------------
Private Function ZipByTar(dataFolder As String, zipPath As String, _
                            ByRef report As String) As Boolean
    Dim wsh As Object
    Dim tarPath As String, command As String
    Dim exitCode As Long
    Dim logText As String
    Dim proc As Object

    On Error GoTo Failed
    ZipByTar = False

    tarPath = Environ("SystemRoot") & "\System32\tar.exe"
    If Len(Dir(tarPath)) = 0 Then
        report = report & "- tar: not found in System32 (Windows too old)" & vbCr
        Exit Function
    End If

    ' tar launched DIRECTLY via WScript.Shell Exec: no cmd.exe, no %TEMP%
    ' file (the Excel -> cmd -> tar chain was blocked by the antivirus)
    Set wsh = CreateObject("WScript.Shell")
    On Error Resume Next
    Err.Clear
    Set proc = wsh.Exec("""" & tarPath & """ -a -c -f """ & zipPath & """ """ & dataFolder & """")
    If Err.Number <> 0 Then
        report = report & "- tar: launch refused (error " & Err.Number & _
                  ") - antivirus or security?" & vbCr
        Err.Clear
        On Error GoTo Failed
        Exit Function
    End If
    On Error GoTo Failed

    ' tar messages drained WHILE waiting: reading only after the exit would
    ' deadlock if the tool writes more than the OS pipe buffer
    logText = ""
    On Error Resume Next
    Do While proc.Status = 0
        DoEvents
        Do While Not proc.StdOut.AtEndOfStream
            logText = logText & proc.StdOut.ReadLine & vbLf
        Loop
        Do While Not proc.StdErr.AtEndOfStream
            logText = logText & proc.StdErr.ReadLine & vbLf
        Loop
    Loop
    logText = logText & proc.StdOut.ReadAll & proc.StdErr.ReadAll
    On Error GoTo Failed
    exitCode = proc.ExitCode
    logText = Trim$(logText)

    ' exit code 1 (warning) accepted if the archive exists and is not empty
    If exitCode = 1 Then
        If Len(Dir(zipPath)) > 0 And FileLen(zipPath) > 22 Then
            If Not ArchiveComplete(zipPath, dataFolder, report, "tar") Then Exit Function
            report = report & "- tar: code 1, warning: " & TarLogExcerpt(logText) & vbCr
            ZipByTar = True
            Exit Function
        End If
    End If
    If exitCode <> 0 Then
        report = report & "- tar: failed, code " & exitCode & _
                  " (" & TarLogExcerpt(logText) & ")" & vbCr
        Exit Function
    End If
    If Len(Dir(zipPath)) = 0 Then
        report = report & "- tar: no archive created" & vbCr
        Exit Function
    End If
    If FileLen(zipPath) <= 22 Then
        report = report & "- tar: empty archive" & vbCr
        Exit Function
    End If
    If Not ArchiveComplete(zipPath, dataFolder, report, "tar") Then Exit Function
    ZipByTar = True
    Exit Function

Failed:
    report = report & "- tar: error " & Err.Number & " (" & Err.Description & ")" & vbCr
    ZipByTar = False
End Function

' -------------------------------------------------------------------------------------
'  Last non-empty line of the tar log (the actual message of the failure).
' -------------------------------------------------------------------------------------
Private Function TarLogExcerpt(logText As String) As String
    Dim lines() As String, i As Long, ln As String
    If Trim$(logText) = "" Then
        TarLogExcerpt = "no tar message available"
        Exit Function
    End If
    lines = Split(Replace(logText, vbCr, vbLf), vbLf)
    ln = ""
    For i = 0 To UBound(lines)
        If Trim$(lines(i)) <> "" Then ln = Trim$(lines(i))
    Next i
    TarLogExcerpt = ln
End Function


' -------------------------------------------------------------------------------------
'  Number of files in a folder, recursively (Previous_runs archives skipped).
' -------------------------------------------------------------------------------------
Private Function CountFolderFiles(folder As String) As Long
    Dim fs As Object, f As Object, s As Object, n As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(folder) Then Exit Function
    For Each f In fs.GetFolder(folder).Files
        n = n + 1
    Next f
    For Each s In fs.GetFolder(folder).SubFolders
        If StrComp(s.Name, "Previous_runs", vbTextCompare) <> 0 Then
            n = n + CountFolderFiles(s.Path)
        End If
    Next s
    CountFolderFiles = n
End Function

' -------------------------------------------------------------------------------------
'  Number of entries in a zip archive (tar -tf listing via Exec, no cmd,
'  no temp file), or -1 if the listing could not be done.
' -------------------------------------------------------------------------------------
Private Function ArchiveEntryCount(zipPath As String) As Long
    Dim wsh As Object, proc As Object
    Dim logText As String
    Dim lines() As String, i As Long, n As Long
    On Error GoTo Failed
    Set wsh = CreateObject("WScript.Shell")
    On Error Resume Next
    Err.Clear
    Set proc = wsh.Exec("""" & Environ("SystemRoot") & "\System32\tar.exe"" -tf """ & zipPath & """")
    If Err.Number <> 0 Then Err.Clear: ArchiveEntryCount = -1: Exit Function
    On Error GoTo Failed
    ' listing drained WHILE waiting: reading only after the exit would
    ' deadlock once the listing exceeds the OS pipe buffer (one line
    ' per archived file)
    logText = ""
    On Error Resume Next
    Do While proc.Status = 0
        DoEvents
        Do While Not proc.StdOut.AtEndOfStream
            logText = logText & proc.StdOut.ReadLine & vbLf
        Loop
    Loop
    logText = logText & proc.StdOut.ReadAll
    On Error GoTo Failed
    If proc.ExitCode <> 0 Then ArchiveEntryCount = -1: Exit Function
    n = 0
    lines = Split(Replace(logText, vbCr, vbLf), vbLf)
    For i = 0 To UBound(lines)
        If Trim$(lines(i)) <> "" Then n = n + 1
    Next i
    ArchiveEntryCount = n
    Exit Function
Failed:
    ArchiveEntryCount = -1
End Function

' -------------------------------------------------------------------------------------
'  True if the archive really contains the source files. Rejects the empty
'  or partial archives that an antivirus interference can produce.
' -------------------------------------------------------------------------------------
Private Function ArchiveComplete(zipPath As String, dataFolder As String, ByRef report As String, method As String) As Boolean
    Dim nFiles As Long, nEntries As Long
    nEntries = ArchiveEntryCount(zipPath)
    If nEntries < 0 Then
        report = report & "- " & method & ": archive content could not be verified (listing blocked?)" & vbCr
        ArchiveComplete = True
        Exit Function
    End If
    nFiles = CountFolderFiles(dataFolder)
    If nEntries < nFiles Then
        report = report & "- " & method & ": archive incomplete (" & nEntries & _
                 " entries for " & nFiles & " files) - antivirus?" & vbCr
        ArchiveComplete = False
        Exit Function
    End If
    ArchiveComplete = True
End Function

' -------------------------------------------------------------------------------------
'  Method 1b: WinRAR (installed archiver, usually less blocked by the
'  antivirus than tar/cmd launched from Excel). -afzip = zip format.
' -------------------------------------------------------------------------------------
Private Function ZipByWinRAR(dataFolder As String, zipPath As String, _
                            ByRef report As String) As Boolean
    Dim wsh As Object
    Dim exeRar As String, c As Variant, command As String
    Dim exitCode As Long

    On Error GoTo Failed
    ZipByWinRAR = False

    exeRar = ""
    For Each c In Array( _
        "C:\Program Files\WinRAR\WinRAR.exe", _
        "C:\Program Files (x86)\WinRAR\WinRAR.exe", _
        "C:\Program Files\WinRAR\Rar.exe", _
        "C:\Program Files (x86)\WinRAR\Rar.exe")
        If Len(Dir(c)) > 0 Then
            exeRar = CStr(c)
            Exit For
        End If
    Next c
    If exeRar = "" Then
        report = report & "- WinRAR: not installed at the standard path" & vbCr
        Exit Function
    End If

    command = """" & exeRar & """ a -afzip -ibck -y """ & zipPath & """ """ & dataFolder & """"
    Set wsh = CreateObject("WScript.Shell")
    On Error Resume Next
    Err.Clear
    exitCode = wsh.Run(command, 0, True)
    If Err.Number <> 0 Then
        report = report & "- WinRAR: launch refused (error " & Err.Number & _
                  ") - antivirus or security?" & vbCr
        Err.Clear
        On Error GoTo Failed
        Exit Function
    End If
    On Error GoTo Failed

    If exitCode <> 0 Then
        report = report & "- WinRAR: failed, code " & exitCode & vbCr
        Exit Function
    End If
    If Len(Dir(zipPath)) = 0 Then
        report = report & "- WinRAR: no archive created" & vbCr
        Exit Function
    End If
    If FileLen(zipPath) <= 22 Then
        report = report & "- WinRAR: empty archive" & vbCr
        Exit Function
    End If
    If Not ArchiveComplete(zipPath, dataFolder, report, "WinRAR") Then Exit Function
    ZipByWinRAR = True
    Exit Function

Failed:
    report = report & "- WinRAR: error " & Err.Number & " (" & Err.Description & ")" & vbCr
    ZipByWinRAR = False
End Function

' -------------------------------------------------------------------------------------
'  Method 2: 7-Zip command line (standard installation paths), zip format:
'  a = add, -tzip = zip archive.
' -------------------------------------------------------------------------------------
Private Function ZipBy7Zip(dataFolder As String, zipPath As String, _
                            ByRef report As String) As Boolean
    Dim wsh As Object
    Dim exe7z As String, c As Variant, command As String
    Dim exitCode As Long

    On Error GoTo Failed
    ZipBy7Zip = False

    exe7z = ""
    For Each c In Array( _
        "C:\Program Files\7-Zip\7z.exe", _
        "C:\Program Files (x86)\7-Zip\7z.exe")
        If Len(Dir(c)) > 0 Then
            exe7z = CStr(c)
            Exit For
        End If
    Next c
    If exe7z = "" Then
        report = report & "- 7-Zip: not installed at the standard path" & vbCr
        Exit Function
    End If

    command = """" & exe7z & """ a -tzip -y -bso0 -bsp0 """ & zipPath & """ """ & dataFolder & """"
    Set wsh = CreateObject("WScript.Shell")
    On Error Resume Next
    Err.Clear
    exitCode = wsh.Run(command, 0, True)
    If Err.Number <> 0 Then
        report = report & "- 7-Zip: launch refused (error " & Err.Number & _
                  ") - antivirus or security?" & vbCr
        Err.Clear
        On Error GoTo Failed
        Exit Function
    End If
    On Error GoTo Failed

    If exitCode <> 0 Then
        report = report & "- 7-Zip: failed, code " & exitCode & vbCr
        Exit Function
    End If
    If Len(Dir(zipPath)) = 0 Then
        report = report & "- 7-Zip: no archive created" & vbCr
        Exit Function
    End If
    If FileLen(zipPath) <= 22 Then
        report = report & "- 7-Zip: empty archive" & vbCr
        Exit Function
    End If
    If Not ArchiveComplete(zipPath, dataFolder, report, "7-Zip") Then Exit Function
    ZipBy7Zip = True
    Exit Function

Failed:
    report = report & "- 7-Zip: error " & Err.Number & " (" & Err.Description & ")" & vbCr
    ZipBy7Zip = False
End Function

' -------------------------------------------------------------------------------------
'  Method 3: PowerShell (Compress-Archive). Often blocked by antivirus when
'  launched from Excel (error 70).
' -------------------------------------------------------------------------------------
Private Function ZipByPowerShell(dataFolder As String, zipPath As String, _
                                   ByRef report As String) As Boolean
    Dim wsh As Object
    Dim command As String
    Dim exitCode As Long

    On Error GoTo Failed
    ZipByPowerShell = False

    command = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " & _
               """Compress-Archive -Path '" & Replace(dataFolder, "'", "''") & "' " & _
               "-DestinationPath '" & Replace(zipPath, "'", "''") & "' -Force"""
    Set wsh = CreateObject("WScript.Shell")
    On Error Resume Next
    Err.Clear
    exitCode = wsh.Run(command, 0, True)
    If Err.Number <> 0 Then
        report = report & "- PowerShell: launch refused (error " & Err.Number & _
                  ") - antivirus or security?" & vbCr
        Err.Clear
        On Error GoTo Failed
        Exit Function
    End If
    On Error GoTo Failed

    If exitCode <> 0 Then
        report = report & "- PowerShell: failed, code " & exitCode & vbCr
        Exit Function
    End If
    If Len(Dir(zipPath)) = 0 Then
        report = report & "- PowerShell: no archive created" & vbCr
        Exit Function
    End If
    If FileLen(zipPath) <= 22 Then
        report = report & "- PowerShell: empty archive" & vbCr
        Exit Function
    End If
    ZipByPowerShell = True
    Exit Function

Failed:
    report = report & "- PowerShell: error " & Err.Number & " (" & Err.Description & ")" & vbCr
    ZipByPowerShell = False
End Function

' -------------------------------------------------------------------------------------
'  Method 4: Windows built-in archiving (Shell): copies the CONTENT of the
'  folder into the zip with silent options, waits for the copy to finish.
' -------------------------------------------------------------------------------------
Private Function ZipByShell(dataFolder As String, zipPath As String, _
                              ByRef report As String) As Boolean
    Dim shellApp As Object, source As Object, zipFolder As Object, stream As Object
    Dim bytes(0 To 21) As Byte
    Dim entryCount As Long
    Dim size As Long, newSize As Long
    Dim t0 As Single

    On Error GoTo Failed
    ZipByShell = False

    ' empty archive: exact 22-byte PK signature
    bytes(0) = 80: bytes(1) = 75: bytes(2) = 5: bytes(3) = 6
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1                  ' binary
    stream.Open
    stream.Write bytes
    stream.SaveToFile zipPath, 2  ' create, overwriting if needed
    stream.Close
    Set stream = Nothing

    WaitSeconds 1

    Set shellApp = CreateObject("Shell.Application")
    Set source = shellApp.Namespace(dataFolder)
    If source Is Nothing Then Set source = shellApp.Namespace(dataFolder & "\")
    If source Is Nothing Then
        report = report & "- Shell: source folder not accessible" & vbCr
        Exit Function
    End If
    entryCount = source.Items().Count

    Set zipFolder = shellApp.Namespace(zipPath)
    If zipFolder Is Nothing Then
        report = report & "- Shell: Windows does not recognize the created archive" & _
                  " (.zip association changed by 7-Zip/WinRAR?)" & vbCr
        Exit Function
    End If

    zipFolder.CopyHere source.Items, 4 + 16 + 512 + 1024

    ' wait for the end of the copy: the zip must contain all the source entries
    t0 = Timer
    Do While shellApp.Namespace(zipPath).Items().Count < entryCount _
         And Elapsed(t0) < 300
        WaitSeconds 2
    Loop

    ' then wait for the size to stabilize
    size = -1
    t0 = Timer
    Do While Elapsed(t0) < 120
        newSize = FileLen(zipPath)
        If newSize = size And newSize > 22 Then Exit Do
        size = newSize
        WaitSeconds 2
    Loop

    If FileLen(zipPath) > 22 Then
        ZipByShell = True
    Else
        report = report & "- Shell: copy without effect (empty archive)" & vbCr
    End If
    Exit Function

Failed:
    report = report & "- Shell: error " & Err.Number & " (" & Err.Description & ")" & vbCr
    ZipByShell = False
End Function

' -------------------------------------------------------------------------------------
'  Elapsed time (s) since t0, handling midnight rollover.
' -------------------------------------------------------------------------------------
Private Function Elapsed(t0 As Single) As Single
    Dim t As Single
    t = Timer
    If t < t0 Then t = t + 86400
    Elapsed = t - t0
End Function

' -------------------------------------------------------------------------------------
'  Pause in seconds, keeping Excel responsive.
' -------------------------------------------------------------------------------------
Private Sub WaitSeconds(seconds As Single)
    Dim t As Single
    t = Timer
    Do While Elapsed(t) < seconds
        DoEvents
    Loop
End Sub
