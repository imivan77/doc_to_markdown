Attribute VB_Name = "modDocxEntry"
Option Explicit

' =============================================================================
' modDocxEntry
' Public VBA entry points, Excel Control Panel worksheet builder, File/Folder
' pickers, single-file & batch DOCX-to-GFM runners, and conversion status log.
' =============================================================================

Private Const SHEET_NAME As String = "DOCX to Markdown"
Private Const CELL_SOURCE_FOLDER As String = "C5"
Private Const CELL_OUTPUT_FOLDER As String = "C6"
Private Const CELL_INCLUDE_SUBFOLDERS As String = "C7"
Private Const CELL_EXTRACT_IMAGES As String = "C8"
Private Const LOG_HEADER_ROW As Long = 12
Private Const LOG_START_ROW As Long = 13

Private Const DIALOG_FILE_PICKER As Long = 3    ' msoFileDialogFilePicker
Private Const DIALOG_FOLDER_PICKER As Long = 4  ' msoFileDialogFolderPicker

' Explicit Excel numeric constants for 100% late-bound compatibility
Private Const XL_CENTER As Long = -4108
Private Const XL_LEFT As Long = -4131
Private Const XL_UP As Long = -4162
Private Const XL_CONTINUOUS As Long = 1
Private Const XL_VALIDATE_LIST As Long = 3
Private Const XL_VALID_ALERT_STOP As Long = 1
Private Const XL_BETWEEN As Long = 1

' -----------------------------------------------------------------------------
' Programmatic Public API:
' Converts a single .docx file to GitHub Flavored Markdown (.md) 100% offline.
'
' Parameters:
'   docxPath      - Full path to input .docx file.
'   outputMdPath  - Optional full path to output .md file (defaults to same folder).
'   extractImages - True to extract embedded images into <docname>_media\.
'   outStats      - Optional Dictionary populated with ImagesExtracted,
'                   TablesConverted, HeadingsFound, FootnotesUsed, OutputPath, Error.
' Returns:
'   True on success, False on failure (error message stored in outStats("Error")).
' -----------------------------------------------------------------------------
Public Function ConvertDocxToMarkdown(ByVal docxPath As String, _
                                      Optional ByVal outputMdPath As String = "", _
                                      Optional ByVal extractImages As Boolean = True, _
                                      Optional ByRef outStats As Object = Nothing) As Boolean
    Dim tempRoot As String
    Dim extractDir As String
    Dim mdText As String
    Dim stats As Object
    Dim errMsg As String

    On Error GoTo ErrHandler

    If Len(Trim$(outputMdPath)) = 0 Then
        outputMdPath = modZipAndFile.ResolveOutputMdPath(docxPath)
    End If

    extractDir = modZipAndFile.ExtractDocxToTemp(docxPath, tempRoot)
    mdText = modDocxParser.ConvertExtractedDocx(extractDir, outputMdPath, extractImages, stats)
    modZipAndFile.WriteUtf8NoBom outputMdPath, mdText

    stats("OutputPath") = outputMdPath
    stats("Error") = ""
    Set outStats = stats

    modZipAndFile.SafeDeleteFolder tempRoot
    ConvertDocxToMarkdown = True
    Exit Function

ErrHandler:
    errMsg = Err.Description
    If Len(errMsg) = 0 Then errMsg = "Unexpected error #" & CStr(Err.Number)

    modZipAndFile.SafeDeleteFolder tempRoot

    Set stats = CreateObject("Scripting.Dictionary")
    stats("ImagesExtracted") = 0
    stats("TablesConverted") = 0
    stats("HeadingsFound") = 0
    stats("FootnotesUsed") = 0
    stats("OutputPath") = outputMdPath
    stats("Error") = errMsg
    Set outStats = stats

    ConvertDocxToMarkdown = False
End Function

' -----------------------------------------------------------------------------
' Create or refresh the "DOCX to Markdown" Control Panel worksheet with
' configuration cells, dropdowns, Form Control buttons, and Conversion Log.
' -----------------------------------------------------------------------------
Public Sub SetupControlSheet()
    Dim wb As Object
    Dim ws As Object
    Dim shp As Object
    Dim btn As Object
    Dim rng As Object
    Dim prevUpdating As Boolean

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Cleanup

    Set wb = ThisWorkbook
    Set ws = GetOrCreateControlSheet(wb)

    ' Clear existing buttons/shapes on control sheet before rebuilding
    For Each shp In ws.Shapes
        shp.Delete
    Next shp

    ws.Cells.Clear
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10

    ' Column widths
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 24
    ws.Columns("C").ColumnWidth = 34
    ws.Columns("D").ColumnWidth = 34
    ws.Columns("E").ColumnWidth = 12
    ws.Columns("F").ColumnWidth = 11
    ws.Columns("G").ColumnWidth = 14
    ws.Columns("H").ColumnWidth = 36

    ' Title Banner
    ws.Range("B2:H2").Merge
    ws.Range("B2").Value = "DOCX to Markdown Converter (100% Offline)"
    With ws.Range("B2:H2")
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .Font.Size = 15
        .Font.Bold = True
        .VerticalAlignment = XL_CENTER
        .IndentLevel = 1
    End With
    ws.Rows(2).RowHeight = 32

    ' Subtitle
    ws.Range("B3:H3").Merge
    ws.Range("B3").Value = "Converts .docx files to GitHub Flavored Markdown (GFM) with embedded image extraction. No internet or MS Word required."
    With ws.Range("B3:H3")
        .Interior.Color = RGB(237, 242, 248)
        .Font.Color = RGB(55, 71, 79)
        .Font.Size = 9.5
        .VerticalAlignment = XL_CENTER
        .IndentLevel = 1
    End With
    ws.Rows(3).RowHeight = 20

    ' Settings Labels & Input Cells
    ws.Range("B5").Value = "Source Folder (Batch Mode):"
    ws.Range("B6").Value = "Output Folder (Optional):"
    ws.Range("B7").Value = "Include Subfolders:"
    ws.Range("B8").Value = "Extract Embedded Images:"

    With ws.Range("B5:B8")
        .Font.Bold = True
        .Font.Color = RGB(38, 50, 56)
        .VerticalAlignment = XL_CENTER
    End With

    ws.Range("C5:F5").Merge
    ws.Range("C6:F6").Merge
    ws.Range("C5").Value = ""
    ws.Range("C6").Value = ""
    ws.Range("C7").Value = "Yes"
    ws.Range("C8").Value = "Yes"
    ws.Range("D7:F7").Merge
    ws.Range("D7").Value = "(Applies to Batch Folder Conversion)"
    ws.Range("D7").Font.Color = RGB(110, 125, 138)
    ws.Range("D7").Font.Italic = True
    ws.Range("D8:F8").Merge
    ws.Range("D8").Value = "(Saves images to <docname>_media\ next to each .md)"
    ws.Range("D8").Font.Color = RGB(110, 125, 138)
    ws.Range("D8").Font.Italic = True

    StyleInputCell ws.Range("C5:F5")
    StyleInputCell ws.Range("C6:F6")
    StyleInputCell ws.Range("C7")
    StyleInputCell ws.Range("C8")

    ApplyYesNoValidation ws.Range(CELL_INCLUDE_SUBFOLDERS)
    ApplyYesNoValidation ws.Range(CELL_EXTRACT_IMAGES)

    ws.Rows("5:8").RowHeight = 23
    ws.Rows(9).RowHeight = 10
    ws.Rows(10).RowHeight = 28
    ws.Rows(11).RowHeight = 12

    ' Browse Buttons next to folder inputs
    Set rng = ws.Range("G5:H5")
    Set btn = ws.Buttons.Add(rng.Left + 4, rng.Top + 1, 130, rng.Height - 2)
    btn.Caption = "Browse Source..."
    btn.OnAction = "BrowseSourceFolder"

    Set rng = ws.Range("G6:H6")
    Set btn = ws.Buttons.Add(rng.Left + 4, rng.Top + 1, 130, rng.Height - 2)
    btn.Caption = "Browse Output..."
    btn.OnAction = "BrowseOutputFolder"

    ' Action Toolbar Buttons (Row 10)
    Set rng = ws.Range("B10")
    Set btn = ws.Buttons.Add(rng.Left, rng.Top + 2, 165, 24)
    btn.Caption = "Convert Single DOCX..."
    btn.OnAction = "ConvertSingleDocx"

    Set btn = ws.Buttons.Add(rng.Left + 177, rng.Top + 2, 165, 24)
    btn.Caption = "Run Batch Conversion"
    btn.OnAction = "ConvertBatchFolder"

    Set btn = ws.Buttons.Add(rng.Left + 354, rng.Top + 2, 110, 24)
    btn.Caption = "Clear Log"
    btn.OnAction = "ClearLog"

    ' Conversion Log Header
    ws.Range("B12").Value = "Timestamp"
    ws.Range("C12").Value = "Source DOCX"
    ws.Range("D12").Value = "Output Markdown"
    ws.Range("E12").Value = "Status"
    ws.Range("F12").Value = "Images"
    ws.Range("G12").Value = "Duration (s)"
    ws.Range("H12").Value = "Details"

    With ws.Range("B12:H12")
        .Interior.Color = RGB(52, 73, 94)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .VerticalAlignment = XL_CENTER
        .HorizontalAlignment = XL_LEFT
    End With
    ws.Range("E12:G12").HorizontalAlignment = XL_CENTER
    ws.Rows(LOG_HEADER_ROW).RowHeight = 24

    On Error Resume Next
    ws.Activate
    ws.Range("B5").Select
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayGridlines = True
    End If
    On Error GoTo Cleanup

Cleanup:
    Application.ScreenUpdating = prevUpdating
    If Err.Number <> 0 Then
        MsgBox "Error setting up Control Panel: " & Err.Description, vbExclamation, "DOCX to Markdown"
    End If
End Sub

' -----------------------------------------------------------------------------
' Browse for Batch Source Folder and write path into C5.
' -----------------------------------------------------------------------------
Public Sub BrowseSourceFolder()
    Dim ws As Object
    Dim chosen As String

    Set ws = GetOrCreateControlSheet(ThisWorkbook)
    chosen = PickFolder("Select Source Folder Containing DOCX Files", CStr(ws.Range(CELL_SOURCE_FOLDER).Value))
    If Len(chosen) > 0 Then
        ws.Range(CELL_SOURCE_FOLDER).Value = chosen
    End If
End Sub

' -----------------------------------------------------------------------------
' Browse for Optional Output Folder and write path into C6.
' -----------------------------------------------------------------------------
Public Sub BrowseOutputFolder()
    Dim ws As Object
    Dim chosen As String

    Set ws = GetOrCreateControlSheet(ThisWorkbook)
    chosen = PickFolder("Select Output Folder for Markdown Files (Cancel to save alongside DOCX)", _
                        CStr(ws.Range(CELL_OUTPUT_FOLDER).Value))
    If Len(chosen) > 0 Then
        ws.Range(CELL_OUTPUT_FOLDER).Value = chosen
    End If
End Sub

' -----------------------------------------------------------------------------
' Macro: Pick one or more .docx files and convert them to Markdown offline.
' -----------------------------------------------------------------------------
Public Sub ConvertSingleDocx()
    Dim ws As Object
    Dim fd As Object
    Dim outFolder As String
    Dim extractImages As Boolean
    Dim i As Long
    Dim docxPath As String
    Dim mdPath As String
    Dim stats As Object
    Dim ok As Boolean
    Dim startTime As Double
    Dim duration As Double
    Dim okCount As Long
    Dim failCount As Long
    Dim details As String

    Set ws = GetOrCreateControlSheet(ThisWorkbook)
    outFolder = Trim$(CStr(ws.Range(CELL_OUTPUT_FOLDER).Value))
    extractImages = ReadYesNoSetting(ws.Range(CELL_EXTRACT_IMAGES).Value, True)

    Set fd = Application.FileDialog(DIALOG_FILE_PICKER)
    With fd
        .Title = "Select DOCX File(s) to Convert to Markdown"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Word Documents (*.docx)", "*.docx"
        If .Show <> -1 Then Exit Sub

        Application.ScreenUpdating = False
        On Error GoTo Cleanup

        For i = 1 To .SelectedItems.Count
            docxPath = CStr(.SelectedItems(i))
            mdPath = modZipAndFile.ResolveOutputMdPath(docxPath, outFolder)
            Application.StatusBar = "Converting " & CStr(i) & " of " & CStr(.SelectedItems.Count) & ": " & docxPath

            startTime = Timer
            ok = ConvertDocxToMarkdown(docxPath, mdPath, extractImages, stats)
            duration = modZipAndFile.ElapsedSeconds(startTime)

            If ok Then
                okCount = okCount + 1
                details = FormatSuccessDetails(stats)
                AppendLogRow ws, docxPath, mdPath, "OK", CLng(stats("ImagesExtracted")), duration, details
            Else
                failCount = failCount + 1
                AppendLogRow ws, docxPath, mdPath, "FAILED", 0, duration, CStr(stats("Error"))
            End If
        Next i
    End With

Cleanup:
    Application.StatusBar = False
    Application.ScreenUpdating = True

    If Err.Number <> 0 Then
        MsgBox "Conversion error: " & Err.Description, vbCritical, "DOCX to Markdown"
    Else
        MsgBox "Completed: " & CStr(okCount) & " succeeded, " & CStr(failCount) & " failed.", _
               vbInformation, "DOCX to Markdown"
    End If
End Sub

' -----------------------------------------------------------------------------
' Macro: Batch convert all .docx files in Source Folder (optionally recursive).
' -----------------------------------------------------------------------------
Public Sub ConvertBatchFolder()
    Dim ws As Object
    Dim srcFolder As String
    Dim outFolder As String
    Dim includeSub As Boolean
    Dim extractImages As Boolean
    Dim fso As Object
    Dim files As Collection
    Dim i As Long
    Dim docxPath As String
    Dim mdPath As String
    Dim stats As Object
    Dim ok As Boolean
    Dim startTime As Double
    Dim duration As Double
    Dim okCount As Long
    Dim failCount As Long
    Dim details As String

    Set ws = GetOrCreateControlSheet(ThisWorkbook)
    srcFolder = Trim$(CStr(ws.Range(CELL_SOURCE_FOLDER).Value))

    If Len(srcFolder) = 0 Then
        srcFolder = PickFolder("Select Source Folder Containing DOCX Files", "")
        If Len(srcFolder) = 0 Then Exit Sub
        ws.Range(CELL_SOURCE_FOLDER).Value = srcFolder
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(srcFolder) Then
        MsgBox "Source folder does not exist:" & vbCrLf & srcFolder, vbExclamation, "DOCX to Markdown"
        Exit Sub
    End If

    outFolder = Trim$(CStr(ws.Range(CELL_OUTPUT_FOLDER).Value))
    includeSub = ReadYesNoSetting(ws.Range(CELL_INCLUDE_SUBFOLDERS).Value, True)
    extractImages = ReadYesNoSetting(ws.Range(CELL_EXTRACT_IMAGES).Value, True)

    Set files = modZipAndFile.CollectDocxFiles(srcFolder, includeSub)
    If files.Count = 0 Then
        MsgBox "No .docx files found in:" & vbCrLf & srcFolder, vbInformation, "DOCX to Markdown"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    On Error GoTo Cleanup

    For i = 1 To files.Count
        docxPath = CStr(files(i))
        mdPath = modZipAndFile.ResolveOutputMdPath(docxPath, outFolder, srcFolder)
        Application.StatusBar = "Batch converting " & CStr(i) & " of " & CStr(files.Count) & _
                                ": " & fso.GetFileName(docxPath)
        DoEvents

        startTime = Timer
        ok = ConvertDocxToMarkdown(docxPath, mdPath, extractImages, stats)
        duration = modZipAndFile.ElapsedSeconds(startTime)

        If ok Then
            okCount = okCount + 1
            details = FormatSuccessDetails(stats)
            AppendLogRow ws, docxPath, mdPath, "OK", CLng(stats("ImagesExtracted")), duration, details
        Else
            failCount = failCount + 1
            AppendLogRow ws, docxPath, mdPath, "FAILED", 0, duration, CStr(stats("Error"))
        End If
    Next i

Cleanup:
    Application.StatusBar = False
    Application.ScreenUpdating = True

    If Err.Number <> 0 Then
        MsgBox "Batch conversion interrupted: " & Err.Description, vbCritical, "DOCX to Markdown"
    Else
        MsgBox "Batch conversion finished!" & vbCrLf & _
               "Total files: " & CStr(files.Count) & vbCrLf & _
               "Succeeded:   " & CStr(okCount) & vbCrLf & _
               "Failed:      " & CStr(failCount), _
               vbInformation, "DOCX to Markdown"
    End If
End Sub

' -----------------------------------------------------------------------------
' Macro: Clear all rows from the Conversion Log table.
' -----------------------------------------------------------------------------
Public Sub ClearLog()
    Dim ws As Object
    Dim lastRow As Long

    Set ws = GetOrCreateControlSheet(ThisWorkbook)
    lastRow = ws.Cells(ws.Rows.Count, "B").End(XL_UP).Row
    If lastRow >= LOG_START_ROW Then
        ws.Range("B" & CStr(LOG_START_ROW) & ":H" & CStr(lastRow)).Clear
    End If
End Sub

' -----------------------------------------------------------------------------
' Internal UI Helpers
' -----------------------------------------------------------------------------
Private Function GetOrCreateControlSheet(ByVal wb As Object) As Object
    Dim candidate As Object
    Dim ws As Object

    For Each candidate In wb.Worksheets
        If StrComp(CStr(candidate.Name), SHEET_NAME, vbTextCompare) = 0 Then
            Set ws = candidate
            Exit For
        End If
    Next candidate

    If ws Is Nothing Then
        If wb.Worksheets.Count > 0 Then
            Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        Else
            Set ws = wb.Worksheets.Add
        End If
        ws.Name = SHEET_NAME
    End If

    Set GetOrCreateControlSheet = ws
End Function

Private Sub StyleInputCell(ByVal rng As Object)
    With rng
        .Interior.Color = RGB(255, 255, 255)
        .VerticalAlignment = XL_CENTER
        .Borders.LineStyle = XL_CONTINUOUS
        .Borders.Color = RGB(180, 198, 214)
    End With
End Sub

Private Sub ApplyYesNoValidation(ByVal rng As Object)
    On Error Resume Next
    rng.Validation.Delete
    rng.Validation.Add Type:=XL_VALIDATE_LIST, AlertStyle:=XL_VALID_ALERT_STOP, _
                       Operator:=XL_BETWEEN, Formula1:="Yes,No"
    rng.HorizontalAlignment = XL_CENTER
    On Error GoTo 0
End Sub

Private Function PickFolder(ByVal dialogTitle As String, ByVal initialPath As String) As String
    Dim fd As Object

    Set fd = Application.FileDialog(DIALOG_FOLDER_PICKER)
    With fd
        .Title = dialogTitle
        If Len(Trim$(initialPath)) > 0 Then
            .InitialFileName = modZipAndFile.StripTrailingSlash(Trim$(initialPath)) & "\"
        End If
        If .Show = -1 Then
            PickFolder = CStr(.SelectedItems(1))
        Else
            PickFolder = ""
        End If
    End With
End Function

Private Function ReadYesNoSetting(ByVal cellVal As Variant, ByVal defaultVal As Boolean) As Boolean
    Dim s As String
    s = LCase$(Trim$(CStr(cellVal)))
    If s = "yes" Or s = "true" Or s = "1" Then
        ReadYesNoSetting = True
    ElseIf s = "no" Or s = "false" Or s = "0" Then
        ReadYesNoSetting = False
    Else
        ReadYesNoSetting = defaultVal
    End If
End Function

Private Function FormatSuccessDetails(ByVal stats As Object) As String
    FormatSuccessDetails = "Headings: " & CStr(stats("HeadingsFound")) & _
                           ", Tables: " & CStr(stats("TablesConverted")) & _
                           ", Notes: " & CStr(stats("FootnotesUsed"))
End Function

Private Sub AppendLogRow(ByVal ws As Object, ByVal srcPath As String, ByVal outPath As String, _
                         ByVal statusText As String, ByVal imageCount As Long, _
                         ByVal durationSec As Double, ByVal details As String)
    Dim nextRow As Long
    Dim rowRng As Object

    nextRow = ws.Cells(ws.Rows.Count, "B").End(XL_UP).Row + 1
    If nextRow < LOG_START_ROW Then nextRow = LOG_START_ROW

    ws.Cells(nextRow, "B").Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(nextRow, "C").Value = srcPath
    ws.Cells(nextRow, "D").Value = outPath
    ws.Cells(nextRow, "E").Value = statusText
    ws.Cells(nextRow, "F").Value = imageCount
    ws.Cells(nextRow, "G").Value = Round(durationSec, 2)
    ws.Cells(nextRow, "H").Value = details

    Set rowRng = ws.Range("B" & CStr(nextRow) & ":H" & CStr(nextRow))
    With rowRng
        .VerticalAlignment = XL_CENTER
        .Borders.LineStyle = XL_CONTINUOUS
        .Borders.Color = RGB(220, 226, 232)
    End With

    ws.Cells(nextRow, "E").HorizontalAlignment = XL_CENTER
    ws.Cells(nextRow, "F").HorizontalAlignment = XL_CENTER
    ws.Cells(nextRow, "G").HorizontalAlignment = XL_CENTER
    ws.Cells(nextRow, "G").NumberFormat = "0.00"

    If statusText = "OK" Then
        ws.Cells(nextRow, "E").Interior.Color = RGB(212, 237, 218)
        ws.Cells(nextRow, "E").Font.Color = RGB(21, 87, 36)
        ws.Cells(nextRow, "E").Font.Bold = True
    Else
        ws.Cells(nextRow, "E").Interior.Color = RGB(248, 215, 218)
        ws.Cells(nextRow, "E").Font.Color = RGB(114, 28, 36)
        ws.Cells(nextRow, "E").Font.Bold = True
    End If
End Sub
