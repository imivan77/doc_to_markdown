Attribute VB_Name = "modZipAndFile"
Option Explicit

' =============================================================================
' modZipAndFile
' 100% offline Windows file, folder, ZIP extraction, and UTF-8 (no BOM) I/O
' helpers using late-bound COM objects (32-bit and 64-bit Excel compatible).
' =============================================================================

Private Const ZIP_TIMEOUT_SECONDS As Double = 45#
Private Const SHELL_COPY_NO_UI As Long = 20 ' &H14 = FOF_SILENT (4) + FOF_NOCONFIRMATION (16)

' -----------------------------------------------------------------------------
' Create a unique temporary directory under %TEMP%.
' -----------------------------------------------------------------------------
Public Function CreateTempWorkDir() As String
    Dim fso As Object
    Dim baseTemp As String
    Dim candidate As String
    Dim attempts As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    baseTemp = Environ$("TEMP")
    If Len(baseTemp) = 0 Then baseTemp = Environ$("TMP")
    If Len(baseTemp) = 0 Then baseTemp = fso.GetSpecialFolder(2).Path

    If Right$(baseTemp, 1) = "\" Then
        baseTemp = Left$(baseTemp, Len(baseTemp) - 1)
    End If

    Randomize
    For attempts = 1 To 100
        candidate = baseTemp & "\Docx2Md_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & _
                    Format$(CLng(Rnd() * 999999), "000000")
        If Not fso.FolderExists(candidate) Then
            fso.CreateFolder candidate
            CreateTempWorkDir = candidate
            Exit Function
        End If
    Next attempts

    Err.Raise vbObjectError + 1001, "modZipAndFile.CreateTempWorkDir", _
              "Unable to create a unique temporary folder under " & baseTemp
End Function

' -----------------------------------------------------------------------------
' Validate that a file starts with the ZIP magic signature "PK" (0x50 0x4B).
' Returns False for legacy .doc files, encrypted Office files (OLE2), or empty files.
' -----------------------------------------------------------------------------
Public Function HasZipSignature(ByVal filePath As String) As Boolean
    Dim ff As Integer
    Dim b1 As Byte
    Dim b2 As Byte

    On Error GoTo FailHandler
    If FileLen(filePath) < 4 Then
        HasZipSignature = False
        Exit Function
    End If

    ff = FreeFile
    Open filePath For Binary Access Read As #ff
    Get #ff, 1, b1
    Get #ff, 2, b2
    Close #ff

    HasZipSignature = (b1 = &H50 And b2 = &H4B)
    Exit Function

FailHandler:
    On Error Resume Next
    If ff > 0 Then Close #ff
    HasZipSignature = False
End Function

' -----------------------------------------------------------------------------
' Extract a .docx archive to a temporary folder completely offline using
' Windows Shell.Application. Copies the .docx to a temp .zip first so locked
' files currently open in Word can still be read cleanly.
' Returns the path to the extracted root folder (containing word\document.xml).
' -----------------------------------------------------------------------------
Public Function ExtractDocxToTemp(ByVal docxPath As String, ByRef outTempRoot As String) As String
    Dim fso As Object
    Dim oShell As Object
    Dim oZipFolder As Object
    Dim oDestFolder As Object
    Dim tempZipPath As String
    Dim extractDir As String
    Dim vZip As Variant
    Dim vDest As Variant
    Dim expectedFiles As Long
    Dim actualFiles As Long
    Dim docXmlPath As String
    Dim startTime As Double
    Dim elapsed As Double

    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(docxPath) Then
        Err.Raise vbObjectError + 1002, "modZipAndFile.ExtractDocxToTemp", _
                  "Source file does not exist: " & docxPath
    End If

    outTempRoot = CreateTempWorkDir()
    tempZipPath = outTempRoot & "\archive.zip"
    extractDir = outTempRoot & "\extracted"

    ' Copy .docx to temp .zip (Shell.Application requires .zip extension)
    fso.CopyFile docxPath, tempZipPath, True

    If Not HasZipSignature(tempZipPath) Then
        Err.Raise vbObjectError + 1003, "modZipAndFile.ExtractDocxToTemp", _
                  "File is not a valid OOXML/ZIP .docx archive (possibly password-encrypted or legacy .doc format)."
    End If

    fso.CreateFolder extractDir

    ' Shell.Application.NameSpace strictly requires Variant arguments in VBA
    Set oShell = CreateObject("Shell.Application")
    vZip = CVar(tempZipPath)
    vDest = CVar(extractDir)

    Set oZipFolder = oShell.NameSpace(vZip)
    If oZipFolder Is Nothing Then
        Err.Raise vbObjectError + 1004, "modZipAndFile.ExtractDocxToTemp", _
                  "Windows Shell failed to open archive as ZIP: " & docxPath
    End If

    Set oDestFolder = oShell.NameSpace(vDest)
    If oDestFolder Is Nothing Then
        Err.Raise vbObjectError + 1005, "modZipAndFile.ExtractDocxToTemp", _
                  "Windows Shell failed to open extraction target folder."
    End If

    expectedFiles = CountShellZipFiles(oZipFolder)
    If expectedFiles = 0 Then
        Err.Raise vbObjectError + 1006, "modZipAndFile.ExtractDocxToTemp", _
                  "DOCX archive appears to be empty."
    End If

    ' Trigger extraction without UI dialogs
    oDestFolder.CopyHere oZipFolder.Items, SHELL_COPY_NO_UI

    ' Wait deterministically until extraction completes
    docXmlPath = extractDir & "\word\document.xml"
    startTime = Timer

    Do
        DoEvents
        actualFiles = CountDiskFiles(fso, extractDir)
        If actualFiles >= expectedFiles Then
            If fso.FileExists(docXmlPath) Then
                If IsFileReadable(docXmlPath) Then
                    Exit Do
                End If
            End If
        End If

        elapsed = ElapsedSeconds(startTime)
        If elapsed > ZIP_TIMEOUT_SECONDS Then
            ' If word\document.xml is already present and readable, proceed even if counts differed
            If fso.FileExists(docXmlPath) And IsFileReadable(docXmlPath) Then
                Exit Do
            End If
            Err.Raise vbObjectError + 1007, "modZipAndFile.ExtractDocxToTemp", _
                      "Timed out extracting DOCX archive after " & CStr(ZIP_TIMEOUT_SECONDS) & " seconds."
        End If
    Loop

    If Not fso.FileExists(docXmlPath) Then
        Err.Raise vbObjectError + 1008, "modZipAndFile.ExtractDocxToTemp", _
                  "Invalid DOCX structure: word\document.xml not found inside archive."
    End If

    ExtractDocxToTemp = extractDir
End Function

' -----------------------------------------------------------------------------
' Recursively count non-folder entries inside a Shell.Application ZIP folder.
' -----------------------------------------------------------------------------
Private Function CountShellZipFiles(ByVal oFolder As Object) As Long
    Dim oItem As Object
    Dim total As Long

    total = 0
    For Each oItem In oFolder.Items
        If oItem.IsFolder Then
            total = total + CountShellZipFiles(oItem.GetFolder)
        Else
            total = total + 1
        End If
    Next oItem
    CountShellZipFiles = total
End Function

' -----------------------------------------------------------------------------
' Recursively count files on disk inside a directory.
' -----------------------------------------------------------------------------
Private Function CountDiskFiles(ByVal fso As Object, ByVal folderPath As String) As Long
    Dim oFolder As Object
    Dim oSub As Object
    Dim total As Long

    If Not fso.FolderExists(folderPath) Then
        CountDiskFiles = 0
        Exit Function
    End If

    Set oFolder = fso.GetFolder(folderPath)
    total = oFolder.Files.Count
    For Each oSub In oFolder.SubFolders
        total = total + CountDiskFiles(fso, oSub.Path)
    Next oSub
    CountDiskFiles = total
End Function

' -----------------------------------------------------------------------------
' Verify a file is no longer locked by the asynchronous extraction copy.
' -----------------------------------------------------------------------------
Private Function IsFileReadable(ByVal filePath As String) As Boolean
    Dim ff As Integer
    On Error GoTo NotReady
    ff = FreeFile
    Open filePath For Binary Access Read Lock Write As #ff
    Close #ff
    IsFileReadable = True
    Exit Function
NotReady:
    On Error Resume Next
    If ff > 0 Then Close #ff
    IsFileReadable = False
End Function

' -----------------------------------------------------------------------------
' Compute elapsed seconds safely across midnight Timer rollover.
' -----------------------------------------------------------------------------
Public Function ElapsedSeconds(ByVal startTime As Double) As Double
    Dim nowTime As Double
    nowTime = Timer
    If nowTime < startTime Then
        ElapsedSeconds = (86400# - startTime) + nowTime
    Else
        ElapsedSeconds = nowTime - startTime
    End If
End Function

' -----------------------------------------------------------------------------
' Safely delete a temporary folder without raising errors during cleanup.
' -----------------------------------------------------------------------------
Public Sub SafeDeleteFolder(ByVal folderPath As String)
    Dim fso As Object
    On Error Resume Next
    If Len(folderPath) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(folderPath) Then
        fso.DeleteFolder folderPath, True
    End If
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' Write a UTF-8 encoded file WITHOUT a Byte Order Mark (BOM) using ADODB.Stream.
' -----------------------------------------------------------------------------
Public Sub WriteUtf8NoBom(ByVal filePath As String, ByVal content As String)
    Dim fso As Object
    Dim parentDir As String
    Dim txtStream As Object
    Dim binStream As Object
    Dim ts As Object
    Dim bomBytes As Variant
    Dim hasBom As Boolean

    Set fso = CreateObject("Scripting.FileSystemObject")
    parentDir = fso.GetParentFolderName(filePath)
    If Len(parentDir) > 0 Then
        EnsureFolderExists parentDir
    End If

    If Len(content) = 0 Then
        Set ts = fso.CreateTextFile(filePath, True, False)
        ts.Close
        Exit Sub
    End If

    Set txtStream = CreateObject("ADODB.Stream")
    txtStream.Type = 2 ' adTypeText
    txtStream.Charset = "utf-8"
    txtStream.Open
    txtStream.WriteText content

    ' Switch to binary mode at Position 0 so we can inspect and strip the 3-byte UTF-8 BOM
    txtStream.Position = 0
    txtStream.Type = 1 ' adTypeBinary

    hasBom = False
    If txtStream.Size >= 3 Then
        bomBytes = txtStream.Read(3)
        If bomBytes(0) = &HEF And bomBytes(1) = &HBB And bomBytes(2) = &HBF Then
            hasBom = True
        End If
    End If

    If hasBom Then
        txtStream.Position = 3
    Else
        txtStream.Position = 0
    End If

    Set binStream = CreateObject("ADODB.Stream")
    binStream.Type = 1 ' adTypeBinary
    binStream.Open

    If txtStream.Position < txtStream.Size Then
        txtStream.CopyTo binStream
    End If

    binStream.SaveToFile filePath, 2 ' adSaveCreateOverWrite

    binStream.Close
    txtStream.Close
End Sub

' -----------------------------------------------------------------------------
' Recursively ensure a directory path exists.
' -----------------------------------------------------------------------------
Public Sub EnsureFolderExists(ByVal folderPath As String)
    Dim fso As Object
    Dim parentPath As String

    If Len(folderPath) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Right$(folderPath, 1) = "\" And Len(folderPath) > 3 Then
        folderPath = Left$(folderPath, Len(folderPath) - 1)
    End If

    If fso.FolderExists(folderPath) Then Exit Sub

    parentPath = fso.GetParentFolderName(folderPath)
    If Len(parentPath) > 0 And Not fso.FolderExists(parentPath) Then
        EnsureFolderExists parentPath
    End If

    fso.CreateFolder folderPath
End Sub

' -----------------------------------------------------------------------------
' Collect all .docx files in a folder (optionally recursive), automatically
' skipping Microsoft Word temporary owner lock files (~$*.docx).
' -----------------------------------------------------------------------------
Public Function CollectDocxFiles(ByVal rootFolder As String, ByVal includeSubfolders As Boolean) As Collection
    Dim result As New Collection
    Dim fso As Object

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(rootFolder) Then
        Set CollectDocxFiles = result
        Exit Function
    End If

    CollectDocxRecursive fso, fso.GetFolder(rootFolder), includeSubfolders, result
    Set CollectDocxFiles = result
End Function

Private Sub CollectDocxRecursive(ByVal fso As Object, ByVal oFolder As Object, _
                                 ByVal includeSubfolders As Boolean, ByVal result As Collection)
    Dim oFile As Object
    Dim oSub As Object
    Dim fileName As String

    For Each oFile In oFolder.Files
        fileName = oFile.Name
        If Left$(fileName, 2) <> "~$" Then
            If LCase$(fso.GetExtensionName(fileName)) = "docx" Then
                result.Add oFile.Path
            End If
        End If
    Next oFile

    If includeSubfolders Then
        For Each oSub In oFolder.SubFolders
            CollectDocxRecursive fso, oSub, True, result
        Next oSub
    End If
End Sub

' -----------------------------------------------------------------------------
' Compute the default output .md path for a given .docx file.
' If outputRoot is empty, places the .md alongside the .docx.
' If sourceRoot and outputRoot are provided (batch mode), preserves relative subfolders.
' -----------------------------------------------------------------------------
Public Function ResolveOutputMdPath(ByVal docxPath As String, _
                                    Optional ByVal outputRoot As String = "", _
                                    Optional ByVal sourceRoot As String = "") As String
    Dim fso As Object
    Dim baseName As String
    Dim srcDir As String
    Dim relDir As String
    Dim normSrcRoot As String
    Dim normOutRoot As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    baseName = fso.GetBaseName(docxPath)
    srcDir = fso.GetParentFolderName(docxPath)

    outputRoot = Trim$(outputRoot)
    If Len(outputRoot) = 0 Then
        ResolveOutputMdPath = srcDir & "\" & baseName & ".md"
        Exit Function
    End If

    normOutRoot = StripTrailingSlash(outputRoot)
    relDir = ""

    If Len(Trim$(sourceRoot)) > 0 Then
        normSrcRoot = StripTrailingSlash(Trim$(sourceRoot))
        If LCase$(Left$(srcDir, Len(normSrcRoot))) = LCase$(normSrcRoot) Then
            relDir = Mid$(srcDir, Len(normSrcRoot) + 1)
            If Left$(relDir, 1) = "\" Then relDir = Mid$(relDir, 2)
        End If
    End If

    If Len(relDir) > 0 Then
        ResolveOutputMdPath = normOutRoot & "\" & relDir & "\" & baseName & ".md"
    Else
        ResolveOutputMdPath = normOutRoot & "\" & baseName & ".md"
    End If
End Function

' -----------------------------------------------------------------------------
' Remove trailing backslash unless it is a drive root like C:\
' -----------------------------------------------------------------------------
Public Function StripTrailingSlash(ByVal pathStr As String) As String
    If Len(pathStr) > 3 And Right$(pathStr, 1) = "\" Then
        StripTrailingSlash = Left$(pathStr, Len(pathStr) - 1)
    Else
        StripTrailingSlash = pathStr
    End If
End Function

' -----------------------------------------------------------------------------
' Sanitize a filename/folder component to avoid invalid Windows characters.
' -----------------------------------------------------------------------------
Public Function SanitizeFileName(ByVal rawName As String) As String
    Dim badChars As String
    Dim i As Long
    Dim ch As String
    Dim cleaned As String

    badChars = "\/:*?""<>|"
    cleaned = Trim$(rawName)
    For i = 1 To Len(badChars)
        ch = Mid$(badChars, i, 1)
        cleaned = Replace$(cleaned, ch, "_")
    Next i

    Do While Len(cleaned) > 0 And Right$(cleaned, 1) = "."
        cleaned = Left$(cleaned, Len(cleaned) - 1)
    Loop

    If Len(cleaned) = 0 Then cleaned = "document"
    SanitizeFileName = cleaned
End Function

' -----------------------------------------------------------------------------
' Percent-encode path segments for safe Markdown image/file relative links.
' Preserves forward slashes "/" as path separators.
' -----------------------------------------------------------------------------
Public Function EncodeRelativeUrl(ByVal relPath As String) As String
    Dim i As Long
    Dim ch As String
    Dim sb As New clsStringBuilder

    relPath = Replace$(relPath, "\", "/")
    For i = 1 To Len(relPath)
        ch = Mid$(relPath, i, 1)
        Select Case ch
            Case " "
                sb.Append "%20"
            Case "%"
                sb.Append "%25"
            Case "#"
                sb.Append "%23"
            Case "?"
                sb.Append "%3F"
            Case "("
                sb.Append "%28"
            Case ")"
                sb.Append "%29"
            Case "["
                sb.Append "%5B"
            Case "]"
                sb.Append "%5D"
            Case Else
                sb.Append ch
        End Select
    Next i

    EncodeRelativeUrl = sb.ToText()
End Function
