Attribute VB_Name = "modOoxmlMeta"
Option Explicit

' =============================================================================
' modOoxmlMeta
' Offline OOXML metadata loader using hardened MSXML2.DOMDocument.6.0.
' Loads relationships (.rels), styles.xml (with basedOn inheritance),
' numbering.xml (with lvlOverride support), footnotes.xml, and endnotes.xml.
' =============================================================================

Private Const OOXML_NAMESPACES As String = _
    "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' " & _
    "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' " & _
    "xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' " & _
    "xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing' " & _
    "xmlns:pic='http://schemas.openxmlformats.org/drawingml/2006/picture' " & _
    "xmlns:v='urn:schemas-microsoft-com:vml' " & _
    "xmlns:rel='http://schemas.openxmlformats.org/package/2006/relationships' " & _
    "xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'"

' -----------------------------------------------------------------------------
' Create a hardened offline MSXML2.DOMDocument.6.0 instance.
' Disables external entity resolution and DTDs so zero network access occurs.
' -----------------------------------------------------------------------------
Public Function CreateXmlDom() As Object
    Dim xmlDoc As Object

    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    xmlDoc.resolveExternals = False
    xmlDoc.preserveWhiteSpace = True
    xmlDoc.SetProperty "ProhibitDTD", True
    xmlDoc.SetProperty "SelectionLanguage", "XPath"
    xmlDoc.SetProperty "SelectionNamespaces", OOXML_NAMESPACES

    Set CreateXmlDom = xmlDoc
End Function

' -----------------------------------------------------------------------------
' Load an XML file from disk. Returns Nothing if file does not exist.
' -----------------------------------------------------------------------------
Public Function LoadXmlFile(ByVal filePath As String) As Object
    Dim fso As Object
    Dim xmlDoc As Object

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(filePath) Then
        Set LoadXmlFile = Nothing
        Exit Function
    End If

    Set xmlDoc = CreateXmlDom()
    If Not xmlDoc.Load(filePath) Then
        Err.Raise vbObjectError + 1101, "modOoxmlMeta.LoadXmlFile", _
                  "Failed to parse XML file '" & filePath & "': " & xmlDoc.parseError.reason
    End If

    Set LoadXmlFile = xmlDoc
End Function

' -----------------------------------------------------------------------------
' Safely retrieve an attribute string from an XML element node.
' -----------------------------------------------------------------------------
Public Function GetAttr(ByVal node As Object, ByVal attrName As String) As String
    Dim attrNode As Object

    If node Is Nothing Then
        GetAttr = ""
        Exit Function
    End If

    If node.Attributes Is Nothing Then
        GetAttr = ""
        Exit Function
    End If

    Set attrNode = node.Attributes.getNamedItem(attrName)
    If attrNode Is Nothing Then
        GetAttr = ""
    Else
        GetAttr = CStr(attrNode.nodeValue)
    End If
End Function

' -----------------------------------------------------------------------------
' Evaluate a WordprocessingML toggle property (e.g. w:b, w:i, w:strike).
' Sets hasExplicit = True when the element is present on the node.
' -----------------------------------------------------------------------------
Public Function ReadToggleProp(ByVal parentNode As Object, ByVal xpathExpr As String, _
                               ByRef hasExplicit As Boolean) As Boolean
    Dim propNode As Object
    Dim valStr As String

    hasExplicit = False
    ReadToggleProp = False

    If parentNode Is Nothing Then Exit Function
    Set propNode = parentNode.SelectSingleNode(xpathExpr)
    If propNode Is Nothing Then Exit Function

    hasExplicit = True
    valStr = LCase$(Trim$(GetAttr(propNode, "w:val")))
    If valStr = "0" Or valStr = "false" Or valStr = "off" Then
        ReadToggleProp = False
    Else
        ReadToggleProp = True
    End If
End Function

' -----------------------------------------------------------------------------
' Check if a font family name is a common monospace/code font.
' -----------------------------------------------------------------------------
Public Function IsMonospaceFont(ByVal fontName As String) As Boolean
    Dim lowerName As String
    lowerName = LCase$(Trim$(fontName))
    If Len(lowerName) = 0 Then
        IsMonospaceFont = False
        Exit Function
    End If

    If InStr(1, lowerName, "mono", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "courier", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "consolas", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "fira code", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "cascadia", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "menlo", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "monaco", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "inconsolata", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "source code", vbTextCompare) > 0 _
       Or InStr(1, lowerName, "lucida console", vbTextCompare) > 0 Then
        IsMonospaceFont = True
    Else
        IsMonospaceFont = False
    End If
End Function

' -----------------------------------------------------------------------------
' Load OOXML relationships (.rels) into a Dictionary:
'   rId -> Dictionary("Target", "Type", "TargetMode")
' -----------------------------------------------------------------------------
Public Function LoadRelationships(ByVal relsPath As String) As Object
    Dim result As Object
    Dim xmlDoc As Object
    Dim nodes As Object
    Dim node As Object
    Dim entry As Object
    Dim rId As String

    Set result = CreateObject("Scripting.Dictionary")
    Set xmlDoc = LoadXmlFile(relsPath)
    If xmlDoc Is Nothing Then
        Set LoadRelationships = result
        Exit Function
    End If

    Set nodes = xmlDoc.SelectNodes("//rel:Relationship")
    For Each node In nodes
        rId = GetAttr(node, "Id")
        If Len(rId) > 0 Then
            Set entry = CreateObject("Scripting.Dictionary")
            entry("Target") = GetAttr(node, "Target")
            entry("Type") = GetAttr(node, "Type")
            entry("TargetMode") = GetAttr(node, "TargetMode")
            Set result(rId) = entry
        End If
    Next node

    Set LoadRelationships = result
End Function

' -----------------------------------------------------------------------------
' Load word/styles.xml and resolve w:basedOn inheritance chains.
' Returns Dictionary: styleId -> Dictionary of resolved style properties.
' -----------------------------------------------------------------------------
Public Function LoadStyles(ByVal stylesPath As String) As Object
    Dim rawStyles As Object
    Dim resolvedStyles As Object
    Dim xmlDoc As Object
    Dim styleNodes As Object
    Dim sNode As Object
    Dim pPr As Object
    Dim rPr As Object
    Dim tmpNode As Object
    Dim styleId As String
    Dim styleName As String
    Dim info As Object
    Dim hasFlag As Boolean
    Dim flagVal As Boolean
    Dim fontName As String
    Dim headingLvl As Long
    Dim vKey As Variant

    Set rawStyles = CreateObject("Scripting.Dictionary")
    Set resolvedStyles = CreateObject("Scripting.Dictionary")

    Set xmlDoc = LoadXmlFile(stylesPath)
    If xmlDoc Is Nothing Then
        Set LoadStyles = resolvedStyles
        Exit Function
    End If

    Set styleNodes = xmlDoc.SelectNodes("//w:style")
    For Each sNode In styleNodes
        styleId = GetAttr(sNode, "w:styleId")
        If Len(styleId) > 0 Then
            Set info = CreateObject("Scripting.Dictionary")
            info("styleId") = styleId
            info("styleType") = LCase$(GetAttr(sNode, "w:type"))

            Set tmpNode = sNode.SelectSingleNode("w:name")
            styleName = GetAttr(tmpNode, "w:val")
            info("name") = styleName

            Set tmpNode = sNode.SelectSingleNode("w:basedOn")
            info("basedOn") = GetAttr(tmpNode, "w:val")

            ' Heading level from outlineLvl or style ID / name
            headingLvl = 0
            Set pPr = sNode.SelectSingleNode("w:pPr")
            If Not pPr Is Nothing Then
                Set tmpNode = pPr.SelectSingleNode("w:outlineLvl")
                If Not tmpNode Is Nothing Then
                    headingLvl = ParseOutlineLevel(GetAttr(tmpNode, "w:val"))
                End If
            End If
            If headingLvl = 0 Then
                headingLvl = DetectHeadingLevelFromName(styleId, styleName)
            End If
            info("headingLevel") = headingLvl

            ' Quote style detection
            info("isQuote") = IsQuoteStyleName(styleId, styleName)

            ' Code style detection (by name or monospace font)
            info("isCode") = IsCodeStyleName(styleId, styleName)

            ' List properties bound to style
            info("numId") = ""
            info("ilvl") = -1
            If Not pPr Is Nothing Then
                Set tmpNode = pPr.SelectSingleNode("w:numPr/w:numId")
                If Not tmpNode Is Nothing Then
                    info("numId") = GetAttr(tmpNode, "w:val")
                End If
                Set tmpNode = pPr.SelectSingleNode("w:numPr/w:ilvl")
                If Not tmpNode Is Nothing Then
                    info("ilvl") = CLng(Val(GetAttr(tmpNode, "w:val")))
                End If
            End If

            ' Run formatting defaults on style
            Set rPr = sNode.SelectSingleNode("w:rPr")
            flagVal = ReadToggleProp(rPr, "w:b", hasFlag)
            info("hasBold") = hasFlag
            info("bold") = flagVal

            flagVal = ReadToggleProp(rPr, "w:i", hasFlag)
            info("hasItalic") = hasFlag
            info("italic") = flagVal

            flagVal = ReadToggleProp(rPr, "w:strike", hasFlag)
            If Not hasFlag Then
                flagVal = ReadToggleProp(rPr, "w:dstrike", hasFlag)
            End If
            info("hasStrike") = hasFlag
            info("strike") = flagVal

            info("hasMono") = False
            info("mono") = False
            If Not rPr Is Nothing Then
                Set tmpNode = rPr.SelectSingleNode("w:rFonts")
                If Not tmpNode Is Nothing Then
                    fontName = GetAttr(tmpNode, "w:ascii")
                    If Len(fontName) = 0 Then fontName = GetAttr(tmpNode, "w:hAnsi")
                    If Len(fontName) = 0 Then fontName = GetAttr(tmpNode, "w:cs")
                    If Len(fontName) > 0 Then
                        info("hasMono") = True
                        info("mono") = IsMonospaceFont(fontName)
                        If info("mono") And info("styleType") = "paragraph" Then
                            info("isCode") = True
                        End If
                    End If
                End If
            End If

            Set rawStyles(styleId) = info
        End If
    Next sNode

    ' Resolve basedOn inheritance chains
    For Each vKey In rawStyles.Keys
        Set resolvedStyles(CStr(vKey)) = ResolveStyleInheritance(rawStyles, CStr(vKey))
    Next vKey

    Set LoadStyles = resolvedStyles
End Function

Private Function ResolveStyleInheritance(ByVal rawStyles As Object, ByVal styleId As String) As Object
    Dim chain As New Collection
    Dim visited As Object
    Dim currId As String
    Dim merged As Object
    Dim item As Object
    Dim i As Long

    Dim currStyle As Object

    Set visited = CreateObject("Scripting.Dictionary")
    currId = styleId

    Do While Len(currId) > 0 And rawStyles.Exists(currId)
        If visited.Exists(currId) Then Exit Do
        visited(currId) = True
        Set currStyle = rawStyles(currId)
        chain.Add currStyle
        currId = CStr(currStyle("basedOn"))
        If chain.Count >= 16 Then Exit Do
    Loop

    Set merged = CreateObject("Scripting.Dictionary")
    merged("styleId") = styleId
    merged("headingLevel") = 0
    merged("isQuote") = False
    merged("isCode") = False
    merged("numId") = ""
    merged("ilvl") = -1
    merged("bold") = False
    merged("italic") = False
    merged("strike") = False
    merged("mono") = False

    ' Walk from base ancestor down to the concrete style
    For i = chain.Count To 1 Step -1
        Set item = chain(i)
        If CLng(item("headingLevel")) > 0 Then merged("headingLevel") = CLng(item("headingLevel"))
        If CBool(item("isQuote")) Then merged("isQuote") = True
        If CBool(item("isCode")) Then merged("isCode") = True
        If Len(CStr(item("numId"))) > 0 Then merged("numId") = CStr(item("numId"))
        If CLng(item("ilvl")) >= 0 Then merged("ilvl") = CLng(item("ilvl"))
        If CBool(item("hasBold")) Then merged("bold") = CBool(item("bold"))
        If CBool(item("hasItalic")) Then merged("italic") = CBool(item("italic"))
        If CBool(item("hasStrike")) Then merged("strike") = CBool(item("strike"))
        If CBool(item("hasMono")) Then merged("mono") = CBool(item("mono"))
    Next i

    Set ResolveStyleInheritance = merged
End Function

' -----------------------------------------------------------------------------
' Convert OOXML outlineLvl ("0".."5") to Markdown heading level (1..6).
' Outline level 9 means body text in WordprocessingML.
' -----------------------------------------------------------------------------
Public Function ParseOutlineLevel(ByVal valStr As String) As Long
    Dim n As Long
    valStr = Trim$(valStr)
    If Len(valStr) = 0 Or Not IsNumeric(valStr) Then
        ParseOutlineLevel = 0
        Exit Function
    End If

    n = CLng(valStr)
    If n >= 0 And n <= 5 Then
        ParseOutlineLevel = n + 1
    Else
        ParseOutlineLevel = 0
    End If
End Function

Public Function DetectHeadingLevelFromName(ByVal styleId As String, ByVal styleName As String) As Long
    Dim candidates(0 To 1) As String
    Dim i As Long
    Dim s As String
    Dim suffix As String
    Dim lvl As Long

    candidates(0) = LCase$(Trim$(styleId))
    candidates(1) = LCase$(Trim$(styleName))

    For i = 0 To 1
        s = candidates(i)
        If s = "title" Then
            DetectHeadingLevelFromName = 1
            Exit Function
        End If
        If Left$(s, 7) = "heading" Then
            suffix = Trim$(Mid$(s, 8))
            If Len(suffix) = 1 And IsNumeric(suffix) Then
                lvl = CLng(suffix)
                If lvl >= 1 And lvl <= 6 Then
                    DetectHeadingLevelFromName = lvl
                    Exit Function
                End If
            End If
        End If
    Next i

    DetectHeadingLevelFromName = 0
End Function

Private Function IsQuoteStyleName(ByVal styleId As String, ByVal styleName As String) As Boolean
    Dim combined As String
    combined = LCase$(styleId & " " & styleName)
    If InStr(1, combined, "quote", vbTextCompare) > 0 _
       Or InStr(1, combined, "blocktext", vbTextCompare) > 0 _
       Or InStr(1, combined, "block text", vbTextCompare) > 0 Then
        IsQuoteStyleName = True
    Else
        IsQuoteStyleName = False
    End If
End Function

Private Function IsCodeStyleName(ByVal styleId As String, ByVal styleName As String) As Boolean
    Dim combined As String
    combined = LCase$(styleId & " " & styleName)
    If InStr(1, combined, "code", vbTextCompare) > 0 _
       Or InStr(1, combined, "macrotext", vbTextCompare) > 0 _
       Or InStr(1, combined, "macro text", vbTextCompare) > 0 _
       Or InStr(1, combined, "verbatim", vbTextCompare) > 0 _
       Or InStr(1, combined, "preformatted", vbTextCompare) > 0 _
       Or InStr(1, combined, "htmlpre", vbTextCompare) > 0 Then
        IsCodeStyleName = True
    Else
        IsCodeStyleName = False
    End If
End Function

' -----------------------------------------------------------------------------
' Load word/numbering.xml into a Dictionary:
'   numId -> Dictionary(ilvlStr -> Dictionary("numFmt", "start", "lvlText", "ordered"))
' -----------------------------------------------------------------------------
Public Function LoadNumbering(ByVal numberingPath As String) As Object
    Dim result As Object
    Dim abstractMap As Object
    Dim xmlDoc As Object
    Dim absNodes As Object
    Dim absNode As Object
    Dim lvlNodes As Object
    Dim lvlNode As Object
    Dim numNodes As Object
    Dim numNode As Object
    Dim ovrNodes As Object
    Dim ovrNode As Object
    Dim tmpNode As Object
    Dim absId As String
    Dim numId As String
    Dim ilvlStr As String
    Dim levels As Object
    Dim clonedLevels As Object
    Dim lvlInfo As Object
    Dim vLvlKey As Variant

    Set result = CreateObject("Scripting.Dictionary")
    Set abstractMap = CreateObject("Scripting.Dictionary")

    Set xmlDoc = LoadXmlFile(numberingPath)
    If xmlDoc Is Nothing Then
        Set LoadNumbering = result
        Exit Function
    End If

    ' 1. Parse w:abstractNum definitions
    Set absNodes = xmlDoc.SelectNodes("//w:abstractNum")
    For Each absNode In absNodes
        absId = GetAttr(absNode, "w:abstractNumId")
        If Len(absId) > 0 Then
            Set levels = CreateObject("Scripting.Dictionary")
            Set lvlNodes = absNode.SelectNodes("w:lvl")
            For Each lvlNode In lvlNodes
                ilvlStr = GetAttr(lvlNode, "w:ilvl")
                If Len(ilvlStr) > 0 Then
                    Set levels(ilvlStr) = ParseLevelNode(lvlNode)
                End If
            Next lvlNode
            Set abstractMap(absId) = levels
        End If
    Next absNode

    ' 2. Parse w:num instances and apply w:lvlOverride
    Set numNodes = xmlDoc.SelectNodes("//w:num")
    For Each numNode In numNodes
        numId = GetAttr(numNode, "w:numId")
        Set tmpNode = numNode.SelectSingleNode("w:abstractNumId")
        absId = GetAttr(tmpNode, "w:val")

        If Len(numId) > 0 And Len(absId) > 0 And abstractMap.Exists(absId) Then
            Set clonedLevels = CreateObject("Scripting.Dictionary")
            Set levels = abstractMap(absId)
            For Each vLvlKey In levels.Keys
                Set clonedLevels(CStr(vLvlKey)) = CloneDict(levels(CStr(vLvlKey)))
            Next vLvlKey

            Set ovrNodes = numNode.SelectNodes("w:lvlOverride")
            For Each ovrNode In ovrNodes
                ilvlStr = GetAttr(ovrNode, "w:ilvl")
                Set lvlNode = ovrNode.SelectSingleNode("w:lvl")
                If Not lvlNode Is Nothing Then
                    Set clonedLevels(ilvlStr) = ParseLevelNode(lvlNode)
                End If
                Set tmpNode = ovrNode.SelectSingleNode("w:startOverride")
                If Not tmpNode Is Nothing And clonedLevels.Exists(ilvlStr) Then
                    Set lvlInfo = clonedLevels(ilvlStr)
                    lvlInfo("start") = CLng(Val(GetAttr(tmpNode, "w:val")))
                End If
            Next ovrNode

            Set result(numId) = clonedLevels
        End If
    Next numNode

    Set LoadNumbering = result
End Function

Private Function ParseLevelNode(ByVal lvlNode As Object) As Object
    Dim info As Object
    Dim tmpNode As Object
    Dim numFmt As String
    Dim startVal As Long
    Dim lvlText As String

    Set info = CreateObject("Scripting.Dictionary")

    Set tmpNode = lvlNode.SelectSingleNode("w:numFmt")
    numFmt = LCase$(GetAttr(tmpNode, "w:val"))
    If Len(numFmt) = 0 Then numFmt = "decimal"

    Set tmpNode = lvlNode.SelectSingleNode("w:start")
    If Not tmpNode Is Nothing And IsNumeric(GetAttr(tmpNode, "w:val")) Then
        startVal = CLng(GetAttr(tmpNode, "w:val"))
    Else
        startVal = 1
    End If

    Set tmpNode = lvlNode.SelectSingleNode("w:lvlText")
    lvlText = GetAttr(tmpNode, "w:val")

    info("numFmt") = numFmt
    info("start") = startVal
    info("lvlText") = lvlText
    info("ordered") = (numFmt <> "bullet" And numFmt <> "none")

    Set ParseLevelNode = info
End Function

Private Function CloneDict(ByVal src As Object) As Object
    Dim copyDict As Object
    Dim vKey As Variant

    Set copyDict = CreateObject("Scripting.Dictionary")
    For Each vKey In src.Keys
        copyDict(vKey) = src(vKey)
    Next vKey
    Set CloneDict = copyDict
End Function

' -----------------------------------------------------------------------------
' Load word/footnotes.xml or word/endnotes.xml into a Dictionary:
'   noteId -> XML Element Node
' Excludes built-in Word separator/continuationSeparator notes (id <= 0).
' -----------------------------------------------------------------------------
Public Function LoadNotes(ByVal notesPath As String, ByVal elementXPath As String) As Object
    Dim result As Object
    Dim xmlDoc As Object
    Dim nodes As Object
    Dim node As Object
    Dim noteId As String
    Dim noteType As String

    Set result = CreateObject("Scripting.Dictionary")
    Set xmlDoc = LoadXmlFile(notesPath)
    If xmlDoc Is Nothing Then
        Set LoadNotes = result
        Exit Function
    End If

    Set nodes = xmlDoc.SelectNodes(elementXPath)
    For Each node In nodes
        noteId = GetAttr(node, "w:id")
        noteType = LCase$(GetAttr(node, "w:type"))
        If Len(noteId) > 0 And IsNumeric(noteId) Then
            If CLng(noteId) > 0 And noteType <> "separator" _
               And noteType <> "continuationseparator" _
               And noteType <> "continuationnotice" Then
                Set result(noteId) = node
            End If
        End If
    Next node

    Set LoadNotes = result
End Function
