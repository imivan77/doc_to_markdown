Attribute VB_Name = "modDocxParser"
Option Explicit

' =============================================================================
' modDocxParser
' Core offline OOXML (word/document.xml) to GitHub Flavored Markdown (GFM)
' converter. Supports headings, inline formatting coalescing, hyperlinks,
' legacy HYPERLINK fields, nested lists, GFM tables, blockquotes, fenced code
' blocks, horizontal rules, embedded image extraction, footnotes & endnotes,
' tracked-change handling, and mc:AlternateContent deduplication.
' =============================================================================

' -----------------------------------------------------------------------------
' Main entry point for converting an already-extracted DOCX directory into GFM.
' Returns the complete Markdown string and populates outStats dictionary.
' -----------------------------------------------------------------------------
Public Function ConvertExtractedDocx(ByVal extractDir As String, _
                                     ByVal outputMdPath As String, _
                                     ByVal extractImages As Boolean, _
                                     ByRef outStats As Object) As String
    Dim fso As Object
    Dim docXml As Object
    Dim bodyNode As Object
    Dim ctx As Object
    Dim sb As New clsStringBuilder
    Dim state As Object
    Dim docBaseName As String
    Dim mdDir As String
    Dim finalMd As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set docXml = modOoxmlMeta.LoadXmlFile(extractDir & "\word\document.xml")
    If docXml Is Nothing Then
        Err.Raise vbObjectError + 1201, "modDocxParser.ConvertExtractedDocx", _
                  "Missing word\document.xml in extracted DOCX."
    End If

    Set bodyNode = docXml.SelectSingleNode("//w:body")
    If bodyNode Is Nothing Then
        Err.Raise vbObjectError + 1202, "modDocxParser.ConvertExtractedDocx", _
                  "Missing <w:body> element in word\document.xml."
    End If

    docBaseName = modZipAndFile.SanitizeFileName(fso.GetBaseName(outputMdPath))
    mdDir = fso.GetParentFolderName(outputMdPath)

    ' Build conversion context
    Set ctx = CreateObject("Scripting.Dictionary")
    ctx("extractDir") = extractDir
    ctx("mdDir") = mdDir
    ctx("mediaFolderName") = docBaseName & "_media"
    ctx("extractImages") = extractImages
    Set ctx("rels") = modOoxmlMeta.LoadRelationships(extractDir & "\word\_rels\document.xml.rels")
    Set ctx("footnoteRels") = modOoxmlMeta.LoadRelationships(extractDir & "\word\_rels\footnotes.xml.rels")
    Set ctx("endnoteRels") = modOoxmlMeta.LoadRelationships(extractDir & "\word\_rels\endnotes.xml.rels")
    Set ctx("styles") = modOoxmlMeta.LoadStyles(extractDir & "\word\styles.xml")
    Set ctx("numbering") = modOoxmlMeta.LoadNumbering(extractDir & "\word\numbering.xml")
    Set ctx("footnotes") = modOoxmlMeta.LoadNotes(extractDir & "\word\footnotes.xml", "//w:footnote")
    Set ctx("endnotes") = modOoxmlMeta.LoadNotes(extractDir & "\word\endnotes.xml", "//w:endnote")
    Set ctx("usedFootnotes") = New Collection
    Set ctx("usedFootnoteMap") = CreateObject("Scripting.Dictionary")
    Set ctx("usedEndnotes") = New Collection
    Set ctx("usedEndnoteMap") = CreateObject("Scripting.Dictionary")
    Set ctx("copiedMedia") = CreateObject("Scripting.Dictionary")
    Set ctx("listCounters") = CreateObject("Scripting.Dictionary")
    ctx("imageCount") = 0
    ctx("tableCount") = 0
    ctx("headingCount") = 0

    Set state = CreateObject("Scripting.Dictionary")
    state("inCodeBlock") = False
    state("prevBlockType") = ""

    ProcessBlockContainer bodyNode, ctx, sb, state

    ' Close any open fenced code block at end of document
    If CBool(state("inCodeBlock")) Then
        sb.AppendLine "```"
        state("inCodeBlock") = False
        state("prevBlockType") = "code"
    End If

    ' Append referenced footnote and endnote definitions
    AppendNoteDefinitions ctx, sb, state

    finalMd = NormalizeFinalMarkdown(sb.ToText())

    Dim usedFns As Collection
    Dim usedEns As Collection

    Set usedFns = ctx("usedFootnotes")
    Set usedEns = ctx("usedEndnotes")

    Set outStats = CreateObject("Scripting.Dictionary")
    outStats("ImagesExtracted") = CLng(ctx("imageCount"))
    outStats("TablesConverted") = CLng(ctx("tableCount"))
    outStats("HeadingsFound") = CLng(ctx("headingCount"))
    outStats("FootnotesUsed") = usedFns.Count + usedEns.Count

    ConvertExtractedDocx = finalMd
End Function

' -----------------------------------------------------------------------------
' Walk direct block children of w:body or w:sdtContent.
' -----------------------------------------------------------------------------
Private Sub ProcessBlockContainer(ByVal containerNode As Object, ByVal ctx As Object, _
                                  ByVal sb As clsStringBuilder, ByVal state As Object)
    Dim child As Object
    Dim localName As String
    Dim sdtContent As Object

    For Each child In containerNode.ChildNodes
        If child.nodeType = 1 Then
            localName = child.baseName
            Select Case localName
                Case "p"
                    ProcessParagraph child, ctx, sb, state
                Case "tbl"
                    CloseCodeBlockIfOpen sb, state
                    ProcessTable child, ctx, sb, state
                Case "sdt"
                    Set sdtContent = child.SelectSingleNode("w:sdtContent")
                    If Not sdtContent Is Nothing Then
                        ProcessBlockContainer sdtContent, ctx, sb, state
                    End If
            End Select
        End If
    Next child
End Sub

Private Sub CloseCodeBlockIfOpen(ByVal sb As clsStringBuilder, ByVal state As Object)
    If CBool(state("inCodeBlock")) Then
        sb.AppendLine "```"
        state("inCodeBlock") = False
        state("prevBlockType") = "code"
    End If
End Sub

Private Sub EmitBlockSeparator(ByVal sb As clsStringBuilder, ByVal state As Object, _
                               ByVal currentBlockType As String)
    Dim prevType As String
    prevType = CStr(state("prevBlockType"))
    If Len(prevType) = 0 Then Exit Sub

    If currentBlockType = "list" And prevType = "list" Then
        Exit Sub
    End If

    sb.Append vbLf
End Sub

' -----------------------------------------------------------------------------
' Convert a single <w:p> paragraph element.
' -----------------------------------------------------------------------------
Private Sub ProcessParagraph(ByVal pNode As Object, ByVal ctx As Object, _
                             ByVal sb As clsStringBuilder, ByVal state As Object)
    Dim pPr As Object
    Dim styleId As String
    Dim styleInfo As Object
    Dim headingLvl As Long
    Dim isQuote As Boolean
    Dim isCode As Boolean
    Dim numId As String
    Dim ilvl As Long
    Dim isHr As Boolean
    Dim rawCodeText As String
    Dim inlineText As String
    Dim prefix As String
    Dim lines() As String
    Dim i As Long
    Dim tmpNode As Object

    Set pPr = pNode.SelectSingleNode("w:pPr")
    styleId = ""
    If Not pPr Is Nothing Then
        Set tmpNode = pPr.SelectSingleNode("w:pStyle")
        styleId = modOoxmlMeta.GetAttr(tmpNode, "w:val")
    End If

    Dim stylesDict As Object
    Set stylesDict = ctx("styles")
    Set styleInfo = Nothing
    If Len(styleId) > 0 And stylesDict.Exists(styleId) Then
        Set styleInfo = stylesDict(styleId)
    End If

    ' 1. Detect Heading Level (explicit outlineLvl overrides style)
    headingLvl = 0
    If Not pPr Is Nothing Then
        Set tmpNode = pPr.SelectSingleNode("w:outlineLvl")
        If Not tmpNode Is Nothing Then
            headingLvl = modOoxmlMeta.ParseOutlineLevel(modOoxmlMeta.GetAttr(tmpNode, "w:val"))
        End If
    End If
    If headingLvl = 0 And Not styleInfo Is Nothing Then
        headingLvl = CLng(styleInfo("headingLevel"))
    End If
    If headingLvl = 0 And Len(styleId) > 0 Then
        headingLvl = modOoxmlMeta.DetectHeadingLevelFromName(styleId, "")
    End If

    ' 2. Detect Quote / Code Block
    isQuote = False
    isCode = False
    If Not styleInfo Is Nothing Then
        isQuote = CBool(styleInfo("isQuote"))
        isCode = CBool(styleInfo("isCode"))
    End If

    ' 3. Detect List Membership (direct w:numPr or inherited from style)
    numId = ""
    ilvl = 0
    If Not pPr Is Nothing Then
        Set tmpNode = pPr.SelectSingleNode("w:numPr/w:numId")
        If Not tmpNode Is Nothing Then
            numId = modOoxmlMeta.GetAttr(tmpNode, "w:val")
        End If
        Set tmpNode = pPr.SelectSingleNode("w:numPr/w:ilvl")
        If Not tmpNode Is Nothing Then
            ilvl = CLng(Val(modOoxmlMeta.GetAttr(tmpNode, "w:val")))
        End If
    End If
    If Len(numId) = 0 And Not styleInfo Is Nothing Then
        numId = CStr(styleInfo("numId"))
        If CLng(styleInfo("ilvl")) >= 0 Then
            ilvl = CLng(styleInfo("ilvl"))
        End If
    End If
    ' numId = "0" explicitly disables numbering in WordprocessingML
    If numId = "0" Then numId = ""

    ' 4. Handle Code Block Paragraphs (coalesced into a single fenced block)
    If isCode And headingLvl = 0 And Len(numId) = 0 Then
        rawCodeText = ExtractPlainCodeText(pNode)
        If Not CBool(state("inCodeBlock")) Then
            EmitBlockSeparator sb, state, "code"
            sb.AppendLine "```"
            state("inCodeBlock") = True
        End If
        sb.AppendLine rawCodeText
        state("prevBlockType") = "code"
        Exit Sub
    End If

    CloseCodeBlockIfOpen sb, state

    ' 5. Check for Horizontal Rule (empty paragraph with bottom border)
    isHr = HasBottomBorderRule(pPr)

    ' 6. Render Inline Content
    inlineText = RenderParagraphInline(pNode, ctx, styleInfo, False)

    If Len(Trim$(inlineText)) = 0 Then
        If isHr Then
            EmitBlockSeparator sb, state, "hr"
            sb.AppendLine "---"
            state("prevBlockType") = "hr"
        End If
        Exit Sub
    End If

    ' 7. Emit Heading
    If headingLvl >= 1 And headingLvl <= 6 Then
        EmitBlockSeparator sb, state, "heading"
        inlineText = Replace$(inlineText, vbLf, " ")
        sb.AppendLine String$(headingLvl, "#") & " " & Trim$(inlineText)
        ctx("headingCount") = CLng(ctx("headingCount")) + 1
        state("prevBlockType") = "heading"
        Exit Sub
    End If

    ' 8. Emit List Item
    If Len(numId) > 0 Then
        EmitBlockSeparator sb, state, "list"
        prefix = BuildListPrefix(ctx, numId, ilvl)
        lines = Split(Trim$(inlineText), vbLf)
        sb.AppendLine prefix & lines(0)
        For i = 1 To UBound(lines)
            sb.AppendLine Space$(Len(prefix)) & lines(i)
        Next i
        state("prevBlockType") = "list"
        Exit Sub
    End If

    ' 9. Emit Blockquote
    If isQuote Then
        EmitBlockSeparator sb, state, "quote"
        lines = Split(Trim$(inlineText), vbLf)
        For i = 0 To UBound(lines)
            sb.AppendLine "> " & lines(i)
        Next i
        state("prevBlockType") = "quote"
        Exit Sub
    End If

    ' 10. Emit Standard Paragraph
    EmitBlockSeparator sb, state, "paragraph"
    sb.AppendLine Trim$(inlineText)
    state("prevBlockType") = "paragraph"
End Sub

Private Function HasBottomBorderRule(ByVal pPr As Object) As Boolean
    Dim bdr As Object
    Dim valStr As String

    If pPr Is Nothing Then
        HasBottomBorderRule = False
        Exit Function
    End If

    Set bdr = pPr.SelectSingleNode("w:pBdr/w:bottom")
    If bdr Is Nothing Then
        HasBottomBorderRule = False
        Exit Function
    End If

    valStr = LCase$(modOoxmlMeta.GetAttr(bdr, "w:val"))
    HasBottomBorderRule = (Len(valStr) > 0 And valStr <> "none" And valStr <> "nil")
End Function

' -----------------------------------------------------------------------------
' Build indented list marker using 4 spaces per nesting level (guaranteed valid
' nesting for both unordered and multi-digit ordered lists in CommonMark/GFM).
' -----------------------------------------------------------------------------
Private Function BuildListPrefix(ByVal ctx As Object, ByVal numId As String, ByVal ilvl As Long) As String
    Dim numbering As Object
    Dim levels As Object
    Dim lvlInfo As Object
    Dim isOrdered As Boolean
    Dim startVal As Long
    Dim indent As String
    Dim counterKey As String
    Dim counters As Object
    Dim nextNum As Long
    Dim deeper As Long
    Dim deepKey As String

    If ilvl < 0 Then ilvl = 0
    indent = Space$(ilvl * 4)

    isOrdered = False
    startVal = 1

    Set numbering = ctx("numbering")
    If numbering.Exists(numId) Then
        Set levels = numbering(numId)
        If levels.Exists(CStr(ilvl)) Then
            Set lvlInfo = levels(CStr(ilvl))
            isOrdered = CBool(lvlInfo("ordered"))
            startVal = CLng(lvlInfo("start"))
        End If
    End If

    If Not isOrdered Then
        BuildListPrefix = indent & "- "
        Exit Function
    End If

    Set counters = ctx("listCounters")
    counterKey = numId & ":" & CStr(ilvl)

    If counters.Exists(counterKey) Then
        nextNum = CLng(counters(counterKey)) + 1
    Else
        nextNum = startVal
    End If
    counters(counterKey) = nextNum

    ' Reset any deeper sub-level counters for this list instance
    For deeper = ilvl + 1 To 9
        deepKey = numId & ":" & CStr(deeper)
        If counters.Exists(deepKey) Then
            counters.Remove deepKey
        End If
    Next deeper

    BuildListPrefix = indent & CStr(nextNum) & ". "
End Function

' -----------------------------------------------------------------------------
' Extract plain unescaped text for code block paragraphs.
' -----------------------------------------------------------------------------
Private Function ExtractPlainCodeText(ByVal pNode As Object) As String
    Dim sb As New clsStringBuilder
    CollectPlainTextRecursive pNode, sb
    ExtractPlainCodeText = sb.ToText()
End Function

Private Sub CollectPlainTextRecursive(ByVal parentNode As Object, ByVal sb As clsStringBuilder)
    Dim child As Object
    Dim localName As String
    Dim choiceNode As Object

    For Each child In parentNode.ChildNodes
        If child.nodeType = 1 Then
            localName = child.baseName
            Select Case localName
                Case "pPr", "rPr", "del", "instrText", "Fallback"
                    ' Skip metadata, deleted text, field instructions, and AlternateContent fallbacks
                Case "t"
                    sb.Append child.text
                Case "tab"
                    sb.Append "    "
                Case "br", "cr"
                    sb.Append vbLf
                Case "AlternateContent"
                    Set choiceNode = child.SelectSingleNode("mc:Choice")
                    If Not choiceNode Is Nothing Then
                        CollectPlainTextRecursive choiceNode, sb
                    End If
                Case Else
                    CollectPlainTextRecursive child, sb
            End Select
        End If
    Next child
End Sub

' -----------------------------------------------------------------------------
' Render all inline children of a paragraph (runs, hyperlinks, fields, images,
' tracked insertions, footnote/endnote refs) with adjacent run coalescing.
' -----------------------------------------------------------------------------
Private Function RenderParagraphInline(ByVal pNode As Object, ByVal ctx As Object, _
                                       ByVal paraStyle As Object, ByVal inTableCell As Boolean) As String
    Dim tokens As New Collection
    Dim fldState As Object

    Set fldState = CreateObject("Scripting.Dictionary")
    fldState("phase") = 0 ' 0=none, 1=instr, 2=display
    fldState("instr") = ""
    Set fldState("displayTokens") = New Collection

    CollectInlineTokens pNode, ctx, paraStyle, inTableCell, tokens, fldState
    RenderParagraphInline = FormatTokenList(tokens, inTableCell)
End Function

Private Sub CollectInlineTokens(ByVal parentNode As Object, ByVal ctx As Object, _
                                ByVal paraStyle As Object, ByVal inTableCell As Boolean, _
                                ByVal tokens As Collection, ByVal fldState As Object)
    Dim child As Object
    Dim localName As String
    Dim choiceNode As Object
    Dim sdtContent As Object
    Dim targetTokens As Collection

    For Each child In parentNode.ChildNodes
        If child.nodeType = 1 Then
            localName = child.baseName
            Select Case localName
                Case "pPr", "rPr", "del", "bookmarkStart", "bookmarkEnd", "proofErr", "Fallback"
                    ' Ignore non-content / deleted nodes
                Case "r"
                    ProcessRunNode child, ctx, paraStyle, inTableCell, tokens, fldState
                Case "hyperlink"
                    Set targetTokens = GetActiveTokenTarget(tokens, fldState)
                    ProcessHyperlinkNode child, ctx, paraStyle, inTableCell, targetTokens
                Case "fldSimple"
                    Set targetTokens = GetActiveTokenTarget(tokens, fldState)
                    ProcessSimpleFieldNode child, ctx, paraStyle, inTableCell, targetTokens
                Case "ins", "smartTag"
                    CollectInlineTokens child, ctx, paraStyle, inTableCell, tokens, fldState
                Case "sdt"
                    Set sdtContent = child.SelectSingleNode("w:sdtContent")
                    If Not sdtContent Is Nothing Then
                        CollectInlineTokens sdtContent, ctx, paraStyle, inTableCell, tokens, fldState
                    End If
                Case "AlternateContent"
                    Set choiceNode = child.SelectSingleNode("mc:Choice")
                    If Not choiceNode Is Nothing Then
                        CollectInlineTokens choiceNode, ctx, paraStyle, inTableCell, tokens, fldState
                    End If
            End Select
        End If
    Next child
End Sub

Private Function GetActiveTokenTarget(ByVal mainTokens As Collection, ByVal fldState As Object) As Collection
    If CLng(fldState("phase")) = 2 Then
        Set GetActiveTokenTarget = fldState("displayTokens")
    Else
        Set GetActiveTokenTarget = mainTokens
    End If
End Function

' -----------------------------------------------------------------------------
' Process a single <w:r> run element, handling formatting, line breaks,
' images, footnote/endnote refs, and complex HYPERLINK fields.
' -----------------------------------------------------------------------------
Private Sub ProcessRunNode(ByVal rNode As Object, ByVal ctx As Object, _
                           ByVal paraStyle As Object, ByVal inTableCell As Boolean, _
                           ByVal mainTokens As Collection, ByVal fldState As Object)
    Dim fmt As Object
    Dim child As Object
    Dim localName As String
    Dim fldType As String
    Dim targetTokens As Collection
    Dim imgMd As String
    Dim refMd As String
    Dim choiceNode As Object

    Set fmt = ResolveRunFormatting(rNode, ctx, paraStyle)

    For Each child In rNode.ChildNodes
        If child.nodeType = 1 Then
            localName = child.baseName
            Select Case localName
                Case "rPr", "delText", "delInstrText"
                    ' Skip formatting metadata and deleted text
                Case "fldChar"
                    fldType = LCase$(modOoxmlMeta.GetAttr(child, "w:fldCharType"))
                    HandleComplexFieldChar fldType, mainTokens, fldState, inTableCell
                Case "instrText"
                    If CLng(fldState("phase")) = 1 Then
                        fldState("instr") = CStr(fldState("instr")) & child.text
                    End If
                Case "t"
                    If CLng(fldState("phase")) <> 1 Then
                        Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                        AddTextToken targetTokens, child.text, fmt
                    End If
                Case "tab"
                    If CLng(fldState("phase")) <> 1 Then
                        Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                        AddTextToken targetTokens, " ", fmt
                    End If
                Case "br", "cr"
                    If CLng(fldState("phase")) <> 1 Then
                        Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                        If inTableCell Then
                            AddRawToken targetTokens, "<br>"
                        Else
                            AddRawToken targetTokens, "  " & vbLf
                        End If
                    End If
                Case "drawing"
                    If CLng(fldState("phase")) <> 1 Then
                        imgMd = ExtractDrawingImage(child, ctx)
                        If Len(imgMd) > 0 Then
                            Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                            AddRawToken targetTokens, imgMd
                        End If
                    End If
                Case "pict"
                    If CLng(fldState("phase")) <> 1 Then
                        imgMd = ExtractVmlImage(child, ctx)
                        If Len(imgMd) > 0 Then
                            Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                            AddRawToken targetTokens, imgMd
                        End If
                    End If
                Case "footnoteReference"
                    refMd = RegisterNoteReference(child, ctx, False)
                    If Len(refMd) > 0 Then
                        Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                        AddRawToken targetTokens, refMd
                    End If
                Case "endnoteReference"
                    refMd = RegisterNoteReference(child, ctx, True)
                    If Len(refMd) > 0 Then
                        Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                        AddRawToken targetTokens, refMd
                    End If
                Case "AlternateContent"
                    Set choiceNode = child.SelectSingleNode("mc:Choice")
                    If Not choiceNode Is Nothing Then
                        ProcessAlternateRunChild choiceNode, ctx, fmt, inTableCell, mainTokens, fldState
                    End If
            End Select
        End If
    Next child
End Sub

Private Sub ProcessAlternateRunChild(ByVal choiceNode As Object, ByVal ctx As Object, _
                                     ByVal fmt As Object, ByVal inTableCell As Boolean, _
                                     ByVal mainTokens As Collection, ByVal fldState As Object)
    Dim child As Object
    Dim imgMd As String
    Dim targetTokens As Collection

    For Each child In choiceNode.ChildNodes
        If child.nodeType = 1 Then
            Select Case child.baseName
                Case "drawing"
                    imgMd = ExtractDrawingImage(child, ctx)
                    If Len(imgMd) > 0 Then
                        Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                        AddRawToken targetTokens, imgMd
                    End If
                Case "t"
                    Set targetTokens = GetActiveTokenTarget(mainTokens, fldState)
                    AddTextToken targetTokens, child.text, fmt
            End Select
        End If
    Next child
End Sub

Private Sub HandleComplexFieldChar(ByVal fldType As String, ByVal mainTokens As Collection, _
                                   ByVal fldState As Object, ByVal inTableCell As Boolean)
    Dim url As String
    Dim displayText As String
    Dim tok As Variant

    Select Case fldType
        Case "begin"
            fldState("phase") = 1
            fldState("instr") = ""
            Set fldState("displayTokens") = New Collection
        Case "separate"
            If CLng(fldState("phase")) = 1 Then
                fldState("phase") = 2
            End If
        Case "end"
            If CLng(fldState("phase")) = 2 Then
                url = ExtractHyperlinkUrlFromInstr(CStr(fldState("instr")))
                displayText = FormatTokenList(fldState("displayTokens"), inTableCell)
                If Len(url) > 0 And Len(Trim$(displayText)) > 0 Then
                    AddRawToken mainTokens, "[" & Trim$(displayText) & "](" & url & ")"
                Else
                    For Each tok In fldState("displayTokens")
                        mainTokens.Add tok
                    Next tok
                End If
            End If
            fldState("phase") = 0
            fldState("instr") = ""
            Set fldState("displayTokens") = New Collection
    End Select
End Sub

' -----------------------------------------------------------------------------
' Extract URL or #anchor from a Word HYPERLINK field instruction string.
' Examples:
'   HYPERLINK "https://example.com/docs"
'   HYPERLINK \l "Section_2"
' -----------------------------------------------------------------------------
Private Function ExtractHyperlinkUrlFromInstr(ByVal instrStr As String) As String
    Dim posHyper As Long
    Dim remainder As String
    Dim isLocal As Boolean
    Dim q1 As Long
    Dim q2 As Long
    Dim extracted As String

    posHyper = InStr(1, instrStr, "HYPERLINK", vbTextCompare)
    If posHyper = 0 Then
        ExtractHyperlinkUrlFromInstr = ""
        Exit Function
    End If

    remainder = Trim$(Mid$(instrStr, posHyper + 9))
    isLocal = (InStr(1, remainder, "\l ", vbTextCompare) > 0)

    q1 = InStr(1, remainder, """", vbBinaryCompare)
    If q1 > 0 Then
        q2 = InStr(q1 + 1, remainder, """", vbBinaryCompare)
        If q2 > q1 Then
            extracted = Mid$(remainder, q1 + 1, q2 - q1 - 1)
            If isLocal And Left$(extracted, 1) <> "#" Then
                extracted = "#" & extracted
            End If
            ExtractHyperlinkUrlFromInstr = extracted
            Exit Function
        End If
    End If

    ExtractHyperlinkUrlFromInstr = ""
End Function

' -----------------------------------------------------------------------------
' Process <w:hyperlink> element (external r:id or internal w:anchor).
' -----------------------------------------------------------------------------
Private Sub ProcessHyperlinkNode(ByVal linkNode As Object, ByVal ctx As Object, _
                                 ByVal paraStyle As Object, ByVal inTableCell As Boolean, _
                                 ByVal targetTokens As Collection)
    Dim rId As String
    Dim anchor As String
    Dim url As String
    Dim rels As Object
    Dim relEntry As Object
    Dim innerTokens As New Collection
    Dim innerFldState As Object
    Dim linkText As String

    rId = modOoxmlMeta.GetAttr(linkNode, "r:id")
    anchor = modOoxmlMeta.GetAttr(linkNode, "w:anchor")
    url = ""

    Set rels = ctx("rels")
    If Len(rId) > 0 And rels.Exists(rId) Then
        Set relEntry = rels(rId)
        url = CStr(relEntry("Target"))
    ElseIf Len(anchor) > 0 Then
        url = "#" & anchor
    End If

    Set innerFldState = CreateObject("Scripting.Dictionary")
    innerFldState("phase") = 0
    innerFldState("instr") = ""
    Set innerFldState("displayTokens") = New Collection

    CollectInlineTokens linkNode, ctx, paraStyle, inTableCell, innerTokens, innerFldState
    linkText = FormatTokenList(innerTokens, inTableCell)

    If Len(Trim$(linkText)) = 0 Then Exit Sub

    If Len(url) > 0 Then
        AddRawToken targetTokens, "[" & Trim$(linkText) & "](" & url & ")"
    Else
        AddRawToken targetTokens, linkText
    End If
End Sub

' -----------------------------------------------------------------------------
' Process <w:fldSimple w:instr="..."> element (supports HYPERLINK).
' -----------------------------------------------------------------------------
Private Sub ProcessSimpleFieldNode(ByVal fldNode As Object, ByVal ctx As Object, _
                                   ByVal paraStyle As Object, ByVal inTableCell As Boolean, _
                                   ByVal targetTokens As Collection)
    Dim instrStr As String
    Dim url As String
    Dim innerTokens As New Collection
    Dim innerFldState As Object
    Dim linkText As String

    instrStr = modOoxmlMeta.GetAttr(fldNode, "w:instr")
    url = ExtractHyperlinkUrlFromInstr(instrStr)

    Set innerFldState = CreateObject("Scripting.Dictionary")
    innerFldState("phase") = 0
    innerFldState("instr") = ""
    Set innerFldState("displayTokens") = New Collection

    CollectInlineTokens fldNode, ctx, paraStyle, inTableCell, innerTokens, innerFldState
    linkText = FormatTokenList(innerTokens, inTableCell)

    If Len(Trim$(linkText)) = 0 Then Exit Sub

    If Len(url) > 0 Then
        AddRawToken targetTokens, "[" & Trim$(linkText) & "](" & url & ")"
    Else
        AddRawToken targetTokens, linkText
    End If
End Sub

' -----------------------------------------------------------------------------
' Resolve effective formatting flags for a <w:r> element (paragraph style ->
' character style -> direct w:rPr overrides).
' -----------------------------------------------------------------------------
Private Function ResolveRunFormatting(ByVal rNode As Object, ByVal ctx As Object, _
                                      ByVal paraStyle As Object) As Object
    Dim fmt As Object
    Dim rPr As Object
    Dim tmpNode As Object
    Dim charStyleId As String
    Dim charStyle As Object
    Dim hasFlag As Boolean
    Dim flagVal As Boolean
    Dim fontName As String
    Dim vertAlign As String

    Set fmt = CreateObject("Scripting.Dictionary")
    fmt("bold") = False
    fmt("italic") = False
    fmt("strike") = False
    fmt("code") = False
    fmt("sup") = False
    fmt("sub") = False

    ' 1. Inherit from paragraph style
    If Not paraStyle Is Nothing Then
        fmt("bold") = CBool(paraStyle("bold"))
        fmt("italic") = CBool(paraStyle("italic"))
        fmt("strike") = CBool(paraStyle("strike"))
        If CBool(paraStyle("mono")) Then fmt("code") = True
    End If

    Set rPr = rNode.SelectSingleNode("w:rPr")
    If rPr Is Nothing Then
        Set ResolveRunFormatting = fmt
        Exit Function
    End If

    ' 2. Apply character style (w:rStyle)
    Dim stylesDict As Object
    Set stylesDict = ctx("styles")
    Set tmpNode = rPr.SelectSingleNode("w:rStyle")
    charStyleId = modOoxmlMeta.GetAttr(tmpNode, "w:val")
    If Len(charStyleId) > 0 And stylesDict.Exists(charStyleId) Then
        Set charStyle = stylesDict(charStyleId)
        If CBool(charStyle("bold")) Then fmt("bold") = True
        If CBool(charStyle("italic")) Then fmt("italic") = True
        If CBool(charStyle("strike")) Then fmt("strike") = True
        If CBool(charStyle("isCode")) Or CBool(charStyle("mono")) Then fmt("code") = True
    End If

    ' 3. Apply explicit run-level overrides
    flagVal = modOoxmlMeta.ReadToggleProp(rPr, "w:b", hasFlag)
    If hasFlag Then fmt("bold") = flagVal

    flagVal = modOoxmlMeta.ReadToggleProp(rPr, "w:i", hasFlag)
    If hasFlag Then fmt("italic") = flagVal

    flagVal = modOoxmlMeta.ReadToggleProp(rPr, "w:strike", hasFlag)
    If Not hasFlag Then flagVal = modOoxmlMeta.ReadToggleProp(rPr, "w:dstrike", hasFlag)
    If hasFlag Then fmt("strike") = flagVal

    Set tmpNode = rPr.SelectSingleNode("w:rFonts")
    If Not tmpNode Is Nothing Then
        fontName = modOoxmlMeta.GetAttr(tmpNode, "w:ascii")
        If Len(fontName) = 0 Then fontName = modOoxmlMeta.GetAttr(tmpNode, "w:hAnsi")
        If Len(fontName) > 0 Then
            If modOoxmlMeta.IsMonospaceFont(fontName) Then
                fmt("code") = True
            End If
        End If
    End If

    Set tmpNode = rPr.SelectSingleNode("w:vertAlign")
    If Not tmpNode Is Nothing Then
        vertAlign = LCase$(modOoxmlMeta.GetAttr(tmpNode, "w:val"))
        If vertAlign = "superscript" Then fmt("sup") = True
        If vertAlign = "subscript" Then fmt("sub") = True
    End If

    Set ResolveRunFormatting = fmt
End Function

Private Sub AddTextToken(ByVal tokens As Collection, ByVal text As String, ByVal fmt As Object)
    Dim tok As Object
    Dim prevTok As Object

    If Len(text) = 0 Then Exit Sub

    ' Normalize non-breaking space (U+00A0) to regular space for clean Markdown
    text = Replace$(text, ChrW$(&HA0), " ")

    ' Coalesce with previous token if formatting flags match identically
    If tokens.Count > 0 Then
        Set prevTok = tokens(tokens.Count)
        If CStr(prevTok("kind")) = "text" Then
            If CBool(prevTok("bold")) = CBool(fmt("bold")) _
               And CBool(prevTok("italic")) = CBool(fmt("italic")) _
               And CBool(prevTok("strike")) = CBool(fmt("strike")) _
               And CBool(prevTok("code")) = CBool(fmt("code")) _
               And CBool(prevTok("sup")) = CBool(fmt("sup")) _
               And CBool(prevTok("sub")) = CBool(fmt("sub")) Then
                prevTok("text") = CStr(prevTok("text")) & text
                Exit Sub
            End If
        End If
    End If

    Set tok = CreateObject("Scripting.Dictionary")
    tok("kind") = "text"
    tok("text") = text
    tok("bold") = CBool(fmt("bold"))
    tok("italic") = CBool(fmt("italic"))
    tok("strike") = CBool(fmt("strike"))
    tok("code") = CBool(fmt("code"))
    tok("sup") = CBool(fmt("sup"))
    tok("sub") = CBool(fmt("sub"))
    tokens.Add tok
End Sub

Private Sub AddRawToken(ByVal tokens As Collection, ByVal rawMd As String)
    Dim tok As Object
    If Len(rawMd) = 0 Then Exit Sub
    Set tok = CreateObject("Scripting.Dictionary")
    tok("kind") = "raw"
    tok("text") = rawMd
    tokens.Add tok
End Sub

' -----------------------------------------------------------------------------
' Render a coalesced token list into inline GFM Markdown.
' Moves outer whitespace outside emphasis markers so "**text** " is valid GFM.
' -----------------------------------------------------------------------------
Private Function FormatTokenList(ByVal tokens As Collection, ByVal inTableCell As Boolean) As String
    Dim sb As New clsStringBuilder
    Dim tok As Object
    Dim rawText As String
    Dim formatted As String

    For Each tok In tokens
        If CStr(tok("kind")) = "raw" Then
            sb.Append CStr(tok("text"))
        Else
            rawText = CStr(tok("text"))
            If CBool(tok("code")) Then
                formatted = FormatInlineCode(rawText, inTableCell)
            Else
                formatted = FormatStyledText(rawText, CBool(tok("bold")), CBool(tok("italic")), _
                                             CBool(tok("strike")), CBool(tok("sup")), _
                                             CBool(tok("sub")), inTableCell)
            End If
            sb.Append formatted
        End If
    Next tok

    FormatTokenList = sb.ToText()
End Function

Private Function FormatInlineCode(ByVal rawText As String, ByVal inTableCell As Boolean) As String
    Dim leadWS As String
    Dim core As String
    Dim trailWS As String
    Dim fence As String

    SplitOuterSpaces rawText, leadWS, core, trailWS
    If Len(core) = 0 Then
        FormatInlineCode = rawText
        Exit Function
    End If

    If inTableCell Then
        core = Replace$(core, "|", "\|")
    End If

    If InStr(1, core, "`", vbBinaryCompare) > 0 Then
        fence = "``"
        If Left$(core, 1) = "`" Or Right$(core, 1) = "`" Then
            core = " " & core & " "
        End If
    Else
        fence = "`"
    End If

    FormatInlineCode = leadWS & fence & core & fence & trailWS
End Function

Private Function FormatStyledText(ByVal rawText As String, ByVal isBold As Boolean, _
                                  ByVal isItalic As Boolean, ByVal isStrike As Boolean, _
                                  ByVal isSup As Boolean, ByVal isSub As Boolean, _
                                  ByVal inTableCell As Boolean) As String
    Dim hasStyle As Boolean
    Dim leadWS As String
    Dim core As String
    Dim trailWS As String
    Dim escaped As String

    hasStyle = (isBold Or isItalic Or isStrike Or isSup Or isSub)

    If Not hasStyle Then
        FormatStyledText = EscapeMarkdownText(rawText, inTableCell)
        Exit Function
    End If

    SplitOuterSpaces rawText, leadWS, core, trailWS
    If Len(core) = 0 Then
        FormatStyledText = rawText
        Exit Function
    End If

    escaped = EscapeMarkdownText(core, inTableCell)

    If isSub Then escaped = "<sub>" & escaped & "</sub>"
    If isSup Then escaped = "<sup>" & escaped & "</sup>"
    If isStrike Then escaped = "~~" & escaped & "~~"
    If isBold And isItalic Then
        escaped = "***" & escaped & "***"
    ElseIf isBold Then
        escaped = "**" & escaped & "**"
    ElseIf isItalic Then
        escaped = "*" & escaped & "*"
    End If

    FormatStyledText = leadWS & escaped & trailWS
End Function

Private Sub SplitOuterSpaces(ByVal s As String, ByRef leadWS As String, _
                             ByRef core As String, ByRef trailWS As String)
    Dim leftIdx As Long
    Dim rightIdx As Long
    Dim n As Long

    n = Len(s)
    leftIdx = 1
    Do While leftIdx <= n And Mid$(s, leftIdx, 1) = " "
        leftIdx = leftIdx + 1
    Loop

    If leftIdx > n Then
        leadWS = s
        core = ""
        trailWS = ""
        Exit Sub
    End If

    rightIdx = n
    Do While rightIdx >= leftIdx And Mid$(s, rightIdx, 1) = " "
        rightIdx = rightIdx - 1
    Loop

    leadWS = Left$(s, leftIdx - 1)
    core = Mid$(s, leftIdx, rightIdx - leftIdx + 1)
    trailWS = Mid$(s, rightIdx + 1)
End Sub

Private Function EscapeMarkdownText(ByVal s As String, ByVal inTableCell As Boolean) As String
    Dim res As String
    res = s
    res = Replace$(res, "\", "\\")
    res = Replace$(res, "`", "\`")
    res = Replace$(res, "*", "\*")
    res = Replace$(res, "_", "\_")
    res = Replace$(res, "[", "\[")
    res = Replace$(res, "]", "\]")
    If inTableCell Then
        res = Replace$(res, "|", "\|")
    End If
    EscapeMarkdownText = res
End Function

' -----------------------------------------------------------------------------
' Extract embedded DrawingML (<w:drawing>) or legacy VML (<w:pict>) image,
' copy from word/media/ into <docname>_media/, and return GFM image link.
' -----------------------------------------------------------------------------
Private Function ExtractDrawingImage(ByVal drawingNode As Object, ByVal ctx As Object) As String
    Dim blipNode As Object
    Dim docPrNode As Object
    Dim rId As String
    Dim altText As String

    Set blipNode = drawingNode.SelectSingleNode(".//a:blip")
    If blipNode Is Nothing Then
        ExtractDrawingImage = ""
        Exit Function
    End If

    rId = modOoxmlMeta.GetAttr(blipNode, "r:embed")
    If Len(rId) = 0 Then rId = modOoxmlMeta.GetAttr(blipNode, "r:link")
    If Len(rId) = 0 Then
        ExtractDrawingImage = ""
        Exit Function
    End If

    Set docPrNode = drawingNode.SelectSingleNode(".//wp:docPr")
    altText = ""
    If Not docPrNode Is Nothing Then
        altText = Trim$(modOoxmlMeta.GetAttr(docPrNode, "descr"))
        If Len(altText) = 0 Then altText = Trim$(modOoxmlMeta.GetAttr(docPrNode, "title"))
        If Len(altText) = 0 Then altText = Trim$(modOoxmlMeta.GetAttr(docPrNode, "name"))
    End If

    ExtractDrawingImage = MaterializeImageLink(rId, altText, ctx)
End Function

Private Function ExtractVmlImage(ByVal pictNode As Object, ByVal ctx As Object) As String
    Dim imgData As Object
    Dim rId As String
    Dim altText As String

    Set imgData = pictNode.SelectSingleNode(".//v:imagedata")
    If imgData Is Nothing Then
        ExtractVmlImage = ""
        Exit Function
    End If

    rId = modOoxmlMeta.GetAttr(imgData, "r:id")
    If Len(rId) = 0 Then rId = modOoxmlMeta.GetAttr(imgData, "o:relid")
    altText = Trim$(modOoxmlMeta.GetAttr(imgData, "o:title"))

    ExtractVmlImage = MaterializeImageLink(rId, altText, ctx)
End Function

Private Function MaterializeImageLink(ByVal rId As String, ByVal altText As String, _
                                      ByVal ctx As Object) As String
    Dim rels As Object
    Dim relEntry As Object
    Dim copiedMedia As Object
    Dim target As String
    Dim targetMode As String
    Dim cleanAlt As String
    Dim normTarget As String
    Dim srcMediaPath As String
    Dim mediaDir As String
    Dim mediaFileName As String
    Dim destPath As String
    Dim fso As Object
    Dim relLink As String

    Set rels = ctx("rels")
    If Not rels.Exists(rId) Then
        MaterializeImageLink = ""
        Exit Function
    End If

    Set relEntry = rels(rId)
    target = CStr(relEntry("Target"))
    targetMode = LCase$(CStr(relEntry("TargetMode")))

    cleanAlt = Replace$(Replace$(altText, vbCr, " "), vbLf, " ")
    cleanAlt = Replace$(cleanAlt, "[", "\[")
    cleanAlt = Replace$(cleanAlt, "]", "\]")

    ' External linked image (not embedded in archive)
    If targetMode = "external" Then
        MaterializeImageLink = "![" & cleanAlt & "](" & target & ")"
        Exit Function
    End If

    If Not CBool(ctx("extractImages")) Then
        If Len(cleanAlt) = 0 Then cleanAlt = "image"
        MaterializeImageLink = "![" & cleanAlt & "]()"
        Exit Function
    End If

    ' Resolve target inside extracted word/ folder
    normTarget = Replace$(target, "/", "\")
    If Left$(normTarget, 1) = "\" Then
        srcMediaPath = CStr(ctx("extractDir")) & normTarget
    ElseIf Left$(normTarget, 3) = "..\" Then
        srcMediaPath = CStr(ctx("extractDir")) & "\" & Mid$(normTarget, 4)
    Else
        srcMediaPath = CStr(ctx("extractDir")) & "\word\" & normTarget
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(srcMediaPath) Then
        MaterializeImageLink = ""
        Exit Function
    End If

    Set copiedMedia = ctx("copiedMedia")
    If copiedMedia.Exists(normTarget) Then
        mediaFileName = CStr(copiedMedia(normTarget))
    Else
        mediaDir = CStr(ctx("mdDir")) & "\" & CStr(ctx("mediaFolderName"))
        modZipAndFile.EnsureFolderExists mediaDir

        mediaFileName = fso.GetFileName(srcMediaPath)
        destPath = mediaDir & "\" & mediaFileName
        fso.CopyFile srcMediaPath, destPath, True

        copiedMedia(normTarget) = mediaFileName
        ctx("imageCount") = CLng(ctx("imageCount")) + 1
    End If

    If Len(cleanAlt) = 0 Then
        cleanAlt = fso.GetBaseName(mediaFileName)
    End If

    relLink = modZipAndFile.EncodeRelativeUrl(CStr(ctx("mediaFolderName")) & "/" & mediaFileName)
    MaterializeImageLink = "![" & cleanAlt & "](" & relLink & ")"
End Function

' -----------------------------------------------------------------------------
' Register a footnote or endnote reference and return its GFM marker ([^1] / [^e1]).
' -----------------------------------------------------------------------------
Private Function RegisterNoteReference(ByVal refNode As Object, ByVal ctx As Object, _
                                       ByVal isEndnote As Boolean) As String
    Dim noteId As String
    Dim notesDict As Object
    Dim usedList As Collection
    Dim usedMap As Object
    Dim label As String

    noteId = modOoxmlMeta.GetAttr(refNode, "w:id")
    If Len(noteId) = 0 Then
        RegisterNoteReference = ""
        Exit Function
    End If

    If isEndnote Then
        Set notesDict = ctx("endnotes")
        Set usedList = ctx("usedEndnotes")
        Set usedMap = ctx("usedEndnoteMap")
    Else
        Set notesDict = ctx("footnotes")
        Set usedList = ctx("usedFootnotes")
        Set usedMap = ctx("usedFootnoteMap")
    End If

    If Not notesDict.Exists(noteId) Then
        RegisterNoteReference = ""
        Exit Function
    End If

    If usedMap.Exists(noteId) Then
        label = CStr(usedMap(noteId))
    Else
        usedList.Add noteId
        If isEndnote Then
            label = "e" & CStr(usedList.Count)
        Else
            label = CStr(usedList.Count)
        End If
        usedMap(noteId) = label
    End If

    RegisterNoteReference = "[^" & label & "]"
End Function

' -----------------------------------------------------------------------------
' Append GFM footnote and endnote definitions at the bottom of the document.
' -----------------------------------------------------------------------------
Private Sub AppendNoteDefinitions(ByVal ctx As Object, ByVal sb As clsStringBuilder, _
                                  ByVal state As Object)
    Dim savedRels As Object
    Dim fnRels As Object
    Dim enRels As Object
    Dim usedFns As Collection
    Dim usedEns As Collection
    Dim usedFnMap As Object
    Dim usedEnMap As Object
    Dim fnDict As Object
    Dim enDict As Object
    Dim noteId As Variant
    Dim label As String
    Dim noteNode As Object
    Dim bodyText As String

    Set usedFns = ctx("usedFootnotes")
    Set usedEns = ctx("usedEndnotes")
    If usedFns.Count = 0 And usedEns.Count = 0 Then Exit Sub

    Set savedRels = ctx("rels")
    Set fnRels = ctx("footnoteRels")
    Set enRels = ctx("endnoteRels")
    Set usedFnMap = ctx("usedFootnoteMap")
    Set usedEnMap = ctx("usedEndnoteMap")
    Set fnDict = ctx("footnotes")
    Set enDict = ctx("endnotes")

    If usedFns.Count > 0 Then
        If fnRels.Count > 0 Then
            Set ctx("rels") = fnRels
        End If
        For Each noteId In usedFns
            label = CStr(usedFnMap(CStr(noteId)))
            Set noteNode = fnDict(CStr(noteId))
            bodyText = RenderNoteBody(noteNode, ctx)
            If Len(bodyText) > 0 Then
                EmitBlockSeparator sb, state, "note"
                sb.AppendLine "[^" & label & "]: " & bodyText
                state("prevBlockType") = "note"
            End If
        Next noteId
        Set ctx("rels") = savedRels
    End If

    If usedEns.Count > 0 Then
        If enRels.Count > 0 Then
            Set ctx("rels") = enRels
        End If
        For Each noteId In usedEns
            label = CStr(usedEnMap(CStr(noteId)))
            Set noteNode = enDict(CStr(noteId))
            bodyText = RenderNoteBody(noteNode, ctx)
            If Len(bodyText) > 0 Then
                EmitBlockSeparator sb, state, "note"
                sb.AppendLine "[^" & label & "]: " & bodyText
                state("prevBlockType") = "note"
            End If
        Next noteId
        Set ctx("rels") = savedRels
    End If
End Sub

Private Function RenderNoteBody(ByVal noteNode As Object, ByVal ctx As Object) As String
    Dim pNodes As Object
    Dim pNode As Object
    Dim parts As New Collection
    Dim pText As String
    Dim arr() As String
    Dim i As Long

    Set pNodes = noteNode.SelectNodes("w:p")
    For Each pNode In pNodes
        pText = Trim$(RenderParagraphInline(pNode, ctx, Nothing, False))
        pText = Replace$(pText, vbLf, " ")
        If Len(pText) > 0 Then
            parts.Add pText
        End If
    Next pNode

    If parts.Count = 0 Then
        RenderNoteBody = ""
        Exit Function
    End If

    ReDim arr(0 To parts.Count - 1) As String
    For i = 1 To parts.Count
        arr(i - 1) = CStr(parts(i))
    Next i
    RenderNoteBody = Join(arr, vbLf & "    ")
End Function

' -----------------------------------------------------------------------------
' Convert a <w:tbl> element into a GitHub Flavored Markdown pipe table.
' Supports column alignment, multi-paragraph cells (<br>), pipe escaping,
' and w:gridSpan horizontal merges.
' -----------------------------------------------------------------------------
Private Sub ProcessTable(ByVal tblNode As Object, ByVal ctx As Object, _
                         ByVal sb As clsStringBuilder, ByVal state As Object)
    Dim rowNodes As New Collection
    Dim rows As New Collection
    Dim colAligns As Object
    Dim trNode As Object
    Dim tcNode As Object
    Dim rowCells As Collection
    Dim cellText As String
    Dim gridSpan As Long
    Dim spanIdx As Long
    Dim maxCols As Long
    Dim colIdx As Long
    Dim rIdx As Long
    Dim alignStr As String
    Dim lineSb As clsStringBuilder
    Dim tmpNode As Object

    CollectDirectTableRows tblNode, rowNodes
    If rowNodes.Count = 0 Then Exit Sub

    Set colAligns = CreateObject("Scripting.Dictionary")
    maxCols = 0

    For Each trNode In rowNodes
        Set rowCells = New Collection
        colIdx = 0
        For Each tcNode In trNode.ChildNodes
            If tcNode.nodeType = 1 And tcNode.baseName = "tc" Then
                gridSpan = 1
                Set tmpNode = tcNode.SelectSingleNode("w:tcPr/w:gridSpan")
                If Not tmpNode Is Nothing Then
                    gridSpan = CLng(Val(modOoxmlMeta.GetAttr(tmpNode, "w:val")))
                    If gridSpan < 1 Then gridSpan = 1
                End If

                ' Record column alignment from first non-empty alignment seen
                If Not colAligns.Exists(colIdx) Then
                    alignStr = DetectCellAlignment(tcNode)
                    If Len(alignStr) > 0 Then
                        colAligns(colIdx) = alignStr
                    End If
                End If

                cellText = RenderTableCell(tcNode, ctx)
                rowCells.Add cellText
                colIdx = colIdx + 1

                For spanIdx = 2 To gridSpan
                    rowCells.Add ""
                    colIdx = colIdx + 1
                Next spanIdx
            End If
        Next tcNode

        If rowCells.Count > maxCols Then maxCols = rowCells.Count
        rows.Add rowCells
    Next trNode

    If maxCols = 0 Then Exit Sub

    EmitBlockSeparator sb, state, "table"

    ' Header row (row 1)
    Dim currRow As Collection
    Set currRow = rows(1)
    Set lineSb = New clsStringBuilder
    lineSb.Append "|"
    For colIdx = 1 To maxCols
        If colIdx <= currRow.Count Then
            lineSb.Append " " & CStr(currRow(colIdx)) & " |"
        Else
            lineSb.Append "  |"
        End If
    Next colIdx
    sb.AppendLine lineSb.ToText()

    ' Separator row with GFM alignments
    Set lineSb = New clsStringBuilder
    lineSb.Append "|"
    For colIdx = 0 To maxCols - 1
        alignStr = ""
        If colAligns.Exists(colIdx) Then alignStr = CStr(colAligns(colIdx))
        Select Case alignStr
            Case "center"
                lineSb.Append " :---: |"
            Case "right"
                lineSb.Append " ---: |"
            Case "left"
                lineSb.Append " :--- |"
            Case Else
                lineSb.Append " --- |"
        End Select
    Next colIdx
    sb.AppendLine lineSb.ToText()

    ' Body rows
    For rIdx = 2 To rows.Count
        Set currRow = rows(rIdx)
        Set lineSb = New clsStringBuilder
        lineSb.Append "|"
        For colIdx = 1 To maxCols
            If colIdx <= currRow.Count Then
                lineSb.Append " " & CStr(currRow(colIdx)) & " |"
            Else
                lineSb.Append "  |"
            End If
        Next colIdx
        sb.AppendLine lineSb.ToText()
    Next rIdx

    ctx("tableCount") = CLng(ctx("tableCount")) + 1
    state("prevBlockType") = "table"
End Sub

Private Sub CollectDirectTableRows(ByVal parentNode As Object, ByVal rowNodes As Collection)
    Dim child As Object
    Dim sdtContent As Object

    For Each child In parentNode.ChildNodes
        If child.nodeType = 1 Then
            If child.baseName = "tr" Then
                rowNodes.Add child
            ElseIf child.baseName = "sdt" Then
                Set sdtContent = child.SelectSingleNode("w:sdtContent")
                If Not sdtContent Is Nothing Then
                    CollectDirectTableRows sdtContent, rowNodes
                End If
            End If
        End If
    Next child
End Sub

Private Function DetectCellAlignment(ByVal tcNode As Object) As String
    Dim jcNode As Object
    Dim valStr As String

    Set jcNode = tcNode.SelectSingleNode("w:p/w:pPr/w:jc")
    If jcNode Is Nothing Then
        DetectCellAlignment = ""
        Exit Function
    End If

    valStr = LCase$(modOoxmlMeta.GetAttr(jcNode, "w:val"))
    Select Case valStr
        Case "center"
            DetectCellAlignment = "center"
        Case "right", "end"
            DetectCellAlignment = "right"
        Case "left", "start"
            DetectCellAlignment = "left"
        Case Else
            DetectCellAlignment = ""
    End Select
End Function

Private Function RenderTableCell(ByVal tcNode As Object, ByVal ctx As Object) As String
    Dim parts As New Collection
    Dim child As Object
    Dim pPr As Object
    Dim styleId As String
    Dim styleInfo As Object
    Dim tmpNode As Object
    Dim pText As String
    Dim arr() As String
    Dim i As Long

    Dim stylesDict As Object
    Set stylesDict = ctx("styles")

    For Each child In tcNode.ChildNodes
        If child.nodeType = 1 And child.baseName = "p" Then
            Set pPr = child.SelectSingleNode("w:pPr")
            styleId = ""
            If Not pPr Is Nothing Then
                Set tmpNode = pPr.SelectSingleNode("w:pStyle")
                styleId = modOoxmlMeta.GetAttr(tmpNode, "w:val")
            End If
            Set styleInfo = Nothing
            If Len(styleId) > 0 And stylesDict.Exists(styleId) Then
                Set styleInfo = stylesDict(styleId)
            End If

            pText = Trim$(RenderParagraphInline(child, ctx, styleInfo, True))
            pText = Replace$(pText, vbCrLf, "<br>")
            pText = Replace$(pText, vbLf, "<br>")
            If Len(pText) > 0 Then
                parts.Add pText
            End If
        End If
    Next child

    If parts.Count = 0 Then
        RenderTableCell = ""
        Exit Function
    End If

    ReDim arr(0 To parts.Count - 1) As String
    For i = 1 To parts.Count
        arr(i - 1) = CStr(parts(i))
    Next i
    RenderTableCell = Join(arr, "<br>")
End Function

' -----------------------------------------------------------------------------
' Clean up excess blank lines and ensure a single trailing newline.
' -----------------------------------------------------------------------------
Private Function NormalizeFinalMarkdown(ByVal rawMd As String) As String
    Dim s As String
    s = Replace$(rawMd, vbCrLf, vbLf)
    Do While InStr(1, s, vbLf & vbLf & vbLf, vbBinaryCompare) > 0
        s = Replace$(s, vbLf & vbLf & vbLf, vbLf & vbLf)
    Loop
    Do While Len(s) > 0 And Left$(s, 1) = vbLf
        s = Mid$(s, 2)
    Loop
    Do While Len(s) > 0 And Right$(s, 1) = vbLf
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) > 0 Then
        s = s & vbLf
    End If
    NormalizeFinalMarkdown = s
End Function
