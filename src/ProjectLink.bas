Attribute VB_Name = "ProjectLink"
' Links IguanaTeX displays to .tex files of the project folder "<presentation>_iguanatex".
'
' PowerPoint is the source of the code: the code of a display is in its tags (as in IguanaTeX), and
' its .tex file is a copy written by the add-in (when the display is generated or edited, when the
' presentation is saved, at sync). Size, color and fonts stay in the display only.
'   - Each linked display has an ID (tag IGUANATEXID), also written at the top of its file as
'     "% IguanaTeX-ID: <id>", so that a renamed file is still found. The code of the display is
'     the file without that line.
'   - IGUANATEXFILE: name of the file in the project folder (found again by ID if it changed).
'   - "<folder>\.iguanatex\written.tsv": hash of the code the add-in last wrote to each file. It is
'     outside the presentation (Ctrl+Z does not change it) and outside git. A file whose code
'     differs from it was changed outside PowerPoint (or by git): it is never overwritten without
'     asking, and the user can take its code into the display (sync, Edit). A display whose code
'     differs from it (Ctrl+Z, edited while there was no folder) just writes its file again.
'   - IGUANATEXSYNC (version 1.64.0): read only, as the written hash of a display not in written.tsv.
' A display is linked whenever it is generated while the presentation has a project folder:
' new displays get an ID and a file "slideNN_eqMM.tex"; older displays get them when edited; a
' copied display (same ID as its original) gets a new ID and file at its next edit or sync. The
' original is told from its copies by IGUANATEXOWNER ("SlideID:ShapeID" of the linked display),
' which a pasted or duplicated display does not match.
' A missing file is written again (Edit, save, sync).
' Files without an ID are ignored, except when loaded with "Read from file" / "Generate from
' .tex file": that file is then linked to the new display.
' "Sync with .tex folder" (ribbon), and the opening of a presentation, write the files of the
' displays changed in PowerPoint and ask what to do with the files changed outside PowerPoint.
' Windows only (the project folder is found with FileSystemObject); on Mac nothing is linked.
Option Explicit

Private Const TAG_ID As String = "IGUANATEXID"
Private Const TAG_FILE As String = "IGUANATEXFILE"
Private Const TAG_SYNC As String = "IGUANATEXSYNC"
Private Const TAG_OWNER As String = "IGUANATEXOWNER"
Private Const ID_MARK As String = "iguanatex-id:"
Private Const ID_LINE_PREFIX As String = "% IguanaTeX-ID: "
Private Const TAG_FOLDER As String = "IGUANATEXFOLDER"      ' presentation: name of its project folder
Private Const TAG_FOLDER_NO As String = "IGUANATEXFOLDERNO" ' presentation: recorded folder not taken over
Private Const FOLDER_SUFFIX As String = "_iguanatex"
Private Const STATE_DIR As String = ".iguanatex"   ' in the project folder; ignored by git
Private Const UNUSED_DIR As String = "_unused"     ' in the project folder: files no display uses
Private Const STATE_FILE As String = "written.tsv"  ' ID <tab> hash of the code last written to its file

' Set before a generation whose display must be linked to a given ID and file (external editor
' session of a new display, code read from a file); used and cleared by LinkAfterGenerate.
Private PendingLinkID As String
Private PendingLinkFile As String

' Development self-test: answer of the questions (0 = ask the user)
Public LinkTestAnswer As VbMsgBoxResult

#If Mac Then
#Else
Private Type GUID_T
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
#If VBA7 Then
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Function CoCreateGuid Lib "ole32" (ByRef g As GUID_T) As Long
Private mOpenTimer As LongPtr
#Else
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Declare Function CoCreateGuid Lib "ole32" (ByRef g As GUID_T) As Long
Private mOpenTimer As Long
#End If
Private mOpenQueue As Collection
Private mOpenRetries As Long
Private mSyncing As Boolean
Private mRandomized As Boolean
Private mAskingFolder As Boolean
Private mQuietFolder As Boolean ' no question about the folder (export when saving)
#End If

' ---------------------------------------------------------------------------------------------
' Text helpers (all platforms)
' ---------------------------------------------------------------------------------------------

' Code for comparison: LF line ends, no trailing blanks at the end
Public Function NormalizeCode(ByVal s As String) As String
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    Do While Len(s) > 0
        Select Case Right$(s, 1)
            Case vbLf, " ", vbTab: s = Left$(s, Len(s) - 1)
            Case Else: Exit Do
        End Select
    Loop
    NormalizeCode = s
End Function

' 32-bit FNV-1a of the normalized code, as 8 hex digits
Public Function CodeHash(ByVal s As String) As String
    Const TWO32 As Double = 4294967296#
    Dim t As String, i As Long, c As Long
    Dim h As Double, hi As Double, lo As Double
    t = NormalizeCode(s)
    h = 2166136261#
    For i = 1 To Len(t)
        c = AscW(Mid$(t, i, 1)) And &HFFFF&
        hi = Int(h / 65536#)
        lo = h - hi * 65536#
        lo = CLng(lo) Xor c
        h = hi * 65536# + lo
        ' h * 16777619 mod 2^32, with 16777619 = 2^24 + 403 (exact in doubles)
        h = (h - Int(h / 256#) * 256#) * 16777216# + h * 403#
        h = h - Int(h / TWO32) * TWO32
    Next i
    hi = Int(h / 65536#)
    lo = h - hi * 65536#
    CodeHash = Right$("000" & Hex$(CLng(hi)), 4) & Right$("000" & Hex$(CLng(lo)), 4)
End Function

' Finds the "% IguanaTeX-ID: <id>" line. Returns the ID ("" if none); LineStart / NextLine: span of
' the line with its line end
Private Function FindIdLine(ByVal Text As String, ByRef LineStart As Long, ByRef NextLine As Long) As String
    Dim pos As Long, eLf As Long, eCr As Long, eol As Long, nxt As Long
    Dim ln As String, s As String, p As Long
    pos = 1
    Do While pos <= Len(Text)
        eLf = InStr(pos, Text, vbLf)
        eCr = InStr(pos, Text, vbCr)
        eol = eLf
        If eCr > 0 And (eol = 0 Or eCr < eol) Then eol = eCr
        If eol = 0 Then
            ln = Mid$(Text, pos)
            nxt = Len(Text) + 1
        Else
            ln = Mid$(Text, pos, eol - pos)
            nxt = eol + 1
            If Mid$(Text, eol, 2) = vbCrLf Then nxt = eol + 2
        End If
        s = Trim$(Replace(ln, vbTab, " "))
        If Left$(s, 1) = "%" Then
            s = Trim$(Mid$(s, 2))
            If LCase$(Left$(s, Len(ID_MARK))) = ID_MARK Then
                s = Trim$(Mid$(s, Len(ID_MARK) + 1))
                p = InStr(s, " ")
                If p > 0 Then s = Left$(s, p - 1)
                If s <> vbNullString Then
                    LineStart = pos
                    NextLine = nxt
                    FindIdLine = s
                    Exit Function
                End If
            End If
        End If
        pos = nxt
    Loop
    FindIdLine = vbNullString
End Function

' ID written in a file's text ("" if none)
Public Function LinkIDInText(ByVal Text As String) As String
    Dim a As Long, b As Long
    LinkIDInText = FindIdLine(Text, a, b)
End Function

' Code of a file's text: the text without its ID line
Public Function StripLinkHeader(ByVal Text As String) As String
    Dim a As Long, b As Long
    If FindIdLine(Text, a, b) = vbNullString Then
        StripLinkHeader = Text
    Else
        StripLinkHeader = Left$(Text, a - 1) & Mid$(Text, b)
    End If
End Function

' Text of the file of a display: ID line, then the code
Public Function ComposeLinkedText(ByVal LinkID As String, ByVal Code As String) As String
    Dim nl As String
    If InStr(Code, vbCrLf) > 0 Then
        nl = vbCrLf
    ElseIf InStr(Code, vbLf) > 0 Then
        nl = vbLf
    Else
        nl = vbCrLf
    End If
    ComposeLinkedText = ID_LINE_PREFIX & LinkID & nl & Code
End Function

#If Mac Then

' ---------------------------------------------------------------------------------------------
' Mac: no linking
' ---------------------------------------------------------------------------------------------

Public Sub ClearPendingLink()
End Sub

Public Function ResolveCodeForShape(ByVal vSh As Shape, ByVal TagCode As String, ByRef Code As String) As Boolean
    Code = TagCode
    ResolveCodeForShape = True
End Function

Public Sub LinkAfterGenerate(ByVal NewShape As Shape, ByVal oldshape As Shape, ByVal Code As String)
End Sub

Public Function EnsureLinkForEdit(ByVal vSh As Shape, ByVal Code As String) As String
    EnsureLinkForEdit = vbNullString
End Function

Public Function NewLinkedFile(ByVal SlideID As Long, ByVal Code As String, ByRef LinkID As String) As String
    NewLinkedFile = vbNullString
End Function

Public Sub SetPendingLink(ByVal LinkID As String, ByVal FilePath As String)
End Sub

Public Function GetPendingLink(ByRef LinkID As String, ByRef FilePath As String) As Boolean
End Function

Public Function PrepareLinkFromFile(ByVal FilePath As String) As String
    PrepareLinkFromFile = StripLinkHeader(ReadAll(FilePath))
End Function

Public Sub QueueOpenSync(ByVal Pres As Presentation)
End Sub

Public Sub QueueOpenPresentations()
End Sub

Public Sub StopLinkTimers()
End Sub

Public Sub RefreshLinkOwner(ByVal vSh As Shape)
End Sub

Public Sub ExportOnSave(ByVal Pres As Presentation)
End Sub

Public Sub CleanUpProjectFolder(ByVal Pres As Presentation)
    MsgBox "Linking displays to .tex files is only available on Windows."
End Sub

Public Function FindDisplayByLinkID(ByVal Pres As Presentation, ByVal LinkID As String) As Shape
End Function

Public Sub SyncProjectFolder(ByVal Pres As Presentation, ByVal FromRibbon As Boolean)
    If FromRibbon Then MsgBox "Linking displays to .tex files is only available on Windows."
End Sub

#Else

' ---------------------------------------------------------------------------------------------
' Windows
' ---------------------------------------------------------------------------------------------

Private Function Ask(ByVal Prompt As String, ByVal Buttons As VbMsgBoxStyle) As VbMsgBoxResult
    If LinkTestAnswer <> 0 Then
        Ask = LinkTestAnswer
    Else
        Ask = MsgBox(Prompt, Buttons, "IguanaTeX")
    End If
End Function

Public Sub ClearPendingLink()
    PendingLinkID = vbNullString
    PendingLinkFile = vbNullString
End Sub

Public Sub SetPendingLink(ByVal LinkID As String, ByVal FilePath As String)
    PendingLinkID = LinkID
    PendingLinkFile = FilePath
End Sub

' The file a new display will be linked to (set by PrepareLinkFromFile); False if none
Public Function GetPendingLink(ByRef LinkID As String, ByRef FilePath As String) As Boolean
    LinkID = PendingLinkID
    FilePath = PendingLinkFile
    GetPendingLink = (PendingLinkID <> vbNullString And PendingLinkFile <> vbNullString)
End Function

' New ID: 32 hex digits of a GUID (VBA's Rnd has a 24-bit state: only ~16.7 million different IDs)
Private Function NewLinkID() As String
    Dim g As GUID_T, s As String, j As Long
    If CoCreateGuid(g) = 0 Then
        s = Right$("0000000" & Hex$(g.Data1), 8) & Right$("000" & Hex$(g.Data2), 4) & Right$("000" & Hex$(g.Data3), 4)
        For j = 0 To 7
            s = s & Right$("0" & Hex$(g.Data4(j)), 2)
        Next j
        NewLinkID = LCase$(s)
    Else
        NewLinkID = RandomLinkID()
    End If
End Function

' Fallback when no GUID can be made
Private Function RandomLinkID() As String
    If Not mRandomized Then
        Randomize
        mRandomized = True
    End If
    Dim i As Long, s As String
    For i = 1 To 4
        s = s & Right$("000" & Hex$(Int(Rnd * 65536)), 4)
    Next i
    RandomLinkID = LCase$(s)
End Function

' --- Shapes ----------------------------------------------------------------------------------

Private Function ParentSlide(ByVal shp As Object) As Slide
    On Error GoTo Failed
    Dim p As Object, guard As Long
    Set p = shp.Parent
    Do While TypeName(p) <> "Slide"
        Set p = p.Parent
        guard = guard + 1
        If guard > 20 Then Exit Function
    Loop
    Set ParentSlide = p
Failed:
End Function

Private Function ShapeKey(ByVal shp As Shape) As String
    On Error GoTo Failed
    ShapeKey = ParentSlide(shp).SlideID & ":" & shp.Id
    Exit Function
Failed:
    ShapeKey = vbNullString
End Function

' Shapes of a presentation in slide order, group members included (and the group itself)
Private Sub CollectShapes(ByVal Pres As Presentation, col As Collection)
    Dim sld As Slide, shp As Shape, g As Shape
    For Each sld In Pres.Slides
        For Each shp In sld.Shapes
            col.Add shp
            If shp.Type = msoGroup Then
                For Each g In shp.GroupItems
                    col.Add g
                Next g
            End If
        Next shp
    Next sld
End Sub

' Every shape that may carry a display: slides, notes pages, slide masters and their layouts,
' notes and handout masters (group members included)
Private Sub CollectAllShapes(ByVal Pres As Presentation, col As Collection)
    Dim sld As Slide, d As Design, lay As CustomLayout
    CollectShapes Pres, col
    On Error Resume Next
    For Each sld In Pres.Slides
        AddShapesOf sld.NotesPage.Shapes, col
    Next sld
    For Each d In Pres.Designs
        AddShapesOf d.SlideMaster.Shapes, col
        For Each lay In d.SlideMaster.CustomLayouts
            AddShapesOf lay.Shapes, col
        Next lay
    Next d
    AddShapesOf Pres.NotesMaster.Shapes, col
    AddShapesOf Pres.HandoutMaster.Shapes, col
End Sub

Private Sub AddShapesOf(ByVal shps As Object, col As Collection)
    On Error Resume Next
    Dim shp As Shape, g As Shape
    For Each shp In shps
        col.Add shp
        If shp.Type = msoGroup Then
            For Each g In shp.GroupItems
                col.Add g
            Next g
        End If
    Next shp
End Sub

Private Function TagOf(ByVal shp As Shape, ByVal TagName As String) As String
    On Error Resume Next
    TagOf = shp.Tags.item(TagName)
End Function

' Key of the first display (slide order) carrying the ID, "" if none. Except: key to skip.
' Which display is the original when several carry the same ID (copies): the one whose owner tag
' (IGUANATEXOWNER, "SlideID:ShapeID" written when it was linked) is its own key. A pasted or
' duplicated display keeps the tags but gets another key. When none matches (displays linked by
' an older version, or the original was cut and pasted), the first in slide order.
' Returns a map ID -> key of the original, for the displays of a collection (from CollectShapes).
Private Function OriginalKeys(ByVal col As Collection) As Object
    Dim map As Object, exact As Object, v As Variant, id As String, k As String
    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = vbTextCompare
    Set exact = CreateObject("Scripting.Dictionary")
    exact.CompareMode = vbTextCompare
    For Each v In col
        id = TagOf(v, TAG_ID)
        If id <> vbNullString Then
            k = ShapeKey(v)
            If Not map.Exists(id) Then map.Add id, k
            If Not exact.Exists(id) Then
                If TagOf(v, TAG_OWNER) = k And k <> vbNullString Then exact.Add id, k
            End If
        End If
    Next v
    For Each v In exact.Keys
        map(v) = exact(v)
    Next v
    Set OriginalKeys = map
End Function

' Key of the original display carrying the ID ("" if no display carries it)
Private Function OriginalKeyOf(ByVal Pres As Presentation, ByVal LinkID As String) As String
    Dim col As New Collection, map As Object
    CollectShapes Pres, col
    Set map = OriginalKeys(col)
    If map.Exists(LinkID) Then OriginalKeyOf = map(LinkID)
End Function

' The display is the original of its ID: its owner tag follows its current key
Private Sub SetOwner(ByVal vSh As Shape)
    On Error Resume Next
    Dim k As String
    k = ShapeKey(vSh)
    If k <> vbNullString And TagOf(vSh, TAG_OWNER) <> k Then vSh.Tags.Add TAG_OWNER, k
End Sub

' Called by LatexForm.ButtonRun_Click at the end (a regenerated display may have been regrouped)
Public Sub RefreshLinkOwner(ByVal vSh As Shape)
    On Error Resume Next
    If TagOf(vSh, TAG_ID) <> vbNullString Then SetOwner vSh
End Sub

' First display (slide order) carrying the ID, Nothing if none. Except: key to skip.
Private Function FirstShapeWithID(ByVal Pres As Presentation, ByVal LinkID As String, Optional ByVal Except As String = vbNullString) As Shape
    Dim col As New Collection, v As Variant
    CollectShapes Pres, col
    For Each v In col
        If TagOf(v, TAG_ID) = LinkID Then
            If ShapeKey(v) <> Except Then
                Set FirstShapeWithID = v
                Exit Function
            End If
        End If
    Next v
End Function

Private Function FindShapeByID(ByVal Pres As Presentation, ByVal SlideID As Long, ByVal LinkID As String) As Shape
    On Error GoTo Failed
    Dim sld As Slide, shp As Shape, g As Shape
    Set sld = Pres.Slides.FindBySlideID(SlideID)
    For Each shp In sld.Shapes
        If TagOf(shp, TAG_ID) = LinkID Then Set FindShapeByID = shp: Exit Function
        If shp.Type = msoGroup Then
            For Each g In shp.GroupItems
                If TagOf(g, TAG_ID) = LinkID Then Set FindShapeByID = g: Exit Function
            Next g
        End If
    Next shp
Failed:
End Function

' Display carrying the ID in a presentation (Nothing if none)
Public Function FindDisplayByLinkID(ByVal Pres As Presentation, ByVal LinkID As String) As Shape
    If LinkID = vbNullString Then Exit Function
    Dim col As New Collection, v As Variant
    CollectShapes Pres, col
    For Each v In col
        If TagOf(v, TAG_ID) = LinkID Then
            Set FindDisplayByLinkID = v
            Exit Function
        End If
    Next v
End Function

Private Function PresentationOf(ByVal shp As Shape) As Presentation
    On Error GoTo Failed
    Set PresentationOf = ParentSlide(shp).Parent
    Exit Function
Failed:
    Set PresentationOf = ActivePresentation
End Function

' --- Files -----------------------------------------------------------------------------------

' Names of the .tex files of a folder (FileSystemObject: Dir garbles names with non-ANSI characters)
Private Function TexFileNames(ByVal Folder As String) As Collection
    Dim names As New Collection, fs As Object, f As Object
    Set TexFileNames = names
    On Error GoTo Done
    Set fs = CreateObject("Scripting.FileSystemObject")
    For Each f In fs.GetFolder(Left$(Folder, Len(Folder) - 1)).Files
        If LCase$(fs.GetExtensionName(f.Name)) = "tex" Then names.Add f.Name
    Next f
Done:
End Function

' Map ID -> file name (first file with that ID) of the .tex files of a folder
Private Function ScanFolder(ByVal Folder As String) As Object
    Dim map As Object, v As Variant, id As String
    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = vbTextCompare
    On Error Resume Next
    For Each v In TexFileNames(Folder)
        id = LinkIDInText(ReadAll(Folder & v))
        If id <> vbNullString Then
            If Not map.Exists(id) Then map.Add id, CStr(v)
        End If
    Next v
    Set ScanFolder = map
End Function

' Full path of the file linked to a display, "" if there is none. Map: from ScanFolder, made if needed.
Private Function LinkedFilePath(ByVal vSh As Shape, ByVal Folder As String, map As Object) As String
    Dim id As String, fn As String
    id = TagOf(vSh, TAG_ID)
    If id = vbNullString Then Exit Function
    fn = TagOf(vSh, TAG_FILE)
    If fn <> vbNullString Then
        If FileExists(Folder & fn) Then
            If StrComp(LinkIDInText(ReadAll(Folder & fn)), id, vbTextCompare) = 0 Then
                LinkedFilePath = Folder & fn
                Exit Function
            End If
        End If
    End If
    If map Is Nothing Then Set map = ScanFolder(Folder)
    If map.Exists(id) Then
        LinkedFilePath = Folder & map(id)
        Exit Function
    End If
    ' No file has the ID: when the file of the display lost its ID line (removed in the editor),
    ' it is still the display's file: write the ID line again (the code is kept as it is)
    If fn <> vbNullString Then
        If FileExists(Folder & fn) Then
            Dim Text As String
            Text = ReadAll(Folder & fn)
            If LinkIDInText(Text) = vbNullString Then
                ' (not recorded as written: the code in it may have been changed outside PowerPoint)
                If WriteLinkedFile(Folder & fn, id, Text, False) Then
                    map(id) = fn
                    LinkedFilePath = Folder & fn
                End If
            End If
        End If
    End If
End Function

' "slideNN_eqMM.tex" not used yet in the folder (name only)
Private Function NewAutoFileName(ByVal Folder As String, ByVal SlideIndex As Long) As String
    Dim base As String, n As Long
    If SlideIndex > 0 Then base = "slide" & Format$(SlideIndex, "00") & "_eq" Else base = "eq"
    n = 1
    Do While FileExists(Folder & base & Format$(n, "00") & ".tex")
        n = n + 1
    Loop
    NewAutoFileName = base & Format$(n, "00") & ".tex"
End Function

' Writes the file of a display (ID line + code). Record: remember the code as written by the add-in.
Private Function WriteLinkedFile(ByVal FullPath As String, ByVal LinkID As String, ByVal Code As String, _
                                 Optional ByVal Record As Boolean = True) As Boolean
    On Error GoTo Failed
    Dim Folder As String, fn As String
    Folder = Left$(FullPath, InStrRev(FullPath, PathSep))
    fn = Mid$(FullPath, Len(Folder) + 1)
    WriteToFile Folder, Left$(fn, Len(fn) - 4), ".tex", ComposeLinkedText(LinkID, Code)
    ExtEditFileWrittenByAddin FullPath
    If Record Then SetWritten Folder, LinkID, CodeHash(Code)
    WriteLinkedFile = True
    Exit Function
Failed:
    WriteLinkedFile = False
End Function

Private Sub SetLinkTags(ByVal vSh As Shape, ByVal LinkID As String, ByVal FullPath As String, ByVal Code As String)
    With vSh.Tags
        .Add TAG_ID, LinkID
        .Add TAG_FILE, Mid$(FullPath, InStrRev(FullPath, PathSep) + 1)
    End With
    SetOwner vSh
    ' The file has this code now
    SetWritten Left$(FullPath, InStrRev(FullPath, PathSep)), LinkID, CodeHash(Code)
End Sub

' --- What the add-in last wrote ----------------------------------------------------------------

Private Function StateFolder(ByVal Folder As String) As String
    StateFolder = Folder & STATE_DIR & PathSep
End Function

' Map ID -> hash of the code last written by the add-in to the file of that ID
Private Function LoadWritten(ByVal Folder As String) As Object
    Dim d As Object, ln As Variant, p As Long, t As String
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    On Error Resume Next
    t = Replace(ReadAll(StateFolder(Folder) & STATE_FILE), vbCr, vbNullString)
    For Each ln In Split(t, vbLf)
        p = InStr(ln, vbTab)
        If p > 1 Then d(Left$(ln, p - 1)) = Mid$(ln, p + 1)
    Next ln
    Set LoadWritten = d
End Function

Private Sub SaveWritten(ByVal Folder As String, ByVal d As Object)
    On Error Resume Next
    Dim fs As Object, k As Variant, s As String
    For Each k In d.Keys
        s = s & k & vbTab & d(k) & vbLf
    Next k
    Set fs = CreateObject("Scripting.FileSystemObject")
    If s = vbNullString Then
        ' Nothing left: empty the file if there is one
        If fs.FileExists(StateFolder(Folder) & STATE_FILE) Then fs.CreateTextFile(StateFolder(Folder) & STATE_FILE, True).Close
        Exit Sub
    End If
    If Not fs.FolderExists(Folder & STATE_DIR) Then
        fs.CreateFolder Folder & STATE_DIR
        WriteToFile StateFolder(Folder), ".gitignore", vbNullString, "# IguanaTeX: what the add-in last wrote (local state)" & vbLf & "*" & vbLf
    End If
    WriteToFile StateFolder(Folder), Left$(STATE_FILE, InStrRev(STATE_FILE, ".") - 1), Mid$(STATE_FILE, InStrRev(STATE_FILE, ".")), s
End Sub

Private Sub SetWritten(ByVal Folder As String, ByVal LinkID As String, ByVal Hash As String)
    Dim d As Object
    Set d = LoadWritten(Folder)
    If d.Exists(LinkID) Then
        If d(LinkID) = Hash Then Exit Sub
    End If
    d(LinkID) = Hash
    SaveWritten Folder, d
End Sub

' Hash of the code last written to the file of a display ("" if unknown). Written: from LoadWritten.
Private Function WrittenHashOf(ByVal vSh As Shape, ByVal Written As Object) As String
    Dim id As String
    id = TagOf(vSh, TAG_ID)
    If Written.Exists(id) Then
        WrittenHashOf = Written(id)
    Else
        WrittenHashOf = TagOf(vSh, TAG_SYNC) ' linked by version 1.64.0
    End If
End Function

' Code of a display's file was changed outside PowerPoint: it differs from what the add-in last
' wrote and from the display (FileHash, DisplayHash: CodeHash of each)
Private Function ChangedOutside(ByVal vSh As Shape, ByVal Written As Object, ByVal FileHash As String, ByVal DisplayHash As String) As Boolean
    If FileHash = DisplayHash Then Exit Function
    ChangedOutside = (FileHash <> WrittenHashOf(vSh, Written))
End Function

' Writes a new linked file for a new display on a slide; returns its path ("" if no project folder)
Public Function NewLinkedFile(ByVal SlideID As Long, ByVal Code As String, ByRef LinkID As String) As String
    On Error GoTo Failed
    Dim Folder As String, idx As Long
    Folder = ProjectTexFolder()
    If Folder = vbNullString Then Exit Function
    idx = ActivePresentation.Slides.FindBySlideID(SlideID).SlideIndex
    LinkID = NewLinkID()
    NewLinkedFile = Folder & NewAutoFileName(Folder, idx)
    If Not WriteLinkedFile(NewLinkedFile, LinkID, Code) Then NewLinkedFile = vbNullString
    Exit Function
Failed:
    NewLinkedFile = vbNullString
End Function

' --- Project folder of a renamed or copied presentation ----------------------------------------
' The presentation remembers the name of its project folder (tag IGUANATEXFOLDER). When it has
' no folder of its own name but the remembered one is next to it, it was renamed (no presentation
' of that folder's name any more: the folder is renamed) or saved under another name (that
' presentation still exists: the folder is copied, so that both keep their own files); after asking.

Private Function PresTag(ByVal Pres As Presentation, ByVal TagName As String) As String
    On Error Resume Next
    PresTag = Pres.Tags.item(TagName)
End Function

' Called when the presentation's own folder is found or made
Public Sub RecordProjectFolder(ByVal Pres As Presentation, ByVal FolderName As String)
    On Error Resume Next
    If StrComp(PresTag(Pres, TAG_FOLDER), FolderName, vbTextCompare) <> 0 Then Pres.Tags.Add TAG_FOLDER, FolderName
    If PresTag(Pres, TAG_FOLDER_NO) <> vbNullString Then Pres.Tags.Delete TAG_FOLDER_NO
End Sub

' Presentation file "<Base>.pptx" (or another PowerPoint extension) in a folder, "" if none
Private Function PresentationFileNamed(ByVal Folder As String, ByVal Base As String) As String
    Dim ext As Variant
    For Each ext In Array(".pptx", ".pptm", ".ppt", ".ppsx", ".ppsm", ".pps", ".potx", ".potm", ".pot")
        If FileExists(Folder & Base & ext) Then
            PresentationFileNamed = Base & ext
            Exit Function
        End If
    Next ext
End Function

' PresPath: folder of the presentation (trailing separator); OwnName: "<presentation name>_iguanatex",
' which does not exist. Returns that folder (trailing separator) once the remembered folder has
' been renamed or copied to it, "" otherwise.
Public Function TakeOverRecordedFolder(ByVal Pres As Presentation, ByVal PresPath As String, ByVal OwnName As String) As String
    Dim Stage As String
    On Error GoTo Failed
    If mAskingFolder Or mQuietFolder Then Exit Function ' called again while asking (timers), or saving
    Dim Recorded As String
    Recorded = PresTag(Pres, TAG_FOLDER)
    If Recorded = vbNullString Or StrComp(Recorded, OwnName, vbTextCompare) = 0 Then Exit Function
    If InStr(Recorded, "\") > 0 Or InStr(Recorded, "/") > 0 Then Exit Function
    If LCase$(Right$(Recorded, Len(FOLDER_SUFFIX))) <> FOLDER_SUFFIX Then Exit Function
    If StrComp(PresTag(Pres, TAG_FOLDER_NO), Recorded, vbTextCompare) = 0 Then Exit Function ' answered No before

    Dim fs As Object, OldFolder As String, NewFolder As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    OldFolder = PresPath & Recorded
    NewFolder = PresPath & OwnName
    If Not fs.FolderExists(OldFolder) Or fs.FolderExists(NewFolder) Then Exit Function

    Dim Original As String, Answer As VbMsgBoxResult
    Original = PresentationFileNamed(PresPath, Left$(Recorded, Len(Recorded) - Len(FOLDER_SUFFIX)))
    mAskingFolder = True
    If Original = vbNullString Then
        Answer = Ask("""" & Pres.Name & """ was renamed: its .tex files are in the folder" & vbNewLine & _
                     OldFolder & vbNewLine & vbNewLine & _
                     "Rename that folder to """ & OwnName & """?" & vbNewLine & vbNewLine & _
                     "Yes: rename it (the displays stay linked to their files; close the files of that folder in your editor first)" & vbNewLine & _
                     "No: do not use that folder for this presentation", vbYesNo Or vbQuestion)
        If Answer = vbYes Then
            Stage = "rename"
            fs.MoveFolder OldFolder, NewFolder
            ExtEditFolderRenamed OldFolder & PathSep, NewFolder & PathSep
        End If
    Else
        Answer = Ask("""" & Pres.Name & """ is a copy of """ & Original & """ (Save As): its .tex files are in the folder of that presentation" & vbNewLine & _
                     OldFolder & vbNewLine & vbNewLine & _
                     "Copy that folder as """ & OwnName & """ for this presentation?" & vbNewLine & vbNewLine & _
                     "Yes: copy it (each presentation keeps its own files)" & vbNewLine & _
                     "No: do not use that folder for this presentation", vbYesNo Or vbQuestion)
        If Answer = vbYes Then
            Stage = "copy"
            fs.CopyFolder OldFolder, NewFolder
        End If
    End If
    mAskingFolder = False

    If Answer = vbYes Then
        RecordProjectFolder Pres, OwnName
        TakeOverRecordedFolder = NewFolder & PathSep
    Else
        Pres.Tags.Add TAG_FOLDER_NO, Recorded ' not asked again for this folder
    End If
    Exit Function
Failed:
    mAskingFolder = False
    TakeOverRecordedFolder = vbNullString
    If Stage <> vbNullString Then
        MsgBox "Could not " & Stage & " the folder" & vbNewLine & OldFolder & vbNewLine & _
               "(a file in it may be open in another program): " & Err.Description & vbNewLine & vbNewLine & _
               "You will be asked again next time.", vbExclamation, "IguanaTeX"
    End If
End Function

' --- Which code to use -------------------------------------------------------------------------

' Code to edit or regenerate a display with: the display's (PowerPoint is the source), unless its
' file was changed outside PowerPoint: then the user chooses. Returns False if the user cancels.
Public Function ResolveCodeForShape(ByVal vSh As Shape, ByVal TagCode As String, ByRef Code As String) As Boolean
    ResolveCodeForShape = True
    Code = TagCode
    On Error GoTo Done
    Dim LinkID As String
    LinkID = TagOf(vSh, TAG_ID)
    If LinkID = vbNullString Then Exit Function
    Dim Folder As String, path As String, map As Object, orig As String
    Folder = ProjectTexFolderFor(PresentationOf(vSh), False)
    If Folder = vbNullString Then Exit Function
    orig = OriginalKeyOf(PresentationOf(vSh), LinkID)
    If orig <> vbNullString And orig <> ShapeKey(vSh) Then Exit Function ' a copy: the file is its original's
    path = LinkedFilePath(vSh, Folder, map)
    If path = vbNullString Then Exit Function

    Dim FileCode As String
    FileCode = StripLinkHeader(ReadAll(path))
    If Not ChangedOutside(vSh, LoadWritten(Folder), CodeHash(FileCode), CodeHash(TagCode)) Then Exit Function
    Select Case Ask("The file of this display was changed outside PowerPoint:" & vbNewLine & _
                    path & vbNewLine & vbNewLine & _
                    "Yes: use the code of the file" & vbNewLine & _
                    "No: use the code of the display (the file will be overwritten)" & vbNewLine & _
                    "Cancel: do nothing", vbYesNoCancel Or vbQuestion)
        Case vbYes: Code = FileCode
        Case vbNo
        Case Else: ResolveCodeForShape = False
    End Select
Done:
End Function

' --- Linking a generated display -------------------------------------------------------------

' Called by LatexForm.ButtonRun_Click once the new display has its tags (OldShape: the display
' it replaces, or Nothing). Gives the display its ID, file and sync hash, and writes the file
' when its code differs.
Public Sub LinkAfterGenerate(ByVal NewShape As Shape, ByVal oldshape As Shape, ByVal Code As String)
    On Error GoTo Done
    Dim OldID As String, OldFile As String, OldSync As String
    If Not oldshape Is Nothing Then
        OldID = TagOf(oldshape, TAG_ID)
        OldFile = TagOf(oldshape, TAG_FILE)
        OldSync = TagOf(oldshape, TAG_SYNC)
    End If

    Dim Folder As String
    Folder = ProjectTexFolder()
    If Folder = vbNullString Then
        ' No project folder (now): keep the link of the display as it was
        If OldID <> vbNullString Then
            NewShape.Tags.Add TAG_ID, OldID
            If OldFile <> vbNullString Then NewShape.Tags.Add TAG_FILE, OldFile
            If OldSync <> vbNullString Then NewShape.Tags.Add TAG_SYNC, OldSync
        End If
        GoTo Done
    End If

    Dim Pres As Presentation, LinkID As String, path As String, map As Object, OldKey As String
    Set Pres = PresentationOf(NewShape)
    If Not oldshape Is Nothing Then OldKey = ShapeKey(oldshape)

    If PendingLinkID <> vbNullString Then
        LinkID = PendingLinkID
        path = PendingLinkFile
        ' ID already used by another display: this one gets a new ID. It keeps the file, written
        ' again with the new ID, unless that file is the other display's own (a file copied in
        ' Explorer has the ID of its original but is not the original's file).
        Dim Other As Shape
        Set Other = FirstShapeWithID(Pres, LinkID, OldKey)
        If Not Other Is Nothing Then
            LinkID = vbNullString
            If StrComp(LinkedFilePath(Other, Folder, map), path, vbTextCompare) = 0 Then path = vbNullString
        End If
    ElseIf OldID <> vbNullString Then
        LinkID = OldID
        ' A copy of another display (same ID, not the original): give it its own ID and file
        Dim orig As String
        orig = OriginalKeyOf(Pres, LinkID)
        If orig <> vbNullString And orig <> OldKey Then
            LinkID = vbNullString
        Else
            path = LinkedFilePath(oldshape, Folder, map)
        End If
    End If
    If LinkID = vbNullString Then LinkID = NewLinkID()
    If path = vbNullString Then path = Folder & NewAutoFileName(Folder, ParentSlide(NewShape).SlideIndex)

    Dim Existing As String
    Existing = vbNullString
    If FileExists(path) Then Existing = ReadAll(path)
    If Existing = vbNullString Or StrComp(LinkIDInText(Existing), LinkID, vbTextCompare) <> 0 _
       Or NormalizeCode(StripLinkHeader(Existing)) <> NormalizeCode(Code) Then
        If Not WriteLinkedFile(path, LinkID, Code) Then GoTo Done
    End If
    SetLinkTags NewShape, LinkID, path, Code
Done:
    ClearPendingLink
End Sub

' --- Edit with the external editor -----------------------------------------------------------

' File to open in the external editor for a display ("" when the presentation has no project
' folder): its linked file, written again from Code when it is missing or when Code is newer;
' the display gets an ID (a new one if it is a copy) and a file when it has none.
Public Function EnsureLinkForEdit(ByVal vSh As Shape, ByVal Code As String) As String
    On Error GoTo Failed
    Dim Folder As String
    Folder = ProjectTexFolder()
    If Folder = vbNullString Then Exit Function
    If Code = vbNullString Then Code = vSh.AlternativeText

    Dim Pres As Presentation, LinkID As String, path As String, map As Object, orig As String
    Set Pres = PresentationOf(vSh)
    LinkID = TagOf(vSh, TAG_ID)
    If LinkID <> vbNullString Then
        orig = OriginalKeyOf(Pres, LinkID)
        If orig <> vbNullString And orig <> ShapeKey(vSh) Then LinkID = vbNullString ' a copy
    End If
    If LinkID <> vbNullString Then path = LinkedFilePath(vSh, Folder, map)

    If LinkID = vbNullString Then LinkID = NewLinkID()
    If path = vbNullString Then
        path = Folder & NewAutoFileName(Folder, ParentSlide(vSh).SlideIndex)
        If Not WriteLinkedFile(path, LinkID, Code) Then GoTo Failed
        SetLinkTags vSh, LinkID, path, Code
    ElseIf NormalizeCode(StripLinkHeader(ReadAll(path))) <> NormalizeCode(Code) Then
        ' Code is the display's (PowerPoint is the source), or the file's when the user chose it
        ' (ResolveCodeForShape): the file gets it
        If Not WriteLinkedFile(path, LinkID, Code) Then GoTo Failed
        SetLinkTags vSh, LinkID, path, Code
    Else
        vSh.Tags.Add TAG_FILE, Mid$(path, InStrRev(path, PathSep) + 1)
    End If
    SetOwner vSh
    EnsureLinkForEdit = path
    Exit Function
Failed:
    EnsureLinkForEdit = vbNullString
End Function

' --- Read from file --------------------------------------------------------------------------

' Code of a .tex file for the LaTeX window. When the file is in the project folder, the display
' generated from it is linked to it (the ID line is added to the file if needed).
Public Function PrepareLinkFromFile(ByVal FilePath As String) As String
    Dim Text As String
    Text = ReadAll(FilePath)
    PrepareLinkFromFile = StripLinkHeader(Text)
    ClearPendingLink
    On Error GoTo Done
    Dim Folder As String
    Folder = ProjectTexFolder()
    If Folder = vbNullString Then GoTo Done
    If StrComp(Left$(FilePath, InStrRev(FilePath, PathSep)), Folder, vbTextCompare) <> 0 Then GoTo Done
    Dim LinkID As String
    LinkID = LinkIDInText(Text)
    If LinkID = vbNullString Then LinkID = NewLinkID()
    SetPendingLink LinkID, FilePath
Done:
End Function

' --- Sync with the folder --------------------------------------------------------------------

' On opening a presentation: sync once its window is ready
Public Sub QueueOpenSync(ByVal Pres As Presentation)
    On Error GoTo Failed
    If Pres.path = vbNullString Then Exit Sub
    If mOpenQueue Is Nothing Then Set mOpenQueue = New Collection
    mOpenQueue.Add Pres.FullName
    If mOpenTimer = 0 Then mOpenTimer = SetTimer(0, 0, 1500, AddressOf OpenSyncTimerProc)
Failed:
End Sub

' When the add-in is unloaded: no timer may call back into its unloaded code
Public Sub StopLinkTimers()
    On Error Resume Next
    If mOpenTimer <> 0 Then KillTimer 0, mOpenTimer
    mOpenTimer = 0
    Set mOpenQueue = Nothing
    mOpenRetries = 0
End Sub

' When the add-in is loaded: the presentations already open (PowerPoint started by opening a file)
Public Sub QueueOpenPresentations()
    On Error Resume Next
    Dim p As Presentation
    For Each p In Application.Presentations
        QueueOpenSync p
    Next p
End Sub

#If VBA7 Then
Private Sub OpenSyncTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
#Else
Private Sub OpenSyncTimerProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
#End If
    On Error Resume Next
    KillTimer 0, idEvent
    mOpenTimer = 0
    If mSyncing Or VBA.UserForms.count > 0 Then
        ' busy: try again later
        mOpenTimer = SetTimer(0, 0, 3000, AddressOf OpenSyncTimerProc)
        Exit Sub
    End If
    Dim q As Collection, v As Variant, p As Presentation, Waiting As Collection, i As Long
    Set q = mOpenQueue
    Set mOpenQueue = Nothing
    If q Is Nothing Then Exit Sub
    Set Waiting = New Collection
    For Each v In q
        If Not IsQueuedBefore(Waiting, CStr(v)) Then
            Set p = Nothing
            For i = 1 To Application.Presentations.count
                If StrComp(Application.Presentations(i).FullName, CStr(v), vbTextCompare) = 0 Then
                    Set p = Application.Presentations(i)
                    Exit For
                End If
            Next i
            If Not p Is Nothing Then
                If p.Windows.count > 0 Then
                    p.Windows(1).Activate
                    SyncProjectFolder p, False
                Else
                    Waiting.Add CStr(v) ' window not ready yet
                End If
            End If
            Waiting.Add "|done|" & CStr(v)
        End If
    Next v
    ' Presentations whose window is not shown yet: try again a few times
    mOpenRetries = mOpenRetries + 1
    If mOpenRetries <= 10 Then
        For Each v In Waiting
            If Left$(v, 6) <> "|done|" Then
                If mOpenQueue Is Nothing Then Set mOpenQueue = New Collection
                mOpenQueue.Add CStr(v)
            End If
        Next v
        If Not mOpenQueue Is Nothing Then mOpenTimer = SetTimer(0, 0, 2000, AddressOf OpenSyncTimerProc)
    End If
    If mOpenQueue Is Nothing Then mOpenRetries = 0
End Sub

' Already handled in this round (queued twice: add-in loading and open event)
Private Function IsQueuedBefore(ByVal Handled As Collection, ByVal FullName As String) As Boolean
    Dim v As Variant
    For Each v In Handled
        If StrComp(CStr(v), "|done|" & FullName, vbTextCompare) = 0 Then IsQueuedBefore = True: Exit Function
    Next v
End Function

Private Function IsFormLoaded(ByVal FormName As String) As Boolean
    Dim f As Object
    For Each f In VBA.UserForms
        If StrComp(f.Name, FormName, vbTextCompare) = 0 Then IsFormLoaded = True: Exit Function
    Next f
End Function

Private Function SelectDisplay(ByVal shp As Shape) As Boolean
    On Error GoTo Failed
    ActiveWindow.ViewType = ppViewNormal
    ActiveWindow.View.GotoSlide ParentSlide(shp).SlideIndex
    ActiveWindow.Panes(2).Activate
    shp.Select
    SelectDisplay = True
    Exit Function
Failed:
    SelectDisplay = False
End Function

Private Function RegenerateWithCode(ByVal shp As Shape, ByVal Code As String) As Boolean
    On Error GoTo Failed
    If Not SelectDisplay(shp) Then Exit Function
    Load LatexForm
    LatexForm.RetrieveOldShapeInfo shp, Code
    LatexForm.ButtonRun_Click
    RegenerateWithCode = Not IsFormLoaded("LatexForm") ' the form unloads itself on success
    If IsFormLoaded("LatexForm") Then Unload LatexForm
    Exit Function
Failed:
    If IsFormLoaded("LatexForm") Then Unload LatexForm
    RegenerateWithCode = False
End Function

' Writes the code of the linked displays to their files (PowerPoint is the source): files of
' displays changed in PowerPoint (or by Ctrl+Z), missing files, copied displays (own ID and file).
' A file changed outside PowerPoint is not overwritten: added to Outside (Array(SlideID, ID, path)).
' Quick (saving): a display unchanged since its file was last written is not checked further.
Private Sub UpdateFiles(ByVal Pres As Presentation, ByVal Folder As String, ByVal Quick As Boolean, ByVal Outside As Collection, _
                        ByRef nLinked As Long, ByRef nWritten As Long, ByRef nCopies As Long)
    Dim col As New Collection, v As Variant, shp As Shape, map As Object, origs As Object, Written As Object
    Dim LinkID As String, path As String, TagCode As String, fn As String, fh As String, sh As String
    CollectShapes Pres, col
    Set origs = OriginalKeys(col) ' ID -> key of the original display (the others are copies)
    Set Written = LoadWritten(Folder)
    For Each v In col
        Set shp = v
        LinkID = TagOf(shp, TAG_ID)
        TagCode = TagOf(shp, "LATEXADDIN")
        If LinkID <> vbNullString And TagCode <> vbNullString Then
            nLinked = nLinked + 1
            sh = CodeHash(TagCode)
            If ShapeKey(shp) <> origs(LinkID) Then
                ' Copy of another display: its own ID and file
                LinkID = NewLinkID()
                path = Folder & NewAutoFileName(Folder, ParentSlide(shp).SlideIndex)
                If WriteLinkedFile(path, LinkID, TagCode) Then
                    SetLinkTags shp, LinkID, path, TagCode
                    nCopies = nCopies + 1
                End If
            Else
                SetOwner shp
                fn = TagOf(shp, TAG_FILE)
                If Quick And fn <> vbNullString And sh = WrittenHashOf(shp, Written) Then
                    If FileExists(Folder & fn) Then GoTo NextShape ' not changed in PowerPoint since written
                End If
                path = LinkedFilePath(shp, Folder, map)
                If path = vbNullString Then
                    ' No file (deleted): written again, under its former name if it is free
                    If fn <> vbNullString And Not FileExists(Folder & fn) Then
                        path = Folder & fn
                    Else
                        path = Folder & NewAutoFileName(Folder, ParentSlide(shp).SlideIndex)
                    End If
                    If WriteLinkedFile(path, LinkID, TagCode) Then
                        SetLinkTags shp, LinkID, path, TagCode
                        nWritten = nWritten + 1
                    End If
                Else
                    If StrComp(fn, Mid$(path, Len(Folder) + 1), vbBinaryCompare) <> 0 Then shp.Tags.Add TAG_FILE, Mid$(path, Len(Folder) + 1)
                    fh = CodeHash(StripLinkHeader(ReadAll(path)))
                    If fh = sh Then
                        If WrittenHashOf(shp, Written) <> sh Then SetWritten Folder, LinkID, sh
                    ElseIf ChangedOutside(shp, Written, fh, sh) Then
                        Outside.Add Array(ParentSlide(shp).SlideID, LinkID, path)
                    ElseIf WriteLinkedFile(path, LinkID, TagCode) Then
                        nWritten = nWritten + 1 ' changed in PowerPoint (or Ctrl+Z): the file follows
                    End If
                End If
            End If
        End If
NextShape:
    Next v
End Sub

' Before a presentation is saved: its files get the code of PowerPoint (no question asked; files
' changed outside PowerPoint are left as they are)
Public Sub ExportOnSave(ByVal Pres As Presentation)
    If mSyncing Then Exit Sub
    mSyncing = True
    On Error GoTo Done
    Dim Folder As String
    mQuietFolder = True
    Folder = ProjectTexFolderFor(Pres, False)
    mQuietFolder = False
    If Folder = vbNullString Then GoTo Done
    Dim Outside As New Collection, nLinked As Long, nWritten As Long, nCopies As Long
    UpdateFiles Pres, Folder, True, Outside, nLinked, nWritten, nCopies
Done:
    mQuietFolder = False
    mSyncing = False
End Sub

' Writes the files of the displays changed in PowerPoint, and asks what to do with the files
' changed outside PowerPoint: regenerate their displays from them, or overwrite them.
' FromRibbon: also report when there is nothing to ask.
Public Sub SyncProjectFolder(ByVal Pres As Presentation, ByVal FromRibbon As Boolean)
    If mSyncing Then Exit Sub
    mSyncing = True
    On Error GoTo Done

    Dim Folder As String
    Folder = ProjectTexFolderFor(Pres, False)
    If Folder = vbNullString Then
        If FromRibbon Then MsgBox "This presentation has no project folder (""" & _
            BaseNameOf(Pres.Name) & "_iguanatex"" next to it), so its displays are not linked to .tex files.", vbInformation, "IguanaTeX"
        GoTo Done
    End If

    Dim Outside As New Collection, nLinked As Long, nWritten As Long, nCopies As Long
    UpdateFiles Pres, Folder, False, Outside, nLinked, nWritten, nCopies

    If Outside.count = 0 Then
        If FromRibbon Then
            MsgBox nLinked & " display(s) linked to .tex files in" & vbNewLine & Folder & vbNewLine & vbNewLine & _
                   "No file was changed outside PowerPoint." & _
                   IIf(nWritten > 0, vbNewLine & nWritten & " file(s) written with the code of PowerPoint.", "") & _
                   IIf(nCopies > 0, vbNewLine & nCopies & " copied display(s) got a file of their own.", ""), _
                   vbInformation, "IguanaTeX"
        End If
        GoTo Done
    End If

    Dim ToDo As New Collection, item As Variant, shp As Shape
    Select Case Ask(Outside.count & " .tex file(s) of """ & Pres.Name & """ were changed outside PowerPoint." & vbNewLine & vbNewLine & _
                    "Yes: regenerate their displays from the files" & vbNewLine & _
                    "No: keep the code of PowerPoint and overwrite the files" & vbNewLine & _
                    "Cancel: leave them as they are (you will be asked again)", vbYesNoCancel Or vbQuestion)
        Case vbYes
            For Each item In Outside: ToDo.Add item: Next item
        Case vbNo
            For Each item In Outside
                Set shp = FindShapeByID(Pres, item(0), item(1))
                If Not shp Is Nothing Then WriteLinkedFile item(2), item(1), TagOf(shp, "LATEXADDIN")
            Next item
    End Select
    If ToDo.count = 0 Then GoTo Done

    ' Regenerate, with the progress window of "Regenerate selection"
    RegenerateContinue = True
    RegenerateForm.LabelSlideNumber.Caption = 1
    RegenerateForm.LabelTotalSlideNumber.Caption = 1
    RegenerateForm.LabelShapeNumber.Caption = 0
    RegenerateForm.LabelTotalShapeNumberOnSlide.Caption = ToDo.count
    RegenerateForm.Show False
    Dim nFailed As Long
    For Each item In ToDo
        If Not RegenerateContinue Then Exit For
        RegenerateForm.LabelShapeNumber.Caption = RegenerateForm.LabelShapeNumber.Caption + 1
        DoEvents
        Set shp = FindShapeByID(Pres, item(0), item(1))
        If shp Is Nothing Then
            nFailed = nFailed + 1
        ElseIf Not RegenerateWithCode(shp, StripLinkHeader(ReadAll(CStr(item(2))))) Then
            nFailed = nFailed + 1
        End If
    Next item
    If IsFormLoaded("RegenerateForm") Then Unload RegenerateForm
    If nFailed > 0 Then
        MsgBox nFailed & " display(s) could not be regenerated from their file (see the LaTeX errors).", vbExclamation, "IguanaTeX"
    End If
Done:
    mSyncing = False
End Sub

' --- Clean up the folder ------------------------------------------------------------------------

' Moves the .tex files that no display of the presentation uses to "<folder>\_unused", after
' asking: files with an ID line whose ID no display carries (display deleted, new display never
' generated), or whose ID is carried by a display linked to another file (copied in Explorer).
' Not moved: files without an ID line (templates, preambles...), files open in the external editor.
' Displays are looked for on slides, notes pages and masters.
Public Sub CleanUpProjectFolder(ByVal Pres As Presentation)
    If mSyncing Then Exit Sub
    mSyncing = True
    On Error GoTo Failed

    Dim Folder As String
    Folder = ProjectTexFolderFor(Pres, False)
    If Folder = vbNullString Then
        MsgBox "This presentation has no project folder (""" & BaseNameOf(Pres.Name) & "_iguanatex"" next to it).", vbInformation, "IguanaTeX"
        GoTo Done
    End If

    ' Files of the displays, and IDs carried by a display
    Dim col As New Collection, v As Variant, map As Object, Used As Object, UsedIDs As Object, id As String, path As String
    Set Used = CreateObject("Scripting.Dictionary")
    Used.CompareMode = vbTextCompare
    Set UsedIDs = CreateObject("Scripting.Dictionary")
    UsedIDs.CompareMode = vbTextCompare
    CollectAllShapes Pres, col
    For Each v In col
        id = TagOf(v, TAG_ID)
        If id <> vbNullString Then
            UsedIDs(id) = True
            path = LinkedFilePath(v, Folder, map)
            If path <> vbNullString Then Used(path) = True
        End If
    Next v

    Dim Unused As New Collection, List As String, n As Long
    For Each v In TexFileNames(Folder)
        path = Folder & v
        If Not Used.Exists(path) And Not ExtEditIsWatched(path) Then
            If LinkIDInText(ReadAll(path)) <> vbNullString Then
                Unused.Add CStr(v)
                n = n + 1
                If n <= 15 Then List = List & "  " & v & vbNewLine
            End If
        End If
    Next v
    If n > 15 Then List = List & "  ... and " & (n - 15) & " more" & vbNewLine

    If Unused.count = 0 Then
        If LinkTestAnswer = 0 Then MsgBox "Every .tex file of" & vbNewLine & Folder & vbNewLine & _
            "with an IguanaTeX ID is used by a display: nothing to clean up.", vbInformation, "IguanaTeX"
        GoTo Done
    End If
    If Ask(Unused.count & " .tex file(s) of the project folder are used by no display of """ & Pres.Name & """:" & vbNewLine & vbNewLine & _
           List & vbNewLine & "Move them to the folder" & vbNewLine & Folder & UNUSED_DIR & " ?" & vbNewLine & vbNewLine & _
           "(Files without an IguanaTeX ID line are left as they are.)", vbYesNo Or vbQuestion) <> vbYes Then GoTo Done

    Dim fs As Object, Written As Object, nMoved As Long, nFailed As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(Folder & UNUSED_DIR) Then fs.CreateFolder Folder & UNUSED_DIR
    Set Written = LoadWritten(Folder)
    For Each v In Unused
        id = LinkIDInText(ReadAll(Folder & v))
        If MoveToUnused(fs, Folder, CStr(v)) Then
            nMoved = nMoved + 1
            If Not UsedIDs.Exists(id) Then
                If Written.Exists(id) Then Written.Remove id
            End If
        Else
            nFailed = nFailed + 1
        End If
    Next v
    SaveWritten Folder, Written

    If LinkTestAnswer = 0 Then
        MsgBox nMoved & " file(s) moved to" & vbNewLine & Folder & UNUSED_DIR & _
               IIf(nFailed > 0, vbNewLine & vbNewLine & nFailed & " file(s) could not be moved (open in another program?).", ""), _
               IIf(nFailed > 0, vbExclamation, vbInformation), "IguanaTeX"
    End If
Done:
    mSyncing = False
    Exit Sub
Failed:
    mSyncing = False
    MsgBox "Could not clean up the project folder: " & Err.Description, vbExclamation, "IguanaTeX"
End Sub

' Moves a file of the folder to its "_unused" folder ("name (2).tex" if the name is taken there)
Private Function MoveToUnused(ByVal fs As Object, ByVal Folder As String, ByVal FileName As String) As Boolean
    On Error GoTo Failed
    Dim Target As String, base As String, k As Long
    base = Left$(FileName, Len(FileName) - 4)
    Target = Folder & UNUSED_DIR & PathSep & FileName
    k = 1
    Do While fs.FileExists(Target)
        k = k + 1
        Target = Folder & UNUSED_DIR & PathSep & base & " (" & k & ").tex"
    Loop
    fs.MoveFile Folder & FileName, Target
    MoveToUnused = True
    Exit Function
Failed:
    MoveToUnused = False
End Function

Private Function BaseNameOf(ByVal FileName As String) As String
    Dim p As Long
    p = InStrRev(FileName, ".")
    If p > 0 Then BaseNameOf = Left$(FileName, p - 1) Else BaseNameOf = FileName
End Function

#End If
