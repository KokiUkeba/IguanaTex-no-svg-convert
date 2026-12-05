Attribute VB_Name = "ProjectLink"
' Links IguanaTeX displays to .tex files of the project folder "<presentation>_iguanatex".
'
' The .tex file is the source of the code of its display and may be edited without PowerPoint;
' size, color and fonts stay in the display (shape tags).
'   - Each linked display has an ID (tag IGUANATEXID), also written at the top of its file as
'     "% IguanaTeX-ID: <id>", so that a renamed file is still found. The code of the display is
'     the file without that line.
'   - IGUANATEXFILE: name of the file in the project folder (found again by ID if it changed).
'   - IGUANATEXSYNC: hash of the code when file and display last matched. It tells which side
'     changed: only the file -> regenerate from the file; only the display -> rewrite the file;
'     both -> ask.
' A display is linked whenever it is generated while the presentation has a project folder:
' new displays get an ID and a file "slideNN_eqMM.tex"; older displays get them when edited; a
' copied display (same ID as an earlier one) gets a new ID and file at its next edit or sync.
' When a file is missing, the display keeps working and Edit writes the file again from its code.
' Files without an ID are ignored, except when loaded with "Read from file" / "Generate from
' .tex file": that file is then linked to the new display.
' "Sync with .tex folder" (ribbon), and the opening of a presentation, regenerate the displays
' whose file changed and rewrite the files whose display changed.
' Windows only (the project folder is found with FileSystemObject); on Mac nothing is linked.
Option Explicit

Private Const TAG_ID As String = "IGUANATEXID"
Private Const TAG_FILE As String = "IGUANATEXFILE"
Private Const TAG_SYNC As String = "IGUANATEXSYNC"
Private Const ID_MARK As String = "iguanatex-id:"
Private Const ID_LINE_PREFIX As String = "% IguanaTeX-ID: "

' Set before a generation whose display must be linked to a given ID and file (external editor
' session of a new display, code read from a file); used and cleared by LinkAfterGenerate.
Private PendingLinkID As String
Private PendingLinkFile As String

' Development self-test: answer of the questions (0 = ask the user)
Public LinkTestAnswer As VbMsgBoxResult

#If Mac Then
#Else
#If VBA7 Then
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private mOpenTimer As LongPtr
#Else
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private mOpenTimer As Long
#End If
Private mOpenQueue As Collection
Private mOpenRetries As Long
Private mSyncing As Boolean
Private mRandomized As Boolean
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

Public Function PrepareLinkFromFile(ByVal FilePath As String) As String
    PrepareLinkFromFile = StripLinkHeader(ReadAll(FilePath))
End Function

Public Sub QueueOpenSync(ByVal Pres As Presentation)
End Sub

Public Sub QueueOpenPresentations()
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

Private Function NewLinkID() As String
    If Not mRandomized Then
        Randomize
        mRandomized = True
    End If
    Dim i As Long, s As String
    For i = 1 To 4
        s = s & Right$("000" & Hex$(Int(Rnd * 65536)), 4)
    Next i
    NewLinkID = LCase$(s)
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

Private Function TagOf(ByVal shp As Shape, ByVal TagName As String) As String
    On Error Resume Next
    TagOf = shp.Tags.item(TagName)
End Function

' Key of the first display (slide order) carrying the ID, "" if none. Except: key to skip.
Private Function FirstKeyWithID(ByVal Pres As Presentation, ByVal LinkID As String, Optional ByVal Except As String = vbNullString) As String
    Dim col As New Collection, v As Variant, k As String
    CollectShapes Pres, col
    For Each v In col
        If TagOf(v, TAG_ID) = LinkID Then
            k = ShapeKey(v)
            If k <> Except Then
                FirstKeyWithID = k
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

' Map ID -> file name (first file with that ID) of the .tex files of a folder
Private Function ScanFolder(ByVal Folder As String) As Object
    Dim map As Object, f As String, names As New Collection, v As Variant, id As String
    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = vbTextCompare
    On Error Resume Next
    f = Dir(Folder & "*.tex")
    Do While f <> vbNullString
        names.Add f
        f = Dir()
    Loop
    For Each v In names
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
    If map.Exists(id) Then LinkedFilePath = Folder & map(id)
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

Private Function WriteLinkedFile(ByVal FullPath As String, ByVal LinkID As String, ByVal Code As String) As Boolean
    On Error GoTo Failed
    Dim Folder As String, fn As String
    Folder = Left$(FullPath, InStrRev(FullPath, PathSep))
    fn = Mid$(FullPath, Len(Folder) + 1)
    WriteToFile Folder, Left$(fn, Len(fn) - 4), ".tex", ComposeLinkedText(LinkID, Code)
    ExtEditFileWrittenByAddin FullPath
    WriteLinkedFile = True
    Exit Function
Failed:
    WriteLinkedFile = False
End Function

Private Sub SetLinkTags(ByVal vSh As Shape, ByVal LinkID As String, ByVal FullPath As String, ByVal Code As String)
    With vSh.Tags
        .Add TAG_ID, LinkID
        .Add TAG_FILE, Mid$(FullPath, InStrRev(FullPath, PathSep) + 1)
        .Add TAG_SYNC, CodeHash(Code)
    End With
End Sub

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

' --- Which code to use -------------------------------------------------------------------------

' Code to edit or regenerate a display with: that of its file when only the file changed, that of
' the display when only the display changed (or nothing changed); asks when both changed.
' Returns False if the user cancels.
Public Function ResolveCodeForShape(ByVal vSh As Shape, ByVal TagCode As String, ByRef Code As String) As Boolean
    ResolveCodeForShape = True
    Code = TagCode
    On Error GoTo Done
    If TagOf(vSh, TAG_ID) = vbNullString Then Exit Function
    Dim Folder As String, path As String, map As Object
    Folder = ProjectTexFolderFor(PresentationOf(vSh), False)
    If Folder = vbNullString Then Exit Function
    path = LinkedFilePath(vSh, Folder, map)
    If path = vbNullString Then Exit Function

    Dim FileCode As String, fh As String, sh As String, sy As String
    FileCode = StripLinkHeader(ReadAll(path))
    fh = CodeHash(FileCode)
    sh = CodeHash(TagCode)
    sy = TagOf(vSh, TAG_SYNC)
    If fh = sh Then Exit Function
    If sh = sy Then
        Code = FileCode ' only the file changed
    ElseIf fh = sy Then
        ' only the display changed: keep its code (the file is rewritten after generation)
    Else
        Select Case Ask("The code of this display was changed both in PowerPoint and in its file" & vbNewLine & _
                        path & vbNewLine & vbNewLine & _
                        "Yes: use the code of the file" & vbNewLine & _
                        "No: use the code of the display (the file will be overwritten)" & vbNewLine & _
                        "Cancel: do nothing", vbYesNoCancel Or vbQuestion)
            Case vbYes: Code = FileCode
            Case vbNo
            Case Else: ResolveCodeForShape = False
        End Select
    End If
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
        ' Already used by another display: this one is a copy
        If FirstKeyWithID(Pres, LinkID, OldKey) <> vbNullString Then
            LinkID = vbNullString
            path = vbNullString
        End If
    ElseIf OldID <> vbNullString Then
        LinkID = OldID
        ' A copy of an earlier display (same ID): give it its own ID and file
        Dim first As String
        first = FirstKeyWithID(Pres, LinkID)
        If first <> vbNullString And first <> OldKey Then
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

    Dim Pres As Presentation, LinkID As String, path As String, map As Object, first As String
    Set Pres = PresentationOf(vSh)
    LinkID = TagOf(vSh, TAG_ID)
    If LinkID <> vbNullString Then
        first = FirstKeyWithID(Pres, LinkID)
        If first <> vbNullString And first <> ShapeKey(vSh) Then LinkID = vbNullString ' a copy
    End If
    If LinkID <> vbNullString Then path = LinkedFilePath(vSh, Folder, map)

    If LinkID = vbNullString Then LinkID = NewLinkID()
    If path = vbNullString Then
        path = Folder & NewAutoFileName(Folder, ParentSlide(vSh).SlideIndex)
        If Not WriteLinkedFile(path, LinkID, Code) Then GoTo Failed
        SetLinkTags vSh, LinkID, path, Code
    ElseIf NormalizeCode(StripLinkHeader(ReadAll(path))) <> NormalizeCode(Code) Then
        If CodeHash(Code) = TagOf(vSh, TAG_SYNC) Then
            ' Code is the display's own (unchanged) code while the file changed: open the file as it is
        Else
            ' The display's code was chosen: the file follows it
            If Not WriteLinkedFile(path, LinkID, Code) Then GoTo Failed
            SetLinkTags vSh, LinkID, path, Code
        End If
    Else
        vSh.Tags.Add TAG_FILE, Mid$(path, InStrRev(path, PathSep) + 1)
    End If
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

' Compares the linked displays of a presentation with their files: rewrites the files of the
' displays changed in PowerPoint, and regenerates (after asking) the displays whose file changed.
' FromRibbon: also report when there is nothing to do.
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

    Dim col As New Collection, v As Variant, shp As Shape
    CollectShapes Pres, col
    Dim map As Object
    Set map = ScanFolder(Folder)

    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    Dim nLinked As Long, nWritten As Long, nCopies As Long, nMissing As Long
    Dim Changed As New Collection, Conflicts As New Collection ' items: Array(SlideID, ID, path)
    Dim LinkID As String, path As String, TagCode As String, FileCode As String
    Dim fh As String, sh As String, sy As String

    For Each v In col
        Set shp = v
        LinkID = TagOf(shp, TAG_ID)
        TagCode = TagOf(shp, "LATEXADDIN")
        If LinkID <> vbNullString And TagCode <> vbNullString Then
            nLinked = nLinked + 1
            If seen.Exists(LinkID) Then
                ' Copy of an earlier display: its own ID and file
                LinkID = NewLinkID()
                path = Folder & NewAutoFileName(Folder, ParentSlide(shp).SlideIndex)
                If WriteLinkedFile(path, LinkID, TagCode) Then
                    SetLinkTags shp, LinkID, path, TagCode
                    nCopies = nCopies + 1
                End If
                seen.Add LinkID, True
            Else
                seen.Add LinkID, True
                path = LinkedFilePath(shp, Folder, map)
                If path = vbNullString Then
                    nMissing = nMissing + 1 ' written again when the display is edited
                Else
                    shp.Tags.Add TAG_FILE, Mid$(path, InStrRev(path, PathSep) + 1)
                    FileCode = StripLinkHeader(ReadAll(path))
                    fh = CodeHash(FileCode)
                    sh = CodeHash(TagCode)
                    sy = TagOf(shp, TAG_SYNC)
                    If fh = sh Then
                        If sy <> sh Then shp.Tags.Add TAG_SYNC, sh
                    ElseIf sh = sy Then
                        Changed.Add Array(ParentSlide(shp).SlideID, LinkID, path)
                    ElseIf fh = sy Then
                        If WriteLinkedFile(path, LinkID, TagCode) Then
                            shp.Tags.Add TAG_SYNC, sh
                            nWritten = nWritten + 1
                        End If
                    Else
                        Conflicts.Add Array(ParentSlide(shp).SlideID, LinkID, path)
                    End If
                End If
            End If
        End If
    Next v

    If Changed.count = 0 And Conflicts.count = 0 Then
        If FromRibbon Then
            MsgBox nLinked & " display(s) linked to .tex files in" & vbNewLine & Folder & vbNewLine & vbNewLine & _
                   "Nothing to regenerate." & _
                   IIf(nWritten > 0, vbNewLine & nWritten & " file(s) updated with the code changed in PowerPoint.", "") & _
                   IIf(nCopies > 0, vbNewLine & nCopies & " copied display(s) got a file of their own.", "") & _
                   IIf(nMissing > 0, vbNewLine & nMissing & " display(s) have no file: it is written again when the display is edited.", ""), _
                   vbInformation, "IguanaTeX"
        End If
        GoTo Done
    End If

    ' What to regenerate
    Dim ToDo As New Collection, UseFileForConflicts As Boolean, item As Variant
    If Changed.count > 0 Then
        If Ask(Changed.count & " display(s) of """ & Pres.Name & """ have code changed in their .tex file." & vbNewLine & _
               "Regenerate them from the files now?", vbYesNo Or vbQuestion) = vbYes Then
            For Each item In Changed: ToDo.Add item: Next item
        End If
    End If
    If Conflicts.count > 0 Then
        Select Case Ask(Conflicts.count & " display(s) were changed both in PowerPoint and in their .tex file." & vbNewLine & vbNewLine & _
                        "Yes: regenerate them from the files" & vbNewLine & _
                        "No: keep the code of the displays and overwrite the files" & vbNewLine & _
                        "Cancel: leave them as they are (you will be asked again)", vbYesNoCancel Or vbQuestion)
            Case vbYes
                For Each item In Conflicts: ToDo.Add item: Next item
            Case vbNo
                For Each item In Conflicts
                    Set shp = FindShapeByID(Pres, item(0), item(1))
                    If Not shp Is Nothing Then
                        TagCode = TagOf(shp, "LATEXADDIN")
                        If WriteLinkedFile(item(2), item(1), TagCode) Then shp.Tags.Add TAG_SYNC, CodeHash(TagCode)
                    End If
                Next item
        End Select
    End If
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

Private Function BaseNameOf(ByVal FileName As String) As String
    Dim p As Long
    p = InStrRev(FileName, ".")
    If p > 0 Then BaseNameOf = Left$(FileName, p - 1) Else BaseNameOf = FileName
End Function

#End If
