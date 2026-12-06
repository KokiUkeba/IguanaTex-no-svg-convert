Attribute VB_Name = "ExternalEditorWatch"
' External editor support without the "Generate / Reload modified code" dialog.
'
' Each New/Edit LaTeX display opens its code in a file of its own (so the external editor shows
' it in a new tab), and the ribbon stays usable while the editor is open. A Windows timer watches
' the files: when one is saved, its code is reloaded into the LaTeX window automatically (what the
' former "Reload modified code" button did). Saving again after generating regenerates the same
' display. When the external editor is launched from the LaTeX window itself, saving updates the
' code in that window.
'
' The files go to the project folder "<presentation>_iguanatex" (only that name) next
' to the presentation when there is one (or it is created, if the CreateProjectFolder setting is on),
' and are kept; otherwise to the temp folder, where files of earlier edits are deleted after 2 days.
' In the project folder each display has one linked file (see ProjectLink): Edit opens that file
' again instead of making a new one. The ID line of a linked file is not part of the code.
'
' On Mac (no Windows timer), the former ExternalEditorForm dialog is still used.
Option Explicit

' Set by LatexForm.ButtonRun_Click to the display it has just created
Public ExtEditGeneratedShape As Shape

#If Mac Then

Public Sub ExtEditFormClosed()
End Sub

Public Sub ExtEditStopWatching()
End Sub

#Else

#If VBA7 Then
    Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, _
                                                            ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
    Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
    Private mTimerId As LongPtr
#Else
    Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, _
                                                    ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
    Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
    Private mTimerId As Long
#End If

Private Const KIND_NEW As Long = 0   ' new display on a slide
Private Const KIND_EDIT As Long = 1  ' existing display
Private Const KIND_FORM As Long = 2  ' launched from the open LaTeX window: update its code

Private Const PROJECT_FOLDER_SUFFIX As String = "_iguanatex" ' "<presentation name>_iguanatex"

Private Const POLL_MS As Long = 500
Private Const SESSION_LIFETIME As Double = 2  ' days; a watched file is dropped after that
Private Const OLD_FILE_AGE As Double = 2      ' days; older ext_ files are deleted when a new one is made

Private Type ExtSession
    FilePath As String
    Stamp As String         ' file time and size last handled
    PendingStamp As String  ' changed stamp seen on the previous tick (act once it is stable)
    Kind As Long
    Shape As Object         ' KIND_EDIT: display being edited
    SlideID As Long         ' KIND_NEW: slide on which to create the display
    SizeText As String      ' KIND_NEW: font size
    LinkID As String        ' KIND_NEW in the project folder: ID written in the file, given to the display
    Pres As Object          ' KIND_NEW / KIND_EDIT: presentation of the slide / display (others may be active)
    Started As Date
End Type

Private mSessions() As ExtSession
Private mCount As Long
Private mBusy As Boolean
Private mShownPath As String  ' file of the session whose LaTeX window is open

' --- Starting an edit -----------------------------------------------------------------------

' FromFile / FromFileID: a .tex file of the project folder chosen for the new display ("From .tex
' file..."): it is opened itself and the display gets FromFileID, instead of a new file being made
Public Function ExtEditNew(ByVal TempPath As String, ByVal LatexCode As String, ByVal SlideID As Long, ByVal SizeText As String, _
                           Optional ByVal FromFile As String = vbNullString, Optional ByVal FromFileID As String = vbNullString) As Boolean
    Dim s As ExtSession
    s.Kind = KIND_NEW
    s.SlideID = SlideID
    s.SizeText = SizeText
    Set s.Pres = ActivePresentation
    Dim LinkedPath As String
    If FromFile <> vbNullString And FromFileID <> vbNullString Then
        LinkedPath = FromFile
        s.LinkID = FromFileID
    Else
        ' In the project folder: a linked file "slideNN_eqMM.tex" with a new ID
        LinkedPath = NewLinkedFile(SlideID, LatexCode, s.LinkID)
    End If
    ExtEditNew = StartSession(s, TempPath, LatexCode, LinkedPath)
End Function

Public Function ExtEditShape(ByVal TempPath As String, ByVal LatexCode As String, ByVal oldshape As Shape) As Boolean
    Dim s As ExtSession
    s.Kind = KIND_EDIT
    Set s.Shape = oldshape
    Set s.Pres = PresentationOfShape(oldshape)
    ' In the project folder: the file linked to the display (made if needed)
    ExtEditShape = StartSession(s, TempPath, LatexCode, EnsureLinkForEdit(oldshape, LatexCode))
End Function

' A linked file was written by the add-in: do not take it for an edit of the user
Public Sub ExtEditFileWrittenByAddin(ByVal FilePath As String)
    Dim i As Long
    i = FindSession(FilePath)
    If i >= 0 Then
        mSessions(i).Stamp = FileStamp(FilePath)
        mSessions(i).PendingStamp = vbNullString
    End If
End Sub

Public Function ExtEditFromForm(ByVal TempPath As String, ByVal LatexCode As String) As Boolean
    Dim s As ExtSession
    s.Kind = KIND_FORM
    ExtEditFromForm = StartSession(s, TempPath, LatexCode)
End Function

' Called when the LaTeX window is unloaded: stop updating it
Public Sub ExtEditFormClosed()
    Dim i As Long
    i = 0
    Do While i < mCount
        If mSessions(i).Kind = KIND_FORM Then
            RemoveSession i
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Function StartSession(s As ExtSession, ByVal TempPath As String, ByVal LatexCode As String, _
                              Optional ByVal LinkedPath As String = vbNullString) As Boolean
    ' LinkedPath: file of the project folder linked to the display (already written), opened as it is.
    ' Otherwise a new file in the temp folder (files deleted after OLD_FILE_AGE days), with a new
    ' name each time so that the editor opens a new tab.
    Dim Folder As String
    Dim FilePrefix As String
    If LinkedPath <> vbNullString Then
        s.FilePath = LinkedPath
        Dim i As Long
        i = FindSession(LinkedPath)
        If i >= 0 Then
            ' Already watched (edited again): follow the current display
            mSessions(i).Kind = s.Kind
            Set mSessions(i).Shape = s.Shape
            mSessions(i).SlideID = s.SlideID
            mSessions(i).SizeText = s.SizeText
            mSessions(i).LinkID = s.LinkID
            Set mSessions(i).Pres = s.Pres
            mSessions(i).Stamp = FileStamp(LinkedPath)
            mSessions(i).PendingStamp = vbNullString
            mSessions(i).Started = Now
            StartSession = LaunchEditor(LinkedPath)
            Exit Function
        End If
    Else
        Folder = CleanPath(TempPath)
        If Not IsPathWritable(Folder) Then Exit Function
        DeleteOldFiles Folder
        FilePrefix = UniqueFilePrefix(Folder, "ext_" & DefaultFilePrefix & "_" & Format$(Now, "mmdd_hhnnss"))
        TempPath = Folder

        On Error GoTo WriteError
        WriteToFile TempPath, FilePrefix, ".tex", LatexCode
        On Error GoTo 0
        s.FilePath = TempPath & FilePrefix & ".tex"
    End If

    s.Stamp = FileStamp(s.FilePath)
    s.PendingStamp = vbNullString
    s.Started = Now

    If Not LaunchEditor(s.FilePath) Then Exit Function

    AddSession s
    StartSession = True
    Exit Function

WriteError:
    MsgBox "Could not write the file " & TempPath & FilePrefix & ".tex" & vbCrLf & Err.Description, _
           vbOKOnly Or vbExclamation, "Error"
    Exit Function
End Function

Private Function LaunchEditor(ByVal FilePath As String) As Boolean
    On Error GoTo ShellError
    ' WScript.Shell keeps non-ANSI characters of the path (VBA's Shell does not)
    CreateObject("WScript.Shell").Run ShellEscape(GetEditorPath()) & " " & ShellEscape(FilePath), 1, False
    LaunchEditor = True
    Exit Function
ShellError:
    MsgBox "Error Launching External Editor." & vbCrLf & _
        Err.Description, vbOKOnly Or vbExclamation, _
        "Error"
End Function

Private Function UniqueFilePrefix(ByVal TempPath As String, ByVal Base As String) As String
    UniqueFilePrefix = Base
    Dim n As Long
    n = 1
    Do While FileExists(TempPath & UniqueFilePrefix & ".tex") Or IsWatched(TempPath & UniqueFilePrefix & ".tex")
        n = n + 1
        UniqueFilePrefix = Base & "_" & n
    Loop
End Function

' Delete the files of earlier external edits that are no longer watched
Private Sub DeleteOldFiles(ByVal TempPath As String)
    On Error Resume Next
    Dim Names As New Collection
    Dim f As String
    f = Dir(TempPath & "ext_" & DefaultFilePrefix & "_*.tex")
    Do While f <> vbNullString
        Names.Add f
        f = Dir()
    Loop
    Dim v As Variant
    For Each v In Names
        f = TempPath & v
        If Not IsWatched(f) Then
            If Now - FileDateTime(f) > OLD_FILE_AGE Then Kill f
        End If
    Next v
End Sub

' --- Session list ----------------------------------------------------------------------------

Private Sub AddSession(s As ExtSession)
    If mCount = 0 Then
        ReDim mSessions(0 To 3)
    ElseIf mCount > UBound(mSessions) Then
        ReDim Preserve mSessions(0 To 2 * mCount)
    End If
    mSessions(mCount) = s
    mCount = mCount + 1
    EnsureTimer
End Sub

Private Sub RemoveSession(ByVal i As Long)
    Dim j As Long
    For j = i To mCount - 2
        mSessions(j) = mSessions(j + 1)
    Next j
    mCount = mCount - 1
    Dim Empty_ As ExtSession
    mSessions(mCount) = Empty_
    If mCount = 0 Then StopTimer
End Sub

Private Function FindSession(ByVal FilePath As String) As Long
    Dim i As Long
    For i = 0 To mCount - 1
        If StrComp(mSessions(i).FilePath, FilePath, vbTextCompare) = 0 Then
            FindSession = i
            Exit Function
        End If
    Next i
    FindSession = -1
End Function

Private Function IsWatched(ByVal FilePath As String) As Boolean
    IsWatched = FindSession(FilePath) >= 0
End Function

' The file is open in the external editor for an edit (ProjectLink: not cleaned up)
Public Function ExtEditIsWatched(ByVal FilePath As String) As Boolean
    ExtEditIsWatched = IsWatched(FilePath)
End Function

' --- Timer -----------------------------------------------------------------------------------

Private Sub EnsureTimer()
    If mTimerId = 0 Then
        mTimerId = SetTimer(0, 0, POLL_MS, AddressOf WatchTimerProc)
    End If
End Sub

' The project folder was renamed (ProjectLink): the watched files moved with it
Public Sub ExtEditFolderRenamed(ByVal OldFolder As String, ByVal NewFolder As String)
    Dim i As Long
    For i = 0 To mCount - 1
        If StrComp(Left$(mSessions(i).FilePath, Len(OldFolder)), OldFolder, vbTextCompare) = 0 Then
            mSessions(i).FilePath = NewFolder & Mid$(mSessions(i).FilePath, Len(OldFolder) + 1)
            mSessions(i).Stamp = FileStamp(mSessions(i).FilePath)
            mSessions(i).PendingStamp = vbNullString
        End If
    Next i
    If StrComp(Left$(mShownPath, Len(OldFolder)), OldFolder, vbTextCompare) = 0 And mShownPath <> vbNullString Then
        mShownPath = NewFolder & Mid$(mShownPath, Len(OldFolder) + 1)
    End If
End Sub

' When the add-in is unloaded: stop watching (no timer may call back into its unloaded code)
Public Sub ExtEditStopWatching()
    On Error Resume Next
    StopTimer
    Erase mSessions
    mCount = 0
    mShownPath = vbNullString
End Sub

Private Sub StopTimer()
    If mTimerId <> 0 Then
        KillTimer 0, mTimerId
        mTimerId = 0
    End If
End Sub

#If VBA7 Then
Private Sub WatchTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
#Else
Private Sub WatchTimerProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
#End If
    ' No error may leave a timer callback
    On Error Resume Next
    If mCount = 0 Then
        ' Also covers a reset of the VBA project state, which forgets mTimerId
        KillTimer 0, idEvent
        If mTimerId = idEvent Then mTimerId = 0
        Exit Sub
    End If
    If mBusy Then Exit Sub
    mBusy = True
    CheckSessions
    mBusy = False
End Sub

Private Sub CheckSessions()
    On Error Resume Next
    Dim i As Long
    Dim Stamp As String
    i = 0
    Do While i < mCount
        Stamp = FileStamp(mSessions(i).FilePath)
        If Stamp = vbNullString Or Now - mSessions(i).Started > SESSION_LIFETIME Then
            ' File gone (or session too old): stop watching it
            If mSessions(i).FilePath <> mShownPath Then
                RemoveSession i
                GoTo NextIteration
            End If
        ElseIf Stamp <> mSessions(i).Stamp Then
            If Stamp <> mSessions(i).PendingStamp Then
                ' Just changed: wait for one more tick in case the editor is still writing it
                mSessions(i).PendingStamp = Stamp
            ElseIf mSessions(i).Kind = KIND_FORM Or mSessions(i).FilePath = mShownPath Then
                ' Its LaTeX window is open: update the code in it
                If IsUserFormLoaded("LatexForm") Then
                    mSessions(i).Stamp = Stamp
                    UpdateOpenLatexForm StripLinkHeader(ReadAll(mSessions(i).FilePath))
                ElseIf mSessions(i).Kind = KIND_FORM Then
                    RemoveSession i
                    GoTo NextIteration
                End If
            ElseIf VBA.UserForms.count = 0 Then
                ' Wait while another IguanaTex window is open; otherwise open the LaTeX window
                mSessions(i).Stamp = Stamp
                ReloadSession i
                Exit Sub  ' the list may have changed
            End If
        End If
        i = i + 1
NextIteration:
    Loop
End Sub

' Selects the display (KIND_EDIT) or goes to the slide (KIND_NEW) of session i, in the window of its
' presentation (another presentation may be active). False if it no longer exists: the session is
' removed and the user told.
Private Function GoToSessionTarget(ByVal i As Long) As Boolean
    Dim s As ExtSession
    s = mSessions(i)
    If s.Kind = KIND_EDIT Then
        If Not SelectShape(s.Shape) Then
            ' The display was replaced (e.g. regenerated by a batch): find it by the ID of its file
            Dim Found As Shape
            Set Found = Nothing
            If PresentationIsOpen(s.Pres) Then Set Found = FindDisplayByLinkID(s.Pres, LinkIDInText(ReadAll(s.FilePath)))
            If Not Found Is Nothing Then
                Set mSessions(i).Shape = Found
                Set s.Shape = Found
            End If
        End If
        If Not SelectShape(s.Shape) Then
            RemoveSession i
            MsgBox "The IguanaTex display edited in " & s.FilePath & " no longer exists." & vbCrLf & _
                   "Use ""New LaTeX display"" or ""Edit LaTeX display"" again.", vbOKOnly Or vbExclamation
            Exit Function
        End If
    ElseIf s.Kind = KIND_NEW Then
        If Not GotoSlideByID(s.Pres, s.SlideID) Then
            RemoveSession i
            MsgBox "The slide for the display edited in " & s.FilePath & " no longer exists.", vbOKOnly Or vbExclamation
            Exit Function
        End If
    End If
    GoToSessionTarget = True
End Function

' Self-test: GoToSessionTarget for the session of a file
Public Function ExtEditGoToTarget(ByVal FilePath As String) As Boolean
    Dim i As Long
    i = FindSession(FilePath)
    If i >= 0 Then ExtEditGoToTarget = GoToSessionTarget(i)
End Function

' What "Reload modified code" did: open the LaTeX window with the code of the file
Private Sub ReloadSession(ByVal i As Long)
    On Error GoTo Failed
    If Not GoToSessionTarget(i) Then Exit Sub
    Dim s As ExtSession
    s = mSessions(i)

    Dim LatexCode As String
    LatexCode = StripLinkHeader(ReadAll(s.FilePath))

    If s.Kind = KIND_EDIT Then
        Load LatexForm
        LatexForm.RetrieveOldShapeInfo s.Shape, LatexCode
    Else
        Load LatexForm
        LatexForm.textboxSize.Text = s.SizeText
        SetupNewLatexForm
        LatexForm.TextWindow1.Text = LatexCode
        ' The display gets the ID written in the file
        If s.LinkID <> vbNullString Then SetPendingLink s.LinkID, s.FilePath
    End If

    Set ExtEditGeneratedShape = Nothing
    mShownPath = s.FilePath
    ' Let further saves of this file update the open window
    mBusy = False
    LatexForm.Show vbModal
    mBusy = True
    mShownPath = vbNullString
    ClearPendingLink

    ' Once a display has been generated, further saves regenerate that display
    If Not ExtEditGeneratedShape Is Nothing Then
        i = FindSession(s.FilePath)
        If i >= 0 Then
            mSessions(i).Kind = KIND_EDIT
            Set mSessions(i).Shape = ExtEditGeneratedShape
        End If
        Set ExtEditGeneratedShape = Nothing
    End If
    Exit Sub

Failed:
    mBusy = True
    mShownPath = vbNullString
    Set ExtEditGeneratedShape = Nothing
End Sub

Private Sub UpdateOpenLatexForm(ByVal LatexCode As String)
    On Error Resume Next
    Dim SelStartPos As Long
    SelStartPos = LatexForm.TextWindow1.SelStart
    LatexForm.TextWindow1.Text = LatexCode
    If SelStartPos < Len(LatexForm.TextWindow1.Text) Then
        LatexForm.TextWindow1.SelStart = SelStartPos
    End If
End Sub

' --- Helpers ---------------------------------------------------------------------------------

Private Function FileStamp(ByVal FilePath As String) As String
    On Error GoTo NoFile
    Dim fs As New FileSystemObject
    Dim f As Object
    Set f = fs.GetFile(FilePath)
    FileStamp = Format$(f.DateLastModified, "yyyymmddhhnnss") & ":" & CStr(f.Size)
    Exit Function
NoFile:
    FileStamp = vbNullString
End Function

' Project folder for the code of the active presentation (with a trailing separator), or ""
'   1) "<presentation name>_iguanatex" in the folder of the presentation
'   2) otherwise, after a rename / Save As of the presentation, the folder it used before, renamed
'      or copied to "<presentation name>_iguanatex" if the user agrees
'   3) otherwise, if the "CreateProjectFolder" setting is on, a new "<presentation name>_iguanatex"
Public Function ProjectTexFolder() As String
    ProjectTexFolder = ProjectTexFolderFor(ActivePresentation, True)
End Function

' Same for a given presentation; AllowCreate = False never creates the folder (step 3 skipped)
Public Function ProjectTexFolderFor(ByVal Pres As Presentation, ByVal AllowCreate As Boolean) As String
    On Error GoTo NoFolder
    Dim PresPath As String
    PresPath = Pres.path
    If PresPath = vbNullString Then Exit Function ' never saved
    If LCase$(Left$(PresPath, 4)) = "http" Then
        ' OneDrive/SharePoint (AutoSave): use the local folder synchronized with it
        PresPath = UrlToLocalPath(PresPath)
        If PresPath = vbNullString Then Exit Function
    End If
    PresPath = AddTrailingSlash(PresPath)

    Dim fs As New FileSystemObject
    If Not fs.FolderExists(PresPath) Then Exit Function

    Dim OwnName As String, OwnFolder As String
    OwnName = fs.GetBaseName(Pres.Name) & PROJECT_FOLDER_SUFFIX
    OwnFolder = PresPath & OwnName
    If fs.FolderExists(OwnFolder) Then
        RecordProjectFolder Pres, OwnName
        ProjectTexFolderFor = OwnFolder & PathSep
        Exit Function
    End If

    ' Only the folder named after this presentation: another "*_iguanatex" folder belongs to another
    ' presentation (e.g. the original of a copy made with Save As) and must not be shared. When this
    ' presentation was renamed or saved under another name, the folder it used before is renamed
    ' or copied, after asking (see ProjectLink).
    Dim TakenOver As String
    TakenOver = TakeOverRecordedFolder(Pres, PresPath, OwnName)
    If TakenOver <> vbNullString Then
        ProjectTexFolderFor = TakenOver
        Exit Function
    End If

    If AllowCreate And GetITSetting("CreateProjectFolder", False) Then
        fs.CreateFolder OwnFolder
        RecordProjectFolder Pres, OwnName
        ProjectTexFolderFor = OwnFolder & PathSep
    End If
    Exit Function
NoFolder:
    ProjectTexFolderFor = vbNullString
End Function

' Maps a OneDrive/SharePoint URL to the local folder that OneDrive synchronizes with it,
' using the mappings OneDrive stores in HKCU\Software\SyncEngines\Providers\OneDrive
Private Function UrlToLocalPath(ByVal Url As String) As String
    On Error GoTo Failed
    Const HKEY_CURRENT_USER As Long = &H80000001
    Const BASE_KEY As String = "Software\SyncEngines\Providers\OneDrive"
    Dim reg As Object
    Set reg = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
    Dim Keys As Variant
    If reg.EnumKey(HKEY_CURRENT_USER, BASE_KEY, Keys) <> 0 Then Exit Function
    If Not IsArray(Keys) Then Exit Function

    Dim fs As New FileSystemObject
    Dim k As Variant
    Dim UrlNamespace As String, MountPoint As String, Rest As String, Candidate As String
    Url = UrlDecode(Url)
    If Right$(Url, 1) <> "/" Then Url = Url & "/"
    For Each k In Keys
        UrlNamespace = vbNullString
        MountPoint = vbNullString
        reg.GetStringValue HKEY_CURRENT_USER, BASE_KEY & "\" & k, "UrlNamespace", UrlNamespace
        reg.GetStringValue HKEY_CURRENT_USER, BASE_KEY & "\" & k, "MountPoint", MountPoint
        If UrlNamespace <> vbNullString And MountPoint <> vbNullString Then
            UrlNamespace = UrlDecode(UrlNamespace)
            If Right$(UrlNamespace, 1) <> "/" Then UrlNamespace = UrlNamespace & "/"
            If StrComp(Left$(Url, Len(UrlNamespace)), UrlNamespace, vbTextCompare) = 0 Then
                Rest = Mid$(Url, Len(UrlNamespace) + 1)
                If InStr(1, UrlNamespace, "d.docs.live.net", vbTextCompare) > 0 Then
                    ' Personal OneDrive: the first part of the path is the drive id
                    Rest = Mid$(Rest, InStr(Rest, "/") + 1)
                End If
                Candidate = AddTrailingSlash(MountPoint) & Replace(Rest, "/", PathSep)
                If fs.FolderExists(Candidate) Then
                    UrlToLocalPath = Candidate
                    Exit Function
                End If
            End If
        End If
    Next k
Failed:
End Function

' Decodes %XX sequences (UTF-8)
Private Function UrlDecode(ByVal s As String) As String
    If InStr(s, "%") = 0 Then
        UrlDecode = s
        Exit Function
    End If
    On Error GoTo Failed
    Dim Bytes() As Byte
    Dim i As Long, n As Long
    ReDim Bytes(0 To Len(s) * 3)
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = "%" And i + 2 <= Len(s) Then
            Bytes(n) = CByte("&H" & Mid$(s, i + 1, 2))
            n = n + 1
            i = i + 3
        Else
            ' Re-encode the character as UTF-8
            Dim c As Long
            c = AscW(Mid$(s, i, 1)) And &HFFFF&
            If c < &H80 Then
                Bytes(n) = c: n = n + 1
            ElseIf c < &H800 Then
                Bytes(n) = &HC0 Or (c \ &H40): Bytes(n + 1) = &H80 Or (c And &H3F): n = n + 2
            Else
                Bytes(n) = &HE0 Or (c \ &H1000): Bytes(n + 1) = &H80 Or ((c \ &H40) And &H3F)
                Bytes(n + 2) = &H80 Or (c And &H3F): n = n + 3
            End If
            i = i + 1
        End If
    Loop
    ReDim Preserve Bytes(0 To n - 1)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write Bytes
    st.Position = 0
    st.Type = 2
    st.Charset = "utf-8"
    UrlDecode = st.ReadText
    st.Close
    Exit Function
Failed:
    UrlDecode = s
End Function

' Checks whether a UserForm is loaded without loading it (as referring to it would)
Private Function IsUserFormLoaded(ByVal FormName As String) As Boolean
    Dim f As Object
    For Each f In VBA.UserForms
        If StrComp(f.Name, FormName, vbTextCompare) = 0 Then
            IsUserFormLoaded = True
            Exit Function
        End If
    Next f
End Function

' Presentation of a display (Nothing if it cannot be told)
Private Function PresentationOfShape(ByVal shp As Object) As Object
    On Error GoTo Failed
    Dim p As Object, guard As Long
    Set p = shp.Parent
    Do While TypeName(p) <> "Presentation"
        Set p = p.Parent
        guard = guard + 1
        If guard > 20 Then Exit Function
    Loop
    Set PresentationOfShape = p
Failed:
End Function

' False if Pres is Nothing or was closed
Private Function PresentationIsOpen(ByVal Pres As Object) As Boolean
    On Error GoTo Failed
    If Pres Is Nothing Then Exit Function
    Dim p As Presentation
    For Each p In Application.Presentations
        If p Is Pres Then
            PresentationIsOpen = True
            Exit Function
        End If
    Next p
Failed:
End Function

' Brings a window of the presentation to the front, so that ActiveWindow is that presentation
' (the LaTeX window generates on the active window). Nothing: the active presentation is kept.
Private Function ActivatePresentation(ByVal Pres As Object) As Boolean
    On Error GoTo Failed
    If Pres Is Nothing Then
        ActivatePresentation = True
        Exit Function
    End If
    If Not PresentationIsOpen(Pres) Then Exit Function
    If Pres.Windows.count = 0 Then Exit Function
    If Not ActiveWindow.Presentation Is Pres Then Pres.Windows(1).Activate
    ActivatePresentation = (ActiveWindow.Presentation Is Pres)
    Exit Function
Failed:
    ActivatePresentation = False
End Function

Private Function GotoSlideByID(ByVal Pres As Object, ByVal SlideID As Long) As Boolean
    On Error GoTo Failed
    If Not ActivatePresentation(Pres) Then Exit Function
    Dim sld As Slide
    Set sld = ActivePresentation.Slides.FindBySlideID(SlideID)
    If sld Is Nothing Then Exit Function
    ActiveWindow.ViewType = ppViewNormal
    ActiveWindow.View.GotoSlide sld.SlideIndex
    ActiveWindow.Panes(2).Activate
    ActiveWindow.Selection.Unselect
    GotoSlideByID = True
    Exit Function
Failed:
    GotoSlideByID = False
End Function

' Selects the display (also inside a group) so that LatexForm regenerates it
Private Function SelectShape(ByVal shp As Object) As Boolean
    On Error GoTo Failed
    If shp Is Nothing Then Exit Function
    Dim p As Object
    Set p = shp.Parent
    Dim guard As Long
    Do While TypeName(p) <> "Slide"
        Set p = p.Parent
        guard = guard + 1
        If guard > 20 Then Exit Function
    Loop
    If Not ActivatePresentation(p.Parent) Then Exit Function
    ActiveWindow.ViewType = ppViewNormal
    ActiveWindow.View.GotoSlide p.SlideIndex
    ActiveWindow.Panes(2).Activate
    shp.Select
    SelectShape = True
    Exit Function
Failed:
    SelectShape = False
End Function

#End If
