VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} SetTempForm 
   Caption         =   "Default Settings and Paths"
   ClientHeight    =   10908
   ClientLeft      =   -10
   ClientTop       =   200
   ClientWidth     =   6180
   OleObjectBlob   =   "SetTempForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "SetTempForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' "Create the project folder" check box (added at run time, Windows only)
Private CheckBoxCreateProjectFolder As Object
' "Debug mode" check box (added at run time; formerly in the LaTeX window)
Private CheckBoxDebugMode As Object

Sub ButtonCancelTemp_Click()
    Unload SetTempForm
End Sub

Private Sub ButtonAbsTempPath_Click()
    AbsPathTextBox.Text = BrowseFolderPath(AbsPathTextBox.Text)
    AbsPathTextBox.SetFocus
End Sub

Private Sub ButtonEditorPath_Click()
    #If Mac Then
        TextBoxExternalEditor.Text = "open -b " & ShellEscape(MacChooseApp(TextBoxExternalEditor.Text))
    #Else
        TextBoxExternalEditor.Text = BrowseFilePath(TextBoxExternalEditor.Text, "All Files", "*.*")
    #End If
    TextBoxExternalEditor.SetFocus
End Sub

Private Sub ButtonExportToXML_Click()
    Dim FolderPath As String
    Dim FullFilePath As String
    FolderPath = BrowseFolderPath(GetTempPath())
    If Right$(FolderPath, 1) <> PathSep Then
        FolderPath = FolderPath & PathSep
    End If
    FullFilePath = InputBox("Choose file name with .xml extension to export settings under " & FolderPath & ":", _
                            "Export settings to XML", _
                            "IguanaTexSettings.xml")
    If FullFilePath <> vbNullString Then
        FullFilePath = FolderPath & FullFilePath
        WriteSettingsToFile FullFilePath
    End If
End Sub

Private Sub ButtonImportFromXML_Click()
    Dim FullFilePath As String
    MsgBox ("WARNING!! This will *overwrite your IguanaTex settings in the registry*!" & vbCrLf & _
             "To cancel, please click Cancel on the file selection screen.")
    FullFilePath = BrowseFilePath(GetTempPath(), "XML Files", "*.xml")
    If FullFilePath <> GetTempPath() Then
        ReadSettingsFromFileIntoRegistry FullFilePath
        ReadSavedSettings
        SetAbsRelDependencies
        InvalidateRibbon
    End If
End Sub

Private Sub ButtonGhostscriptPath_Click()
    TextBoxGhostscript.Text = BrowseFilePath(TextBoxGhostscript.Text, "All Files", "*.*")
    TextBoxGhostscript.SetFocus
End Sub

Private Sub ButtonTeXExePath_Click()
    TextBoxTeXExePath.Text = BrowseFolderPath(TextBoxTeXExePath.Text)
    TextBoxTeXExePath.SetFocus
End Sub

Private Sub ButtonLaTeXiTPath_Click()
    TextBoxLaTeXiT.Text = BrowseFilePath(TextBoxLaTeXiT.Text, "All Files", "*.*")
    TextBoxLaTeXiT.SetFocus
End Sub

Private Sub ButtonLibgsPath_Click()
    TextBoxLibgs.Text = BrowseFilePath(TextBoxLibgs.Text, "dylib Files", "*.dylib")
    TextBoxLibgs.SetFocus
End Sub

Private Sub SaveSettings()
    Dim res As String

    ' Temp folder
    SetITSetting "AbsOrRel", REG_DWORD, BoolToInt(AbsPathButton.value)
    SetITSetting "Abs Temp Dir", REG_SZ, CStr(AbsPathTextBox.Text)
    If Left$(RelPathTextBox.Text, 2) = "." & PathSep Then
        RelPathTextBox.Text = Mid$(RelPathTextBox.Text, 3, Len(RelPathTextBox.Text) - 2)
    End If
    SetITSetting "Rel Temp Dir", REG_SZ, CStr(RelPathTextBox.Text)

    If AbsPathButton.value = True Then
        res = AbsPathTextBox.Text
    Else
        res = "." & PathSep & RelPathTextBox.Text
    End If
    res = AddTrailingSlash(res)
    SetITSetting "Temp Dir", REG_SZ, CStr(res)

    ' Conversion command options
    SetITSetting "LuaLaTeXOptions", REG_SZ, CStr(Trim$(TextBoxLuaLaTeXOptions.Text))
    SetITSetting "GhostscriptCommand", REG_SZ, CStr(Trim$(RemoveQuotes(TextBoxGhostscript.Text)))
    SetITSetting "GhostscriptOptions", REG_SZ, CStr(Trim$(TextBoxGhostscriptOptions.Text))
    SetITSetting "DvisvgmOptions", REG_SZ, CStr(Trim$(TextBoxDvisvgmOptions.Text))

    ' Path to External Editor
    res = RemoveQuotes(TextBoxExternalEditor.Text)
    SetITSetting "Editor", REG_SZ, CStr(res)
    ' Use External Editor by default
    SetITSetting "UseExternalEditor", REG_DWORD, BoolToInt(CheckBoxExternalEditor.value)
    ' Create the "<pptx name>_iguanatex" project folder for the external editor files
    If Not CheckBoxCreateProjectFolder Is Nothing Then
        SetITSetting "CreateProjectFolder", REG_DWORD, BoolToInt(CheckBoxCreateProjectFolder.value)
    End If

    ' Prefix to TeX Executables; if a folder, the user needs to add trailing "/" or "\"
    res = RemoveQuotes(TextBoxTeXExePath.Text)
    res = FixTrailingSlash(res)  ' we kindly fix this if the user picked the wrong one
    If res = vbNullString Then
        ' On Mac, empty TeXExePath leads to issues, so we reset to default.
        ' On Windows, default is empty, so this has no effect.
        res = DEFAULT_TEX_EXE_PATH
    End If
    SetITSetting "TeXExePath", REG_SZ, CStr(res)

    ' Path to TeX Extra Path (Mac)
    res = RemoveQuotes(TextBoxTeXExtraPath.Text)
    res = AddTrailingSlash(res)
    SetITSetting "TeXExtraPath", REG_SZ, CStr(res)

    ' Path to LaTeXiT-metadata extractor
    res = RemoveQuotes(TextBoxLaTeXiT.Text)
    SetITSetting "LaTeXiT", REG_SZ, CStr(res)

    ' Path to Libgs (Mac only)
    res = RemoveQuotes(TextBoxLibgs.Text)
    SetITSetting "Libgs", REG_SZ, CStr(res)

    ' Time Out Interval for Processes
    SetITSetting "TimeOutTime", REG_DWORD, CLng(val(NormalizeDecimalNumber(TextBoxTimeOut.Text)))

    ' Font size for text in editor/template windows
    SetITSetting "EditorFontSize", REG_DWORD, CLng(val(NormalizeDecimalNumber(TextBoxFontSize.Text)))

    ' Add LaTeX source as Alt. text to display by default
    SetITSetting "AddAltText", REG_DWORD, BoolToInt(CheckBoxAltText.value)

    ' Keep Temporary files by default
    SetITSetting "KeepTempFiles", REG_DWORD, BoolToInt(CheckBoxKeepTempFiles.value)

    ' Debug mode (console windows of the conversion steps stay visible)
    If Not CheckBoxDebugMode Is Nothing Then
        SetITSetting "Debug", REG_DWORD, BoolToInt(CheckBoxDebugMode.value)
    End If

    ' Height and Width of the Editor Window on Mac (remnant from when it wasn't resizable)
    #If Mac Then
        SetITSetting "LatexFormHeight", REG_DWORD, CLng(val(NormalizeDecimalNumber(TextBoxWindowHeight.Text)))
        SetITSetting "LatexFormWidth", REG_DWORD, CLng(val(NormalizeDecimalNumber(TextBoxWindowWidth.Text)))
    #End If
End Sub

Sub ButtonSetTemp_Click()

    SaveSettings
    Unload SetTempForm
End Sub

Private Sub AbsPathButton_Click()
    AbsPathButton.value = True
    SetAbsRelDependencies
End Sub

Private Sub LabelDLtexstudio_Click()
    OpenURL "http://www.texstudio.org/"
End Sub

Private Sub RelPathButton_Click()
    AbsPathButton.value = False
    SetAbsRelDependencies
End Sub

Private Sub SetAbsRelDependencies()
    RelPathButton.value = Not AbsPathButton.value
    AbsPathTextBox.Enabled = AbsPathButton.value
    RelPathTextBox.Enabled = RelPathButton.value
End Sub

Sub ButtonReset_Click()
    AbsPathButton.value = True
    AbsPathTextBox.Text = DEFAULT_TEMP_DIR

    CheckBoxExternalEditor.value = False
    If Not CheckBoxCreateProjectFolder Is Nothing Then CheckBoxCreateProjectFolder.value = False
    CheckBoxAltText.value = True
    CheckBoxKeepTempFiles.value = True
    If Not CheckBoxDebugMode Is Nothing Then CheckBoxDebugMode.value = False

    TextBoxLuaLaTeXOptions.Text = DEFAULT_LUALATEX_OPTIONS
    TextBoxGhostscript.Text = DEFAULT_GS_COMMAND
    TextBoxGhostscriptOptions.Text = DEFAULT_GS_OPTIONS
    TextBoxDvisvgmOptions.Text = DEFAULT_DVISVGM_OPTIONS

    Dim UserProfile As String
    #If Mac Then
        UserProfile = vbNullString
    #Else
        UserProfile = Environ$("USERPROFILE")
    #End If

    TextBoxExternalEditor.Text = DEFAULT_EDITOR

    TextBoxTeXExePath.Text = DEFAULT_TEX_EXE_PATH
    TextBoxTeXExtraPath.Text = DEFAULT_TEX_EXTRA_PATH

    TextBoxLaTeXiT.Text = Replace(DEFAULT_LATEXIT_METADATA_COMMAND, "%USERPROFILE%", UserProfile)

    TextBoxLibgs.Text = DEFAULT_LIBGS

    TextBoxTimeOut.Text = DEFAULT_TIMEOUT

    TextBoxFontSize.Text = "10"

    TextBoxWindowHeight.Text = "320"
    TextBoxWindowWidth.Text = "385"

    SetAbsRelDependencies

End Sub

Private Sub UserForm_Activate()
    #If Mac Then
        MacEnableCopyPaste Me
        MacEnableAccelerators Me
    #End If
End Sub

' Place a "label above full-width text box (+ optional browse button)" row and advance y
Private Sub PlacePathRow(ByRef y As Single, ByRef tabIdx As Long, lbl As Object, txt As Object, Optional btn As Object = Nothing)
    lbl.Left = 6
    lbl.Top = y
    txt.Left = 6
    txt.Top = y + 12
    If btn Is Nothing Then
        txt.Width = 300
    Else
        txt.Width = 262
        btn.Left = 276
        btn.Top = txt.Top - 1
    End If
    txt.TabIndex = tabIdx: tabIdx = tabIdx + 1
    If Not btn Is Nothing Then
        btn.TabIndex = tabIdx: tabIdx = tabIdx + 1
    End If
    y = y + 30
End Sub

Private Sub SetUserFormLayout()
    Dim y As Single
    Dim t As Long

    Me.Top = Application.Top + 110
    Me.Left = Application.Left + 25
    Me.Width = 322

    ' Temp folder
    t = 0
    AbsPathButton.TabIndex = t: t = t + 1
    AbsPathTextBox.TabIndex = t: t = t + 1
    ButtonAbsTempPath.TabIndex = t: t = t + 1
    RelPathButton.TabIndex = t: t = t + 1
    RelPathTextBox.TabIndex = t: t = t + 1

    ' Keep temp files / time out, Alt text / editor font size
    y = 66
    CheckBoxKeepTempFiles.Left = 6: CheckBoxKeepTempFiles.Top = y
    TimeOut.Left = 218: TimeOut.Top = y + 2
    TextBoxTimeOut.Left = 276: TextBoxTimeOut.Top = y
    CheckBoxKeepTempFiles.TabIndex = t: t = t + 1
    TextBoxTimeOut.TabIndex = t: t = t + 1
    TimeOut.ControlTipText = "Maximum time for each step. The first run with a new font may be slow while LuaTeX builds its font database."
    y = y + 22
    CheckBoxAltText.Left = 6: CheckBoxAltText.Top = y
    CheckBoxAltText.TabIndex = t: t = t + 1
    #If Mac Then
        ' The editor font size goes with the window size settings further down
    #Else
        LabelFontSize.Left = 210: LabelFontSize.Top = y + 2
        TextBoxFontSize.Left = 276: TextBoxFontSize.Top = y
        TextBoxFontSize.TabIndex = t: t = t + 1
    #End If
    y = y + 22
    Set CheckBoxDebugMode = Me.Controls.Add("Forms.CheckBox.1", "CheckBoxDebugMode", True)
    CheckBoxDebugMode.Caption = "Debug mode: show the lualatex / Ghostscript / dvisvgm windows"
    CheckBoxDebugMode.Left = 6: CheckBoxDebugMode.Top = y
    CheckBoxDebugMode.Width = 300: CheckBoxDebugMode.Height = 16
    CheckBoxDebugMode.ControlTipText = "Helps to find a missing font or package"
    CheckBoxDebugMode.TabIndex = t: t = t + 1
    y = y + 26

    ' Conversion commands
    LabelConversion.Left = 6: LabelConversion.Top = y
    LabelConversion.Font.Bold = True
    y = y + 16
    LabelLuaLaTeXOptions.Caption = "lualatex options (" & LUALATEX_COMMAND & " <options> <file>.tex):"
    PlacePathRow y, t, LabelLuaLaTeXOptions, TextBoxLuaLaTeXOptions
    LabelGhostscript.Caption = "Ghostscript command (TeX Live: rungs, MiKTeX: mgs, or full path):"
    PlacePathRow y, t, LabelGhostscript, TextBoxGhostscript, ButtonGhostscriptPath
    LabelGhostscriptOptions.Caption = "Ghostscript options (gs <options> -sDEVICE=eps2write ...):"
    PlacePathRow y, t, LabelGhostscriptOptions, TextBoxGhostscriptOptions
    LabelDvisvgmOptions.Caption = "dvisvgm options (" & DVISVGM_COMMAND & " --eps <options> -o <out>.svg <in>.eps):"
    PlacePathRow y, t, LabelDvisvgmOptions, TextBoxDvisvgmOptions
    TextBoxLuaLaTeXOptions.ControlTipText = "Default: " & DEFAULT_LUALATEX_OPTIONS
    TextBoxGhostscript.ControlTipText = "Default: " & DEFAULT_GS_COMMAND & "   (a bare name gets the LaTeX executables prefix)"
    TextBoxGhostscriptOptions.ControlTipText = "Default: " & DEFAULT_GS_OPTIONS & "   (-dNoOutputFonts turns glyphs into outlines)"
    TextBoxDvisvgmOptions.ControlTipText = "Default: " & DEFAULT_DVISVGM_OPTIONS & "   (--eps is always used; e.g. add --bbox=1pt for a margin)"
    y = y + 4

    ' External editor
    LabelEditor.Left = 6: LabelEditor.Top = y
    CheckBoxExternalEditor.Left = 144: CheckBoxExternalEditor.Top = y - 2
    LabelDLtexstudio.Left = 232: LabelDLtexstudio.Top = y
    CheckBoxExternalEditor.TabIndex = t: t = t + 1
    PlacePathRow y, t, LabelEditor, TextBoxExternalEditor, ButtonEditorPath
    #If Mac Then
    #Else
        ' Where the code opened in the external editor is saved
        Dim LabelInfo As Object
        Set LabelInfo = Me.Controls.Add("Forms.Label.1", "LabelExtEditFolder", True)
        LabelInfo.Caption = "Editor files go to ""<pptx name>_iguanatex"" " & _
                            "next to the .pptx if it exists (kept), else to the temp folder (deleted after 2 days)."
        LabelInfo.WordWrap = True
        LabelInfo.ForeColor = RGB(96, 96, 96)
        LabelInfo.Left = 6: LabelInfo.Top = y - 3
        LabelInfo.Width = 300: LabelInfo.Height = 26
        y = y + 24
        Set CheckBoxCreateProjectFolder = Me.Controls.Add("Forms.CheckBox.1", "CheckBoxCreateProjectFolder", True)
        CheckBoxCreateProjectFolder.Caption = "Create ""<pptx name>_iguanatex"" when there is no such folder"
        CheckBoxCreateProjectFolder.Left = 6: CheckBoxCreateProjectFolder.Top = y
        CheckBoxCreateProjectFolder.Width = 300: CheckBoxCreateProjectFolder.Height = 16
        CheckBoxCreateProjectFolder.ControlTipText = "Only for a saved presentation; unchecked: the temp folder is used"
        CheckBoxCreateProjectFolder.TabIndex = t: t = t + 1
        y = y + 22
    #End If

    ' TeX binaries prefix
    PlacePathRow y, t, LabelTeXExePath, TextBoxTeXExePath, ButtonTeXExePath

    ' LaTeXiT
    PlacePathRow y, t, LabelLaTeXiT, TextBoxLaTeXiT, ButtonLaTeXiTPath

    #If Mac Then
        PlacePathRow y, t, LabelLibgs, TextBoxLibgs, ButtonLibgsPath
        PlacePathRow y, t, LabelTeXExtraPath, TextBoxTeXExtraPath

        LabelWindowSize.Left = 6: LabelWindowSize.Top = y
        LabelWindowHeight.Left = 96: LabelWindowHeight.Top = y
        TextBoxWindowHeight.Left = 128: TextBoxWindowHeight.Top = y - 2
        LabelWindowWidth.Left = 164: LabelWindowWidth.Top = y
        TextBoxWindowWidth.Left = 196: TextBoxWindowWidth.Top = y - 2
        LabelFontSize.Caption = "Font size="
        LabelFontSize.Left = 230
        LabelFontSize.Width = 44
        LabelFontSize.Top = y
        TextBoxFontSize.Left = 276: TextBoxFontSize.Top = y - 2
        TextBoxWindowHeight.TabIndex = t: t = t + 1
        TextBoxWindowWidth.TabIndex = t: t = t + 1
        TextBoxFontSize.TabIndex = t: t = t + 1
        y = y + 24
    #Else
        LabelLibgs.Visible = False
        TextBoxLibgs.Visible = False
        ButtonLibgsPath.Visible = False
        LabelTeXExtraPath.Visible = False
        TextBoxTeXExtraPath.Visible = False
        LabelWindowSize.Visible = False
        LabelWindowHeight.Visible = False
        LabelWindowWidth.Visible = False
        TextBoxWindowHeight.Visible = False
        TextBoxWindowWidth.Visible = False
    #End If

    ' Buttons
    ButtonExportToXML.Top = y
    ButtonImportFromXML.Top = y
    ButtonExportToXML.TabIndex = t: t = t + 1
    ButtonImportFromXML.TabIndex = t: t = t + 1
    y = y + 34
    ButtonSetTemp.Top = y
    ButtonCancelTemp.Top = y
    ButtonReset.Top = y
    ButtonSetTemp.TabIndex = t: t = t + 1
    ButtonCancelTemp.TabIndex = t: t = t + 1
    ButtonReset.TabIndex = t: t = t + 1
    Me.Height = y + 58

    #If Mac Then
        ResizeUserForm Me
    #End If

    ShowAcceleratorTip Me.ButtonSetTemp
    ShowAcceleratorTip Me.ButtonCancelTemp
    ShowAcceleratorTip Me.ButtonReset
    ShowAcceleratorTip Me.ButtonImportFromXML
    ShowAcceleratorTip Me.ButtonExportToXML

End Sub

Private Sub ReadSavedSettings()
    Dim res As String
    res = GetITSetting("Abs Temp Dir", DEFAULT_TEMP_DIR)
    res = AddTrailingSlash(res)
    AbsPathTextBox.Text = res

    RelPathTextBox.Text = GetITSetting("Rel Temp Dir", vbNullString)

    AbsPathButton.value = GetITSetting("AbsOrRel", True)

    TextBoxTimeOut.Text = GetTimeOutSeconds()

    TextBoxFontSize.Text = GetITSetting("EditorFontSize", "10")

    TextBoxLuaLaTeXOptions.Text = GetLuaLaTeXOptions()
    TextBoxGhostscript.Text = GetGhostscriptCommand()
    TextBoxGhostscriptOptions.Text = GetGhostscriptOptions()
    TextBoxDvisvgmOptions.Text = CStr(GetITSetting("DvisvgmOptions", DEFAULT_DVISVGM_OPTIONS))

    TextBoxExternalEditor.Text = GetITSetting("Editor", DEFAULT_EDITOR)
    CheckBoxExternalEditor.value = GetITSetting("UseExternalEditor", False)
    If Not CheckBoxCreateProjectFolder Is Nothing Then
        CheckBoxCreateProjectFolder.value = GetITSetting("CreateProjectFolder", False)
    End If

    Dim UserProfile As String
    #If Mac Then
        UserProfile = vbNullString
    #Else
        UserProfile = Environ$("USERPROFILE")
    #End If

    TextBoxTeXExePath.Text = GetITSetting("TeXExePath", DEFAULT_TEX_EXE_PATH)

    ' We need to replace %USERPROFILE% by its actual value because that type of path does not play well with CreateProcess API call
    TextBoxLaTeXiT.Text = Replace(GetITSetting("LaTeXiT", DEFAULT_LATEXIT_METADATA_COMMAND), "%USERPROFILE%", UserProfile)
    TextBoxLibgs.Text = GetITSetting("Libgs", DEFAULT_LIBGS)
    TextBoxTeXExtraPath.Text = GetITSetting("TeXExtraPath", DEFAULT_TEX_EXTRA_PATH)

    CheckBoxAltText.value = GetITSetting("AddAltText", True)
    CheckBoxKeepTempFiles.value = GetITSetting("KeepTempFiles", True)
    If Not CheckBoxDebugMode Is Nothing Then
        CheckBoxDebugMode.value = CBool(GetITSetting("Debug", False))
    End If

    ' Latex editor window size on Mac
    TextBoxWindowHeight.Text = GetITSetting("LatexFormHeight", 320)
    TextBoxWindowWidth.Text = GetITSetting("LatexFormWidth", 385)
End Sub

Private Sub UserForm_Initialize()

    SetUserFormLayout

    ReadSavedSettings

    SetAbsRelDependencies
End Sub

' Settings stored as strings / numbers. Settings of older IguanaTex versions that no longer
' exist in this edition (engine, Picture output, Ghostscript, ImageMagick, TeX2img, ...) are ignored.
Private Function SZSettingsKeys() As Variant
    SZSettingsKeys = Array("ColorHex", _
                        "LatexCode", _
                        "Multipage", _
                        "ReadFromFilePath", _
                        "Abs Temp Dir", "Rel Temp Dir", "Temp Dir", _
                        "Editor", _
                        "TeXExePath", "TeXExtraPath", _
                        "LaTeXiT", "Libgs", _
                        "LuaLaTeXOptions", "GhostscriptCommand", "GhostscriptOptions", "DvisvgmOptions", _
                        "FontMain", "FontJapanese", "FontMath", _
                        "TemplateSortedList", "TemplateNameSortedList")
End Function

Private Function DWORDSettingsKeys() As Variant
    DWORDSettingsKeys = Array( _
                        "Debug", "AbsOrRel", _
                        "PointSize", _
                        "ChooseColor", _
                        "ResetFormat", _
                        "LatexCodeCursor", _
                        "EditorFontSize", _
                        "LatexFormWrap", _
                        "LatexFormHeight", "LatexFormWidth", _
                        "UseExternalEditor", "CreateProjectFolder", _
                        "TimeOutTime", _
                        "AddAltText", _
                        "KeepTempFiles")
End Function

Private Function ObsoleteSettingsKeys() As Variant
    ObsoleteSettingsKeys = Array("Transparent", "OutputDpi", "BitmapVector", _
                        "LoadVectorFileScaling", "LoadVectorFileCalibrationX", "LoadVectorFileCalibrationY", _
                        "LoadVectorFileConvertLines", "LoadVectorFileOutputTypeIdx", "LoadVectorFileCleanUp", _
                        "VectorOutputType", "PictureOutputType", "VectorOutputTypeIdx", "PictureOutputTypeIdx", _
                        "GS Command", "IMconv", "TeX2img Command", _
                        "VectorScalingX", "VectorScalingY", "BitmapScalingX", "BitmapScalingY", _
                        "LaTeXEngineID", "UseLatexmk")
End Function

Private Sub StoreImportedSetting(ByVal settingName As String, ByVal settingValue As String, ByRef Unknown As String)
    If IsInArray(SZSettingsKeys(), settingName) Then
        SetITSetting settingName, REG_SZ, settingValue
    ElseIf IsInArray(DWORDSettingsKeys(), settingName) Then
        SetITSetting settingName, REG_DWORD, CLng(val(settingValue))
    ElseIf IsInArray(ObsoleteSettingsKeys(), settingName) Then
        ' setting from an older IguanaTex version: ignored
    ElseIf Left$(settingName, 8) = "Template" Then
        If InStr(settingName, "TemplateCodeSelStart") Then
            SetITSetting settingName, REG_DWORD, CLng(val(settingValue))
        ElseIf InStr(settingName, "TemplateCode") Or InStr(settingName, "TemplateTempFolder") Then
            SetITSetting settingName, REG_SZ, settingValue
        ElseIf InStr(settingName, "TemplateLaTeXEngineID") Or InStr(settingName, "TemplateBitmapVector") _
            Or InStr(settingName, "TemplateDPI") Then
            ' per-template engine/output/dpi of older versions: ignored
        Else
            Unknown = Unknown & vbCrLf & settingName
        End If
    Else
        Unknown = Unknown & vbCrLf & settingName
    End If
End Sub

Private Sub ReadSettingsFromFileIntoRegistry(FilePath As String)
    Dim XMLText As String
    Dim XMLLines() As String
    Dim Unknown As String

    ' Read XML file
    If FileExists(FilePath) And GetExtension(FilePath) = "xml" Then
        XMLText = ReadAll(FilePath)
    Else
        MsgBox ("The file does not exist or is not an .xml file.")
        Exit Sub
    End If
    XMLLines = Split(XMLText, vbLf)
    Dim i As Long
    Dim settingName As String
    Dim settingValue As String
    Dim thisXMLLine As String
    Dim inSetting As Boolean
    Dim completeSetting As Boolean
    inSetting = False
    completeSetting = False
    For i = LBound(XMLLines) To UBound(XMLLines)
        thisXMLLine = XMLLines(i)
        If InStr(thisXMLLine, "<Setting Name='") > 0 Then
            thisXMLLine = Right(thisXMLLine, Len(thisXMLLine) - InStr(thisXMLLine, "'"))
            settingName = Left(thisXMLLine, InStr(thisXMLLine, "'") - 1)
            thisXMLLine = Right(thisXMLLine, Len(thisXMLLine) - InStr(thisXMLLine, "'") - 1)
            If InStr(thisXMLLine, "</Setting>") > 0 Then
                inSetting = False
                completeSetting = True
                settingValue = Left(thisXMLLine, InStr(thisXMLLine, "</Setting>") - 1)
            Else
                settingValue = thisXMLLine
                inSetting = True
                completeSetting = False
            End If
        ElseIf inSetting Then
            ' Keep adding to the settingValue until we hit "</Setting>"
            If InStr(thisXMLLine, "</Setting>") > 0 Then
                inSetting = False
                completeSetting = True
                settingValue = settingValue & vbLf & Left(thisXMLLine, InStr(thisXMLLine, "</Setting>") - 1)
            Else
                settingValue = settingValue & vbLf & thisXMLLine
                completeSetting = False
            End If
        End If
        If completeSetting Then
            StoreImportedSetting settingName, settingValue, Unknown
            completeSetting = False
        End If
    Next i
    If Unknown <> vbNullString Then
        MsgBox "The following unknown settings were ignored:" & Unknown
    End If
End Sub

Private Function MakeXMLString(SettingsKey As String, DefaultValue As Variant) As String
    Dim res As String
    res = CStr(GetITSetting(SettingsKey, DefaultValue))
    MakeXMLString = "<Setting Name='" & SettingsKey & "'>" & res & "</Setting>" & vbLf
End Function

Public Sub WriteSettingsToFile(FullFilePath As String)
    Dim xmlContent As String
    Dim TemplateSortedList() As String
    Dim TemplateID As Long
    Dim FolderPath As String
    Dim FilePath As String
    Dim Extension As String

    FolderPath = GetFolderFromPath(FullFilePath)
    FilePath = GetFileFromPath(FullFilePath)
    Extension = "." & GetExtension(FullFilePath)

    On Error GoTo FileNotWritable
    If IsPathWritable(FolderPath) And FilePath <> vbNullString And Extension = ".xml" Then

        ' We first save the settings to registry so that we know what is retrieved from registry is reasonable
        SaveSettings

        xmlContent = "<Settings>" & vbLf

        ' Main Settings
        xmlContent = xmlContent & MakeXMLString("Abs Temp Dir", DEFAULT_TEMP_DIR)
        xmlContent = xmlContent & MakeXMLString("Rel Temp Dir", vbNullString)
        xmlContent = xmlContent & MakeXMLString("Temp Dir", DEFAULT_TEMP_DIR)
        xmlContent = xmlContent & MakeXMLString("TimeOutTime", DEFAULT_TIMEOUT)
        xmlContent = xmlContent & MakeXMLString("EditorFontSize", "10")
        xmlContent = xmlContent & MakeXMLString("LuaLaTeXOptions", DEFAULT_LUALATEX_OPTIONS)
        xmlContent = xmlContent & MakeXMLString("GhostscriptCommand", DEFAULT_GS_COMMAND)
        xmlContent = xmlContent & MakeXMLString("GhostscriptOptions", DEFAULT_GS_OPTIONS)
        xmlContent = xmlContent & MakeXMLString("DvisvgmOptions", DEFAULT_DVISVGM_OPTIONS)
        xmlContent = xmlContent & MakeXMLString("Editor", DEFAULT_EDITOR)
        xmlContent = xmlContent & MakeXMLString("TeXExePath", DEFAULT_TEX_EXE_PATH)
        xmlContent = xmlContent & MakeXMLString("Libgs", DEFAULT_LIBGS)
        xmlContent = xmlContent & MakeXMLString("TeXExtraPath", DEFAULT_TEX_EXTRA_PATH)
        xmlContent = xmlContent & MakeXMLString("LatexFormHeight", 320)
        xmlContent = xmlContent & MakeXMLString("LatexFormWidth", 385)
        xmlContent = xmlContent & MakeXMLString("LaTeXiT", DEFAULT_LATEXIT_METADATA_COMMAND)
        xmlContent = xmlContent & MakeXMLString("AbsOrRel", 1)
        xmlContent = xmlContent & MakeXMLString("UseExternalEditor", 0)
        xmlContent = xmlContent & MakeXMLString("CreateProjectFolder", 0)
        xmlContent = xmlContent & MakeXMLString("AddAltText", 1)
        xmlContent = xmlContent & MakeXMLString("KeepTempFiles", 1)
        ' Ribbon fonts
        xmlContent = xmlContent & MakeXMLString("FontMain", vbNullString)
        xmlContent = xmlContent & MakeXMLString("FontJapanese", vbNullString)
        xmlContent = xmlContent & MakeXMLString("FontMath", vbNullString)
        ' LatexForm settings
        xmlContent = xmlContent & MakeXMLString("Debug", 0)
        xmlContent = xmlContent & MakeXMLString("ChooseColor", 0)
        xmlContent = xmlContent & MakeXMLString("ColorHex", "000000")
        xmlContent = xmlContent & MakeXMLString("ResetFormat", 0)
        xmlContent = xmlContent & MakeXMLString("PointSize", "20")
        xmlContent = xmlContent & MakeXMLString("LatexCode", DEFAULT_LATEX_CODE)
        xmlContent = xmlContent & MakeXMLString("LatexCodeCursor", 0)
        xmlContent = xmlContent & MakeXMLString("Multipage", 0)
        xmlContent = xmlContent & MakeXMLString("LatexFormWrap", 1)
        xmlContent = xmlContent & MakeXMLString("ReadFromFilePath", vbNullString)
        xmlContent = xmlContent & MakeXMLString("TemplateSortedList", "0")
        xmlContent = xmlContent & MakeXMLString("TemplateNameSortedList", "New Template")
        ' Template settings
        TemplateSortedList = Split(GetITSetting("TemplateSortedList", "0"), "|", , vbTextCompare)
        For TemplateID = LBound(TemplateSortedList) To UBound(TemplateSortedList) - 1
            xmlContent = xmlContent & MakeXMLString("TemplateCode" & TemplateID, vbNullString)
            xmlContent = xmlContent & MakeXMLString("TemplateCodeSelStart" & TemplateID, 0)
            xmlContent = xmlContent & MakeXMLString("TemplateTempFolder" & TemplateID, vbNullString)
        Next TemplateID

        xmlContent = xmlContent & "</Settings>"

        WriteToFile FolderPath, FilePath, Extension, xmlContent

        MsgBox ("Settings successfully exported to " & FullFilePath)
    Else
        MsgBox "Path is not writable or extension is not .xml."
        Exit Sub
    End If
    On Error GoTo 0

Exit Sub

FileNotWritable:
   MsgBox "An error occurred while trying to write the XML file."
End Sub
