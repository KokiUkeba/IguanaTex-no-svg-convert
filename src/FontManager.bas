Attribute VB_Name = "FontManager"
Option Explicit

' Font management for the LuaLaTeX edition.
'
' Three fonts can be chosen in the ribbon (and are stored in the registry):
'   - Main (Latin) font  -> fontspec           \setmainfont{...}
'   - Japanese font      -> luatexja-fontspec  \setmainjfont{...}
'   - Math font          -> unicode-math       \setmathfont{...}
' An empty value means "do not touch": the package is not loaded and the document's own
' settings (or the LaTeX defaults) are used.
'
' A font value may start with fontspec options in brackets, e.g. "[Scale=0.95]TeX Gyre Termes".
'
' The Japanese font gets Scale=1 unless the value has its own Scale option: LuaTeX-ja scales
' Japanese fonts down by default (ltjsarticle: 0.924715, other classes: about 0.962), so a
' 20 pt display would otherwise show Japanese at about 18.5 pt, smaller than a 20 pt
' PowerPoint text box.
'
' The setup is never written into the user's LaTeX code. Instead, a small wrapper file is
' compiled with -jobname=IguanaTex_tmp; it registers the setup in the LaTeX hook
' "begindocument/before" (i.e. after the user's preamble, so after amsmath) and then
' \input's the user's file. Line numbers in the log therefore still match the user's code.

Public Const FONT_KIND_MAIN As String = "Main"
Public Const FONT_KIND_JAPANESE As String = "Japanese"
Public Const FONT_KIND_MATH As String = "Math"

Private Const REG_FONT_MAIN As String = "FontMain"
Private Const REG_FONT_JAPANESE As String = "FontJapanese"
Private Const REG_FONT_MATH As String = "FontMath"

Private TheRibbon As IRibbonUI

Private Const FONT_LIST_TEX_MAIN As String = "Latin Modern Roman|TeX Gyre Termes|TeX Gyre Pagella|TeX Gyre Heros|Libertinus Serif|STIX Two Text"
Private Const FONT_LIST_TEX_JAPANESE As String = "HaranoAjiMincho-Regular|HaranoAjiGothic-Regular|IPAexMincho|IPAexGothic"
Private Const FONT_LIST_TEX_MATH As String = "Latin Modern Math|New Computer Modern Math|TeX Gyre Termes Math|TeX Gyre Pagella Math|Libertinus Math|STIX Two Math|XITS Math|Fira Math"
Private Const FONT_LIST_DEFAULT_LABEL As String = "(default)"

Private FontListLoaded As Boolean
Private ListMain As Collection
Private ListJapanese As Collection
Private ListMath As Collection
' Per font (key FontKey): name shown in the galleries, Windows face name used for the preview
Private DisplayNames As Collection
Private FaceNames As Collection
' Font files of the fonts that are not installed in Windows (TeX Live math fonts), key FontKey
Private FontFiles As Collection
' Preview pictures of the gallery items (key FontKey; "(default)" under its own key)
Private PreviewPictures As Collection

' ---------------------------------------------------------------------------
' Stored (ribbon) fonts
' ---------------------------------------------------------------------------

Private Function RegKeyForKind(ByVal Kind As String) As String
    Select Case Kind
        Case FONT_KIND_MAIN: RegKeyForKind = REG_FONT_MAIN
        Case FONT_KIND_JAPANESE: RegKeyForKind = REG_FONT_JAPANESE
        Case FONT_KIND_MATH: RegKeyForKind = REG_FONT_MATH
        Case Else: RegKeyForKind = vbNullString
    End Select
End Function

Public Function GetRibbonFont(ByVal Kind As String) As String
    Dim Key As String
    Key = RegKeyForKind(Kind)
    If Key = vbNullString Then Exit Function
    GetRibbonFont = NormalizeFontSpec(CStr(GetITSetting(Key, vbNullString)))
End Function

Public Sub SetRibbonFont(ByVal Kind As String, ByVal FontSpec As String)
    Dim Key As String
    Key = RegKeyForKind(Kind)
    If Key = vbNullString Then Exit Sub
    SetITSetting Key, REG_SZ, NormalizeFontSpec(FontSpec)
End Sub

' Trim the value and map the "(default)" placeholder to an empty string
Public Function NormalizeFontSpec(ByVal FontSpec As String) As String
    Dim s As String
    s = Trim$(Replace(Replace(FontSpec, vbCr, vbNullString), vbLf, vbNullString))
    If LCase$(s) = "(default)" Or LCase$(s) = "default" Or s = "-" Then s = vbNullString
    NormalizeFontSpec = s
End Function

' ---------------------------------------------------------------------------
' LaTeX setup generation
' ---------------------------------------------------------------------------

' "[opts]Name" -> "\cmd[opts]{Name}", "Name" -> "\cmd{Name}"
' Adds Scale=1 to a Japanese font value unless it already has a Scale option
Private Function WithJapaneseScale(ByVal FontSpec As String) As String
    Dim p As Long
    If Left$(FontSpec, 1) = "[" Then
        p = InStr(FontSpec, "]")
        If p > 0 Then
            If InStr(1, Mid$(FontSpec, 1, p), "Scale", vbTextCompare) > 0 Then
                WithJapaneseScale = FontSpec
            ElseIf Trim$(Mid$(FontSpec, 2, p - 2)) = vbNullString Then
                WithJapaneseScale = "[Scale=1]" & Mid$(FontSpec, p + 1)
            Else
                WithJapaneseScale = "[Scale=1," & Mid$(FontSpec, 2)
            End If
            Exit Function
        End If
    End If
    WithJapaneseScale = "[Scale=1]" & FontSpec
End Function

Private Function FontCommand(ByVal Cmd As String, ByVal FontSpec As String) As String
    Dim Opts As String, FontName As String, p As Long
    FontName = FontSpec
    Opts = vbNullString
    If Left$(FontSpec, 1) = "[" Then
        p = InStr(FontSpec, "]")
        If p > 0 Then
            Opts = Mid$(FontSpec, 1, p)
            FontName = Trim$(Mid$(FontSpec, p + 1))
        End If
    End If
    FontCommand = Cmd & Opts & "{" & FontName & "}%"
End Function

Public Function IsValidHexColor(ByVal Hex6 As String) As Boolean
    Dim i As Long, ch As String
    IsValidHexColor = False
    If Len(Hex6) <> 6 Then Exit Function
    For i = 1 To 6
        ch = UCase$(Mid$(Hex6, i, 1))
        If InStr("0123456789ABCDEF", ch) = 0 Then Exit Function
    Next i
    IsValidHexColor = True
End Function

' Returns the contents of the wrapper file, or an empty string when nothing has to be injected
Public Function BuildWrapperTeX(ByVal MainFont As String, ByVal JapaneseFont As String, ByVal MathFont As String, _
                                ByVal UseColor As Boolean, ByVal ColorHex As String, _
                                ByVal UserFileName As String) As String
    Dim body As String
    MainFont = NormalizeFontSpec(MainFont)
    JapaneseFont = NormalizeFontSpec(JapaneseFont)
    MathFont = NormalizeFontSpec(MathFont)
    If UseColor Then UseColor = IsValidHexColor(ColorHex)

    If MainFont = vbNullString And JapaneseFont = vbNullString And MathFont = vbNullString And Not UseColor Then
        BuildWrapperTeX = vbNullString
        Exit Function
    End If

    body = "% Generated by IguanaTex: font/color setup applied after the document preamble" & NEWLINE
    If MathFont <> vbNullString Then
        ' \mathrm (used e.g. by siunitx for units) takes the math font's upright letters instead of
        ' the text font. Passed before the user's preamble, so that a \PassOptionsToPackage{mathrm=text}
        ' {unicode-math} there still wins.
        body = body & "\PassOptionsToPackage{mathrm=sym}{unicode-math}%" & NEWLINE
    End If
    body = body & "\AddToHook{begindocument/before}{%" & NEWLINE
    If MainFont <> vbNullString Or JapaneseFont <> vbNullString Then
        body = body & "\usepackage{fontspec}%" & NEWLINE
    End If
    If MainFont <> vbNullString Then
        body = body & FontCommand("\setmainfont", MainFont) & NEWLINE
    End If
    If JapaneseFont <> vbNullString Then
        body = body & "\usepackage{luatexja-fontspec}%" & NEWLINE
        body = body & FontCommand("\setmainjfont", WithJapaneseScale(JapaneseFont)) & NEWLINE
    End If
    If MathFont <> vbNullString Then
        body = body & "\usepackage{unicode-math}%" & NEWLINE
        body = body & FontCommand("\setmathfont", MathFont) & NEWLINE
    End If
    If UseColor Then
        body = body & "\usepackage{xcolor}%" & NEWLINE
    End If
    body = body & "}%" & NEWLINE
    If UseColor Then
        body = body & "\AddToHook{begindocument/end}{\color[HTML]{" & UCase$(ColorHex) & "}}%" & NEWLINE
    End If
    body = body & "\input{" & UserFileName & "}" & NEWLINE
    BuildWrapperTeX = body
End Function

' Short human-readable description, used in the editor window
Public Function FontSummary(ByVal MainFont As String, ByVal JapaneseFont As String, ByVal MathFont As String) As String
    Dim parts As String
    MainFont = NormalizeFontSpec(MainFont)
    JapaneseFont = NormalizeFontSpec(JapaneseFont)
    MathFont = NormalizeFontSpec(MathFont)
    If MainFont <> vbNullString Then parts = parts & " / " & MainFont
    If JapaneseFont <> vbNullString Then parts = parts & " / JA: " & JapaneseFont
    If MathFont <> vbNullString Then parts = parts & " / Math: " & MathFont
    If parts = vbNullString Then
        FontSummary = "(document fonts)"
    Else
        FontSummary = Mid$(parts, 4)
    End If
End Function

' ---------------------------------------------------------------------------
' Ribbon callbacks
' ---------------------------------------------------------------------------

Public Sub RibbonOnLoad(ribbon As IRibbonUI)
    Set TheRibbon = ribbon
    InitializeAddin ' Auto_Open of the add-in does not always run
End Sub

Public Sub ActivateIguanaTexTab()
    On Error Resume Next
    If Not TheRibbon Is Nothing Then TheRibbon.ActivateTab "IguanaTexLuaTab"
End Sub

Public Sub InvalidateRibbon()
    On Error Resume Next
    If Not TheRibbon Is Nothing Then TheRibbon.Invalidate
End Sub

' Refresh one ribbon control (cheaper than InvalidateRibbon, which also rebuilds the font galleries)
Public Sub InvalidateRibbonControl(ByVal ControlID As String)
    On Error Resume Next
    If Not TheRibbon Is Nothing Then TheRibbon.InvalidateControl ControlID
End Sub

Private Function KindFromControl(control As IRibbonControl) As String
    Select Case control.Tag
        Case FONT_KIND_MAIN, FONT_KIND_JAPANESE, FONT_KIND_MATH
            KindFromControl = control.Tag
        Case Else
            KindFromControl = vbNullString
    End Select
End Function

Private Function KindLabel(ByVal Kind As String) As String
    Select Case Kind
        Case FONT_KIND_JAPANESE: KindLabel = "Japanese"
        Case FONT_KIND_MATH: KindLabel = "Math"
        Case Else: KindLabel = "Main"
    End Select
End Function

' Gallery label: "Main: <font>", the font under its displayed (Japanese) name
Public Sub RibbonFont_GetLabel(control As IRibbonControl, ByRef returnedVal)
    Dim Kind As String, v As String
    Kind = KindFromControl(control)
    v = GetRibbonFont(Kind)
    If v = vbNullString Then v = FONT_LIST_DEFAULT_LABEL Else v = FontDisplayName(v)
    returnedVal = KindLabel(Kind) & ": " & v
End Sub

Public Sub RibbonFont_GetScreentip(control As IRibbonControl, ByRef returnedVal)
    Dim v As String
    v = GetRibbonFont(KindFromControl(control))
    If v = vbNullString Then v = FONT_LIST_DEFAULT_LABEL
    returnedVal = KindLabel(KindFromControl(control)) & " font: " & v
End Sub

' Selecting an item of a gallery
Public Sub RibbonFont_OnAction(control As IRibbonControl, selectedId As String, selectedIndex As Integer)
    Dim Kind As String
    Kind = KindFromControl(control)
    If selectedIndex <= 0 Then
        SetRibbonFont Kind, vbNullString
    Else
        Dim col As Collection
        Set col = FontListFor(Kind)
        If selectedIndex <= col.Count Then SetRibbonFont Kind, col(selectedIndex)
    End If
    InvalidateRibbon
End Sub

' "Type a font name..." button at the bottom of each gallery
Public Sub RibbonFont_TypeName(control As IRibbonControl)
    Dim Kind As String, v As String
    Kind = control.Tag
    If RegKeyForKind(Kind) = vbNullString Then Exit Sub
    v = InputBox("LuaLaTeX name of the " & LCase$(KindLabel(Kind)) & " font (empty = default)." & vbNewLine & _
                 "Options may be prefixed, e.g. [Scale=0.95]TeX Gyre Termes", "IguanaTeX - " & KindLabel(Kind) & " font", GetRibbonFont(Kind))
    If StrPtr(v) = 0 Then Exit Sub ' Cancel
    SetRibbonFont Kind, v
    InvalidateRibbon
End Sub

Public Sub RibbonFont_GetSelectedItemIndex(control As IRibbonControl, ByRef returnedVal)
    Dim Kind As String, v As String, col As Collection, i As Long
    Kind = KindFromControl(control)
    v = GetRibbonFont(Kind)
    returnedVal = -1
    If v = vbNullString Then
        returnedVal = 0
        Exit Sub
    End If
    Set col = FontListFor(Kind)
    For i = 1 To col.Count
        If StrComp(col(i), v, vbTextCompare) = 0 Then
            returnedVal = i
            Exit Sub
        End If
    Next i
End Sub

Public Sub RibbonClearFonts(control As IRibbonControl)
    SetRibbonFont FONT_KIND_MAIN, vbNullString
    SetRibbonFont FONT_KIND_JAPANESE, vbNullString
    SetRibbonFont FONT_KIND_MATH, vbNullString
    InvalidateRibbon
End Sub

Public Sub RibbonApplyFontsToSelection(control As IRibbonControl)
    ApplyRibbonFontsToSelection
End Sub

' ---------------------------------------------------------------------------
' Font lists for the ribbon (fonts installed on this PC + fonts bundled with TeX Live)
' ---------------------------------------------------------------------------
'
' The installed fonts are listed once by a texlua script (resources\fontlist.lua, embedded in
' module FontListScript): it takes the families from LuaLaTeX's own font database
' (luaotfload-tool --list), keeps those in the Windows font folders, and reads each font's
' OS/2 table (JIS code page -> Japanese) and MATH table (-> math font). Only names LuaLaTeX
' can find are listed (an unknown name makes LuaLaTeX rebuild its font database on every run). The result is cached in
' %APPDATA%\IguanaTex\fontlist3.txt (UTF-16); "Refresh font list" in the ribbon rebuilds it.
' Each line also gives the name to show (the Japanese name of the font when it has one) and the
' Windows face name used to draw the name in its own font in the ribbon galleries.

Private Function FontKey(ByVal FontName As String) As String
    FontKey = "k" & LCase$(Replace(Trim$(FontName), " ", vbNullString))
End Function

Private Sub AddUniqueFont(col As Collection, ByVal FontName As String)
    FontName = Trim$(FontName)
    If FontName = vbNullString Then Exit Sub
    On Error Resume Next
    col.Add FontName, FontKey(FontName)
    On Error GoTo 0
End Sub

Private Function LookupString(col As Collection, ByVal Key As String) As String
    LookupString = vbNullString
    If col Is Nothing Then Exit Function
    On Error Resume Next
    LookupString = col(Key)
    On Error GoTo 0
End Function

' Name shown in the ribbon for a LuaLaTeX font name (options in brackets are kept)
Public Function FontDisplayName(ByVal FontSpec As String) As String
    Dim Opts As String, FontName As String, p As Long, d As String
    FontName = NormalizeFontSpec(FontSpec)
    If Left$(FontName, 1) = "[" Then
        p = InStr(FontName, "]")
        If p > 0 Then
            Opts = Left$(FontName, p)
            FontName = Trim$(Mid$(FontName, p + 1))
        End If
    End If
    If Not FontListLoaded Then
        ' do not run texlua just to show a label: wait until a list is opened
        Dim fs As New FileSystemObject
        If FontListCacheFile() <> vbNullString Then
            If fs.FileExists(FontListCacheFile()) Then LoadFontLists
        End If
    End If
    d = LookupString(DisplayNames, FontKey(FontName))
    If d = vbNullString Then d = FontName
    FontDisplayName = Opts & d
End Function

Private Sub AddFontPresets(col As Collection, ByVal Presets As String)
    Dim v As Variant
    For Each v In Split(Presets, "|")
        AddUniqueFont col, CStr(v)
    Next v
End Sub

Private Function FontListFolder() As String
    #If Mac Then
        FontListFolder = vbNullString
    #Else
        FontListFolder = Environ$("APPDATA") & "\IguanaTex\"
    #End If
End Function

Public Function FontListCacheFile() As String
    #If Mac Then
        FontListCacheFile = vbNullString
    #Else
        FontListCacheFile = FontListFolder() & "fontlist3.txt"
    #End If
End Function

' Builds %APPDATA%\IguanaTex\fontlist3.txt. Returns True on success.
Public Function RefreshFontList(Optional ByVal ShowErrors As Boolean = False) As Boolean
    RefreshFontList = False
    #If Mac Then
        If ShowErrors Then MsgBox "The list of installed fonts is only available on Windows. Type the font name in the box instead."
    #Else
        Dim fs As New FileSystemObject
        Dim Folder As String, ScriptFile As String, OutFile As String, TmpOut As String
        Folder = FontListFolder()
        On Error GoTo Failed
        If Not fs.FolderExists(Folder) Then fs.CreateFolder Folder
        ScriptFile = Folder & "fontlist.lua"
        OutFile = FontListCacheFile()
        TmpOut = Folder & "fontlist.tmp"
        If fs.FileExists(TmpOut) Then fs.DeleteFile TmpOut
        
        Dim ts As TextStream
        Set ts = fs.CreateTextFile(ScriptFile, True, False)
        ts.Write FontListLuaScript()
        ts.Close
        
        ' texlua and luaotfload-tool, with the same prefix as the other TeX programs
        Dim TeXExePath As String, Lot As String
        TeXExePath = GetITSetting("TeXExePath", DEFAULT_TEX_EXE_PATH)
        If Left$(TeXExePath, 4) = "wsl " Then
            Lot = "luaotfload-tool"
        Else
            Lot = TeXExePath & "luaotfload-tool"
        End If
        
        Dim RunCommand As String, RetVal As Long
        RunCommand = ConversionCommand("texlua", vbNullString) & " """ & ScriptFile & """ """ & TmpOut & """ """ & Lot & """"
        RetVal = Execute(RunCommand, Folder, False, 300000) ' milliseconds
        If RetVal <> 0 Or Not fs.FileExists(TmpOut) Then GoTo Failed
        If fs.GetFile(TmpOut).Size < 8 Then GoTo Failed
        If fs.FileExists(OutFile) Then fs.DeleteFile OutFile
        fs.MoveFile TmpOut, OutFile
        RefreshFontList = True
        FontListLoaded = False
        Exit Function
Failed:
        If ShowErrors Then
            MsgBox "Could not list the fonts installed on this PC." & vbNewLine & _
                   "(command: " & RunCommand & ")" & vbNewLine & _
                   "You can still type any font name in the font boxes.", vbExclamation
        End If
    #End If
End Function

Private Sub LoadFontLists()
    Set ListMain = New Collection
    Set ListJapanese = New Collection
    Set ListMath = New Collection
    Set DisplayNames = New Collection
    Set FaceNames = New Collection
    Set FontFiles = New Collection
    Set PreviewPictures = New Collection
    
    #If Mac Then
    #Else
        Dim fs As New FileSystemObject
        Dim CacheFile As String
        CacheFile = FontListCacheFile()
        If Not fs.FileExists(CacheFile) Then RefreshFontList False
        If fs.FileExists(CacheFile) Then
            On Error Resume Next
            Dim ts As TextStream, ln As String, parts() As String
            Set ts = fs.OpenTextFile(CacheFile, ForReading, False, TristateTrue)
            Do While Not ts.AtEndOfStream
                ln = ts.ReadLine
                If Left$(ln, 1) = ChrW$(&HFEFF) Then ln = Mid$(ln, 2)
                parts = Split(ln, vbTab)
                If UBound(parts) >= 2 Then
                    If parts(2) <> vbNullString Then
                        If UBound(parts) >= 4 Then
                            DisplayNames.Add parts(3), FontKey(parts(2))
                            FaceNames.Add parts(4), FontKey(parts(2))
                        End If
                        If UBound(parts) >= 5 Then
                            If parts(5) <> vbNullString Then FontFiles.Add parts(5), FontKey(parts(2))
                        End If
                        If parts(1) = "1" Then
                            AddUniqueFont ListMath, parts(2)
                        Else
                            AddUniqueFont ListMain, parts(2)
                            If parts(0) = "1" Then AddUniqueFont ListJapanese, parts(2)
                        End If
                    End If
                End If
            Loop
            ts.Close
            On Error GoTo 0
        End If
    #End If
    
    ' Fonts that come with TeX Live (not installed in the OS), after the PC fonts
    AddFontPresets ListMain, FONT_LIST_TEX_MAIN
    AddFontPresets ListJapanese, FONT_LIST_TEX_JAPANESE
    AddFontPresets ListMath, FONT_LIST_TEX_MATH
    FontListLoaded = True
End Sub

Private Function FontListFor(ByVal Kind As String) As Collection
    If Not FontListLoaded Then LoadFontLists
    Select Case Kind
        Case FONT_KIND_JAPANESE: Set FontListFor = ListJapanese
        Case FONT_KIND_MATH: Set FontListFor = ListMath
        Case Else: Set FontListFor = ListMain
    End Select
End Function

Public Sub RibbonFont_GetItemCount(control As IRibbonControl, ByRef returnedVal)
    returnedVal = FontListFor(KindFromControl(control)).Count + 1
End Sub

Public Sub RibbonFont_GetItemLabel(control As IRibbonControl, index As Integer, ByRef returnedVal)
    If index <= 0 Then
        returnedVal = FONT_LIST_DEFAULT_LABEL
    Else
        Dim col As Collection
        Set col = FontListFor(KindFromControl(control))
        If index <= col.Count Then returnedVal = FontDisplayName(col(index)) Else returnedVal = vbNullString
    End If
End Sub

' Tooltip of an item: the name given to LuaLaTeX
Public Sub RibbonFont_GetItemScreentip(control As IRibbonControl, index As Integer, ByRef returnedVal)
    If index <= 0 Then
        returnedVal = "Keep the font of the LaTeX document"
    Else
        Dim col As Collection
        Set col = FontListFor(KindFromControl(control))
        If index <= col.Count Then returnedVal = col(index) Else returnedVal = vbNullString
    End If
End Sub

' Picture of an item: its name drawn in its own font (math fonts: followed by a formula sample)
Public Sub RibbonFont_GetItemImage(control As IRibbonControl, index As Integer, ByRef returnedVal)
    #If Mac Then
    #Else
        Dim col As Collection, FontName As String, Key As String, pic As IPictureDisp, IsMath As Boolean
        IsMath = (KindFromControl(control) = FONT_KIND_MATH)
        Set col = FontListFor(KindFromControl(control))
        If index <= 0 Then
            Key = "(default)"
        ElseIf index <= col.Count Then
            FontName = col(index)
            Key = FontKey(FontName)
        Else
            Exit Sub
        End If
        If IsMath Then Key = "math:" & Key
        On Error Resume Next
        Set pic = PreviewPictures(Key)
        On Error GoTo 0
        If pic Is Nothing Then
            If index <= 0 Then
                If IsMath Then
                    Set pic = FontNamePicture(FONT_LIST_DEFAULT_LABEL, vbNullString, vbNullString, PREVIEW_MATH_ITEM_WIDTH)
                Else
                    Set pic = FontNamePicture(FONT_LIST_DEFAULT_LABEL, vbNullString)
                End If
            Else
                Dim Face As String, FontFile As String
                Face = LookupString(FaceNames, FontKey(FontName))
                FontFile = LookupString(FontFiles, FontKey(FontName))
                ' a TeX Live font: load its file for this process; if that fails, use the UI font
                If FontFile <> vbNullString Then
                    If Not LoadPrivateFont(FontFile) Then Face = vbNullString
                End If
                ' TeX Live fonts that are not in the list file are drawn in the UI font
                If IsMath Then
                    If Face = vbNullString Then
                        Set pic = FontNamePicture(FontDisplayName(FontName), vbNullString, vbNullString, PREVIEW_MATH_ITEM_WIDTH)
                    Else
                        Set pic = FontNamePicture(FontDisplayName(FontName), Face, MathSampleText(), PREVIEW_MATH_ITEM_WIDTH)
                    End If
                Else
                    Set pic = FontNamePicture(FontDisplayName(FontName), Face)
                End If
            End If
            If Not pic Is Nothing Then PreviewPictures.Add pic, Key
        End If
        If Not pic Is Nothing Then Set returnedVal = pic
    #End If
End Sub

Public Sub RibbonFont_GetItemID(control As IRibbonControl, index As Integer, ByRef returnedVal)
    returnedVal = control.Id & "_" & CStr(index)
End Sub

' Used by the development self-test (tools\SelfTest.bas)
Public Function FontListCountForTest(ByVal Kind As String) As Long
    FontListCountForTest = FontListFor(Kind).Count + 1
End Function

Public Function FontListLabelForTest(ByVal Kind As String, ByVal index As Integer) As String
    If index <= 0 Then FontListLabelForTest = FONT_LIST_DEFAULT_LABEL Else FontListLabelForTest = FontListFor(Kind)(index)
End Function

Public Sub RibbonRefreshFontList(control As IRibbonControl)
    If RefreshFontList(True) Then
        LoadFontLists
        InvalidateRibbon
        MsgBox "Font list updated: " & ListMain.Count & " text fonts, " & ListJapanese.Count & " Japanese fonts, " & ListMath.Count & " math fonts.", vbInformation, "IguanaTeX"
    End If
End Sub
