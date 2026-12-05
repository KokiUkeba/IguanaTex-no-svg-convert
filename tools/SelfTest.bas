Attribute VB_Name = "SelfTest"
Option Explicit

Private TestEvents As AppEventHandler ' OpenSyncPrepare

' Development self-test, imported temporarily by tools\selftest.ps1 (not part of the add-in).

Private Function Desc(sh As Shape) As String
    Desc = "name=" & sh.Name & " type=" & sh.Type & " w=" & Format(sh.Width, "0.00") & " h=" & Format(sh.Height, "0.00") _
         & " out=" & sh.Tags("OUTPUTTYPE") & " fontset=" & sh.Tags("FONTSET") _
         & " main=[" & sh.Tags("FONTMAIN") & "] ja=[" & sh.Tags("FONTJA") & "] math=[" & sh.Tags("FONTMATH") & "]" _
         & " color=" & sh.Tags("CHOOSECOLOR") & "/" & sh.Tags("COLORHEX") & " engine=" & sh.Tags("LATEXENGINEID") _
         & " bv=" & sh.Tags("BitmapVector") & " alt=" & (Len(sh.AlternativeText) > 0)
End Function

Private Function MakeDisplay(ByVal Body As String, ByVal UseColor As Boolean, ByVal Hex6 As String) As Shape
    Load LatexForm
    LatexForm.TextWindow1.Text = DEFAULT_LATEX_CODE_PRE & Body & DEFAULT_LATEX_CODE_POST
    LatexForm.textboxSize.Text = "20"
    LatexForm.CheckBoxChooseColor.value = UseColor
    LatexForm.TextBoxChooseColor.Text = Hex6
    LatexForm.checkboxDebug.value = False
    LatexForm.ButtonRun.Caption = "Generate"
    LatexForm.ButtonRun_Click
    Set MakeDisplay = ActiveWindow.Selection.ShapeRange(1)
End Function

Public Function RunAll() As String
    Dim r As String
    Dim s1 As Shape, s2 As Shape, s3 As Shape
    Dim n1 As String, n2 As String
    Dim ja As String
    ja = ChrW(&H65E5) & ChrW(&H672C) & ChrW(&H8A9E) ' Japanese test text

    ' T1: no fonts, no color
    SetRibbonFont FONT_KIND_MAIN, vbNullString
    SetRibbonFont FONT_KIND_JAPANESE, vbNullString
    SetRibbonFont FONT_KIND_MATH, vbNullString
    ActiveWindow.Selection.Unselect
    Set s1 = MakeDisplay("$\displaystyle E=mc^2+\sum_{k=1}^n k$", False, "000000")
    n1 = s1.Name
    r = r & "T1 new/no fonts : " & Desc(s1) & vbLf

    ' T2: three fonts + color, Japanese text
    SetRibbonFont FONT_KIND_MAIN, "TeX Gyre Termes"
    SetRibbonFont FONT_KIND_JAPANESE, "Yu Mincho"
    SetRibbonFont FONT_KIND_MATH, "[Scale=1.0]TeX Gyre Termes Math"
    ActiveWindow.Selection.Unselect
    Set s2 = MakeDisplay("Text " & ja & " $\int_0^1 x^2\,dx=\frac13$", True, "C00000")
    n2 = s2.Name
    s2.Left = 100: s2.Top = 300
    r = r & "T2 new/fonts    : " & Desc(s2) & vbLf

    ' T3: regenerate T2 keeping its own fonts while the ribbon has other fonts
    SetRibbonFont FONT_KIND_MAIN, "TeX Gyre Pagella"
    SetRibbonFont FONT_KIND_JAPANESE, vbNullString
    SetRibbonFont FONT_KIND_MATH, "TeX Gyre Pagella Math"
    ActiveWindow.View.Slide.Shapes(n2).Select
    Load BatchEditForm
    BatchEditForm.ButtonRun_Click
    Set s3 = ActiveWindow.Selection.ShapeRange(1)
    n2 = s3.Name
    r = r & "T3 regen/keep   : " & Desc(s3) & vbLf

    ' T4: apply ribbon fonts (Pagella) to T1
    ActiveWindow.View.Slide.Shapes(n1).Select
    ApplyRibbonFontsToSelection
    Set s3 = ActiveWindow.Selection.ShapeRange(1)
    n1 = s3.Name
    r = r & "T4 apply fonts  : " & Desc(s3) & vbLf

    ' T5: batch: reset size to 40pt and remove color on T2
    ActiveWindow.View.Slide.Shapes(n2).Select
    Load BatchEditForm
    BatchEditForm.CheckBoxModifySize.value = True
    BatchEditForm.textboxSize.Text = "40"
    BatchEditForm.CheckBoxModifyColor.value = True
    BatchEditForm.CheckBoxChooseColor.value = False
    BatchEditForm.ButtonRun_Click
    Set s3 = ActiveWindow.Selection.ShapeRange(1)
    r = r & "T5 size40/nocol : " & Desc(s3) & vbLf

    RunAll = r
End Function

' Regenerate a display produced by the original IguanaTex (PNG picture tags) to check legacy handling
Public Function RunLegacy(ByVal PngPath As String) As String
    Dim sh As Shape
    Set sh = ActiveWindow.View.Slide.Shapes.AddPicture(PngPath, msoFalse, msoTrue, 400, 50, -1, -1)
    With sh.Tags
        .Add "LATEXADDIN", DEFAULT_LATEX_CODE_PRE & "$a^2+b^2=c^2$" & DEFAULT_LATEX_CODE_POST
        .Add "IGUANATEXSIZE", "20"
        .Add "BitmapVector", "0"
        .Add "OUTPUTTYPE", "PNG"
        .Add "OUTPUTDPI", "1200"
        .Add "ORIGINALHEIGHT", Str(sh.Height)
        .Add "ORIGINALWIDTH", Str(sh.Width)
        .Add "LATEXENGINEID", "1"
    End With
    sh.ScaleHeight 2 * 96 / 1200, msoFalse
    sh.ScaleWidth 2 * 96 / 1200, msoFalse
    Dim before As String
    before = "before: w=" & Format(sh.Width, "0.00") & " h=" & Format(sh.Height, "0.00")
    sh.Select
    Load BatchEditForm
    BatchEditForm.ButtonRun_Click
    RunLegacy = "T6 legacy PNG   : " & before & " -> " & Desc(ActiveWindow.Selection.ShapeRange(1)) & vbLf
End Function

Public Sub ShowFormForScreenshot(ByVal Which As String)
    ActivateIguanaTexTab
    Select Case Which
        Case "LatexForm": Load LatexForm: LatexForm.Show vbModeless
        Case "EditForm"
            Load LatexForm
            LatexForm.ButtonRun.Caption = "ReGenerate"
            LatexForm.CheckBoxReset.Visible = True
            LatexForm.CheckBoxResetFormat.Visible = True
            LatexForm.CheckBoxForcePreserveSize.Visible = True
            LatexForm.CheckBoxRibbonFonts.Enabled = True
            LatexForm.CheckBoxRibbonFonts.value = False
            LatexForm.Show vbModeless
        Case "SetTempForm": Load SetTempForm: SetTempForm.Show vbModeless
        Case "BatchEditForm": Load BatchEditForm: BatchEditForm.Show vbModeless
    End Select
End Sub

Public Sub CloseForms()
    Unload LatexForm
    Unload SetTempForm
    Unload BatchEditForm
End Sub

Public Sub Shot_LatexForm(): ShowFormForScreenshot "LatexForm": End Sub
Public Sub Shot_EditForm(): ShowFormForScreenshot "EditForm": End Sub
Public Sub Shot_SetTempForm(): ShowFormForScreenshot "SetTempForm": End Sub
Public Sub Shot_BatchEditForm(): ShowFormForScreenshot "BatchEditForm": End Sub

Public Function TestFontList() As String
    Dim t As Single, r As String, i As Integer, v As Variant, n As Variant
    t = Timer
    r = "refresh=" & RefreshFontList(True) & " (" & Format(Timer - t, "0.0") & "s)" & vbLf
    For Each n In Array("Main", "Japanese", "Math")
        Dim ctl As Object
        Dim cnt As Variant
        r = r & n & ": "
        ' emulate the ribbon calls through the list helpers
        cnt = FontListCountForTest(CStr(n))
        r = r & cnt & " items: "
        For i = 0 To IIf(cnt - 1 < 12, cnt - 1, 12)
            r = r & FontListLabelForTest(CStr(n), i) & " | "
        Next i
        r = r & " ... last=" & FontListLabelForTest(CStr(n), cnt - 1) & vbLf
    Next n
    TestFontList = r
End Function

Private Sub TLog(ByVal s As String)
    Dim f As Integer: f = FreeFile
    Open Environ$("TEMP") & "\iguanatex_selftest.log" For Append As #f
    Print #f, Format(Now, "hh:nn:ss") & " " & s
    Close #f
End Sub

Public Function TestJapaneseScale() As String
    Dim r As String, sh As Shape, kana As String, i As Long
    For i = 0 To 9: kana = kana & ChrW(&H3042 + 2 * i): Next i
    r = r & "wrap1: " & Replace(BuildWrapperTeX("", "MS Gothic", "", False, "", "x.tex"), vbCrLf, " ") & vbLf
    r = r & "wrap2: " & Replace(BuildWrapperTeX("", "[Scale=0.9]MS Gothic", "", False, "", "x.tex"), vbCrLf, " ") & vbLf
    r = r & "wrap3: " & Replace(BuildWrapperTeX("", "[BoldFont=MS Gothic]MS Gothic", "", False, "", "x.tex"), vbCrLf, " ") & vbLf
    SetRibbonFont FONT_KIND_MAIN, vbNullString
    SetRibbonFont FONT_KIND_JAPANESE, "MS Gothic"
    SetRibbonFont FONT_KIND_MATH, vbNullString
    ActiveWindow.Selection.Unselect
    Load LatexForm
    LatexForm.TextWindow1.Text = "\documentclass{ltjsarticle}" & vbCrLf & "\pagestyle{empty}" & vbCrLf & "\begin{document}" & vbCrLf & kana & vbCrLf & "\end{document}"
    LatexForm.textboxSize.Text = "20"
    LatexForm.CheckBoxChooseColor.value = False
    LatexForm.checkboxDebug.value = False
    LatexForm.ButtonRun.Caption = "Generate"
    LatexForm.ButtonRun_Click
    Set sh = ActiveWindow.Selection.ShapeRange(1)
    r = r & "display (10 kana, 20pt): w=" & Format(sh.Width, "0.00") & " h=" & Format(sh.Height, "0.00") & " ja=[" & sh.Tags("FONTJA") & "]" & vbLf
    Dim tb As Shape
    Set tb = ActiveWindow.View.Slide.Shapes.AddTextbox(1, 50, 300, 400, 50)
    tb.TextFrame.WordWrap = msoFalse
    tb.TextFrame.AutoSize = ppAutoSizeShapeToFitText
    tb.TextFrame.MarginLeft = 0: tb.TextFrame.MarginRight = 0
    tb.TextFrame.TextRange.Text = kana
    tb.TextFrame.TextRange.Font.NameFarEast = "MS Gothic"
    tb.TextFrame.TextRange.Font.Size = 20
    r = r & "textbox (MS Gothic 20pt): text width=" & Format(tb.TextFrame.TextRange.BoundWidth, "0.00") & vbLf
    TestJapaneseScale = r
End Function

' --- Linking displays to .tex files of the project folder (ProjectLink) ---------------------

Private Function LinkDesc(sh As Shape) As String
    LinkDesc = "id=" & sh.Tags("IGUANATEXID") & " file=" & sh.Tags("IGUANATEXFILE") & " sync=" & sh.Tags("IGUANATEXSYNC")
End Function

Private Function GenerateNew(ByVal Body As String) As Shape
    ActiveWindow.Selection.Unselect
    Load LatexForm
    LatexForm.TextWindow1.Text = DEFAULT_LATEX_CODE_PRE & Body & DEFAULT_LATEX_CODE_POST
    LatexForm.textboxSize.Text = "20"
    LatexForm.CheckBoxChooseColor.value = False
    LatexForm.checkboxDebug.value = False
    LatexForm.ButtonRun.Caption = "Generate"
    LatexForm.ButtonRun_Click
    Set GenerateNew = ActiveWindow.Selection.ShapeRange(1)
End Function

Private Function Check(ByVal Name As String, ByVal Ok As Boolean, Optional ByVal Info As String = "") As String
    Check = IIf(Ok, "PASS ", "FAIL ") & Name & IIf(Info <> "", "  [" & Info & "]", "") & vbLf
End Function

Private Function FileHas(ByVal path As String, ByVal s As String) As Boolean
    FileHas = InStr(ReadAll(path), s) > 0
End Function

Private Function CountTex(ByVal Folder As String) As Long
    Dim f As String
    f = Dir(Folder & "*.tex")
    Do While f <> ""
        CountTex = CountTex + 1
        f = Dir()
    Loop
End Function

Public Function TestLink() As String
    Dim r As String, Dir0 As String, Folder As String, sh As Shape, sh2 As Shape, id1 As String, p As String, code As String
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Dir0 = Environ$("TEMP") & "\iguanatex_linktest\"
    If fs.FolderExists(Left$(Dir0, Len(Dir0) - 1)) Then fs.DeleteFolder Left$(Dir0, Len(Dir0) - 1), True
    fs.CreateFolder Left$(Dir0, Len(Dir0) - 1)
    Folder = Dir0 & "linktest_iguanatex\"
    fs.CreateFolder Left$(Folder, Len(Folder) - 1)
    ActivePresentation.SaveAs Dir0 & "linktest.pptx"
    SetRibbonFont FONT_KIND_MAIN, vbNullString
    SetRibbonFont FONT_KIND_JAPANESE, vbNullString
    SetRibbonFont FONT_KIND_MATH, vbNullString
    LinkTestAnswer = vbYes

    ' L1 new display -> ID, file slide01_eq01.tex with the ID line and the code
    Set sh = GenerateNew("$E=mc^2$")
    id1 = sh.Tags("IGUANATEXID")
    p = Folder & sh.Tags("IGUANATEXFILE")
    r = r & Check("L1 new display linked", id1 <> "" And sh.Tags("IGUANATEXFILE") = "slide01_eq01.tex" And fs.FileExists(p) _
        And Left$(ReadAll(p), 16 + Len(id1)) = "% IguanaTeX-ID: " & id1 _
        And NormalizeCode(StripLinkHeader(ReadAll(p))) = NormalizeCode(sh.Tags("LATEXADDIN")), LinkDesc(sh))

    ' L2 file changed outside -> sync regenerates from the file
    WriteToFile Folder, "slide01_eq01", ".tex", ComposeLinkedText(id1, DEFAULT_LATEX_CODE_PRE & "$a+b=c$" & DEFAULT_LATEX_CODE_POST)
    SyncProjectFolder ActivePresentation, False
    Set sh = FindDisplayByLinkID(ActivePresentation, id1)
    r = r & Check("L2 file changed -> regenerated", Not sh Is Nothing And InStr(sh.Tags("LATEXADDIN"), "$a+b=c$") > 0 _
        And sh.Tags("IGUANATEXSYNC") = CodeHash(sh.Tags("LATEXADDIN")), LinkDesc(sh))

    ' L3 display changed in PowerPoint (LaTeX window) -> file rewritten
    sh.Select
    Load LatexForm
    LatexForm.RetrieveOldShapeInfo sh, DEFAULT_LATEX_CODE_PRE & "$x^2$" & DEFAULT_LATEX_CODE_POST
    LatexForm.ButtonRun_Click
    Set sh = FindDisplayByLinkID(ActivePresentation, id1)
    r = r & Check("L3 display changed -> file updated", FileHas(p, "$x^2$") And sh.Tags("IGUANATEXID") = id1 And CountTex(Folder) = 1, LinkDesc(sh))

    ' L4 copied display -> own ID and file at the next sync
    Set sh2 = sh.Duplicate(1)
    SyncProjectFolder ActivePresentation, False
    Set sh = FindDisplayByLinkID(ActivePresentation, id1)
    r = r & Check("L4 copy gets its own ID/file", sh2.Tags("IGUANATEXID") <> id1 And sh2.Tags("IGUANATEXID") <> "" _
        And CountTex(Folder) = 2 And fs.FileExists(Folder & sh2.Tags("IGUANATEXFILE")), "orig " & LinkDesc(sh) & " / copy " & LinkDesc(sh2))
    sh2.Delete

    ' L5 changed on both sides -> asked (answer Yes = use the file)
    WriteToFile Folder, "slide01_eq01", ".tex", ComposeLinkedText(id1, DEFAULT_LATEX_CODE_PRE & "$from\ file$" & DEFAULT_LATEX_CODE_POST)
    sh.Tags.Add "LATEXADDIN", DEFAULT_LATEX_CODE_PRE & "$from\ ppt$" & DEFAULT_LATEX_CODE_POST
    SyncProjectFolder ActivePresentation, False
    Set sh = FindDisplayByLinkID(ActivePresentation, id1)
    r = r & Check("L5 conflict, Yes -> file wins", InStr(sh.Tags("LATEXADDIN"), "from\ file") > 0 And FileHas(p, "from\ file"), LinkDesc(sh))

    ' L6 conflict, No -> display wins, file overwritten
    WriteToFile Folder, "slide01_eq01", ".tex", ComposeLinkedText(id1, DEFAULT_LATEX_CODE_PRE & "$file2$" & DEFAULT_LATEX_CODE_POST)
    sh.Tags.Add "LATEXADDIN", DEFAULT_LATEX_CODE_PRE & "$ppt2$" & DEFAULT_LATEX_CODE_POST
    LinkTestAnswer = vbNo
    SyncProjectFolder ActivePresentation, False
    LinkTestAnswer = vbYes
    r = r & Check("L6 conflict, No -> display wins", FileHas(p, "$ppt2$") And Not FileHas(p, "$file2$") _
        And sh.Tags("IGUANATEXSYNC") = CodeHash(sh.Tags("LATEXADDIN")), LinkDesc(sh))

    ' L7 Edit / Regenerate use the file when only the file changed
    WriteToFile Folder, "slide01_eq01", ".tex", ComposeLinkedText(id1, DEFAULT_LATEX_CODE_PRE & "$edited$" & DEFAULT_LATEX_CODE_POST)
    code = ""
    ResolveCodeForShape sh, sh.Tags("LATEXADDIN"), code
    r = r & Check("L7 edit uses the changed file", InStr(code, "$edited$") > 0)

    ' L8 renamed file -> found by its ID
    fs.MoveFile p, Folder & "renamed.tex"
    SyncProjectFolder ActivePresentation, False
    Set sh = FindDisplayByLinkID(ActivePresentation, id1)
    r = r & Check("L8 renamed file found by ID", sh.Tags("IGUANATEXFILE") = "renamed.tex" And InStr(sh.Tags("LATEXADDIN"), "$edited$") > 0, LinkDesc(sh))
    p = Folder & "renamed.tex"

    ' L9 file deleted -> Edit writes it again from the display's code
    fs.DeleteFile p
    Dim p2 As String
    p2 = EnsureLinkForEdit(sh, sh.Tags("LATEXADDIN"))
    r = r & Check("L9 missing file recreated on edit", p2 <> "" And fs.FileExists(p2) And LinkIDInText(ReadAll(p2)) = id1 _
        And FileHas(p2, "$edited$"), p2)

    ' L10 display without ID (older) -> ID and file when edited
    sh.Tags.Delete "IGUANATEXID"
    sh.Tags.Delete "IGUANATEXFILE"
    sh.Tags.Delete "IGUANATEXSYNC"
    p2 = EnsureLinkForEdit(sh, sh.Tags("LATEXADDIN"))
    r = r & Check("L10 unlinked display linked on edit", sh.Tags("IGUANATEXID") <> "" And sh.Tags("IGUANATEXID") <> id1 And fs.FileExists(p2), LinkDesc(sh))

    ' L11 Generate from a file of the folder without ID -> that file is linked
    WriteToFile Folder, "free", ".tex", DEFAULT_LATEX_CODE_PRE & "$\sqrt{2}$" & DEFAULT_LATEX_CODE_POST
    ActiveWindow.Selection.Unselect
    Load LatexForm
    LatexForm.TextWindow1.Text = PrepareLinkFromFile(Folder & "free.tex")
    LatexForm.textboxSize.Text = "20"
    LatexForm.ButtonRun.Caption = "Generate"
    LatexForm.ButtonRun_Click
    Set sh2 = ActiveWindow.Selection.ShapeRange(1)
    r = r & Check("L11 generate from file links it", sh2.Tags("IGUANATEXFILE") = "free.tex" _
        And LinkIDInText(ReadAll(Folder & "free.tex")) = sh2.Tags("IGUANATEXID") And sh2.Tags("IGUANATEXID") <> "" _
        And InStr(sh2.Tags("LATEXADDIN"), "IguanaTeX-ID") = 0, LinkDesc(sh2))

    ' L12 nothing changed -> sync does nothing (no regeneration: same shape name)
    Dim n1 As String
    n1 = sh2.Name
    SyncProjectFolder ActivePresentation, False
    r = r & Check("L12 in sync -> nothing regenerated", FindDisplayByLinkID(ActivePresentation, sh2.Tags("IGUANATEXID")).Name = n1)

    LinkTestAnswer = 0
    ActivePresentation.Save
    TestLink = r
End Function

' Sync when a presentation is opened: OpenSyncPrepare, then close and open the presentation
' again (tools: the caller), then OpenSyncCheck
Public Function OpenSyncPrepare() As String
    Set TestEvents = New AppEventHandler ' application events, as when the add-in is loaded
    Set TestEvents.App = Application
    LinkTestAnswer = vbYes
    Dim sh As Shape, v As Shape
    For Each v In ActivePresentation.Slides(1).Shapes
        If v.Tags("IGUANATEXFILE") = "free.tex" Then Set sh = v
    Next v
    Dim Folder As String
    Folder = Environ$("TEMP") & "\iguanatex_linktest\linktest_iguanatex\"
    WriteToFile Folder, "free", ".tex", ComposeLinkedText(sh.Tags("IGUANATEXID"), DEFAULT_LATEX_CODE_PRE & "$opened$" & DEFAULT_LATEX_CODE_POST)
    ActivePresentation.Save
    OpenSyncPrepare = ActivePresentation.FullName
End Function

Public Function OpenSyncCheck() As String
    LinkTestAnswer = 0
    Dim v As Shape, r As String
    For Each v In ActivePresentation.Slides(1).Shapes
        If v.Tags("IGUANATEXFILE") = "free.tex" Then
            r = Check("L13 changed file -> regenerated on open", InStr(v.Tags("LATEXADDIN"), "$opened$") > 0, LinkDesc(v))
        End If
    Next v
    If r = "" Then r = "FAIL L13 display not found" & vbLf
    OpenSyncCheck = r
End Function
