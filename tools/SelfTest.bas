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

' --- Stroked rules in the SVG become filled rectangles ---------------------------------------

Public Function TestSvgStrokes() As String
    Dim r As String, s As String, sh As Shape, svgPath As String, svg As String
    ' unit: horizontal, vertical, colored, default width, and forms that must stay unchanged
    s = SvgStrokesToFills("<path d='M216.098 40.2109H221.078' stroke='#000' fill='none' stroke-width='.398'/>")
    r = r & Check("H line", s = "<path d='M216.098 40.0119H221.078V40.4099H216.098Z' fill='#000'/>", s)
    s = SvgStrokesToFills("<path d='M66.6484 14.1484V24.1133' stroke='#f00' fill='none' stroke-width='.996'/>")
    r = r & Check("V line", s = "<path d='M66.1504 14.1484V24.1133H67.1464V14.1484Z' fill='#f00'/>", s)
    s = SvgStrokesToFills("<path d='M1 -2H3' stroke='#000' fill='none'/>")
    r = r & Check("default width", s = "<path d='M1 -2.5H3V-1.5H1Z' fill='#000'/>", s)
    s = "<path d='M1 2L3 4' stroke='#000' fill='none' stroke-width='.4'/>"
    r = r & Check("diagonal kept", SvgStrokesToFills(s) = s)
    s = "<path d='M1 2H3' stroke='#000' fill='none' stroke-width='.4' stroke-linecap='round'/>"
    r = r & Check("linecap kept", SvgStrokesToFills(s) = s)
    s = "<g><path d='M0 0H1V1Z'/>" & vbLf & "<path d='M1 2H3' stroke='#000' fill='none' stroke-width='.4'/>" & vbLf & "</g>"
    r = r & Check("surroundings kept", SvgStrokesToFills(s) = "<g><path d='M0 0H1V1Z'/>" & vbLf & "<path d='M1 1.8H3V2.2H1Z' fill='#000'/>" & vbLf & "</g>", SvgStrokesToFills(s))

    ' E2E: a fraction bar in a generated display
    SetRibbonFont FONT_KIND_MAIN, vbNullString
    SetRibbonFont FONT_KIND_JAPANESE, vbNullString
    SetRibbonFont FONT_KIND_MATH, vbNullString
    Set sh = GenerateNew("$\dfrac{1}{r}\sqrt{x}\overline{ab}$")
    svgPath = GetTempPath() & "IguanaTex_tmp.svg"
    svg = ReadAll(svgPath)
    r = r & Check("svg generated", Len(svg) > 0, svgPath)
    r = r & Check("no stroke left", InStr(svg, "stroke=") = 0)
    r = r & Check("display inserted", sh.Width > 0, "w=" & Format(sh.Width, "0.00"))
    TestSvgStrokes = r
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

' "SlideID:ShapeID" of a display (as ProjectLink's ShapeKey)
Private Function TestKey(ByVal s As Shape) As String
    Dim p As Object
    Set p = s.Parent
    Do While TypeName(p) <> "Slide"
        Set p = p.Parent
    Loop
    TestKey = p.SlideID & ":" & s.Id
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
    r = r & Check("L2 file changed outside, Yes -> regenerated", Not sh Is Nothing And InStr(sh.Tags("LATEXADDIN"), "$a+b=c$") > 0, LinkDesc(sh))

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
    r = r & Check("L6 conflict, No -> display wins", FileHas(p, "$ppt2$") And Not FileHas(p, "$file2$"), LinkDesc(sh))

    ' L7 Edit / Regenerate after a change outside PowerPoint: asked (Yes = use the file)
    WriteToFile Folder, "slide01_eq01", ".tex", ComposeLinkedText(id1, DEFAULT_LATEX_CODE_PRE & "$edited$" & DEFAULT_LATEX_CODE_POST)
    code = ""
    ResolveCodeForShape sh, sh.Tags("LATEXADDIN"), code
    r = r & Check("L7 file changed outside, Yes -> edit uses it", InStr(code, "$edited$") > 0)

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

    ' L13 ID line removed from the file (and code changed) -> the file stays linked, ID line written again
    Dim id2 As String, nTex As Long
    id2 = sh2.Tags("IGUANATEXID")
    nTex = CountTex(Folder)
    WriteToFile Folder, "free", ".tex", DEFAULT_LATEX_CODE_PRE & "$\sqrt{3}$" & DEFAULT_LATEX_CODE_POST
    SyncProjectFolder ActivePresentation, False
    Set sh2 = FindDisplayByLinkID(ActivePresentation, id2)
    r = r & Check("L13 ID line removed -> same file kept", Not sh2 Is Nothing And CountTex(Folder) = nTex _
        And sh2.Tags("IGUANATEXFILE") = "free.tex" And LinkIDInText(ReadAll(Folder & "free.tex")) = id2 _
        And InStr(sh2.Tags("LATEXADDIN"), "\sqrt{3}") > 0, LinkDesc(sh2))

    ' L14 file copied in Explorer (same ID) and generated from -> the copy is linked, with a new ID
    fs.CopyFile Folder & "free.tex", Folder & "free_copy.tex"
    nTex = CountTex(Folder)
    ActiveWindow.Selection.Unselect
    Load LatexForm
    LatexForm.TextWindow1.Text = PrepareLinkFromFile(Folder & "free_copy.tex")
    LatexForm.textboxSize.Text = "20"
    LatexForm.ButtonRun.Caption = "Generate"
    LatexForm.ButtonRun_Click
    Dim sh3 As Shape, id3 As String
    Set sh3 = ActiveWindow.Selection.ShapeRange(1)
    id3 = sh3.Tags("IGUANATEXID")
    r = r & Check("L14 copied file linked with a new ID", sh3.Tags("IGUANATEXFILE") = "free_copy.tex" _
        And id3 <> "" And id3 <> id2 And LinkIDInText(ReadAll(Folder & "free_copy.tex")) = id3 _
        And LinkIDInText(ReadAll(Folder & "free.tex")) = id2 And CountTex(Folder) = nTex, LinkDesc(sh3))

    ' L15 new IDs are GUIDs (32 hex digits)
    Dim okHex As Boolean, k As Long
    okHex = (Len(id3) = 32)
    For k = 1 To Len(id3)
        If InStr("0123456789abcdef", Mid$(id3, k, 1)) = 0 Then okHex = False
    Next k
    r = r & Check("L15 new ID is a GUID", okHex, id3)

    ' L16 Save As another name, answer No: "linktest_iguanatex" is not shared, not copied, not asked again
    Dim f As String
    ActivePresentation.SaveAs Dir0 & "linktest_v2.pptx"
    LinkTestAnswer = vbNo
    f = ProjectTexFolderFor(ActivePresentation, False)
    LinkTestAnswer = vbYes
    r = r & Check("L16 Save As, No -> folder not shared", f = "" And Not fs.FolderExists(Dir0 & "linktest_v2_iguanatex") _
        And ProjectTexFolderFor(ActivePresentation, False) = "", "[" & f & "]")
    ActivePresentation.SaveAs Dir0 & "linktest.pptx"
    r = r & Check("L16b own folder found again", ProjectTexFolderFor(ActivePresentation, False) = Folder)

    ' L17 Save As another name, answer Yes: the folder is copied for the copy
    ActivePresentation.SaveAs Dir0 & "linktest_v3.pptx"
    f = ProjectTexFolderFor(ActivePresentation, False)
    r = r & Check("L17 Save As, Yes -> folder copied", f = Dir0 & "linktest_v3_iguanatex\" And fs.FolderExists(Folder) _
        And CountTex(f) = CountTex(Folder) And CountTex(f) > 0, "[" & f & "]")
    SyncProjectFolder ActivePresentation, False
    r = r & Check("L17b copy stays linked in its folder", FileHas(f & "free.tex", "\sqrt{3}") _
        And LinkIDInText(ReadAll(f & "free.tex")) = id2 And Not FindDisplayByLinkID(ActivePresentation, id2) Is Nothing)

    ' L18 renamed presentation (old file gone): the folder is renamed with it
    ActivePresentation.SaveAs Dir0 & "renamed.pptx"
    Kill Dir0 & "linktest_v3.pptx"
    f = ProjectTexFolderFor(ActivePresentation, False)
    r = r & Check("L18 rename -> folder renamed", f = Dir0 & "renamed_iguanatex\" And fs.FolderExists(f) _
        And Not fs.FolderExists(Dir0 & "linktest_v3_iguanatex") And LinkIDInText(ReadAll(f & "free.tex")) = id2, "[" & f & "]")

    ' Back to linktest.pptx (used by the open-sync test), whose folder still exists; drop the extra files
    ActivePresentation.SaveAs Dir0 & "linktest.pptx"
    Kill Dir0 & "renamed.pptx"
    Kill Dir0 & "linktest_v2.pptx"
    fs.DeleteFolder Dir0 & "renamed_iguanatex", True
    r = r & Check("L18b own folder found again", ProjectTexFolderFor(ActivePresentation, False) = Folder)

    ' L19 copy placed before its original (sent to back: first in shape order) -> the original keeps
    ' its ID and file, at Edit and at sync; the copy gets its own
    Dim dup As Shape
    Set dup = sh3.Duplicate(1)
    dup.ZOrder msoSendToBack
    p2 = EnsureLinkForEdit(sh3, sh3.Tags("LATEXADDIN"))
    r = r & Check("L19 edit of the original keeps its file", p2 = Folder & "free_copy.tex" And sh3.Tags("IGUANATEXID") = id3, LinkDesc(sh3))
    SyncProjectFolder ActivePresentation, False
    r = r & Check("L19b sync: the copy gets its own ID/file", sh3.Tags("IGUANATEXID") = id3 _
        And sh3.Tags("IGUANATEXFILE") = "free_copy.tex" And dup.Tags("IGUANATEXID") <> id3 _
        And dup.Tags("IGUANATEXID") <> "" And dup.Tags("IGUANATEXFILE") <> "free_copy.tex", _
        "orig " & LinkDesc(sh3) & " / copy " & LinkDesc(dup))
    r = r & Check("L19c owner tags", sh3.Tags("IGUANATEXOWNER") = TestKey(sh3) And dup.Tags("IGUANATEXOWNER") = TestKey(dup), _
        sh3.Tags("IGUANATEXOWNER") & " / " & dup.Tags("IGUANATEXOWNER"))

    ' L20 regenerate a display inside a group: both members still own their ID
    Dim grp As Shape, iddup As String, m As Shape, okOwn As Boolean
    iddup = dup.Tags("IGUANATEXID")
    Set grp = ActivePresentation.Slides(1).Shapes.Range(Array(sh3.Name, dup.Name)).Group
    For Each m In grp.GroupItems
        If m.Tags("IGUANATEXID") = id3 Then m.Select
    Next m
    Load LatexForm
    LatexForm.RetrieveOldShapeInfo ActiveWindow.Selection.ChildShapeRange(1), DEFAULT_LATEX_CODE_PRE & "$grouped$" & DEFAULT_LATEX_CODE_POST
    LatexForm.ButtonRun_Click
    Set sh3 = FindDisplayByLinkID(ActivePresentation, id3)
    Set dup = FindDisplayByLinkID(ActivePresentation, iddup)
    okOwn = Not sh3 Is Nothing And Not dup Is Nothing
    If okOwn Then okOwn = sh3.Tags("IGUANATEXOWNER") = TestKey(sh3) And dup.Tags("IGUANATEXOWNER") = TestKey(dup) _
        And FileHas(Folder & "free_copy.tex", "$grouped$")
    r = r & Check("L20 regenerated in a group -> owners kept", okOwn)
    If Not sh3 Is Nothing Then r = r & "   " & LinkDesc(sh3) & " key=" & TestKey(sh3) & " owner=" & sh3.Tags("IGUANATEXOWNER") & vbLf
    If Not dup Is Nothing Then r = r & "   " & LinkDesc(dup) & " key=" & TestKey(dup) & " owner=" & dup.Tags("IGUANATEXOWNER") & vbLf

    ' L21 Ctrl+Z after an edit (the display gets its former code back, the file keeps the new one):
    ' PowerPoint is the source -> the file follows, nothing is asked (answer Yes would take the file)
    Dim before As String
    Set sh2 = FindDisplayByLinkID(ActivePresentation, id2)
    before = sh2.Tags("LATEXADDIN")
    sh2.Select
    Load LatexForm
    LatexForm.RetrieveOldShapeInfo sh2, DEFAULT_LATEX_CODE_PRE & "$v2$" & DEFAULT_LATEX_CODE_POST
    LatexForm.ButtonRun_Click
    Set sh2 = FindDisplayByLinkID(ActivePresentation, id2)
    r = r & Check("L21 edit writes the file", FileHas(Folder & "free.tex", "$v2$"), LinkDesc(sh2))
    sh2.Tags.Add "LATEXADDIN", before ' as Ctrl+Z does
    LinkTestAnswer = vbYes
    code = ""
    ResolveCodeForShape sh2, sh2.Tags("LATEXADDIN"), code
    r = r & Check("L21b after Ctrl+Z, Edit uses the display's code", code = before)
    SyncProjectFolder ActivePresentation, False
    Set sh2 = FindDisplayByLinkID(ActivePresentation, id2)
    r = r & Check("L21c after Ctrl+Z, sync writes the file", sh2.Tags("LATEXADDIN") = before _
        And Not FileHas(Folder & "free.tex", "$v2$") And FileHas(Folder & "free.tex", "\sqrt{3}"), LinkDesc(sh2))

    ' L22 saving writes the code of PowerPoint to the files
    Set TestEvents = New AppEventHandler
    Set TestEvents.App = Application
    sh2.Tags.Add "LATEXADDIN", DEFAULT_LATEX_CODE_PRE & "$saved$" & DEFAULT_LATEX_CODE_POST
    ActivePresentation.Save
    r = r & Check("L22 save writes the file", FileHas(Folder & "free.tex", "$saved$"))

    ' L23 a file changed outside PowerPoint is not overwritten by saving
    WriteToFile Folder, "free", ".tex", ComposeLinkedText(id2, DEFAULT_LATEX_CODE_PRE & "$outside$" & DEFAULT_LATEX_CODE_POST)
    sh2.Tags.Add "LATEXADDIN", DEFAULT_LATEX_CODE_PRE & "$ppt3$" & DEFAULT_LATEX_CODE_POST
    ActivePresentation.Save
    r = r & Check("L23 save keeps a file changed outside", FileHas(Folder & "free.tex", "$outside$"))
    LinkTestAnswer = vbNo
    SyncProjectFolder ActivePresentation, False
    LinkTestAnswer = vbYes
    r = r & Check("L23b sync, No -> overwritten with PowerPoint's code", FileHas(Folder & "free.tex", "$ppt3$"))
    r = r & Check("L24 state kept out of git", fs.FileExists(Folder & ".iguanatex\written.tsv") _
        And FileHas(Folder & ".iguanatex\.gitignore", "*"))

    ' L25 clean up: files no display uses go to _unused (display deleted, copy made in Explorer);
    ' kept: files of displays (also on the slide master), files without an ID line
    Dim ms As Shape, mcode As String, v As Shape, okUsed As Boolean
    mcode = DEFAULT_LATEX_CODE_PRE & "$master$" & DEFAULT_LATEX_CODE_POST
    WriteToFile Folder, "orphan", ".tex", ComposeLinkedText("0123orphan", DEFAULT_LATEX_CODE_PRE & "$gone$" & DEFAULT_LATEX_CODE_POST)
    fs.CopyFile Folder & "free.tex", Folder & "free_dup.tex"
    WriteToFile Folder, "keep", ".tex", DEFAULT_LATEX_CODE_PRE & "$mine$" & DEFAULT_LATEX_CODE_POST
    Set ms = ActivePresentation.SlideMaster.Shapes.AddShape(1, 10, 10, 20, 20)
    ms.Tags.Add "IGUANATEXID", "masterid0001"
    ms.Tags.Add "IGUANATEXFILE", "master.tex"
    ms.Tags.Add "LATEXADDIN", mcode
    WriteToFile Folder, "master", ".tex", ComposeLinkedText("masterid0001", mcode)
    LinkTestAnswer = vbYes
    CleanUpProjectFolder ActivePresentation
    okUsed = True
    For Each v In ActivePresentation.Slides(1).Shapes
        If v.Tags("IGUANATEXFILE") <> "" Then
            If Not fs.FileExists(Folder & v.Tags("IGUANATEXFILE")) Then okUsed = False
        End If
    Next v
    r = r & Check("L25 unused files moved", fs.FileExists(Folder & "_unused\orphan.tex") And fs.FileExists(Folder & "_unused\free_dup.tex") _
        And Not fs.FileExists(Folder & "orphan.tex") And Not fs.FileExists(Folder & "free_dup.tex"))
    r = r & Check("L25b used and ID-less files kept", okUsed And fs.FileExists(Folder & "free.tex") And fs.FileExists(Folder & "keep.tex") _
        And fs.FileExists(Folder & "master.tex"))
    ms.Delete
    fs.DeleteFile Folder & "master.tex"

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

' Ribbon "Size and color" group, Templates menu, and the reduced LaTeX window
Public Function TestRibbon() As String
    Dim r As String, sh As Shape, sh2 As Shape, h20 As Single, n0 As Long, i As Long, k As Long
    Dim bSize As Variant, bColor As Variant, bHex As Variant, bNames As Variant, bIds As Variant
    bSize = GetITSetting("PointSize", "20")
    bColor = GetITSetting("ChooseColor", False)
    bHex = GetITSetting("ColorHex", "000000")
    bNames = GetITSetting("TemplateNameSortedList", "New Template")
    bIds = GetITSetting("TemplateSortedList", "0")
    SetRibbonFont FONT_KIND_MAIN, vbNullString
    SetRibbonFont FONT_KIND_JAPANESE, vbNullString
    SetRibbonFont FONT_KIND_MATH, vbNullString

    ' R1 nothing selected: the boxes are the settings of new displays
    ActiveWindow.Selection.Unselect
    SetDisplaySize "24"
    SetDisplayColorOn True
    SetDisplayColorHex "#00aa00"
    r = r & Check("R1 new-display settings", CLng(GetITSetting("PointSize", 0)) = 24 And DisplaySizeText() = "24" _
                  And CBool(GetITSetting("ChooseColor", False)) And GetITSetting("ColorHex", "") = "00AA00" And DisplayColorHex() = "00AA00", _
                  DisplaySizeText() & "/" & GetITSetting("ColorHex", ""))
    SetDisplayColorOn False

    ' R2 a display selected: the boxes show it, a change regenerates it (settings unchanged)
    Set sh = GenerateNew("$a+b$")
    h20 = sh.Height
    r = r & Check("R2 shows the selected display", DisplaySizeText() = "20" And Not DisplayColorOn(), DisplaySizeText())
    SetDisplaySize "30"
    Set sh2 = ActiveWindow.Selection.ShapeRange(1)
    r = r & Check("R3 size change regenerates", sh2.Tags("IGUANATEXSIZE") = "30" And Abs(sh2.Height / h20 - 1.5) < 0.05 _
                  And CLng(GetITSetting("PointSize", 0)) = 24, sh2.Tags("IGUANATEXSIZE") & " ratio=" & Format(sh2.Height / h20, "0.00"))
    SetDisplayColorHex "C00000"
    Set sh2 = ActiveWindow.Selection.ShapeRange(1)
    r = r & Check("R4 color change regenerates", CBool(sh2.Tags("CHOOSECOLOR")) And sh2.Tags("COLORHEX") = "C00000" _
                  And sh2.Tags("IGUANATEXSIZE") = "30" And GetITSetting("ColorHex", "") = "00AA00" And DisplayColorOn(), _
                  sh2.Tags("CHOOSECOLOR") & "/" & sh2.Tags("COLORHEX"))
    SetDisplayColorOn False
    Set sh2 = ActiveWindow.Selection.ShapeRange(1)
    r = r & Check("R5 color off regenerates", Not CBool(sh2.Tags("CHOOSECOLOR")), sh2.Tags("CHOOSECOLOR"))

    ' R10 a group of displays: shown and regenerated (not the new-display setting)
    Dim g1 As Shape, g2 As Shape, grp As Shape, gi As Shape, n24 As Long
    Set g1 = GenerateNew("$p$")
    Set g2 = GenerateNew("$q$")
    Set grp = ActiveWindow.View.Slide.Shapes.Range(Array(g1.Name, g2.Name)).Group
    grp.Select
    r = r & Check("R10 group shows its displays", DisplaySizeText() = "20", DisplaySizeText())
    SetDisplaySize "24"
    For Each gi In ActiveWindow.View.Slide.Shapes
        If gi.Type = msoGroup Then
            Dim k2 As Long
            For k2 = 1 To gi.GroupItems.count
                If gi.GroupItems(k2).Tags("IGUANATEXSIZE") = "24" Then n24 = n24 + 1
            Next k2
        End If
    Next gi
    r = r & Check("R11 group regenerated", n24 = 2 And CLng(GetITSetting("PointSize", 0)) = 24, n24 & " displays at 24")
    SetITSetting "PointSize", REG_DWORD, 24

    ' R6 templates: save, replace by name, menu, delete
    n0 = TemplateCount()
    SaveTemplate "zz test <&>", "code1", 2
    SaveTemplate "zz test <&>", "code2", 3
    k = -1
    For i = 0 To TemplateCount() - 1
        If TemplateName(i) = "zz test <&>" Then k = i
    Next i
    r = r & Check("R6 template saved / replaced", TemplateCount() = n0 + 1 And k >= 0 And TemplateCode(k) = "code2", _
                  TemplateCount() & " " & k)
    r = r & Check("R7 menu XML", InStr(TemplatesMenuXml(), "zz test &lt;&amp;&gt;") > 0 And InStr(TemplatesMenuXml(), "<&>") = 0)
    DeleteTemplate k
    r = r & Check("R8 template deleted", TemplateCount() = n0, CStr(TemplateCount()))

    ' R9 the LaTeX window shows only the code and Generate / Cancel
    Load LatexForm
    LatexForm.Show vbModeless
    r = r & Check("R9 window reduced", LatexForm.MultiPage1.Style = fmTabStyleNone And Not LatexForm.textboxSize.Visible _
                  And Not LatexForm.checkboxDebug.Visible And Not LatexForm.ButtonMakeDefault.Visible And Not LatexForm.FrameLaTeXEngine.Visible _
                  And LatexForm.ButtonRun.Visible And LatexForm.ButtonCancel.Visible _
                  And LatexForm.ButtonCancel.Left + LatexForm.ButtonCancel.Width <= LatexForm.InsideWidth _
                  And LatexForm.ButtonRun.Top + LatexForm.ButtonRun.Height <= LatexForm.InsideHeight)
    Unload LatexForm

    SetITSetting "PointSize", REG_DWORD, CLng(bSize)
    SetITSetting "ChooseColor", REG_DWORD, BoolToInt(CBool(bColor))
    SetITSetting "ColorHex", REG_SZ, CStr(bHex)
    SetITSetting "TemplateNameSortedList", REG_SZ, CStr(bNames)
    SetITSetting "TemplateSortedList", REG_SZ, CStr(bIds)
    TestRibbon = r
End Function

' External editor with two presentations open: a save in the editor goes back to the presentation
' of its display / slide, not to the active one
Public Function TestExtEditPres() As String
    Dim r As String, Dir0 As String, Folder As String, fs As Object, f As Object
    Dim A As Presentation, B As Presentation, sh As Shape, sh2 As Shape, p As String, p2 As String, ed As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    Dir0 = Environ$("TEMP") & "\iguanatex_pres2test\"
    If fs.FolderExists(Left$(Dir0, Len(Dir0) - 1)) Then fs.DeleteFolder Left$(Dir0, Len(Dir0) - 1), True
    fs.CreateFolder Left$(Dir0, Len(Dir0) - 1)
    Folder = Dir0 & "a_iguanatex\"
    fs.CreateFolder Left$(Folder, Len(Folder) - 1)
    Set A = ActivePresentation
    A.SaveAs Dir0 & "a.pptx"
    ed = GetITSetting("Editor", DEFAULT_EDITOR)
    SetITSetting "Editor", REG_SZ, Environ$("SystemRoot") & "\System32\where.exe"

    Set sh = GenerateNew("$x$")
    p = Folder & sh.Tags("IGUANATEXFILE")
    ExtEditShape GetTempPath(), sh.Tags("LATEXADDIN"), sh
    ExtEditNew GetTempPath(), sh.Tags("LATEXADDIN"), A.Slides(1).SlideID, "20"
    For Each f In fs.GetFolder(Left$(Folder, Len(Folder) - 1)).Files
        If LCase$(fs.GetExtensionName(f.Name)) = "tex" And Folder & f.Name <> p Then p2 = Folder & f.Name
    Next f

    Set B = Presentations.Add(msoTrue)
    B.Slides.Add 1, ppLayoutBlank
    B.Windows(1).Activate
    r = r & Check("X1 edit session goes back to its presentation", ExtEditGoToTarget(p) And ActiveWindow.Presentation Is A _
                  And ActiveWindow.Selection.ShapeRange(1).Name = sh.Name, ActiveWindow.Presentation.Name)
    B.Windows(1).Activate
    r = r & Check("X2 new-display session goes to its slide", p2 <> "" And ExtEditGoToTarget(p2) And ActiveWindow.Presentation Is A _
                  And ActiveWindow.View.Slide.SlideID = A.Slides(1).SlideID, ActiveWindow.Presentation.Name & " " & p2)

    ' The display was replaced: found by the ID of its file, in its presentation
    sh.Copy
    Set sh2 = A.Slides(1).Shapes.Paste(1)
    sh.Delete
    B.Windows(1).Activate
    r = r & Check("X3 replaced display found by ID", ExtEditGoToTarget(p) And ActiveWindow.Presentation Is A _
                  And ActiveWindow.Selection.ShapeRange(1).Name = sh2.Name, ActiveWindow.Presentation.Name)

    B.Saved = msoTrue
    B.Close

    ' X4 "From .tex file..." with the external editor: the chosen file is opened, no new file made
    Dim nBefore As Long, ue As Variant, pf As String
    pf = Folder & "chosen.tex"
    WriteToFile Folder, "chosen", ".tex", DEFAULT_LATEX_CODE_PRE & "$y$" & DEFAULT_LATEX_CODE_POST
    nBefore = CountTex(Folder)
    ue = GetITSetting("UseExternalEditor", False)
    SetITSetting "UseExternalEditor", REG_DWORD, 1
    A.Windows(1).Activate
    ActiveWindow.View.GotoSlide 1
    NewLatexEquationWith vbNullString, -1, pf
    SetITSetting "UseExternalEditor", REG_DWORD, BoolToInt(CBool(ue))
    r = r & Check("X4 from file + external editor opens that file", ExtEditIsWatched(pf) And CountTex(Folder) = nBefore, _
                  CountTex(Folder) & " files (" & nBefore & " before)")
    SetITSetting "Editor", REG_SZ, ed
    TestExtEditPres = r
End Function

Private Function FormLoaded(ByVal FormName As String) As Boolean
    Dim f As Object
    For Each f In VBA.UserForms
        If StrComp(f.Name, FormName, vbTextCompare) = 0 Then FormLoaded = True
    Next f
End Function

' No LaTeX window may stay loaded after a batch regeneration (the external editor and the
' open-sync wait while a form is loaded)
Public Function TestStaleForm() As String
    Dim r As String, d As Shape, box As Shape, bSize As Variant
    bSize = GetITSetting("PointSize", "20")
    SetRibbonFont FONT_KIND_MAIN, vbNullString
    SetRibbonFont FONT_KIND_JAPANESE, vbNullString
    SetRibbonFont FONT_KIND_MATH, vbNullString

    ' S1 a display and a text box selected, size changed from the ribbon
    Set d = GenerateNew("$m$")
    Set box = ActiveWindow.View.Slide.Shapes.AddTextbox(msoTextOrientationHorizontal, 10, 10, 100, 30)
    box.TextFrame.TextRange.Text = "plain"
    ActiveWindow.View.Slide.Shapes.Range(Array(d.Name, box.Name)).Select
    SetDisplaySize "22"
    r = r & Check("S1 mixed selection: no window left loaded", Not FormLoaded("LatexForm"))
    If FormLoaded("LatexForm") Then Unload LatexForm
    SetITSetting "PointSize", REG_DWORD, CLng(bSize)
    TestStaleForm = r
End Function
