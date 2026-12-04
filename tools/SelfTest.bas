Attribute VB_Name = "SelfTest"
Option Explicit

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
