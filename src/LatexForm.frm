VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} LatexForm 
   Caption         =   "IguanaTex"
   ClientHeight    =   7050
   ClientLeft      =   -240
   ClientTop       =   -860
   ClientWidth     =   11030
   OleObjectBlob   =   "LatexForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "LatexForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Dim NumberOfTemplates As Long
Private TemplateSortedListString As String
Private TemplateSortedList() As String
Private TemplateNameSortedListString As String

Private FormHeightWidthSet As Boolean
' Windows: the LaTeX window always opens at this size and cannot be resized
' (sizes saved on displays or in the registry are ignored)
Private Const FIXED_FORM_HEIGHT As Single = 300
Private Const FIXED_FORM_WIDTH As Single = 450
Private DoneWithActivation As Boolean

' Fonts stored in the display being edited (LuaLaTeX edition)
Private DisplayFontMain As String
Private DisplayFontJapanese As String
Private DisplayFontMath As String


#If Mac Then
    Public TextWindow1 As New TextWindow
    Public TextWindowTemplateCode As New TextWindow
#Else
    Public TextWindow1 As MSForms.TextBox
    Public TextWindowTemplateCode As MSForms.TextBox
#End If

Sub InitializeApp()
    ' The handler lives in a standard module: variables of this form are lost when it is unloaded
    If AppEvents Is Nothing Then Set AppEvents = New AppEventHandler
    Set AppEvents.App = Application

    AddMenuItem "New Latex display...", "NewLatexEquation", 18 '226
    AddMenuItem "Edit Latex display...", "EditLatexEquation", 37
    AddMenuItem "Regenerate selection...", "RegenerateSelection", 19
    AddMenuItem "Settings...", "LoadSettingsForm", 548
    AddMenuItem "Generate from .tex...", "LoadDefaultFileAndGenerate", 2649

End Sub

Sub AddMenuItem(ByVal itemText As String, ByVal itemCommand As String, ByVal itemFaceId As Long)
    ' Check if we have already added the menu item
    Dim initialized As Boolean
    Dim bef As Integer
    initialized = False
    bef = 1
    Dim Menu As CommandBars
    Set Menu = Application.CommandBars
    Dim i As Long
    For i = 1 To Menu("Insert").Controls.count
        With Menu("Insert").Controls(i)
            If .Caption = itemText Then
                initialized = True
                Exit For
            ElseIf InStr(.Caption, "Dia&gram") Then
                bef = i
            End If
        End With
    Next

    ' Create the menu choice.
    If Not initialized Then
        Dim NewControl As CommandBarControl
        Set NewControl = Menu("Insert").Controls.Add _
                              (Type:=msoControlButton, _
                               before:=bef, _
                               Id:=itemFaceId)
        NewControl.Caption = itemText
        NewControl.OnAction = itemCommand
        NewControl.Style = msoButtonIconAndCaption
    End If
End Sub

Sub UnInitializeApp()

    RemoveMenuItem "New Latex display..."
    RemoveMenuItem "Edit Latex display..."
    RemoveMenuItem "Regenerate selection..."
    RemoveMenuItem "Settings..."
    RemoveMenuItem "Generate from .tex..."
    ' Clean up items added by older versions
    RemoveMenuItem "Convert to Shape..."
    RemoveMenuItem "Convert to Picture..."
    RemoveMenuItem "Insert vector file..."
    RemoveMenuItem "Regenerate selected displays..."
    RemoveMenuItem "Convert to EMF..."
    RemoveMenuItem "Convert to PNG..."

End Sub

Sub RemoveMenuItem(ByVal itemText As String)
    Dim Menu As CommandBars
    Set Menu = Application.CommandBars
    Dim i As Variant
    For i = 1 To Menu("Insert").Controls.count
        If Menu("Insert").Controls(i).Caption = itemText Then
            Menu("Insert").Controls(i).Delete
            Exit For
        End If
    Next
End Sub

Sub ButtonCancel_Click()
    Unload LatexForm
End Sub

' Fonts that will be used for the display being generated
Private Sub GetEffectiveFonts(ByRef FontMain As String, ByRef FontJapanese As String, ByRef FontMath As String)
    If CheckBoxRibbonFonts.value Then
        FontMain = GetRibbonFont(FONT_KIND_MAIN)
        FontJapanese = GetRibbonFont(FONT_KIND_JAPANESE)
        FontMath = GetRibbonFont(FONT_KIND_MATH)
    Else
        FontMain = DisplayFontMain
        FontJapanese = DisplayFontJapanese
        FontMath = DisplayFontMath
    End If
End Sub

Private Sub UpdateFontLabel()
    Dim FontMain As String, FontJapanese As String, FontMath As String
    GetEffectiveFonts FontMain, FontJapanese, FontMath
    LabelFonts.Caption = FontSummary(FontMain, FontJapanese, FontMath)
    LabelFonts.ControlTipText = "Main: " & IIf(FontMain = vbNullString, "(document)", FontMain) _
                              & " | Japanese: " & IIf(FontJapanese = vbNullString, "(document)", FontJapanese) _
                              & " | Math: " & IIf(FontMath = vbNullString, "(document)", FontMath)
End Sub

Private Sub CheckBoxRibbonFonts_Click()
    UpdateFontLabel
End Sub

#If Mac Then
Private Sub DeleteTempFile(fs As MacFileSystemObject, ByVal TempPath As String, ByVal FileName As String)
    If fs.FileExists(TempPath & FileName) Then fs.FindDelete TempPath, FileName
End Sub
#Else
Private Sub DeleteTempFile(fs As FileSystemObject, ByVal TempPath As String, ByVal FileName As String)
    If fs.FileExists(TempPath & FileName) Then fs.DeleteFile TempPath & FileName
End Sub
#End If

Sub ButtonRun_Click()
    Dim TempPath As String
    TempPath = CleanPath(TextBoxTempFolder.Text)
    If Not IsPathWritable(TempPath) Then Exit Sub

    Dim FilePrefix As String
    FilePrefix = DefaultFilePrefix

    Dim debugMode As Boolean
    debugMode = checkboxDebug.value

    ' Check if an external editor is being used as default, if so, do not delete temp files to avoid issues with external editor
    Dim UseExternalEditor As Boolean
    UseExternalEditor = GetITSetting("UseExternalEditor", False)
    Dim AddAltText As Boolean
    AddAltText = GetITSetting("AddAltText", True)

    Dim libgsPath As String
    libgsPath = GetITSetting("Libgs", DEFAULT_LIBGS)
    Dim libgsString As String
    If libgsPath <> vbNullString Then
        libgsString = " --libgs=" & ShellEscape(libgsPath)
    Else
        libgsString = vbNullString
    End If

    Dim TimeOutTimeString As String
    Dim TimeOutTime As Long
    TimeOutTimeString = GetTimeOutSeconds() ' Wait N seconds for each process to complete
    TimeOutTime = val(NormalizeDecimalNumber(TimeOutTimeString)) * 1000

    ' Fonts and color for this display
    Dim FontMain As String, FontJapanese As String, FontMath As String
    GetEffectiveFonts FontMain, FontJapanese, FontMath
    Dim UseColor As Boolean
    UseColor = CheckBoxChooseColor.value
    If UseColor And Not IsValidHexColor(TextBoxChooseColor.Text) Then
        MsgBox "The color must be given as 6 hexadecimal digits (RRGGBB), e.g. FF0000 for red."
        Exit Sub
    End If

    ' Write latex to a temp file, plus the wrapper that applies the font/color setup
    Dim WrapperText As String
    WrapperText = BuildWrapperTeX(FontMain, FontJapanese, FontMath, UseColor, TextBoxChooseColor.Text, FilePrefix & ".tex")
    On Error GoTo FileNotWritable
    WriteToFile TempPath, FilePrefix, ".tex", TextWindow1.Text
    If WrapperText <> vbNullString Then
        WriteToFile TempPath, FilePrefix & "_wrapper", ".tex", WrapperText
    End If
    On Error GoTo 0

    #If Mac Then
        Dim fs As New MacFileSystemObject
    #Else
        Dim fs As New FileSystemObject
    #End If
    FrameProcess.Visible = True

    Dim RetVal As Long
    Dim FinalFilename As String
    Dim OutputType As String
    Dim ErrorMessage As String
    Dim RunCommand As String

    ' Remove results of a previous run so that a failing step cannot pick up stale files
    DeleteTempFile fs, TempPath, FilePrefix & ".log"
    DeleteTempFile fs, TempPath, FilePrefix & ".pdf"
    DeleteTempFile fs, TempPath, FilePrefix & ".eps"
    DeleteTempFile fs, TempPath, FilePrefix & ".svg"

    ' 1) LuaLaTeX -> PDF
    LabelProcess.Caption = "LuaLaTeX to PDF..."
    FrameProcess.Repaint
    If WrapperText <> vbNullString Then
        RunCommand = ConversionCommand(LUALATEX_COMMAND, GetLuaLaTeXOptions()) _
                     & " -jobname=" & FilePrefix & " " & FilePrefix & "_wrapper.tex"
    Else
        RunCommand = ConversionCommand(LUALATEX_COMMAND, GetLuaLaTeXOptions()) & " " & FilePrefix & ".tex"
    End If
    RetVal& = Execute(RunCommand, TempPath, debugMode, TimeOutTime)
    If (RetVal& <> 0 Or Not fs.FileExists(TempPath & FilePrefix & ".pdf")) Then
        ' Error in Latex code: read log file and show it to the user
        If fs.FileExists(TempPath & FilePrefix & ".log") Then
            ShowLogFile (TempPath & FilePrefix & ".log")
        Else
            ErrorMessage = "lualatex did not return in " & TimeOutTimeString & " seconds and may have hung." _
            & vbNewLine & "The first run with a new font can take long while the font database is built: try again or increase the time out." _
            & vbNewLine & "You may also try generating in Debug mode, as it will let you know if any font/package is missing."
            ShowError ErrorMessage, RunCommand
        End If
        FrameProcess.Visible = False
        Exit Sub
    End If

    ' 2) PDF -> EPS with Ghostscript: glyphs become outlines (-dNoOutputFonts) and the
    '    bounding box is cropped to the contents
    LabelProcess.Caption = "PDF to EPS..."
    FrameProcess.Repaint
    RunCommand = GhostscriptCommandLine() & " -dBATCH -dNOPAUSE -sDEVICE=eps2write" _
                 & " -sOutputFile=" & FilePrefix & ".eps " & FilePrefix & ".pdf"
    RetVal& = Execute(RunCommand, TempPath, debugMode, TimeOutTime)
    If (RetVal& <> 0 Or Not fs.FileExists(TempPath & FilePrefix & ".eps")) Then
        ErrorMessage = "Error while using Ghostscript to convert the PDF to EPS." _
            & vbNewLine & "Check the Ghostscript command in Main Settings (TeX Live on Windows: rungs, MiKTeX: mgs, Mac/Linux: gs)."
        ShowError ErrorMessage, RunCommand
        FrameProcess.Visible = False
        Exit Sub
    End If
    
    ' 3) EPS -> SVG
    LabelProcess.Caption = "EPS to SVG..."
    FrameProcess.Repaint
    RunCommand = ConversionCommand(DVISVGM_COMMAND, "--eps " & GetDvisvgmOptions()) & libgsString _
                 & " -o " & FilePrefix & ".svg " & FilePrefix & ".eps"
    RetVal& = Execute(RunCommand, TempPath, debugMode, TimeOutTime)
    If (RetVal& <> 0 Or Not fs.FileExists(TempPath & FilePrefix & ".svg")) Then
        ErrorMessage = "Error while using dvisvgm to convert from EPS to SVG."
        ShowError ErrorMessage, RunCommand
        FrameProcess.Visible = False
        Exit Sub
    End If
    ' Stroked rules (fraction bars etc.) are not drawn by PowerPoint on screen: make them filled
    ConvertSvgStrokesToFills TempPath & FilePrefix & ".svg"
    FinalFilename = FilePrefix & ".svg"
    OutputType = "SVG"

    ' Latex run successful.

    ' Now we prepare the insertion of the image
    LabelProcess.Caption = "Insert image..."
    FrameProcess.Repaint

    ' If we are in Edit mode, store parameters of old image
    Dim posX As Single
    Dim posY As Single
    Dim oldHeight As Single
    Dim oldWidth As Single
    Dim Sel As Selection
    Set Sel = Application.ActiveWindow.Selection
    Dim oldshape As Shape
    Dim oldshapeIsVector As Boolean
    Dim s As Shape
    Dim j As Long
    Dim IsInGroup As Boolean
    IsInGroup = False
    If ButtonRun.Caption = "ReGenerate" Then
        If Sel.ShapeRange.Type = msoGroup And Sel.HasChildShapeRange Then
            ' Old image is part of a group
            Set oldshape = Sel.ChildShapeRange(1)
            IsInGroup = True
            Dim arr() As Variant ' gather all shapes to be regrouped later on
            j = 0
            For Each s In Sel.ShapeRange.GroupItems
                If s.Name <> oldshape.Name Then
                    j = j + 1
                    ReDim Preserve arr(1 To j)
                    arr(j) = s.Name
                End If
            Next

            ' Store the group's animation and Zorder info in a dummy object tmpGroup
            Dim oldGroup As Shape
            Set oldGroup = Sel.ShapeRange(1)
            Dim tmpGroup As Shape
            Set tmpGroup = ActiveWindow.Selection.SlideRange.Shapes.AddShape(msoShapeDiamond, 1, 1, 1, 1)
            MoveAnimation oldGroup, tmpGroup
            MatchZOrder oldGroup, tmpGroup

            ' Tag all elements in the group with their hierarchy level and their name or group name
            Dim MaxGroupLevel As Long
            MaxGroupLevel = TagGroupHierarchy(arr, oldshape.Name)

        Else
            Set oldshape = Sel.ShapeRange(1)
        End If
        posX = oldshape.Left
        posY = oldshape.Top
        oldHeight = oldshape.Height
        oldWidth = oldshape.Width
        oldshapeIsVector = False
        If oldshape.Tags.item("BitmapVector") <> vbNullString Then
            If oldshape.Tags.item("BitmapVector") = 1 Then
                oldshapeIsVector = True
            End If
        End If
    Else
        posX = 200
        posY = 200
        If Sel.Type = ppSelectionShapes Then ' if something is selected on a slide, use its position for the new display
            posX = Sel.ShapeRange(1).Left
            posY = Sel.ShapeRange(1).Top
        End If
    End If

    ' Get scaling factors
    ' Displays are always SVG now, but displays created by older versions (PNG/PDF/EMF) can be
    ' regenerated: their size is converted using the factors below.
    Const LegacyOutputDpi As Long = 1200 ' default resolution of the former PNG output
    Dim default_screen_dpi As Double
    default_screen_dpi = 96
    Dim isTexpoint As Boolean
    Dim tScaleWidth As Single, tScaleHeight As Single
    Dim MagicScalingFactorEMF As Single, MagicScalingFactorPNG As Single
    Dim MagicScalingFactorSVG As Single, MagicScalingFactorPDF As Single
    Dim MagicScalingFactor As Single
    MagicScalingFactorEMF = 1
    MagicScalingFactorPNG = default_screen_dpi / LegacyOutputDpi
    MagicScalingFactorPDF = 1
    MagicScalingFactorSVG = 1
    MagicScalingFactor = MagicScalingFactorSVG

    Dim PointSize As Single
    If ButtonRun.Caption <> "ReGenerate" Or CheckBoxReset.value Then
        PointSize = val(NormalizeDecimalNumber(textboxSize.Text))
        tScaleWidth = PointSize / 10 * MagicScalingFactor  ' 1/10 is for the default LaTeX point size (10 pt)
        tScaleHeight = tScaleWidth
    Else
        ' Handle the case of Texpoint displays
        isTexpoint = False
        Dim OldDpi As Long
        OldDpi = LegacyOutputDpi
        With oldshape.Tags
            If .item("TEXPOINTSCALING") <> vbNullString Then
                isTexpoint = True
                tScaleWidth = val(NormalizeDecimalNumber(.item("TEXPOINTSCALING"))) * MagicScalingFactor
                tScaleHeight = tScaleWidth
            End If
            If .item("OUTPUTDPI") <> vbNullString Then
                OldDpi = val(NormalizeDecimalNumber(.item("OUTPUTDPI")))
            End If
        End With
        If Not isTexpoint Then ' modifying a normal display
            Dim HeightOld As Single, WidthOld As Single
            HeightOld = oldshape.Height
            WidthOld = oldshape.Width
            tScaleHeight = 1
            tScaleWidth = 1
            If oldshapeIsVector = False Then ' this deals with displays from very old versions of IguanaTex that lack proper size tags
                oldshape.ScaleHeight 1#, msoTrue
                oldshape.ScaleWidth 1#, msoTrue
                tScaleHeight = HeightOld / oldshape.Height * 960 / LegacyOutputDpi ' 0.8=960/1200 is there to preserve scaling of displays created with old versions of IguanaTex
                tScaleWidth = WidthOld / oldshape.Width * 960 / LegacyOutputDpi
            End If
            With oldshape.Tags
                If .item("ORIGINALHEIGHT") <> vbNullString Then
                    Dim tmpHeight As Single
                    tmpHeight = val(NormalizeDecimalNumber(.item("ORIGINALHEIGHT")))
                    tScaleHeight = HeightOld / tmpHeight * OldDpi / LegacyOutputDpi
                End If
                If .item("ORIGINALWIDTH") <> vbNullString Then
                    Dim tmpWidth As Single
                    tmpWidth = val(NormalizeDecimalNumber(.item("ORIGINALWIDTH")))
                    tScaleWidth = WidthOld / tmpWidth * OldDpi / LegacyOutputDpi
                End If
            End With

            Dim OldMagicScalingFactor As Single
            OldMagicScalingFactor = 1
            With oldshape.Tags
                    If .item("OUTPUTTYPE") <> vbNullString Then
                        Select Case .item("OUTPUTTYPE")
                            Case "EMF": OldMagicScalingFactor = MagicScalingFactorEMF
                            Case "PNG": OldMagicScalingFactor = MagicScalingFactorPNG
                            Case "PDF": OldMagicScalingFactor = MagicScalingFactorPDF
                            Case "SVG": OldMagicScalingFactor = MagicScalingFactorSVG
                            Case Else: OldMagicScalingFactor = 1
                        End Select
                    Else ' from an older version where we do not record OutputType
                        If oldshapeIsVector = False Then ' PNG
                            OldMagicScalingFactor = MagicScalingFactorPNG
                        Else ' EMF
                            OldMagicScalingFactor = MagicScalingFactorEMF
                        End If
                    End If
            End With
            ' Compensate for any change between formats
            tScaleHeight = tScaleHeight * MagicScalingFactor / OldMagicScalingFactor
            tScaleWidth = tScaleWidth * MagicScalingFactor / OldMagicScalingFactor
        End If
    End If


    ' Insert image and rescale it
    Dim NewShape As Shape
    Set NewShape = AddDisplayShape(TempPath + FinalFilename, posX, posY)
    If NewShape Is Nothing Then
        FrameProcess.Visible = False
        MsgBox "Could not insert the display: please select a slide first."
        Exit Sub
    End If
    Set NewShape = ScaleSVGDisplay(NewShape, tScaleWidth, tScaleHeight, posX, posY)
    ' Tag shape with its "original" size, obtained by dividing the current height/width by the scaling factors applied above
    NewShape.Tags.Add "ORIGINALHEIGHT", Str(NewShape.Height / tScaleHeight)
    NewShape.Tags.Add "ORIGINALWIDTH", Str(NewShape.Width / tScaleWidth)
    NewShape.Tags.Add "OUTPUTTYPE", OutputType
    NewShape.Tags.Add "IGUANATEXVERSION", IGUANATEX_VERSION

    If CheckBoxForcePreserveSize.value Then
        ' We are forcing the new shape to have the same size as the old shape
        With NewShape
            .LockAspectRatio = msoFalse
            .Height = oldHeight
            .Width = oldWidth
            .LockAspectRatio = msoTrue
        End With
    End If

    If ButtonRun.Caption = "ReGenerate" Then ' We are editing+resetting size of an old display, we keep rotation
        NewShape.Rotation = oldshape.Rotation
        If Not CheckBoxReset.value Then
            NewShape.LockAspectRatio = oldshape.LockAspectRatio ' Unlock aspect ratio if old display had it unlocked
        End If
    End If

    ' Add tags
    AddTagsToShape NewShape, FontMain, FontJapanese, FontMath
    ' Link the display to its .tex file in the project folder (see ProjectLink)
    LinkAfterGenerate NewShape, oldshape, TextWindow1.Text

    ' Copy animation settings and formatting from old image, then delete it
    If ButtonRun.Caption = "ReGenerate" Then
        Dim TransferDesign As Boolean
        TransferDesign = True
        ' Formatting of former Picture (PNG/PDF) or EMF-group displays does not carry over to an SVG picture
        If (Not oldshapeIsVector) Or oldshape.Type = msoGroup Or CheckBoxResetFormat.value Then
            TransferDesign = False
        End If
        Dim j_remain As Long, j_current As Long
        Dim n As Variant
        Dim ThisShapeLevel As Long, i_tag As Long, Level As Long
        If IsInGroup Then
            ' Transfer format to new shape
            MatchZOrder oldshape, NewShape
            If TransferDesign Then
                oldshape.PickUp
                NewShape.Apply
            End If
            ' Handle the case of shape within EMF group.
            Dim DeleteLowestLayer As Boolean
            DeleteLowestLayer = False
            If oldshape.Tags.item("EMFchild") <> vbNullString Then
                DeleteLowestLayer = True
            End If
            oldshape.Delete

            Dim newGroup As Shape
            ' Get current slide, it will be used to group ranges
            Dim sld As Slide
            Dim SlideIndex As Long
            SlideIndex = ActiveWindow.View.Slide.SlideIndex
            Set sld = ActivePresentation.Slides(SlideIndex)

            ' Group all non-modified elements from old group, plus modified element
            j = j + 1
            ReDim Preserve arr(1 To j)
            arr(j) = NewShape.Name
            If DeleteLowestLayer Then
                Dim arr_remain() As Variant
                j_remain = 0
                For Each n In arr
                    Set s = ActiveWindow.Selection.SlideRange.Shapes(n)
                    ThisShapeLevel = 0
                    For i_tag = 1 To s.Tags.count
                        If (s.Tags.Name(i_tag) = "LAYER") Then
                            ThisShapeLevel = val(s.Tags.value(i_tag))
                        End If
                    Next
                    If ThisShapeLevel = 1 Then
                        s.Delete
                    Else
                        j_remain = j_remain + 1
                        ReDim Preserve arr_remain(1 To j_remain)
                        arr_remain(j_remain) = s.Name
                    End If
                Next
                NewShape.Tags.Add "LAYER", 2
                arr = arr_remain
            Else
                NewShape.Tags.Add "LAYER", 1
            End If
            NewShape.Tags.Add "SELECTIONNAME", NewShape.Name

            ' Hierarchically re-group elements
            For Level = 1 To MaxGroupLevel
                Dim CurrentLevelArr() As Variant
                j_current = 0
                For Each n In arr
                    ThisShapeLevel = 0
                    Dim ThisShapeSelectionName As String
                    ThisShapeSelectionName = vbNullString
                    On Error Resume Next
                    With ActiveWindow.Selection.SlideRange.Shapes(n).Tags
                        For i_tag = 1 To .count
                            If (.Name(i_tag) = "LAYER") Then
                                ThisShapeLevel = val(.value(i_tag))
                            End If
                            If (.Name(i_tag) = "SELECTIONNAME") Then
                                ThisShapeSelectionName = .value(i_tag)
                            End If
                        Next
                    End With


                    If ThisShapeLevel = Level Then
                        If j_current > 0 Then
                            If Not IsInArray(CurrentLevelArr, ThisShapeSelectionName) Then
                                j_current = j_current + 1
                                ReDim Preserve CurrentLevelArr(1 To j_current)
                                CurrentLevelArr(j_current) = ThisShapeSelectionName
                            End If
                        Else
                            j_current = j_current + 1
                            ReDim Preserve CurrentLevelArr(1 To j_current)
                            CurrentLevelArr(j_current) = ThisShapeSelectionName
                        End If
                    End If
                Next

                If j_current > 1 Then
                    Set newGroup = sld.Shapes.Range(CurrentLevelArr).Group
                    j = j + 1
                    ReDim Preserve arr(1 To j)
                    arr(j) = newGroup.Name
                    newGroup.Tags.Add "SELECTIONNAME", newGroup.Name
                    newGroup.Tags.Add "LAYER", Level + 1
                End If

            Next

            ' Delete the tags to avoid conflict with future runs
            For Each n In arr
                On Error Resume Next
                    ActiveWindow.Selection.SlideRange.Shapes(n).Tags.Delete ("SELECTIONNAME")
                    ActiveWindow.Selection.SlideRange.Shapes(n).Tags.Delete ("LAYER")
            Next
            On Error GoTo 0

            ' Use temporary group to retrieve the group's original animation and Zorder
            MoveAnimation tmpGroup, newGroup
            MatchZOrder tmpGroup, newGroup
            tmpGroup.Delete
        Else
            MoveAnimation oldshape, NewShape
            MatchZOrder oldshape, NewShape
            If TransferDesign Then
                oldshape.PickUp
                NewShape.Apply
            End If
            oldshape.Delete
        End If
    End If

    ' Add Alternative Text
    If AddAltText = True Then
        NewShape.AlternativeText = TextWindow1.Text
        NewShape.Title = "IguanaTex Shape Display"
    End If

    ' Its key may have changed when it was regrouped: the link follows it
    RefreshLinkOwner NewShape

    ' Select the new shape
    NewShape.Select
    ' Let an external edit of this code follow the new display
    Set ExtEditGeneratedShape = NewShape


    ' Delete temp files if not in debug mode, external editor not used, and chose not to keep them in Main Settings
    Dim KeepTempFiles As Boolean
    KeepTempFiles = GetITSetting("KeepTempFiles", True)
    If (Not debugMode) And (Not UseExternalEditor) And (Not KeepTempFiles) Then
        On Error Resume Next
        #If Mac Then
            fs.FindDelete TempPath, FilePrefix + "*.*"
        #Else
            fs.DeleteFile TempPath + FilePrefix + "*.*"
        #End If
        On Error GoTo 0
    End If



    FrameProcess.Visible = False
    Unload LatexForm
Exit Sub

FileNotWritable:
   MsgBox "An error occurred while writing the temporary files """ & TempPath & FilePrefix & ".*""." & vbCrLf & _
          "Please make sure none of these files is open in another application."
End Sub

Private Sub AddTagsToShape(ByVal vSh As Shape, ByVal FontMain As String, ByVal FontJapanese As String, ByVal FontMath As String)
    With vSh.Tags
        .Add "LATEXADDIN", TextWindow1.Text
        .Add "IGUANATEXSIZE", NormalizeDecimalNumber(textboxSize.Text)
        .Add "IGUANATEXCURSOR", TextWindow1.SelStart
        .Add "TRANSPARENCY", True
        .Add "CHOOSECOLOR", CheckBoxChooseColor.value
        .Add "COLORHEX", TextBoxChooseColor.Text
        .Add "FILENAME", TextBoxFile.Text
        .Add "LATEXENGINEID", LEGACY_LUALATEX_ENGINE_ID
        .Add "TEMPFOLDER", TextBoxTempFolder.Text
        .Add "LATEXFORMHEIGHT", Str(LatexForm.Height)
        .Add "LATEXFORMWIDTH", Str(LatexForm.Width)
        .Add "LATEXFORMWRAP", TextWindow1.WordWrap
        .Add "BitmapVector", LEGACY_SHAPE_ID
        ' Fonts (LuaLaTeX edition). FONTSET marks displays that carry font information.
        .Add "FONTSET", "1"
        If FontMain <> vbNullString Then .Add "FONTMAIN", FontMain
        If FontJapanese <> vbNullString Then .Add "FONTJA", FontJapanese
        If FontMath <> vbNullString Then .Add "FONTMATH", FontMath
    End With
End Sub

Private Sub ShowLogFile(LogFileName As String)
    LogFileViewer.TextBox1.Text = ReadAll(LogFileName)
    LogFileViewer.TextBox1.ScrollBars = fmScrollBarsBoth
    LogFileViewer.Show 1
End Sub

Private Function TagGroupHierarchy(arr As Variant, TargetName As String) As Long
    ' Arr is the list of names of (leaf) elements in this group
    ' TargetName is the display which is being modified. We're going down the branch containing it.
    Dim Sel As Selection
    ActiveWindow.Selection.SlideRange.Shapes(TargetName).Select
    Set Sel = Application.ActiveWindow.Selection

    ' This function expects to receive a grouped ShapeRange
    ' We ungroup to reveal the structure at the layer below
    Sel.ShapeRange.Ungroup
    ActiveWindow.Selection.SlideRange.Shapes(TargetName).Select

    If Sel.ShapeRange.Type = msoGroup Then
        ' We need to go further down, the element being edited is still within a group
        ' Get the name of the Target group in which it is
        Dim TargetGroupName As String
        TargetGroupName = Sel.ShapeRange(1).Name

        Dim Arr_In() As Variant ' shapes in the same group
        Dim Arr_Out() As Variant ' shapes not in the same group

        ' Split range according to whether elements are in the same group or not
        Dim j_in As Long
        Dim j_out As Long
        Dim n As Variant
        j_in = 0
        j_out = 0
        For Each n In arr
            ActiveWindow.Selection.SlideRange.Shapes(n).Select
            If Sel.ShapeRange.Type = msoGroup Then
                ' object is in group
                If Sel.ShapeRange(1).Name = TargetGroupName Then
                    j_in = j_in + 1
                    ReDim Preserve Arr_In(1 To j_in)
                    Arr_In(j_in) = n
                Else
                    j_out = j_out + 1
                    ReDim Preserve Arr_Out(1 To j_out)
                    Arr_Out(j_out) = n
                End If
            Else ' object not in group, so it can't be in the same group as Target
                j_out = j_out + 1
                ReDim Preserve Arr_Out(1 To j_out)
                Arr_Out(j_out) = n
            End If
        Next

        ' Build shape range with all elements in that group, go one level down
        Dim Tmp As Long
        Tmp = TagGroupHierarchy(Arr_In, TargetName)
        TagGroupHierarchy = Tmp + 1

        ' For all elements not in that group, tag them
        For Each n In Arr_Out
            ActiveWindow.Selection.SlideRange.Shapes(n).Select
            ActiveWindow.Selection.SlideRange.Shapes(n).Tags.Add "LAYER", TagGroupHierarchy
            If Sel.ShapeRange.Type = msoGroup Then
                ActiveWindow.Selection.SlideRange.Shapes(n).Tags.Add "SELECTIONNAME", Sel.ShapeRange(1).Name
            Else
                ActiveWindow.Selection.SlideRange.Shapes(n).Tags.Add "SELECTIONNAME", n
            End If
        Next

    Else ' we reached the final layer: the element being edited is by itself,
         ' all other elements will need to be handled either through their group
         ' name if in a group, or their name if not
        TagGroupHierarchy = 1
        For Each n In arr
            ActiveWindow.Selection.SlideRange.Shapes(n).Tags.Add "LAYER", TagGroupHierarchy
            ActiveWindow.Selection.SlideRange.Shapes(n).Tags.Add "SELECTIONNAME", n
        Next
    End If


End Function

Private Sub SaveSettings()
    SetITSetting "Debug", REG_DWORD, BoolToInt(checkboxDebug.value)
    SetITSetting "PointSize", REG_DWORD, CLng(val(NormalizeDecimalNumber(textboxSize.Text)))
    If CheckBoxResetFormat.Visible Then
        SetITSetting "ResetFormat", REG_DWORD, BoolToInt(CheckBoxResetFormat.value)
    End If
    SetITSetting "ChooseColor", REG_DWORD, BoolToInt(CheckBoxChooseColor.value)
    If CheckBoxChooseColor.value Then
        SetITSetting "ColorHex", REG_SZ, CStr(TextBoxChooseColor.Text)
    End If
    If MultiPage1.value = 0 Then
        SetITSetting "LatexCode", REG_SZ, CStr(TextWindow1.Text)
        SetITSetting "LatexCodeCursor", REG_DWORD, CLng(TextWindow1.SelStart)
        SetITSetting "EditorFontSize", REG_DWORD, CLng(TextWindow1.Font.Size)
        SetITSetting "LatexFormWrap", REG_DWORD, BoolToInt(TextWindow1.WordWrap)
    End If
    #If Mac Then
        ' We save the height/width settings without the Mac resizing factor
        SetITSetting "LatexFormHeight", REG_DWORD, CLng(LatexForm.Height / gUserFormResizeFactor)
        SetITSetting "LatexFormWidth", REG_DWORD, CLng(LatexForm.Width / gUserFormResizeFactor)
    #Else
        SetITSetting "LatexFormHeight", REG_DWORD, CLng(LatexForm.Height)
        SetITSetting "LatexFormWidth", REG_DWORD, CLng(LatexForm.Width)
    #End If
    SetITSetting "Multipage", REG_SZ, MultiPage1.value
    If MultiPage1.value = 1 Then
        SetITSetting "ReadFromFilePath", REG_SZ, CStr(TextBoxFile.Text)
    End If

End Sub

Private Sub LoadSettings()
    checkboxDebug.value = CBool(GetITSetting("Debug", False))
    CheckBoxResetFormat.value = CBool(GetITSetting("ResetFormat", False))
    CheckBoxChooseColor.value = CBool(GetITSetting("ChooseColor", False))
    TextBoxChooseColor.Text = GetITSetting("ColorHex", "000000")
    textboxSize.Text = GetITSetting("PointSize", "20")
    TextWindow1.Text = GetITSetting("LatexCode", DEFAULT_LATEX_CODE)
    TextWindow1.SelStart = GetITSetting("LatexCodeCursor", 0)
    MultiPage1.value = 0
    TextWindow1.Font.Size = val(GetITSetting("EditorFontSize", "10"))
    TextBoxTempFolder.Text = GetTempPath()
    TextWindow1.WordWrap = CBool(GetITSetting("LatexFormWrap", True))
    ToggleButtonWrap.value = TextWindow1.WordWrap
    TextBoxFile.Text = GetITSetting("ReadFromFilePath", vbNullString)

    ' New displays always use the fonts selected in the ribbon
    DisplayFontMain = vbNullString
    DisplayFontJapanese = vbNullString
    DisplayFontMath = vbNullString
    CheckBoxRibbonFonts.value = True
    CheckBoxRibbonFonts.Enabled = False
    UpdateFontLabel

    TemplateSortedListString = GetITSetting("TemplateSortedList", "0")
    TemplateSortedList = UnpackStringToArray(TemplateSortedListString)
    TemplateNameSortedListString = GetITSetting("TemplateNameSortedList", "New Template")
    ComboBoxTemplate.List = UnpackStringToArray(TemplateNameSortedListString)
End Sub


Sub ButtonTeXPath_Click()
    #If Mac Then
        TextBoxFile.Text = MacChooseFileOfType("tex")
    #Else
        TextBoxFile.Text = BrowseFilePath(TextBoxFile.Text, "Tex Files", "*.tex")
    #End If
    TextBoxFile.SetFocus
End Sub

Sub CheckBoxReset_Click()
    Apply_CheckBoxReset
End Sub

Private Sub Apply_CheckBoxReset()
    textboxSize.Enabled = CheckBoxReset.value = True
End Sub

Private Sub CheckBoxChooseColor_Click()
    TextBoxChooseColor.Enabled = CheckBoxChooseColor.value
End Sub

Sub CheckBoxForcePreserveSize_Click()
    If CheckBoxForcePreserveSize.value = True Then
        CheckBoxReset.Enabled = False
        CheckBoxReset.value = False
    Else
        CheckBoxReset.Enabled = True
    End If
    Apply_CheckBoxReset
End Sub

Sub ButtonAbout_Click()
    AboutBox.Show 1
End Sub


Sub ButtonMakeDefault_Click()
    SaveSettings
    Select Case MultiPage1.value
        Case 0 ' Direct input
            TextWindow1.SetFocus
        Case 1 ' Read from file
            TextBoxFile.SetFocus
        Case Else ' Templates
            TextWindowTemplateCode.SetFocus
    End Select
End Sub

Sub CmdButtonExternalEditor_Click()
    #If Mac Then
        ExternalEditorForm.LaunchExternalEditor TextBoxTempFolder.Text, TextWindow1.Text
    #Else
        ' Saving the file in the editor updates the code in this window
        ExtEditFromForm TextBoxTempFolder.Text, TextWindow1.Text
    #End If
End Sub

Sub CmdButtonImportCode_Click()
    TextWindowTemplateCode.Text = TextWindow1.Text
    TextWindowTemplateCode.SelStart = TextWindow1.SelStart
    TextWindowTemplateCode.SetFocus
End Sub

Sub CmdButtonLoadTemplate_Click()
    If TextWindowTemplateCode.Text = vbNullString Then
        MsgBox "Please select a template to be loaded"
    Else
        TextWindow1.Text = TextWindowTemplateCode.Text
        TextWindow1.SelStart = TextWindowTemplateCode.SelStart
        MultiPage1.value = 0
        ToggleInputMode
    End If
End Sub

Sub CmdButtonRemoveTemplate_Click()
    Dim RemovedIndex As Long
    RemovedIndex = ComboBoxTemplate.ListIndex
    If ComboBoxTemplate.ListCount > 1 Then
        ' We should also be deleting the registry entry, but well, it does not take much space and will likely get reused anyway
        ComboBoxTemplate.RemoveItem RemovedIndex

        ' update the array that contains the sorted list of template IDs
        Dim TemplateID As Long
        TemplateID = TemplateSortedList(RemovedIndex)
        Dim i As Long
        For i = RemovedIndex To UBound(TemplateSortedList) - 1
            TemplateSortedList(i) = TemplateSortedList(i + 1)
        Next i
        TemplateSortedList(UBound(TemplateSortedList)) = TemplateID
    Else
        ComboBoxTemplate.Clear
        ComboBoxTemplate.AddItem "New Template" 'prepare spot for new template
        ComboBoxTemplate.Text = vbNullString
    End If
    UpdateTemplateRegistry
    ComboBoxTemplate.ListIndex = RemovedIndex
    TextWindowTemplateCode.SetFocus
End Sub

Sub CmdButtonSaveTemplate_Click()
    ' get the right ID from the array of sorted template IDs
    Dim TemplateID As Long
    TemplateID = TemplateSortedList(ComboBoxTemplate.ListIndex)
    ' add trailing new line if there isn't one: this helps with a bug where text with multi-byte characters gets chopped
    If Not Right$(TextWindowTemplateCode.Text, 1) = NEWLINE And Not Right$(TextWindowTemplateCode.Text, 1) = Chr$(10) Then
        TextWindowTemplateCode.Text = TextWindowTemplateCode.Text & NEWLINE
    End If
    ' build the corresponding registry key string
    ' Save name, code and temp folder
    Dim RegStr As String
    RegStr = "TemplateCode" & TemplateID
    SetITSetting RegStr, REG_SZ, CStr(TextWindowTemplateCode.Text)
    RegStr = "TemplateCodeSelStart" & TemplateID
    SetITSetting RegStr, REG_DWORD, CLng(TextWindowTemplateCode.SelStart)
    RegStr = "TemplateTempFolder" & TemplateID
    SetITSetting RegStr, REG_SZ, CStr(TextBoxTempFolder.Text)
    ' if saved template was the "New Template", prepare new spot for next new template
    If ComboBoxTemplate.ListIndex = ComboBoxTemplate.ListCount - 1 Then
        ComboBoxTemplate.AddItem "New Template"
        If ComboBoxTemplate.ListCount - 1 > UBound(TemplateSortedList) Then
            ReDim Preserve TemplateSortedList(0 To UBound(TemplateSortedList) + 1) As String
            TemplateSortedList(UBound(TemplateSortedList)) = CStr(ComboBoxTemplate.ListCount - 1)
        End If
    End If
    ComboBoxTemplate.List(ComboBoxTemplate.ListIndex) = TextBoxTemplateName.Text
    UpdateTemplateRegistry
    TextWindowTemplateCode.SetFocus
End Sub



Sub ComboBoxTemplate_Click()
    TextBoxTemplateName.Text = ComboBoxTemplate.Text
    ' Except for the empty "New Template" slot, get the code and temp folder from registry
    If ComboBoxTemplate.ListIndex = ComboBoxTemplate.ListCount - 1 Then
        TextWindowTemplateCode.Text = vbNullString
        TextBoxTempFolder.Text = GetTempPath()
    Else
        ' get the right ID from the array of sorted template IDs
        Dim TemplateID As Long
        TemplateID = TemplateSortedList(ComboBoxTemplate.ListIndex)
        ' build the corresponding registry key string
        Dim RegStr As String
        RegStr = "TemplateCode" & TemplateID
        TextWindowTemplateCode.Text = GetITSetting(RegStr, vbNullString)
        RegStr = "TemplateCodeSelStart" & TemplateID
        TextWindowTemplateCode.SelStart = GetITSetting(RegStr, 0)
        RegStr = "TemplateTempFolder" & TemplateID
        TextBoxTempFolder.Text = GetITSetting(RegStr, GetTempPath())
    End If
    TextWindowTemplateCode.SetFocus
End Sub

Private Sub UpdateTemplateRegistry()
    ' update the list of saved templates names in the registry (will be used to initialize combo box content)
    TemplateSortedListString = PackArrayToString(TemplateSortedList)
    SetITSetting "TemplateSortedList", REG_SZ, CStr(TemplateSortedListString)
    ' save list of template names to registry
    Dim myArray() As String
    ReDim myArray(0 To ComboBoxTemplate.ListCount - 1) As String
    Dim i As Long
    For i = LBound(myArray) To UBound(myArray)
        myArray(i) = ComboBoxTemplate.List(i)
    Next i
    TemplateNameSortedListString = PackArrayToString(myArray)
    SetITSetting "TemplateNameSortedList", REG_SZ, CStr(TemplateNameSortedListString)
End Sub

Private Sub CmdButtonTemplateFontDown_Click()
    If TextWindowTemplateCode.Font.Size > 4 Then
        TextWindowTemplateCode.Font.Size = TextWindowTemplateCode.Font.Size - 1
    End If
End Sub

Private Sub CmdButtonTemplateFontUp_Click()
    If TextWindowTemplateCode.Font.Size < 72 Then
        TextWindowTemplateCode.Font.Size = TextWindowTemplateCode.Font.Size + 1
    End If
End Sub

Private Sub CmdButtonEditorFontDown_Click()
    If TextWindow1.Font.Size > 4 Then
        TextWindow1.Font.Size = TextWindow1.Font.Size - 1
    End If
End Sub

Private Sub CmdButtonEditorFontUp_Click()
    If TextWindow1.Font.Size < 72 Then
        TextWindow1.Font.Size = TextWindow1.Font.Size + 1
    End If
End Sub

Private Sub ToggleButtonWrap_Click()
    TextWindow1.WordWrap = ToggleButtonWrap.value = True
End Sub

Private Sub UserForm_Initialize()
    #If Mac Then

    #Else
        Set TextWindow1 = Me.TextBox1
        Set TextWindowTemplateCode = Me.TextBoxTemplateCode
    #End If

    LoadSettings
    TextBoxChooseColor.Enabled = CheckBoxChooseColor.value
    ' With multiple monitors, the "CenterOwner" option to open the UserForm in the center of the parent window
    ' does not seem to work, at least in Office 2010.
    ' The following code to manually place the UserForm somehow makes the "CenterOwner" option work.
    ' Remark: if used with the Manual placement option, it would place the window to the left, under the ribbon.
    Me.Top = Application.Top + 110
    Me.Left = Application.Left + 25
    #If Mac Then
        Me.Height = 320
        Me.Width = 385
        ResizeUserForm Me
    #Else
        Me.Height = FIXED_FORM_HEIGHT
        Me.Width = FIXED_FORM_WIDTH
    #End If
    ShowAcceleratorTip Me.ButtonRun
    ShowAcceleratorTip Me.ButtonCancel
    ShowAcceleratorTip Me.ButtonMakeDefault
    ShowAcceleratorTip Me.ButtonLoadFile
    ShowAcceleratorTip Me.ButtonLoadAndGenerate

    ShowAcceleratorTip Me.MultiPage1.Pages(0)
    ShowAcceleratorTip Me.MultiPage1.Pages(1)
    ShowAcceleratorTip Me.MultiPage1.Pages(2)

    ' Only the code is edited here: one page, no tabs
    MultiPage1.value = 0
    MultiPage1.Pages(1).Visible = False
    MultiPage1.Pages(2).Visible = False
    MultiPage1.Style = fmTabStyleNone
    HideMovedControls
    ButtonRun.ControlTipText = "Generate (Ctrl+Enter)"

    FrameProcess.Visible = False


End Sub

Private Sub UserForm_Terminate()
    ExtEditFormClosed
    ClearPendingLink
End Sub

Public Function isFormModeless() As Boolean

    On Error GoTo EH

    Me.Show vbModeless
    isFormModeless = True

    Exit Function

EH:
    isFormModeless = False

End Function


Private Sub UserForm_Activate()
    DoneWithActivation = False

    ' We have to be careful of the case where the edit window gets activated in vbModeless mode
    If Not isFormModeless Then
        #If Mac Then
            'Execute macro to enable resizeability
            MakeFormResizable Me
            MacEnableCopyPaste Me
            MacEnableAccelerators Me
            checkboxDebug.Accelerator = "E"
        #End If

        #If Mac Then
            If Not FormHeightWidthSet Then
                LatexForm.Height = GetITSetting("LatexFormHeight", 320) * gUserFormResizeFactor
                LatexForm.Width = GetITSetting("LatexFormWidth", 385) * gUserFormResizeFactor
            End If
        #Else
            LatexForm.Height = FIXED_FORM_HEIGHT
            LatexForm.Width = FIXED_FORM_WIDTH
        #End If
        'ResizeForm
        ToggleInputMode
        DoneWithActivation = True
    End If

End Sub

Sub RetrieveOldShapeInfo(ByVal oldshape As Shape, ByVal mainText As String)
    CheckBoxReset.Visible = True
    CheckBoxReset.value = False
    CheckBoxResetFormat.Visible = True
    CheckBoxResetFormat.value = False
    CheckBoxForcePreserveSize.Visible = True
    CheckBoxForcePreserveSize.value = False
    Label2.Caption = "Reset size:"
    ButtonRun.Caption = "ReGenerate"
    ButtonRun.Accelerator = "G"

    TextWindow1.Text = mainText
    Dim CursorPosition As Long
    CursorPosition = Len(TextWindow1.Text)

    Dim FormHeightSet As Boolean
    Dim FormWidthSet As Boolean
    FormHeightSet = False
    FormWidthSet = False

    ' Displays keep their own fonts unless the user asks for the ribbon fonts.
    ' Displays without font information (older versions, TeXPoint, LaTeXiT) are compiled without font setup.
    DisplayFontMain = vbNullString
    DisplayFontJapanese = vbNullString
    DisplayFontMath = vbNullString

    With oldshape.Tags
        If .item("IGUANATEXSIZE") <> vbNullString Then
            textboxSize.Text = CStr(val(NormalizeDecimalNumber(.item("IGUANATEXSIZE"))))
        End If
        If .item("CHOOSECOLOR") <> vbNullString Then
            CheckBoxChooseColor.value = SanitizeBoolean(.item("CHOOSECOLOR"), False)
        Else
            CheckBoxChooseColor.value = False
        End If
        If .item("COLORHEX") <> vbNullString Then
            TextBoxChooseColor.Text = .item("COLORHEX")
        End If
        If .item("IGUANATEXCURSOR") <> vbNullString Then
            CursorPosition = .item("IGUANATEXCURSOR")
        End If
        #If Mac Then
            If .item("LATEXFORMHEIGHT") <> vbNullString Then
                LatexForm.Height = val(NormalizeDecimalNumber(.item("LATEXFORMHEIGHT")))
                FormHeightSet = True
            End If
            If .item("LATEXFORMWIDTH") <> vbNullString Then
                LatexForm.Width = val(NormalizeDecimalNumber(.item("LATEXFORMWIDTH")))
                FormWidthSet = True
            End If
        #End If
        If .item("LATEXFORMWRAP") <> vbNullString Then
            TextWindow1.WordWrap = SanitizeBoolean(.item("LATEXFORMWRAP"), True)
            ToggleButtonWrap.value = TextWindow1.WordWrap
        End If
        DisplayFontMain = .item("FONTMAIN")
        DisplayFontJapanese = .item("FONTJA")
        DisplayFontMath = .item("FONTMATH")
    End With

    CheckBoxRibbonFonts.Enabled = True
    CheckBoxRibbonFonts.value = False
    UpdateFontLabel
    TextBoxChooseColor.Enabled = CheckBoxChooseColor.value

    FormHeightWidthSet = FormHeightSet And FormWidthSet
    TextWindow1.SelStart = CursorPosition
    textboxSize.Enabled = False
    HideMovedControls
End Sub

' Size, color, fonts, temp folder, debug, Make Default, About and the Read from File / Templates
' pages are in the ribbon (IguanaTeX tab) and in Main Settings. Their controls stay, hidden: they
' hold the settings of the display being generated (also used by batch regeneration).
Private Sub HideMovedControls()
    FrameLaTeXEngine.Visible = False
    checkboxDebug.Visible = False
    ButtonAbout.Visible = False
    ButtonMakeDefault.Visible = False
    Label2.Visible = False
    textboxSize.Visible = False
    Label3.Visible = False
    CheckBoxReset.Visible = False
    CheckBoxResetFormat.Visible = False
    CheckBoxForcePreserveSize.Visible = False
    CheckBoxChooseColor.Visible = False
    TextBoxChooseColor.Visible = False
End Sub

' Editor preferences kept from one window to the next (formerly saved by Make Default)
Private Sub SaveWindowSettings()
    On Error Resume Next
    SetITSetting "EditorFontSize", REG_DWORD, CLng(TextWindow1.Font.Size)
    SetITSetting "LatexFormWrap", REG_DWORD, BoolToInt(TextWindow1.WordWrap)
    #If Mac Then
        SetITSetting "LatexFormHeight", REG_DWORD, CLng(LatexForm.Height / gUserFormResizeFactor)
        SetITSetting "LatexFormWidth", REG_DWORD, CLng(LatexForm.Width / gUserFormResizeFactor)
    #End If
End Sub


Private Function SanitizeBoolean(ByVal Str As String, ByVal Def As Boolean) As Boolean
    On Error GoTo ErrWrongBoolean:
    SanitizeBoolean = CBool(Str)
    Exit Function
ErrWrongBoolean:
    SanitizeBoolean = Def
    Resume Next
End Function

Private Sub UserForm_Resize()
    ' Minimal size: a few lines of code, and the progress label + Generate / Cancel
    Dim minLatexFormHeight As Double
    Dim minLatexFormWidth As Double
    minLatexFormHeight = 160
    minLatexFormWidth = 150 + ButtonRun.Width + ButtonCancel.Width + 40
    If LatexForm.Height < minLatexFormHeight Then
        LatexForm.Height = minLatexFormHeight
    End If
    If LatexForm.Width < minLatexFormWidth Then
        LatexForm.Width = minLatexFormWidth
    End If

    ResizeForm
End Sub

Private Sub ResizeForm()
    Const bordersize As Single = 6
    HideMovedControls

    MultiPage1.Left = bordersize
    MultiPage1.Top = bordersize
    MultiPage1.Width = Me.InsideWidth - bordersize * 2
    MultiPage1.Height = Me.InsideHeight - MultiPage1.Top - ButtonRun.Height - bordersize * 2
    ' Here, we resize TextBox1 as our reference, not TextWindow1 (which is different on Mac, and gets resized to TextBox1)
    TextBox1.Width = MultiPage1.Width - 6
    TextBox1.Height = MultiPage1.Height - TextBox1.Top - 6

    ' Bottom row: progress on the left, Generate / Cancel on the right
    ButtonCancel.Top = MultiPage1.Top + MultiPage1.Height + bordersize
    ButtonCancel.Left = MultiPage1.Left + MultiPage1.Width - ButtonCancel.Width
    ButtonRun.Top = ButtonCancel.Top
    ButtonRun.Left = ButtonCancel.Left - bordersize - ButtonRun.Width
    FrameProcess.Top = ButtonRun.Top
    FrameProcess.Left = bordersize
    FrameProcess.Width = ButtonRun.Left - 2 * bordersize
    LabelProcess.Width = FrameProcess.Width
    LabelProcess.Top = 4

    #If Mac Then
        TextWindow1.ResizeAsTarget
        TextWindowTemplateCode.ResizeAsTarget
    #End If

End Sub

Private Sub MoveAnimation(ByVal oldshape As Shape, ByVal NewShape As Shape)
    ' Move the animation settings of oldShape to newShape
    With ActiveWindow.Selection.SlideRange(1).TimeLine
        Dim eff As Effect
        For Each eff In .MainSequence
            If eff.Shape.Name = oldshape.Name Then eff.Shape = NewShape
        Next
    End With
End Sub

Private Sub MatchZOrder(ByVal oldshape As Shape, ByVal NewShape As Shape)
    ' Make the Z order of newShape equal to 1 higher than that of oldShape
    NewShape.ZOrder msoBringToFront
    While (NewShape.ZOrderPosition > oldshape.ZOrderPosition + 1)
        NewShape.ZOrder msoSendBackward
    Wend
End Sub

Private Sub MultiPage1_Change()
    ToggleInputMode
End Sub


Private Sub TextBoxFile_Change()
    ButtonLoadFile.Enabled = FileExists(TextBoxFile.Text) And isTex(TextBoxFile.Text)
    ButtonLoadAndGenerate.Enabled = ButtonLoadFile.Enabled
End Sub

Sub ButtonLoadFile_Click()
    MultiPage1.value = 0
    TextWindow1.Text = PrepareLinkFromFile(TextBoxFile.Text)
    ToggleInputMode
End Sub


Private Sub ButtonLoadAndGenerate_Click()
    MultiPage1.value = 0
    TextWindow1.Text = PrepareLinkFromFile(TextBoxFile.Text)
    ToggleInputMode
    ButtonRun_Click
End Sub

Private Sub ToggleInputMode()
    #If Mac Then
        If MultiPage1.value = 0 Then
            TextWindow1.Show
            TextWindow1.SetResizeTarget TextBox1, Me
        Else
            TextWindow1.Hide
        End If

        If MultiPage1.value = 2 Then
            TextWindowTemplateCode.Show
            TextWindowTemplateCode.SetResizeTarget TextBoxTemplateCode, Me
        Else
            TextWindowTemplateCode.Hide
        End If
    #End If

    UserForm_Resize

    Select Case MultiPage1.value
        Case 0 ' Direct input
            TextWindow1.SetFocus
        Case 1 ' Read from file
            TextBoxFile.SetFocus
            ButtonLoadFile.Enabled = FileExists(TextBoxFile.Text) And isTex(TextBoxFile.Text)
            ButtonLoadAndGenerate.Enabled = ButtonLoadFile.Enabled
        Case Else ' Templates
            If TextBoxTemplateName.Text = vbNullString Then
                TextBoxTemplateName.Text = ComboBoxTemplate.Text
            End If
            TextWindowTemplateCode.SetFocus

    End Select


End Sub

Private Function PackArrayToString(vArray As Variant) As String
    Dim strDelimiter As String
    strDelimiter = "|"
    PackArrayToString = Join(vArray, strDelimiter)
End Function

Private Function UnpackStringToArray(Str As String) As Variant
    Dim strDelimiter As String
    strDelimiter = "|"
    UnpackStringToArray = Split(Str, strDelimiter, , vbTextCompare)
End Function

#If Mac Then

#Else
' Mousewheel functions

Private Sub TextBox1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal Y As Single)
    If Not Me Is Nothing Then
        HookListBoxScroll Me, Me.TextBox1
    End If
End Sub

Private Sub TextBoxTemplateCode_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, _
                        ByVal x As Single, ByVal Y As Single)
    If Not Me Is Nothing Then
        HookListBoxScroll Me, Me.TextBoxTemplateCode
    End If
End Sub

' Ctrl+Enter: Generate
Private Sub TextBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn And (Shift And 2) <> 0 Then
        KeyCode = 0
        ButtonRun_Click
    End If
End Sub

#End If

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    #If Mac Then
    #Else
        UnhookListBoxScroll
    #End If
    ' Only when the window was shown (not during batch regeneration)
    If DoneWithActivation Then SaveWindowSettings
End Sub
