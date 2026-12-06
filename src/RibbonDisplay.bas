Attribute VB_Name = "RibbonDisplay"
' Ribbon controls that replace the settings of the LaTeX window (which keeps only the code):
'   - "Display" group: size and color. When IguanaTeX displays are selected, they show the size
'     and color of the (first) selected display, and a change regenerates the selected displays
'     with it. Otherwise they are the size and color of new displays (registry PointSize,
'     ChooseColor, ColorHex). Refreshed when the selection changes (AppEventHandler).
'   - "From .tex file..." and the "Templates" menu: new display from a file / a saved template;
'     templates are saved from the selected display and deleted from the menu (same registry
'     entries as the former Templates page of the LaTeX window).
Option Explicit

Private Const NS_CUSTOMUI As String = "http://schemas.microsoft.com/office/2006/01/customui"

' --- Selected displays ---------------------------------------------------------------------------

' IguanaTeX displays (tag LATEXADDIN) of the current selection, also those inside selected groups
' (as "Regenerate selection", which regenerates them)
Private Function SelectedDisplays() As Collection
    Dim col As New Collection, Sel As Selection, shp As Shape, gi As Shape
    Set SelectedDisplays = col
    On Error GoTo Done
    If Application.Presentations.count = 0 Then Exit Function
    Set Sel = Application.ActiveWindow.Selection
    If Sel.Type <> ppSelectionShapes Then Exit Function
    If Sel.HasChildShapeRange Then
        For Each shp In Sel.ChildShapeRange
            If shp.Tags.item("LATEXADDIN") <> vbNullString Then col.Add shp
        Next shp
    Else
        For Each shp In Sel.ShapeRange
            If shp.Tags.item("LATEXADDIN") <> vbNullString Then
                col.Add shp
            ElseIf shp.Type = msoGroup Then
                For Each gi In shp.GroupItems
                    If gi.Tags.item("LATEXADDIN") <> vbNullString Then col.Add gi
                Next gi
            End If
        Next shp
    End If
Done:
End Function

Private Function FirstSelectedDisplay() As Shape
    Dim col As Collection
    Set col = SelectedDisplays()
    If col.count > 0 Then Set FirstSelectedDisplay = col(1)
End Function

' Called when the selection changes
Public Sub RefreshDisplayControls()
    InvalidateRibbonControl "lblDisplayTarget"
    InvalidateRibbonControl "ebSize"
    InvalidateRibbonControl "cbColor"
    InvalidateRibbonControl "ebColor"
End Sub

' Regenerates the selected displays with a new size and/or color (as "Regenerate selection")
Private Sub RegenerateSelectionWith(ByVal SetSize As Boolean, ByVal SizeText As String, _
                                    ByVal SetColor As Boolean, ByVal UseColor As Boolean, ByVal Hex6 As String)
    Load BatchEditForm
    With BatchEditForm
        .CheckBoxModifySize.value = SetSize
        If SetSize Then .textboxSize.Text = SizeText
        .CheckBoxModifyColor.value = SetColor
        If SetColor Then
            .CheckBoxChooseColor.value = UseColor
            .TextBoxChooseColor.Text = Hex6
        End If
    End With
    BatchEditForm.ButtonRun_Click
    RefreshDisplayControls
End Sub

' --- Display group -------------------------------------------------------------------------------

Public Sub RibbonDisplay_GetLabel(control As IRibbonControl, ByRef returnedVal)
    Dim n As Long
    n = SelectedDisplays().count
    If n = 0 Then
        returnedVal = "New displays:"
    ElseIf n = 1 Then
        returnedVal = "Selected display:"
    Else
        returnedVal = n & " selected displays:"
    End If
End Sub

Public Sub RibbonSize_GetText(control As IRibbonControl, ByRef returnedVal)
    returnedVal = DisplaySizeText()
End Sub

Public Sub RibbonSize_OnChange(control As IRibbonControl, Text As String)
    SetDisplaySize Text
End Sub

' Size shown in the ribbon: of the selected display, else of new displays
Public Function DisplaySizeText() As String
    Dim shp As Shape
    Set shp = FirstSelectedDisplay()
    If shp Is Nothing Then
        DisplaySizeText = CStr(GetITSetting("PointSize", "20"))
    ElseIf shp.Tags.item("IGUANATEXSIZE") <> vbNullString Then
        DisplaySizeText = CStr(val(NormalizeDecimalNumber(shp.Tags.item("IGUANATEXSIZE"))))
    End If
End Function

Public Sub SetDisplaySize(ByVal Text As String)
    Dim v As Double
    v = val(NormalizeDecimalNumber(Text))
    If v <= 0 Or v > 1000 Then
        MsgBox "The size must be a number of points, e.g. 20.", vbExclamation, "IguanaTeX"
        InvalidateRibbonControl "ebSize"
        Exit Sub
    End If
    If SelectedDisplays().count > 0 Then
        RegenerateSelectionWith True, NormalizeDecimalNumber(Text), False, False, vbNullString
    Else
        SetITSetting "PointSize", REG_DWORD, CLng(v)
        InvalidateRibbonControl "ebSize"
    End If
End Sub

Private Function ColorOn(ByVal shp As Shape) As Boolean
    On Error Resume Next
    If shp Is Nothing Then
        ColorOn = CBool(GetITSetting("ChooseColor", False))
    Else
        ColorOn = CBool(shp.Tags.item("CHOOSECOLOR"))
    End If
End Function

Private Function ColorHexOf(ByVal shp As Shape) As String
    If shp Is Nothing Then
        ColorHexOf = GetITSetting("ColorHex", "000000")
    Else
        ColorHexOf = shp.Tags.item("COLORHEX")
        If ColorHexOf = vbNullString Then ColorHexOf = "000000"
    End If
End Function

Public Sub RibbonColor_GetPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = ColorOn(FirstSelectedDisplay())
End Sub

Public Sub RibbonColor_OnAction(control As IRibbonControl, pressed As Boolean)
    SetDisplayColorOn pressed
End Sub

Public Function DisplayColorOn() As Boolean
    DisplayColorOn = ColorOn(FirstSelectedDisplay())
End Function

Public Function DisplayColorHex() As String
    DisplayColorHex = ColorHexOf(FirstSelectedDisplay())
End Function

Public Sub SetDisplayColorOn(ByVal pressed As Boolean)
    Dim shp As Shape
    Set shp = FirstSelectedDisplay()
    If shp Is Nothing Then
        SetITSetting "ChooseColor", REG_DWORD, BoolToInt(pressed)
        InvalidateRibbonControl "ebColor"
    Else
        Dim Hex6 As String
        Hex6 = ColorHexOf(shp)
        If Not IsValidHexColor(Hex6) Then Hex6 = GetITSetting("ColorHex", "000000")
        RegenerateSelectionWith False, vbNullString, True, pressed, Hex6
    End If
End Sub

Public Sub RibbonColorHex_GetText(control As IRibbonControl, ByRef returnedVal)
    returnedVal = ColorHexOf(FirstSelectedDisplay())
End Sub

Public Sub RibbonColorHex_GetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = ColorOn(FirstSelectedDisplay())
End Sub

Public Sub RibbonColorHex_OnChange(control As IRibbonControl, Text As String)
    SetDisplayColorHex Text
End Sub

Public Sub SetDisplayColorHex(ByVal Text As String)
    Dim Hex6 As String
    Hex6 = UCase$(Trim$(Replace(Text, "#", vbNullString)))
    If Not IsValidHexColor(Hex6) Then
        MsgBox "The color must be given as 6 hexadecimal digits (RRGGBB), e.g. FF0000 for red.", vbExclamation, "IguanaTeX"
        InvalidateRibbonControl "ebColor"
        Exit Sub
    End If
    If SelectedDisplays().count > 0 Then
        RegenerateSelectionWith False, vbNullString, True, True, Hex6
    Else
        SetITSetting "ColorHex", REG_SZ, Hex6
        InvalidateRibbonControl "ebColor"
    End If
End Sub

' --- New display from a file ---------------------------------------------------------------------

' Asks for a .tex file and opens the LaTeX window with its code (the file becomes the default
' file of "Generate from default .tex file")
Public Sub RibbonNewFromFile(control As IRibbonControl)
    Dim f As String
    #If Mac Then
        f = MacChooseFileOfType("tex")
    #Else
        ' Not BrowseFilePath: it returns the initial file when the dialog is cancelled
        Dim fd As FileDialog
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        fd.AllowMultiSelect = False
        fd.InitialFileName = GetITSetting("ReadFromFilePath", vbNullString)
        fd.Filters.Clear
        fd.Filters.Add "Tex Files", "*.tex", 1
        If fd.Show = -1 Then f = fd.SelectedItems(1)
        Set fd = Nothing
    #End If
    If f = vbNullString Then Exit Sub
    If Not FileExists(f) Then Exit Sub
    SetITSetting "ReadFromFilePath", REG_SZ, f
    NewLatexEquationWith vbNullString, -1, f
End Sub

' --- Templates ----------------------------------------------------------------------------------
' Registry: TemplateNameSortedList = names joined by "|", the last one being the free slot
' "New Template"; TemplateSortedList = template IDs in the same order (may hold more IDs than
' names: IDs of deleted templates are kept at the end for reuse); TemplateCode<ID>,
' TemplateCodeSelStart<ID>: code and cursor.

Private Sub LoadTemplateLists(ByRef Names() As String, ByRef Ids() As String)
    Names = Split(GetITSetting("TemplateNameSortedList", "New Template"), "|")
    Ids = Split(GetITSetting("TemplateSortedList", "0"), "|")
    If UBound(Names) < 0 Then Names = Split("New Template", "|")
    If UBound(Ids) < 0 Then Ids = Split("0", "|")
    Do While UBound(Ids) < UBound(Names)
        ReDim Preserve Ids(0 To UBound(Ids) + 1)
        Ids(UBound(Ids)) = CStr(UBound(Ids))
    Loop
End Sub

Private Sub SaveTemplateLists(Names() As String, Ids() As String)
    SetITSetting "TemplateNameSortedList", REG_SZ, Join(Names, "|")
    SetITSetting "TemplateSortedList", REG_SZ, Join(Ids, "|")
End Sub

Private Function XmlAttr(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    XmlAttr = s
End Function

Public Sub RibbonTemplates_GetContent(control As IRibbonControl, ByRef returnedVal)
    returnedVal = TemplatesMenuXml()
End Sub

Public Function TemplatesMenuXml() As String
    Dim Names() As String, Ids() As String, i As Long, x As String, del As String
    LoadTemplateLists Names, Ids
    x = "<menu xmlns=""" & NS_CUSTOMUI & """>"
    If UBound(Names) = 0 Then
        x = x & "<button id=""tplNone"" label=""(no template saved yet)"" enabled=""false"" />"
    Else
        For i = 0 To UBound(Names) - 1 ' the last one is the free slot
            x = x & "<button id=""tplNew" & i & """ tag=""" & i & """ label=""" & XmlAttr(Names(i)) & _
                """ onAction=""RibbonTemplate_New"" />"
            del = del & "<button id=""tplDel" & i & """ tag=""" & i & """ label=""" & XmlAttr(Names(i)) & _
                  """ onAction=""RibbonTemplate_Delete"" />"
        Next i
    End If
    x = x & "<menuSeparator id=""tplSep"" />"
    x = x & "<button id=""tplSave"" label=""Save selected display as template..."" imageMso=""FileSave"" onAction=""RibbonTemplate_Save"" />"
    If del <> vbNullString Then x = x & "<menu id=""tplDelete"" label=""Delete template"" imageMso=""Delete"">" & del & "</menu>"
    x = x & "<menuSeparator id=""tplSep2"" />"
    x = x & "<button id=""tplDefault"" label=""Use selected display as default code"" onAction=""RibbonTemplate_SetDefault"" " & _
            "supertip=""New displays start with the code of the selected display."" />"
    x = x & "<button id=""tplDefaultReset"" label=""Reset default code"" onAction=""RibbonTemplate_ResetDefault"" />"
    x = x & "</menu>"
    TemplatesMenuXml = x
End Function

' New display with the code of a template
Public Sub RibbonTemplate_New(control As IRibbonControl)
    Dim i As Long
    i = val(control.Tag)
    If i < 0 Or i >= TemplateCount() Then Exit Sub
    NewLatexEquationWith TemplateCode(i), TemplateCursor(i), vbNullString
End Sub

' Saved templates (the free "New Template" slot not counted), index from 0
Public Function TemplateCount() As Long
    Dim Names() As String, Ids() As String
    LoadTemplateLists Names, Ids
    TemplateCount = UBound(Names)
End Function

Public Function TemplateName(ByVal i As Long) As String
    Dim Names() As String, Ids() As String
    LoadTemplateLists Names, Ids
    If i >= 0 And i < UBound(Names) Then TemplateName = Names(i)
End Function

Public Function TemplateCode(ByVal i As Long) As String
    Dim Names() As String, Ids() As String
    LoadTemplateLists Names, Ids
    If i >= 0 And i < UBound(Names) Then TemplateCode = GetITSetting("TemplateCode" & Ids(i), vbNullString)
End Function

Private Function TemplateCursor(ByVal i As Long) As Long
    Dim Names() As String, Ids() As String
    LoadTemplateLists Names, Ids
    If i >= 0 And i < UBound(Names) Then TemplateCursor = CLng(val(GetITSetting("TemplateCodeSelStart" & Ids(i), 0)))
End Function

' Saves the code of the selected display as a template (a name already used is replaced)
Public Sub RibbonTemplate_Save(control As IRibbonControl)
    Dim shp As Shape
    Set shp = FirstSelectedDisplay()
    If shp Is Nothing Then
        MsgBox "Select an IguanaTeX display: its code is saved as a template.", vbInformation, "IguanaTeX"
        Exit Sub
    End If
    Dim Name As String
    Name = Trim$(InputBox("Name of the template:", "IguanaTeX - Save template"))
    If Name = vbNullString Then Exit Sub
    SaveTemplate Name, shp.Tags.item("LATEXADDIN"), CLng(val(shp.Tags.item("IGUANATEXCURSOR")))
    InvalidateRibbonControl "dmTemplates"
End Sub

' Saves Code as the template Name; a template of the same name is replaced
Public Sub SaveTemplate(ByVal Name As String, ByVal Code As String, ByVal Cursor As Long)
    Name = Replace(Name, "|", "/")
    Dim Names() As String, Ids() As String, i As Long, k As Long
    LoadTemplateLists Names, Ids
    k = -1
    For i = 0 To UBound(Names) - 1
        If StrComp(Names(i), Name, vbTextCompare) = 0 Then k = i
    Next i
    If k < 0 Then
        ' The free slot gets the template; a new free slot is added
        k = UBound(Names)
        Names(k) = Name
        ReDim Preserve Names(0 To k + 1)
        Names(k + 1) = "New Template"
        If UBound(Ids) < k + 1 Then
            ReDim Preserve Ids(0 To k + 1)
            Ids(k + 1) = CStr(k + 1)
        End If
    End If
    SetITSetting "TemplateCode" & Ids(k), REG_SZ, Code
    SetITSetting "TemplateCodeSelStart" & Ids(k), REG_DWORD, Cursor
    SaveTemplateLists Names, Ids
End Sub

Public Sub RibbonTemplate_Delete(control As IRibbonControl)
    Dim k As Long
    k = val(control.Tag)
    If k < 0 Or k >= TemplateCount() Then Exit Sub
    If MsgBox("Delete the template """ & TemplateName(k) & """?", vbYesNo Or vbQuestion, "IguanaTeX") <> vbYes Then Exit Sub
    DeleteTemplate k
    InvalidateRibbonControl "dmTemplates"
End Sub

Public Sub DeleteTemplate(ByVal k As Long)
    Dim Names() As String, Ids() As String, i As Long, freed As String
    LoadTemplateLists Names, Ids
    If k < 0 Or k >= UBound(Names) Then Exit Sub
    ' Names: remove k; IDs: move the ID of k to the end (kept for reuse, as before)
    freed = Ids(k)
    For i = k To UBound(Names) - 1
        Names(i) = Names(i + 1)
    Next i
    ReDim Preserve Names(0 To UBound(Names) - 1)
    For i = k To UBound(Ids) - 1
        Ids(i) = Ids(i + 1)
    Next i
    Ids(UBound(Ids)) = freed
    SaveTemplateLists Names, Ids
End Sub

' Default code of new displays (registry LatexCode, formerly set with "Make Default")
Public Sub RibbonTemplate_SetDefault(control As IRibbonControl)
    Dim shp As Shape
    Set shp = FirstSelectedDisplay()
    If shp Is Nothing Then
        MsgBox "Select an IguanaTeX display: new displays will start with its code.", vbInformation, "IguanaTeX"
        Exit Sub
    End If
    SetITSetting "LatexCode", REG_SZ, CStr(shp.Tags.item("LATEXADDIN"))
    SetITSetting "LatexCodeCursor", REG_DWORD, CLng(val(shp.Tags.item("IGUANATEXCURSOR")))
End Sub

Public Sub RibbonTemplate_ResetDefault(control As IRibbonControl)
    If MsgBox("New displays will start with the standard code again. Continue?", vbYesNo Or vbQuestion, "IguanaTeX") <> vbYes Then Exit Sub
    SetITSetting "LatexCode", REG_SZ, DEFAULT_LATEX_CODE
    SetITSetting "LatexCodeCursor", REG_DWORD, CLng(Len(DEFAULT_LATEX_CODE_PRE))
End Sub
