Attribute VB_Name = "Utils"
Option Explicit
Option Private Module

Public Const RegPath As String = "Software\IguanaTex" ' Registry path root
Public Const DefaultFilePrefix As String = "IguanaTex_tmp" ' Default prefix for temporary files

Private Const LOGPIXELSX = 88  'Pixels/inch in X
Private Const POINTS_PER_INCH As Long = 72 'A point is defined as 1/72 inches

#If Mac Then
Private Declare PtrSafe Function MacMakeFormResizable _
 Lib "/Library/Application Support/Microsoft/Office365/User Content.localized/Add-Ins.localized/libIguanaTexHelper.dylib" _
(ByVal formPtr As LongPtr, ByVal handler As LongPtr, ByVal c As LongLong, ByVal d As LongLong) As LongLong

' Find an item in a collection by its ObjPtr
Public Function GetItemByPtr(ByRef collection As Variant, ByVal itemPtr As LongPtr) As Variant
    Dim item As Variant
    For Each item In collection
        If ObjPtr(item) = itemPtr Then
            Set GetItemByPtr = item
            Exit Function
        End If
    Next
    Set GetItemByPtr = Nothing
End Function

Private Sub MacDoResize(ByVal formPtr As LongPtr, ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double)
    Dim form As Variant
    Set form = GetItemByPtr(UserForms, formPtr)
    If Not (form Is Nothing) Then
        form.Move Left, Top, Width, Height
        form.Repaint
    End If
End Sub

' caller must ensure that `currentForm` is the current active form
' TODO: Get the current active form programmatically, instead of
Public Sub MakeFormResizable(currentForm As Variant)
    MacMakeFormResizable ObjPtr(currentForm), AddressOf MacDoResize, 0, 0
End Sub
#Else
' Code to make UserForm resizable

'Written: August 02, 2010
'Author:  Leith Ross
'Summary: Makes the UserForm resizable by dragging one of the sides. Place a call
'         to the macro MakeFormResizable in the UserForm's Activate event.
'Source: http://www.mrexcel.com/forum/excel-questions/485489-resize-userform.html

#If VBA7 Then
 Private Declare PtrSafe Function SetLastError _
   Lib "kernel32.dll" _
     (ByVal dwErrCode As Long) _
   As Long
   
 Public Declare PtrSafe Function GetActiveWindow _
   Lib "user32.dll" () As Long

 Private Declare PtrSafe Function GetWindowLong _
   Lib "user32.dll" Alias "GetWindowLongA" _
     (ByVal hWnd As Long, _
      ByVal nIndex As Long) _
   As Long
               
 Private Declare PtrSafe Function SetWindowLong _
   Lib "user32.dll" Alias "SetWindowLongA" _
     (ByVal hWnd As Long, _
      ByVal nIndex As Long, _
      ByVal dwNewLong As Long) _
   As Long
   
 Private Declare PtrSafe Function GetDC Lib "user32" _
    (ByVal hWnd As Long) As Long

 Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" _
    (ByVal hDC As Long, ByVal nIndex As Long) As Long

 Private Declare PtrSafe Function ReleaseDC Lib "user32" _
    (ByVal hWnd As Long, ByVal hDC As Long) As Long


#Else
 Private Declare Function SetLastError _
   Lib "kernel32.dll" _
     (ByVal dwErrCode As Long) _
   As Long
   
 Public Declare Function GetActiveWindow _
   Lib "user32.dll" () As Long

 Private Declare Function GetWindowLong _
   Lib "user32.dll" Alias "GetWindowLongA" _
     (ByVal hwnd As Long, _
      ByVal nIndex As Long) _
   As Long
               
 Private Declare Function SetWindowLong _
   Lib "user32.dll" Alias "SetWindowLongA" _
     (ByVal hwnd As Long, _
      ByVal nIndex As Long, _
      ByVal dwNewLong As Long) _
   As Long

 Private Declare Function GetDC Lib "User32" _
    (ByVal hwnd As Long) As Long

 Private Declare Function GetDeviceCaps Lib "gdi32" _
    (ByVal hDC As Long, ByVal nIndex As Long) As Long

 Private Declare Function ReleaseDC Lib "User32" _
    (ByVal hwnd As Long, ByVal hDC As Long) As Long

   
#End If

Public Sub MakeFormResizable(currentForm As UserForm)

  Dim lStyle As Long
  Dim hWnd As Long
  Dim RetVal As Long
  
  Const WS_THICKFRAME = &H40000
  Const GWL_STYLE As Long = (-16)
  
    hWnd = GetActiveWindow
  
    'Get the basic window style
     lStyle = GetWindowLong(hWnd, GWL_STYLE) Or WS_THICKFRAME
     
    'Set the basic window styles
     RetVal = SetWindowLong(hWnd, GWL_STYLE, lStyle)
    
    'Clear any previous API error codes
     SetLastError 0
    
    'Did the style change?
     If RetVal = 0 Then MsgBox "Unable to make UserForm Resizable."
     
End Sub

' Functions to get the DPI (not currently used as this is not reliable).
' DLLs and global variables declared/defined at the top

'The size of a pixel, in points
Public Function PointsPerPixel() As Double

 Dim hDC As Long
 Dim lDotsPerInch As Long

 hDC = GetDC(0)
 lDotsPerInch = GetDeviceCaps(hDC, LOGPIXELSX)
 PointsPerPixel = POINTS_PER_INCH / lDotsPerInch
 ReleaseDC 0, hDC

End Function

'The size of a pixel, in points
Public Function lDotsPerInch() As Long

 Dim hDC As Long

 hDC = GetDC(0)
 lDotsPerInch = GetDeviceCaps(hDC, LOGPIXELSX)
 ReleaseDC 0, hDC

End Function
#End If

' Path functions
Public Function GetTempPath() As String
    Dim res As String
    res = GetITSetting("Temp Dir", DEFAULT_TEMP_DIR)
    If res = vbNullString Then
        #If Mac Then
            res = MacTempPath()
        #Else
            ' we shouldn't reach this condition on Windows, but just in case
            res = GetITSetting("Abs Temp Dir", DEFAULT_TEMP_DIR)
        #End If
    End If
    res = AddTrailingSlash(res)
    GetTempPath = res
End Function

Public Function GetEditorPath() As String
    Dim res As String
    res = GetITSetting("Editor", DEFAULT_EDITOR)
    GetEditorPath = res
End Function

Public Function IsPathWritable(ByVal TempPath As String) As Boolean
    Dim FilePrefix As String
    FilePrefix = DefaultFilePrefix
    
    Dim Fname As String
    Dim FHdl As Integer
    Fname = TempPath & FilePrefix & ".tmp"
    On Error GoTo TempFolderNotWritable
    FHdl = FreeFile()
    Open Fname For Output Access Write As FHdl
    Print #FHdl, "TESTWRITE"
    Close FHdl
    IsPathWritable = True
    Kill Fname
    
    On Error GoTo 0
    
    Exit Function

TempFolderNotWritable:
    IsPathWritable = False
    MsgBox "The temporary folder " & TempPath & " appears not to be writable." & vbCrLf & _
            "If you're trying to use a relative path, you need to have saved your presentation once."
End Function

Public Function CleanPath(TempPath As String) As String
    If Right$(TempPath, 1) <> PathSep Then
        TempPath = TempPath & PathSep
    End If
    If Left$(TempPath, 1) = "." Then
        Dim sPath As String
        sPath = ActivePresentation.path
        If Len(sPath) > 0 Then
            If Right$(sPath, 1) <> PathSep Then
                sPath = sPath & PathSep
            End If
            TempPath = sPath & TempPath
        Else
            TempPath = PathSep ' This will raise an error in IsPathWritable
        End If
    End If
    CleanPath = TempPath
End Function

Public Function GetExtension(ByVal FileName As String) As String
    GetExtension = LCase$(Right$(FileName, Len(FileName) - InStrRev(FileName, ".")))
End Function

Public Function isTex(file As String) As Boolean
    isTex = GetExtension(file) = "tex"
End Function

Public Function GetFolderFromPath(strFullPath As String) As String
    GetFolderFromPath = Left(strFullPath, InStrRev(strFullPath, PathSep))
End Function

Public Function GetFileFromPath(strFullPath As String) As String
    Dim Ext As String
    Ext = GetExtension(strFullPath)
    Dim TempFileName As String
    TempFileName = Right(strFullPath, Len(strFullPath) - InStrRev(strFullPath, PathSep))
    If InStrRev(TempFileName, ".") > 0 Then
        GetFileFromPath = Left(TempFileName, InStrRev(TempFileName, ".") - 1)
    Else
        GetFileFromPath = TempFileName
    End If
End Function

Public Function BrowseFilePath(Optional ByVal InitialName As String = vbNullString, _
                        Optional ByVal NameFilterDesc As String = vbNullString, _
                        Optional ByVal NameFilterExt As String = vbNullString, _
                        Optional ByVal ButtonNameStr As String = vbNullString) As String
    #If Mac Then
        BrowseFilePath = AppleScriptTask("IguanaTex.scpt", "MacChooseFile", InitialName)
        
    #Else
        Dim fd As FileDialog
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        
        Dim vrtSelectedItem As Variant
        fd.AllowMultiSelect = False
        fd.InitialFileName = InitialName
        fd.Filters.Clear
        If NameFilterExt <> vbNullString Then fd.Filters.Add NameFilterDesc, NameFilterExt, 1
        If ButtonNameStr <> vbNullString Then fd.ButtonName = ButtonNameStr
        
        BrowseFilePath = vbNullString
        If fd.Show = -1 Then
            For Each vrtSelectedItem In fd.SelectedItems
                BrowseFilePath = vrtSelectedItem
            Next vrtSelectedItem
        End If
    
        If BrowseFilePath = vbNullString Then
            BrowseFilePath = InitialName
        End If
    
        Set fd = Nothing
    #End If
End Function

Public Function BrowseFolderPath(Optional ByVal InitialName As String = vbNullString) As String
    #If Mac Then
        BrowseFolderPath = AppleScriptTask("IguanaTex.scpt", "MacChooseFolder", InitialName)
        
    #Else
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    
    Dim vrtSelectedItem As Variant
    fd.AllowMultiSelect = False
    fd.InitialFileName = InitialName
    fd.Title = "Select Folder:"
    
    BrowseFolderPath = vbNullString
    If fd.Show = -1 Then
        For Each vrtSelectedItem In fd.SelectedItems
            BrowseFolderPath = vrtSelectedItem
        Next vrtSelectedItem
    End If

    If BrowseFolderPath = vbNullString Then
        BrowseFolderPath = InitialName
    End If
    
    Set fd = Nothing
    #End If
End Function

Public Sub OpenURL(ByVal Link As String)
    Dim lSuccess As Long
    #If Mac Then
        lSuccess = CLng(AppleScriptTask("IguanaTex.scpt", "MacExecute", "open " & ShellEscape(Link)))
    #Else
        lSuccess = ShellExecute(0, "Open", Link)
    #End If
    If (lSuccess = 0) Then
        MsgBox "Cannot open " & Link
    End If
End Sub

Public Function ReadAll(FileName As String) As String
    If FileExists(FileName) Then
        #If Mac Then
            ReadAll = Utf8ToString(ReadAllBytes(FileName))
        #Else
            Dim objStream As Object
            Set objStream = CreateObject("ADODB.Stream")
            objStream.Charset = "utf-8"
            objStream.Open
            objStream.LoadFromFile (FileName)
            ReadAll = objStream.ReadText()
        #End If
    Else
        ReadAll = vbNullString
    End If
End Function

Public Function ReadTextFile(ByVal FileName As String) As String
    ' non UTF8 version, no longer used, only for Windows
    Const ForReading As Long = 1
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If FileExists(FileName) Then
        Dim TextFile As Object
        Set TextFile = fs.OpenTextFile(FileName, ForReading)
        ReadTextFile = TextFile.ReadAll
        TextFile.Close
    Else
        ReadTextFile = vbNullString
    End If
    Set fs = Nothing
End Function


Public Sub WriteToFile(ByVal TempPath As String, ByVal FilePrefix As String, ByVal FileExtension As String, ByVal InputText As String)
    #If Mac Then
        Dim fs As New MacFileSystemObject
    
        ' always use utf-8
    
        Dim fnum As Integer
    
        ' clear file content
        fnum = FreeFile()
        Open TempPath + FilePrefix + FileExtension For Output Access Write As fnum
        Close #fnum
    
        ' write data
        Dim data() As Byte
        data = StringToUtf8(InputText)
    
        fnum = FreeFile()
        Open TempPath + FilePrefix + FileExtension For Binary Access Write As fnum
        Put #fnum, , data
        Close #fnum
    
        Set fs = Nothing
    #Else
        Dim fs As New FileSystemObject
        Dim BinaryStream As Object
        Set BinaryStream = CreateObject("ADODB.stream")
        BinaryStream.Type = 1
        BinaryStream.Open
        Dim adodbStream  As Object
        Set adodbStream = CreateObject("ADODB.Stream")
        With adodbStream
            .Type = 2 'Stream type
            .Charset = "utf-8"
            .Open
            .WriteText InputText
            '.SaveToFile TempPath & FilePrefix & ".tex", 2 'Save binary data To disk; problem: this includes a BOM
            ' Workaround to avoid BOM in file:
            .Position = 3 'skip BOM
            .CopyTo BinaryStream
            .Flush
            .Close
        End With
        BinaryStream.SaveToFile TempPath & FilePrefix & FileExtension, 2 'Save binary data To disk
        BinaryStream.Flush
        BinaryStream.Close
        
        Set fs = Nothing
    #End If
    
End Sub

Public Function FileExists(ByVal pathname As String) As Boolean
    #If Mac Then
        Dim fs As New MacFileSystemObject
    #Else
        Dim fs As New FileSystemObject
    #End If
    FileExists = fs.FileExists(pathname)
    Set fs = Nothing
End Function


' Functions to clean strings
Public Function RemoveQuotes(Str As String) As String
    If Left$(Str, 1) = """" Then Str = Mid$(Str, 2, Len(Str) - 1)
    If Right$(Str, 1) = """" Then Str = Left$(Str, Len(Str) - 1)
    RemoveQuotes = Str
End Function

Public Function AddTrailingSlash(Str As String) As String
    If Str <> vbNullString And Right$(Str, 1) <> PathSep Then Str = Str & PathSep
    AddTrailingSlash = Str
End Function

Public Function FixTrailingSlash(Str As String) As String
    If Str <> vbNullString And Right$(Str, 1) = WrongPathSep Then Str = Left$(Str, Len(Str) - 1) & PathSep
    FixTrailingSlash = Str
End Function

Public Function IsInArray(ByVal arr As Variant, ByVal valueToCheck As String) As Boolean
    IsInArray = False
    Dim n As Variant
    For Each n In arr
        If n = valueToCheck Then
            IsInArray = True
            Exit For
        End If
    Next

End Function

' Sanitize booleans to get consistent representation
Public Function BoolToInt(ByVal val As Boolean) As Long
    If val Then
        BoolToInt = 1&
    Else
        BoolToInt = 0&
    End If
End Function

' Wrapper for settings retrieval/storing
Public Function GetITSetting(ByVal Valuename As String, ByVal DefaultValue As Variant) As Variant
    GetITSetting = GetRegistryValue(HKEY_CURRENT_USER, RegPath, Valuename, DefaultValue)
End Function

Public Sub SetITSetting(ByRef Valuename As String, Valuetype As Long, value As Variant)
    SetRegistryValue HKEY_CURRENT_USER, RegPath, Valuename, Valuetype, value
End Sub

' Command line of one conversion step: "<prefix><exe>" <options>
Public Function ConversionCommand(ByVal ExeName As String, ByVal Options As String) As String
    Dim TeXExePath As String
    TeXExePath = GetITSetting("TeXExePath", DEFAULT_TEX_EXE_PATH)
    Options = Trim$(Options)
    If Options <> vbNullString Then Options = " " & Options
    ConversionCommand = ShellEscape(TeXExePath & ExeName) & Options
End Function

Public Function GetLuaLaTeXOptions() As String
    GetLuaLaTeXOptions = CStr(GetITSetting("LuaLaTeXOptions", DEFAULT_LUALATEX_OPTIONS))
End Function

Public Function GetGhostscriptCommand() As String
    GetGhostscriptCommand = Trim$(RemoveQuotes(CStr(GetITSetting("GhostscriptCommand", DEFAULT_GS_COMMAND))))
    If GetGhostscriptCommand = vbNullString Then GetGhostscriptCommand = DEFAULT_GS_COMMAND
End Function

Public Function GetGhostscriptOptions() As String
    GetGhostscriptOptions = CStr(GetITSetting("GhostscriptOptions", DEFAULT_GS_OPTIONS))
End Function

Public Function GetDvisvgmOptions() As String
    GetDvisvgmOptions = CStr(GetITSetting("DvisvgmOptions", DEFAULT_DVISVGM_OPTIONS))
End Function

' Ghostscript command line: a bare name (e.g. "rungs", "gs") gets the TeX prefix, a path is used as is
Public Function GhostscriptCommandLine() As String
    Dim gs As String
    gs = GetGhostscriptCommand()
    If InStr(gs, "\") > 0 Or InStr(gs, "/") > 0 Then
        Dim Options As String
        Options = Trim$(GetGhostscriptOptions())
        If Options <> vbNullString Then Options = " " & Options
        GhostscriptCommandLine = ShellEscape(gs) & Options
    Else
        GhostscriptCommandLine = ConversionCommand(gs, GetGhostscriptOptions())
    End If
End Function

Public Function GetTimeOutSeconds() As String
    GetTimeOutSeconds = CStr(GetITSetting("TimeOutTime", DEFAULT_TIMEOUT))
End Function


' Shape functions

' Add picture as shape taking care of not inserting it in empty placeholder
Public Function AddDisplayShape(ByVal path As String, ByVal posX As Single, ByVal posY As Single) As Shape
' from http://www.vbaexpress.com/forum/showthread.php?47687-Addpicture-adds-the-picture-to-a-placeholder-rather-as-a-new-shape
' modified based on http://www.vbaexpress.com/forum/showthread.php?37561-Delete-empty-placeholders
    Dim oshp As Shape
    Dim osld As Slide
    On Error Resume Next
    Set osld = ActiveWindow.Selection.SlideRange(1)
    If Err <> 0 Then Exit Function
    On Error GoTo 0
    For Each oshp In osld.Shapes
        If oshp.Type = msoPlaceholder Then
            If oshp.PlaceholderFormat.ContainedType = msoAutoShape Then
                If oshp.HasTextFrame Then
                    If Not oshp.TextFrame.HasText Then oshp.TextFrame.TextRange = "DUMMY"
                End If
            End If
        End If
    Next oshp
    Set AddDisplayShape = osld.Shapes.AddPicture(path, msoFalse, msoTrue, posX, posY, -1, -1)
    For Each oshp In osld.Shapes
        If oshp.Type = msoPlaceholder Then
            If oshp.PlaceholderFormat.ContainedType = msoAutoShape Then
                If oshp.HasTextFrame Then
                    If oshp.TextFrame.TextRange = "DUMMY" Then oshp.TextFrame.DeleteText
                End If
            End If
        End If
    Next oshp
End Function

' Scale an inserted SVG picture and place it. The SVG is intentionally NOT converted to a native
' PowerPoint shape ("Convert to Shape" / SVGEdit), which fails on several PowerPoint versions.
Public Function ScaleSVGDisplay(inSh As Shape, ByVal ScalingX As Single, ByVal ScalingY As Single, _
                           Optional ByVal posX As Single = -1, Optional ByVal posY As Single = -1) As Shape
    With inSh
        .ScaleHeight 1#, msoTrue
        .ScaleWidth 1#, msoTrue
        .LockAspectRatio = msoFalse
        .ScaleHeight ScalingY, msoTrue
        .ScaleWidth ScalingX, msoTrue
        .LockAspectRatio = msoTrue
    End With

    inSh.LockAspectRatio = msoTrue
    If posX <> -1 Then inSh.Left = posX
    If posY <> -1 Then inSh.Top = posY

    inSh.Select
    Set ScaleSVGDisplay = inSh
End Function

' Rules (fraction bars, \sqrt / \overline bars, \rule, table and box lines) come out of
' Ghostscript eps2write + dvisvgm as stroked straight lines, e.g.
'   <path d='M216.098 40.2109H221.078' stroke='#000' fill='none' stroke-width='.398'/>
' while everything else is filled. PowerPoint does not draw such thin strokes on screen, so
' they are replaced by the filled rectangle they cover (butt caps: no extension at the ends).
' Only this exact form (horizontal "H" or vertical "V" segment, no other attribute) is changed.
Public Sub ConvertSvgStrokesToFills(ByVal SvgPath As String)
    Dim Svg As String, NewSvg As String, p As Long
    Svg = ReadAll(SvgPath)
    If Svg = vbNullString Then Exit Sub
    NewSvg = SvgStrokesToFills(Svg)
    If NewSvg = Svg Then Exit Sub
    p = InStrRev(SvgPath, ".")
    WriteToFile vbNullString, Left$(SvgPath, p - 1), Mid$(SvgPath, p), NewSvg
End Sub

Public Function SvgStrokesToFills(ByVal Svg As String) As String
    ' Only elements with a stroke attribute are looked at (glyph outlines are many and filled)
    Dim Result As String, Pos As Long, StrokePos As Long, StartPos As Long, EndPos As Long
    Dim Element As String
    Pos = 1
    StrokePos = 1
    Do
        StrokePos = InStr(StrokePos, Svg, " stroke=")
        If StrokePos = 0 Then Exit Do
        StartPos = InStrRev(Svg, "<", StrokePos)
        EndPos = InStr(StrokePos, Svg, ">")
        If StartPos < Pos Or EndPos = 0 Then Exit Do
        StrokePos = EndPos
        Element = Mid$(Svg, StartPos, EndPos + 1 - StartPos)
        If Left$(Element, 6) = "<path " And Right$(Element, 2) = "/>" Then
            Result = Result & Mid$(Svg, Pos, StartPos - Pos) & StrokedLineToRect(Element)
            Pos = EndPos + 1
        End If
    Loop
    SvgStrokesToFills = Result & Mid$(Svg, Pos)
End Function

' Value of attribute Name in a single SVG element (quoted with ' or "), Found = False if absent
Private Function SvgAttribute(ByVal Element As String, ByVal Name As String, ByRef Found As Boolean) As String
    Dim q As Variant, p As Long, e As Long
    Found = False
    For Each q In Array("'", """")
        p = InStr(Element, " " & Name & "=" & q)
        If p > 0 Then
            p = p + Len(Name) + 3
            e = InStr(p, Element, q)
            If e = 0 Then Exit Function
            SvgAttribute = Mid$(Element, p, e - p)
            Found = True
            Exit Function
        End If
    Next q
End Function

' Reads a number (dvisvgm style: "-12.5", ".398", no exponent) at Pos after optional spaces/commas
Private Function SvgReadNumber(ByVal s As String, ByRef Pos As Long, ByRef Value As Double) As Boolean
    Dim Start As Long, ch As String, Digits As Long, Dot As Boolean
    Do While Pos <= Len(s)
        ch = Mid$(s, Pos, 1)
        If ch <> " " And ch <> "," Then Exit Do
        Pos = Pos + 1
    Loop
    Start = Pos
    If Pos <= Len(s) Then
        If Mid$(s, Pos, 1) = "-" Or Mid$(s, Pos, 1) = "+" Then Pos = Pos + 1
    End If
    Do While Pos <= Len(s)
        ch = Mid$(s, Pos, 1)
        If ch >= "0" And ch <= "9" Then
            Digits = Digits + 1
        ElseIf ch = "." And Not Dot Then
            Dot = True
        Else
            Exit Do
        End If
        Pos = Pos + 1
    Loop
    If Digits = 0 Then Exit Function
    Value = Val(Mid$(s, Start, Pos - Start))
    SvgReadNumber = True
End Function

Private Function SvgNum(ByVal x As Double) As String
    SvgNum = Trim$(Str$(Round(x, 5)))
End Function

' Returns the element unchanged unless it is a stroked horizontal/vertical line of the form above
Private Function StrokedLineToRect(ByVal Element As String) As String
    Dim d As String, Stroke As String, Fill As String, WidthStr As String
    Dim HasD As Boolean, HasStroke As Boolean, HasFill As Boolean, HasWidth As Boolean
    Dim x1 As Double, y1 As Double, v As Double, w As Double, Pos As Long, Cmd As String
    Dim AttrCount As Long

    StrokedLineToRect = Element
    d = SvgAttribute(Element, "d", HasD)
    Stroke = SvgAttribute(Element, "stroke", HasStroke)
    Fill = SvgAttribute(Element, "fill", HasFill)
    WidthStr = SvgAttribute(Element, "stroke-width", HasWidth)
    If Not (HasD And HasStroke And HasFill) Then Exit Function
    If Fill <> "none" Or Stroke = "none" Or Stroke = vbNullString Then Exit Function
    ' no other attribute (linecap, dash, transform, opacity...)
    AttrCount = 3
    If HasWidth Then AttrCount = 4
    If Len(Element) - Len(Replace(Element, "=", vbNullString)) <> AttrCount Then Exit Function

    w = 1#
    If HasWidth Then
        Pos = 1
        If Not SvgReadNumber(WidthStr, Pos, w) Then Exit Function
        If Pos <= Len(WidthStr) Or w <= 0 Then Exit Function
    End If

    d = Trim$(d)
    If Left$(d, 1) <> "M" Then Exit Function
    Pos = 2
    If Not SvgReadNumber(d, Pos, x1) Then Exit Function
    If Not SvgReadNumber(d, Pos, y1) Then Exit Function
    Do While Mid$(d, Pos, 1) = " "
        Pos = Pos + 1
    Loop
    Cmd = Mid$(d, Pos, 1)
    If Cmd <> "H" And Cmd <> "V" Then Exit Function
    Pos = Pos + 1
    If Not SvgReadNumber(d, Pos, v) Then Exit Function
    If Pos <= Len(d) Then Exit Function

    If Cmd = "H" Then
        d = "M" & SvgNum(x1) & " " & SvgNum(y1 - w / 2) & "H" & SvgNum(v) & "V" & SvgNum(y1 + w / 2) & "H" & SvgNum(x1) & "Z"
    Else
        d = "M" & SvgNum(x1 - w / 2) & " " & SvgNum(y1) & "V" & SvgNum(v) & "H" & SvgNum(x1 + w / 2) & "V" & SvgNum(y1) & "Z"
    End If
    StrokedLineToRect = "<path d='" & d & "' fill='" & Stroke & "'/>"
End Function

Public Function ArrayLength(arr As Variant) As Long
    On Error GoTo handler
    ArrayLength = UBound(arr) + 1
    Exit Function
handler:
    ArrayLength = 0
End Function


Public Function ShellEscape(Str As String) As String
    #If Mac Then
        ShellEscape = "'" & Replace(Replace(Str, "\", "\\"), "'", "'\''") & "'"
    #Else
        If Left$(Str, 4) = "wsl " Then
            ShellEscape = Str
        Else
            ShellEscape = """" & Str & """"
        End If
    #End If
End Function

Sub ShowError(ErrorMessage As String, LastCommand As String, _
              Optional FormTitle As String = "Error while running process", _
              Optional CommandPrompt As String = "Last command:", _
              Optional CloseButtonCaption As String = "Close")
    Dim myForm As ErrorForm
    Set myForm = New ErrorForm
    myForm.Caption = FormTitle
    myForm.LabelLastCommandPrompt.Caption = CommandPrompt
    myForm.LabelError.Caption = ErrorMessage
    myForm.LabelCommand.Caption = LastCommand
    myForm.CloseErrorButton.Caption = CloseButtonCaption
    myForm.Show
    Unload myForm
    Set myForm = Nothing
End Sub

Public Sub ShowAcceleratorTip(ThisButton As Object)
    On Error Resume Next
    #If Mac Then
        ThisButton.ControlTipText = "Use Control+Command+" & LCase(ThisButton.Accelerator) & " as shortcut"
    #Else
        ThisButton.ControlTipText = "Use Alt+" & LCase(ThisButton.Accelerator) & " as shortcut"
    #End If
    On Error GoTo 0
End Sub

Public Function NormalizeDecimalNumber(inputString As String) As String
    Dim cleanedString As String
    Dim decimalSeparator As String
    Dim thousandsSeparator As String
    
    cleanedString = inputString

    ' Determine separators based on content
    If InStr(inputString, ",") > 0 And InStr(inputString, ".") > 0 Then
        ' Ambiguous: Choose the last separator as decimal
        If InStrRev(inputString, ",") > InStrRev(inputString, ".") Then
            decimalSeparator = ","
            thousandsSeparator = "."
        Else
            decimalSeparator = "."
            thousandsSeparator = ","
        End If
        ' Remove thousands separator
        cleanedString = Replace(cleanedString, thousandsSeparator, "")
    ElseIf InStr(inputString, ",") > 0 Then
        decimalSeparator = ","
    Else
        ' No separators, no conversion needed
        NormalizeDecimalNumber = inputString
        Exit Function
    End If

    ' Replace decimal separator with "."
    NormalizeDecimalNumber = Replace(cleanedString, decimalSeparator, ".")

End Function

