Attribute VB_Name = "FontPreview"
Option Explicit

' Draws a font name in its own font, as a picture for the items of the ribbon font galleries
' (like the font list of Office); math fonts also get a small formula sample. Windows only:
' GDI text into a bitmap, wrapped in an IPictureDisp by OleCreatePictureIndirect.
' Fonts that are not installed in Windows (the TeX Live math fonts) are loaded privately,
' for this PowerPoint process only, with AddFontResourceEx.

#If Mac Then
#Else

Private Type PICTDESC_BMP
    cbSize As Long
    picType As Long
    #If VBA7 Then
        hBmp As LongPtr
        hPal As LongPtr
    #Else
        hBmp As Long
        hPal As Long
    #End If
End Type

Private Type GUID_T
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type SIZE_T
    cx As Long
    cy As Long
End Type

Private Type TEXTMETRICW
    tmHeight As Long
    tmAscent As Long
    tmDescent As Long
    tmInternalLeading As Long
    tmExternalLeading As Long
    tmAveCharWidth As Long
    tmMaxCharWidth As Long
    tmWeight As Long
    tmOverhang As Long
    tmDigitizedAspectX As Long
    tmDigitizedAspectY As Long
    tmFirstChar As Integer
    tmLastChar As Integer
    tmDefaultChar As Integer
    tmBreakChar As Integer
    tmItalic As Byte
    tmUnderlined As Byte
    tmStruckOut As Byte
    tmPitchAndFamily As Byte
    tmCharSet As Byte
    Padding(0 To 6) As Byte
End Type

#If VBA7 Then
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As LongPtr) As LongPtr
Private Declare PtrSafe Function CreateDIBSection Lib "gdi32" (ByVal hDC As LongPtr, pbmi As BITMAPINFOHEADER, ByVal iUsage As Long, ppvBits As LongPtr, ByVal hSection As LongPtr, ByVal dwOffset As Long) As LongPtr
Private Declare PtrSafe Function GdiFlush Lib "gdi32" () As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal hObject As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function PatBlt Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal dwRop As Long) As Long
Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, ByVal lpszFace As LongPtr) As LongPtr
Private Declare PtrSafe Function GetTextMetricsW Lib "gdi32" (ByVal hDC As LongPtr, lpMetrics As TEXTMETRICW) As Long
Private Declare PtrSafe Function SetTextColor Lib "gdi32" (ByVal hDC As LongPtr, ByVal crColor As Long) As Long
Private Declare PtrSafe Function SetBkMode Lib "gdi32" (ByVal hDC As LongPtr, ByVal nBkMode As Long) As Long
Private Declare PtrSafe Function TextOutW Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, ByVal nCount As Long) As Long
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" (ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal c As Long, psizl As SIZE_T) As Long
Private Declare PtrSafe Function AddFontResourceExW Lib "gdi32" (ByVal lpszFilename As LongPtr, ByVal fl As Long, ByVal pdv As LongPtr) As Long
Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" (PicDesc As PICTDESC_BMP, RefIID As GUID_T, ByVal fPictureOwnsHandle As Long, IPic As IPicture) As Long
#Else
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateDIBSection Lib "gdi32" (ByVal hDC As Long, pbmi As BITMAPINFOHEADER, ByVal iUsage As Long, ppvBits As Long, ByVal hSection As Long, ByVal dwOffset As Long) As Long
Private Declare Function GdiFlush Lib "gdi32" () As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
Private Declare Function PatBlt Lib "gdi32" (ByVal hDC As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal dwRop As Long) As Long
Private Declare Function CreateFontW Lib "gdi32" (ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, ByVal lpszFace As Long) As Long
Private Declare Function GetTextMetricsW Lib "gdi32" (ByVal hDC As Long, lpMetrics As TEXTMETRICW) As Long
Private Declare Function SetTextColor Lib "gdi32" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function TextOutW Lib "gdi32" (ByVal hDC As Long, ByVal x As Long, ByVal y As Long, ByVal lpString As Long, ByVal nCount As Long) As Long
Private Declare Function GetTextExtentPoint32W Lib "gdi32" (ByVal hDC As Long, ByVal lpString As Long, ByVal c As Long, psizl As SIZE_T) As Long
Private Declare Function AddFontResourceExW Lib "gdi32" (ByVal lpszFilename As Long, ByVal fl As Long, ByVal pdv As Long) As Long
Private Declare Function OleCreatePictureIndirect Lib "oleaut32" (PicDesc As PICTDESC_BMP, RefIID As GUID_T, ByVal fPictureOwnsHandle As Long, IPic As IPicture) As Long
#End If

Private Const LOGPIXELSY As Long = 90
Private Const WHITENESS As Long = &HFF0062
Private Const TRANSPARENT_BK As Long = 1
Private Const DEFAULT_CHARSET As Long = 1
Private Const SYMBOL_CHARSET As Byte = 2
Private Const ANTIALIASED_QUALITY As Long = 4
Private Const FW_NORMAL As Long = 400
Private Const PICTYPE_BITMAP As Long = 1
Private Const FR_PRIVATE As Long = &H10

' Size of a gallery item, in pixels at 96 dpi (must match itemWidth / itemHeight in customUI)
Public Const PREVIEW_ITEM_WIDTH As Long = 300
Public Const PREVIEW_ITEM_HEIGHT As Long = 30
' Width of the items of the math font gallery (name + formula sample)
Public Const PREVIEW_MATH_ITEM_WIDTH As Long = 460
' Em size of the preview text, in pixels at 96 dpi
Private Const PREVIEW_EM As Long = 20
' Font used for names that cannot be shown in their own font (symbol fonts, TeX Live fonts)
Private Const PREVIEW_UI_FONT As String = "Segoe UI"

Private PrivateFonts As Collection

' Makes a font file usable by GDI in this process (once per file). Returns False on failure.
Public Function LoadPrivateFont(ByVal FilePath As String) As Boolean
    If PrivateFonts Is Nothing Then Set PrivateFonts = New Collection
    Dim Key As String, done As Boolean
    Key = LCase$(FilePath)
    On Error Resume Next
    done = PrivateFonts(Key)
    On Error GoTo 0
    If Not done Then
        done = (AddFontResourceExW(StrPtr(FilePath), FR_PRIVATE, 0) > 0)
        If done Then PrivateFonts.Add True, Key
    End If
    LoadPrivateFont = done
End Function

' Formula sample of the math font gallery: integral f(x) dx = alpha + infinity. Only characters
' that every OpenType math font has at text size (no superscript digits: missing from Latin
' Modern / TeX Gyre; no radical: its base glyph hangs below the baseline in TeX fonts)
Public Function MathSampleText() As String
    Dim fi As String, xi As String, al As String
    fi = ChrW(&HD835) & ChrW(&HDC53)  ' U+1D453 MATHEMATICAL ITALIC SMALL F
    xi = ChrW(&HD835) & ChrW(&HDC65)  ' U+1D465 MATHEMATICAL ITALIC SMALL X
    al = ChrW(&HD835) & ChrW(&HDEFC)  ' U+1D6FC MATHEMATICAL ITALIC SMALL ALPHA
    MathSampleText = ChrW(&H222B) & fi & "(" & xi & ")d" & xi & " = " & al & " + " & ChrW(&H221E)
End Function

#If VBA7 Then
Private Function MakeFont(ByVal FaceName As String, ByVal Em As Long) As LongPtr
#Else
Private Function MakeFont(ByVal FaceName As String, ByVal Em As Long) As Long
#End If
    MakeFont = CreateFontW(-Em, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, StrPtr(FaceName))
End Function

' The ribbon uses the alpha channel of 32-bit pictures, which GDI text leaves at 0: turn the
' black-on-white drawing into black with an alpha equal to the ink coverage (transparent
' background, so the hover and selection colors of the menu show through)
#If VBA7 Then
Private Sub InkToAlpha(ByVal pBits As LongPtr, ByVal nPixels As Long)
#Else
Private Sub InkToAlpha(ByVal pBits As Long, ByVal nPixels As Long)
#End If
    Dim px() As Long, i As Long, a As Long
    ReDim px(0 To nPixels - 1)
    CopyMemory VarPtr(px(0)), pBits, nPixels * 4
    For i = 0 To nPixels - 1
        a = 255 - (px(i) And &HFF&)
        If a <= 0 Then
            px(i) = 0
        ElseIf a >= 128 Then
            px(i) = (a - 256) * &H1000000 ' alpha byte with the sign bit, black
        Else
            px(i) = a * &H1000000
        End If
    Next i
    CopyMemory pBits, VarPtr(px(0)), nPixels * 4
End Sub

' Returns a picture of Text drawn in font FaceName (in the UI font when FaceName is empty or a
' symbol font), followed on the right by Sample in the same font when Sample is given, or
' Nothing on failure. ItemWidth: width of the gallery item, in pixels at 96 dpi.
Public Function FontNamePicture(ByVal Text As String, ByVal FaceName As String, _
                                Optional ByVal Sample As String = vbNullString, _
                                Optional ByVal ItemWidth As Long = PREVIEW_ITEM_WIDTH) As IPictureDisp
    #If VBA7 Then
        Dim hScreen As LongPtr, hMem As LongPtr, hBmp As LongPtr, hOldBmp As LongPtr, hFont As LongPtr, hOldFont As LongPtr, pBits As LongPtr
    #Else
        Dim hScreen As Long, hMem As Long, hBmp As Long, hOldBmp As Long, hFont As Long, hOldFont As Long, pBits As Long
    #End If
    Dim dpi As Long, w As Long, h As Long, Em As Long, x As Long, y As Long
    Dim tm As TEXTMETRICW, bih As BITMAPINFOHEADER, sz As SIZE_T, xs As Long

    On Error GoTo Failed
    hScreen = GetDC(0)
    dpi = GetDeviceCaps(hScreen, LOGPIXELSY)
    If dpi <= 0 Then dpi = 96
    w = ItemWidth * dpi \ 96
    h = PREVIEW_ITEM_HEIGHT * dpi \ 96
    Em = PREVIEW_EM * dpi \ 96
    hMem = CreateCompatibleDC(hScreen)
    bih.biSize = LenB(bih)
    bih.biWidth = w
    bih.biHeight = -h ' top-down
    bih.biPlanes = 1
    bih.biBitCount = 32
    hBmp = CreateDIBSection(hScreen, bih, 0, pBits, 0, 0)
    ReleaseDC 0, hScreen
    hScreen = 0
    If hMem = 0 Or hBmp = 0 Or pBits = 0 Then GoTo Failed
    hOldBmp = SelectObject(hMem, hBmp)
    PatBlt hMem, 0, 0, w, h, WHITENESS

    If FaceName = vbNullString Then FaceName = PREVIEW_UI_FONT
    hFont = MakeFont(FaceName, Em)
    hOldFont = SelectObject(hMem, hFont)
    GetTextMetricsW hMem, tm
    If tm.tmCharSet = SYMBOL_CHARSET And FaceName <> PREVIEW_UI_FONT Then
        ' Wingdings & co.: show the name in a readable font, as Office does
        SelectObject hMem, hOldFont
        DeleteObject hFont
        hFont = MakeFont(PREVIEW_UI_FONT, Em)
        hOldFont = SelectObject(hMem, hFont)
        GetTextMetricsW hMem, tm
    End If

    SetBkMode hMem, TRANSPARENT_BK
    SetTextColor hMem, RGB(0, 0, 0)
    ' Put the baseline where the capitals of an average font are centered, whatever the
    ' ascent of the font (math fonts have a very large one)
    y = (h + Em * 7 \ 10) \ 2 - tm.tmAscent
    x = 6 * dpi \ 96
    TextOutW hMem, x, y, StrPtr(Text), Len(Text)
    If Sample <> vbNullString Then
        ' right-aligned, but never over the name
        GetTextExtentPoint32W hMem, StrPtr(Text), Len(Text), sz
        xs = x + sz.cx + 16 * dpi \ 96
        GetTextExtentPoint32W hMem, StrPtr(Sample), Len(Sample), sz
        If w - x - sz.cx > xs Then xs = w - x - sz.cx
        TextOutW hMem, xs, y, StrPtr(Sample), Len(Sample)
    End If

    SelectObject hMem, hOldFont
    DeleteObject hFont
    SelectObject hMem, hOldBmp
    DeleteDC hMem
    hMem = 0
    GdiFlush
    InkToAlpha pBits, w * h

    Dim pd As PICTDESC_BMP, iid As GUID_T, pic As IPicture
    pd.cbSize = LenB(pd)
    pd.picType = PICTYPE_BITMAP
    pd.hBmp = hBmp
    ' IID_IPictureDisp {7BF80981-BF32-101A-8BBB-00AA00300CAB}
    iid.Data1 = &H7BF80981
    iid.Data2 = &HBF32
    iid.Data3 = &H101A
    iid.Data4(0) = &H8B: iid.Data4(1) = &HBB: iid.Data4(2) = &H0: iid.Data4(3) = &HAA
    iid.Data4(4) = &H0: iid.Data4(5) = &H30: iid.Data4(6) = &HC: iid.Data4(7) = &HAB
    If OleCreatePictureIndirect(pd, iid, 1, pic) <> 0 Then GoTo Failed
    hBmp = 0 ' owned by the picture now
    Set FontNamePicture = pic
    Exit Function
Failed:
    If hScreen <> 0 Then ReleaseDC 0, hScreen
    If hMem <> 0 Then DeleteDC hMem
    If hBmp <> 0 Then DeleteObject hBmp
    Set FontNamePicture = Nothing
End Function

#End If
