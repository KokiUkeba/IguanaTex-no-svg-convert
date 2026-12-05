Attribute VB_Name = "Defaults"
Option Explicit

' IguanaTex LuaLaTeX edition
' - Single engine: LuaLaTeX (PDF mode, so that fontspec / luatexja-fontspec / unicode-math work)
' - Single output: Shape. The SVG is produced by
'     lualatex (PDF) -> Ghostscript eps2write -dNoOutputFonts (EPS, glyphs as outlines, tight bbox) -> dvisvgm --eps
'   and inserted as an SVG picture.
'   (dvisvgm cannot read PDF with the Ghostscript >= 10.01 shipped with TeX Live, and LuaTeX-ja has no DVI mode.)

#If Mac Then
Public Const DEFAULT_TEMP_DIR As String = vbNullString
Public Const DEFAULT_TEX_EXE_PATH As String = "/Library/TeX/texbin/"
Public Const DEFAULT_TEX_EXTRA_PATH As String = vbNullString
Public Const DEFAULT_LIBGS As String = "/usr/local/lib/libgs.dylib"
Public Const DEFAULT_GS_COMMAND As String = "/usr/local/bin/gs"
Public Const DEFAULT_EDITOR As String = "open -b 'texstudio'"
Public Const DEFAULT_ADDIN_FOLDER As String = "/Library/Application Support/Microsoft/Office365/User Content.localized/Add-Ins.localized/"
Public Const DEFAULT_LATEXIT_METADATA_COMMAND As String = DEFAULT_ADDIN_FOLDER & "LaTeXiT-metadata-macos"
Public Const NEWLINE As String = vbLf
Public Const PathSep As String = "/"
Public Const WrongPathSep As String = "\"

#Else
Public Const DEFAULT_TEMP_DIR As String = "c:\temp\"
Public Const DEFAULT_TEX_EXE_PATH As String = vbNullString
Public Const DEFAULT_TEX_EXTRA_PATH As String = vbNullString
Public Const DEFAULT_LIBGS As String = vbNullString
' "rungs" is the Ghostscript bundled with TeX Live on Windows (MiKTeX: "mgs")
Public Const DEFAULT_GS_COMMAND As String = "rungs"
Public Const DEFAULT_EDITOR As String = "C:\Program Files (x86)\TeXstudio\texstudio.exe"
Public Const DEFAULT_LATEXIT_METADATA_COMMAND As String = "%USERPROFILE%\Downloads\LaTeXiT-metadata\LaTeXiT-metadata-win.exe"
Public Const NEWLINE As String = vbCrLf
Public Const PathSep As String = "\"
Public Const WrongPathSep As String = "/"

#End If

Public Const IGUANATEX_VERSION As Integer = 163
Public Const IGUANATEX_VERSION_STRING As String = "1.64.0 LuaLaTeX edition"

' Conversion commands. lualatex and dvisvgm are prefixed by the "LaTeX executables prefix"
' from Main Settings; the Ghostscript command is a setting. All options are user settings.
Public Const LUALATEX_COMMAND As String = "lualatex"
Public Const DVISVGM_COMMAND As String = "dvisvgm"
Public Const DEFAULT_LUALATEX_OPTIONS As String = "-shell-escape -interaction=batchmode -halt-on-error"
Public Const DEFAULT_GS_OPTIONS As String = "-q -dSAFER -dNoOutputFonts"
Public Const DEFAULT_DVISVGM_OPTIONS As String = "--no-fonts=1"
Public Const DEFAULT_TIMEOUT As String = "120"

' Values that IguanaTex 1.62 would read from these tags (lualatex, Shape), so that displays
' created with this edition can still be opened with the original add-in.
Public Const LEGACY_LUALATEX_ENGINE_ID As Long = 3
Public Const LEGACY_SHAPE_ID As Long = 1

Public Const DEFAULT_LATEX_CODE As String = "\documentclass{article}" & NEWLINE & "\usepackage{amsmath}" & NEWLINE & "\pagestyle{empty}" & NEWLINE & _
                                            "\begin{document}" & NEWLINE & NEWLINE & NEWLINE & NEWLINE & NEWLINE & "\end{document}"
Public Const DEFAULT_LATEX_CODE_PRE As String = "\documentclass{article}" & NEWLINE & "\usepackage{amsmath}" & NEWLINE & "\pagestyle{empty}" & NEWLINE & _
                                                "\begin{document}" & NEWLINE & NEWLINE
Public Const DEFAULT_LATEX_CODE_POST As String = NEWLINE & NEWLINE & "\end{document}"
