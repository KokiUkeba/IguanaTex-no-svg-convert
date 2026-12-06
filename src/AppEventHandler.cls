VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AppEventHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'@MemberAttribute VB_VarHelpID, -1
Public WithEvents App As Application
Attribute App.VB_VarHelpID = -1

' Sync the displays with their .tex files (project folder) once the presentation is open
Private Sub App_PresentationOpen(ByVal Pres As Presentation)
    QueueOpenSync Pres
End Sub

' PowerPoint is the source of the code: the .tex files get it when the presentation is saved
Private Sub App_PresentationBeforeSave(ByVal Pres As Presentation, Cancel As Boolean)
    ExportOnSave Pres
End Sub

' The size / color boxes of the ribbon show the selected display
Private Sub App_WindowSelectionChange(ByVal Sel As Selection)
    RefreshDisplayControls
End Sub

Private Sub App_WindowBeforeDoubleClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
    If (TryEditLatexEquation()) Then
        Cancel = True
    End If
End Sub
