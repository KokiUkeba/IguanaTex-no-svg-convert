VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} BatchEditForm 
   Caption         =   "Batch edit"
   ClientHeight    =   5880
   ClientLeft      =   50
   ClientTop       =   380
   ClientWidth     =   4910
   OleObjectBlob   =   "BatchEditForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "BatchEditForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    LoadSettings
    Me.Top = Application.Top + 110
    Me.Left = Application.Left + 25
    Me.Height = ButtonRun.Top + ButtonRun.Height + 34
    Me.Width = 256
    ShowAcceleratorTip Me.ButtonRun
    ShowAcceleratorTip Me.ButtonCancel
    LabelRibbonFonts.ControlTipText = "Regenerate with the Main / Japanese / Math fonts currently selected in the IguanaTeX ribbon"

    #If Mac Then
        ResizeUserForm Me
    #End If
End Sub

Private Sub UserForm_Activate()
    #If Mac Then
        MacEnableAccelerators Me
    #End If
End Sub

Private Sub LoadSettings()
    TextBoxTempFolder.Text = GetTempPath()
    textboxSize.Text = GetITSetting("PointSize", "20")
    CheckBoxResetFormat.value = False
    CheckBoxChooseColor.value = CBool(GetITSetting("ChooseColor", False))
    TextBoxChooseColor.Text = GetITSetting("ColorHex", "000000")

    CheckBoxModifyTempFolder.value = False
    CheckBoxModifySize.value = False
    CheckBoxModifyPreserveSize.value = False
    CheckBoxModifyColor.value = False
    CheckBoxModifyFonts.value = False
    CheckBoxModifyResetFormat.value = False
    CheckBoxReplace.value = False
    Apply_CheckBoxModifyTempFolder
    Apply_CheckBoxModifySize
    Apply_CheckBoxModifyPreserveSize
    Apply_CheckBoxModifyColor
    Apply_CheckBoxModifyFonts
    Apply_CheckBoxModifyResetFormat
    Apply_CheckBoxReplace
End Sub

Public Sub ButtonRun_Click()
    BatchEditForm.Hide
    Dim Sel As Selection
    Set Sel = Application.ActiveWindow.Selection

    RegenerateSelectedDisplays Sel

    Unload BatchEditForm
End Sub

Public Sub ButtonCancel_Click()
    Unload BatchEditForm
End Sub


' Enable/Disable Modifications
Private Sub CheckBoxModifyTempFolder_Click()
    Apply_CheckBoxModifyTempFolder
End Sub

Private Sub CheckBoxModifySize_Click()
    Apply_CheckBoxModifySize
End Sub

Private Sub CheckBoxModifyPreserveSize_Click()
    Apply_CheckBoxModifyPreserveSize
End Sub

Private Sub CheckBoxModifyColor_Click()
    Apply_CheckBoxModifyColor
End Sub

Private Sub CheckBoxModifyFonts_Click()
    Apply_CheckBoxModifyFonts
End Sub

Private Sub CheckBoxModifyResetFormat_Click()
    Apply_CheckBoxModifyResetFormat
End Sub

Private Sub CheckBoxReplace_Click()
    Apply_CheckBoxReplace
End Sub

Private Sub CheckBoxChooseColor_Click()
    Apply_CheckBoxModifyColor
End Sub

Private Sub Apply_CheckBoxModifyTempFolder()
    LabelTempFolder.Enabled = CheckBoxModifyTempFolder.value
    TextBoxTempFolder.Enabled = CheckBoxModifyTempFolder.value
End Sub

Private Sub Apply_CheckBoxModifySize()
    LabelSize.Enabled = CheckBoxModifySize.value
    textboxSize.Enabled = CheckBoxModifySize.value
    LabelPTS.Enabled = CheckBoxModifySize.value
End Sub

Private Sub Apply_CheckBoxModifyPreserveSize()
    CheckBoxForcePreserveSize.Enabled = CheckBoxModifyPreserveSize.value
End Sub

Private Sub Apply_CheckBoxModifyColor()
    CheckBoxChooseColor.Enabled = CheckBoxModifyColor.value
    TextBoxChooseColor.Enabled = CheckBoxModifyColor.value And CheckBoxChooseColor.value
End Sub

Private Sub Apply_CheckBoxModifyFonts()
    LabelRibbonFonts.Enabled = CheckBoxModifyFonts.value
End Sub

Private Sub Apply_CheckBoxModifyResetFormat()
    CheckBoxResetFormat.Enabled = CheckBoxModifyResetFormat.value
End Sub

Private Sub Apply_CheckBoxReplace()
    LabelReplace.Enabled = CheckBoxReplace.value
    TextBoxFind.Enabled = CheckBoxReplace.value
    LabelWith.Enabled = CheckBoxReplace.value
    TextBoxReplacement.Enabled = CheckBoxReplace.value
End Sub

Private Sub CheckBoxForcePreserveSize_Click()
    If CheckBoxForcePreserveSize.value = True Then
        CheckBoxModifySize.Enabled = False
        CheckBoxModifySize.value = False
    Else
        CheckBoxModifySize.Enabled = True
    End If
    Apply_CheckBoxModifySize
End Sub
