VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCtlEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=====================================================================
' clsCtlEvents : relais d'événements pour les contrôles créés dynamiquement.
' Aucune logique métier ici : tout est transmis à frmRDUE.HandleEvent.
'=====================================================================
Private WithEvents mLbl As MSForms.Label
Attribute mLbl.VB_VarHelpID = -1
Private WithEvents mTxt As MSForms.TextBox
Attribute mTxt.VB_VarHelpID = -1
Private WithEvents mCbo As MSForms.ComboBox
Attribute mCbo.VB_VarHelpID = -1
Private WithEvents mChk As MSForms.CheckBox
Attribute mChk.VB_VarHelpID = -1
Private WithEvents mBtn As MSForms.CommandButton
Attribute mBtn.VB_VarHelpID = -1
Private WithEvents mLst As MSForms.ListBox
Attribute mLst.VB_VarHelpID = -1
Private WithEvents mFrm As MSForms.Frame
Attribute mFrm.VB_VarHelpID = -1

Private mOwner As Object
Private mAct As String

Public Sub Attach(ByVal ctl As Object, ByVal owner As Object, ByVal action As String)
    Set mOwner = owner
    mAct = action
    Select Case TypeName(ctl)
        Case "Label": Set mLbl = ctl
        Case "TextBox": Set mTxt = ctl
        Case "ComboBox": Set mCbo = ctl
        Case "CheckBox": Set mChk = ctl
        Case "CommandButton": Set mBtn = ctl
        Case "ListBox": Set mLst = ctl
        Case "Frame": Set mFrm = ctl
    End Select
End Sub

' --- Label
Private Sub mLbl_Click()
    mOwner.HandleEvent mAct, "click"
End Sub
Private Sub mLbl_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mOwner.HandleEvent mAct, "hover"
End Sub

' --- TextBox
Private Sub mTxt_Change()
    mOwner.HandleEvent mAct, "change"
End Sub
Private Sub mTxt_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    mOwner.HandleEvent mAct, "exit"
End Sub
Private Sub mTxt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    mOwner.HandleEvent mAct, "keydown", KeyCode.Value
End Sub

' --- ComboBox / CheckBox
Private Sub mCbo_Change()
    mOwner.HandleEvent mAct, "change"
End Sub
Private Sub mChk_Click()
    mOwner.HandleEvent mAct, "click"
End Sub

' --- Bouton
Private Sub mBtn_Click()
    mOwner.HandleEvent mAct, "click"
End Sub
Private Sub mBtn_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mOwner.HandleEvent mAct, "hover"
End Sub

' --- ListBox
Private Sub mLst_Click()
    mOwner.HandleEvent mAct, "click"
End Sub
Private Sub mLst_Change()
    mOwner.HandleEvent mAct, "click"
End Sub
Private Sub mLst_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mOwner.HandleEvent mAct, "dblclick"
End Sub

' --- Frame (fond des pages : sert à retirer l'effet de survol)
Private Sub mFrm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mOwner.HandleEvent mAct, "unhover"
End Sub
