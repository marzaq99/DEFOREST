Attribute VB_Name = "modRDUE_Main"
Option Explicit

' Lance l'application
Public Sub RDUE_Ouvrir()
    If Not LoadData() Then Exit Sub
    frmRDUE.Show vbModeless
End Sub

' Reconstruit la base d'origine (efface les lignes ajoutées à la main)
Public Sub RDUE_ReconstruireBase()
    If MsgBox("Reconstruire la base RDUE d'origine ?" & vbCrLf & _
              "Les lignes ajoutées manuellement seront perdues.", vbYesNo + vbExclamation, "RDUE") <> vbYes Then Exit Sub
    Seed_Create
    If LoadData() Then
        MsgBox "Base reconstruite : " & gNProd & " lignes d'annexe I, " & gNDoc & " codes documentaires.", vbInformation, "RDUE"
    End If
End Sub

' Pour ajouter un code : afficher la feuille, ajouter une ligne en bas du tableau, la remasquer
Public Sub RDUE_AfficherBase()
    ThisWorkbook.Worksheets(SHEET_DB).Visible = xlSheetVisible
End Sub

Public Sub RDUE_MasquerBase()
    ThisWorkbook.Worksheets(SHEET_DB).Visible = xlSheetVeryHidden
End Sub

