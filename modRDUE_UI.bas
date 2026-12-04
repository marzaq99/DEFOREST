Attribute VB_Name = "modRDUE_UI"
Option Explicit

'=====================================================================
' modRDUE_UI : construction dynamique de toute l'interface
' (aucun contrôle n'est posé à la main dans frmRDUE)
'=====================================================================
' Couleurs (format VBA = BGR)
Public Const COL_BG As Long = &HF9F6F4        ' #F4F6F9 fond
Public Const COL_WHITE As Long = &HFFFFFF
Public Const COL_NAVY As Long = &H3A1F0B      ' #0B1F3A bleu nuit
Public Const COL_NAVY2 As Long = &H5A3012     ' #12305A
Public Const COL_ACCENT As Long = &HD96F1E    ' #1E6FD9 bleu
Public Const COL_GREEN As Long = &H5A8E1E     ' #1E8E5A
Public Const COL_ORANGE As Long = &H8AE0&     ' #E08A00
Public Const COL_RED As Long = &H2828C6       ' #C62828
Public Const COL_GRAY As Long = &H76665B      ' #5B6676
Public Const COL_TEXT As Long = &H33241B      ' #1B2433
Public Const COL_BORDER As Long = &HE5DBD5    ' #D5DBE5
Public Const COL_HOVER As Long = &HFBEEE3     ' #E3EEFB
Public Const COL_LIGHT As Long = &HDDC7B8     ' #B8C7DD
Public Const COL_OKTXT As Long = &HA5E07B     ' #7BE0A5
Public Const FONT_NAME As String = "Segoe UI"

Private Const HDR_H As Single = 48
Private Const TAB_H As Single = 28
Private Const STA_H As Single = 22

Public gCtl As Object      ' Dictionary : nom -> contrôle
Public gHov As Object      ' Dictionary : nom -> Array(base, survol, "fore"/"back")

Private mEvt As Collection
Private mOwner As Object
Private mW As Single
Private mPgH As Single

'---------------------------------------------------------------------
' Fabriques de contrôles
'---------------------------------------------------------------------
Private Sub Hook(ByVal ctl As Object, ByVal act As String)
    Dim h As clsCtlEvents
    Set h = New clsCtlEvents
    h.Attach ctl, mOwner, act
    mEvt.Add h
End Sub

Private Function AddFrame(ByVal par As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                          ByVal w As Single, ByVal h As Single) As Object
    Dim f As Object
    Set f = par.Controls.Add("Forms.Frame.1", nm, True)
    With f
        .Left = l: .Top = t: .Width = w: .Height = h
        .Caption = "": .BackColor = COL_BG: .BorderStyle = 0: .SpecialEffect = 0
    End With
    Set gCtl(nm) = f
    Hook f, "bg"
    Set AddFrame = f
End Function

Private Function AddLbl(ByVal par As Object, ByVal nm As String, ByVal txt As String, _
        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
        Optional ByVal fs As Single = 9, Optional ByVal fc As Long = COL_TEXT, Optional ByVal bc As Long = -1, _
        Optional ByVal bold As Boolean = False, Optional ByVal al As Long = 1, Optional ByVal act As String = "") As Object
    Dim X As Object
    Set X = par.Controls.Add("Forms.Label.1", nm, True)
    With X
        .Left = l: .Top = t: .Width = w: .Height = h
        .Caption = txt
        .Font.Name = FONT_NAME: .Font.Size = fs: .Font.bold = bold
        .ForeColor = fc
        If bc = -1 Then
            .BackStyle = 0
        Else
            .BackStyle = 1: .BackColor = bc
        End If
        .TextAlign = al: .WordWrap = True: .AutoSize = False
    End With
    Set gCtl(nm) = X
    If Len(act) > 0 Then Hook X, act
    Set AddLbl = X
End Function

Private Function AddTxt(ByVal par As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
        ByVal w As Single, ByVal h As Single, ByVal fs As Single, ByVal multi As Boolean, ByVal act As String) As Object
    Dim X As Object
    Set X = par.Controls.Add("Forms.TextBox.1", nm, True)
    With X
        .Left = l: .Top = t: .Width = w: .Height = h
        .Font.Name = FONT_NAME: .Font.Size = fs
        .BorderStyle = 1: .SpecialEffect = 0: .BorderColor = COL_BORDER
        .BackColor = COL_WHITE: .ForeColor = COL_TEXT: .AutoSize = False
        If multi Then
            .Multiline = True: .WordWrap = True: .ScrollBars = 2
            .EnterKeyBehavior = True: .Locked = True
        End If
    End With
    Set gCtl(nm) = X
    If Len(act) > 0 Then Hook X, act
    Set AddTxt = X
End Function

Private Function AddCbo(ByVal par As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
        ByVal w As Single, ByVal h As Single, ByVal items As Variant, ByVal act As String) As Object
    Dim X As Object, v As Variant
    Set X = par.Controls.Add("Forms.ComboBox.1", nm, True)
    With X
        .Left = l: .Top = t: .Width = w: .Height = h
        .Font.Name = FONT_NAME: .Font.Size = 9
        .Style = 2: .BorderStyle = 1: .SpecialEffect = 0: .BorderColor = COL_BORDER
        .BackColor = COL_WHITE: .ForeColor = COL_TEXT
        For Each v In items: .AddItem CStr(v): Next v
        .ListIndex = 0
    End With
    Set gCtl(nm) = X
    Hook X, act
    Set AddCbo = X
End Function

Private Function AddChk(ByVal par As Object, ByVal nm As String, ByVal txt As String, ByVal l As Single, _
        ByVal t As Single, ByVal w As Single, ByVal act As String) As Object
    Dim X As Object
    Set X = par.Controls.Add("Forms.CheckBox.1", nm, True)
    With X
        .Left = l: .Top = t: .Width = w: .Height = 20
        .Caption = txt: .Font.Name = FONT_NAME: .Font.Size = 9
        .ForeColor = COL_TEXT: .BackStyle = 0: .WordWrap = False
    End With
    Set gCtl(nm) = X
    Hook X, act
    Set AddChk = X
End Function

Private Function AddBtn(ByVal par As Object, ByVal nm As String, ByVal txt As String, ByVal l As Single, _
        ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal primary As Boolean) As Object
    Dim X As Object
    Set X = par.Controls.Add("Forms.CommandButton.1", nm, True)
    With X
        .Left = l: .Top = t: .Width = w: .Height = h
        .Caption = txt: .Font.Name = FONT_NAME: .Font.Size = 9: .Font.bold = primary
        .TakeFocusOnClick = False
        If primary Then
            .BackColor = COL_ACCENT: .ForeColor = COL_WHITE
            gHov(nm) = Array(COL_ACCENT, COL_NAVY, "back")
        Else
            .BackColor = COL_WHITE: .ForeColor = COL_NAVY
            gHov(nm) = Array(COL_WHITE, COL_HOVER, "back")
        End If
    End With
    Set gCtl(nm) = X
    Hook X, nm
    Set AddBtn = X
End Function

Private Function AddLst(ByVal par As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
        ByVal w As Single, ByVal h As Single, ByVal ncol As Long, ByVal widths As String) As Object
    Dim X As Object
    Set X = par.Controls.Add("Forms.ListBox.1", nm, True)
    With X
        .Left = l: .Top = t: .Width = w: .Height = h
        .Font.Name = FONT_NAME: .Font.Size = 9
        .ColumnCount = ncol: .ColumnWidths = widths
        .BorderStyle = 1: .SpecialEffect = 0: .BorderColor = COL_BORDER
        .BackColor = COL_WHITE: .ForeColor = COL_TEXT: .IntegralHeight = False
    End With
    Set gCtl(nm) = X
    Hook X, nm
    Set AddLst = X
End Function

Private Sub AddHdr(ByVal par As Object, ByVal nm As String, ByVal txt As String, ByVal l As Single, _
                   ByVal t As Single, ByVal w As Single)
    AddLbl par, nm, txt, l, t, w, 14, 8, COL_GRAY, -1, True
End Sub

'---------------------------------------------------------------------
' Point d'entrée
'---------------------------------------------------------------------
Public Sub BuildUI(ByVal frm As Object, ByVal evt As Collection)
    Dim w As Single, h As Single, i As Long, X As Single
    Dim names As Variant, widths As Variant, pg As Object

    Set mEvt = evt: Set mOwner = frm
    Set gCtl = CreateObject("Scripting.Dictionary")
    Set gHov = CreateObject("Scripting.Dictionary")

    w = 860: h = 560
    If Application.Width > 0 Then
        If Application.Width * 0.95 < w Then w = Application.Width * 0.95
        If Application.Height * 0.92 < h Then h = Application.Height * 0.92
    End If
    If w < 800 Then w = 800
    If h < 470 Then h = 470
    With frm
        .Caption = "RDUE | Assistant Douanier"
        .BackColor = COL_BG
        .Width = w: .Height = h
        .StartUpPosition = 1
    End With
    mW = frm.InsideWidth
    mPgH = frm.InsideHeight - HDR_H - TAB_H - STA_H

    ' --- barre supérieure
    AddLbl frm, "hdrBg", "", 0, 0, mW, HDR_H, 9, COL_WHITE, COL_NAVY
    AddLbl frm, "lblApp", "RDUE | Assistant Douanier", 16, 5, 420, 24, 15, COL_WHITE, -1, True
    AddLbl frm, "lblSubApp", "Règlement (UE) 2023/1115 relatif à la déforestation  -  annexe I et codes documentaires douaniers", 16, 30, 600, 14, 8.5, COL_LIGHT
    AddLbl frm, "lblVer", "Version " & RDUE_VERSION, mW - 266, 7, 250, 14, 8.5, COL_LIGHT, -1, False, 3
    AddLbl frm, "lblDb", ChrW(8226) & " Base chargée : " & gNProd & " lignes d'annexe I | " & gNDoc & " codes documentaires", _
           mW - 366, 27, 350, 14, 8.5, COL_OKTXT, -1, False, 3

    ' --- onglets
    AddLbl frm, "tabBg", "", 0, HDR_H, mW, TAB_H, 9, COL_TEXT, COL_WHITE
    AddLbl frm, "tabLine", "", 0, HDR_H + TAB_H - 1, mW, 1, 9, COL_TEXT, COL_BORDER
    names = Array("Recherche", "Codes documentaires", "Favoris", "Comparaison", "Historique", "Aide")
    widths = Array(90, 140, 70, 100, 90, 60)
    X = 16
    For i = 0 To 5
        AddLbl frm, "tab" & i, CStr(names(i)), X, HDR_H + 7, CSng(widths(i)), 18, 10, COL_GRAY, -1, True, 2, "tab" & i
        gHov("tab" & i) = Array(COL_GRAY, COL_ACCENT, "fore")
        X = X + widths(i) + 8
    Next i
    AddLbl frm, "ulTab", "", 16, HDR_H + TAB_H - 3, 90, 3, 9, COL_TEXT, COL_ACCENT

    ' --- barre d'état
    AddLbl frm, "staBg", "", 0, frm.InsideHeight - STA_H, mW, STA_H, 9, COL_WHITE, COL_NAVY2
    AddLbl frm, "lblStatus", "", 14, frm.InsideHeight - STA_H + 5, mW - 28, 14, 8.5, COL_WHITE

    ' --- pages
    For i = 0 To 5
        AddFrame frm, "pg" & i, 0, HDR_H + TAB_H, mW, mPgH
    Next i
    BuildSearchPage gCtl("pg0")
    BuildDocPage gCtl("pg1")
    BuildFavPage gCtl("pg2")
    BuildCmpPage gCtl("pg3")
    BuildHistPage gCtl("pg4")
    BuildHelpPage gCtl("pg5")
End Sub

Private Sub BuildSearchPage(ByVal pg As Object)
    Dim lw As Single, rx As Single, rw As Single, t0 As Single, ah As Single, fm As Variant
    Dim a(0 To 7) As String, k As Long, lh As Single
    t0 = 86: ah = mPgH - t0 - 6
    lw = Int((mW - 48) * 0.46): rx = 16 + lw + 16: rw = mW - rx - 16

    AddTxt pg, "tbSearch", 16, 10, mW - 32, 32, 13, False, "tbSearch"
    AddLbl pg, "lblPH", "Rechercher un code douanier, un produit, une désignation ou une matière première...", _
           24, 16, mW - 48, 20, 11, COL_GRAY, -1, False, 1, "lblPH"

    AddLbl pg, "capFam", "MATIÈRE PREMIÈRE", 16, 46, 150, 11, 7, COL_GRAY, -1, True
    AddLbl pg, "capDate", "DATE D'APPLICATION", 174, 46, 120, 11, 7, COL_GRAY, -1, True
    AddLbl pg, "capSort", "TRI", 302, 46, 110, 11, 7, COL_GRAY, -1, True
    fm = Families()
    a(0) = "Toutes les matières"
    For k = 0 To 6: a(k + 1) = fm(k): Next k
    AddCbo pg, "cbFam", 16, 58, 150, 20, a, "cbFam"
    AddCbo pg, "cbDate", 174, 58, 120, 20, Array("Toutes les dates", D26, D27), "cbDate"
    AddCbo pg, "cbSort", 302, 58, 110, 20, Array("Pertinence", "Code", "Famille", "Date"), "cbSort"
    AddChk pg, "chkEX", "EX uniquement", 424, 58, 100, "chkEX"
    AddChk pg, "chkCond", "Conditions particulières", 530, 58, 150, "chkCond"
    AddBtn pg, "btnReset", "Réinitialiser", mW - 112, 57, 96, 22, False

    ' liste de résultats
    AddHdr pg, "hCode", "CODE", 18, t0, 60
    AddHdr pg, "hFam", "FAMILLE", 84, t0, 80
    AddHdr pg, "hEx", "EX", 170, t0, 24
    AddHdr pg, "hDate", "DATE", 198, t0, 56
    AddHdr pg, "hDes", "DÉSIGNATION (trad. indicative)", 258, t0, lw - 240
    lh = ah - 14 - 26
    AddLst pg, "lstRes", 16, t0 + 14, lw, lh, 6, "66 pt;84 pt;26 pt;58 pt;" & CStr(Int(lw - 66 - 84 - 26 - 58 - 24)) & " pt;0 pt"
    AddLbl pg, "lblCount", "", 16, t0 + ah - 20, lw - 120, 18, 9, COL_GRAY
    AddBtn pg, "btnExport", "Exporter vers Excel", 16 + lw - 112, t0 + ah - 23, 112, 22, False

    ' fiche détaillée
    AddLbl pg, "cardBg", "", rx, t0, rw, ah, 9, COL_TEXT, COL_WHITE
    gCtl("cardBg").BorderStyle = 1: gCtl("cardBg").BorderColor = COL_BORDER
    AddLbl pg, "lblTitle", "", rx + 10, t0 + 6, rw - 20, 20, 13, COL_NAVY, COL_WHITE, True
    AddLbl pg, "lblSub", "", rx + 10, t0 + 28, rw - 20, 24, 9, COL_GRAY, COL_WHITE
    AddLbl pg, "ban1", "", rx + 10, t0 + 54, rw - 20, 30, 8, COL_WHITE, COL_ORANGE
    AddLbl pg, "ban2", "", rx + 10, t0 + 88, rw - 20, 22, 8, COL_WHITE, COL_GRAY
    AddLbl pg, "ban3", "", rx + 10, t0 + 114, rw - 20, 30, 8, COL_WHITE, COL_ORANGE
    AddTxt pg, "tbBody", rx + 10, t0 + 148, rw - 20, ah - 148 - 34, 9, True, ""
    AddBtn pg, "btnFav", "Ajouter aux favoris", rx + 10, t0 + ah - 28, 130, 22, True
    AddBtn pg, "btnCmp", "Comparer", rx + 148, t0 + ah - 28, 80, 22, False
    AddBtn pg, "btnCopy", "Copier", rx + 236, t0 + ah - 28, 70, 22, False
    AddBtn pg, "btnPrint", "Imprimer", rx + 314, t0 + ah - 28, 76, 22, False
End Sub

Private Sub BuildDocPage(ByVal pg As Object)
    Dim lw As Single, rx As Single, rw As Single, t0 As Single, ah As Single
    t0 = 86: ah = mPgH - t0 - 6
    lw = Int((mW - 48) * 0.46): rx = 16 + lw + 16: rw = mW - rx - 16

    AddTxt pg, "tbDoc", 16, 10, mW - 32, 32, 13, False, "tbDoc"
    AddLbl pg, "lblPHDoc", "Rechercher un code documentaire (C716, Y129...) ou un mot-clé (échantillon, réimportation...)", _
           24, 16, mW - 48, 20, 11, COL_GRAY, -1, False, 1, "lblPHDoc"
    AddLbl pg, "capDT", "TYPE", 16, 46, 150, 11, 7, COL_GRAY, -1, True
    AddLbl pg, "capDR", "RÉGIME", 174, 46, 170, 11, 7, COL_GRAY, -1, True
    AddCbo pg, "cbDocType", 16, 58, 150, 20, Array("Tous les types", "Déclaration", "Libératoire"), "cbDocType"
    AddCbo pg, "cbDocReg", 174, 58, 170, 20, Array("Tous les régimes", "Importation", "Exportation", "Réimportation"), "cbDocReg"
    AddBtn pg, "btnDocReset", "Réinitialiser", mW - 112, 57, 96, 22, False

    AddHdr pg, "hdCode", "CODE", 18, t0, 50
    AddHdr pg, "hdType", "TYPE", 70, t0, 80
    AddHdr pg, "hdReg", "RÉGIME", 152, t0, 120
    AddLst pg, "lstDoc", 16, t0 + 14, lw, ah - 14 - 26, 4, "50 pt;84 pt;" & CStr(Int(lw - 134 - 24)) & " pt;0 pt"
    AddLbl pg, "lblDocCount", "", 16, t0 + ah - 20, lw, 18, 9, COL_GRAY

    AddLbl pg, "docCard", "", rx, t0, rw, ah, 9, COL_TEXT, COL_WHITE
    gCtl("docCard").BorderStyle = 1: gCtl("docCard").BorderColor = COL_BORDER
    AddLbl pg, "lblDocTitle", "", rx + 10, t0 + 6, rw - 20, 20, 13, COL_NAVY, COL_WHITE, True
    AddTxt pg, "tbDocBody", rx + 10, t0 + 32, rw - 20, ah - 32 - 36, 9, True, ""
    AddBtn pg, "btnDocCopy", "Copier", rx + 10, t0 + ah - 28, 80, 22, False
End Sub

Private Sub BuildFavPage(ByVal pg As Object)
    AddLbl pg, "lblFavInfo", "Vos favoris sont conservés dans le classeur (feuille masquée). Double-clic sur une ligne pour ouvrir la fiche dans la recherche.", _
           16, 10, mW - 32, 30, 9, COL_GRAY
    AddHdr pg, "hfCode", "CODE", 18, 44, 80
    AddHdr pg, "hfFam", "FAMILLE", 112, 44, 100
    AddHdr pg, "hfDes", "DÉSIGNATION (trad. indicative)", 226, 44, 300
    AddLst pg, "lstFav", 16, 60, mW - 32, mPgH - 60 - 40, 4, "92 pt;112 pt;" & CStr(Int(mW - 32 - 204 - 24)) & " pt;0 pt"
    AddBtn pg, "btnFavOpen", "Ouvrir la fiche", 16, mPgH - 32, 130, 24, True
    AddBtn pg, "btnFavDel", "Retirer", 154, mPgH - 32, 100, 24, False
End Sub

Private Sub BuildCmpPage(ByVal pg As Object)
    Dim cw As Single
    cw = Int((mW - 32 - 130 - 24) / 3)
    AddLbl pg, "lblCmpInfo", "", 16, 10, mW - 32, 30, 9, COL_GRAY
    AddLst pg, "lstCmp", 16, 46, mW - 32, mPgH - 46 - 40, 4, "130 pt;" & cw & " pt;" & cw & " pt;" & cw & " pt"
    AddBtn pg, "btnCmpClear", "Vider la comparaison", 16, mPgH - 32, 150, 24, False
End Sub

Private Sub BuildHistPage(ByVal pg As Object)
    AddLbl pg, "lblHistInfo", "Les 20 dernières recherches. Double-clic sur une ligne pour la relancer avec ses filtres.", 16, 10, mW - 32, 30, 9, COL_GRAY
    AddHdr pg, "hhQ", "RECHERCHE", 18, 44, 200
    AddHdr pg, "hhF", "FILTRES", 240, 44, 200
    AddHdr pg, "hhN", "RÉSULTATS", mW - 110, 44, 80
    AddLst pg, "lstHist", 16, 60, mW - 32, mPgH - 60 - 40, 3, "220 pt;" & CStr(Int(mW - 32 - 220 - 90 - 24)) & " pt;90 pt"
    AddBtn pg, "btnHistClear", "Effacer l'historique", 16, mPgH - 32, 140, 24, False
End Sub

Private Sub BuildHelpPage(ByVal pg As Object)
    AddCbo pg, "cbHelp", 16, 10, 330, 22, Array("Les 7 matières premières", "Code normal et code EX", "Étapes de la diligence raisonnée", "Dates d'application et points à vérifier"), "cbHelp"
    AddTxt pg, "tbHelp", 16, 40, mW - 32, mPgH - 40 - 8, 10, True, ""
End Sub

