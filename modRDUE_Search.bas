Attribute VB_Name = "modRDUE_Search"
Option Explicit

'=====================================================================
' modRDUE_Search : normalisation, moteur de recherche, textes de fiche
'=====================================================================
Private Const STOPW As String = "|le|la|les|de|du|des|en|et|un|une|au|aux|pour|sur|dans|ou|"
Public Const BAN_EX As String = "ATTENTION : code EX – vérifier la composition et les caractéristiques du produit avant de conclure à son assujettissement au RDUE."

Public Function Families() As Variant
    Families = Array("Bovins", "Cacao", "Café", "Huile de palme", "Caoutchouc", "Soja", "Bois")
End Function

'---------------------------------------------------------------------
' Normalisation : minuscules, sans accents, lettres/chiffres séparés par un espace
'---------------------------------------------------------------------
Public Function RemoveAccents(ByVal s As String) As String
    Dim i As Long, C As Long, r As String, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        C = AscW(ch)
        Select Case C
            Case 224 To 229: ch = "a"
            Case 231: ch = "c"
            Case 232 To 235: ch = "e"
            Case 236 To 239: ch = "i"
            Case 241: ch = "n"
            Case 242 To 246: ch = "o"
            Case 249 To 252: ch = "u"
            Case 253, 255: ch = "y"
            Case 339: ch = "oe"
        End Select
        r = r & ch
    Next i
    RemoveAccents = r
End Function

Public Function Norm(ByVal s As String) As String
    Dim i As Long, ch As String, r As String, lastSp As Boolean
    s = RemoveAccents(LCase$(s))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            r = r & ch: lastSp = False
        ElseIf Not lastSp Then
            r = r & " ": lastSp = True
        End If
    Next i
    Norm = Trim$(r)
End Function

Public Function DigitsOnly(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then r = r & ch
    Next i
    DigitsOnly = r
End Function

Private Function IsNumTok(ByVal s As String) As Boolean
    IsNumTok = (Len(s) > 0) And Not (s Like "*[!0-9]*")
End Function

Private Function PadKey(ByVal i As Long) As String
    PadKey = Left$(gProd(i, P_KEY) & "0000000000", 10)
End Function

Public Function HasCond(ByVal i As Long) As Boolean
    HasCond = (Len(gProd(i, P_EXCL)) > 0) Or (gProd(i, P_DATE) = D27)
End Function

Private Function CodeScore(ByVal k As String, ByVal q As String) As Long
    If Len(q) = 0 Then Exit Function
    If k = q Then
        CodeScore = 100
    ElseIf Left$(k, Len(q)) = q Then
        CodeScore = 80
    ElseIf Len(q) > Len(k) And Left$(q, Len(k)) = k Then
        CodeScore = 70       ' code saisi plus précis que la ligne d'annexe (ex. NC 8 chiffres)
    ElseIf InStr(k, q) > 0 Then
        CodeScore = 50
    End If
End Function

Private Function SynHit(ByVal t As String, ByVal txt As String) As Boolean
    Dim cand As Variant, w As Variant
    For Each cand In Array(t, Left$(t, Len(t) - 1))
        If gSyn.Exists(CStr(cand)) Then
            For Each w In Split(gSyn(CStr(cand)), " ")
                If Len(CStr(w)) > 0 Then
                    If InStr(txt, CStr(w)) > 0 Then SynHit = True: Exit Function
                End If
            Next w
        End If
    Next cand
End Function

Private Function TokenScore(ByVal t As String, ByVal i As Long) As Long
    If IsNumTok(t) Then
        If InStr(gProd(i, P_KEY), t) > 0 Then TokenScore = 40
    ElseIf InStr(gProd(i, P_FAMKEY), t) > 0 Then
        TokenScore = 40
    ElseIf InStr(gProd(i, P_DESKEY), t) > 0 Then
        TokenScore = 30
    ElseIf InStr(gProd(i, P_EXCLKEY), t) > 0 Then
        TokenScore = 10
    ElseIf SynHit(t, gProd(i, P_FAMKEY) & " " & gProd(i, P_DESKEY)) Then
        TokenScore = 25
    End If
End Function

'---------------------------------------------------------------------
' Recherche produits. Retourne le nombre de résultats ; hits(1..n) = indices.
'---------------------------------------------------------------------
Public Function SearchProducts(ByVal q As String, ByVal famIdx As Long, ByVal dateIdx As Long, _
        ByVal onlyEX As Boolean, ByVal onlyCond As Boolean, ByVal sortIdx As Long, _
        ByRef hits() As Long) As Long
    Dim toks As Variant, t(1 To 20) As String, nt As Long, k As Long, i As Long
    Dim allNum As Boolean, codeQ As String, flagEX As Boolean
    Dim fam As String, fams As Variant, w As String, tk As String
    Dim sc As Long, ts As Long, n As Long, a As Long, b As Long
    Dim sk() As String, ix() As Long, tmpK As String, tmpI As Long

    fams = Families()
    If famIdx > 0 Then fam = fams(famIdx - 1)

    w = Norm(q)
    If Len(w) > 0 Then
        toks = Split(w, " ")
        For k = 0 To UBound(toks)
            tk = CStr(toks(k))
            If tk = "ex" Then
                flagEX = True
            ElseIf IsNumTok(tk) Then
                If nt < 20 Then nt = nt + 1: t(nt) = tk
            ElseIf Len(tk) > 1 And InStr(STOPW, "|" & tk & "|") = 0 Then
                If nt < 20 Then nt = nt + 1: t(nt) = tk
            End If
        Next k
    End If
    If nt > 0 Then
        allNum = True
        For k = 1 To nt
            If IsNumTok(t(k)) Then codeQ = codeQ & t(k) Else allNum = False
        Next k
    End If

    If gNProd = 0 Then ReDim hits(1 To 1): SearchProducts = 0: Exit Function
    ReDim sk(1 To gNProd): ReDim ix(1 To gNProd)

    For i = 1 To gNProd
        If famIdx > 0 Then
            If gProd(i, P_FAM) <> fam Then GoTo NextI
        End If
        If dateIdx = 1 And gProd(i, P_DATE) <> D26 Then GoTo NextI
        If dateIdx = 2 And gProd(i, P_DATE) <> D27 Then GoTo NextI
        If (onlyEX Or flagEX) And gProd(i, P_EX) <> "Oui" Then GoTo NextI
        If onlyCond And Not HasCond(i) Then GoTo NextI

        sc = 1
        If nt > 0 Then
            If allNum Then
                sc = CodeScore(CStr(gProd(i, P_KEY)), codeQ)
                If sc = 0 Then GoTo NextI
            Else
                sc = 0
                For k = 1 To nt
                    ts = TokenScore(t(k), i)
                    If ts = 0 Then GoTo NextI
                    sc = sc + ts
                Next k
            End If
        End If

        n = n + 1: ix(n) = i
        Select Case sortIdx
            Case 1: sk(n) = PadKey(i)
            Case 2: sk(n) = gProd(i, P_FAM) & PadKey(i)
            Case 3: sk(n) = Right$(gProd(i, P_DATE), 4) & PadKey(i)
            Case Else: sk(n) = Format$(100000 - sc, "000000") & PadKey(i)
        End Select
NextI:
    Next i

    If n = 0 Then ReDim hits(1 To 1): SearchProducts = 0: Exit Function

    ' tri par insertion (n <= quelques centaines)
    For a = 2 To n
        tmpK = sk(a): tmpI = ix(a): b = a - 1
        Do While b >= 1
            If StrComp(sk(b), tmpK, vbBinaryCompare) <= 0 Then Exit Do
            sk(b + 1) = sk(b): ix(b + 1) = ix(b): b = b - 1
        Loop
        sk(b + 1) = tmpK: ix(b + 1) = tmpI
    Next a

    ReDim hits(1 To n)
    For a = 1 To n: hits(a) = ix(a): Next a
    SearchProducts = n
End Function

'---------------------------------------------------------------------
' Recherche codes documentaires
'---------------------------------------------------------------------
Public Function SearchDocs(ByVal q As String, ByVal typIdx As Long, ByVal regIdx As Long, _
        ByRef hits() As Long) As Long
    Dim w As String, toks As Variant, k As Long, i As Long, n As Long, sc As Long, ok As Boolean
    Dim cn As String, letter As String, sk() As String, ix() As Long, a As Long, b As Long
    Dim tmpK As String, tmpI As Long

    w = Norm(q)
    If gNDoc = 0 Then ReDim hits(1 To 1): SearchDocs = 0: Exit Function
    ReDim sk(1 To gNDoc): ReDim ix(1 To gNDoc)
    If Len(w) > 0 Then toks = Split(w, " ")
    letter = Mid$("IER", regIdx, 1)

    For i = 1 To gNDoc
        If typIdx = 1 And Left$(gDoc(i, D_TYPE), 1) <> "D" Then GoTo NextD
        If typIdx = 2 And Left$(gDoc(i, D_TYPE), 1) <> "L" Then GoTo NextD
        If regIdx > 0 Then
            If InStr(gDoc(i, D_REG), letter) = 0 Then GoTo NextD
        End If
        sc = 1
        If Len(w) > 0 Then
            cn = Norm(CStr(gDoc(i, D_CODE)))
            If cn = w Then
                sc = 100
            ElseIf Left$(cn, Len(w)) = w Then
                sc = 80
            Else
                sc = 0: ok = True
                For k = 0 To UBound(toks)
                    If Len(toks(k)) > 1 Then
                        If InStr(gDoc(i, D_KEY), CStr(toks(k))) > 0 Then
                            sc = sc + 20
                        Else
                            ok = False
                        End If
                    End If
                Next k
                If Not ok Or sc = 0 Then GoTo NextD
            End If
        End If
        n = n + 1: ix(n) = i
        sk(n) = Format$(100000 - sc, "000000") & Format$(i, "000")
NextD:
    Next i

    If n = 0 Then ReDim hits(1 To 1): SearchDocs = 0: Exit Function
    For a = 2 To n
        tmpK = sk(a): tmpI = ix(a): b = a - 1
        Do While b >= 1
            If StrComp(sk(b), tmpK, vbBinaryCompare) <= 0 Then Exit Do
            sk(b + 1) = sk(b): ix(b + 1) = ix(b): b = b - 1
        Loop
        sk(b + 1) = tmpK: ix(b + 1) = tmpI
    Next a
    ReDim hits(1 To n)
    For a = 1 To n: hits(a) = ix(a): Next a
    SearchDocs = n
End Function

Public Function RegLabel(ByVal r As String) As String
    Dim s As String
    If InStr(r, "I") > 0 Then s = s & " / Importation"
    If InStr(r, "E") > 0 Then s = s & " / Exportation"
    If InStr(r, "R") > 0 Then s = s & " / Réimportation"
    If Len(s) > 0 Then s = Mid$(s, 4)
    RegLabel = s
End Function

'---------------------------------------------------------------------
' Contenu de la fiche produit
'---------------------------------------------------------------------
Private Function NV(ByVal s As Variant) As String
    If Len(Trim$(CStr(s))) = 0 Then NV = NO_INFO Else NV = CStr(s)
End Function

Public Function FamNote(ByVal fam As String) As String
    Select Case fam
        Case "Bovins": FamNote = "Note (1) : le règlement ne s'applique qu'aux bovins du genre Bos et ses sous-genres (Bos, Bibos, Novibos, Poephagus) relevant des sous-positions 0102 21 et 0102 29. Il ne s'applique pas aux buffles (Syncerus), bisons (Bison) ni aux autres bovins vivants."
        Case "Huile de palme": FamNote = "Note (2) : s'applique au palmier à huile Elaeis spp. (dont Elaeis guineensis). Ne s'applique pas à l'huile de babassu (Attalea spp.) ni aux huiles d'autres palmiers."
        Case "Caoutchouc": FamNote = "Note (3) : s'applique au caoutchouc d'Hevea brasiliensis. Ne s'applique pas à balata, gutta-percha, guayule, chicle et gommes naturelles similaires d'autres espèces, ni au caoutchouc synthétique."
        Case "Bois": FamNote = "Note (4) : ne s'applique pas au bambou, au rotin et aux autres matières de nature ligneuse, donc pas aux produits ci-dessus dans la mesure où ils en sont faits."
        Case Else: FamNote = ""
    End Select
End Function

Private Function Gloss(ByVal seg As String) As String
    If InStr(seg, "recovered") > 0 Then
        Gloss = "produits récupérés (déchets et ferraille) et dérivés exclus (rapprochement indicatif : Y133)"
    ElseIf InStr(seg, "waste as defined") > 0 Then
        Gloss = "déchets au sens de l'art. 3, point 1, de la directive 2008/98/CE exclus (rapprochement indicatif : Y133)"
    ElseIf InStr(seg, "used products") > 0 Then
        Gloss = "produits usagés et d'occasion exclus (rapprochement indicatif : Y133)"
    ElseIf InStr(seg, "medicinal") > 0 Then
        Gloss = "produits utilisés pour fabriquer des médicaments exclus (rapprochement indicatif : Y191)"
    ElseIf InStr(seg, "single use") > 0 Then
        Gloss = "emballages à usage unique exclus (rapprochement indicatif : Y190)"
    ElseIf InStr(seg, "repetitive use") > 0 Then
        Gloss = "emballages réutilisables exclus (rapprochement indicatif : Y190)"
    ElseIf InStr(seg, "correspondence") > 0 Then
        Gloss = "correspondance et supports marketing exclus (rapprochement indicatif : Y191)"
    End If
End Function

Public Function FicheTitle(ByVal i As Long) As String
    FicheTitle = gProd(i, P_CODE) & "   |   " & UCase$(gProd(i, P_FAM))
End Function

Public Sub FicheBanners(ByVal i As Long, ByRef t() As String, ByRef C() As Long)
    Dim n As Long
    If gProd(i, P_EX) = "Oui" Then
        t(1) = " " & BAN_EX: C(1) = COL_ORANGE
    Else
        t(1) = " Code repris à l'annexe I (sans mention EX), sous réserve des conditions applicables. L'outil ne conclut pas à l'assujettissement.": C(1) = COL_ACCENT
    End If
    If Len(gProd(i, P_EXCL)) > 0 Then
        n = UBound(Split(gProd(i, P_EXCL), " ; ")) + 1
        t(2) = " Exclusions mentionnées sur cette ligne : " & n & " (voir le détail)."
        C(2) = COL_ORANGE
    Else
        t(2) = " Aucune exclusion mentionnée sur cette ligne (notes de famille et note générale (5) à vérifier)."
        C(2) = COL_GRAY
    End If
    If gProd(i, P_DATE) = D27 Then
        t(3) = " À VÉRIFIER : date d'application distincte (30/12/2027). Prise en compte du règlement délégué (UE) 2026/2102 dans l'annexe I fournie : à confirmer."
        C(3) = COL_RED
    Else
        t(3) = " À confirmer : prise en compte du règlement délégué (UE) 2026/2102 (JO du 17/09/2026) dans l'annexe I fournie."
        C(3) = COL_ORANGE
    End If
End Sub

Public Function FicheBody(ByVal i As Long) As String
    Dim s As String, d As String, segs As Variant, k As Long, ex As String, fn As String, key As String
    key = gProd(i, P_KEY)
    s = "DÉSIGNATION OFFICIELLE (annexe I, anglais)  [S]" & vbCrLf & gProd(i, P_EN) & vbCrLf & vbCrLf
    s = s & "DÉSIGNATION FRANÇAISE  [T - traduction indicative, non officielle]" & vbCrLf & NV(gProd(i, P_FR)) & vbCrLf & vbCrLf
    s = s & "MATIÈRE PREMIÈRE  [S] : " & gProd(i, P_FAM) & vbCrLf
    s = s & "CODE  [S] : " & gProd(i, P_CODE) & vbCrLf
    If Len(key) = 8 Then
        s = s & "Code NC (8 chiffres)  [S] : " & key & vbCrLf
    Else
        s = s & "Code NC à 8 chiffres : " & NO_INFO & vbCrLf
    End If
    s = s & "MENTION EX  [S] : " & gProd(i, P_EX) & IIf(gProd(i, P_EX) = "Oui", "  (seule une partie des produits de la position est concernée)", "") & vbCrLf & vbCrLf

    s = s & "PÉRIMÈTRE RDUE" & vbCrLf
    s = s & " - Code repris à l'annexe I : OUI  [S]" & vbCrLf
    s = s & " - Produit effectivement dans le périmètre : à déterminer selon la situation réelle (EX, exclusions, exemptions, notes). L'outil ne tranche pas  [V]" & vbCrLf & vbCrLf

    s = s & "IMPORTATION / EXPORTATION  [S]" & vbCrLf
    s = s & "Le règlement vise la mise en libre pratique et l'exportation (Doc 1). L'annexe I ne distingue pas import et export ligne par ligne : la ligne est concernée dans les deux cas, sous réserve des conditions." & vbCrLf & vbCrLf

    s = s & "DATE D'APPLICATION  [S]" & vbCrLf
    If gProd(i, P_DATE) = D27 Then
        s = s & D27 & "  (annexe I : « This provision shall apply from 30 December 2027 »)" & vbCrLf
        s = s & "Micro et petits opérateurs : " & NO_INFO & vbCrLf & vbCrLf
    ElseIf gProd(i, P_DATE) = D26 Then
        s = s & "Grands opérateurs : " & D26 & vbCrLf
        s = s & "Micro et petits opérateurs : 30/06/2027  (règlement (UE) 2025/2650, Doc 1)" & vbCrLf & vbCrLf
    Else
        s = s & NV(gProd(i, P_DATE)) & vbCrLf & vbCrLf
    End If

    s = s & "EXCLUSIONS ET CONDITIONS PARTICULIÈRES  [S]" & vbCrLf
    If Len(gProd(i, P_EXCL)) = 0 Then
        s = s & "Aucune mention « not including » sur cette ligne de l'annexe I." & vbCrLf
    Else
        segs = Split(gProd(i, P_EXCL), " ; ")
        For k = 0 To UBound(segs)
            s = s & " - " & segs(k) & vbCrLf
            s = s & "     [T] " & Gloss(CStr(segs(k))) & vbCrLf
        Next k
    End If
    s = s & vbCrLf

    s = s & "NOTE DE FAMILLE  [S - traduction indicative T]" & vbCrLf
    fn = FamNote(CStr(gProd(i, P_FAM)))
    If Len(fn) = 0 Then fn = "Aucune note de périmètre pour cette famille dans le document source."
    s = s & fn & vbCrLf & vbCrLf
    s = s & "NOTE GÉNÉRALE (5)  [S - traduction indicative T]" & vbCrLf
    s = s & "Le règlement ne s'applique pas (a) aux échantillons de valeur et quantité négligeables servant uniquement à solliciter des commandes, ni (b) aux produits destinés à examens, analyses ou essais (voir Y187)." & vbCrLf & vbCrLf

    s = s & "PARTICULARITÉS  [S]" & vbCrLf
    If Len(gProd(i, P_PART)) > 0 Then s = s & gProd(i, P_PART) & vbCrLf Else s = s & "Aucune particularité signalée pour cette ligne." & vbCrLf
    s = s & vbCrLf

    s = s & "CODES DOCUMENTAIRES À EXAMINER  [T - indicatif, aucun code n'est déduit automatiquement]" & vbCrLf
    ex = "Y129 (hors règlement), Y187 (échantillons / essais)"
    If InStr(gProd(i, P_EXCL), "used products") > 0 Or InStr(gProd(i, P_EXCL), "recovered") > 0 Or InStr(gProd(i, P_EXCL), "waste") > 0 Then ex = ex & ", Y133 (usagés / déchets / récupérés)"
    If InStr(gProd(i, P_EXCL), "packing") > 0 Then ex = ex & ", Y190 (emballages)"
    If InStr(gProd(i, P_EXCL), "medicinal") > 0 Or InStr(gProd(i, P_EXCL), "correspondence") > 0 Then ex = ex & ", Y191 (médicaments / correspondance)"
    s = s & ex & vbCrLf & "Voir l'onglet « Codes documentaires » : l'usage dépend de la situation réelle." & vbCrLf & vbCrLf

    s = s & "RÉFÉRENCE JURIDIQUE  [S]" & vbCrLf & SRC_REF & vbCrLf
    s = s & "Calendrier : règlement (UE) 2025/2650 ; mise à jour de l'annexe I : règlement délégué (UE) 2026/2102  [V - à confirmer]"
    FicheBody = s
End Function

Public Function FicheFull(ByVal i As Long) As String
    Dim t(1 To 3) As String, C(1 To 3) As Long, s As String, k As Long
    FicheBanners i, t, C
    s = "RDUE | Assistant Douanier  -  " & FicheTitle(i) & vbCrLf & vbCrLf
    For k = 1 To 3: s = s & "[!]" & t(k) & vbCrLf: Next k
    FicheFull = s & vbCrLf & FicheBody(i)
End Function

Public Function DocBody(ByVal i As Long) As String
    Dim s As String
    s = "INTITULÉ OFFICIEL  [S]" & vbCrLf & gDoc(i, D_INT) & vbCrLf & vbCrLf
    s = s & "EXPLICATION SIMPLE  [T - déduction technique]" & vbCrLf & gDoc(i, D_EXP) & vbCrLf & vbCrLf
    s = s & "RÉGIME CONCERNÉ" & vbCrLf & RegLabel(CStr(gDoc(i, D_REG))) & vbCrLf & vbCrLf
    s = s & "CONDITIONS ET RESTRICTIONS" & vbCrLf & NV(gDoc(i, D_COND)) & vbCrLf & vbCrLf
    s = s & "RAPPEL : l'usage d'un code documentaire dépend de la situation réglementaire réelle ; il ne se déduit pas du seul code douanier."
    If gDoc(i, D_CODE) = "C718" Then s = s & vbCrLf & vbCrLf & "Numéro conventionnel associé (Doc 1) : 99EU9999999999"
    DocBody = s
End Function

'---------------------------------------------------------------------
' Textes de l'onglet Aide
'---------------------------------------------------------------------
Public Function HelpText(ByVal idx As Long) As String
    Dim s As String
    Select Case idx
    Case 0
        s = "LES SEPT MATIÈRES PREMIÈRES  [S - annexe I]" & vbCrLf & vbCrLf
        s = s & "1. BOVINS - " & FamNote("Bovins") & vbCrLf & vbCrLf
        s = s & "2. CACAO - aucune note de périmètre dans le document source." & vbCrLf & vbCrLf
        s = s & "3. CAFÉ - aucune note de périmètre. Les extraits (2101 11 00) ont une date distincte : 30/12/2027." & vbCrLf & vbCrLf
        s = s & "4. HUILE DE PALME - " & FamNote("Huile de palme") & vbCrLf & vbCrLf
        s = s & "5. CAOUTCHOUC - " & FamNote("Caoutchouc") & vbCrLf & vbCrLf
        s = s & "6. SOJA - aucune note de périmètre dans le document source." & vbCrLf & vbCrLf
        s = s & "7. BOIS - " & FamNote("Bois") & vbCrLf & vbCrLf
        s = s & "Note générale (5) : échantillons de valeur négligeable et produits destinés à examens, analyses ou essais (Y187)."
    Case 1
        s = "CODE NORMAL ET CODE EX" & vbCrLf & vbCrLf
        s = s & "Code normal (sans « ex ») : la position est reprise telle quelle à l'annexe I  [S]." & vbCrLf & vbCrLf
        s = s & "Code EX : seule une partie des produits classés sous la position est concernée, selon la désignation et les exclusions de l'annexe I  [S]. " & _
                "La présence d'un code EX n'établit JAMAIS à elle seule l'assujettissement  [T - règle de travail du projet]." & vbCrLf & vbCrLf
        s = s & "Quatre niveaux à distinguer :" & vbCrLf
        s = s & " 1. Code repris dans l'annexe I." & vbCrLf
        s = s & " 2. Produit effectivement dans le périmètre." & vbCrLf
        s = s & " 3. Produit exclu ou bénéficiant d'une exemption." & vbCrLf
        s = s & " 4. Situation nécessitant une vérification complémentaire." & vbCrLf & vbCrLf
        s = s & "Les documents fournis ne donnent pas de code NC à 8 chiffres pour la plupart des lignes : l'outil n'en fabrique aucun."
    Case 2
        s = "ÉTAPES DE LA DILIGENCE RAISONNÉE  [S - Doc 1]" & vbCrLf & vbCrLf
        s = s & "ACTEURS" & vbCrLf
        s = s & " - Opérateur : met pour la première fois sur le marché de l'Union ou exporte. Obligations : diligence raisonnée, puis déclaration (DDR) dans TRACES avant chaque mise sur le marché." & vbCrLf
        s = s & " - Micro ou petit opérateur primaire (MPOP) : petite entreprise ou personne physique, établie en pays à risque faible, qui produit et met elle-même ses produits sur le marché. Déclaration simplifiée possible (annexe III)." & vbCrLf
        s = s & " - Opérateur en aval : met sur le marché des produits ayant déjà une DDR. Conserve 5 ans les informations reçues ; transmet ses informations d'identification mais pas le numéro de DDR à ses clients suivants." & vbCrLf
        s = s & " - Commerçant : autre acteur de la chaîne qui met les produits à disposition." & vbCrLf & vbCrLf
        s = s & "ÉTAPE 1 - Système de diligence raisonnée (réexaminé au moins une fois par an) : recueil d'information, évaluation du risque, atténuation du risque. " & _
                "Diligence simplifiée (ni évaluation ni atténuation) si les produits viennent de pays ou parties de pays à risque faible." & vbCrLf & vbCrLf
        s = s & "ÉTAPE 2 - Déclaration de diligence raisonnée : informations de l'annexe II déposées dans TRACES-NT ; un numéro de DDR est obtenu. Il est transmis au premier client avec les informations d'identification. " & _
                "Un mandataire (article 6, établi dans l'UE, mandat formalisé) est possible ; il ne faut pas le confondre avec le représentant en douane (RDE)." & vbCrLf & vbCrLf
        s = s & "ÉTAPE 3 - Déclaration en douane : référence de DDR (ou identifiant MPOP) obtenue avant la mise en libre pratique ou l'exportation. Codes documentaires C716, C717, C718, C720, C725 ; codes libératoires Y... selon la situation."
    Case Else
        s = "PRINCIPALES DATES  [S]" & vbCrLf & vbCrLf
        s = s & " - 30/12/2026 : application pour les grands opérateurs (règlement (UE) 2025/2650, JO du 23/12/2025)." & vbCrLf
        s = s & " - 30/06/2027 : application pour les micro et petits opérateurs." & vbCrLf
        s = s & " - 30/12/2027 : lignes de l'annexe I portant la mention « This provision shall apply from 30 December 2027 » (annexe I fournie)." & vbCrLf
        s = s & " - Période transitoire : produits mis sur le marché de l'UE avant l'application ; code C718 et numéro conventionnel 99EU9999999999." & vbCrLf
        s = s & " - 17/09/2026 : règlement délégué (UE) 2026/2102 mettant à jour la liste des produits dérivés de l'annexe I." & vbCrLf & vbCrLf
        s = s & "POINTS À VÉRIFIER  [V]" & vbCrLf
        s = s & " - Le Doc 1 dit le règlement « adopté le 29 juin 2023 » alors que ses références le datent du 31 mai 2023 (JO du 09/06/2023)." & vbCrLf
        s = s & " - Début de la période transitoire : 29/06/2023 dans le texte, 30/06/2023 dans l'intitulé de C718." & vbCrLf
        s = s & " - La FAQ de la Commission est datée d'« août 2026 » dans le titre et d'« avril 2026 » dans le lien." & vbCrLf
        s = s & " - Il n'est pas établi que l'annexe I consolidée fournie intègre le règlement délégué 2026/2102."
    End Select
    HelpText = s
End Function

