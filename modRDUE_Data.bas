Attribute VB_Name = "modRDUE_Data"
Option Explicit

'=====================================================================
' modRDUE_Data : constantes, base de données (feuille masquée),
' chargement en mémoire, favoris / historique
'=====================================================================
Public Const RDUE_VERSION As String = "v1.0"
Public Const SHEET_DB As String = "DB_RDUE"
Public Const SHEET_USR As String = "DB_RDUE_USR"
Public Const TBL_PROD As String = "tblProduits"
Public Const TBL_DOC As String = "tblCodesDoc"
Public Const TBL_SYN As String = "tblSynonymes"
Public Const D26 As String = "30/12/2026"
Public Const D27 As String = "30/12/2027"
Public Const NO_INFO As String = "Information non précisée dans les documents sources"
Public Const SRC_REF As String = "Règlement (UE) 2023/1115, annexe I (version consolidée fournie)"

' Colonnes du tableau produits en mémoire
Public Const P_FAM As Long = 1
Public Const P_CODE As Long = 2
Public Const P_EX As Long = 3
Public Const P_EN As Long = 4
Public Const P_FR As Long = 5
Public Const P_EXCL As Long = 6
Public Const P_DATE As Long = 7
Public Const P_PART As Long = 8
Public Const P_KEY As Long = 9        ' chiffres du code
Public Const P_FAMKEY As Long = 10    ' famille normalisée
Public Const P_DESKEY As Long = 11    ' désignations normalisées
Public Const P_EXCLKEY As Long = 12   ' exclusions normalisées

' Colonnes du tableau codes documentaires
Public Const D_CODE As Long = 1
Public Const D_TYPE As Long = 2
Public Const D_INT As Long = 3
Public Const D_EXP As Long = 4
Public Const D_REG As Long = 5        ' lettres : I=import, E=export, R=réimport
Public Const D_COND As Long = 6
Public Const D_KEY As Long = 7

Public gProd As Variant
Public gNProd As Long
Public gDoc As Variant
Public gNDoc As Long
Public gSyn As Object

Private mSeed() As Variant
Private mN As Long

Private Const F_BOV As String = "Bovins"
Private Const F_CAC As String = "Cacao"
Private Const F_CAF As String = "Café"
Private Const F_PAL As String = "Huile de palme"
Private Const F_CAO As String = "Caoutchouc"
Private Const F_SOJ As String = "Soja"
Private Const F_BOI As String = "Bois"

'---------------------------------------------------------------------
' Chargement
'---------------------------------------------------------------------
Public Function LoadData() As Boolean
    Dim ws As Worksheet, v As Variant, i As Long, k As Long, n As Long, r As Long
    Dim code As String
    On Error GoTo EH
    Set ws = GetSheet(SHEET_DB)
    If ws Is Nothing Then Seed_Create: Set ws = GetSheet(SHEET_DB)

    ' --- produits
    v = ws.ListObjects(TBL_PROD).DataBodyRange.Value
    n = UBound(v, 1)
    ReDim gProd(1 To n, 1 To 12)
    r = 0
    For i = 1 To n
        code = Trim$(CStr(v(i, 2)))
        If Len(code) > 0 Then
            r = r + 1
            gProd(r, P_FAM) = CStr(v(i, 1))
            gProd(r, P_CODE) = code
            If Len(CStr(v(i, 3))) > 0 Then
                gProd(r, P_EX) = CStr(v(i, 3))
            Else
                gProd(r, P_EX) = IIf(LCase$(Left$(code, 3)) = "ex ", "Oui", "Non")
            End If
            gProd(r, P_EN) = CStr(v(i, 4))
            gProd(r, P_FR) = CStr(v(i, 5))
            gProd(r, P_EXCL) = CStr(v(i, 6))
            If VarType(v(i, 7)) = vbDate Then
                gProd(r, P_DATE) = Format$(v(i, 7), "dd/mm/yyyy")
            Else
                gProd(r, P_DATE) = CStr(v(i, 7))
            End If
            gProd(r, P_PART) = CStr(v(i, 8))
            gProd(r, P_KEY) = DigitsOnly(code)
            gProd(r, P_FAMKEY) = Norm(CStr(v(i, 1)))
            gProd(r, P_DESKEY) = Norm(code & " " & CStr(v(i, 4)) & " " & CStr(v(i, 5)) & " " & CStr(v(i, 8)))
            gProd(r, P_EXCLKEY) = Norm(CStr(v(i, 6)))
        End If
    Next i
    gNProd = r

    ' --- codes documentaires
    v = ws.ListObjects(TBL_DOC).DataBodyRange.Value
    n = UBound(v, 1)
    ReDim gDoc(1 To n, 1 To 7)
    r = 0
    For i = 1 To n
        If Len(CStr(v(i, 1))) > 0 Then
            r = r + 1
            For k = 1 To 6: gDoc(r, k) = CStr(v(i, k)): Next k
            gDoc(r, D_KEY) = Norm(gDoc(r, 1) & " " & gDoc(r, 2) & " " & gDoc(r, 3) & " " & gDoc(r, 4) & " " & gDoc(r, 6))
        End If
    Next i
    gNDoc = r

    ' --- synonymes
    Set gSyn = CreateObject("Scripting.Dictionary")
    v = ws.ListObjects(TBL_SYN).DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        If Len(CStr(v(i, 1))) > 0 Then gSyn(Norm(CStr(v(i, 1)))) = Norm(CStr(v(i, 2)))
    Next i
    LoadData = True
    Exit Function
EH:
    MsgBox "Impossible de charger la base RDUE : " & Err.Description & vbCrLf & _
           "Essayez la macro RDUE_ReconstruireBase.", vbCritical, "RDUE"
End Function

Private Function GetSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nm Then Set GetSheet = ws: Exit Function
    Next ws
End Function

Public Function ProdKey(ByVal i As Long) As String
    ProdKey = gProd(i, P_FAM) & "|" & gProd(i, P_CODE)
End Function

Public Function FindProd(ByVal key As String) As Long
    Dim i As Long
    For i = 1 To gNProd
        If ProdKey(i) = key Then FindProd = i: Exit Function
    Next i
End Function

'---------------------------------------------------------------------
' Favoris et historique (feuille masquée DB_RDUE_USR)
'---------------------------------------------------------------------
Public Sub UserLoad(ByVal favs As Collection, ByVal hist As Collection)
    Dim ws As Worksheet, i As Long
    Set ws = GetSheet(SHEET_USR)
    If ws Is Nothing Then Exit Sub
    i = 1
    Do While Len(CStr(ws.Cells(i, 1).Value)) > 0
        favs.Add CStr(ws.Cells(i, 1).Value): i = i + 1
    Loop
    i = 1
    Do While Len(CStr(ws.Cells(i, 3).Value)) > 0
        hist.Add CStr(ws.Cells(i, 3).Value): i = i + 1
    Loop
End Sub

Public Sub UserSave(ByVal favs As Collection, ByVal hist As Collection)
    Dim ws As Worksheet, prev As Object, i As Long
    On Error GoTo EH
    Set ws = GetSheet(SHEET_USR)
    If ws Is Nothing Then
        Set prev = ActiveSheet
        Application.ScreenUpdating = False
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = SHEET_USR
        ws.Columns("A:C").NumberFormat = "@"
        ws.Visible = xlSheetVeryHidden
        If Not prev Is Nothing Then prev.Activate
        Application.ScreenUpdating = True
    End If
    ws.Range("A1:C300").ClearContents
    For i = 1 To favs.Count
        If i > 250 Then Exit For
        ws.Cells(i, 1).Value = favs(i)
    Next i
    For i = 1 To hist.Count
        If i > 250 Then Exit For
        ws.Cells(i, 3).Value = hist(i)
    Next i
    Exit Sub
EH:
    Application.ScreenUpdating = True
End Sub

'---------------------------------------------------------------------
' Création de la base (seed) : feuille très masquée avec 3 tableaux
'---------------------------------------------------------------------
Public Sub Seed_Create()
    Dim ws As Worksheet, prev As Object
    Application.ScreenUpdating = False
    On Error Resume Next
    Set prev = ActiveSheet
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(SHEET_DB).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = SHEET_DB
    ws.Range("A:H").NumberFormat = "@"
    ws.Range("K:P").NumberFormat = "@"
    ws.Range("S:T").NumberFormat = "@"

    mN = 0: ReDim mSeed(1 To 150, 1 To 8)
    SeedBovCacCaf
    SeedPalme
    SeedCaoSoja
    SeedBois
    PutTable ws, "A1", TBL_PROD, Array("Famille", "Code", "MentionEX", "DesignationEN", "DesignationFR", _
             "Exclusions", "DateApplication", "Particularites"), TrimSeed(8)

    mN = 0: ReDim mSeed(1 To 40, 1 To 6)
    SeedDocs
    PutTable ws, "K1", TBL_DOC, Array("Code", "Type", "Intitule", "Explication", "Regime", "Conditions"), TrimSeed(6)

    mN = 0: ReDim mSeed(1 To 80, 1 To 2)
    SeedSyn
    PutTable ws, "S1", TBL_SYN, Array("Terme", "Equivalent"), TrimSeed(2)

    ws.Visible = xlSheetVeryHidden
    On Error Resume Next
    If Not prev Is Nothing Then prev.Activate
    On Error GoTo 0
    Application.ScreenUpdating = True
End Sub

Private Function TrimSeed(ByVal nC As Long) As Variant
    Dim r() As Variant, i As Long, j As Long
    ReDim r(1 To mN, 1 To nC)
    For i = 1 To mN
        For j = 1 To nC: r(i, j) = mSeed(i, j): Next j
    Next i
    TrimSeed = r
End Function

Private Sub PutTable(ByVal ws As Worksheet, ByVal tl As String, ByVal nm As String, _
                     ByVal hdr As Variant, ByVal data As Variant)
    Dim nC As Long, nR As Long, lo As ListObject
    nC = UBound(hdr) - LBound(hdr) + 1
    nR = UBound(data, 1)
    ws.Range(tl).Resize(1, nC).Value = hdr
    ws.Range(tl).Offset(1, 0).Resize(nR, nC).Value = data
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range(tl).Resize(nR + 1, nC), , xlYes)
    lo.Name = nm
End Sub

Private Function ExclText(ByVal f As String) As String
    Dim s As String
    If InStr(f, "W") > 0 Then s = s & " ; not including waste as defined in Article 3, point (1), of Directive 2008/98/EC"
    If InStr(f, "M") > 0 Then s = s & " ; not including products to the extent they are used in the manufacturing of medicinal products for human or veterinary use within the scope of Directive 2001/83/EC, Regulation (EC) No 726/2004 or Regulation (EU) 2019/6"
    If InStr(f, "U") > 0 Then s = s & " ; not including used products and second-hand products"
    If InStr(f, "V") > 0 Then s = s & " ; not including recovered (waste and scrap) products and products derived from recovered (waste and scrap) products"
    If InStr(f, "P") > 0 Then s = s & " ; not including single use packing material and packing containers used exclusively to support, protect or carry another product made available on the market or exported and presented with that product"
    If InStr(f, "R") > 0 Then s = s & " ; not including packing material and packing containers clearly suitable for repetitive use used exclusively to support, protect or carry another product made available on the market or exported and presented with that product from the moment they are used for such purpose and onwards"
    If InStr(f, "C") > 0 Then s = s & " ; not including items of correspondence and marketing and information materials exclusively accompanying another product made available on the market or exported, or supplied for marketing or information purposes free of charge"
    If Len(s) > 0 Then s = Mid$(s, 4)
    ExclText = s
End Function

' flags : W déchets, M médicaments, U usagés, V récupérés, P emballage unique, R emballage réutilisable, C correspondance
' yr : "26" = 30/12/2026 ; "27" = 30/12/2027 (mention « shall apply from 30 December 2027 »)
Private Sub AddP(ByVal fam As String, ByVal code As String, ByVal en As String, ByVal fr As String, _
                 ByVal flags As String, ByVal yr As String, Optional ByVal part As String = "")
    mN = mN + 1
    mSeed(mN, 1) = fam
    mSeed(mN, 2) = code
    mSeed(mN, 3) = IIf(LCase$(Left$(code, 3)) = "ex ", "Oui", "Non")
    mSeed(mN, 4) = en
    mSeed(mN, 5) = fr
    mSeed(mN, 6) = ExclText(flags)
    mSeed(mN, 7) = "30/12/20" & yr
    mSeed(mN, 8) = part
End Sub

Private Sub AddD(ByVal code As String, ByVal typ As String, ByVal intit As String, ByVal expl As String, _
                 ByVal reg As String, ByVal cond As String)
    mN = mN + 1
    mSeed(mN, 1) = code: mSeed(mN, 2) = typ: mSeed(mN, 3) = intit
    mSeed(mN, 4) = expl: mSeed(mN, 5) = reg: mSeed(mN, 6) = cond
End Sub

Private Sub AddS(ByVal t As String, ByVal e As String)
    mN = mN + 1
    mSeed(mN, 1) = t: mSeed(mN, 2) = e
End Sub

Private Sub SeedBovCacCaf()
    AddP F_BOV, "ex 0102", "Live cattle", "Bovins vivants", "", "26"
    AddP F_BOV, "ex 0201", "Meat of cattle, fresh or chilled", "Viandes de bovins, fraîches ou réfrigérées", "", "26"
    AddP F_BOV, "ex 0202", "Meat of cattle, frozen", "Viandes de bovins, congelées", "", "26"
    AddP F_BOV, "ex 0206 10", "Edible offal of cattle, fresh or chilled", "Abats comestibles de bovins, frais ou réfrigérés", "", "26"
    AddP F_BOV, "ex 0206 21 00", "Frozen cattle tongues", "Langues de bovins, congelées", "", "27", _
         "Date d'application 30/12/2027, distincte des autres abats de bovins (0206 10, 0206 22, 0206 29)."
    AddP F_BOV, "ex 0206 22", "Edible cattle livers, frozen", "Foies comestibles de bovins, congelés", "", "26"
    AddP F_BOV, "ex 0206 29", "Edible cattle offal (excluding tongues and livers), frozen", "Autres abats comestibles de bovins (hors langues et foies), congelés", "", "26"
    AddP F_BOV, "ex 1602 50", "Other prepared or preserved meat, meat offal, blood, of cattle", "Autres préparations et conserves de viande, d'abats ou de sang, de bovins", "", "26"

    AddP F_CAC, "1801", "Cocoa beans, whole or broken, raw or roasted", "Fèves de cacao, entières ou brisées, brutes ou torréfiées", "", "26"
    AddP F_CAC, "1802", "Cocoa shells, husks, skins and other cocoa waste", "Coques, pellicules et autres déchets de cacao", "W", "26"
    AddP F_CAC, "1803", "Cocoa paste, whether or not defatted", "Pâte de cacao, même dégraissée", "", "26"
    AddP F_CAC, "1804", "Cocoa butter, fat and oil", "Beurre, graisse et huile de cacao", "", "26"
    AddP F_CAC, "1805", "Cocoa powder, not containing added sugar or other sweetening matter", "Poudre de cacao sans addition de sucre ni d'autres édulcorants", "", "26"
    AddP F_CAC, "1806", "Chocolate and other food preparations containing cocoa", "Chocolat et autres préparations alimentaires contenant du cacao", "", "26"

    AddP F_CAF, "0901", "Coffee, whether or not roasted or decaffeinated; coffee husks and skins; coffee substitutes containing coffee in any proportion", _
         "Café, même torréfié ou décaféiné ; coques et pellicules de café ; succédanés du café contenant du café", "", "26", _
         "Les extraits, essences et concentrés de café relevant du code 2101 11 00 sont soumis à une date d'application distincte : 30/12/2027."
    AddP F_CAF, "2101 11 00", "Extracts, essences, and concentrates of coffee", "Extraits, essences et concentrés de café", "", "27", _
         "Date d'application distincte de celle du café (0901) : 30/12/2027."
End Sub

Private Sub SeedPalme()
    AddP F_PAL, "ex 1207 10 00", "Palm nuts and kernels", "Noix et amandes de palmiste", "", "26"
    AddP F_PAL, "ex 1511", "Palm oil and its fractions, whether or not refined, but not chemically modified", "Huile de palme et ses fractions, même raffinées, non chimiquement modifiées", "W", "26"
    AddP F_PAL, "ex 1513 21", "Crude palm kernel and babassu oil and fractions thereof, whether or not refined, but not chemically modified", "Huiles brutes de palmiste et de babassu et leurs fractions, non chimiquement modifiées", "W", "26"
    AddP F_PAL, "ex 1513 29", "Palm kernel and babassu oil and their fractions, whether or not refined, other than crude oil, but not chemically modified", "Huiles de palmiste et de babassu et leurs fractions, autres que brutes, non chimiquement modifiées", "W", "26"
    AddP F_PAL, "ex 1516 20", "Palm, palm kernel and babassu oils and their fractions, partly or wholly hydrogenated, inter-esterified, re-esterified or elaidinised, whether or not refined, but not further prepared", _
         "Huiles et graisses de palme, palmiste et babassu et leurs fractions, hydrogénées, interestérifiées, réestérifiées ou élaïdinisées, non autrement préparées", "M", "27"
    AddP F_PAL, "ex 1518 00", "Palm, palm kernel and babassu oils and their fractions boiled, oxidised, dehydrated, sulphurised, blown, polymerised by heat in vacuum or in inert gas or otherwise chemically modified, excluding those of heading 1516; inedible mixtures or preparations of animal, vegetable or microbial fats or oils or of fractions of different fats or oils of this chapter, that contain or have been made using oil palm", _
         "Huiles de palme, palmiste et babassu et leurs fractions cuites, oxydées, déshydratées, sulfurées, soufflées, polymérisées ou modifiées chimiquement (hors 1516) ; mélanges ou préparations non comestibles contenant ou fabriqués à partir de palme", "W", "27"
    AddP F_PAL, "ex 1520 00", "Crude glycerol, glycerol waters and lyes that have been produced using oil palm", "Glycérol brut, eaux et lessives glycérineuses produits à partir de palme", "", "27"
    AddP F_PAL, "ex 2306 60 00", "Oilcake and other solid residues of palm nuts or kernels, whether or not ground or in the form of pellets, resulting from the extraction of palm nut or kernel fats or oils", "Tourteaux et autres résidus solides de noix ou d'amandes de palmiste", "", "26"
    AddP F_PAL, "ex 2905 16", "Octanol (octyl alcohol) and isomers thereof, that have been synthesized using oil palm", "Octanol (alcool octylique) et isomères, synthétisés à partir de palme", "", "27"
    AddP F_PAL, "ex 2905 17 00", "Dodecan-1-ol (lauryl alcohol), hexadecan-1-ol (cetyl alcohol) and octadecan-1-ol (stearyl alcohol), that have been synthesized using oil palm", "Dodécan-1-ol, hexadécan-1-ol et octadécan-1-ol, synthétisés à partir de palme", "M", "27"
    AddP F_PAL, "ex 2905 19 00", "Other saturated monohydric alcohols, not elsewhere specified or included, that have synthesized using oil palm", "Autres monoalcools saturés, synthétisés à partir de palme", "", "27"
    AddP F_PAL, "ex 2905 45", "Glycerol, with a purity of 95 % or more (calculated on the weight of the dry product), that has been synthesized using oil palm", "Glycérol d'une pureté de 95 % ou plus, synthétisé à partir de palme", "M", "26"
    AddP F_PAL, "ex 2915 39", "Esters of acetic acid, other than ethyl acetate, vinyl acetate, n-butyl acetate and dinoseb (ISO) acetate, that have been synthesized using oil palm", "Esters de l'acide acétique (hors acétates d'éthyle, de vinyle, de n-butyle et de dinosèbe), synthétisés à partir de palme", "", "27"
    AddP F_PAL, "ex 2915 70", "Palmitic acid, stearic acid, their salts and esters that have been synthesized using oil palm", "Acides palmitique et stéarique, leurs sels et esters, synthétisés à partir de palme", "M", "26"
    AddP F_PAL, "ex 2915 90", "Saturated acyclic monocarboxylic acids, their anhydrides, halides, peroxides and peroxyacids; their halogenated, sulphonated, nitrated or nitrosated derivatives, other than formic acid, its salts and esters, acetic acid and its salts; acetic anhydride, esters of acetic acid, mono-, di- or trichloroacetic acids, their salts and esters, propionic acid, its salts and esters that have been synthesized using oil palm, butanoic acids, pentanoic acids, their salts and esters and palmitic acid, stearic acid, their salts and esters, that have been synthesized using oil palm", _
         "Autres acides monocarboxyliques acycliques saturés et leurs dérivés (selon le libellé détaillé de l'annexe), synthétisés à partir de palme", "M", "26"
    AddP F_PAL, "ex 2916 15", "Oleic, linoleic, linolenic acids, their salts and esters that have been synthesized using oil palm", "Acides oléique, linoléique, linolénique, leurs sels et esters, synthétisés à partir de palme", "", "27"
    AddP F_PAL, "ex 2916 19 10", "Undecenoic acids, its salts and esters that have been synthesized using oil palm", "Acides undécénoïques, leurs sels et esters, synthétisés à partir de palme", "", "27"
    AddP F_PAL, "ex 2921 19", "Acyclic monoamines and their derivatives; salts thereof, other than methylamine, di- or trimethylamine and their salts, 2-(N,N-dimethylamino)ethylchloride hydrochloride, 2-(N,N-diethylamino)ethylchloride hydrochloride and 2-(N,N-diisopropylamino)ethylchloride hydrochloride, that have been synthesized using oil palm", _
         "Monoamines acycliques et leurs dérivés, sels (hors exceptions listées), synthétisés à partir de palme", "M", "27"
    AddP F_PAL, "ex 2923 90 00", "Quaternary ammonium salts and hydroxides, other than choline and its salts, tetraethylammonium perfluorooctane sulphonate and didecyldimethylammonium perfluorooctane sulphonate, that have been synthesized using oil palm", "Sels et hydroxydes d'ammonium quaternaire (hors exceptions listées), synthétisés à partir de palme", "M", "27"
    AddP F_PAL, "ex 2924 19 00", "Acyclic amides, carbamates and their salts, other than meprobamate (INN), fluoroacetamide (ISO), monocrotophos (ISO) and phosphamidon (ISO), that have been synthesized using oil palm", "Amides acycliques, carbamates et leurs sels (hors exceptions listées), synthétisés à partir de palme", "M", "27"
    AddP F_PAL, "ex 3401 11 00", "Soap in the form of bars, cakes, moulded pieces or shapes for toilet use (including medicated products), that contain or have been made using oil palm", "Savons en barres, pains ou pièces moulées pour la toilette (y compris médicamenteux), contenant ou fabriqués à partir de palme", "M", "27"
    AddP F_PAL, "ex 3401 20", "Soap in forms other than bars, cakes, moulded pieces or shapes, that contain or have been made using oil palm", "Savons sous d'autres formes, contenant ou fabriqués à partir de palme", "", "27"
    AddP F_PAL, "ex 3823 11 00", "Stearic acid, industrial that has been synthesized using oil palm", "Acide stéarique industriel, synthétisé à partir de palme", "M", "26"
    AddP F_PAL, "ex 3823 12 00", "Oleic acid, industrial that has been synthesized using oil palm", "Acide oléique industriel, synthétisé à partir de palme", "M", "26"
    AddP F_PAL, "ex 3823 19", "Industrial monocarboxylic fatty acids; acid oils from refining other than stearic acid, oleic acid and tall oil fatty acids, that have been synthesized using oil palm", "Acides gras monocarboxyliques industriels ; huiles acides de raffinage (hors stéarique, oléique, tall oil), synthétisés à partir de palme", "W", "26"
    AddP F_PAL, "ex 3823 70 00", "Industrial fatty alcohols that have been synthesized using oil palm", "Alcools gras industriels, synthétisés à partir de palme", "", "26"
    AddP F_PAL, "ex 3824 99", "Other chemical products and preparations of the chemical or allied industries (including those consisting of mixtures of natural products), not elsewhere specified or included, that contain or have been made using oil palm", "Autres produits chimiques et préparations (y compris mélanges de produits naturels) non dénommés ailleurs, contenant ou fabriqués à partir de palme", "M", "27"
    AddP F_PAL, "ex 3907 29", "Other polyethers in primary forms, other than bis(polyoxyethylene) methylphosphonate, that have been made using oil palm", "Autres polyéthers sous formes primaires (hors exception listée), fabriqués à partir de palme", "M", "27"
End Sub

Private Sub SeedCaoSoja()
    AddP F_CAO, "ex 4001", "Natural rubber, balata, gutta-percha, guayule, chicle and similar natural gums, in primary forms or in plates, sheets or strip", "Caoutchouc naturel, balata, gutta-percha, guayule, chicle et gommes naturelles analogues, sous formes primaires ou en plaques, feuilles ou bandes", "", "26"
    AddP F_CAO, "ex 4005", "Compounded rubber, unvulcanised, in primary forms or in plates, sheets or strip", "Caoutchouc mélangé, non vulcanisé, sous formes primaires ou en plaques, feuilles ou bandes", "", "26"
    AddP F_CAO, "ex 4006", "Unvulcanised rubber in other forms (e.g. rods, tubes and profile shapes) and articles (e.g. discs and rings)", "Caoutchouc non vulcanisé sous d'autres formes (baguettes, tubes, profilés) et ouvrages (disques, anneaux)", "", "26"
    AddP F_CAO, "ex 4007", "Vulcanised rubber thread and cord", "Fils et cordes de caoutchouc vulcanisé", "", "26"
    AddP F_CAO, "ex 4008", "Plates, sheets, strips, rods and profile shapes, of vulcanised rubber other than hard rubber", "Plaques, feuilles, bandes, baguettes et profilés en caoutchouc vulcanisé non durci", "U", "26"
    AddP F_CAO, "ex 4011", "New pneumatic tyres, of rubber", "Pneumatiques neufs, en caoutchouc", "", "26"
    AddP F_CAO, "ex 4012 90 30", "Tyre treads", "Bandes de roulement pour pneumatiques", "", "26"
    AddP F_CAO, "ex 4013", "Inner tubes, of rubber", "Chambres à air, en caoutchouc", "", "26"
    AddP F_CAO, "ex 4015", "Articles of apparel and clothing accessories (including gloves, mittens and mitts), for all purposes, of vulcanised rubber other than hard rubber", "Vêtements et accessoires du vêtement (y compris gants, moufles et mitaines), pour tous usages, en caoutchouc vulcanisé non durci", "U", "26"
    AddP F_CAO, "ex 4017", "Hard rubber (e.g. ebonite) in all forms including waste and scrap; articles of hard rubber", "Caoutchouc durci (ébonite par ex.) sous toutes formes, y compris déchets et débris ; ouvrages en caoutchouc durci", "WU", "26"

    AddP F_SOJ, "1201 90 00", "Soya beans, whether or not broken: other", "Fèves de soja, même concassées : autres", "", "26"
    AddP F_SOJ, "1208 10", "Soya bean flour and meal", "Farine de fèves de soja", "", "26"
    AddP F_SOJ, "1507", "Soya-bean oil and its fractions, whether or not refined, but not chemically modified", "Huile de soja et ses fractions, même raffinées, non chimiquement modifiées", "", "26"
    AddP F_SOJ, "2304", "Oilcake and other solid residues, whether or not ground or in the form of pellets, resulting from the extraction of soya-bean oil", "Tourteaux et autres résidus solides de l'extraction de l'huile de soja", "", "26"
End Sub

Private Sub SeedBois()
    AddP F_BOI, "ex 4401", "Fuel wood, in logs, in billets, in twigs, in faggots or in similar forms; wood in chips or particles; sawdust and wood waste and scrap, whether or not agglomerated in logs, briquettes, pellets or similar forms", "Bois de chauffage en rondins, bûches, ramilles, fagots ; bois en plaquettes ou particules ; sciures, déchets et débris de bois, même agglomérés", "WP", "26"
    AddP F_BOI, "ex 4402", "Wood charcoal (including shell or nut charcoal), whether or not agglomerated", "Charbon de bois (y compris de coques ou de noix), même aggloméré", "", "26"
    AddP F_BOI, "ex 4403", "Wood in the rough, whether or not stripped of bark or sapwood, or roughly squared", "Bois bruts, même écorcés, désaubiérés ou équarris", "U", "26"
    AddP F_BOI, "ex 4404", "Hoopwood; split poles; piles, pickets and stakes of wood, pointed but not sawn lengthwise; wooden sticks, roughly trimmed but not turned, bent or otherwise worked, suitable for the manufacture of walking sticks, umbrellas, tool handles or the like; chipwood and the like", "Échalas fendus ; pieux et piquets en bois appointés ; bâtons simplement dégrossis ; bois en éclisses et similaires", "U", "26"
    AddP F_BOI, "ex 4405", "Wood wool; wood flour", "Laine de bois ; farine de bois", "P", "26"
    AddP F_BOI, "ex 4406", "Railway or tramway sleepers (cross-ties) of wood", "Traverses en bois pour voies ferrées ou similaires", "U", "26"
    AddP F_BOI, "ex 4407", "Wood sawn or chipped lengthwise, sliced or peeled, whether or not planed, sanded or end-jointed, of a thickness exceeding 6 mm", "Bois sciés ou dédossés longitudinalement, tranchés ou déroulés, même rabotés, poncés ou collés en bout, d'une épaisseur supérieure à 6 mm", "U", "26"
    AddP F_BOI, "ex 4408", "Sheets for veneering (including those obtained by slicing laminated wood), for plywood or for other similar laminated wood and other wood, sawn lengthwise, sliced or peeled, whether or not planed, sanded, spliced or end-jointed, of a thickness not exceeding 6 mm", "Feuilles pour placage et contreplaqués et autres bois sciés longitudinalement, tranchés ou déroulés, d'une épaisseur n'excédant pas 6 mm", "", "26"
    AddP F_BOI, "ex 4409", "Wood (including strips and friezes for parquet flooring, not assembled) continuously shaped (tongued, grooved, rebated, chamfered, V-jointed, beaded, moulded, rounded or the like) along any of its edges, ends or faces, whether or not planed, sanded or end-jointed", "Bois profilés (rainurés, bouvetés, feuillurés, chanfreinés, moulurés, arrondis, etc.) le long de leurs rives, extrémités ou faces", "U", "26"
    AddP F_BOI, "ex 4410", "Particle board, oriented strand board (OSB) and similar board (for example, waferboard) of wood or other ligneous materials, whether or not agglomerated with resins or other organic binding substances", "Panneaux de particules, panneaux OSB et similaires, en bois ou autres matières ligneuses", "U", "26"
    AddP F_BOI, "ex 4411", "Fibreboard of wood or other ligneous materials, whether or not bonded with resins or other organic substances", "Panneaux de fibres de bois ou d'autres matières ligneuses", "U", "26"
    AddP F_BOI, "ex 4412", "Plywood, veneered panels and similar laminated wood", "Bois contreplaqués, bois plaqués et bois stratifiés similaires", "U", "26"
    AddP F_BOI, "ex 4413", "Densified wood, in blocks, plates, strips or profile shapes", "Bois densifiés, en blocs, planches, lames ou profilés", "U", "26"
    AddP F_BOI, "ex 4414", "Wooden frames for paintings, photographs, mirrors or similar objects", "Cadres en bois pour tableaux, photographies, miroirs ou objets similaires", "U", "26"
    AddP F_BOI, "ex 4415", "Packing cases, boxes, crates, drums and similar packings, of wood; cable-drums of wood; pallets, box pallets and other load boards, of wood; pallet collars of wood", "Caisses, boîtes, cageots, tambours et emballages similaires en bois ; tambours pour câbles ; palettes, palettes-caisses et autres plateaux de chargement ; rehausses de palettes", "UPR", "26"
    AddP F_BOI, "ex 4416", "Casks, barrels, vats, tubs and other coopers' products and parts thereof, of wood, including staves", "Fûts, cuves, baquets et autres ouvrages de tonnellerie et leurs parties, en bois, y compris merrains", "UPR", "26"
    AddP F_BOI, "ex 4417", "Tools, tool bodies, tool handles, broom or brush bodies and handles, of wood; boot or shoe lasts and trees, of wood", "Outils, montures et manches d'outils, de balais ou de brosses, en bois ; formes, embauchoirs et tendeurs pour chaussures, en bois", "U", "26"
    AddP F_BOI, "ex 4418", "Builders' joinery and carpentry of wood, including cellular wood panels, assembled flooring panels, shingles and shakes", "Ouvrages de menuiserie et de charpente pour construction, en bois, y compris panneaux cellulaires, parquets assemblés, bardeaux", "U", "26"
    AddP F_BOI, "ex 4419", "Tableware and kitchenware, of wood", "Articles en bois pour la table ou la cuisine", "U", "26"
    AddP F_BOI, "ex 4420", "Wood marquetry and inlaid wood; caskets and cases for jewellery or cutlery, and similar articles, of wood; statuettes and other ornaments, of wood; wooden articles of furniture not falling in Chapter 94", "Bois marquetés ou incrustés ; coffrets, écrins et similaires en bois ; statuettes et objets d'ornement en bois ; articles d'ameublement en bois non repris au chapitre 94", "U", "26"
    AddP F_BOI, "ex 4421", "Other articles of wood", "Autres ouvrages en bois", "U", "26"
    AddP F_BOI, "ex 47", "Pulp of wood", "Pâtes de bois", "UV", "26"
    AddP F_BOI, "ex 48", "Paper and Paperboard: Articles of paper pulp, of paper or of paperboard", "Papiers et cartons ; ouvrages en pâte de cellulose, en papier ou en carton", "WUVPRC", "26"
    AddP F_BOI, "ex 9401 31 00", "Swivel seats with variable height adjustment, of wood", "Sièges pivotants à hauteur réglable, en bois", "U", "26"
    AddP F_BOI, "ex 9401 41 00", "Seats other than garden seats or camping equipment, convertible into beds, of wood", "Sièges transformables en lits (autres que de jardin ou de camping), en bois", "U", "26"
    AddP F_BOI, "ex 9401 61 00", "Other seats, with wooden frames, upholstered", "Autres sièges, avec bâti en bois, rembourrés", "U", "26"
    AddP F_BOI, "ex 9401 69 00", "Other seats, with wooden frames, other than upholstered", "Autres sièges, avec bâti en bois, non rembourrés", "U", "26"
    AddP F_BOI, "ex 9401 80 00", "Other seats, of wood", "Autres sièges, en bois", "U", "26"
    AddP F_BOI, "ex 9401 91 90", "Other parts of seats, of wood", "Autres parties de sièges, en bois", "U", "26"
    AddP F_BOI, "ex 9403 30 , ex 9403 40 , ex 9403 50 , ex 9403 60 and ex 9403 91", "Wooden furniture, and parts thereof", "Meubles en bois et leurs parties", "U", "26", _
         "Ligne groupée dans la source : cinq sous-positions (9403 30, 40, 50, 60 et 91), non scindée."
    AddP F_BOI, "ex 9406 10 00", "Prefabricated buildings of wood", "Constructions préfabriquées en bois", "U", "26"
End Sub

Private Sub SeedDocs()
    AddD "C716", "Déclaration", "Déclaration de diligence raisonnée, présentée pour les importations/exportations conformément à l'article 3 du règlement (UE) 2023/1115 relatif à la déforestation et à la dégradation des forêts.", _
         "À renseigner quand une déclaration de diligence raisonnée (DDR) a été déposée dans TRACES : sa référence est obtenue avant la mise en libre pratique ou l'exportation.", "IE", _
         "Référence de DDR obtenue au préalable (Doc 1, étape 3)."
    AddD "C717", "Déclaration", "Identifiant de la déclaration simplifiée soumise pour les importations/exportations par des micros ou petits opérateurs primaires (MPOP), ou mise à leur disposition par les États membres dans le système d'information, conformément à l'article 4 bis du règlement (UE) 2023/1115.", _
         "Pour les micro ou petits opérateurs primaires : identifiant de déclaration simplifiée à la place de la référence de DDR.", "IE", _
         "Opérateur MPOP : micro/petite entreprise ou personne physique, établie dans un pays à risque faible, qui produit et met elle-même ses produits sur le marché (Doc 1)."
    AddD "C718", "Déclaration", "Exemption des dispositions du règlement (UE) 2023/1115 en cas d'exportation ou de réimportation d'un produit mis sur le marché de l'UE au cours de la période transitoire allant du 30 juin 2023 jusqu'à la date d'application, conformément à l'article 1er, paragraphe 2 du règlement (UE) 2023/1115.", _
         "Produits mis sur le marché de l'UE pendant la période transitoire : à utiliser avec le numéro conventionnel 99EU9999999999 (Doc 1).", "ER", _
         "Numéro conventionnel 99EU9999999999. Début de période : 30/06/2023 dans l'intitulé, 29/06/2023 dans le texte du Doc 1 (à vérifier)."
    AddD "C720", "Déclaration", "(Uniquement à la réimportation) - Numéro de référence de la déclaration de diligence raisonnable classique, ou identifiant de la déclaration de diligence raisonnable associé au produit concerné, visé à l'article 5, paragraphe 3, point a), du règlement (UE) 2023/1115, fourni par l'opérateur en amont à un opérateur en aval autre qu'une microentreprise ou une petite ou moyenne entreprise, et enregistré dans le système d'information.", _
         "Réimportation : référence de DDR fournie par l'opérateur amont à un opérateur aval enregistré, autre que microentreprise ou PME.", "R", _
         "Uniquement à la réimportation."
    AddD "C725", "Déclaration", "(Uniquement à la réimportation) - Numéro de référence de la déclaration de diligence raisonnée (ou identifiant de la déclaration de diligence raisonnée) associé au produit concerné, visé à l'article 5, paragraphe 3, point a), du règlement (UE) 2023/1115, communiqué par l'opérateur en amont à un opérateur en aval (microentreprise ou petite ou moyenne entreprise) non enregistré dans le système d'information.", _
         "Réimportation : référence de DDR communiquée à un opérateur aval microentreprise ou PME non enregistré.", "R", _
         "Uniquement à la réimportation."
    AddD "Y129", "Libératoire", "Marchandises autres que celles relevant des dispositions du règlement (UE) 2023/1115 relatif à la déforestation et à la dégradation des forêts", _
         "À indiquer quand la nomenclature figure à l'annexe I mais que la marchandise n'est finalement pas soumise au règlement.", "IE", _
         "Le code se choisit selon la situation réelle ; il ne se déduit pas du seul code douanier."
    AddD "Y132", "Libératoire", "Exemption des dispositions du règlement (UE) 2023/1115 (en vertu de l'article 1er, paragraphe 2) pour les produits concernés énumérés à l'annexe I et produits avant le 29 juin 2023.", _
         "Produits listés à l'annexe I qui ont été produits avant le 29/06/2023.", "IE", NO_INFO & " (régime non détaillé par code dans le Doc 1)."
    AddD "Y133", "Libératoire", "Exemption des dispositions du règlement (UE) 2023/1115 pour les produits usagés et d'occasion, pour les déchets (tels que définis à l'article 3, point 1, de la directive 2008/98/CE) et les produits récupérés (déchets et ferraille), les produits dérivés de produits récupérés (déchets et ferraille) ainsi que les marchandises fabriquées à partir de matériaux ayant achevé leur cycle de vie et qui auraient autrement été mis au rebut en tant que déchets (en vertu du deuxième paragraphe explicatif de l'annexe I).", _
         "Produits usagés ou d'occasion, déchets, produits récupérés et leurs dérivés.", "IE", NO_INFO & " (régime non détaillé par code dans le Doc 1)."
    AddD "Y141", "Libératoire", "Exemption pour les opérateurs ou les personnes physiques, tels que définis à l'article 38, paragraphe 3, du règlement (UE) 2023/1115 (personnes physiques ou microentreprises ou petites entreprises, qualifiées comme telles au 31 décembre 2024) et pour lesquels le règlement entrera en vigueur au 30 juin 2027.", _
         "Personnes physiques, micro et petites entreprises dont l'application du règlement débute au 30/06/2027.", "IE", _
         "Qualification au 31/12/2024 ; entrée en vigueur au 30/06/2027."
    AddD "Y142", "Libératoire", "Exemption pour les activités non commerciales liées aux envois de particulier à particulier (C2C) (autres que celles visées aux articles 2, points 15, 15 bis, 15 ter, 19 et 38, du règlement (UE) 2023/1115).", _
         "Envois non commerciaux de particulier à particulier.", "IE", NO_INFO & " (régime non détaillé par code dans le Doc 1)."
    AddD "Y187", "Libératoire", "Exemption pour les échantillons de produits de valeur et de quantité négligeables, qui ne peuvent être consommés ou utilisés qu'en vue de solliciter des commandes de marchandises, ainsi que pour les produits destinés à faire l'objet d'examens, d'analyses ou d'essais (note (5) a) et b) du tableau figurant à l'annexe I du règlement (UE) 2023/1115).", _
         "Échantillons de valeur et quantité négligeables ; produits destinés à examens, analyses ou essais.", "IE", _
         "Voir la note (5) a) et b) de l'annexe I."
    AddD "Y188", "Libératoire", "(Uniquement à l'exportation) - Exemption pour les micros, petites et moyennes entreprises en aval (non enregistrées dans le système d'information) (articles 2, paragraphe 15 b), et 6, paragraphe 4, du règlement (UE) 2023/1115)", _
         "Exportation : opérateurs aval micro, petites ou moyennes entreprises non enregistrés dans le système d'information.", "E", _
         "Uniquement à l'exportation."
    AddD "Y190", "Libératoire", "Exemption pour les matériaux d'emballage et les contenants d'emballage à usage unique utilisés exclusivement pour soutenir, protéger ou transporter un autre produit mis sur le marché ou exporté et présenté avec ce produit, ainsi que pour les matériaux d'emballage et les contenants d'emballage manifestement adaptés à un usage répété et utilisés exclusivement pour soutenir, protéger ou transporter un autre produit mis sur le marché ou exporté et présenté avec ce produit (à compter du moment où ils sont utilisés à cette fin), lorsque cela est spécifiquement mentionné à l'annexe I du règlement (UE) 2023/1115.", _
         "Emballages servant uniquement à soutenir, protéger ou transporter un autre produit, selon la mention de l'annexe I.", "IE", _
         "Uniquement lorsque la mention figure à l'annexe I pour la ligne concernée."
    AddD "Y191", "Libératoire", "Exemption pour les produits dans la mesure où ils sont utilisés dans la fabrication de médicaments à usage humain ou vétérinaire relevant du champ d'application de la directive 2001/83/CE, du règlement (CE) n° 726/2004 ou du règlement (UE) 2019/6, ainsi que pour la correspondance et les supports de marketing et d'information accompagnant exclusivement un autre produit mis sur le marché ou exporté, ou fourni gratuitement à des fins de marketing ou d'information lorsque cela est spécifiquement mentionné à l'annexe I du règlement (UE) 2023/1115.", _
         "Produits utilisés pour fabriquer des médicaments ; correspondance et supports marketing accompagnant un autre produit, selon la mention de l'annexe I.", "IE", _
         "Uniquement lorsque la mention figure à l'annexe I pour la ligne concernée."
    AddD "Y196", "Libératoire", "(Uniquement à l'exportation) - Exemption pour les opérateurs en aval autres que les micros, petites et moyennes entreprises (enregistrés dans le système d'information) (articles 2, point 15 b), et 26, paragraphe 4, du règlement (UE) 2023/1115).", _
         "Exportation : opérateurs aval autres que micro, petites et moyennes entreprises, enregistrés dans le système d'information.", "E", _
         "Uniquement à l'exportation."
End Sub

Private Sub SeedSyn()
    AddS "cafe", "coffee": AddS "chocolat", "chocolate cocoa": AddS "cacao", "cocoa"
    AddS "pneu", "tyres tyre": AddS "pneus", "tyres tyre": AddS "pneumatique", "tyres tyre": AddS "pneumatiques", "tyres tyre"
    AddS "bois", "wood": AddS "scie", "sawn": AddS "meuble", "furniture": AddS "meubles", "furniture"
    AddS "palme", "palm": AddS "caoutchouc", "rubber": AddS "boeuf", "cattle": AddS "bovin", "cattle"
    AddS "viande", "meat": AddS "soja", "soya": AddS "huile", "oil": AddS "beurre", "butter"
    AddS "poudre", "powder": AddS "papier", "paper": AddS "carton", "paperboard": AddS "charbon", "charcoal"
    AddS "savon", "soap": AddS "contreplaque", "plywood": AddS "panneau", "board": AddS "palette", "pallets"
    AddS "sciure", "sawdust": AddS "abats", "offal": AddS "langue", "tongues": AddS "foie", "livers"
    AddS "tourteau", "oilcake": AddS "graisse", "fat": AddS "granule", "pellets"
    AddS "chaise", "seats": AddS "siege", "seats": AddS "fauteuil", "seats"
End Sub

