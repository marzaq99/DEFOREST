Attribute VB_Name = "modRDUE_Export"
Option Explicit

'=====================================================================
' modRDUE_Export : presse-papiers, export des résultats, impression
'=====================================================================
Public Sub CopyText(ByVal s As String)
    Dim d As MSForms.DataObject
    On Error GoTo EH
    Set d = New MSForms.DataObject
    d.SetText s
    d.PutInClipboard
    Exit Sub
EH:
    MsgBox "Copie impossible : " & Err.Description, vbExclamation, "RDUE"
End Sub

' Exporte les résultats courants vers une nouvelle feuille visible
Public Sub ExportResults(ByRef hits() As Long, ByVal n As Long)
    Dim ws As Worksheet, v() As Variant, i As Long, ix As Long, hdr As Variant
    If n < 1 Then MsgBox "Aucun résultat à exporter.", vbInformation, "RDUE": Exit Sub
    On Error GoTo EH
    Application.ScreenUpdating = False
    ReDim v(1 To n, 1 To 8)
    For i = 1 To n
        ix = hits(i)
        v(i, 1) = gProd(ix, P_FAM): v(i, 2) = gProd(ix, P_CODE): v(i, 3) = gProd(ix, P_EX)
        v(i, 4) = gProd(ix, P_EN): v(i, 5) = gProd(ix, P_FR): v(i, 6) = gProd(ix, P_EXCL)
        v(i, 7) = gProd(ix, P_DATE): v(i, 8) = gProd(ix, P_PART)
    Next i

    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = "RDUE_" & Format$(Now, "yymmdd_hhmmss")
    ws.Range("A:H").NumberFormat = "@"          ' conserve les zéros (0901) et les dates en texte
    hdr = Array("Matière première", "Code", "Mention EX", "Désignation (EN, annexe I)", _
                "Désignation (FR, traduction indicative)", "Exclusions", "Date d'application", "Particularités")
    ws.Range("A1").Resize(1, 8).Value = hdr
    ws.Range("A2").Resize(n, 8).Value = v
    With ws.Range("A1").Resize(1, 8)
        .Font.bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = COL_NAVY
    End With
    ws.Columns(1).ColumnWidth = 16: ws.Columns(2).ColumnWidth = 22: ws.Columns(3).ColumnWidth = 10
    ws.Columns(4).ColumnWidth = 55: ws.Columns(5).ColumnWidth = 55: ws.Columns(6).ColumnWidth = 60
    ws.Columns(7).ColumnWidth = 16: ws.Columns(8).ColumnWidth = 45
    With ws.Range("A1").Resize(n + 1, 8)
        .WrapText = True: .VerticalAlignment = xlTop
    End With
    ws.Cells(n + 3, 1).Value = "Source : " & SRC_REF & " - traductions françaises indicatives, non officielles."
    ws.Range("A1").Resize(n + 1, 8).AutoFilter
    ws.Rows.AutoFit
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "Export impossible : " & Err.Description, vbExclamation, "RDUE"
End Sub

' Impression de la fiche via une feuille temporaire (aperçu avant impression)
Public Sub PrintFiche(ByVal ix As Long)
    Dim ws As Worksheet, ln As Variant, i As Long, prev As Object
    On Error GoTo EH
    Set prev = ActiveSheet
    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Columns(1).NumberFormat = "@"
    ln = Split(FicheFull(ix), vbCrLf)
    For i = 0 To UBound(ln)
        ws.Cells(i + 1, 1).Value = " " & ln(i)
    Next i
    With ws.Columns(1)
        .ColumnWidth = 110: .WrapText = True: .VerticalAlignment = xlTop
        .Font.Name = "Calibri": .Font.Size = 10
    End With
    ws.Rows(1).Font.bold = True: ws.Rows(1).Font.Size = 13
    ws.Rows.AutoFit
    With ws.PageSetup
        .Orientation = xlPortrait: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
    End With
    Application.ScreenUpdating = True
    ws.PrintPreview
Clean:
    On Error Resume Next
    Application.DisplayAlerts = False
    ws.Delete
    prev.Activate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    MsgBox "Impression impossible : " & Err.Description, vbExclamation, "RDUE"
    Resume Clean
End Sub

