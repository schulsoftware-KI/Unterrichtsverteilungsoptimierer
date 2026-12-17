Attribute VB_Name = "mLehrerBestand"
Option Explicit

'==============================================================================
' Bestand je Lehrer aus der KlassenUV in die Lehrerliste schreiben
'
'  - Summiert in "KlassenUV" die Spalte "Wert =" je Lehrer.
'  - Schreibt das Ergebnis in die Spalte "Wert Bestand" rechts neben
'    "Soll-Anrechnungen" in der Lehrerliste.
'  - Rechts daneben entsteht "Bilanz Bestand" = Wert Bestand - Soll-Anrechnungen
'    (Ueberlast positiv, Unterlast negativ) als Formel.
'  - Gibt es die beiden Spalten schon, werden sie nur neu befuellt
'    (das Makro kann also beliebig oft laufen).
'
'  Hinweis: Die Spaltenueberschriften duerfen die Woerter "Ueberlast" oder
'  "Unterlast" NICHT enthalten, sonst liest der UV-Optimierer diese Spalten
'  statt MaxUeberlast / MaxUnterlast.
'==============================================================================

Private Const BLATT_LL As String = "Lehrerliste"
Private Const BLATT_UV As String = "KlassenUV"
Private Const KOPF_BESTAND As String = "Wert Bestand"
Private Const KOPF_BILANZ As String = "Bilanz Bestand"

Public Sub Lehrerliste_BestandEintragen()
    Dim wsLL As Worksheet, wsUV As Worksheet
    Dim calcAlt As XlCalculation

    On Error GoTo Fehler

    Set wsLL = LBB_Blatt(BLATT_LL)
    Set wsUV = LBB_Blatt(BLATT_UV)
    If wsLL Is Nothing Or wsUV Is Nothing Then Exit Sub

    '--- Spalten finden ------------------------------------------------------
    Dim cName As Long, cSoll As Long, cUVLe As Long, cUVWert As Long
    cName = LBB_Spalte(wsLL, "Name", True)
    cSoll = LBB_Spalte(wsLL, "Soll-Anrechnungen", True)
    cUVLe = LBB_Spalte(wsUV, "Lehrer", True)
    cUVWert = LBB_Spalte(wsUV, "Wert =", True)
    If cName = 0 Or cSoll = 0 Or cUVLe = 0 Or cUVWert = 0 Then Exit Sub

    '--- Bestand je Lehrer aus KlassenUV summieren --------------------------
    Dim best As Object: Set best = CreateObject("Scripting.Dictionary")
    best.CompareMode = vbTextCompare
    Dim r As Long, lastR As Long, le As String, w As Double
    Dim teile As Variant, i As Long
    lastR = wsUV.Cells(wsUV.Rows.Count, cUVLe).End(xlUp).Row
    For r = 2 To lastR
        w = LBB_Zahl(wsUV.Cells(r, cUVWert).Value)
        If w <> 0 Then
            teile = Split(CStr(wsUV.Cells(r, cUVLe).Value), ",")
            For i = LBound(teile) To UBound(teile)
                le = Trim$(teile(i))
                If le <> "" And le <> "?" Then best(le) = best(le) + w
            Next i
        End If
    Next r

    calcAlt = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    '--- Zielspalten anlegen oder wiederverwenden ---------------------------
    Dim cBest As Long, cBil As Long
    cBest = LBB_Spalte(wsLL, KOPF_BESTAND, False)
    cBil = LBB_Spalte(wsLL, KOPF_BILANZ, False)

    If cBest = 0 Then
        wsLL.Columns(cSoll + 1).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
        cBest = cSoll + 1
        wsLL.Cells(1, cBest).Value = KOPF_BESTAND
        If cBil >= cBest Then cBil = cBil + 1
    End If
    If cBil = 0 Then
        wsLL.Columns(cBest + 1).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
        cBil = cBest + 1
        wsLL.Cells(1, cBil).Value = KOPF_BILANZ
    End If
    wsLL.Cells(1, cBest).Font.Bold = wsLL.Cells(1, cSoll).Font.Bold
    wsLL.Cells(1, cBil).Font.Bold = wsLL.Cells(1, cSoll).Font.Bold

    '--- Datenbereich (bis vor SUMME) ---------------------------------------
    Dim summeRow As Long, letzte As Long
    lastR = wsLL.Cells(wsLL.Rows.Count, cName).End(xlUp).Row
    For r = lastR To 2 Step -1
        If StrComp(Trim$(CStr(wsLL.Cells(r, cName).Value)), "SUMME", vbTextCompare) = 0 Then
            summeRow = r
            Exit For
        End If
    Next r
    If summeRow > 0 Then letzte = summeRow - 1 Else letzte = lastR
    If letzte < 2 Then GoTo Ende

    Dim spSoll As String, spBest As String
    spSoll = LBB_Buchstabe(wsLL, cSoll)
    spBest = LBB_Buchstabe(wsLL, cBest)

    Dim inListe As Object: Set inListe = CreateObject("Scripting.Dictionary")
    inListe.CompareMode = vbTextCompare
    Dim ohneBestand As Long, sumUeber As Double, sumUnter As Double
    Dim nUeber As Long, nUnter As Long, bil As Double, soll As Double

    wsLL.Range(wsLL.Cells(2, cBest), wsLL.Cells(letzte, cBil)).ClearContents

    For r = 2 To letzte
        le = Trim$(CStr(wsLL.Cells(r, cName).Value))
        If le <> "" Then
            inListe(le) = True
            w = 0
            If best.Exists(le) Then w = Round(best(le), 3) Else ohneBestand = ohneBestand + 1
            wsLL.Cells(r, cBest).Value = w
            wsLL.Cells(r, cBil).Formula = "=" & spBest & r & "-" & spSoll & r

            soll = LBB_Zahl(wsLL.Cells(r, cSoll).Value)
            bil = Round(w - soll, 3)
            If bil > 0 Then nUeber = nUeber + 1: sumUeber = sumUeber + bil
            If bil < 0 Then nUnter = nUnter + 1: sumUnter = sumUnter + bil
        End If
    Next r

    ' Summen in der SUMME-Zeile
    If summeRow > 0 Then
        wsLL.Cells(summeRow, cBest).Formula = "=SUM(" & spBest & "2:" & spBest & letzte & ")"
        wsLL.Cells(summeRow, cBil).Formula = "=SUM(" & LBB_Buchstabe(wsLL, cBil) & "2:" & _
                                             LBB_Buchstabe(wsLL, cBil) & letzte & ")"
    End If

    '--- Formatierung -------------------------------------------------------
    Dim rngBest As Range, rngBil As Range
    Set rngBest = wsLL.Range(wsLL.Cells(2, cBest), wsLL.Cells(IIf(summeRow > 0, summeRow, letzte), cBest))
    Set rngBil = wsLL.Range(wsLL.Cells(2, cBil), wsLL.Cells(IIf(summeRow > 0, summeRow, letzte), cBil))
    rngBest.NumberFormat = "0.00"
    rngBil.NumberFormat = "+0.00;-0.00;0.00"

    Dim rngBilDaten As Range
    Set rngBilDaten = wsLL.Range(wsLL.Cells(2, cBil), wsLL.Cells(letzte, cBil))
    rngBil.FormatConditions.Delete
    With rngBilDaten.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=0")
        .Interior.Color = RGB(255, 199, 206)      ' Ueberlast: rot
        .Font.Color = RGB(156, 0, 6)
    End With
    With rngBilDaten.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="=0")
        .Interior.Color = RGB(221, 235, 247)      ' Unterlast: blau
        .Font.Color = RGB(31, 78, 121)
    End With
    wsLL.Columns(cBest).ColumnWidth = 13
    wsLL.Columns(cBil).ColumnWidth = 14

    '--- Lehrer in KlassenUV, die nicht in der Lehrerliste stehen -----------
    Dim fehlt As String, nFehlt As Long, k As Variant
    For Each k In best.Keys
        If Not inListe.Exists(k) Then
            nFehlt = nFehlt + 1
            If nFehlt <= 20 Then fehlt = fehlt & IIf(fehlt = "", "", ", ") & k & " (" & Format(best(k), "0.00") & ")"
        End If
    Next k

Ende:
    Application.Calculation = calcAlt
    Application.ScreenUpdating = True

    Dim txt As String
    txt = "Bestand aus der KlassenUV eingetragen." & vbLf & vbLf & _
          "Ueberlast: " & nUeber & " Lehrer, zusammen " & Format(sumUeber, "+0.00") & " WSt" & vbLf & _
          "Unterlast: " & nUnter & " Lehrer, zusammen " & Format(sumUnter, "0.00") & " WSt" & vbLf & _
          "Ohne Unterricht in der KlassenUV: " & ohneBestand & " Lehrer"
    If nFehlt > 0 Then
        txt = txt & vbLf & vbLf & "In der KlassenUV, aber nicht in der Lehrerliste (" & nFehlt & "):" & vbLf & fehlt & _
              IIf(nFehlt > 20, ", ...", "")
    End If
    MsgBox txt, vbInformation, "Bestand eintragen"
    Exit Sub

Fehler:
    Application.ScreenUpdating = True
    If calcAlt <> 0 Then Application.Calculation = calcAlt
    MsgBox "Fehler: " & Err.Description, vbCritical, "Bestand eintragen"
End Sub

'------------------------------------------------------------------------------
' Hilfsfunktionen (Praefix LBB_, damit es keine Namenskonflikte gibt)
'------------------------------------------------------------------------------
Private Function LBB_Blatt(ByVal nm As String) As Worksheet
    On Error Resume Next
    Set LBB_Blatt = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If LBB_Blatt Is Nothing Then MsgBox "Blatt '" & nm & "' wurde nicht gefunden.", vbExclamation
End Function

Private Function LBB_Spalte(ws As Worksheet, ByVal kopf As String, ByVal pflicht As Boolean) As Long
    Dim c As Long, lastC As Long
    lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value)), kopf, vbTextCompare) = 0 Then
            LBB_Spalte = c
            Exit Function
        End If
    Next c
    If pflicht Then MsgBox "Spalte '" & kopf & "' wurde im Blatt '" & ws.Name & "' nicht gefunden.", vbExclamation
End Function

Private Function LBB_Buchstabe(ws As Worksheet, ByVal c As Long) As String
    LBB_Buchstabe = Split(ws.Cells(1, c).Address(True, False), "$")(0)
End Function

Private Function LBB_Zahl(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If Trim$(CStr(v)) = "" Then Exit Function
    If IsNumeric(v) Then LBB_Zahl = CDbl(v)
End Function
