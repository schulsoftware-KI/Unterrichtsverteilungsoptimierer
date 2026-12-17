Attribute VB_Name = "UV_Vergleich"
Option Explicit

' ==========================================================================
' UV-Vergleich: Untis-Unterrichtsverteilung (Standard: Blatt "KlassenUV_Untis",
' die Sicherung von "KlassenUV"; fehlt sie, "KlassenUV") gegen die
' Loesungen im Blatt "Klassen" (Spalten Lehrer (L1) ... Lehrer (L4)).
'
' Makro UV_Vergleich_Erstellen erzeugt:
'   Blatt "UV_Vergleich"         Legende + Zaehlung je Loesung und die Tabelle
'                                "tblUVVergleich": ein Eintrag je Klasse/Fach,
'                                Loesungsspalten farblich nach Status markiert.
'   Blatt "UV_Vergleich_Lehrer"  Tabelle "tblUVLehrer": je Lehrkraft und Eintrag
'                                bleibt / neu / abgegeben, daneben die Bilanz
'                                "tblUVLehrerBilanz" (Soll, Wert vorher/nachher).
' Alle Tabellen sind Excel-Tabellen mit Filterpfeilen. Sortieren nach Lehrern,
' Klassen oder Faechern: Knoepfe auf den Blaettern bzw. die Makros
' UV_Vergleich_NachLehrer, UV_Vergleich_NachKlasse, UV_Vergleich_NachFach.
'
' Zuordnung: Wie beim Makro "Untisimport nach Klassen" werden Klassenangaben
' an Leerzeichen und Semikolon getrennt (Komma bleibt eine Klasse), Zeilen mit
' "i" in "Ignore (i)" uebersprungen und WSt/Wert anteilig verteilt. Innerhalb
' gleicher Klasse + gleichem Fach werden die Eintraege zuerst ueber die
' fixierte Lehrkraft, dann ueber die Lehrkraft der gewaehlten Loesung und
' zuletzt der Reihe nach gepaart. Was danach ohne Partner bleibt, wird noch
' ueber gleiches Fach und eine Klasse aus derselben Untis-Klassenangabe
' gepaart (z. B. Untis "AG 7", in "Klassen" zweimal "AG").
' ==========================================================================

Private Const BLATT_KLASSEN As String = "Klassen"
Private Const BLATT_LEHRERLISTE As String = "Lehrerliste"
Private Const BLATT_VERGLEICH As String = "UV_Vergleich"
Private Const BLATT_LEHRER As String = "UV_Vergleich_Lehrer"
Private Const TBL_VERGLEICH As String = "tblUVVergleich"
Private Const TBL_LEHRER As String = "tblUVLehrer"
Private Const TBL_BILANZ As String = "tblUVLehrerBilanz"
Private Const KEIN As String = "?"
Private Const TABELLE_START As Long = 15   ' Kopfzeile von tblUVVergleich

Private Const ST_GLEICH As String = "gleich"
Private Const ST_GEAENDERT As String = "geändert"
Private Const ST_NEU As String = "neu besetzt"
Private Const ST_UNBESETZT As String = "unbesetzt"
Private Const ST_OFFEN As String = "offen"
Private Const ST_NUR_UV As String = "nur Untis"
Private Const ST_NUR_KL As String = "nur Klassen"

Private Const AE_BLEIBT As String = "bleibt"
Private Const AE_NEU As String = "neu"
Private Const AE_ABGEGEBEN As String = "abgegeben"

' ---- Eintraege aus dem Untis-Blatt ----
Private nU As Long
Private uKlasse() As String, uFach() As String, uLehrer() As String
Private uWst() As Double, uWert() As Double, uZeile() As Long
Private uKlRoh() As String              ' Klassenangabe der Untis-Zeile

' ---- Eintraege aus "Klassen" ----
Private nK As Long
Private kKlasse() As String, kFach() As String, kFix() As String
Private kWst() As Double, kWert() As Double, kZeile() As Long
Private kL() As String                  ' (1 To nK, 1 To 4)
Private loesVorhanden(1 To 4) As Boolean

' ---- Paare (0 = kein Partner) ----
Private nP As Long
Private pU() As Long, pK() As Long

' ==========================================================================
' Oeffentliche Makros
' ==========================================================================
Public Sub UV_Vergleich_Erstellen()
    Dim quelle As String, eingabe As String, liste As String
    Dim sel As Long, s As Long, alteBerechnung As Long
    Dim wsUV As Worksheet, wsK As Worksheet, vorschlag As String

    vorschlag = "KlassenUV_Untis"
    If BlattOderNichts(vorschlag) Is Nothing Then vorschlag = "KlassenUV"
    quelle = InputBox("Mit welchem Blatt sollen die Lösungen verglichen werden?" & vbCrLf & _
                      "(Untis-Tabelle ""Unterricht-Alle"" im Aufbau von KlassenUV, " & _
                      "mit allen Lehrkräften)", "UV-Vergleich", vorschlag)
    If quelle = "" Then Exit Sub
    Set wsUV = BlattOderNichts(quelle)
    If wsUV Is Nothing Then MsgBox "Blatt """ & quelle & """ fehlt.", vbCritical: Exit Sub
    Set wsK = BlattOderNichts(BLATT_KLASSEN)
    If wsK Is Nothing Then MsgBox "Blatt """ & BLATT_KLASSEN & """ fehlt.", vbCritical: Exit Sub

    If Not LiesUntis(wsUV) Then Exit Sub
    If Not LiesKlassen(wsK) Then Exit Sub
    If nU + nK = 0 Then MsgBox "Keine Einträge gefunden.", vbExclamation: Exit Sub

    liste = ""
    For s = 1 To 4
        If loesVorhanden(s) Then liste = liste & IIf(liste = "", "", ", ") & s
    Next s
    If liste = "" Then
        MsgBox "Im Blatt ""Klassen"" steht noch keine Lösung (Spalten Lehrer (L1) bis (L4) " & _
               "enthalten nur ""?""). Bitte zuerst optimieren.", vbExclamation
        Exit Sub
    End If

    eingabe = InputBox("Welche Lösung soll in der Lehrersicht verglichen werden?" & vbCrLf & _
                       "Vorhanden: " & liste, "UV-Vergleich", Left$(liste, 1))
    If eingabe = "" Then Exit Sub
    If Not IsNumeric(eingabe) Then MsgBox "Bitte eine Zahl von 1 bis 4 eingeben.", vbExclamation: Exit Sub
    sel = CLng(eingabe)
    If sel < 1 Or sel > 4 Then MsgBox "Bitte eine Zahl von 1 bis 4 eingeben.", vbExclamation: Exit Sub
    If Not loesVorhanden(sel) Then MsgBox "Lösung " & sel & " ist nicht vorhanden.", vbExclamation: Exit Sub

    alteBerechnung = Application.Calculation
    On Error GoTo Fehler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "UV-Vergleich: Einträge zuordnen ..."

    PaareBilden sel
    Application.StatusBar = "UV-Vergleich: Tabellen schreiben ..."
    SchreibeVergleich wsUV.Name, sel, wsK
    SchreibeLehrersicht wsUV.Name, sel

    Application.StatusBar = False
    Application.Calculation = alteBerechnung
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(BLATT_VERGLEICH).Activate
    MsgBox "UV-Vergleich erstellt: " & nP & " Einträge." & vbCrLf & _
           "Blätter """ & BLATT_VERGLEICH & """ und """ & BLATT_LEHRER & """.", vbInformation
    Exit Sub

Fehler:
    Application.StatusBar = False
    Application.Calculation = alteBerechnung
    Application.ScreenUpdating = True
    MsgBox "Fehler beim UV-Vergleich: " & Err.Description, vbCritical
End Sub

Public Sub UV_Vergleich_NachLehrer()
    SortiereTabelle TBL_LEHRER, "Lehrer", "Änderung", "Klasse", "Fach"
    SortiereTabelle TBL_BILANZ, "Lehrer"
    SortiereTabelle TBL_VERGLEICH, "Lehrer Untis", "Klasse", "Fach"
End Sub

Public Sub UV_Vergleich_NachKlasse()
    SortiereTabelle TBL_VERGLEICH, "Klasse", "Fach"
    SortiereTabelle TBL_LEHRER, "Klasse", "Fach", "Lehrer"
End Sub

Public Sub UV_Vergleich_NachFach()
    SortiereTabelle TBL_VERGLEICH, "Fach", "Klasse"
    SortiereTabelle TBL_LEHRER, "Fach", "Klasse", "Lehrer"
End Sub

' ==========================================================================
' Einlesen
' ==========================================================================
Private Function LiesUntis(ws As Worksheet) As Boolean
    Dim hRow As Long, r As Long, c As Long, lastR As Long, lastC As Long
    Dim cW As Long, cWert As Long, cL As Long, cF As Long, cK As Long, cI As Long
    Dim h As String, kr As String, fV As String, lV As String
    Dim wV As Double, wertV As Double, klA() As String, ki As Long, nKl As Long, kap As Long

    For r = 1 To 10
        For c = 1 To 30
            h = Trim$(CStr(ws.Cells(r, c).Value))
            If h = "U-Nr" Or h = "Wst" Or h = "Lehrer" Then hRow = r: Exit For
        Next c
        If hRow > 0 Then Exit For
    Next r
    If hRow = 0 Then
        MsgBox "In """ & ws.Name & """ wurde keine Kopfzeile (U-Nr / Wst / Lehrer) gefunden.", vbCritical
        Exit Function
    End If

    lastC = ws.Cells(hRow, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        Select Case NormKopf(ws.Cells(hRow, c).Value)
            Case "wst": cW = c
            Case "wert=", "wert": cWert = c
            Case "lehrer": cL = c
            Case "fach": cF = c
            Case "klasse(n)": cK = c
            Case "ignore(i)": cI = c
        End Select
    Next c
    If cF = 0 Or cK = 0 Or cL = 0 Then
        MsgBox "In """ & ws.Name & """ fehlen Spalten (benötigt: Lehrer, Fach, Klasse(n)).", vbCritical
        Exit Function
    End If

    lastR = Application.WorksheetFunction.Max(ws.Cells(ws.Rows.Count, cF).End(xlUp).Row, _
                                              ws.Cells(ws.Rows.Count, cK).End(xlUp).Row)
    kap = (lastR - hRow) * 4 + 10
    ReDim uKlasse(1 To kap): ReDim uFach(1 To kap): ReDim uLehrer(1 To kap)
    ReDim uWst(1 To kap): ReDim uWert(1 To kap): ReDim uZeile(1 To kap)
    ReDim uKlRoh(1 To kap)
    nU = 0

    For r = hRow + 1 To lastR
        If cI > 0 Then
            If LCase$(Trim$(CStr(ws.Cells(r, cI).Value))) = "i" Then GoTo NaechsteZeile
        End If
        kr = Trim$(CStr(ws.Cells(r, cK).Value))
        fV = NormLeer(CStr(ws.Cells(r, cF).Value))
        If kr = "" Or fV = "" Then GoTo NaechsteZeile
        lV = NormLehrer(ws.Cells(r, cL).Value)
        wV = 0: wertV = 0
        If cW > 0 Then
            If IsNumeric(ws.Cells(r, cW).Value) Then wV = CDbl(ws.Cells(r, cW).Value)
        End If
        If cWert > 0 Then
            If IsNumeric(ws.Cells(r, cWert).Value) Then wertV = CDbl(ws.Cells(r, cWert).Value)
        End If

        klA = Split(NormLeer(Replace(kr, ";", " ")), " ")
        nKl = UBound(klA) + 1
        For ki = 0 To UBound(klA)
            If Trim$(klA(ki)) <> "" Then
                nU = nU + 1
                If nU > kap Then
                    kap = kap * 2
                    ReDim Preserve uKlasse(1 To kap): ReDim Preserve uFach(1 To kap)
                    ReDim Preserve uLehrer(1 To kap): ReDim Preserve uWst(1 To kap)
                    ReDim Preserve uWert(1 To kap): ReDim Preserve uZeile(1 To kap)
                    ReDim Preserve uKlRoh(1 To kap)
                End If
                uKlasse(nU) = Trim$(klA(ki))
                uFach(nU) = fV
                uLehrer(nU) = lV
                uWst(nU) = wV / nKl
                uWert(nU) = wertV / nKl
                uZeile(nU) = r
                uKlRoh(nU) = kr
            End If
        Next ki
NaechsteZeile:
    Next r
    LiesUntis = True
End Function

Private Function LiesKlassen(ws As Worksheet) As Boolean
    Dim cK As Long, cF As Long, cW As Long, cFix As Long, cWert As Long
    Dim cL(1 To 4) As Long, r As Long, lastR As Long, s As Long, i As Long
    Dim aktK As String, kV As String, fV As String

    cK = SpalteOderFest(ws, 1, "klasse")
    cF = SpalteOderFest(ws, 2, "fach")
    cW = SpalteOderFest(ws, 3, "wst", "wochenstunden")
    cFix = SpalteOderFest(ws, 6, "fix", "fixiert")
    cWert = SpalteOderFest(ws, 9, "wert", "wertuv")
    cL(1) = SpalteOderFest(ws, 4, "lehrer(l1)", "lehrerl1", "l1")
    cL(2) = SpalteOderFest(ws, 5, "lehrer(l2)", "lehrerl2", "l2")
    cL(3) = SpalteOderFest(ws, 7, "lehrer(l3)", "lehrerl3", "l3")
    cL(4) = SpalteOderFest(ws, 8, "lehrer(l4)", "lehrerl4", "l4")

    lastR = Application.WorksheetFunction.Max(ws.Cells(ws.Rows.Count, cF).End(xlUp).Row, _
                                              ws.Cells(ws.Rows.Count, cK).End(xlUp).Row)
    If lastR < 2 Then
        nK = 0
        For s = 1 To 4: loesVorhanden(s) = False: Next s
        LiesKlassen = True
        Exit Function
    End If

    ReDim kKlasse(1 To lastR): ReDim kFach(1 To lastR): ReDim kFix(1 To lastR)
    ReDim kWst(1 To lastR): ReDim kWert(1 To lastR): ReDim kZeile(1 To lastR)
    ReDim kL(1 To lastR, 1 To 4)
    nK = 0: aktK = ""
    For s = 1 To 4: loesVorhanden(s) = False: Next s

    For r = 2 To lastR
        kV = Trim$(CStr(ws.Cells(r, cK).Value))
        If kV <> "" Then aktK = kV
        fV = NormLeer(CStr(ws.Cells(r, cF).Value))
        If fV <> "" And aktK <> "" Then
            nK = nK + 1
            kKlasse(nK) = aktK
            kFach(nK) = fV
            kFix(nK) = NormLehrer(ws.Cells(r, cFix).Value)
            kWst(nK) = ZahlOderNull(ws.Cells(r, cW).Value)
            kWert(nK) = ZahlOderNull(ws.Cells(r, cWert).Value)
            kZeile(nK) = r
            For s = 1 To 4
                kL(nK, s) = NormLehrer(ws.Cells(r, cL(s)).Value)
                If kL(nK, s) <> KEIN Then loesVorhanden(s) = True
            Next s
        End If
    Next r
    For i = 1 To 4
        If cL(i) = 0 Then loesVorhanden(i) = False
    Next i
    LiesKlassen = True
End Function

' ==========================================================================
' Zuordnung
' ==========================================================================
Private Sub PaareBilden(ByVal sel As Long)
    Dim dicU As Object, dicK As Object, key As Variant, i As Long

    Set dicU = CreateObject("Scripting.Dictionary"): dicU.CompareMode = vbTextCompare
    Set dicK = CreateObject("Scripting.Dictionary"): dicK.CompareMode = vbTextCompare
    For i = 1 To nU
        IndexHinzu dicU, Schluessel(uKlasse(i), uFach(i)), i
    Next i
    For i = 1 To nK
        IndexHinzu dicK, Schluessel(kKlasse(i), kFach(i)), i
    Next i

    ReDim pU(1 To nU + nK + 1): ReDim pK(1 To nU + nK + 1)
    nP = 0
    For Each key In dicU.Keys
        If dicK.Exists(key) Then
            PaareFuerSchluessel dicU(key), dicK(key), sel
        Else
            PaareFuerSchluessel dicU(key), Nothing, sel
        End If
    Next key
    For Each key In dicK.Keys
        If Not dicU.Exists(key) Then PaareFuerSchluessel Nothing, dicK(key), sel
    Next key
    RestePaaren sel
End Sub

Private Sub RestePaaren(ByVal sel As Long)
    ' 4) Eintraege, die nach Klasse + Fach keinen Partner gefunden haben, weil die
    '    Klasse in "Klassen" anders steht als in Untis (z. B. Untis "AG 7", in
    '    "Klassen" zweimal "AG"): gleiches Fach und eine Klasse aus derselben
    '    Untis-Klassenangabe -> doch als Paar werten. Bevorzugt wird dabei
    '    gleiche fixierte Lehrkraft, dann gleiche Lehrkraft der Loesung, dann
    '    gleiche WSt.
    Dim p As Long, q As Long, besterQ As Long, punkte As Long, besterP As Long
    Dim weg() As Boolean, n As Long
    If nP = 0 Then Exit Sub
    ReDim weg(1 To nP)
    For p = 1 To nP
        If pK(p) = 0 And pU(p) > 0 Then
            besterQ = 0: besterP = -1
            For q = 1 To nP
                If Not weg(q) And pU(q) = 0 And pK(q) > 0 Then
                    If StrComp(UCase$(NormLeer(kFach(pK(q)))), UCase$(uFach(pU(p))), vbTextCompare) = 0 Then
                        If KlasseInAngabe(kKlasse(pK(q)), uKlRoh(pU(p))) _
                           Or KlasseInAngabe(uKlasse(pU(p)), kKlasse(pK(q))) Then
                            punkte = 0
                            If kFix(pK(q)) <> KEIN Then
                                If GleicheLehrkraft(kFix(pK(q)), uLehrer(pU(p))) Then punkte = punkte + 4
                            End If
                            If GleicheLehrkraft(kL(pK(q), sel), uLehrer(pU(p))) Then punkte = punkte + 2
                            If Abs(kWst(pK(q)) - uWst(pU(p))) < 0.001 Then punkte = punkte + 1
                            If punkte > besterP Then besterP = punkte: besterQ = q
                        End If
                    End If
                End If
            Next q
            If besterQ > 0 Then
                pK(p) = pK(besterQ)
                weg(besterQ) = True
            End If
        End If
    Next p
    n = 0
    For p = 1 To nP
        If Not weg(p) Then
            n = n + 1
            pU(n) = pU(p): pK(n) = pK(p)
        End If
    Next p
    nP = n
End Sub

Private Function KlasseInAngabe(ByVal klasse As String, ByVal angabe As String) As Boolean
    ' True, wenn "klasse" eine der Klassen in "angabe" ist (getrennt durch
    ' Leerzeichen, Semikolon oder Komma).
    Dim t As Variant
    klasse = UCase$(Trim$(klasse))
    If klasse = "" Then Exit Function
    For Each t In Split(NormLeer(Replace(Replace(angabe, ";", " "), ",", " ")), " ")
        If UCase$(Trim$(CStr(t))) = klasse Then
            KlasseInAngabe = True
            Exit Function
        End If
    Next t
End Function

Private Sub PaareFuerSchluessel(ByVal cu As Object, ByVal ck As Object, ByVal sel As Long)
    Dim na As Long, nb As Long, i As Long, j As Long
    Dim a() As Long, b() As Long, usedA() As Boolean, usedB() As Boolean

    If Not cu Is Nothing Then na = cu.Count
    If Not ck Is Nothing Then nb = ck.Count
    If na > 0 Then
        ReDim a(1 To na): ReDim usedA(1 To na)
        For i = 1 To na: a(i) = cu(i): Next i
    End If
    If nb > 0 Then
        ReDim b(1 To nb): ReDim usedB(1 To nb)
        For j = 1 To nb: b(j) = ck(j): Next j
    End If

    If na > 0 And nb > 0 Then
        ' 1) fixierte Lehrkraft = Lehrkraft in Untis
        For i = 1 To na
            If uLehrer(a(i)) <> KEIN Then
                For j = 1 To nb
                    If Not usedB(j) Then
                        If kFix(b(j)) <> KEIN Then
                            If GleicheLehrkraft(kFix(b(j)), uLehrer(a(i))) Then
                                Paar a(i), b(j): usedA(i) = True: usedB(j) = True
                                Exit For
                            End If
                        End If
                    End If
                Next j
            End If
        Next i
        ' 2) Lehrkraft der gewaehlten Loesung = Lehrkraft in Untis
        For i = 1 To na
            If Not usedA(i) And uLehrer(a(i)) <> KEIN Then
                For j = 1 To nb
                    If Not usedB(j) Then
                        If GleicheLehrkraft(kL(b(j), sel), uLehrer(a(i))) Then
                            Paar a(i), b(j): usedA(i) = True: usedB(j) = True
                            Exit For
                        End If
                    End If
                Next j
            End If
        Next i
        ' 3) Rest der Reihe nach
        For i = 1 To na
            If Not usedA(i) Then
                For j = 1 To nb
                    If Not usedB(j) Then
                        Paar a(i), b(j): usedA(i) = True: usedB(j) = True
                        Exit For
                    End If
                Next j
            End If
        Next i
    End If

    For i = 1 To na
        If Not usedA(i) Then Paar a(i), 0
    Next i
    For j = 1 To nb
        If Not usedB(j) Then Paar 0, b(j)
    Next j
End Sub

Private Sub Paar(ByVal iu As Long, ByVal ik As Long)
    nP = nP + 1
    pU(nP) = iu
    pK(nP) = ik
End Sub

Private Function StatusFuer(ByVal p As Long, ByVal s As Long) As String
    Dim uT As String, sT As String
    If pK(p) = 0 Then StatusFuer = ST_NUR_UV: Exit Function
    If pU(p) = 0 Then StatusFuer = ST_NUR_KL: Exit Function
    uT = uLehrer(pU(p))
    sT = kL(pK(p), s)
    If uT = KEIN And sT = KEIN Then
        StatusFuer = ST_OFFEN
    ElseIf uT = KEIN Then
        StatusFuer = ST_NEU
    ElseIf sT = KEIN Then
        StatusFuer = ST_UNBESETZT
    ElseIf GleicheLehrkraft(uT, sT) Then
        StatusFuer = ST_GLEICH
    Else
        StatusFuer = ST_GEAENDERT
    End If
End Function

' ==========================================================================
' Blatt UV_Vergleich
' ==========================================================================
Private Sub SchreibeVergleich(ByVal quelle As String, ByVal sel As Long, wsNach As Worksheet)
    Dim ws As Worksheet, lo As ListObject
    Dim kopf() As String, nc As Long, c As Long, s As Long, p As Long, z As Long
    Dim cLoes(1 To 4) As Long, cStatus As Long, cAbw As Long, cLU As Long
    Dim daten() As Variant, st As String, abw As Long
    Dim stati As Variant, anz() As Long, k As Long, spalte As Long

    Set ws = NeuesBlatt(BLATT_VERGLEICH, wsNach)

    ' ---- Spalten festlegen ----
    nc = 6
    For s = 1 To 4
        If loesVorhanden(s) Then nc = nc + 1: cLoes(s) = nc
    Next s
    nc = nc + 4
    cStatus = nc - 3: cAbw = nc - 2: cLU = 5
    ReDim kopf(1 To nc)
    kopf(1) = "Klasse": kopf(2) = "Fach": kopf(3) = "WSt": kopf(4) = "Wert"
    kopf(5) = "Lehrer Untis": kopf(6) = "Fix"
    For s = 1 To 4
        If cLoes(s) > 0 Then kopf(cLoes(s)) = "Lösung " & s
    Next s
    kopf(cStatus) = "Status Lösung " & sel
    kopf(cAbw) = "Abweichende Lösungen"
    kopf(nc - 1) = "Zeile Untis"
    kopf(nc) = "Zeile Klassen"

    ' ---- Daten ----
    ReDim daten(1 To IIf(nP > 0, nP, 1), 1 To nc)
    For p = 1 To nP
        If pK(p) > 0 Then
            daten(p, 1) = kKlasse(pK(p)): daten(p, 2) = kFach(pK(p))
            daten(p, 3) = kWst(pK(p)): daten(p, 4) = kWert(pK(p))
            daten(p, 6) = IIf(kFix(pK(p)) = KEIN, "", kFix(pK(p)))
            daten(p, nc) = kZeile(pK(p))
            For s = 1 To 4
                If cLoes(s) > 0 Then daten(p, cLoes(s)) = kL(pK(p), s)
            Next s
        Else
            daten(p, 1) = uKlasse(pU(p)): daten(p, 2) = uFach(pU(p))
            daten(p, 3) = uWst(pU(p)): daten(p, 4) = uWert(pU(p))
            daten(p, 6) = ""
            daten(p, nc) = ""
        End If
        If pU(p) > 0 Then
            daten(p, cLU) = uLehrer(pU(p))
            daten(p, nc - 1) = uZeile(pU(p))
        Else
            daten(p, cLU) = ""
            daten(p, nc - 1) = ""
        End If
        daten(p, cStatus) = StatusFuer(p, sel)
        abw = 0
        For s = 1 To 4
            If cLoes(s) > 0 Then
                st = StatusFuer(p, s)
                If st = ST_GEAENDERT Or st = ST_NEU Or st = ST_UNBESETZT Then abw = abw + 1
            End If
        Next s
        If pU(p) > 0 And pK(p) > 0 Then daten(p, cAbw) = abw Else daten(p, cAbw) = ""
    Next p

    ' ---- Kopfbereich ----
    ws.Cells(1, 1).Value = "UV-Vergleich: Untis gegen Lösungen"
    ws.Cells(1, 1).Font.Size = 14: ws.Cells(1, 1).Font.Bold = True
    ws.Cells(2, 1).Value = "Untis-Daten aus Blatt """ & quelle & """, Lösungen aus Blatt ""Klassen"". Erstellt am " & _
                           Format$(Now, "dd.mm.yyyy hh:nn") & "."
    ws.Cells(3, 1).Value = "Lehrersicht (Blatt """ & BLATT_LEHRER & """) für Lösung " & sel & "."

    stati = Array(ST_GLEICH, ST_GEAENDERT, ST_NEU, ST_UNBESETZT, ST_OFFEN, ST_NUR_UV, ST_NUR_KL)
    ws.Cells(5, 1).Value = "Status": ws.Cells(5, 2).Value = "Bedeutung"
    spalte = 3
    For s = 1 To 4
        If cLoes(s) > 0 Then ws.Cells(5, spalte).Value = "Lösung " & s: spalte = spalte + 1
    Next s
    With ws.Range(ws.Cells(5, 1), ws.Cells(5, spalte - 1))
        .Font.Bold = True: .Interior.Color = RGB(31, 56, 100): .Font.Color = RGB(255, 255, 255)
    End With
    ReDim anz(0 To UBound(stati), 1 To 4)
    For p = 1 To nP
        For s = 1 To 4
            If cLoes(s) > 0 Then
                st = StatusFuer(p, s)
                For k = 0 To UBound(stati)
                    If st = stati(k) Then anz(k, s) = anz(k, s) + 1: Exit For
                Next k
            End If
        Next s
    Next p
    For k = 0 To UBound(stati)
        z = 6 + k
        ws.Cells(z, 1).Value = stati(k)
        ws.Cells(z, 1).Interior.Color = FarbeFuer(CStr(stati(k)))
        ws.Cells(z, 2).Value = BedeutungVon(CStr(stati(k)))
        spalte = 3
        For s = 1 To 4
            If cLoes(s) > 0 Then ws.Cells(z, spalte).Value = anz(k, s): spalte = spalte + 1
        Next s
    Next k
    ws.Cells(TABELLE_START - 1, 1).Value = "Sortieren: Filterpfeile in der Kopfzeile oder die Knöpfe oben rechts. " & _
        "Farbig markiert ist jeweils die Lösungsspalte im Vergleich zu ""Lehrer Untis""."
    ws.Cells(TABELLE_START - 1, 1).Font.Italic = True

    ' ---- Tabelle ----
    For c = 1 To nc
        ws.Cells(TABELLE_START, c).Value = kopf(c)
    Next c
    If nP > 0 Then
        ' Textspalten als Text formatieren (Klassen wie "05" bleiben erhalten)
        ws.Range(ws.Cells(TABELLE_START + 1, 1), ws.Cells(TABELLE_START + nP, 2)).NumberFormat = "@"
        ws.Range(ws.Cells(TABELLE_START + 1, 5), ws.Cells(TABELLE_START + nP, 6)).NumberFormat = "@"
        For s = 1 To 4
            If cLoes(s) > 0 Then ws.Range(ws.Cells(TABELLE_START + 1, cLoes(s)), _
                                          ws.Cells(TABELLE_START + nP, cLoes(s))).NumberFormat = "@"
        Next s
        ws.Range(ws.Cells(TABELLE_START + 1, 1), ws.Cells(TABELLE_START + nP, nc)).Value = daten
        ws.Range(ws.Cells(TABELLE_START + 1, 3), ws.Cells(TABELLE_START + nP, 4)).NumberFormat = "0.00"
    End If

    Set lo = ws.ListObjects.Add(xlSrcRange, _
             ws.Range(ws.Cells(TABELLE_START, 1), ws.Cells(TABELLE_START + IIf(nP > 0, nP, 1), nc)), , xlYes)
    lo.Name = TBL_VERGLEICH
    lo.TableStyle = "TableStyleLight1"
    lo.ShowTableStyleRowStripes = False

    ' ---- Farben ----
    For p = 1 To nP
        z = TABELLE_START + p
        For s = 1 To 4
            If cLoes(s) > 0 Then ws.Cells(z, cLoes(s)).Interior.Color = FarbeFuer(StatusFuer(p, s))
        Next s
        ws.Cells(z, cStatus).Interior.Color = FarbeFuer(StatusFuer(p, sel))
        If pU(p) = 0 Then ws.Cells(z, cLU).Interior.Color = FarbeFuer(ST_NUR_KL)
        If daten(p, cStatus) = ST_GEAENDERT Or daten(p, cStatus) = ST_UNBESETZT Then
            ws.Cells(z, cStatus).Font.Bold = True
        End If
    Next p

    ws.Columns(1).ColumnWidth = 22: ws.Columns(2).ColumnWidth = 44
    ws.Range(ws.Columns(3), ws.Columns(nc)).ColumnWidth = 13
    ws.Columns(cStatus).ColumnWidth = 18: ws.Columns(cAbw).ColumnWidth = 12
    ws.Range(ws.Cells(TABELLE_START, 1), ws.Cells(TABELLE_START, nc)).WrapText = True

    KnoepfeSetzen ws, 9
    SortiereTabelle TBL_VERGLEICH, "Klasse", "Fach"
End Sub

' ==========================================================================
' Blatt UV_Vergleich_Lehrer
' ==========================================================================
Private Sub SchreibeLehrersicht(ByVal quelle As String, ByVal sel As Long)
    Dim ws As Worksheet, lo As ListObject, lb As ListObject
    Dim p As Long, n As Long, kap As Long, i As Long
    Dim uT As String, sT As String, klTxt As String, fa As String, ws1 As Double, we As Double, bez As String
    Dim zeilen() As Variant
    Dim dic As Object, sollDic As Object, idx As Long
    Dim bName() As String, bUV() As Double, bL() As Double
    Dim bBleibt() As Long, bNeu() As Long, bAbg() As Long, nb As Long
    Dim bil() As Variant, startB As Long

    Set ws = NeuesBlatt(BLATT_LEHRER, ThisWorkbook.Worksheets(BLATT_VERGLEICH))
    kap = 2 * nP + 1
    ReDim zeilen(1 To kap, 1 To 7)
    n = 0

    For p = 1 To nP
        If pU(p) > 0 Then uT = uLehrer(pU(p)) Else uT = KEIN
        If pK(p) > 0 Then
            sT = kL(pK(p), sel)
            klTxt = kKlasse(pK(p)): fa = kFach(pK(p)): ws1 = kWst(pK(p)): we = kWert(pK(p))
        Else
            sT = KEIN
            klTxt = uKlasse(pU(p)): fa = uFach(pU(p)): ws1 = uWst(pU(p)): we = uWert(pU(p))
        End If

        If uT <> KEIN And sT <> KEIN And GleicheLehrkraft(uT, sT) Then
            LZeile zeilen, n, uT, klTxt, fa, ws1, we, AE_BLEIBT, ""
        Else
            If uT <> KEIN Then
                If pK(p) = 0 Then
                    bez = "(fehlt in Klassen)"
                ElseIf sT = KEIN Then
                    bez = "(unbesetzt)"
                Else
                    bez = "an " & sT
                End If
                LZeile zeilen, n, uT, klTxt, fa, ws1, we, AE_ABGEGEBEN, bez
            End If
            If sT <> KEIN Then
                If pU(p) = 0 Then
                    bez = "(fehlt in Untis)"
                ElseIf uT = KEIN Then
                    bez = "(vorher offen)"
                Else
                    bez = "von " & uT
                End If
                LZeile zeilen, n, sT, klTxt, fa, ws1, we, AE_NEU, bez
            End If
        End If
    Next p

    ' ---- Kopf ----
    ws.Cells(1, 1).Value = "UV-Vergleich je Lehrkraft: Lösung " & sel & " gegen Untis (Blatt """ & quelle & """)"
    ws.Cells(1, 1).Font.Size = 14: ws.Cells(1, 1).Font.Bold = True
    ws.Cells(2, 1).Value = "bleibt = in Untis und Lösung bei derselben Lehrkraft · neu = kommt in der Lösung hinzu · " & _
                           "abgegeben = in Untis vorhanden, in der Lösung nicht mehr."
    ws.Cells(3, 1).Value = "Sortieren: Filterpfeile oder Knöpfe rechts. Rechts daneben die Bilanz je Lehrkraft (Werte = Spalte ""Wert"")."
    ws.Cells(3, 1).Font.Italic = True

    ' ---- Tabelle je Lehrkraft und Eintrag ----
    ws.Range("A5:G5").Value = Array("Lehrer", "Klasse", "Fach", "WSt", "Wert", "Änderung", "Bezug")
    ws.Range(ws.Cells(6, 1), ws.Cells(5 + IIf(n > 0, n, 1), 3)).NumberFormat = "@"
    If n > 0 Then ws.Range(ws.Cells(6, 1), ws.Cells(5 + n, 7)).Value = SchneideZeilen(zeilen, n, 7)
    ws.Range(ws.Cells(6, 4), ws.Cells(5 + IIf(n > 0, n, 1), 5)).NumberFormat = "0.00"
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range(ws.Cells(5, 1), ws.Cells(5 + IIf(n > 0, n, 1), 7)), , xlYes)
    lo.Name = TBL_LEHRER
    lo.TableStyle = "TableStyleLight1"
    lo.ShowTableStyleRowStripes = False
    For i = 1 To n
        Select Case zeilen(i, 6)
            Case AE_BLEIBT: ws.Cells(5 + i, 6).Interior.Color = FarbeFuer(ST_GLEICH)
            Case AE_NEU: ws.Cells(5 + i, 6).Interior.Color = FarbeFuer(ST_NEU)
            Case AE_ABGEGEBEN: ws.Cells(5 + i, 6).Interior.Color = FarbeFuer(ST_GEAENDERT)
        End Select
    Next i

    ' ---- Bilanz je Lehrkraft ----
    Set dic = CreateObject("Scripting.Dictionary"): dic.CompareMode = vbTextCompare
    ReDim bName(1 To n + 1): ReDim bUV(1 To n + 1): ReDim bL(1 To n + 1)
    ReDim bBleibt(1 To n + 1): ReDim bNeu(1 To n + 1): ReDim bAbg(1 To n + 1)
    nb = 0
    For i = 1 To n
        If Not dic.Exists(CStr(zeilen(i, 1))) Then
            nb = nb + 1: dic.Add CStr(zeilen(i, 1)), nb: bName(nb) = CStr(zeilen(i, 1))
        End If
        idx = dic(CStr(zeilen(i, 1)))
        Select Case zeilen(i, 6)
            Case AE_BLEIBT
                bBleibt(idx) = bBleibt(idx) + 1
                bUV(idx) = bUV(idx) + zeilen(i, 5): bL(idx) = bL(idx) + zeilen(i, 5)
            Case AE_NEU
                bNeu(idx) = bNeu(idx) + 1: bL(idx) = bL(idx) + zeilen(i, 5)
            Case AE_ABGEGEBEN
                bAbg(idx) = bAbg(idx) + 1: bUV(idx) = bUV(idx) + zeilen(i, 5)
        End Select
    Next i
    Set sollDic = SollWerte()

    startB = 9
    ws.Range(ws.Cells(5, startB), ws.Cells(5, startB + 7)).Value = _
        Array("Lehrer", "Soll", "Wert Untis", "Wert Lösung " & sel, "Differenz", "bleibt", "neu", "abgegeben")
    ReDim bil(1 To IIf(nb > 0, nb, 1), 1 To 8)
    For i = 1 To nb
        bil(i, 1) = bName(i)
        If sollDic.Exists(bName(i)) Then bil(i, 2) = sollDic(bName(i)) Else bil(i, 2) = ""
        bil(i, 3) = bUV(i): bil(i, 4) = bL(i): bil(i, 5) = bL(i) - bUV(i)
        bil(i, 6) = bBleibt(i): bil(i, 7) = bNeu(i): bil(i, 8) = bAbg(i)
    Next i
    ws.Range(ws.Cells(6, startB), ws.Cells(5 + IIf(nb > 0, nb, 1), startB)).NumberFormat = "@"
    If nb > 0 Then ws.Range(ws.Cells(6, startB), ws.Cells(5 + nb, startB + 7)).Value = bil
    ws.Range(ws.Cells(6, startB + 1), ws.Cells(5 + IIf(nb > 0, nb, 1), startB + 4)).NumberFormat = "0.00"
    Set lb = ws.ListObjects.Add(xlSrcRange, _
             ws.Range(ws.Cells(5, startB), ws.Cells(5 + IIf(nb > 0, nb, 1), startB + 7)), , xlYes)
    lb.Name = TBL_BILANZ
    lb.TableStyle = "TableStyleLight1"
    lb.ShowTableStyleRowStripes = False
    For i = 1 To nb
        If Abs(bil(i, 5)) > 0.005 Then ws.Cells(5 + i, startB + 4).Interior.Color = FarbeFuer(ST_GEAENDERT)
    Next i

    ws.Columns(1).ColumnWidth = 12: ws.Columns(2).ColumnWidth = 22: ws.Columns(3).ColumnWidth = 30
    ws.Columns(4).ColumnWidth = 8: ws.Columns(5).ColumnWidth = 8: ws.Columns(6).ColumnWidth = 12
    ws.Columns(7).ColumnWidth = 20: ws.Columns(8).ColumnWidth = 3
    ws.Range(ws.Columns(startB), ws.Columns(startB + 7)).ColumnWidth = 12
    KnoepfeSetzen ws, startB + 9
    SortiereTabelle TBL_LEHRER, "Lehrer", "Änderung", "Klasse", "Fach"
    SortiereTabelle TBL_BILANZ, "Lehrer"
End Sub

' ==========================================================================
' Hilfsfunktionen
' ==========================================================================
Private Sub SortiereTabelle(ByVal tabelle As String, ParamArray spalten() As Variant)
    Dim lo As ListObject, i As Long, lc As ListColumn
    Set lo = TabelleSuchen(tabelle)
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    lo.Sort.SortFields.Clear
    For i = LBound(spalten) To UBound(spalten)
        Set lc = Nothing
        On Error Resume Next
        Set lc = lo.ListColumns(CStr(spalten(i)))
        On Error GoTo 0
        If Not lc Is Nothing Then
            lo.Sort.SortFields.Add Key:=lc.DataBodyRange, SortOn:=xlSortOnValues, _
                                   Order:=xlAscending, DataOption:=xlSortTextAsNumbers
        End If
    Next i
    If lo.Sort.SortFields.Count = 0 Then Exit Sub
    lo.Sort.Header = xlYes
    lo.Sort.MatchCase = False
    lo.Sort.Apply
End Sub

Private Function TabelleSuchen(ByVal name As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, name, vbTextCompare) = 0 Then Set TabelleSuchen = lo: Exit Function
        Next lo
    Next ws
End Function

Private Sub KnoepfeSetzen(ws As Worksheet, ByVal spalte As Long)
    Dim lft As Double, tp As Double, btn As Object, beschr As Variant, makros As Variant, i As Long
    beschr = Array("Nach Lehrern sortieren", "Nach Klassen sortieren", "Nach Fächern sortieren")
    makros = Array("UV_Vergleich_NachLehrer", "UV_Vergleich_NachKlasse", "UV_Vergleich_NachFach")
    lft = ws.Cells(1, spalte).Left
    tp = ws.Cells(1, 1).Top + 2
    For i = 0 To 2
        Set btn = ws.Buttons.Add(lft, tp + i * 26, 170, 22)
        btn.Caption = beschr(i)
        btn.OnAction = makros(i)
    Next i
End Sub

Private Function NeuesBlatt(ByVal name As String, nach As Worksheet) As Worksheet
    ' Vorhandenes Blatt wird nur geleert, nicht gelöscht: Eigene Knöpfe und Formen,
    ' die man selbst auf das Blatt gelegt hat, bleiben so erhalten. Entfernt werden
    ' nur die Tabellen, Zellinhalte und die Sortierknöpfe dieses Makros.
    Dim ws As Worksheet, lo As ListObject, btn As Object, i As Long
    Set ws = BlattOderNichts(name)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=nach)
        ws.name = name
    Else
        If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
        For i = ws.ListObjects.Count To 1 Step -1
            Set lo = ws.ListObjects(i)
            lo.Unlist
        Next i
        ws.Cells.Clear
        ws.Cells.FormatConditions.Delete
        For i = ws.Buttons.Count To 1 Step -1
            Set btn = ws.Buttons(i)
            If IstEigenerKnopf(btn.OnAction) Then btn.Delete
        Next i
    End If
    Set NeuesBlatt = ws
End Function

Private Function IstEigenerKnopf(ByVal aktion As String) As Boolean
    IstEigenerKnopf = InStr(1, aktion, "UV_Vergleich_NachLehrer", vbTextCompare) > 0 _
                   Or InStr(1, aktion, "UV_Vergleich_NachKlasse", vbTextCompare) > 0 _
                   Or InStr(1, aktion, "UV_Vergleich_NachFach", vbTextCompare) > 0
End Function

Private Function BlattOderNichts(ByVal name As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, name, vbTextCompare) = 0 Then Set BlattOderNichts = ws: Exit Function
    Next ws
End Function

Private Function SpalteOderFest(ws As Worksheet, ByVal fest As Long, ParamArray namen() As Variant) As Long
    Dim c As Long, lastC As Long, i As Long, h As String
    lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        h = NormKopf(ws.Cells(1, c).Value)
        For i = LBound(namen) To UBound(namen)
            If h = CStr(namen(i)) Then SpalteOderFest = c: Exit Function
        Next i
    Next c
    SpalteOderFest = fest
End Function

Private Function SollWerte() As Object
    Dim d As Object, ws As Worksheet, cN As Long, cS As Long, c As Long, r As Long, lastR As Long
    Dim h As String, nm As String
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    Set SollWerte = d
    Set ws = BlattOderNichts(BLATT_LEHRERLISTE)
    If ws Is Nothing Then Exit Function
    For c = 1 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        h = NormKopf(ws.Cells(1, c).Value)
        If h = "name" And cN = 0 Then cN = c
        If (h = "soll-anrechnungen" Or h = "soll-anrechnung" Or h = "sollanrechnungen") And cS = 0 Then cS = c
    Next c
    If cN = 0 Or cS = 0 Then Exit Function
    lastR = ws.Cells(ws.Rows.Count, cN).End(xlUp).Row
    For r = 2 To lastR
        nm = Trim$(CStr(ws.Cells(r, cN).Value))
        If nm <> "" And Not d.Exists(nm) Then
            If IsNumeric(ws.Cells(r, cS).Value) Then d.Add nm, CDbl(ws.Cells(r, cS).Value)
        End If
    Next r
End Function

Private Function SchneideZeilen(ByRef q() As Variant, ByVal n As Long, ByVal nc As Long) As Variant
    Dim e() As Variant, i As Long, j As Long
    ReDim e(1 To n, 1 To nc)
    For i = 1 To n
        For j = 1 To nc
            e(i, j) = q(i, j)
        Next j
    Next i
    SchneideZeilen = e
End Function

Private Sub LZeile(ByRef zeilen() As Variant, ByRef n As Long, ByVal lehrer As String, _
                   ByVal klTxt As String, ByVal fa As String, ByVal wst As Double, ByVal wert As Double, _
                   ByVal aenderung As String, ByVal bezug As String)
    n = n + 1
    zeilen(n, 1) = lehrer: zeilen(n, 2) = klTxt: zeilen(n, 3) = fa
    zeilen(n, 4) = wst: zeilen(n, 5) = wert: zeilen(n, 6) = aenderung: zeilen(n, 7) = bezug
End Sub

Private Sub IndexHinzu(d As Object, ByVal key As String, ByVal i As Long)
    If Not d.Exists(key) Then d.Add key, New Collection
    d(key).Add i
End Sub

Private Function Schluessel(ByVal klasse As String, ByVal fach As String) As String
    Schluessel = UCase$(Trim$(klasse)) & "|" & UCase$(NormLeer(fach))
End Function

Private Function NormKopf(ByVal v As Variant) As String
    Dim t As String
    t = LCase$(Trim$(CStr(v)))
    t = Replace(t, " ", ""): t = Replace(t, vbLf, ""): t = Replace(t, vbCr, "")
    NormKopf = t
End Function

Private Function NormLeer(ByVal t As String) As String
    t = Trim$(Replace(t, Chr$(160), " "))
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    NormLeer = t
End Function

Private Function NormLehrer(ByVal v As Variant) As String
    Dim t As String
    If IsError(v) Then NormLehrer = KEIN: Exit Function
    t = Trim$(CStr(v))
    If t = "" Then t = KEIN
    NormLehrer = t
End Function

Private Function ZahlOderNull(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then ZahlOderNull = CDbl(v)
End Function

Private Function GleicheLehrkraft(ByVal a As String, ByVal b As String) As Boolean
    GleicheLehrkraft = (StrComp(Trim$(a), Trim$(b), vbTextCompare) = 0)
End Function

Private Function FarbeFuer(ByVal status As String) As Long
    Select Case status
        Case ST_GLEICH: FarbeFuer = RGB(198, 239, 206)      ' gruen
        Case ST_GEAENDERT: FarbeFuer = RGB(255, 199, 128)   ' orange
        Case ST_NEU: FarbeFuer = RGB(189, 215, 238)         ' blau
        Case ST_UNBESETZT: FarbeFuer = RGB(255, 160, 160)   ' rot
        Case ST_OFFEN: FarbeFuer = RGB(230, 230, 230)       ' grau
        Case ST_NUR_UV, ST_NUR_KL: FarbeFuer = RGB(216, 191, 232) ' violett
        Case Else: FarbeFuer = RGB(255, 255, 255)
    End Select
End Function

Private Function BedeutungVon(ByVal status As String) As String
    Select Case status
        Case ST_GLEICH: BedeutungVon = "Lösung hat dieselbe Lehrkraft wie Untis"
        Case ST_GEAENDERT: BedeutungVon = "Lösung hat eine andere Lehrkraft als Untis"
        Case ST_NEU: BedeutungVon = "in Untis ohne Lehrkraft (?), in der Lösung besetzt"
        Case ST_UNBESETZT: BedeutungVon = "in Untis besetzt, in der Lösung ohne Lehrkraft"
        Case ST_OFFEN: BedeutungVon = "weder in Untis noch in der Lösung besetzt"
        Case ST_NUR_UV: BedeutungVon = "Eintrag fehlt im Blatt Klassen (z. B. ignoriert oder gelöscht)"
        Case ST_NUR_KL: BedeutungVon = "Eintrag fehlt in der Untis-Tabelle"
    End Select
End Function
