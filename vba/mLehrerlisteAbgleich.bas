Attribute VB_Name = "mLehrerlisteAbgleich"
Option Explicit

'==============================================================================
' Lehrerliste mit den Untis-Stammdaten abgleichen
'
'  1. Lehrer aus "Lehrer Stamm Untis", die in der Lehrerliste fehlen,
'     werden vor der SUMME-Zeile eingefuegt:
'       - Faecher 1..20  = alle Faecher, die in "KlassenUV" schon bei ihnen stehen
'       - Klassenleitung = aus "Stammdaten Klassen" (Spalte Klassenlehrer)
'       - Soll-Anrechnungen = Soll/Woche - Anrechnungen
'         (ist das <= 0, wird ersatzweise "Wert Unt." genommen und markiert)
'       - MaxUeberlast / MaxUnterlast = Standardwert
'  2. Lehrer der Lehrerliste, die nicht in den Stammdaten stehen, werden
'     nach Rueckfrage geloescht. Neueinstellungsprofile (Name mit "+" oder
'     im Blatt "Neueinstellung_Eingabe") werden nie geloescht.
'  3. Die SUMME-Formel wird angepasst und alle Aenderungen werden im Blatt
'     "Lehrerliste_Abgleich" aufgelistet.
'==============================================================================

Private Const BLATT_LL As String = "Lehrerliste"
Private Const BLATT_STAMM As String = "Lehrer Stamm Untis"
Private Const BLATT_UV As String = "KlassenUV"
Private Const BLATT_STAMMKL As String = "Stammdaten Klassen"
Private Const BLATT_KLASSEN As String = "Klassen"
Private Const BLATT_PROFILE As String = "Neueinstellung_Eingabe"
Private Const BLATT_BERICHT As String = "Lehrerliste_Abgleich"

Private Const MAX_FAECHER As Long = 20
Private Const STD_MAXUEBER As Double = 1
Private Const STD_MAXUNTER As Double = 1
Private Const FARBE_NEU As Long = 13561798      ' hellgruen RGB(198,239,206)

Public Sub Lehrerliste_Abgleichen()
    Dim wsLL As Worksheet, wsSt As Worksheet, wsUV As Worksheet
    Dim wsSK As Worksheet, wsKla As Worksheet, wsProf As Worksheet
    Dim calcAlt As XlCalculation

    On Error GoTo Fehler

    '--- Blaetter ------------------------------------------------------------
    Set wsLL = LLA_Blatt(BLATT_LL, True)
    Set wsSt = LLA_Blatt(BLATT_STAMM, True)
    Set wsUV = LLA_Blatt(BLATT_UV, True)
    Set wsSK = LLA_Blatt(BLATT_STAMMKL, False)
    Set wsKla = LLA_Blatt(BLATT_KLASSEN, False)
    Set wsProf = LLA_Blatt(BLATT_PROFILE, False)
    If wsLL Is Nothing Or wsSt Is Nothing Or wsUV Is Nothing Then Exit Sub

    '--- Spalten ueber die Ueberschriften finden -----------------------------
    Dim cLLName As Long, cLLF1 As Long, cLLKL As Long, cLLSoll As Long
    Dim cLLUeb As Long, cLLUnt As Long
    cLLName = LLA_Spalte(wsLL, "Name", True)
    cLLF1 = LLA_Spalte(wsLL, "Fach 1", True)
    cLLKL = LLA_Spalte(wsLL, "Klassenleitung", False)
    cLLSoll = LLA_Spalte(wsLL, "Soll-Anrechnungen", True)
    cLLUeb = LLA_Spalte(wsLL, "MaxUeberlast", False)
    cLLUnt = LLA_Spalte(wsLL, "MaxUnterlast", False)

    Dim cStName As Long, cStSoll As Long, cStAnr As Long, cStWert As Long
    cStName = LLA_Spalte(wsSt, "Name", True)
    cStSoll = LLA_Spalte(wsSt, "Soll/Woche", True)
    cStAnr = LLA_Spalte(wsSt, "Anrechnungen", True)
    cStWert = LLA_Spalte(wsSt, "Wert Unt.", False)

    Dim cUVLe As Long, cUVFa As Long
    cUVLe = LLA_Spalte(wsUV, "Lehrer", True)
    cUVFa = LLA_Spalte(wsUV, "Fach", True)

    If cLLName = 0 Or cLLF1 = 0 Or cLLSoll = 0 Or cStName = 0 Or cStSoll = 0 _
       Or cStAnr = 0 Or cUVLe = 0 Or cUVFa = 0 Then Exit Sub

    '--- Stammdaten lesen (Reihenfolge bleibt erhalten) ----------------------
    Dim stamm As Object: Set stamm = CreateObject("Scripting.Dictionary")
    stamm.CompareMode = vbTextCompare
    Dim r As Long, lastR As Long, n As String
    lastR = wsSt.Cells(wsSt.Rows.Count, cStName).End(xlUp).Row
    For r = 2 To lastR
        n = Trim$(CStr(wsSt.Cells(r, cStName).Value))
        If n <> "" And Not stamm.Exists(n) Then
            Dim wertU As Double
            wertU = 0
            If cStWert > 0 Then wertU = LLA_Zahl(wsSt.Cells(r, cStWert).Value)
            stamm.Add n, Array(LLA_Zahl(wsSt.Cells(r, cStSoll).Value), _
                               LLA_Zahl(wsSt.Cells(r, cStAnr).Value), wertU)
        End If
    Next r
    If stamm.Count = 0 Then
        MsgBox "Im Blatt '" & BLATT_STAMM & "' wurden keine Lehrer gefunden.", vbExclamation
        Exit Sub
    End If

    '--- Lehrerliste lesen ---------------------------------------------------
    Dim summeRow As Long, letzteDaten As Long
    LLA_Grenzen wsLL, cLLName, summeRow, letzteDaten

    Dim liste As Object: Set liste = CreateObject("Scripting.Dictionary")
    liste.CompareMode = vbTextCompare
    For r = 2 To letzteDaten
        n = Trim$(CStr(wsLL.Cells(r, cLLName).Value))
        If n <> "" And Not liste.Exists(n) Then liste.Add n, r
    Next r

    '--- geschuetzte Neueinstellungsprofile ---------------------------------
    Dim profile As Object: Set profile = CreateObject("Scripting.Dictionary")
    profile.CompareMode = vbTextCompare
    If Not wsProf Is Nothing Then
        For r = 4 To wsProf.Cells(wsProf.Rows.Count, 1).End(xlUp).Row
            n = Trim$(CStr(wsProf.Cells(r, 1).Value))
            If n <> "" Then profile(n) = True
        Next r
    End If

    '--- Faecher je Lehrer aus KlassenUV -------------------------------------
    Dim faecher As Object: Set faecher = CreateObject("Scripting.Dictionary")
    faecher.CompareMode = vbTextCompare
    Dim teile As Variant, i As Long, le As String, fa As String
    lastR = wsUV.Cells(wsUV.Rows.Count, cUVLe).End(xlUp).Row
    For r = 2 To lastR
        fa = Trim$(CStr(wsUV.Cells(r, cUVFa).Value))
        If fa <> "" Then
            teile = Split(CStr(wsUV.Cells(r, cUVLe).Value), ",")
            For i = LBound(teile) To UBound(teile)
                le = Trim$(teile(i))
                If le <> "" And le <> "?" Then
                    If Not faecher.Exists(le) Then
                        Dim dNeu As Object
                        Set dNeu = CreateObject("Scripting.Dictionary")
                        dNeu.CompareMode = vbBinaryCompare
                        faecher.Add le, dNeu
                    End If
                    faecher(le)(fa) = True
                End If
            Next i
        End If
    Next r

    '--- Klassenleitungen aus Stammdaten Klassen -----------------------------
    Dim klLeit As Object: Set klLeit = CreateObject("Scripting.Dictionary")
    klLeit.CompareMode = vbTextCompare
    If Not wsSK Is Nothing Then
        Dim cSKName As Long, cSKKL As Long
        cSKName = LLA_Spalte(wsSK, "Name", False)
        cSKKL = LLA_Spalte(wsSK, "Klassenlehrer", False)
        If cSKName > 0 And cSKKL > 0 Then
            For r = 2 To wsSK.Cells(wsSK.Rows.Count, cSKName).End(xlUp).Row
                teile = Split(CStr(wsSK.Cells(r, cSKKL).Value), ",")
                For i = LBound(teile) To UBound(teile)
                    le = Trim$(teile(i))
                    If le <> "" Then
                        If klLeit.Exists(le) Then
                            klLeit(le) = klLeit(le) & "," & Trim$(CStr(wsSK.Cells(r, cSKName).Value))
                        Else
                            klLeit.Add le, Trim$(CStr(wsSK.Cells(r, cSKName).Value))
                        End If
                    End If
                Next i
            Next r
        End If
    End If

    '--- Zuweisungen im Blatt Klassen zaehlen (Warnung beim Loeschen) --------
    Dim zuw As Object: Set zuw = CreateObject("Scripting.Dictionary")
    zuw.CompareMode = vbTextCompare
    If Not wsKla Is Nothing Then
        Dim c As Long, lastC As Long
        lastC = wsKla.Cells(1, wsKla.Columns.Count).End(xlToLeft).Column
        lastR = wsKla.Cells(wsKla.Rows.Count, 1).End(xlUp).Row
        For c = 1 To lastC
            If LCase$(Left$(Trim$(CStr(wsKla.Cells(1, c).Value)), 6)) = "lehrer" Then
                For r = 2 To lastR
                    le = Trim$(CStr(wsKla.Cells(r, c).Value))
                    If le <> "" Then zuw(le) = zuw(le) + 1
                Next r
            End If
        Next c
    End If

    '--- Was ist zu tun? -----------------------------------------------------
    Dim zuLoeschen As New Collection, geschuetzt As New Collection, zuNeu As New Collection
    Dim k As Variant
    For Each k In liste.Keys
        If Not stamm.Exists(k) Then
            If InStr(1, k, "+") > 0 Or profile.Exists(k) Then
                geschuetzt.Add k
            Else
                zuLoeschen.Add k
            End If
        End If
    Next k
    For Each k In stamm.Keys
        If Not liste.Exists(k) Then zuNeu.Add k
    Next k

    If zuLoeschen.Count = 0 And zuNeu.Count = 0 Then
        MsgBox "Die Lehrerliste stimmt bereits mit den Stammdaten ueberein." & _
               IIf(geschuetzt.Count > 0, vbLf & geschuetzt.Count & " Neueinstellungsprofil(e) bleiben stehen.", ""), _
               vbInformation, "Lehrerliste abgleichen"
        Exit Sub
    End If

    '--- Rueckfrage ----------------------------------------------------------
    Dim txt As String, loeschenOK As Boolean
    txt = "Neu aufnehmen: " & zuNeu.Count & " Lehrer" & vbLf & LLA_Kurzliste(zuNeu, Nothing) & vbLf & vbLf
    If zuLoeschen.Count > 0 Then
        txt = txt & "Nicht in den Stammdaten - loeschen: " & zuLoeschen.Count & " Lehrer" & vbLf & _
              LLA_Kurzliste(zuLoeschen, zuw) & vbLf & vbLf
    End If
    If geschuetzt.Count > 0 Then
        txt = txt & "Neueinstellungsprofile bleiben stehen: " & geschuetzt.Count & vbLf & vbLf
    End If
    If zuLoeschen.Count > 0 Then
        txt = txt & "Ja = alles ausfuehren" & vbLf & "Nein = nur neue Lehrer aufnehmen, nichts loeschen" & vbLf & "Abbrechen = nichts aendern"
        Select Case MsgBox(txt, vbYesNoCancel + vbQuestion + vbDefaultButton2, "Lehrerliste abgleichen")
            Case vbYes: loeschenOK = True
            Case vbNo: loeschenOK = False
            Case Else: Exit Sub
        End Select
    Else
        If MsgBox(txt & "Fortfahren?", vbOKCancel + vbQuestion, "Lehrerliste abgleichen") <> vbOK Then Exit Sub
    End If

    '--- ab hier wird geaendert ---------------------------------------------
    calcAlt = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim bericht() As Variant, bz As Long
    ReDim bericht(1 To liste.Count + stamm.Count + 5, 1 To 6)

    ' 1) Loeschen (von unten nach oben)
    Dim nGeloescht As Long
    If loeschenOK And zuLoeschen.Count > 0 Then
        Dim zeilen() As Long, j As Long, tmp As Long
        ReDim zeilen(1 To zuLoeschen.Count)
        For i = 1 To zuLoeschen.Count: zeilen(i) = liste(zuLoeschen(i)): Next i
        For i = 1 To UBound(zeilen) - 1
            For j = i + 1 To UBound(zeilen)
                If zeilen(j) > zeilen(i) Then tmp = zeilen(i): zeilen(i) = zeilen(j): zeilen(j) = tmp
            Next j
        Next i
        For i = 1 To zuLoeschen.Count
            le = zuLoeschen(i)
            bz = bz + 1
            bericht(bz, 1) = "geloescht"
            bericht(bz, 2) = le
            bericht(bz, 3) = LLA_FaecherAusZeile(wsLL, liste(le), cLLF1)
            bericht(bz, 4) = wsLL.Cells(liste(le), cLLSoll).Value
            If cLLKL > 0 Then bericht(bz, 5) = wsLL.Cells(liste(le), cLLKL).Value
            bericht(bz, 6) = "nicht in Lehrer Stamm Untis"
            If zuw.Exists(le) Then bericht(bz, 6) = bericht(bz, 6) & "; noch " & zuw(le) & "x im Blatt Klassen eingetragen"
        Next i
        For i = 1 To UBound(zeilen)
            wsLL.Rows(zeilen(i)).Delete
        Next i
        nGeloescht = zuLoeschen.Count
    ElseIf zuLoeschen.Count > 0 Then
        For i = 1 To zuLoeschen.Count
            bz = bz + 1
            bericht(bz, 1) = "nicht geloescht"
            bericht(bz, 2) = zuLoeschen(i)
            bericht(bz, 3) = LLA_FaecherAusZeile(wsLL, liste(zuLoeschen(i)), cLLF1)
            bericht(bz, 4) = wsLL.Cells(liste(zuLoeschen(i)), cLLSoll).Value
            bericht(bz, 6) = "nicht in Lehrer Stamm Untis - Loeschen wurde abgelehnt"
        Next i
    End If

    ' 2) Neue Lehrer vor der SUMME-Zeile einfuegen
    LLA_Grenzen wsLL, cLLName, summeRow, letzteDaten
    Dim ziel As Long, nNeu As Long
    If zuNeu.Count > 0 Then
        If summeRow > 0 Then
            wsLL.Rows(summeRow).Resize(zuNeu.Count).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
            ziel = summeRow
        Else
            ziel = letzteDaten + 1
        End If

        Dim werte As Variant, soll As Double, hinweis As String, arr As Variant
        For i = 1 To zuNeu.Count
            le = zuNeu(i)
            werte = stamm(le)
            hinweis = ""
            soll = Round(werte(0) - werte(1), 3)
            If soll <= 0 Then
                If werte(2) > 0 Then
                    soll = werte(2)
                    hinweis = "Soll in Untis = " & werte(0) & " -> Wert Unt. uebernommen, bitte pruefen"
                Else
                    soll = 0
                    hinweis = "Soll in Untis = 0, bitte pruefen"
                End If
            End If

            wsLL.Rows(ziel).ClearContents
            wsLL.Cells(ziel, cLLName).Value = le
            wsLL.Cells(ziel, cLLName).Interior.Color = FARBE_NEU

            If faecher.Exists(le) Then
                arr = LLA_Sortiert(faecher(le).Keys)
                For j = 0 To UBound(arr)
                    If j < MAX_FAECHER Then wsLL.Cells(ziel, cLLF1 + j).Value = arr(j)
                Next j
                If UBound(arr) + 1 > MAX_FAECHER Then
                    hinweis = LLA_Anh(hinweis, (UBound(arr) + 1) & " Faecher, nur " & MAX_FAECHER & " eingetragen")
                End If
                bericht(bz + 1, 3) = Join(arr, ", ")
            Else
                hinweis = LLA_Anh(hinweis, "keine Faecher in KlassenUV - bitte manuell ergaenzen")
            End If

            If cLLKL > 0 And klLeit.Exists(le) Then
                wsLL.Cells(ziel, cLLKL).Value = Split(klLeit(le), ",")(0)
                If InStr(klLeit(le), ",") > 0 Then hinweis = LLA_Anh(hinweis, "Klassenleitung in " & klLeit(le))
            End If
            wsLL.Cells(ziel, cLLSoll).Value = soll
            If cLLUeb > 0 Then wsLL.Cells(ziel, cLLUeb).Value = STD_MAXUEBER
            If cLLUnt > 0 Then wsLL.Cells(ziel, cLLUnt).Value = STD_MAXUNTER

            bz = bz + 1
            bericht(bz, 1) = "neu"
            bericht(bz, 2) = le
            bericht(bz, 4) = soll
            If cLLKL > 0 Then bericht(bz, 5) = wsLL.Cells(ziel, cLLKL).Value
            bericht(bz, 6) = hinweis
            ziel = ziel + 1
        Next i
        nNeu = zuNeu.Count
    End If

    For i = 1 To geschuetzt.Count
        bz = bz + 1
        bericht(bz, 1) = "behalten"
        bericht(bz, 2) = geschuetzt(i)
        bericht(bz, 6) = "Neueinstellungsprofil (nicht in Stammdaten, wird nicht geloescht)"
    Next i

    ' 3) SUMME-Formel anpassen
    LLA_Grenzen wsLL, cLLName, summeRow, letzteDaten
    If summeRow > 2 Then
        Dim sp As String
        sp = Split(wsLL.Cells(1, cLLSoll).Address(True, False), "$")(0)
        wsLL.Cells(summeRow, cLLSoll).Formula = "=SUM(" & sp & "2:" & sp & (summeRow - 1) & ")"
    End If

    ' 4) Bericht schreiben
    LLA_Bericht bericht, bz, nNeu, nGeloescht, geschuetzt.Count, letzteDaten - 1

    Application.Calculation = calcAlt
    Application.ScreenUpdating = True

    MsgBox "Lehrerliste abgeglichen." & vbLf & vbLf & _
           "Neu aufgenommen: " & nNeu & vbLf & _
           "Geloescht: " & nGeloescht & vbLf & _
           "Neueinstellungsprofile behalten: " & geschuetzt.Count & vbLf & _
           "Lehrer jetzt in der Liste: " & (letzteDaten - 1) & vbLf & vbLf & _
           "Details im Blatt '" & BLATT_BERICHT & "'.", vbInformation, "Lehrerliste abgleichen"
    Exit Sub

Fehler:
    Application.ScreenUpdating = True
    If calcAlt <> 0 Then Application.Calculation = calcAlt
    MsgBox "Fehler beim Abgleich: " & Err.Description, vbCritical, "Lehrerliste abgleichen"
End Sub

'------------------------------------------------------------------------------
' Hilfsfunktionen (Praefix LLA_, damit es keine Namenskonflikte gibt)
'------------------------------------------------------------------------------
Private Function LLA_Blatt(ByVal nm As String, ByVal pflicht As Boolean) As Worksheet
    On Error Resume Next
    Set LLA_Blatt = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If LLA_Blatt Is Nothing And pflicht Then
        MsgBox "Blatt '" & nm & "' wurde nicht gefunden.", vbExclamation
    End If
End Function

Private Function LLA_Spalte(ws As Worksheet, ByVal kopf As String, ByVal pflicht As Boolean) As Long
    Dim c As Long, lastC As Long
    lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value)), kopf, vbTextCompare) = 0 Then
            LLA_Spalte = c
            Exit Function
        End If
    Next c
    If pflicht Then MsgBox "Spalte '" & kopf & "' wurde im Blatt '" & ws.Name & "' nicht gefunden.", vbExclamation
End Function

' Liefert die SUMME-Zeile (0, falls keine) und die letzte Datenzeile
Private Sub LLA_Grenzen(ws As Worksheet, ByVal cName As Long, ByRef summeRow As Long, ByRef letzteDaten As Long)
    Dim r As Long, lastR As Long
    lastR = ws.Cells(ws.Rows.Count, cName).End(xlUp).Row
    summeRow = 0
    For r = lastR To 2 Step -1
        If StrComp(Trim$(CStr(ws.Cells(r, cName).Value)), "SUMME", vbTextCompare) = 0 Then
            summeRow = r
            Exit For
        End If
    Next r
    If summeRow > 0 Then letzteDaten = summeRow - 1 Else letzteDaten = lastR
End Sub

Private Function LLA_Zahl(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If Trim$(CStr(v)) = "" Then Exit Function
    If IsNumeric(v) Then LLA_Zahl = CDbl(v)
End Function

Private Function LLA_Anh(ByVal a As String, ByVal b As String) As String
    If a = "" Then LLA_Anh = b Else LLA_Anh = a & "; " & b
End Function

Private Function LLA_Sortiert(ByVal keys As Variant) As Variant
    Dim a() As String, i As Long, j As Long, t As String
    ReDim a(0 To UBound(keys))
    For i = 0 To UBound(keys): a(i) = CStr(keys(i)): Next i
    For i = 0 To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If StrComp(a(j), a(i), vbTextCompare) < 0 Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    LLA_Sortiert = a
End Function

Private Function LLA_FaecherAusZeile(ws As Worksheet, ByVal r As Long, ByVal cF1 As Long) As String
    Dim j As Long, s As String, v As String
    For j = 0 To MAX_FAECHER - 1
        v = Trim$(CStr(ws.Cells(r, cF1 + j).Value))
        If v <> "" Then s = LLA_Anh(s, v)
    Next j
    LLA_FaecherAusZeile = Replace(s, "; ", ", ")
End Function

Private Function LLA_Kurzliste(col As Collection, zuw As Object) As String
    Dim i As Long, s As String, e As String
    For i = 1 To col.Count
        If i > 25 Then s = s & ", ... (+" & (col.Count - 25) & ")": Exit For
        e = col(i)
        If Not zuw Is Nothing Then
            If zuw.Exists(e) Then e = e & " (" & zuw(e) & "x in Klassen!)"
        End If
        If s = "" Then s = e Else s = s & ", " & e
    Next i
    LLA_Kurzliste = s
End Function

Private Sub LLA_Bericht(bericht As Variant, ByVal bz As Long, ByVal nNeu As Long, _
                        ByVal nGel As Long, ByVal nGes As Long, ByVal nGesamt As Long)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_BERICHT)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(BLATT_LL))
        ws.Name = BLATT_BERICHT
    Else
        ws.Cells.Clear
    End If

    ws.Range("A1").Value = "Abgleich Lehrerliste mit Lehrer Stamm Untis"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 13
    ws.Range("A2").Value = "Stand: " & Format(Now, "dd.mm.yyyy hh:nn")
    ws.Range("A3").Value = "Neu: " & nNeu & "   Geloescht: " & nGel & _
                           "   Profile behalten: " & nGes & "   Lehrer jetzt in der Liste: " & nGesamt

    ws.Range("A5:F5").Value = Array("Aktion", "Lehrer", "Faecher (aus KlassenUV bzw. bisher)", _
                                    "Soll-Anrechnungen", "Klassenleitung", "Hinweis")
    With ws.Range("A5:F5")
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
    End With

    Dim i As Long
    If bz > 0 Then
        ws.Range("A6").Resize(bz, 6).Value = bericht
        For i = 1 To bz
            Select Case bericht(i, 1)
                Case "neu": ws.Cells(5 + i, 1).Interior.Color = FARBE_NEU
                Case "geloescht": ws.Cells(5 + i, 1).Interior.Color = RGB(255, 199, 206)
                Case Else: ws.Cells(5 + i, 1).Interior.Color = RGB(255, 235, 156)
            End Select
            If bericht(i, 6) <> "" And InStr(bericht(i, 6), "pruefen") + InStr(bericht(i, 6), "Klassen eingetragen") > 0 Then
                ws.Cells(5 + i, 6).Font.Color = RGB(192, 0, 0)
            End If
        Next i
    End If
    ws.Columns("A:B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 55
    ws.Columns("D:E").ColumnWidth = 16
    ws.Columns("F").ColumnWidth = 70
    ws.Range("C6:C" & 5 + bz).WrapText = True
End Sub
