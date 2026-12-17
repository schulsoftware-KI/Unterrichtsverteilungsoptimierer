Attribute VB_Name = "Erlaeuterung"
Option Explicit

' ==========================================================================
'  ERLAEUTERUNGSBLATT SCHREIBEN
'  --------------------------------------------------------------------------
'  Schreibt eine Legende in das Blatt "Erlaeuterung":
'    Teil 1: kurze Beschreibung jeder Tabelle der Arbeitsmappe
'    Teil 2: Begriffe aus dem Blatt "Engpass_Residual"
'    Teil 3: Methodik der Analyse-Blaetter
'    Teil 4: Lehrerliste pflegen (Abgleich, Bestand, Bilanz)
'
'  Konventionen: Blatt erscheint ganz links; NICHT-DESTRUKTIV - nur die
'  Spalten A-C werden erneuert, eigener Erklaertext ab Spalte D bleibt.
'  (Alle Ausgabetexte bewusst ohne Umlaute, damit der Import zeichensicher
'   ist; Blattnamen mit Umlaut werden ueber Chr() korrekt gesetzt.)
' ==========================================================================

Public Sub Erlaeuterung_Schreiben()
    On Error GoTo Fehler
    Dim wb As Workbook: Set wb = ThisWorkbook
    Application.ScreenUpdating = False

    ' --- Blatt finden (Name mit oder ohne Umlaut) bzw. anlegen ---
    Dim ws As Worksheet, sh As Worksheet
    For Each sh In wb.Worksheets
        If LCase$(Left$(sh.name, 3)) = "erl" Then Set ws = sh: Exit For
    Next sh
    If ws Is Nothing Then
        On Error Resume Next
        Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        On Error GoTo 0
        If ws Is Nothing Then Err.Raise vbObjectError + 1, , _
            "Blatt konnte nicht angelegt werden - Arbeitsmappen-Struktur geschuetzt?"
        ws.name = "Erl" & Chr$(228) & "uterung"
    Else
        ws.Move Before:=wb.Worksheets(1)
    End If

    ws.Range("A:C").Clear         ' nur Legende erneuern; Notizen ab Spalte D bleiben

    Dim nUml As String, lwUml As String
    nUml = "Erl" & Chr$(228) & "uterung"          ' Erlaeuterung mit ae
    lwUml = "Lehrerw" & Chr$(252) & "nsche"       ' Lehrerwuensche mit ue

    Dim r As Long: r = 1
    ws.Cells(r, 1).Value = "ERLAEUTERUNG - Tabellen und Begriffe": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 14: r = r + 1
    ws.Cells(r, 1).Value = "Aktualisiert: " & Format(Now, "dd.mm.yyyy hh:nn") & _
        "   |   Eigene Notizen bitte ab Spalte D eintragen (bleiben erhalten)."
    ws.Cells(r, 1).Font.Italic = True: r = r + 2

    ' ================= Teil 1: Tabellen =================
    SecHead ws, r, "1) TABELLEN DER ARBEITSMAPPE"
    HeadRow ws, r, "Tabelle", "Beschreibung"

    SubHead ws, r, "Eingabe & Stammdaten"
    Row2 ws, r, "Parameter", "Steuerparameter der Optimierung (z. B. Iterationszahl, Gewichte) mit Erklaerspalte."
    Row2 ws, r, "Lehrerliste", "Kern-Eingabe: je Lehrkraft die unterrichtbaren Faecher (Fach 1-20), Klassenleitung, Soll-Anrechnungen (Deputat); dazu Wert Bestand und Bilanz Bestand (siehe Teil 4)."
    Row2 ws, r, "Klassen", "Kern-Eingabe / Bedarf: je Zeile ein Unterricht mit Klasse, Fach, WSt, Lehrer L1-L4, Fixierung (Fix) und gewichtetem Wert."
    Row2 ws, r, "Lehrer Stamm Untis", "Roh-Deputatsdaten aus Untis (Soll/Woche, Anrechnungen, Wert, Ist-Soll). Basis fuer die Soll-Anrechnungen."
    Row2 ws, r, "Stammdaten Klassen", "Klassen-Stammdaten (Langname, Klassenlehrer, Raum, Vorjahresname)."
    Row2 ws, r, "Fachgruppen", "Zuordnung Fach-Kuerzel -> Fachgruppe. Steuert die gesamte Engpass-Logik; selbst gepflegt."
    Row2 ws, r, lwUml, "Wuensche und Anti-Wuensche der Lehrkraefte (bestimmte Faecher/Klassen, mit Prioritaet)."
    Row2 ws, r, "Stundentafel", "Soll-Wochenstunden je Fach und Jahrgang (Vorgabe der Stundentafel)."
    Row2 ws, r, "KlassenUV", "Roh-Import der Unterrichtsverteilung aus Untis. Quelle fuer die Tabelle Klassen."

    SubHead ws, r, "Abgeleitete Hilfstabellen"
    Row2 ws, r, "FachLehrer", "Erzeugte Matrix: welche Lehrkraft welches Fach unterrichten kann."
    Row2 ws, r, "FachgruppenLehrer", "Je Lehrkraft die engpass-relevanten Fachgruppen und das zugehoerige Soll."

    SubHead ws, r, "Ergebnisse der Optimierung"
    Row2 ws, r, "Diagnose1", "Diagnose der Loesung 1 (Backtracking + Constraint-Propagation): Ist/Soll/Ueberlast je Lehrer, Ueberlast je Fachgruppe."
    Row2 ws, r, "Diagnose2", "Diagnose der Loesung 2 (Backtracking + Constraint-Propagation)."
    Row2 ws, r, "Diagnose3", "Diagnose der Loesung 3 (per Simulated Annealing verbessert)."
    Row2 ws, r, "Diagnose4", "Diagnose der Loesung 4 (per Simulated Annealing verbessert)."
    Row2 ws, r, "Lehrerbelegung", "Detaillierte Belegung je Lehrkraft (Klassen/Faecher/Stunden der gewaehlten Loesung)."

    SubHead ws, r, "Analysen & Empfehlungen"
    Row2 ws, r, "Engpass_Analyse", "Je Fachgruppe: Bedarf, qualifizierte Lehrer, freie Kapazitaet, Engpass-Score. Plus Wahlpflicht-Detailabschnitt."
    Row2 ws, r, "Neueinstellung", "Solverbasierte Faecher-Empfehlung: Ueberlast je Fachgruppe, betroffene Lehrer, Oberstufenbezug, Robustheit."
    Row2 ws, r, "Neueinstellung_Eingabe", "Eingabefeld fuer Kandidatenprofile (Deputat + Faecher) der solverbasierten Simulation."
    Row2 ws, r, "Neueinstellung_Simulation", "Ergebnis der Profil-Simulation: Rang, Entlastung, verbleibende Ueberlast bzw. Ungedecktes."
    Row2 ws, r, "Stundentafel_Pruefung", "Vergleich Ist- gegen Soll-Wochenstunden je Klasse/Fach (Differenzen)."
    Row2 ws, r, "UV-Auswertung", "Auswertung der Unterrichtsverteilung: Summen (WSt/Wert) je Fachgruppe."
    Row2 ws, r, "Lehrer-Pruefung", "Diagnose der Lehrernamen-Konsistenz zwischen den Blaettern."

    SubHead ws, r, "Neue Max-Fluss-Blaetter (Zusatz-Makros)"
    Row2 ws, r, "Engpass_MaxFluss", "Strukturelle Engpassanalyse OHNE Fixierungen: Bedarf/Kapazitaet, Defizit und Reserve je Fach (Satz von Hall)."
    Row2 ws, r, "Engpass_Residual", "Dieselbe Analyse MIT Abzug des fixierten Unterrichts, plus Ueberlast je Fachgruppe."
    Row2 ws, r, "Neueinstellung_Faecher", "Zu besetzende Faecher: Absorptionsdecke und Nutzen einer Stelle je Fach."
    Row2 ws, r, "Kandidaten_MaxFluss", "Eingabe und Bewertung konkreter Bewerberprofile (Defizit-Abbau, nicht placierbare Stunden)."
    Row2 ws, r, "Fach_Fachgruppe", "Liste aller Faecher aus Klassen mit ihrer Fachgruppe (oder 'nicht zugeordnet')."

    SubHead ws, r, "Sonstiges"
    Row2 ws, r, nUml, "Dieses Legende-/Erlaeuterungsblatt."
    r = r + 1

    ' ================= Teil 2: Begriffe Engpass_Residual =================
    SecHead ws, r, "2) BEGRIFFE IM BLATT Engpass_Residual"
    HeadRow ws, r, "Begriff", "Erklaerung"
    Row2 ws, r, "Bedarf gesamt (gemappt, WSt)", "Summe aller Unterrichtsstunden aus Klassen, deren Fach einer Fachgruppe zugeordnet ist. Ungemappte Faecher (AGs) zaehlen nicht mit."
    Row2 ws, r, "davon fixiert / gedeckt (WSt)", "Der Teil des Bedarfs, der in Klassen bereits fest einer Lehrkraft zugewiesen ist (Spalte Fix ungleich '?'). Gilt als erledigt."
    Row2 ws, r, "Offener Restbedarf (WSt)", "Bedarf gesamt minus fixiert = die noch zu verteilenden Stunden. Nur diese gehen in die Deckungsrechnung ein."
    Row2 ws, r, "Freie Rest-Kapazitaet (Wert)", "Summe der Deputate (Soll-Anrechnungen, Wert-Einheit) minus der bereits fixierten Last = frei verfuegbare Lehrerstunden."
    Row2 ws, r, "Residual Max-Fluss (deckbar)", "Wie viele der offenen Reststunden sich mit der freien Rest-Kapazitaet und den Qualifikationen tatsaechlich gleichzeitig decken lassen."
    Row2 ws, r, "Residual-Defizit", "Offener Restbedarf minus Residual Max-Fluss = Reststunden, die selbst bei optimaler Verteilung nicht deckbar sind. 0 = alles Offene deckbar."
    r = r + 1

    ' ================= Teil 3: Methodik der Analyse-Blaetter =================
    SecHead ws, r, "3) METHODIK - wie die Analyse-Werte entstehen (und was sie NICHT bedeuten)"

    SubHead ws, r, "Grundunterscheidungen"
    Row2 ws, r, "Strukturell vs. realisiert", "Max-Fluss-Blaetter rechnen STRUKTURELL (Bestfall der Deckung, ohne konkreten Plan). Diagnose/Simulation rechnen REALISIERT (ein echter, geloester Plan). Struktur zeigt das Minimum, der Solver das tatsaechlich Erreichbare."
    Row2 ws, r, "Ueberlast vs. Defizit", "Ueberlast = Stunden, die Lehrkraefte in einem konkreten Plan ueber ihr Soll leisten. Defizit = strukturell nicht deckbarer Bedarf. Zwei verschiedene Groessen - nicht verwechseln."
    Row2 ws, r, "Fach vs. Fachgruppe", "Alle Engpass-/Neueinstellungs-Rechnungen laufen auf Fachgruppen-Ebene (M, BI, PH ...), nicht auf einzelnen Kurs-/Differenzierungsfaechern."
    Row2 ws, r, "WSt vs. Wert", "Bedarf in Wochenstunden (WSt), Kapazitaet in Anrechnungs-Wert (Soll-Anrechnungen). Beide unterscheiden sich nur um ~1 Prozent (Anrechnungsfaktoren)."

    SubHead ws, r, "Engpass_Analyse (klassische Pro-Fach-Analyse)"
    Row2 ws, r, "So berechnet", "Je Fachgruppe: Bedarf (Summe WSt) gegen die Kapazitaet aller qualifizierten Lehrkraefte; Score = Bedarf/Kapazitaet."
    Row2 ws, r, "Bedeutet", "Ob ein einzelnes Fach fuer sich genug qualifizierte Stunden hat."
    Row2 ws, r, "Bedeutet NICHT", "Erkennt KEINE Sammel-Engpaesse: ein Fach kann allein reichen, aber mit anderen um dieselben mehrfach-qualifizierten Lehrkraefte konkurrieren. Dafuer die Max-Fluss-Analyse."

    SubHead ws, r, "Diagnose1-4 (solverbasierte Optimierung)"
    Row2 ws, r, "So berechnet", "Der gesamte Unterricht wird tatsaechlich verteilt (Backtracking+CP bzw. SA). Je Lehrkraft Ist minus Soll = Ueberlast, je Fachgruppe aufsummiert."
    Row2 ws, r, "Bedeutet", "Wo ein KONKRETER Plan die Kapazitaet ueber das Soll hinaus strapaziert."
    Row2 ws, r, "Bedeutet NICHT", "Loesungsabhaengig (Laeufe koennen leicht abweichen). Ueberlast ist nicht dasselbe wie strukturelle Deckungsluecke."

    SubHead ws, r, "Neueinstellung (solverbasierte Empfehlung)"
    Row2 ws, r, "So berechnet", "Rangfolge der Fachgruppen nach echter Ueberlast (aus Diagnose3), plus qualifizierte Lehrer, Oberstufenbezug, Robustheit."
    Row2 ws, r, "Bedeutet", "Welche Faecher im aktuellen Plan am staerksten ueberlastet sind - gute Einstell-Kandidaten."
    Row2 ws, r, "Bedeutet NICHT", "Haengt an der gewaehlten Loesung (Diagnose3); die Rangfolge kann sich mit einer anderen Verteilung verschieben."

    SubHead ws, r, "Neueinstellung_Simulation (Profil-Simulation, solverbasiert)"
    Row2 ws, r, "So berechnet", "Je Profil wird der Plan MIT der hypothetischen Lehrkraft mehrfach neu optimiert (SA + Verbesserung), verglichen gegen die Baseline ohne Neueinstellung."
    Row2 ws, r, "Ueberlast nachher", "Rest-Ueberlast des Gesamtplans mit dieser Kraft."
    Row2 ws, r, "Entlastung", "Baseline-Ueberlast minus Ueberlast nachher (Sortierkriterium; mehr = besser)."
    Row2 ws, r, "Zugew. WSt (neu)", "Tatsaechlich zugeteilte Stunden der neuen Kraft. Deutlich unter dem Deputat = Stelle wird nicht ausgelastet."
    Row2 ws, r, "Ungedeckt nachher", "Anzahl noch unbesetzter Unterrichts-Eintraege nach der Einstellung."
    Row2 ws, r, "Bedeutet NICHT", "Stochastisch (bestes aus mehreren SA-Laeufen); bewertet jedes Profil einzeln; zerlegt nicht, welches Fach genau wirkt."

    SubHead ws, r, "Engpass_MaxFluss (strukturell, ohne Fixierungen)"
    Row2 ws, r, "So berechnet", "Bipartiter Fluss Quelle -> Lehrer(Soll) -> Fachgruppe(qualifiziert) -> Senke(Bedarf). Max-Fluss = gleichzeitig deckbarer Bedarf; Defizit = Bedarf minus Max-Fluss; Reserve je Fach ueber Grenzbetrachtung."
    Row2 ws, r, "Bedeutet", "Das strukturelle Minimum (Satz von Hall): gibt es eine Faechermenge, deren gemeinsamer Bedarf die gemeinsame qualifizierte Kapazitaet uebersteigt - unabhaengig von jeder Zuteilung. Findet auch Sammel-Engpaesse."
    Row2 ws, r, "Bedeutet NICHT", "Kein Stundenplan: keine Zeitkollisionen, Raeume, Wuensche, Teilzeit. Nutzt das volle Soll; ungemappte AGs und fixierte Sonderstunden bleiben aussen vor (dafuer die Residual-Variante)."

    SubHead ws, r, "Engpass_Residual (strukturell, mit Fixierungen)"
    Row2 ws, r, "So berechnet", "Wie Engpass_MaxFluss, aber das Deputat wird um den fixierten Unterricht gekuerzt und der fixierte gemappte Bedarf gilt als gedeckt. Block B verteilt zusaetzlich die Ueberlast je Fachgruppe."
    Row2 ws, r, "Bedeutet", "Der noch OFFENE strukturelle Engpass, nachdem der bereits fixierte Unterricht beruecksichtigt ist."
    Row2 ws, r, "Bedeutet NICHT", "Ohne Fixierungen identisch zu Engpass_MaxFluss."

    SubHead ws, r, "Neueinstellung_Faecher (zu besetzende Faecher)"
    Row2 ws, r, "So berechnet", "Je Fachgruppe wird testweise eine Lehrkraft eingefuegt. Absorptionsdecke = max. Zusatz-WSt, die dort noch produktiv unterzubringen sind; Nutzen 1 Stelle = Defizit-Abbau einer Stelle nur in diesem Fach."
    Row2 ws, r, "Bedeutet", "Welche Faecher eine Neueinstellung aufnehmen koennen (voll besetzbar), welche nur in Kombination, welche gesaettigt sind (Stunden nicht placierbar)."
    Row2 ws, r, "Bedeutet NICHT", "Waehlt nicht die optimale Kombination mehrerer Stellen; betrachtet je Fach eine Einzelstelle."

    SubHead ws, r, "Kandidaten_MaxFluss (Profil-Bewertung, strukturell)"
    Row2 ws, r, "So berechnet", "Je Profil wird eine Phantom-Lehrkraft (Deputat + Fachgruppen) eingefuegt und der Defizit-Abbau gemessen. Block KOMBINATION fuegt alle gleichzeitig ein (real genutzt je Kandidat); Block KUMULATIV addiert in Zeilenreihenfolge auf."
    Row2 ws, r, "Bedeutet", "Struktureller Effekt konkreter Profile - einzeln, gemeinsam, kumulativ. 'nicht placierbar' = Stunden, die im Fach keinen Restbedarf mehr finden."
    Row2 ws, r, "Bedeutet NICHT", "Keine Stundenplan-Pruefung; strukturelles Gegenstueck zur solverbasierten Neueinstellung_Simulation. Beide sollten dieselbe Richtung zeigen."

    r = r + 1

    ' ================= Teil 4: Lehrerliste pflegen =================
    SecHead ws, r, "4) LEHRERLISTE PFLEGEN - Makros, Blatt und Spalten"
    HeadRow ws, r, "Begriff", "Erklaerung"
    SubHead ws, r, "Reihenfolge der Makros"
    Row2 ws, r, "1. Lehrerliste_Abgleichen", "Zuerst ausfuehren, solange KlassenUV noch alle Lehrkraefte enthaelt. Nimmt Lehrkraefte aus 'Lehrer Stamm Untis" & _
        "', die in der Lehrerliste fehlen, vor der Zeile SUMME auf (gruen markiert) - mit den Faechern, die sie laut Kl" & _
        "assenUV schon unterrichten, der Klassenleitung aus 'Stammdaten Klassen' und den Soll-Anrechnungen. Loescht nac" & _
        "h Rueckfrage Lehrkraefte, die nicht in den Stammdaten stehen; Neueinstellungsprofile (Name mit '+' oder in Neu" & _
        "einstellung_Eingabe) bleiben."
    Row2 ws, r, "2. Lehrerliste_BestandEintragen", "Erst ausfuehren, nachdem in KlassenUV die Lehrkraefte geloescht sind, die ihren Bestandsunterricht nicht zwing" & _
        "end behalten muessen - sonst zaehlt auch Unterricht mit, der neu verteilt wird. Schreibt Wert Bestand und Bila" & _
        "nz Bestand in die Lehrerliste. Darf beliebig oft laufen."
    SubHead ws, r, "Blatt und Spalten"
    Row2 ws, r, "Lehrerliste_Abgleich", "Ergebnis von Lehrerliste_Abgleichen: je Lehrkraft die Aktion (neu / geloescht / behalten), Faecher, Soll-Anrec" & _
        "hnungen, Klassenleitung und Hinweise. Hinweise mit 'bitte pruefen' (z. B. Soll 0 in Untis) von Hand klaeren. W" & _
        "ird bei jedem Lauf neu geschrieben."
    Row2 ws, r, "Wert Bestand", "Spalte der Lehrerliste rechts neben Soll-Anrechnungen: Summe der Spalte 'Wert =' aller Zeilen in KlassenUV, in" & _
        " denen die Lehrkraft steht - nach dem Fixieren also der Wert des fixierten Unterrichts."
    Row2 ws, r, "Bilanz Bestand", "Wert Bestand minus Soll-Anrechnungen (Formel). Positiv = Ueberlast, negativ = Unterlast durch den bereits zuge" & _
        "wiesenen Unterricht."
    Row2 ws, r, "MaxUeberlast und CP-SAT", "CP-SAT behandelt MaxUeberlast als harte Grenze fuer die gesamte Last einschliesslich des fixierten Unterrichts" & _
        ". Wer mit CP-SAT optimiert, muss MaxUeberlast deshalb an die Bilanz anpassen: Ist die Bilanz Bestand groesser " & _
        "als MaxUeberlast, MaxUeberlast mindestens auf die Bilanz anheben. Sonst erhaelt die Lehrkraft keine weitere St" & _
        "unde, und Stunden, die nur sie uebernehmen koennte, bleiben unbesetzt."

    ' Formatierung
    ws.Columns("A:A").ColumnWidth = 30
    ws.Columns("B:B").ColumnWidth = 95
    ws.Columns("B:B").WrapText = True
    ws.rows("1:" & r).VerticalAlignment = xlTop

Ende:
    Application.ScreenUpdating = True
    Exit Sub
Fehler:
    Application.ScreenUpdating = True
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub SecHead(ws As Worksheet, ByRef r As Long, t As String)
    ws.Cells(r, 1).Value = t
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Interior.Color = RGB(31, 73, 125)
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Font.Color = RGB(255, 255, 255)
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 12
    r = r + 1
End Sub

Private Sub HeadRow(ws As Worksheet, ByRef r As Long, a As String, b As String)
    ws.Cells(r, 1).Value = a: ws.Cells(r, 2).Value = b
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Interior.Color = RGB(217, 217, 217)
    r = r + 1
End Sub

Private Sub SubHead(ws As Worksheet, ByRef r As Long, t As String)
    ws.Cells(r, 1).Value = t
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Color = RGB(31, 73, 125)
    r = r + 1
End Sub

Private Sub Row2(ws As Worksheet, ByRef r As Long, a As String, b As String)
    ws.Cells(r, 1).Value = a
    ws.Cells(r, 2).Value = b
    r = r + 1
End Sub
