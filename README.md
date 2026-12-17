# UV-Optimierer

Portierung des VBA-Systems zur **Unterrichtsverteilung** nach C# / .NET 8.
Excel bleibt Datenformat: Das Programm liest die Blätter `Lehrerliste`, `Klassen`,
`Parameter` und `Lehrerwünsche`, optimiert die Verteilung und schreibt zwei
alternative Lösungen zurück in `Klassen` (Spalten **D** = Lösung 1, **E** = Lösung 2).

## Projektaufbau

```
UvOptimierer.sln
├─ src/
│  ├─ UvOptimierer.Core     Modell + Bewertung + Solver (keine Excel-/UI-Abhängigkeit)
│  ├─ UvOptimierer.Excel    Einlesen/Zurückschreiben via ClosedXML
│  ├─ UvOptimierer.CpSat    CP-SAT-Solver auf Basis von Google OR-Tools
│  ├─ UvOptimierer.App      Konsolen-Runner
│  └─ UvOptimierer.Ui       WinForms-Oberfläche (net8.0-windows)
└─ tests/
   └─ UvOptimierer.Tests    xUnit-Tests (Fachlogik, Score, Solver)
```

`Core` bleibt bewusst frei von externen Abhängigkeiten. OR-Tools steckt nur in
`CpSat`, Excel nur in `Excel`, WinForms nur in `Ui`.

### Core im Detail
- `Modell/` – `Lehrer`, `Eintrag`, `Wunsch`, `ScoreParameter`, `Regeln`, `Kontext`
  (`Kontext` ersetzt die globalen VBA-Variablen und trägt den veränderlichen Laufzeitzustand).
- `Fachlogik/FachLogik` – `FachStamm`, `KannFach`, `IstOberstufenFach`, Präfix-Erkennung
  (1:1-Portierung inkl. G-/L-Gruppen-Matching).
- `Bewertung/Score` – `Berechne` (= `BerechneScore`) und `GesamtScore` (= `SA_GesamtScore`).
- `Solver/` – `ILoesungsSolver`, `BacktrackingSolver` (Backtracking + Constraint-Propagation),
  `SaSolver` (Simulated Annealing mit Greedy-MRV-Start), `Optimierer`
  (2-Lösungen-Orchestrierung, SA mit Backtracking-Warmstart).

## Verfahren
- **Backtracking + CP** – iteratives Backtracking, MRV-Heuristik, Arc-Consistency,
  Toleranz-Fallback. Deterministisch.
- **Simulated Annealing** – Greedy-MRV-Start (bzw. Backtracking-Warmstart), dann
  Reassign/Swap-Nachbarschaft mit geometrischer Abkühlung; Konsistenz-Nachbearbeitung.
- **CP-SAT (OR-Tools)** – ganzzahliges Constraint-Programm mit harten Bedingungen
  (Fach-Eignung, UV ≤ 2, Konsistenz, individuelle Überlastgrenze) und linearer
  Ersatz-Zielfunktion (Klassenleitung + Wünsche minus Kapazitäts-/Unbesetzt-Strafen).
  Die last­abhängigen Score-Terme sind nicht exakt linearisierbar; das Ergebnis wird
  daher mit demselben `GesamtScore` wie die übrigen Verfahren bewertet und bleibt so
  vergleichbar. Optional lässt sich eine CP-SAT-Lösung später per SA nachpolieren.

Beide Verfahren erzeugen zwei Lösungen: Lösung 2 sperrt den ersten nicht-fixierten
belegten Eintrag der ersten Lösung und erzwingt so eine Alternative.

## Bestandsverteilung (CP-SAT): möglichst wenig Abweichung

CP-SAT kann neben allen harten Bedingungen eine bestehende Verteilung berücksichtigen und
sucht dann Lösungen, die möglichst wenige Wochenstunden anders vergeben.

- **Blatt:** frei benannt, im Aufbau von `KlassenUV` (Lehrer, Fach, Klasse(n), optional
  Ignore (i)) oder von `Klassen` (Klasse, Fach, Lehrer (L1) – ersatzweise Lehrer oder Fix).
  Zuordnung je Klasse + Fach wie beim Untis-Import (`Referenz.Zuordnen`).
- **Parameter** (Blatt `Parameter`, nur über das Label gefunden; in `Beispieldatei.xlsm` schon
  am Ende des Blatts vorhanden): `Bestandsverteilung (Blatt)`
  und `CP-SAT Abweichungs-Strafe (Score/Std)` (Standard 30, 0 = nur auswerten); im Editor
  Kategorie „6 Bestandsverteilung“, in der Konsole `--bestand <Blatt>` und
  `--bestand-gewicht <n>`.
- **Modell:** Jede Zuordnung, die die Lehrkraft laut Bestand beibehält, erhält je Wochenstunde
  den Bonus = Abweichungs-Strafe. Unbesetzt bleibt dadurch nichts zusätzlich, harte Regeln
  gelten unverändert.
- **Auswertung:** Protokoll (Abweichungen je Lösung) und Abschnitt 5 der Diagnoseblätter.
  Bedarfsanalyse und Simulation lesen die Mappe ohne Bestand (`LiesOhneBestand`).

## Individuelle Überlastgrenze
Neue optionale Spalte **„Max-Überlast"** in `Lehrerliste` (Header wird dynamisch gesucht;
fehlt sie, gilt keine Grenze). Wo gesetzt, gilt `IstWst ≤ SollWst + Max-Überlast`:
im Backtracking als **harte** Bedingung, im Simulated Annealing als **Strafterm**.

## Für Anwender: Programm ohne Installation

Die Datei `UvOptimierer.Ui.exe` im [Releases-Bereich](https://github.com/schulsoftware-KI/Unterrichtsverteilungsoptimierer/releases)
ist eine eigenständige Einzeldatei (self-contained): Sie enthält die .NET-Laufzeit, ClosedXML
und Google OR-Tools. Auf dem Windows-Rechner muss **kein .NET installiert** sein –
herunterladen und starten genügt. Eine Schritt-für-Schritt-Anleitung steht in der
[Kurzanleitung](https://schulsoftware-ki.github.io/Unterrichtsverteilungsoptimierer/kurzfassung.html)
bzw. in `Kurzfassung UV-Erstellung.docx`.

### Release-Datei erzeugen

Das Publish-Profil `src/UvOptimierer.Ui/Properties/PublishProfiles/win-x64.pubxml` baut diese
Einzeldatei (Windows x64, self-contained, native Bibliotheken eingebettet):

```bash
dotnet publish src/UvOptimierer.Ui -c Release -p:PublishProfile=win-x64
# Ergebnis: src/UvOptimierer.Ui/bin/Release/net8.0-windows/win-x64/publish/UvOptimierer.Ui.exe
```

Wichtig: Nur die Datei im Ordner `publish` ist eigenständig. Die gleichnamige kleine Datei eine
Ebene höher (`win-x64`) ist nur der Starter und braucht die DLLs daneben.

Beim Veröffentlichen eines Releases auf GitHub baut der Workflow `.github/workflows/release.yml`
diese Datei automatisch und hängt sie zusammen mit Beispieldatei, Anleitungen und den
VBA-Modulen aus `vba/` an das Release. Jeder Pull Request wird über `.github/workflows/build.yml`
gebaut und getestet.

Ändern sich später nur Anleitungen oder Beispieldatei: *Actions → Release-Dateien → Run workflow*,
bei „Tag“ das Release (z. B. `v2026.12.16`) und bei „Quelle“ `main` eintragen. Der Workflow ersetzt
dann Anleitungen, Beispieldatei und VBA-Module im Release; die Programmdatei bleibt unverändert,
außer „Programmdatei neu bauen“ ist angehakt.

## Excel-Makro: UV-Vergleich mit Untis

`vba/UV_Vergleich.bas` vergleicht die Untis-Unterrichtsverteilung (Blatt im Aufbau von
`KlassenUV`, mit allen Lehrkräften) mit den Lösungen im Blatt `Klassen` (Lehrer L1–L4).
In `Beispieldatei.xlsm` ist das Modul bereits enthalten; in eigene Arbeitsmappen einmal im
VBA-Editor (Alt+F11) über *Datei → Datei importieren* holen, dann `UV_Vergleich_Erstellen` starten.

**Tipp – Sicherung vor dem Ersetzen durch „?“:** Bevor in `KlassenUV` die nicht fixierten
Lehrkräfte gelöscht oder durch „?“ ersetzt werden, das Blatt kopieren (Rechtsklick aufs
Blattregister → *Verschieben oder kopieren* → *Kopie erstellen*) und z. B. `KlassenUV_Untis`
nennen. Diese Kopie mit der vollständigen Untis-Verteilung gibt man später beim Vergleich als
Untis-Blatt an. Der Import nach `Klassen` liest nur `KlassenUV`, die Kopie stört also nicht.

Ergebnis:

- Blatt `UV_Vergleich`: Legende mit Zählung je Status und Lösung, Tabelle `tblUVVergleich`
  je Klasse/Fach; Lösungsspalten farbig (gleich, geändert, neu besetzt, unbesetzt, offen,
  nur in einer Quelle).
- Blatt `UV_Vergleich_Lehrer`: Tabelle `tblUVLehrer` (je Lehrkraft und Eintrag: bleibt / neu /
  abgegeben) und `tblUVLehrerBilanz` (Soll, Wert vorher/nachher, Differenz).
- Sortieren nach Lehrern, Klassen oder Fächern: Knöpfe auf den Blättern bzw.
  `UV_Vergleich_NachLehrer`, `UV_Vergleich_NachKlasse`, `UV_Vergleich_NachFach`.

Die Zuordnung folgt `UntisImport_KlassenUV_nach_Klassen` (Klassen an Leerzeichen/Semikolon
getrennt, „Ignore (i)“ übersprungen, WSt/Wert anteilig); innerhalb gleicher Klasse + Fach wird
über Fix, dann über die Lehrkraft der gewählten Lösung, dann der Reihe nach gepaart.
Die Quelltexte in `vba/` sind in Windows-1252 mit CRLF gespeichert (`.gitattributes`: `*.bas -text`).

## Excel-Makros: Lehrerliste abgleichen, Bestand und Bilanz

Beide Module sind in `Beispieldatei.xlsm` enthalten; in eigene Arbeitsmappen über den VBA-Editor
(*Datei → Datei importieren*) holen. Reihenfolge in der Datenvorbereitung:

1. `vba/mLehrerlisteAbgleich.bas` → **`Lehrerliste_Abgleichen`**, solange `KlassenUV` noch alle
   Lehrkräfte enthält: nimmt fehlende Lehrkräfte aus `Lehrer Stamm Untis` vor der Zeile `SUMME`
   auf (Fächer aus `KlassenUV`, Klassenleitung aus `Stammdaten Klassen`, Soll-Anrechnungen),
   löscht nach Rückfrage Lehrkräfte ohne Stammdaten (Neueinstellungsprofile bleiben) und listet
   alle Änderungen im Blatt `Lehrerliste_Abgleich`.
2. `vba/mLehrerBestand.bas` → **`Lehrerliste_BestandEintragen`**, erst nachdem in `KlassenUV` die
   nicht fixierten Lehrkräfte gelöscht sind: schreibt `Wert Bestand` (Summe „Wert =“ je Lehrkraft)
   und `Bilanz Bestand` (= Wert Bestand − Soll-Anrechnungen, Überlast positiv) rechts neben
   `Soll-Anrechnungen`. Die Überschriften enthalten bewusst weder „Überlast“ noch „Unterlast“,
   damit das Programm weiterhin `MaxUeberlast`/`MaxUnterlast` findet.

Für CP-SAT `MaxUeberlast` mindestens auf die `Bilanz Bestand` anheben: Die Grenze gilt hart für die
Gesamtlast einschließlich des fixierten Unterrichts. `Erlaeuterung_Schreiben` beschreibt die
Makros im Blatt „Erläuterung“, Teil 4.

## Excel-Makros: Optimierung und nachträgliche Verbesserung

`vba/Unterrichtsoptimierung.bas` ist das Kernmodul der Excel-Makros (Backtracking, Simulated
Annealing, `NachtraeglicheVerbesserung`). Es legt die Tabellen in den Diagnoseblättern und in
`FachgruppenLehrer` wie das Programm als sortierbare Excel-Tabellen an. In `Beispieldatei.xlsm`
enthalten; in eigenen Arbeitsmappen das alte Modul entfernen und die Datei importieren.

## Build & Ausführung (Entwicklung)

> Voraussetzungen zum Bauen aus dem Quellcode: .NET SDK 8.0 und Internetzugang beim ersten Build (NuGet stellt
> `ClosedXML` und `Google.OrTools` wieder her). Das `Ui`-Projekt zielt auf
> `net8.0-windows` und baut/läuft nur unter Windows; `Core`, `Excel`, `CpSat` und `App`
> sind plattformunabhängig.

```bash
dotnet restore
dotnet build -c Release
dotnet test                      # Tests ausführen

# Optimieren (SA ist Standard):
dotnet run --project src/UvOptimierer.App -- "UV-Muster_anon_Claude.xlsm" --sa
# Backtracking bzw. CP-SAT, eigener Ausgabepfad:
dotnet run --project src/UvOptimierer.App -- "eingabe.xlsm" --bt -o "ergebnis.xlsm"
dotnet run --project src/UvOptimierer.App -- "eingabe.xlsm" --cpsat

# Grafische Oberfläche (nur Windows):
dotnet run --project src/UvOptimierer.Ui
```

Optionen: `--sa` / `--bt` / `--cpsat`, `-o <ausgabe>`, `--original`, `--seed <n>` (reproduzierbare
SA-Läufe). Ohne `-o` wird `<datei>_Ergebnis.<ext>` geschrieben. Mit `--original` schreibt der
Runner in die Eingabedatei und legt vorher `<datei>_Sicherung.<ext>` an. Das Zeitlimit der
Solver kommt aus dem Parameter-Blatt (Zeile 15).

## Status
Umgesetzt: alle drei Verfahren (SA, Backtracking, CP-SAT), Excel-I/O, Konsolen-Runner
und WinForms-Oberfläche. Als Nächstes sinnvoll: Import/Konsistenzprüfung,
Auswertungs-/Diagnose-Sheets und optionales SA-Nachpolieren der CP-SAT-Lösung.

---

## Unterrichtsverteilung (UV) erstellen und nach Untis zurückspielen

Dieser Abschnitt beschreibt den vollständigen Ablauf von den Untis-Rohdaten bis zur
fertigen Verteilung und zurück nach Untis.

### Überblick über die Datenflüsse

Das C#-Programm ist die **Optimierungsstufe**. Es liest die aufbereiteten Blätter
`Lehrerliste`, `Klassen`, `Lehrerwünsche`, `Parameter` und `Fachgruppen` und schreibt die
Verteilung sowie die Auswertungen zurück. Die **Aufbereitung** der Untis-Rohdaten in diese
Blätter erfolgt vorgelagert (in der Beispieldatei über die Blätter `Lehrer Stamm Untis`
und `KlassenUV` samt zugehörigem VBA-Vorverarbeitungsschritt).

```
Untis  ──►  "Lehrer Stamm Untis"  ──►  Soll-Anrechnungen  ──►  "Lehrerliste"  ┐
Untis  ──►  "KlassenUV"           ──────────────────────────►  "Klassen"      ├─►  C#-Optimierung
                                                                              ┘        │
                                                                                       ▼
                                    "Klassen" Spalte D (Lehrer L1)  ──►  zurück nach Untis
```

### Schritt für Schritt

1. **Lehrer-Stammdaten aus Untis exportieren** und in das Blatt `Lehrer Stamm Untis`
   einfügen. Daraus werden die Soll-Anrechnungen (Soll/Woche − Anrechnung) berechnet und in
   die Spalte `Soll-Anrechnungen` der `Lehrerliste` geschrieben.
2. **Unterrichtsverteilung aus Untis exportieren** und in das Blatt `KlassenUV` einfügen
   (vor dem Ersetzen der nicht fixierten Lehrkräfte durch „?“ am besten eine Kopie des Blatts
   als `KlassenUV_Untis` anlegen – sie dient später dem Vergleich mit `UV_Vergleich_Erstellen`);
   daraus wird das Blatt `Klassen` befüllt (Klasse, Fach, Wochenstunden, ggf. fixierte
   Lehrkräfte in Spalte F).
3. **Lehrerliste vervollständigen**: je Lehrkraft die unterrichtbaren Fächer, die
   Klassenleitung und – optional – individuelle Grenzen (siehe unten).
4. **Optimieren** (Oberfläche: Datei wählen, Verfahren steht auf CP-SAT, „Optimieren"; oder
   Konsole `UvOptimierer.App <datei.xlsm>`). Die Oberfläche schreibt das Ergebnis standardmäßig
   direkt in die gewählte Mappe (Makros bleiben erhalten) und legt vorher `<datei>_Sicherung.<ext>`
   an; ist die Datei noch in Excel geöffnet, bricht sie vor dem Rechnen ab. Ohne den Haken
   „Ergebnis in die Ausgangsdatei schreiben“ – und in der Konsole ohne `--original` – entsteht
   `<datei>_Ergebnis.<ext>`.
5. **Ergebnis nach Untis zurückspielen**: Die zugeteilten Lehrkräfte stehen im Blatt
   `Klassen` in **Spalte D** („Lehrer (L1)"). Diese Spalte wird zusammen mit Klasse und Fach
   in das Untis-Import-Format übernommen (in der Regel manuell bzw. über die gewohnte
   Untis-Importmaske für die Unterrichtsverteilung). Einen automatischen Rück-Export nach
   Untis enthält das Programm derzeit **nicht**. In der Arbeitsmappe erledigt das das
   Excel-Makro `GPU002_LehrerExport`: Es liest die aus Untis exportierte `GPU002.TXT` ein und
   ersetzt jeden Lehrer (auch „?") durch den aus Spalte „Lehrer (L1)"; die Datei wird danach
   wieder nach Untis importiert.

### Zwingend benötigte Spalten in „Lehrer Stamm Untis"

Diese Spalten werden **über die Kopfzeile** gesucht (Position egal, Überschrift muss exakt
passen; alternative Schreibweisen in Klammern):

| Überschrift        | Bedeutung                                  |
|--------------------|--------------------------------------------|
| `Name`             | Lehrerkürzel/-name (Schlüssel)             |
| `Soll/Woche` (`Soll/Wo`) | Soll-Deputat pro Woche               |
| `Anrechnung` (`Anrechnungen`) | Anrechnungsstunden                |

Fehlt eine dieser Überschriften, bricht die Vorverarbeitung mit einer Meldung ab.

### Spaltenerkennung über die Kopfzeile

Das Programm findet die Spalten inzwischen **über die Überschriften in Zeile 1** (bzw. bei
den Parametern über das Label in Spalte A). Spalten dürfen also verschoben werden, solange
die Überschrift stimmt. Feste Positionen dienen nur noch als Rückfall, falls eine Überschrift
fehlt. Erkannt werden (Groß-/Kleinschreibung, Umlaute, Leer- und Sonderzeichen egal):

**Blatt `Lehrerliste`:** `Name`; `Fach 1` … `Fach 20`; `Klassenleitung`; `Soll-Anrechnungen`
(auch „Soll-Anrechnung"/„Soll Anrechnung"); optional `MaxUeberlast`/`Max-Überlast` und
`MaxUnterlast`/`Max-Unterlast` (an beliebiger Stelle). Ein eingetragener Wert gilt in CP-SAT immer
hart, unabhängig von „Harte Toleranzgrenzen“; leere Zelle = keine Grenze, 0 = genau das Soll. Die
Beispieldatei belegt beide Spalten mit 1 vor. Ist das Modell unlösbar, nennt das Protokoll die
Untergrenzen-Quelle und die Lehrkräfte, deren Untergrenze nicht erreichbar ist.

**Blatt `Klassen`:** `Klasse`; `Fach`; `WSt` (auch „Wochenstunden"); `Fix`; `Wert`;
`Lehrer (L1)` … `Lehrer (L4)` (Ergebnisspalten – werden gefunden oder, falls nicht vorhanden,
an fester Position ergänzt).

**Blatt `Lehrerwünsche`:** `Lehrer`; `Klasse` (Wunschklasse); `nicht in Klasse` (Anti-Klasse);
die beiden `Prio`-Spalten werden der Wunsch- bzw. Anti-Klasse anhand ihrer Reihenfolge zugeordnet.

**Blatt `Parameter`:** Jede Zeile wird über ihr Label in Spalte A erkannt (z. B. „Toleranz…",
„Faktor Überlastung", „CP-SAT Überlast-Strafe…", „Globale Max-Überlast…"), der Wert steht in
der Spalte mit der Überschrift `Wert`.

**Blatt `Fachgruppen`:** Kopfzeile mit `Fach (Kuerzel)` und `Fachgruppe` wird automatisch gesucht.

> Damit ist der frühere Zwang zu festen Spaltenpositionen entfallen. Wichtig bleibt nur, dass
> die **Überschriften** vorhanden und eindeutig sind.
