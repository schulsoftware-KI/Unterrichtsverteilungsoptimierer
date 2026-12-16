using Google.OrTools.Sat;
using UvOptimierer.Core.Bewertung;
using UvOptimierer.Core.Fachlogik;
using UvOptimierer.Core.Modell;
using UvOptimierer.Core.Solver;

namespace UvOptimierer.CpSat;

/// <summary>
/// Drittes Lösungsverfahren: exakte Optimierung mit Google OR-Tools (CP-SAT).
/// <para>
/// Modelliert die Zuweisung als ganzzahliges Constraint-Programm. Harte Bedingungen:
/// nur fachlich qualifizierte Lehrkräfte (KannFach), kein absoluter Anti-Wunsch (Prio 3),
/// höchstens 2 UV-Wertstunden je Lehrkraft, Konsistenz (gleiche Klasse+Fach → derselbe
/// Lehrer, außer UV) sowie – falls gesetzt – die individuelle Überlastgrenze
/// <see cref="Lehrer.MaxUeberlast"/>. Die reguläre Kapazitätstoleranz und unbesetzte
/// Einträge gehen als Strafterme in die Zielfunktion ein.
/// </para>
/// <para>
/// <b>Hinweis zur Zielfunktion:</b> CP-SAT benötigt eine <em>lineare</em> Zielfunktion.
/// Optimiert werden daher die zuweisungs­lokalen, ordnungsunabhängigen Score-Anteile
/// (Klassenleitung, Wünsche/Anti-Wünsche) minus Kapazitäts- und Unbesetzt-Strafen. Die
/// last­abhängigen, ordnungsabhängigen Terme des VBA-Scores (freie-Stunden-Faktor,
/// Kontinuität, Schutzmalus) lassen sich nicht exakt linearisieren; das Ergebnis wird
/// deshalb anschließend mit demselben <see cref="Score.GesamtScore"/> wie die anderen
/// Verfahren bewertet, sodass die Lösungen vergleichbar bleiben.
/// </para>
/// <para>
/// <b>Bestandsverteilung:</b> Ist eine Bestandsverteilung geladen (<see cref="Eintrag.ReferenzLehrer"/>),
/// erhält jede Zuordnung, die die Lehrkraft laut Bestand beibehält, je Wochenstunde den Bonus
/// <see cref="ScoreParameter.CpAbweichungGewicht"/>. Das entspricht einer Strafe je abweichender
/// Wochenstunde; alle harten Bedingungen gelten unverändert.
/// </para>
/// </summary>
public sealed class CpSatSolver : ILoesungsSolver
{
    public string Name => "CP-SAT (OR-Tools)";

    private const long Scale = 100;        // Stunden → Zenti-Stunden (ganzzahlig)
    private const long ScoreScale = 100;   // Score → ganzzahlige Zielkoeffizienten

    /// <inheritdoc/>
    public string? LetzteWarnung { get; private set; }
    private const long UvGrenze = 2 * Scale;

    public bool Loese(Kontext k, string[] loesung, SolverOptionen opt)
    {
        int nE = k.NE, nL = k.NL;
        k.Toleranz = k.P.Toleranz;
        long capTol = Runden(k.P.Toleranz);

        bool hatSperre = opt.HatSperre;
        int sperrIdx = opt.HatSperre ? opt.SperrIdx : -1;
        string sperrName = opt.HatSperre ? opt.SperrName : "";

        // Ausgangszustand: alles „?", fixierte Einträge gesetzt.
        for (int e = 0; e < nE; e++) loesung[e] = "?";
        for (int e = 0; e < nE; e++)
            if (Regeln.IstFixiert(k.Eintraege[e].UrsprungsLehrer))
                loesung[e] = k.Eintraege[e].UrsprungsLehrer;

        // --------------------------------------------------------
        // Fixe Lasten + gruppen-erzwungene Zuweisungen bestimmen
        // --------------------------------------------------------
        var fixedLoad = new long[nL];
        var fixedUv = new long[nL];
        var forced = new string?[nE];   // Name, wenn Eintrag ohne Entscheidung feststeht

        // Für nicht-UV-Gruppen (Klasse+Fach) den erzwingenden Fix-Lehrer ermitteln.
        var gruppeFix = new Dictionary<string, string>(StringComparer.Ordinal);
        for (int e = 0; e < nE; e++)
        {
            var ein = k.Eintraege[e];
            if (Regeln.IstUv(ein.Fach)) continue;
            if (!Regeln.IstFixiert(ein.UrsprungsLehrer)) continue;
            string key = GruppenKey(ein);
            if (!gruppeFix.ContainsKey(key)) gruppeFix[key] = ein.UrsprungsLehrer;
        }

        for (int e = 0; e < nE; e++)
        {
            var ein = k.Eintraege[e];
            long w = Runden(ein.WertUv);
            if (Regeln.IstFixiert(ein.UrsprungsLehrer))
            {
                forced[e] = ein.UrsprungsLehrer;
                Belaste(k, fixedLoad, fixedUv, ein, ein.UrsprungsLehrer, w);
            }
            else if (!Regeln.IstUv(ein.Fach) && gruppeFix.TryGetValue(GruppenKey(ein), out var ft))
            {
                forced[e] = ft;
                loesung[e] = ft;
                Belaste(k, fixedLoad, fixedUv, ein, ft, w);
            }
        }

        // --------------------------------------------------------
        // Entscheidungs-Slots bilden (Konsistenz durch Gruppierung)
        // --------------------------------------------------------
        var slots = new List<Slot>();
        var slotProGruppe = new Dictionary<string, Slot>(StringComparer.Ordinal);

        for (int e = 0; e < nE; e++)
        {
            if (forced[e] != null) continue;   // fixiert oder gruppen-erzwungen
            var ein = k.Eintraege[e];

            if (Regeln.IstUv(ein.Fach))
            {
                slots.Add(new Slot { IstUv = true, Members = { e } });
            }
            else
            {
                string key = GruppenKey(ein);
                if (!slotProGruppe.TryGetValue(key, out var slot))
                {
                    slot = new Slot { IstUv = false };
                    slotProGruppe[key] = slot;
                    slots.Add(slot);
                }
                slot.Members.Add(e);
            }
        }

        // Kandidaten + Gewicht je Slot bestimmen.
        foreach (var slot in slots)
        {
            int rep = slot.Members[0];
            var einRep = k.Eintraege[rep];
            long weight = 0;
            foreach (int e in slot.Members) weight += Runden(k.Eintraege[e].WertUv);
            slot.Weight = weight;

            bool slotHatSperre = hatSperre && slot.Members.Contains(sperrIdx);
            for (int i = 0; i < nL; i++)
            {
                if (slotHatSperre && k.Lehrer[i].Name == sperrName) continue;
                if (!FachLogik.KannFach(k.Lehrer[i], einRep.Fach, einRep.IstOberstufe)) continue;
                if (Score.HatAntiPflicht(k, k.Lehrer[i].Name, einRep.Klasse, einRep.Fach)) continue;
                slot.Cand.Add(i);
            }
        }

        // --------------------------------------------------------
        // CP-SAT-Modell
        // --------------------------------------------------------
        var model = new CpModel();
        var teacherTerms = new List<(BoolVar, long)>[nL];
        var teacherUvTerms = new List<(BoolVar, long)>[nL];
        for (int i = 0; i < nL; i++) { teacherTerms[i] = new(); teacherUvTerms[i] = new(); }

        var ziel = LinearExpr.NewBuilder();
        bool mitBestand = k.P.CpAbweichungGewicht > 0 && Referenz.Aktiv(k);

        for (int sIdx = 0; sIdx < slots.Count; sIdx++)
        {
            var slot = slots[sIdx];
            var lits = new List<ILiteral>();
            slot.Vars = new BoolVar[slot.Cand.Count];
            for (int c = 0; c < slot.Cand.Count; c++)
            {
                int t = slot.Cand[c];
                var v = model.NewBoolVar($"x_s{sIdx}_t{t}");
                slot.Vars[c] = v;
                lits.Add(v);

                teacherTerms[t].Add((v, slot.Weight));
                if (slot.IstUv) teacherUvTerms[t].Add((v, slot.Weight));

                long koeff = 0;
                foreach (int e in slot.Members)
                    koeff += (long)Math.Round(StatischerScore(k, t, e) * ScoreScale);
                if (mitBestand)
                {
                    // Bonus je Wochenstunde, die bei der Lehrkraft laut Bestand bleibt.
                    double stunden = 0;
                    foreach (int e in slot.Members)
                        if (Referenz.GleicheLehrkraft(k.Eintraege[e].ReferenzLehrer, k.Lehrer[t].Name))
                            stunden += Referenz.Gewicht(k.Eintraege[e]);
                    if (stunden > 0)
                        koeff += (long)Math.Round(k.P.CpAbweichungGewicht * stunden * ScoreScale);
                }
                if (koeff != 0) ziel.AddTerm(v, koeff);
            }

            var un = model.NewBoolVar($"un_s{sIdx}");
            slot.Un = un;
            lits.Add(un);
            ziel.AddTerm(un, -(long)Math.Round(k.P.CpUnbesetztGewicht * ScoreScale));

            model.AddExactlyOne(lits);
        }

        // Kapazität: harte individuelle Überlastgrenze + UV-Grenze + weiche Toleranzstrafe.
        long obergrenze = 0;
        for (int e = 0; e < nE; e++) obergrenze += Runden(k.Eintraege[e].WertUv);

        // Untergrenzen für die Fehlermeldung erfassen: Da jeder Eintrag unbesetzt bleiben darf, machen
        // nur sie das Modell unlösbar – und harte Toleranzgrenzen, wenn fixer Unterricht schon darüber liegt.
        var ug = new UntergrenzenInfo();
        foreach (var slot in slots) ug.Zuvergeben += slot.Weight;
        var reichweite = new long[nL];
        var uvReichweite = new long[nL];
        foreach (var slot in slots)
            foreach (int t in slot.Cand)
            {
                if (slot.IstUv) uvReichweite[t] += slot.Weight;
                else reichweite[t] += slot.Weight;
            }

        for (int i = 0; i < nL; i++)
        {
            var lehr = k.Lehrer[i];

            // UV-Grenze (hart): fixe UV-Last + Entscheidungs-UV ≤ 2.
            if (teacherUvTerms[i].Count > 0)
            {
                long uvRest = UvGrenze - fixedUv[i];
                if (uvRest < 0) uvRest = 0;
                model.Add(SummeExpr(teacherUvTerms[i]) <= uvRest);
            }

            if (teacherTerms[i].Count == 0) continue;
            var last = SummeExpr(teacherTerms[i]);
            long bedarf = 0, moeglich = reichweite[i] + Math.Min(uvReichweite[i], Math.Max(0, UvGrenze - fixedUv[i]));

            // Individuelle Überlastgrenze (hart).
            if (lehr.MaxUeberlast is double mu)
            {
                long capMax = Runden(lehr.SollWst + mu) - fixedLoad[i];
                if (capMax < 0) capMax = 0;
                model.Add(last <= capMax);
                moeglich = Math.Min(moeglich, capMax);
            }

            // Individuelle Unterlastgrenze (hart): Gesamtlast ≥ Soll − MaxUnterlast.
            if (lehr.MaxUnterlast is double mn)
            {
                long capMin = Runden(lehr.SollWst - mn) - fixedLoad[i];
                if (capMin > 0) model.Add(last >= capMin);
                ug.MitMaxUnterlast++;
                bedarf = Math.Max(bedarf, capMin);
            }

            // Toleranzgrenzen (Zenti-Stunden), Entscheidungslast bezogen (fixe Last herausgerechnet).
            long capOben = Runden(lehr.SollWst) + capTol - fixedLoad[i];
            long capUnten = Runden(lehr.SollWst) - capTol - fixedLoad[i];

            if (k.P.HarteGrenzen)
            {
                // Toleranz hart erzwingen (kann das Modell unlösbar machen).
                model.Add(last <= capOben);
                if (capUnten > 0) model.Add(last >= capUnten);
                moeglich = Math.Min(moeglich, Math.Max(0, capOben));
                bedarf = Math.Max(bedarf, capUnten);
                if (capOben < 0)
                    ug.FixUeber.Add((lehr.Name, fixedLoad[i] / (double)Scale, (fixedLoad[i] + capOben) / (double)Scale));
            }
            if (bedarf > 0)
            {
                ug.Gefordert += bedarf;
                if (bedarf > moeglich)
                    ug.NichtErreichbar.Add((lehr.Name, (fixedLoad[i] + bedarf) / (double)Scale,
                                            (fixedLoad[i] + moeglich) / (double)Scale));
            }

            if (!k.P.HarteGrenzen)
            {
                long gUeber = (long)Math.Round(k.P.CpUeberGewicht);
                if (gUeber > 0)
                {
                    var over = model.NewIntVar(0, obergrenze, $"over_t{i}");
                    model.Add(last - over <= capOben);
                    ziel.AddTerm(over, -gUeber);   // gUeber Score-Einheiten je Überlaststunde
                }

                long gUnter = (long)Math.Round(k.P.CpUnterGewicht);
                if (gUnter > 0 && capUnten > 0)
                {
                    var under = model.NewIntVar(0, capUnten, $"under_t{i}");
                    model.Add(last + under >= capUnten);
                    ziel.AddTerm(under, -gUnter);  // gUnter Score-Einheiten je Unterlaststunde
                }
            }
        }

        model.Maximize(ziel);

        // --------------------------------------------------------
        // Lösen
        // --------------------------------------------------------
        var solver = new CpSolver();
        var parameter = new List<string> { "num_search_workers:8" };
        if (opt.ZeitlimitSek > 0) parameter.Add($"max_time_in_seconds:{opt.ZeitlimitSek.ToString(System.Globalization.CultureInfo.InvariantCulture)}");
        solver.StringParameters = string.Join(",", parameter);

        CpSolverStatus status = solver.Solve(model);
        bool loesbar = status is CpSolverStatus.Optimal or CpSolverStatus.Feasible;

        LetzteWarnung = null;
        if (!loesbar)
        {
            LetzteWarnung = status == CpSolverStatus.Infeasible
                ? UnloesbarText(ug, k.P.HarteGrenzen)
                : "CP-SAT: Innerhalb des Zeitlimits wurde keine gültige Lösung gefunden. "
                  + "Zeitlimit erhöhen oder harte Grenzen lockern.";
        }

        if (loesbar)
        {
            foreach (var slot in slots)
            {
                string name = "?";
                for (int c = 0; c < slot.Cand.Count; c++)
                {
                    if (solver.BooleanValue(slot.Vars![c]))
                    {
                        name = k.Lehrer[slot.Cand[c]].Name;
                        break;
                    }
                }
                foreach (int e in slot.Members) loesung[e] = name;
            }
        }

        // Zustand konsistent hinterlassen (IstWst aus Lösung).
        Suchhilfen.ResetIstWst(k);
        for (int e = 0; e < nE; e++)
        {
            if (Regeln.IstFixiert(k.Eintraege[e].UrsprungsLehrer)) continue;
            if (!Regeln.IstBelegt(loesung[e])) continue;
            int idx = k.LehrerIdx(loesung[e]);
            if (idx >= 0) k.Lehrer[idx].IstWst += k.Eintraege[e].WertUv;
        }

        for (int e = 0; e < nE; e++)
            if (!Regeln.IstBelegt(loesung[e])) return false;
        return loesbar;
    }

    // ------------------------------------------------------------
    // Hilfsmittel
    // ------------------------------------------------------------
    private sealed class Slot
    {
        public bool IstUv;
        public List<int> Members { get; } = new();
        public long Weight;
        public List<int> Cand { get; } = new();
        public BoolVar[]? Vars;
        public BoolVar? Un;
    }

    /// <summary>Untergrenzen je Lehrkraft, gesammelt beim Modellbau (Zenti-Stunden).</summary>
    private sealed class UntergrenzenInfo
    {
        public int MitMaxUnterlast;
        public long Gefordert;
        public long Zuvergeben;
        public List<(string Name, double Mindestens, double Hoechstens)> NichtErreichbar { get; } = new();
        public List<(string Name, double Fix, double Grenze)> FixUeber { get; } = new();
    }

    /// <summary>
    /// Erklärt, warum das Modell unlösbar ist. Da jeder Eintrag unbesetzt bleiben darf, entsteht
    /// Unlösbarkeit nur durch Untergrenzen: Spalte „MaxUnterlast“ und/oder „Harte Toleranzgrenzen“.
    /// </summary>
    private static string UnloesbarText(UntergrenzenInfo ug, bool hart)
    {
        static string Std(double h) => h.ToString("0.#", System.Globalization.CultureInfo.GetCultureInfo("de-DE"));
        string nl = Environment.NewLine + "  ";

        var quellen = new List<string>();
        if (ug.MitMaxUnterlast > 0)
            quellen.Add($"Spalte „MaxUnterlast“ der Lehrerliste (bei {ug.MitMaxUnterlast} Lehrkräften gefüllt)");
        if (hart)
            quellen.Add("„Harte Toleranzgrenzen“ = 1 (mindestens Soll − Toleranz für alle)");

        var sb = new System.Text.StringBuilder("CP-SAT: Keine zulässige Lösung.");
        if (quellen.Count > 0)
            sb.Append(nl).Append("Ursache sind harte Untergrenzen: ").Append(string.Join(" und ", quellen)).Append('.')
              .Append(ug.MitMaxUnterlast > 0 ? " „MaxUnterlast“ gilt in CP-SAT immer hart, auch bei „Harte Toleranzgrenzen“ = 0." : "");

        if (ug.FixUeber.Count > 0)
        {
            sb.Append(nl).Append("Fixierter Unterricht liegt schon über Soll + Toleranz: ")
              .Append(string.Join(", ", ug.FixUeber.Take(10)
                  .Select(x => $"{x.Name} (fix {Std(x.Fix)}, erlaubt {Std(x.Grenze)})")))
              .Append(ug.FixUeber.Count > 10 ? $" und {ug.FixUeber.Count - 10} weitere." : ".");
        }

        if (ug.NichtErreichbar.Count > 0)
        {
            const int max = 10;
            var teile = ug.NichtErreichbar.Take(max)
                .Select(x => $"{x.Name} (braucht mind. {Std(x.Mindestens)}, möglich höchstens {Std(x.Hoechstens)})");
            sb.Append(nl).Append($"Nicht erreichbar für {ug.NichtErreichbar.Count} Lehrkräfte: ")
              .Append(string.Join(", ", teile));
            if (ug.NichtErreichbar.Count > max) sb.Append($" und {ug.NichtErreichbar.Count - max} weitere");
            sb.Append(". „Möglich“ zählt alle Einträge, die die Lehrkraft fachlich übernehmen darf.");
        }
        else if (ug.FixUeber.Count > 0) { }
        else if (ug.Gefordert > ug.Zuvergeben)
        {
            sb.Append(nl).Append($"Zusammen verlangen die Untergrenzen {Std(ug.Gefordert / (double)Scale)} Std., ")
              .Append($"zu vergeben sind aber nur {Std(ug.Zuvergeben / (double)Scale)} Std.");
        }
        else
        {
            sb.Append(nl).Append("Einzeln ist jede Untergrenze erreichbar, aber nicht alle gleichzeitig, ")
              .Append("weil sich die Lehrkräfte dieselben Einträge teilen.");
        }

        sb.Append(nl).Append("Abhilfe: In „MaxUnterlast“ nur bei einzelnen Lehrkräften Werte eintragen ")
          .Append("(leere Zelle = keine Grenze, 0 = genau das Soll) bzw. „Harte Toleranzgrenzen“ auf 0 setzen; ")
          .Append("die Unterlast-Strafe wirkt dann weich.");
        return sb.ToString();
    }

    private static string GruppenKey(Eintrag e)
        => e.Klasse.ToLowerInvariant() + "\u0001" + e.Fach.ToLowerInvariant();

    private static long Runden(double stunden) => (long)Math.Round(stunden * Scale);

    private static LinearExpr SummeExpr(List<(BoolVar v, long w)> terme)
    {
        var b = LinearExpr.NewBuilder();
        foreach (var (v, w) in terme) b.AddTerm(v, w);
        return b;
    }

    private static void Belaste(Kontext k, long[] load, long[] uv, Eintrag ein, string name, long w)
    {
        int idx = k.LehrerIdx(name);
        if (idx < 0) return;
        load[idx] += w;
        if (Regeln.IstUv(ein.Fach)) uv[idx] += w;
    }

    /// <summary>Ordnungsunabhängiger Score-Anteil (Klassenleitung + Wünsche/Anti-Wünsche).</summary>
    private static double StatischerScore(Kontext k, int i, int e)
    {
        var p = k.P;
        var lehr = k.Lehrer[i];
        var ein = k.Eintraege[e];
        double sc = 0;

        if (lehr.KlassenleitungKlasse == ein.Klasse && lehr.KlassenleitungKlasse != "")
            sc += p.ScoreKl;

        int wp = Score.WunschPrioFuer(k, lehr.Name, ein.Klasse, ein.Fach, positiv: true);
        if (wp == 3) sc += p.ScoreW3;
        else if (wp == 2) sc += p.ScoreW2;
        else if (wp == 1) sc += p.ScoreW1;

        int ap = Score.WunschPrioFuer(k, lehr.Name, ein.Klasse, ein.Fach, positiv: false);
        if (ap == 2) sc -= p.ScoreA2;
        else if (ap == 1) sc -= p.ScoreA1;

        return sc;
    }
}
