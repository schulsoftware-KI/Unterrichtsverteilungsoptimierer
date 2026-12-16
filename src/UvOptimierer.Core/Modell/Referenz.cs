namespace UvOptimierer.Core.Modell;

/// <summary>
/// Bestandsverteilung (Referenz): eine bereits bestehende Unterrichtsverteilung, von der eine
/// neue Lösung möglichst wenig abweichen soll. Die Lehrkraft laut Bestand steht je Eintrag in
/// <see cref="Eintrag.ReferenzLehrer"/>; CP-SAT belohnt jede beibehaltene Wochenstunde mit
/// <see cref="ScoreParameter.CpAbweichungGewicht"/>.
/// </summary>
public static class Referenz
{
    /// <summary>Eine Zeile der Bestandsverteilung (nach dem Aufteilen von Klassenangaben).</summary>
    public readonly record struct Zeile(string Klasse, string Fach, string Lehrer);

    /// <summary>Ergebnis des Vergleichs einer Lösung mit dem Bestand.</summary>
    public sealed record Vergleich(int MitBestand, int Gleich, int Abweichend,
                                   double WstMitBestand, double WstAbweichend);

    /// <summary>Hat mindestens ein Eintrag eine Lehrkraft laut Bestand?</summary>
    public static bool Aktiv(Kontext k) => k.Eintraege.Any(e => Regeln.IstBelegt(e.ReferenzLehrer));

    /// <summary>Gewicht eines Eintrags in Wochenstunden (WSt, ersatzweise der Wert).</summary>
    public static double Gewicht(Eintrag e) => e.Wst > 0 ? e.Wst : e.WertUv;

    /// <summary>Vergleicht zwei Lehrernamen ohne Rücksicht auf Groß-/Kleinschreibung und Leerzeichen.</summary>
    public static bool GleicheLehrkraft(string? a, string? b)
        => string.Equals(a?.Trim(), b?.Trim(), StringComparison.OrdinalIgnoreCase);

    /// <summary>Gruppenschlüssel Klasse + Fach (wie die Konsistenzgruppen im CP-SAT-Modell).</summary>
    public static string Schluessel(string klasse, string fach)
        => klasse.Trim().ToLowerInvariant() + "\u0001" + fach.Trim().ToLowerInvariant();

    /// <summary>
    /// Ordnet die Bestandszeilen den Einträgen zu und setzt <see cref="Eintrag.ReferenzLehrer"/>.
    /// Innerhalb gleicher Klasse + gleichem Fach erhalten zuerst fixierte Einträge die passende
    /// Lehrkraft, die übrigen Einträge die restlichen Bestandszeilen der Reihe nach.
    /// </summary>
    /// <returns>Anzahl der Einträge mit Bestand und Anzahl der Bestandszeilen ohne passenden Eintrag.</returns>
    public static (int Zugeordnet, int OhnePartner) Zuordnen(IReadOnlyList<Eintrag> eintraege, IEnumerable<Zeile> zeilen)
    {
        foreach (var e in eintraege) e.ReferenzLehrer = "?";

        var bestand = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        foreach (var z in zeilen)
        {
            string key = Schluessel(z.Klasse, z.Fach);
            if (!bestand.TryGetValue(key, out var liste)) bestand[key] = liste = new List<string>();
            string l = z.Lehrer.Trim();
            liste.Add(l == "" ? "?" : l);
        }

        var proGruppe = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        for (int i = 0; i < eintraege.Count; i++)
        {
            string key = Schluessel(eintraege[i].Klasse, eintraege[i].Fach);
            if (!proGruppe.TryGetValue(key, out var liste)) proGruppe[key] = liste = new List<int>();
            liste.Add(i);
        }

        int ohnePartner = 0;
        foreach (var (key, frei) in bestand)
        {
            if (!proGruppe.TryGetValue(key, out var idxs)) { ohnePartner += frei.Count; continue; }
            var rest = new List<string>(frei);
            var offen = new List<int>();
            foreach (int i in idxs)
            {
                string fix = eintraege[i].UrsprungsLehrer;
                if (Regeln.IstFixiert(fix))
                {
                    int j = rest.FindIndex(t => GleicheLehrkraft(t, fix));
                    if (j >= 0) { eintraege[i].ReferenzLehrer = rest[j]; rest.RemoveAt(j); continue; }
                }
                offen.Add(i);
            }
            foreach (int i in offen)
            {
                if (rest.Count == 0) break;
                eintraege[i].ReferenzLehrer = rest[0];
                rest.RemoveAt(0);
            }
            ohnePartner += rest.Count;
        }

        int zugeordnet = eintraege.Count(e => Regeln.IstBelegt(e.ReferenzLehrer));
        return (zugeordnet, ohnePartner);
    }

    /// <summary>Vergleicht eine Zuweisung (je Eintrag ein Lehrername oder „?") mit dem Bestand.</summary>
    public static Vergleich Vergleiche(Kontext k, IReadOnlyList<string> zuweisung)
    {
        int mit = 0, gleich = 0, abw = 0;
        double wstMit = 0, wstAbw = 0;
        for (int e = 0; e < k.NE; e++)
        {
            var ein = k.Eintraege[e];
            if (!Regeln.IstBelegt(ein.ReferenzLehrer)) continue;
            double g = Gewicht(ein);
            mit++; wstMit += g;
            if (GleicheLehrkraft(ein.ReferenzLehrer, zuweisung[e])) gleich++;
            else { abw++; wstAbw += g; }
        }
        return new Vergleich(mit, gleich, abw, wstMit, wstAbw);
    }
}
