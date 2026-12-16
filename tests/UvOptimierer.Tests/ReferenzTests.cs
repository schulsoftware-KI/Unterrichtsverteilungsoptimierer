using UvOptimierer.Core.Modell;
using UvOptimierer.Core.Solver;
using UvOptimierer.CpSat;
using Xunit;

namespace UvOptimierer.Tests;

public class ReferenzTests
{
    [Fact]
    public void Zuordnen_setzt_Bestand_je_Klasse_und_Fach()
    {
        var e1 = new Eintrag { Klasse = "5a", Fach = "D", Wst = 4 };
        var e2 = new Eintrag { Klasse = "5a", Fach = "M", Wst = 4 };
        var e3 = new Eintrag { Klasse = "6b", Fach = "E", Wst = 3 };
        var zeilen = new[]
        {
            new Referenz.Zeile("5A", "d", "T1"),      // Groß-/Kleinschreibung egal
            new Referenz.Zeile("5a", "M", "T2"),
            new Referenz.Zeile("7c", "BI", "T3"),     // ohne passenden Eintrag
        };

        var (zugeordnet, ohnePartner) = Referenz.Zuordnen(new[] { e1, e2, e3 }, zeilen);

        Assert.Equal(2, zugeordnet);
        Assert.Equal(1, ohnePartner);
        Assert.Equal("T1", e1.ReferenzLehrer);
        Assert.Equal("T2", e2.ReferenzLehrer);
        Assert.Equal("?", e3.ReferenzLehrer);
    }

    [Fact]
    public void Zuordnen_bevorzugt_fixierte_Lehrkraft_in_gleicher_Gruppe()
    {
        var frei = new Eintrag { Klasse = "AG", Fach = "SP", Wst = 2 };
        var fix = new Eintrag { Klasse = "AG", Fach = "SP", Wst = 2, UrsprungsLehrer = "T2" };
        var zeilen = new[] { new Referenz.Zeile("AG", "SP", "T1"), new Referenz.Zeile("AG", "SP", "T2") };

        Referenz.Zuordnen(new[] { frei, fix }, zeilen);

        Assert.Equal("T2", fix.ReferenzLehrer);
        Assert.Equal("T1", frei.ReferenzLehrer);
    }

    [Fact]
    public void Vergleiche_zaehlt_Abweichungen_in_Eintraegen_und_Stunden()
    {
        var k = ZweiLehrerEinFach(out var e);
        e.ReferenzLehrer = "T2";

        var gleich = Referenz.Vergleiche(k, new[] { "T2" });
        var anders = Referenz.Vergleiche(k, new[] { "T1" });

        Assert.Equal(1, gleich.MitBestand);
        Assert.Equal(0, gleich.Abweichend);
        Assert.Equal(1, anders.Abweichend);
        Assert.Equal(4, anders.WstAbweichend);
    }

    [Fact]
    public void CpSat_behaelt_Bestand_wenn_die_Strafe_den_Klassenleitungsbonus_uebersteigt()
    {
        // T1 ist Klassenleitung der 5a (Bonus 100). Bestand: T2. 4 WSt × 30 = 120 > 100 → T2.
        var k = ZweiLehrerEinFach(out var e, abweichung: 30);
        e.ReferenzLehrer = "T2";

        var erg = new Optimierer(new CpSatSolver()).Loese(k, nurEine: true);

        Assert.Equal("T2", erg.Loesung1.Zuweisung[0]);
    }

    [Fact]
    public void CpSat_ignoriert_Bestand_bei_Strafe_null()
    {
        var k = ZweiLehrerEinFach(out var e, abweichung: 0);
        e.ReferenzLehrer = "T2";

        var erg = new Optimierer(new CpSatSolver()).Loese(k, nurEine: true);

        Assert.Equal("T1", erg.Loesung1.Zuweisung[0]);   // Klassenleitungsbonus entscheidet
    }

    private static Kontext ZweiLehrerEinFach(out Eintrag e, double abweichung = 30)
    {
        var t1 = new Lehrer { Name = "T1", SollWst = 10, KlassenleitungKlasse = "5a" }; t1.Faecher[0] = "D";
        var t2 = new Lehrer { Name = "T2", SollWst = 10 }; t2.Faecher[0] = "D";
        e = new Eintrag { Klasse = "5a", Fach = "D", Wst = 4, WertUv = 4, Zeile = 2 };
        var p = new ScoreParameter { ScoreKl = 100, CpAbweichungGewicht = abweichung, Zeitlimit = 10 };
        return new Kontext(new[] { t1, t2 }, new[] { e }, Array.Empty<Wunsch>(), p);
    }
}
