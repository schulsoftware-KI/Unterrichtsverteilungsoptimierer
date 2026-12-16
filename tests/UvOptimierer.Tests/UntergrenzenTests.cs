using UvOptimierer.Core.Modell;
using UvOptimierer.Core.Solver;
using UvOptimierer.CpSat;
using Xunit;

namespace UvOptimierer.Tests;

public class UntergrenzenTests
{
    [Fact]
    public void Meldung_nennt_Lehrkraft_deren_MaxUnterlast_nicht_erreichbar_ist()
    {
        // T1 braucht mindestens 10 − 1 = 9 Stunden, kann aber nur den 4-stündigen Eintrag übernehmen.
        var t1 = new Lehrer { Name = "T1", SollWst = 10, MaxUnterlast = 1 }; t1.Faecher[0] = "D";
        var e = new Eintrag { Klasse = "5a", Fach = "D", Wst = 4, WertUv = 4, Zeile = 2 };
        var solver = new CpSatSolver();

        new Optimierer(solver).Loese(Kontext(new[] { t1 }, new[] { e }), nurEine: true);

        Assert.NotNull(solver.LetzteWarnung);
        Assert.Contains("MaxUnterlast", solver.LetzteWarnung);
        Assert.Contains("T1 (braucht mind. 9, möglich höchstens 4)", solver.LetzteWarnung);
    }

    [Fact]
    public void Meldung_vergleicht_Summe_der_Untergrenzen_mit_den_Stunden()
    {
        // Jede Lehrkraft könnte ihre 4 Stunden einzeln erreichen, zusammen fehlen aber 4.
        var t1 = new Lehrer { Name = "T1", SollWst = 4, MaxUnterlast = 0 }; t1.Faecher[0] = "D";
        var t2 = new Lehrer { Name = "T2", SollWst = 4, MaxUnterlast = 0 }; t2.Faecher[0] = "D";
        var e = new Eintrag { Klasse = "5a", Fach = "D", Wst = 4, WertUv = 4, Zeile = 2 };
        var solver = new CpSatSolver();

        new Optimierer(solver).Loese(Kontext(new[] { t1, t2 }, new[] { e }), nurEine: true);

        Assert.NotNull(solver.LetzteWarnung);
        Assert.Contains("Zusammen verlangen die Untergrenzen 8 Std.", solver.LetzteWarnung);
    }

    [Fact]
    public void Ohne_Untergrenzen_gibt_es_immer_eine_zulaessige_Loesung()
    {
        var t1 = new Lehrer { Name = "T1", SollWst = 10, MaxUeberlast = 0 }; t1.Faecher[0] = "D";
        var e = new Eintrag { Klasse = "5a", Fach = "D", Wst = 4, WertUv = 4, Zeile = 2 };
        var solver = new CpSatSolver();

        var erg = new Optimierer(solver).Loese(Kontext(new[] { t1 }, new[] { e }), nurEine: true);

        Assert.Null(solver.LetzteWarnung);
        Assert.Equal("T1", erg.Loesung1.Zuweisung[0]);
    }

    private static Kontext Kontext(Lehrer[] lehrer, Eintrag[] eintraege)
        => new(lehrer, eintraege, Array.Empty<Wunsch>(), new ScoreParameter { Zeitlimit = 10 });
}
