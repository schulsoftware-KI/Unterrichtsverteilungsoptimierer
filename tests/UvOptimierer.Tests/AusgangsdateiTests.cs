using System.IO.Compression;
using ClosedXML.Excel;
using UvOptimierer.Core.Solver;
using UvOptimierer.Excel;
using Xunit;

namespace UvOptimierer.Tests;

/// <summary>Ergebnis direkt in die Ausgangsdatei schreiben: Makros bleiben, Sicherung entsteht.</summary>
public class AusgangsdateiTests
{
    [Fact]
    public void Schreiben_in_die_Ausgangsdatei_behaelt_Makros_und_legt_Sicherung_an()
    {
        string ordner = Path.Combine(Path.GetTempPath(), "uvopt-test-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(ordner);
        try
        {
            string datei = Path.Combine(ordner, "Mappe.xlsm");
            File.Copy(Beispieldatei(), datei);
            byte[] vbaVorher = VbaTeil(datei);
            byte[] dateiVorher = File.ReadAllBytes(datei);

            var k = new ArbeitsmappeLeser().Lies(datei);
            var roh = Enumerable.Repeat("?", k.NE).ToArray();
            string name = k.Lehrer[3].Name;
            roh[0] = name;
            var l = Loesung.Aus(k, roh, false);
            var erg = new OptimierungsErgebnis { Verfahren = "Test", Loesung1 = l, Loesung2 = l };

            string sicherung = ArbeitsmappeSchreiber.SichereKopie(datei);
            ArbeitsmappeSchreiber.PruefeSchreibbar(datei);
            new ArbeitsmappeSchreiber().SchreibeUndSpeichere(datei, datei, k, erg, nurBeste: true, parameterSchreiben: false);
            // Ein zweiter Lauf legt die Diagnose-Tabellen neu an, ohne Namenskonflikt.
            new ArbeitsmappeSchreiber().SchreibeUndSpeichere(datei, datei, k, erg, nurBeste: true, parameterSchreiben: false);

            Assert.Equal(Path.Combine(ordner, "Mappe_Sicherung.xlsm"), sicherung);
            Assert.Equal(dateiVorher, File.ReadAllBytes(sicherung));
            Assert.Equal(vbaVorher, VbaTeil(datei));
            Assert.False(File.Exists(Path.Combine(ordner, "Mappe.uvopt-tmp.xlsm")));

            using var wb = new XLWorkbook(datei);
            var ws = wb.Worksheet("Klassen");
            int cL1 = ws.Row(1).CellsUsed().First(c => c.GetString() == "Lehrer (L1)").Address.ColumnNumber;
            Assert.Equal(name, ws.Cell(k.Eintraege[0].Zeile, cL1).GetString());
            Assert.True(wb.Worksheets.Contains("Diagnose1"));

            // Diagnose-Tabellen lassen sich über die Spaltenköpfe sortieren und filtern.
            var diag = wb.Worksheet("Diagnose1");
            var auslastung = diag.Tables.FirstOrDefault(t => t.Name == "tblDiagnose1_Auslastung");
            Assert.NotNull(auslastung);
            Assert.True(auslastung!.ShowAutoFilter);
            Assert.Equal("Lehrer", auslastung.HeadersRow().Cell(1).GetString());
            Assert.Equal(k.NL, auslastung.DataRange.RowCount());
            Assert.Contains(diag.Tables, t => t.Name == "tblDiagnose1_NichtBelegt");
            Assert.Contains(wb.Worksheet("FachgruppenLehrer").Tables, t => t.Name == "tblFachgruppenLehrer_Faecher");
        }
        finally
        {
            try { Directory.Delete(ordner, true); } catch (IOException) { }
        }
    }

    [Fact]
    public void PruefeSchreibbar_meldet_geoeffnete_Datei()
    {
        string datei = Path.Combine(Path.GetTempPath(), "uvopt-lock-" + Guid.NewGuid().ToString("N") + ".xlsx");
        File.WriteAllText(datei, "x");
        try
        {
            using (new FileStream(datei, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                var ex = Assert.Throws<IOException>(() => ArbeitsmappeSchreiber.PruefeSchreibbar(datei));
                Assert.Contains("noch geöffnet", ex.Message);
            }
            ArbeitsmappeSchreiber.PruefeSchreibbar(datei);   // wieder frei: keine Ausnahme
        }
        finally
        {
            File.Delete(datei);
        }
    }

    private static byte[] VbaTeil(string pfad)
    {
        using var zip = ZipFile.OpenRead(pfad);
        var eintrag = zip.GetEntry("xl/vbaProject.bin") ?? throw new InvalidOperationException("vbaProject.bin fehlt");
        using var s = eintrag.Open();
        using var ms = new MemoryStream();
        s.CopyTo(ms);
        return ms.ToArray();
    }

    private static string Beispieldatei()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null && !File.Exists(Path.Combine(dir.FullName, "Beispieldatei.xlsm"))) dir = dir.Parent;
        return dir == null
            ? throw new FileNotFoundException("Beispieldatei.xlsm nicht gefunden")
            : Path.Combine(dir.FullName, "Beispieldatei.xlsm");
    }
}
