using System.Diagnostics;
using System.Text.Json;
using PowerTables.Core;
using PowerTables.Core.IO;

namespace PowerTables.Tests;

/// <summary>Foglio da 200.000 celle (20.000 righe x 10 colonne di valori) con una catena di 20.000 formule: apertura, ricalcolo, modifica, "scorrimento" (testo visibile), salvataggio, annulla.</summary>
[Trait("Category", "Load")]
public class Perf200kTests
{
    [Fact]
    public void ChainOf20kFormulasOver200kCells_StaysResponsive()
    {
        const int Rows = 20_000, Cols = 10;
        string f = Path.Combine(TestUtil.Root, "tests", "work", "perf200k-" + Guid.NewGuid().ToString("N") + ".xlsx");
        Directory.CreateDirectory(Path.GetDirectoryName(f)!);
        var t = new Dictionary<string, long>(); var sw = Stopwatch.StartNew();
        void Lap(string n) { t[n] = sw.ElapsedMilliseconds; sw.Restart(); }
        try
        {
            var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
            var rnd = new Random(3);
            for (int r = 1; r <= Rows; r++)
            {
                for (int c = 1; c <= Cols; c++) s.Put(r, c, Cell.FromValue(c == 2 ? "t" + r % 50 : (double)rnd.Next(1000)));
                s.Put(r, 11, new Cell { F = new FormulaInfo { Text = r == 1 ? "A1" : $"K{r - 1}+A{r}" } });   // catena: somma cumulata
                s.DirtyRows.Add(r);
            }
            Lap("build");
            wb.RecalcAll(); Lap("recalcAllFirst");
            XlsxWriter.Save(wb, f); Lap("saveFirst");
            wb = XlsxReader.Open(f); s = wb.Sheets[0]; Lap("open");
            wb.RecalcAll(); Lap("recalcAllAfterOpen");
            double before = (double)s.GetValue(Rows, 11)!;
            wb.Do("e", () => wb.SetValue(s, 1, 1, 100000.0)); Lap("editFirstCellChain");     // 20.000 formule a valle
            double after = (double)s.GetValue(Rows, 11)!;
            Assert.True(after > before + 90000, $"catena non ricalcolata: {before} -> {after}");
            // scorrimento: 200 finestre da 45 righe x 20 colonne a posizioni casuali (testo come lo disegna la griglia)
            var ci = System.Globalization.CultureInfo.GetCultureInfo("it-IT"); int shown = 0;
            for (int k = 0; k < 200; k++) { int r0 = rnd.Next(1, Rows - 45); for (int r = r0; r < r0 + 45; r++) for (int c = 1; c <= 12; c++) shown += wb.DisplayText(s, r, c, ci).Length; }
            Lap("scroll200windows");
            wb.Undo(); Lap("undoEdit");
            Assert.Equal(before, (double)s.GetValue(Rows, 11)!);
            wb.Do("e2", () => wb.SetValue(s, 5000, 3, 1.0)); Lap("editMiddle");
            XlsxWriter.Save(wb, f); Lap("saveAfterEdit");
            Assert.True(shown > 0);
        }
        finally { File.Delete(f); File.WriteAllText(Path.Combine(TestUtil.Root, "tests", "work", "perf200k.json"), JsonSerializer.Serialize(t)); }
        // limiti larghi: servono solo a segnalare regressioni grossolane
        Assert.True(t["open"] < 15000, "apertura " + t["open"]); Assert.True(t["editFirstCellChain"] < 15000, "modifica " + t["editFirstCellChain"]);
        Assert.True(t["scroll200windows"] < 10000, "scorrimento " + t["scroll200windows"]); Assert.True(t["saveAfterEdit"] < 15000, "salvataggio " + t["saveAfterEdit"]);
    }
}
