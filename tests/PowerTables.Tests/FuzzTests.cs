using PowerTables.Core;
using PowerTables.Core.IO;
namespace PowerTables.Tests;
public class FuzzTests
{
    [Fact]
    public void RandomEditsSaveReopenAndValidate()
    {
        var log = new System.Text.StringBuilder(); int bad = 0;
        for (int seed = 0; seed < 60; seed++)
        {
            var rnd = new Random(seed);
            var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var t = wb.AddSheet("Altro");
            string p = Path.Combine(TestUtil.Root, "tests", "work", $"fuzz{seed}.xlsx");
            ClipData? clip = null;
            var ops = new List<string>();
            for (int i = 0; i < 80; i++)
            {
                int op = rnd.Next(34); int r = rnd.Next(1, 12), c = rnd.Next(1, 6), r2 = r + rnd.Next(0, 4), c2 = c + rnd.Next(0, 3);
                var sh = rnd.Next(4) == 0 ? t : s;
                string desc = $"op{op} r{r} c{c} r2{r2} c2{c2} sheet{sh.Name}";
                try
                {
                    switch (op)
                    {
                        case 0: case 1: case 2: wb.Do("i", () => wb.SetInput(sh, r, c, new[] { "1", "abc", "=A1+1", "=SUM(A1:B3)", "=Altro!A1*2", "=Foglio1!B2", "2,5", "", "=SUM(Tabella1[Colonna1])", "=[@Colonna1]*2", "=SUM(A1:A3,C1:C2)", "=SUM(A1:B3 B2:C4)", "Colonna1", "Intestazione" }[rnd.Next(14)])); break;
                        case 3: wb.InsertLines(sh, rnd.Next(2) == 0, rnd.Next(1, 8), rnd.Next(1, 3)); break;
                        case 4: wb.DeleteLines(sh, rnd.Next(2) == 0, rnd.Next(1, 8), rnd.Next(1, 3)); break;
                        case 5: wb.Sort(sh, r, c, r2, c2, [(c, rnd.Next(2) == 0)], rnd.Next(2) == 0); break;
                        case 6: clip = wb.Copy(sh, r, c, r2, c2, rnd.Next(2) == 0); break;
                        case 7: if (clip != null) wb.Paste(clip, sh, r, c); break;
                        case 8: wb.Merge(sh, r, c, r2, c2); break;
                        case 9: wb.AutoFill(sh, r, c, r2, c2, r2 + 3, c2); break;
                        case 10: wb.Undo(); break;
                        case 11: wb.Redo(); break;
                        case 12: wb.SetComment(sh, r, c, "nota"); break;
                        case 13: wb.SetFreeze(sh, rnd.Next(3), rnd.Next(3)); break;
                        case 14: if (r2 > r && c2 >= c) wb.CreateTable(sh, r, c, r2, c2, true); break;
                        case 15: wb.SetValidation(sh, r, c, r2, c2, new DvSpec("whole", "between", "1", "5")); break;
                        case 17: wb.SetAutoFilter(sh, r, c, r2 + 1, c2); break;
                        case 18: if (sh.Filter != null) wb.SetColumnFilter(sh, sh.Filter.C1, new HashSet<string> { "1" }); break;
                        case 19: wb.ReplaceAll(sh, "1", "2"); break;
                        case 20: wb.AddChart(sh, r, c, r2 + 1, c2 + 1, "col"); break;
                        case 21: wb.RenameSheet(sh, "N" + rnd.Next(5)); break;
                        case 22: wb.AddShape(sh, r, c, false, "rect", "t"); break;
                        case 23: wb.SetPrintArea(sh, (r, c, r2, c2)); break;
                        case 24: wb.Do("f", () => wb.FormatRange(sh, r, c, r2, c2, x => x with { FillColor = "FFFF0000" })); break;
                        case 25: wb.InsertCells(sh, r, c, r2, c2, rnd.Next(2) == 0); break;
                        case 26: wb.DeleteCells(sh, r, c, r2, c2, rnd.Next(2) == 0); break;
                        case 27: wb.HideLines(sh, rnd.Next(2) == 0, r, r2, rnd.Next(2) == 0); break;
                        case 28: wb.SetSheetHidden(sh, rnd.Next(2) == 0); break;
                        case 29: if (clip != null) wb.PasteSpecial(clip, sh, r, c, (PasteWhat)rnd.Next(4), (PasteOp)rnd.Next(5), rnd.Next(2) == 0); break;
                        case 30: if (sh.Tables.Count > 0) { if (rnd.Next(3) == 0) wb.RemoveTable(sh, sh.Tables[0]); else wb.RenameTable(sh, sh.Tables[0], "T" + rnd.Next(4)); } break;
                        case 31: wb.SetHeaderFooter(sh, "&L&A&R&D", "&CPagina &P di &N"); break;
                        case 32: wb.SetFitToPages(sh, rnd.Next(0, 3), rnd.Next(0, 3)); break;
                        case 33: wb.SetPrintScale(sh, rnd.Next(5, 450)); break;
                        case 16: XlsxWriter.Save(wb, p); var w2 = XlsxReader.Open(p); if (w2.Sheets.Count != 2) throw new Exception("sheets"); break;
                    }
                }
                catch (Exception e) when (e is ArgumentException or InvalidOperationException or FormatException) { }
                catch (Exception e) { bad++; log.AppendLine($"seed {seed} step {i} {desc}: {e.GetType().Name}: {e.Message}\n{e.StackTrace?.Split('\n').FirstOrDefault()}"); break; }
            }
            try { XlsxWriter.Save(wb, p); var rw = XlsxReader.Open(p); for (int si = 0; si < wb.Sheets.Count; si++) foreach (var kv in wb.Sheets[si].Cells) { int rr = Addr.Row(kv.Key), cc = Addr.Col(kv.Key); var a = wb.Sheets[si].GetValue(rr, cc); var b = rw.Sheets[si].GetValue(rr, cc); if (!Equals(a, b) && !(a is double da && b is double db && Math.Abs(da - db) < 1e-9)) { bad++; log.AppendLine($"seed {seed} diff sheet{si} {Addr.A1(rr, cc)}: [{a}] vs [{b}] f={kv.Value.F?.Text}"); break; } } using var d = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(p, false); var errs = new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(d).Take(2).ToList(); if (errs.Count > 0) { bad++; log.AppendLine($"seed {seed} validator: {errs[0].Description} @ {errs[0].Path?.XPath}"); } }
            catch (Exception e) { bad++; log.AppendLine($"seed {seed} final: {e.GetType().Name}: {e.Message}"); }
            // annullando tutto si torna al foglio vuoto (stessi fogli, nessuna cella)
            try
            {
                int guard = 0; while (wb.CanUndo && guard++ < 5000) wb.Undo();
                foreach (var shx in wb.Sheets) if (shx.Cells.Any(kv => !kv.Value.IsEmpty)) { bad++; log.AppendLine($"seed {seed} undo-all: {shx.Name} ha ancora celle, es. {Addr.A1(Addr.Row(shx.Cells.First(kv => !kv.Value.IsEmpty).Key), Addr.Col(shx.Cells.First(kv => !kv.Value.IsEmpty).Key))}"); break; }
            }
            catch (Exception e) { bad++; log.AppendLine($"seed {seed} undo-all: {e.GetType().Name}: {e.Message}"); }
        }
        File.WriteAllText(Path.Combine(TestUtil.Root, "tests", "work", "fuzz-log.txt"), log.ToString());
        Assert.True(bad == 0, log.ToString().Substring(0, Math.Min(3000, log.Length)));
    }
}
