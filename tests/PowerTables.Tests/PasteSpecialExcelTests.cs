using System.Text.Json;
using PowerTables.Core;
using PowerTables.Core.IO;

namespace PowerTables.Tests;

/// <summary>Incolla speciale (Trasponi, Operazione, Valori, Formule) confrontato con Excel vero via COM: stessi dati, stesse operazioni, formule e valori risultanti.</summary>
public class PasteSpecialExcelTests
{
    record Op(string Src, string Dst, int What, int OpCode, bool Transpose);

    static readonly (string A, string F)[] Setup =
    [
        ("A1", "2"), ("B1", "3"), ("C1", "=A1*10"),
        ("A5", "100"), ("B5", "t"), ("A11", "=A1+1"), ("B11", "7"),
        ("A20", "1"), ("A21", "2"), ("A22", "3"), ("B20", "=A20*2"), ("B21", "=A21*2+$A$20"), ("B22", "=A22*2"),
        ("A41", "5"), ("A42", "5"), ("A43", "5"), ("A44", "5"), ("C41", "=A41+1"), ("C42", "=A42*3"), ("C43", "=A43-2"), ("C44", "=A44/5"), ("A30", "10"), ("B30", "20"), ("A31", "=SUM(A30:B30)"), ("B31", "=A31/2"),
    ];

    static readonly Op[] Ops =
    [
        new("A1:C1", "E7", -4104, -4142, true),      // tutto + trasponi (riga -> colonna, formula con riferimento relativo)
        new("A20:B22", "E20", -4104, -4142, true),   // blocco con formule e riferimento assoluto, trasposto
        new("A1:C1", "A5", -4104, 2, false),         // somma su numero, testo e vuoto
        new("A1:C1", "A11", -4163, 4, false),        // valori x moltiplica su una formula di destinazione
        new("A1:B1", "A30", -4104, 3, false),        // sottrai
        new("A1:B1", "A31", -4104, 5, false),        // dividi su formule
        new("A31:B31", "G30", -4123, -4142, false),  // solo formule
        new("A31:B31", "G31", -4163, -4142, true),   // valori trasposti
        new("C1", "C41", -4104, 2, false),           // origine formula su destinazione formula: somma
        new("C1", "C42", -4104, 4, false),           // ... moltiplica
        new("C1", "C43", -4104, 3, false),           // ... sottrai
        new("C1", "C44", -4104, 5, false),           // ... dividi
    ];

    static readonly string[] Out = ["E7:E9", "E20:G21", "A5:C5", "A11:C11", "A30:B30", "A31:B31", "G30:H30", "G31:G32", "C41:C44"];

    static int ComCode(CellError ce) { for (int c = 2000; c < 2100; c++) if (Errors.TryFromComCode(c, out var x) && x == ce) return c; return -1; }

    [Fact, Trait("Category", "OfficeCom")]
    public void PasteSpecial_MatchesExcel()
    {
        string dir = Path.Combine(TestUtil.Root, "tests", "work", "pastespecial"); Directory.CreateDirectory(dir);
        string spec = Path.Combine(dir, "spec.json"), outp = Path.Combine(dir, "excel.json");
        File.WriteAllText(spec, JsonSerializer.Serialize(new { setup = Setup.Select(x => new { a = x.A, f = x.F }), ops = Ops.Select(o => new { src = o.Src, dst = o.Dst, what = o.What, op = o.OpCode, tr = o.Transpose }), @out = Out }));
        var (code, log) = TestUtil.PsT("excel-pastespecial.ps1", 120_000, "-SpecPath", spec, "-Out", outp);
        Assert.True(File.Exists(outp), "lo script non ha scritto il JSON: " + log);
        using var ex = TestUtil.ReadJson(outp);
        Assert.True(ex.RootElement.GetProperty("ok").GetBoolean(), "script Excel: " + ex.RootElement.GetProperty("error") + " | log: " + ex.RootElement.GetProperty("log"));
        Assert.True(ex.RootElement.GetProperty("cells").GetArrayLength() > 0, "Excel non ha restituito celle; log dello script: " + ex.RootElement.GetProperty("log") + " | uscita: " + log);
        var excel = ex.RootElement.GetProperty("cells").EnumerateArray().ToDictionary(c => c.GetProperty("a").GetString()!);

        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        foreach (var (a, f) in Setup) { Addr.TryParse(a, out var r, out var c); wb.Do("s", () => wb.SetInput(s, r, c, f)); }
        foreach (var o in Ops)
        {
            Addr.TryParseRange(o.Src, out var r1, out var c1, out var r2, out var c2); Addr.TryParse(o.Dst, out var dr, out var dc);
            var clip = wb.Copy(s, r1, c1, r2, c2);
            var what = o.What switch { -4163 => PasteWhat.Values, -4123 => PasteWhat.Formulas, -4122 => PasteWhat.Formats, _ => PasteWhat.All };
            var op = o.OpCode switch { 2 => PasteOp.Add, 3 => PasteOp.Subtract, 4 => PasteOp.Multiply, 5 => PasteOp.Divide, _ => PasteOp.None };
            wb.PasteSpecial(clip, s, dr, dc, what, op, o.Transpose);
        }
        wb.RecalcAll();

        var bad = new List<string>();
        foreach (var rng in Out)
        {
            Addr.TryParseRange(rng, out var r1, out var c1, out var r2, out var c2);
            for (int r = r1; r <= r2; r++) for (int c = c1; c <= c2; c++)
            {
                string a = Addr.A1(r, c);
                if (!excel.TryGetValue(a, out var e)) { bad.Add(a + ": manca in Excel"); continue; }
                string ef = e.GetProperty("f").GetString() ?? "", mine = wb.EditText(s, r, c), mf = mine.StartsWith('=') ? mine : "";
                string t = e.GetProperty("t").GetString()!;
                string ev = t switch { "z" => "", "e" => "#err" + e.GetProperty("e").GetInt32(), "s" => e.GetProperty("v").GetString()!, "b" => e.GetProperty("v").GetBoolean().ToString(), _ => e.GetProperty("v").GetDouble().ToString("R", System.Globalization.CultureInfo.InvariantCulture) };
                var v = s.GetValue(r, c);
                string mv = v switch { null => "", double d => d.ToString("R", System.Globalization.CultureInfo.InvariantCulture), string x => x, bool b => b.ToString(), CellError ce => "#err" + ComCode(ce), _ => v.ToString()! };
                bool fOk = (ef.StartsWith('=') ? ef : "") == mf;
                bool vOk = ev == mv || (double.TryParse(ev, System.Globalization.CultureInfo.InvariantCulture, out var d1) && double.TryParse(mv, System.Globalization.CultureInfo.InvariantCulture, out var d2) && Math.Abs(d1 - d2) < 1e-9 * Math.Max(1, Math.Abs(d1)));
                if (!fOk || !vOk) bad.Add($"{a}: Excel f='{ef}' v={ev}  |  mio f='{mf}' v={mv}");
            }
        }
        File.WriteAllLines(Path.Combine(dir, "mismatch.txt"), bad);
        Assert.True(bad.Count == 0, bad.Count + " differenze:\n" + string.Join("\n", bad));
    }
}
