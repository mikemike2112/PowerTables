using System.IO.Compression;
using System.Text;
using PowerTables.Core;
using PowerTables.Core.IO;

namespace PowerTables.Tests;

public class BugfixTests
{
    static string Tmp(string n) { string d = Path.Combine(TestUtil.Root, "tests", "work", "bugfix"); Directory.CreateDirectory(d); return Path.Combine(d, n); }

    [Fact]
    public void CsvLeadingApostropheAndEqualsStayLiteral()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        Csv.Import(wb, s, "'abc,=1+1\r\n");
        Assert.Equal("'abc", s.GetValue(1, 1));
        Assert.Equal("=1+1", s.GetValue(1, 2));
    }

    [Fact]
    public void SaveWithEmptySheetViewsDoesNotThrow()
    {
        string a = Tmp("a.xlsx"), b = Tmp("b.xlsx");
        var wb = XlsxWriter.CreateNew(); wb.SetValue(wb.Sheets[0], 1, 1, 1.0); XlsxWriter.Save(wb, a);
        File.Copy(a, b, true);
        using (var z = ZipFile.Open(b, ZipArchiveMode.Update))
        {
            var e = z.Entries.First(x => x.FullName.StartsWith("xl/worksheets/sheet"));
            string xml; using (var r = new StreamReader(e.Open())) xml = r.ReadToEnd();
            xml = System.Text.RegularExpressions.Regex.Replace(xml, @"<sheetViews>.*?</sheetViews>|<sheetViews\s*/>", "");
            xml = xml.Replace("<sheetData", "<sheetViews/><sheetData");
            e.Delete(); var ne = z.CreateEntry(e.FullName); using var w = new StreamWriter(ne.Open(), new UTF8Encoding(false)); w.Write(xml);
        }
        var wb2 = XlsxReader.Open(b);
        wb2.SetFreeze(wb2.Sheets[0], 1, 0);
        XlsxWriter.Save(wb2, b);
        Assert.Equal(1, XlsxReader.Open(b).Sheets[0].FrozenRows);
    }

    [Fact]
    public void ReplaceDoesNotTurnNumbersIntoText()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.SetValue(s, 1, 1, 123.0); wb.SetValue(s, 2, 1, 456.0); wb.SetValue(s, 3, 1, "a2b");
        int n = wb.ReplaceAll(s, "2", "x", ci: System.Globalization.CultureInfo.InvariantCulture);   // 123 -> "1x3" non è un numero: resta
        Assert.Equal(123.0, s.GetValue(1, 1)); Assert.Equal(456.0, s.GetValue(2, 1)); Assert.Equal("axb", s.GetValue(3, 1)); Assert.Equal(1, n);
        wb.ReplaceAll(s, "4", "7", ci: System.Globalization.CultureInfo.InvariantCulture);   // 456 -> 756 è un numero
        Assert.Equal(756.0, s.GetValue(2, 1));
    }

    [Fact]
    public void CsvReadFileDetectsEncoding()
    {
        string p = Tmp("enc.csv");
        File.WriteAllBytes(p, [(byte)'c', (byte)'a', (byte)'f', 0xE9]);   // Windows-1252, UTF-8 non valido
        Assert.Equal("café", Csv.ReadFile(p));
        File.WriteAllBytes(p, Encoding.UTF8.GetBytes("café"));
        Assert.Equal("café", Csv.ReadFile(p));
        File.WriteAllBytes(p, [.. Encoding.UTF8.GetPreamble(), .. Encoding.UTF8.GetBytes("é")]);
        Assert.Equal("é", Csv.ReadFile(p));
    }

    [Fact]
    public void CutPasteMovesReferencesInsteadOfShifting()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { wb.SetValue(s, 1, 1, 5.0); wb.SetFormula(s, 1, 2, "A1*2"); wb.SetFormula(s, 1, 4, "A1+B1"); wb.SetFormula(s, 1, 5, "SUM(A1:B1)"); });
        var clip = wb.Copy(s, 1, 1, 1, 2, true);   // taglia A1:B1
        wb.Paste(clip, s, 5, 1);                   // incolla in A5:B5
        Assert.Equal(5.0, s.GetValue(5, 1));
        Assert.Equal("A5*2", wb.EditText(s, 5, 2).TrimStart('='));
        Assert.Equal("A5+B5", wb.EditText(s, 1, 4).TrimStart('='));
        Assert.Equal("SUM(A5:B5)", wb.EditText(s, 1, 5).TrimStart('='));
        Assert.Equal(15.0, s.GetValue(1, 4));
        // formula spostata che punta fuori dal blocco: non cambia
        wb.Do("y", () => wb.SetFormula(s, 9, 1, "C1+1"));
        wb.Paste(wb.Copy(s, 9, 1, 9, 1, true), s, 10, 1);
        Assert.Equal("C1+1", wb.EditText(s, 10, 1).TrimStart('='));
        wb.Undo(); wb.Undo(); wb.Undo();
        Assert.Equal("A1+B1", wb.EditText(s, 1, 4).TrimStart('='));
    }

    [Fact]
    public void ValidationUnsupportedTypeOrEmptyListNeverBlocks()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        System.Xml.Linq.XNamespace m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        s.DataVal.Add(new System.Xml.Linq.XElement(m + "dataValidation", new System.Xml.Linq.XAttribute("type", "custom"), new System.Xml.Linq.XAttribute("showErrorMessage", 1), new System.Xml.Linq.XAttribute("sqref", "A1"), new System.Xml.Linq.XElement(m + "formula1", "ISNUMBER(A1)")));
        Assert.Null(wb.CheckInput(s, 1, 1, "testo"));
        wb.SetValidation(s, 2, 1, 2, 1, new DvSpec("list", "between", "$Z$1:$Z$3", ShowError: true));   // origine vuota
        Assert.Null(wb.CheckInput(s, 2, 1, "qualsiasi"));
    }

    [Fact]
    public void CutPasteAcrossSheetsKeepsAndFollowsReferences()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var t = wb.AddSheet("Altro");
        wb.Do("x", () =>
        {
            wb.SetValue(s, 1, 1, 5.0); wb.SetValue(s, 2, 1, 7.0);
            wb.SetFormula(s, 1, 2, "A1+A2");     // B1: A1 dentro il blocco, A2 fuori
            wb.SetFormula(s, 1, 4, "A1*2");      // D1 resta: deve seguire A1
            wb.SetFormula(t, 1, 1, "'" + s.Name + "'!A1+1");   // altro foglio: deve seguire
        });
        wb.Paste(wb.Copy(s, 1, 1, 1, 2, true), t, 4, 1);   // taglia A1:B1 → Altro!A4:B4
        Assert.Equal(5.0, t.GetValue(4, 1));
        Assert.Equal($"A4+{Lexer_Q(s.Name)}!A2", wb.EditText(t, 4, 2).TrimStart('='));
        Assert.Equal("Altro!A4*2", wb.EditText(s, 1, 4).TrimStart('='));
        Assert.Equal("A4+1", wb.EditText(t, 1, 1).TrimStart('='));
        Assert.Equal(12.0, t.GetValue(4, 2)); Assert.Equal(10.0, s.GetValue(1, 4));
    }
    static string Lexer_Q(string n) => n.All(char.IsLetterOrDigit) ? n : "'" + n + "'";

    [Fact]
    public void DeletingTableHeaderRowRemovesTableAndFileReopens()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { wb.SetValue(s, 1, 1, "A"); wb.SetValue(s, 1, 2, "B"); wb.SetValue(s, 2, 1, 1.0); wb.SetValue(s, 2, 2, 2.0); wb.SetValue(s, 3, 1, 3.0); });
        wb.CreateTable(s, 1, 1, 3, 2, true);
        string p = Tmp("tbl.xlsx"); XlsxWriter.Save(wb, p);
        var wb2 = XlsxReader.Open(p); var s2 = wb2.Sheets[0];
        Assert.Single(s2.Tables);
        wb2.DeleteLines(s2, true, 1, 1);          // via l'intestazione
        Assert.Empty(s2.Tables);
        XlsxWriter.Save(wb2, p);
        var wb3 = XlsxReader.Open(p);
        Assert.Empty(wb3.Sheets[0].Tables); Assert.Equal(1.0, wb3.Sheets[0].GetValue(1, 1));
        wb2.Undo(); Assert.Single(s2.Tables);     // annullabile
        // eliminare tutte le righe di dati lascia solo l'intestazione: tabella tolta
        wb2.DeleteLines(s2, true, 2, 2);
        Assert.Empty(s2.Tables);
    }
}
