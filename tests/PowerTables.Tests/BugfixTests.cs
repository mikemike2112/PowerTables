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

    static System.Xml.Linq.XElement Dv(string type, string sqref, string f) { System.Xml.Linq.XNamespace m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; return new(m + "dataValidation", new System.Xml.Linq.XAttribute("type", type), new System.Xml.Linq.XAttribute("sqref", sqref), new System.Xml.Linq.XElement(m + "formula1", f)); }

    [Fact]
    public void CutPasteMovesNamesRulesAndCharts()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var t = wb.AddSheet("Altro"); string n = s.Name;
        wb.Do("x", () => { for (int r = 1; r <= 3; r++) { wb.SetValue(s, r, 1, "k" + r); wb.SetValue(s, r, 2, r * 1.0); } });
        wb.Names["Dati"] = $"{n}!$A$1:$B$3"; wb.Names["Fuori"] = $"{n}!$A$1:$C$3";
        s.DataVal.Add(Dv("list", "A1", "x"));                    // dentro il blocco: si sposta
        t.DataVal.Add(Dv("list", "C1", $"{n}!$A$1:$A$3"));       // su un altro foglio: l'origine segue
        s.CondFmt.Add(new System.Xml.Linq.XElement((System.Xml.Linq.XNamespace)"http://schemas.openxmlformats.org/spreadsheetml/2006/main" + "conditionalFormatting", new System.Xml.Linq.XAttribute("sqref", "B1:B3")));
        wb.AddObject(s, new SheetObject { Kind = ObjKind.Chart, R1 = 1, C1 = 5, R2 = 8, C2 = 10, Chart = new ChartSpec("col", null, [new ChartSeries("S", $"{n}!$B$1:$B$3", $"{n}!$A$1:$A$3")]) });
        wb.Paste(wb.Copy(s, 1, 1, 3, 2, true), s, 10, 4);        // A1:B3 → D10:E12
        Assert.Equal($"{n}!$D$10:$E$12", wb.Names["Dati"]);
        Assert.Equal($"{n}!$A$1:$C$3", wb.Names["Fuori"]);       // solo in parte nel blocco: invariato
        Assert.Equal("D10", (string?)s.DataVal[0].Attribute("sqref"));
        Assert.Equal($"{n}!$D$10:$D$12", t.DataVal[0].Elements().First(e => e.Name.LocalName == "formula1").Value);
        Assert.Equal("E10:E12", (string?)s.CondFmt[0].Attribute("sqref"));
        var ch = s.Objects.Single(o => o.Kind == ObjKind.Chart).Chart!.Series[0];
        Assert.Equal($"{n}!$E$10:$E$12", ch.Values); Assert.Equal($"{n}!$D$10:$D$12", ch.Categories);
        wb.Undo();
        Assert.Equal($"{n}!$A$1:$B$3", wb.Names["Dati"]); Assert.Equal("A1", (string?)s.DataVal[0].Attribute("sqref"));
        Assert.Equal($"{n}!$B$1:$B$3", s.Objects.Single(o => o.Kind == ObjKind.Chart).Chart!.Series[0].Values);
    }

    [Fact]
    public void LinesUpdateNamesOtherSheetRulesAndCharts()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var t = wb.AddSheet("Altro"); string n = s.Name;
        wb.Do("x", () => { for (int r = 1; r <= 5; r++) { wb.SetValue(s, r, 1, "k" + r); wb.SetValue(s, r, 2, r * 1.0); } wb.SetFormula(t, 1, 1, $"SUM({n}!B1:B5)"); });
        wb.Names["Dati"] = $"{n}!$A$1:$A$5";
        t.DataVal.Add(Dv("list", "C1", $"{n}!$A$1:$A$3"));
        wb.AddObject(s, new SheetObject { Kind = ObjKind.Chart, R1 = 4, C1 = 5, R2 = 10, C2 = 10, Chart = new ChartSpec("col", null, [new ChartSeries("S", $"{n}!$B$1:$B$3", $"{n}!$A$1:$A$3")]) });
        wb.InsertLines(s, true, 2, 2);
        Assert.Equal($"{n}!$A$1:$A$7", wb.Names["Dati"]);
        Assert.Equal($"{n}!$A$1:$A$5", t.DataVal[0].Elements().First(e => e.Name.LocalName == "formula1").Value);
        var o = s.Objects.Single(x => x.Kind == ObjKind.Chart);
        Assert.Equal($"{n}!$B$1:$B$5", o.Chart!.Series[0].Values); Assert.Equal((6, 12), (o.R1, o.R2));
        Assert.Equal($"SUM({n}!B1:B7)", wb.EditText(t, 1, 1).TrimStart('=')); Assert.Equal(15.0, t.GetValue(1, 1));
        wb.Undo();
        Assert.Equal($"{n}!$A$1:$A$5", wb.Names["Dati"]); Assert.Equal($"{n}!$A$1:$A$3", t.DataVal[0].Elements().First(e => e.Name.LocalName == "formula1").Value);
        o = s.Objects.Single(x => x.Kind == ObjKind.Chart); Assert.Equal((4, 10), (o.R1, o.R2)); Assert.Equal($"{n}!$B$1:$B$3", o.Chart!.Series[0].Values);
        // eliminazione dell'intero intervallo del grafico: #REF! e il file si salva e si riapre
        wb.DeleteLines(s, true, 1, 3);
        o = s.Objects.Single(x => x.Kind == ObjKind.Chart); Assert.Equal("#REF!", o.Chart!.Series[0].Values);
        Assert.Equal($"SUM({n}!B1:B2)", wb.EditText(t, 1, 1).TrimStart('='));   // la formula si accorcia, non è #REF!
        string p = Tmp("lines.xlsx"); XlsxWriter.Save(wb, p);
        var wb2 = XlsxReader.Open(p);
        using (var d = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(p, false)) Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(d));
        Assert.Equal("Dati", wb2.Names.Keys.Single());
        Assert.Equal("#REF!", wb2.Sheets[0].Objects.Single(x => x.Kind == ObjKind.Chart).Chart!.Series[0].Values);
    }

    [Theory]
    [InlineData("R1C1", "'R1C1'")]
    [InlineData("R", "'R'")]
    [InlineData("c", "'c'")]
    [InlineData("TRUE", "'TRUE'")]
    [InlineData("Dati", "Dati")]
    [InlineData("Rosso", "Rosso")]
    [InlineData("a b", "'a b'")]
    public void SheetNamesLookingLikeRefsAreQuoted(string name, string quoted) => Assert.Equal(quoted, PowerTables.Core.Formulas.Lexer.QuoteSheet(name));

    [Fact]
    public void PdfWithHugePrintAreaIsRefusedInsteadOfHanging()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.SetValue(s, 1, 1, 1.0);
        wb.SetPrintArea(s, (1, 1, Addr.MaxRow, 20));
        Assert.Throws<ArgumentException>(() => PdfExport.Export(wb, s, Tmp("huge.pdf")));
    }

    [Fact]
    public void NonFiniteNumbersAreWrittenAsErrors()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.SetValue(s, 1, 1, double.NaN); wb.SetValue(s, 1, 2, double.PositiveInfinity);
        string p = Tmp("nan.xlsx"); XlsxWriter.Save(wb, p);
        var s2 = XlsxReader.Open(p).Sheets[0];
        Assert.Equal(CellError.Num, s2.GetValue(1, 1)); Assert.Equal(CellError.Num, s2.GetValue(1, 2));
    }

    [Fact]
    public void CommentsFollowInsertedAndDeletedRows()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.SetValue(s, 1, 1, "a"); wb.SetValue(s, 2, 1, "b"); wb.SetComment(s, 1, 1, "uno"); wb.SetComment(s, 2, 1, "due");
        string p = Tmp("cm.xlsx"); XlsxWriter.Save(wb, p);
        var w = XlsxReader.Open(p); var t = w.Sheets[0];
        w.DeleteLines(t, true, 1, 1);                      // "due" sale in A1, "uno" sparisce
        Assert.Equal("due", t.Comments[Addr.Key(1, 1)].Text); Assert.Single(t.Comments);
        XlsxWriter.Save(w, p);
        var t2 = XlsxReader.Open(p).Sheets[0];
        Assert.Equal("due", t2.Comments[Addr.Key(1, 1)].Text); Assert.Single(t2.Comments); Assert.Equal("b", t2.GetValue(1, 1));
        var w3 = XlsxReader.Open(p); w3.InsertLines(w3.Sheets[0], true, 1, 2);
        XlsxWriter.Save(w3, p);
        var t3 = XlsxReader.Open(p).Sheets[0];
        Assert.Equal("due", t3.Comments[Addr.Key(3, 1)].Text); Assert.Single(t3.Comments);
        using var d = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(p, false); Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(d));
    }

    static string ChartXmlNoRefs(string path)
    {
        using var z = ZipFile.OpenRead(path);
        var e = z.Entries.Single(x => x.FullName.Contains("charts/chart") && x.FullName.EndsWith(".xml"));
        var d = System.Xml.Linq.XDocument.Load(e.Open());
        foreach (var f in d.Descendants().Where(x => x.Name.LocalName == "f")) f.Value = "X";
        return d.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
    }

    [Fact]
    public void ChartFormattingSurvivesLineInsertionInPlace()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; string n = s.Name;
        wb.Do("x", () => { for (int r = 1; r <= 5; r++) { wb.SetValue(s, r, 1, "k" + r); wb.SetValue(s, r, 2, r * 1.0); } });
        wb.AddObject(s, new SheetObject { Kind = ObjKind.Chart, R1 = 8, C1 = 1, R2 = 20, C2 = 8, Chart = new ChartSpec("col", "Titolo", [new ChartSeries("S", $"{n}!$B$1:$B$5", $"{n}!$A$1:$A$5")]) });
        string p = Tmp("chart.xlsx"), q = Tmp("chart2.xlsx"); XlsxWriter.Save(wb, p);
        // "Excel" ritocca il grafico: colore, estensione sconosciuta
        File.Copy(p, q, true);
        using (var z = ZipFile.Open(q, ZipArchiveMode.Update))
        {
            var e = z.Entries.Single(x => x.FullName.Contains("charts/chart")); string xml; using (var r = new StreamReader(e.Open())) xml = r.ReadToEnd();
            xml = xml.Replace("4472C4", "123456").Replace("</c:chartSpace>", "<c:extLst><c:ext uri=\"{X}\" xmlns:c16r2=\"urn:x\"><c16r2:foo bar=\"1\"/></c:ext></c:extLst></c:chartSpace>");
            string name = e.FullName; e.Delete(); using var w = new StreamWriter(z.CreateEntry(name).Open(), new UTF8Encoding(false)); w.Write(xml);
        }
        string before = ChartXmlNoRefs(q);
        var w2 = XlsxReader.Open(q); var s2 = w2.Sheets[0];
        w2.InsertLines(s2, true, 2, 3);
        XlsxWriter.Save(w2, q);
        Assert.Equal(before, ChartXmlNoRefs(q));                 // identico, salvo i riferimenti
        string after; using (var z = ZipFile.OpenRead(q)) after = new StreamReader(z.Entries.Single(x => x.FullName.Contains("charts/chart")).Open()).ReadToEnd();
        Assert.Contains("$B$1:$B$8", after.Replace("Foglio1!", "")); Assert.Contains("123456", after); Assert.Contains("c16r2:foo", after);
        var o = XlsxReader.Open(q).Sheets[0].Objects.Single(); Assert.Equal((11, 23), (o.R1, o.R2)); Assert.Equal($"{n}!$B$1:$B$8", o.Chart!.Series[0].Values);
        w2.Undo(); XlsxWriter.Save(w2, q);                        // annulla dopo il salvataggio: i riferimenti tornano com'erano
        using (var z = ZipFile.OpenRead(q)) after = new StreamReader(z.Entries.Single(x => x.FullName.Contains("charts/chart")).Open()).ReadToEnd();
        Assert.Contains("$B$1:$B$5", after);
    }

    [Fact]
    public void RenameSheetUpdatesChartReferences()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { wb.SetValue(s, 1, 2, 1.0); wb.SetValue(s, 2, 2, 2.0); });
        wb.AddObject(s, new SheetObject { Kind = ObjKind.Chart, R1 = 8, C1 = 1, R2 = 20, C2 = 8, Chart = new ChartSpec("col", null, [new ChartSeries("S", $"{s.Name}!$B$1:$B$2", null)]) });
        wb.RenameSheet(s, "Vendite 2024");
        Assert.Equal("'Vendite 2024'!$B$1:$B$2", s.Objects.Single().Chart!.Series[0].Values);
        wb.Undo(); Assert.Equal($"{s.Name}!$B$1:$B$2", s.Objects.Single().Chart!.Series[0].Values);
    }

    [Fact]
    public void ForeignChartReferencesFollowRowsAndNothingElseChanges()
    {
        string src = TestUtil.Corpus("office-made", "chart-column.xlsx"), p = Tmp("foreign.xlsx");
        var wb = XlsxReader.Open(src);
        wb.InsertLines(wb.Sheets[0], true, 1, 2);
        XlsxWriter.Save(wb, p);
        Assert.Equal(ChartXmlNoRefs(src), ChartXmlNoRefs(p));
        using var z = ZipFile.OpenRead(p);
        string xml = new StreamReader(z.Entries.Single(x => x.FullName.Contains("charts/chart")).Open()).ReadToEnd();
        Assert.Contains("<c:f>Foglio1!$A$4:$A$7</c:f>", xml); Assert.Contains("<c:f>Foglio1!$B$4:$B$7</c:f>", xml);
    }

    [Fact]
    public void InternalHyperlinkLocationsFollowRowsAndCuts()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var t = wb.AddSheet("Altro"); string n = s.Name;
        System.Xml.Linq.XNamespace m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        t.Links.Add(new System.Xml.Linq.XElement(m + "hyperlink", new System.Xml.Linq.XAttribute("ref", "A1"), new System.Xml.Linq.XAttribute("location", $"{n}!B5")));
        s.Links.Add(new System.Xml.Linq.XElement(m + "hyperlink", new System.Xml.Linq.XAttribute("ref", "D1"), new System.Xml.Linq.XAttribute("location", "B5")));
        wb.InsertLines(s, true, 2, 3);
        Assert.Equal($"{n}!B8", (string?)t.Links[0].Attribute("location")); Assert.Equal("B8", (string?)s.Links[0].Attribute("location"));
        wb.Undo();
        Assert.Equal($"{n}!B5", (string?)t.Links[0].Attribute("location")); Assert.Equal("B5", (string?)s.Links[0].Attribute("location"));
        wb.SetValue(s, 5, 2, "x");
        wb.Paste(wb.Copy(s, 5, 2, 5, 2, true), s, 20, 4);   // B5 → D20
        Assert.Equal($"{n}!D20", (string?)t.Links[0].Attribute("location")); Assert.Equal("D20", (string?)s.Links[0].Attribute("location"));
        wb.Undo();
        Assert.Equal($"{n}!B5", (string?)t.Links[0].Attribute("location"));
    }

    [Fact]
    public void ExtendedX14RulesFollowRows()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; wb.AddSheet("Altro"); wb.SetValue(s, 1, 1, 1.0);
        string p = Tmp("x14.xlsx"); XlsxWriter.Save(wb, p);
        const string ext = "<extLst><ext uri=\"{78C0D931-6437-407d-A8A1-4F73C1A1C5C4}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:dataValidations count=\"1\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:dataValidation type=\"list\"><x14:formula1><xm:f>Altro!$A$2:$A$4</xm:f></x14:formula1><xm:sqref>B2:B4</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>";
        using (var z = ZipFile.Open(p, ZipArchiveMode.Update))
        {
            var e = z.Entries.First(x => x.FullName.StartsWith("xl/worksheets/sheet")); string xml; using (var r = new StreamReader(e.Open())) xml = r.ReadToEnd();
            xml = xml.Replace("</worksheet>", ext + "</worksheet>"); string name = e.FullName; e.Delete(); using var w = new StreamWriter(z.CreateEntry(name).Open(), new UTF8Encoding(false)); w.Write(xml);
        }
        var w2 = XlsxReader.Open(p);
        w2.InsertLines(w2.Sheets[0], true, 1, 2);        // sul foglio con la regola: B2:B4 → B4:B6
        w2.InsertLines(w2.Sheets[1], true, 1, 1);        // sul foglio dell'elenco: A2:A4 → A3:A5
        XlsxWriter.Save(w2, p);
        using var zz = ZipFile.OpenRead(p);
        string all = string.Concat(zz.Entries.Where(x => x.FullName.StartsWith("xl/worksheets/sheet")).Select(x => new StreamReader(x.Open()).ReadToEnd()));
        Assert.Contains("<xm:sqref>B4:B6</xm:sqref>", all); Assert.Contains("<xm:f>Altro!$A$3:$A$5</xm:f>", all);
    }

    [Fact]
    public void RenameSheetUpdatesRulesAndInternalLinks()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var t = wb.AddSheet("Altro"); string n = s.Name;
        t.DataVal.Add(Dv("list", "C1", $"{n}!$A$1:$A$3"));
        t.Links.Add(new System.Xml.Linq.XElement((System.Xml.Linq.XNamespace)"http://schemas.openxmlformats.org/spreadsheetml/2006/main" + "hyperlink", new System.Xml.Linq.XAttribute("ref", "A1"), new System.Xml.Linq.XAttribute("location", $"{n}!B2")));
        wb.RenameSheet(s, "Dati nuovi");
        Assert.Equal("'Dati nuovi'!$A$1:$A$3", t.DataVal[0].Elements().First(e => e.Name.LocalName == "formula1").Value);
        Assert.Equal("'Dati nuovi'!B2", (string?)t.Links[0].Attribute("location"));
        wb.Undo();
        Assert.Equal($"{n}!$A$1:$A$3", t.DataVal[0].Elements().First(e => e.Name.LocalName == "formula1").Value);
        Assert.Equal($"{n}!B2", (string?)t.Links[0].Attribute("location"));
    }

    [Fact]
    public void RenameSheetRewritesArrayFormulaRawXml()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var t = wb.AddSheet("Altro"); string n = s.Name;
        t.Put(1, 1, new Cell { Kind = CellKind.Num, Num = 1, F = new FormulaInfo { Text = $"SUM({n}!A1:A2)>1", RawF = $"<f t=\"array\" ref=\"A1\">SUM({n}!A1:A2)&gt;1</f>" } });
        wb.RenameSheet(s, "Nuovo");
        Assert.Equal("<f t=\"array\" ref=\"A1\">SUM(Nuovo!A1:A2)&gt;1</f>", t.Get(1, 1).F!.RawF);
        wb.Undo();
        Assert.Contains($"{n}!A1:A2", t.Get(1, 1).F!.RawF);
    }

    [Fact]
    public void HideAndUnhideLinesUndoAndSurviveSave()
    {
        string f = Tmp("hide-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
            wb.Do("x", () => { for (int r = 1; r <= 4; r++) wb.SetValue(s, r, 1, r * 1.0); });
            s.RowInfoFor(4).Filtered = true; s.RowInfoFor(4).Hidden = true;      // nascosta da un filtro: non si scopre a mano
            wb.HideLines(s, true, 2, 3, true); wb.HideLines(s, false, 2, 2, true);
            Assert.True(s.Rows[2].Hidden && s.Rows[3].Hidden && s.Cols[2].Hidden); Assert.Equal(0, s.RowHeight(2));
            wb.HideLines(s, true, 1, 4, false);
            Assert.False(s.Rows[2].Hidden); Assert.True(s.Rows[4].Hidden);
            wb.Undo(); Assert.True(s.Rows[2].Hidden && s.Rows[3].Hidden);       // annulla "Scopri"
            XlsxWriter.Save(wb, f);
            var s2 = XlsxReader.Open(f).Sheets[0];
            Assert.True(s2.Rows[2].Hidden && s2.Rows[3].Hidden && s2.Cols[2].Hidden); Assert.False(s2.Rows.TryGetValue(1, out var r1) && r1.Hidden);
            wb.Undo(); wb.Undo(); Assert.False(s.Rows[2].Hidden); Assert.False(s.Cols.TryGetValue(2, out var c2) && c2.Hidden);
        }
        finally { File.Delete(f); }
    }

    [Fact]
    public void InsertAndDeleteCellsShiftDataAndReferences()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { for (int r = 1; r <= 5; r++) wb.SetValue(s, r, 1, r * 1.0); wb.SetFormula(s, 1, 2, "SUM(A1:A5)"); wb.SetFormula(s, 2, 2, "A4"); wb.SetFormula(s, 3, 2, "SUM(A1:B1)"); });
        wb.InsertCells(s, 3, 1, 3, 1, true);                       // A3 vuota, il resto scende
        Assert.Null(s.GetValue(3, 1)); Assert.Equal(3.0, s.GetValue(4, 1)); Assert.Equal(5.0, s.GetValue(6, 1));
        Assert.Equal("SUM(A1:A6)", wb.EditText(s, 1, 2).TrimStart('=')); Assert.Equal(15.0, s.GetValue(1, 2));
        Assert.Equal(4.0, s.GetValue(2, 2)); Assert.Equal("A5", wb.EditText(s, 2, 2).TrimStart('='));
        Assert.Equal("SUM(A1:B1)", wb.EditText(s, 3, 2).TrimStart('='));   // intervallo che attraversa la fascia: invariato
        wb.Undo(); Assert.Equal(3.0, s.GetValue(3, 1)); Assert.Equal("SUM(A1:A5)", wb.EditText(s, 1, 2).TrimStart('='));
        wb.Redo(); wb.Undo();
        wb.DeleteCells(s, 2, 1, 2, 1, true);                       // A2 eliminata, sopra le altre
        Assert.Equal(3.0, s.GetValue(2, 1)); Assert.Null(s.GetValue(5, 1));
        Assert.Equal("SUM(A1:A4)", wb.EditText(s, 1, 2).TrimStart('='));
        wb.Undo();
        wb.Do("h", () => { wb.SetValue(s, 5, 4, 7.0); wb.SetValue(s, 5, 5, 8.0); wb.SetFormula(s, 6, 4, "SUM(D5:E5)"); wb.SetFormula(s, 7, 4, "E5"); });
        wb.DeleteCells(s, 5, 4, 5, 4, false);                      // sposta a sinistra: E5 va in D5
        Assert.Equal(8.0, s.GetValue(5, 4)); Assert.Null(s.GetValue(5, 5));
        Assert.Equal("D5", wb.EditText(s, 7, 4).TrimStart('=')); Assert.Equal(8.0, s.GetValue(7, 4));
        wb.Undo(); Assert.Equal(7.0, s.GetValue(5, 4)); Assert.Equal(8.0, s.GetValue(5, 5));
    }

    [Fact]
    public void InsertCellsRefusedOnMergesAndTablesLeavesSheetUntouched()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { wb.SetValue(s, 1, 1, "a"); wb.SetValue(s, 1, 2, "b"); wb.SetValue(s, 2, 1, 1.0); wb.SetValue(s, 3, 1, 2.0); });
        wb.CreateTable(s, 1, 1, 3, 2, true);
        Assert.Throws<InvalidOperationException>(() => wb.InsertCells(s, 2, 1, 2, 1, true));
        Assert.Equal(1.0, s.GetValue(2, 1));
        var wb2 = XlsxWriter.CreateNew(); var s2 = wb2.Sheets[0];
        wb2.Do("x", () => { wb2.SetValue(s2, 1, 1, 1.0); wb2.SetValue(s2, 2, 1, 2.0); });
        wb2.Merge(s2, 1, 1, 1, 2);
        Assert.Throws<InvalidOperationException>(() => wb2.InsertCells(s2, 1, 2, 1, 2, true));   // la unione attraversa la fascia
        Assert.Equal(2.0, s2.GetValue(2, 1));
    }

    [Fact]
    public void HideSheetSurvivesSaveUndoAndKeepsLastVisible()
    {
        string f = Tmp("hs-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            var wb = XlsxWriter.CreateNew(); var a = wb.Sheets[0]; var b = wb.AddSheet("Due");
            wb.SetSheetHidden(b, true);
            Assert.Throws<InvalidOperationException>(() => wb.SetSheetHidden(a, true));   // l'ultimo visibile resta
            XlsxWriter.Save(wb, f);
            var wb2 = XlsxReader.Open(f);
            Assert.False(wb2.Sheets[0].Hidden); Assert.True(wb2.Sheets[1].Hidden);
            wb2.SetSheetHidden(wb2.Sheets[1], false); wb2.Undo(); Assert.True(wb2.Sheets[1].Hidden); wb2.Redo();
            XlsxWriter.Save(wb2, f);
            Assert.False(XlsxReader.Open(f).Sheets[1].Hidden);
            using var z = ZipFile.OpenRead(f);
            Assert.DoesNotContain("hidden", new StreamReader(z.GetEntry("xl/workbook.xml")!.Open()).ReadToEnd());
        }
        finally { File.Delete(f); }
    }

    [Fact]
    public void PasteSpecialValuesOperationsAndTranspose()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { wb.SetValue(s, 1, 1, 2.0); wb.SetValue(s, 1, 2, 3.0); wb.SetFormula(s, 1, 3, "A1*10"); wb.SetValue(s, 5, 1, 100.0); wb.SetValue(s, 5, 2, "t"); });
        var clip = wb.Copy(s, 1, 1, 1, 3);
        wb.PasteSpecial(clip, s, 3, 1, PasteWhat.Values, PasteOp.None, false);       // C1 era formula: arriva il valore
        Assert.Equal(20.0, s.GetValue(3, 3)); Assert.Null(s.Get(3, 3).F);
        wb.PasteSpecial(clip, s, 5, 1, PasteWhat.All, PasteOp.Add, false);           // 100+2, testo invariato, C5 vuoto+20
        Assert.Equal(102.0, s.GetValue(5, 1)); Assert.Equal("t", s.GetValue(5, 2)); Assert.Equal(1020.0, s.GetValue(5, 3));   // C5: =0+(A5*10), come Excel
        wb.PasteSpecial(clip, s, 7, 5, PasteWhat.All, PasteOp.None, true);           // 1x3 -> 3x1, la formula resta formula con i riferimenti spostati
        Assert.Equal(2.0, s.GetValue(7, 5)); Assert.Equal(3.0, s.GetValue(8, 5)); Assert.Equal("E7*10", wb.EditText(s, 9, 5).TrimStart('=')); Assert.Equal(20.0, s.GetValue(9, 5));   // A1 sta nell'area copiata: segue la trasposizione (valori di Excel)
        wb.Do("f", () => wb.SetFormula(s, 11, 1, "A1+1"));
        wb.PasteSpecial(clip, s, 11, 1, PasteWhat.Values, PasteOp.Multiply, false);   // destinazione formula: =(A1+1)*2
        Assert.Equal("(A1+1)*2", wb.EditText(s, 11, 1).TrimStart('=')); Assert.Equal(6.0, s.GetValue(11, 1));
        wb.PasteSpecial(clip, s, 3, 1, PasteWhat.Formulas, PasteOp.Divide, false);   // 2/2, 3/3, 20/20
        Assert.Equal(1.0, s.GetValue(3, 1)); Assert.Equal("20/(A3*10)", wb.EditText(s, 3, 3).TrimStart('=')); Assert.Equal(2.0, s.GetValue(3, 3));   // origine formula: =dest/(formula)
        wb.Undo(); Assert.Equal(2.0, s.GetValue(3, 1));
    }

    [Fact]
    public void InsertCellsMovesRulesValidationsAndLinks()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { for (int r = 1; r <= 5; r++) wb.SetValue(s, r, 1, r * 1.0); });
        wb.AddCondFormat(s, 4, 1, 5, 1, new CfSpec("cellIs", "greaterThan", "2", null, null, "FF9C0006", "FFFFC7CE", false));   // A4:A5
        wb.SetValidation(s, 5, 1, 5, 1, new DvSpec("whole", "between", "1", "9"));                                              // A5
        wb.SetHyperlink(s, 4, 1, null, "Foglio1!A5", "vai");
        wb.InsertCells(s, 2, 1, 3, 1, true);                                                                                    // 2 celle in A2:A3, giu
        Assert.Equal("A6:A7", (string?)s.CondFmt[0].Attribute("sqref")); Assert.Equal("A7", (string?)s.DataVal[0].Attribute("sqref"));
        Assert.Equal("A6", (string?)s.Links[0].Attribute("ref")); Assert.Equal("Foglio1!A7", (string?)s.Links[0].Attribute("location"));
        wb.Undo();
        Assert.Equal("A4:A5", (string?)s.CondFmt[0].Attribute("sqref")); Assert.Equal("A5", (string?)s.DataVal[0].Attribute("sqref")); Assert.Equal("A4", (string?)s.Links[0].Attribute("ref"));
        wb.DeleteCells(s, 5, 1, 5, 1, true);                                                                                    // elimina A5: la convalida sparisce
        Assert.Empty(s.DataVal); Assert.Equal("A4:A4", (string?)s.CondFmt[0].Attribute("sqref") is "A4" ? "A4:A4" : (string?)s.CondFmt[0].Attribute("sqref"));
        wb.Undo(); Assert.Single(s.DataVal);
    }

    [Fact]
    public void InsertLinesRefusesToMoveArrayFormulas()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        s.Put(3, 1, new Cell { Kind = CellKind.Num, Num = 1, F = new FormulaInfo { Text = "A1:A2", RawF = "<f t=\"array\" ref=\"A3:A4\">A1:A2</f>" } });
        Assert.Throws<InvalidOperationException>(() => wb.InsertLines(s, true, 2, 1));
        Assert.Throws<InvalidOperationException>(() => wb.InsertCells(s, 1, 1, 1, 1, true));
        wb.InsertLines(s, true, 4, 1);   // sotto la formula: nessun problema
        Assert.NotNull(s.Get(3, 1).F);
        wb.DeleteLines(s, true, 3, 1);   // eliminarla è lecito
        Assert.Null(s.Get(3, 1).F);
    }

    [Fact]
    public void PasteSpecialMatchesExcelOnTransposedBlockAndFormulaOperation()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () =>
        {
            wb.SetValue(s, 20, 1, 1.0); wb.SetValue(s, 21, 1, 2.0); wb.SetValue(s, 22, 1, 3.0);
            wb.SetFormula(s, 20, 2, "A20*2"); wb.SetFormula(s, 21, 2, "A21*2+$A$20"); wb.SetFormula(s, 22, 2, "A22*2");
            wb.SetValue(s, 1, 1, 2.0); wb.SetValue(s, 1, 2, 3.0); wb.SetFormula(s, 1, 3, "A1*10"); wb.SetValue(s, 5, 1, 102.0);
        });
        wb.PasteSpecial(wb.Copy(s, 20, 1, 22, 2), s, 20, 5, PasteWhat.All, PasteOp.None, true);   // A20:B22 -> E20:G21
        Assert.Equal("E20*2", wb.EditText(s, 21, 5).TrimStart('=')); Assert.Equal("F20*2+$E$20", wb.EditText(s, 21, 6).TrimStart('=')); Assert.Equal("G20*2", wb.EditText(s, 21, 7).TrimStart('='));
        Assert.Equal(2.0, s.GetValue(21, 5)); Assert.Equal(5.0, s.GetValue(21, 6)); Assert.Equal(6.0, s.GetValue(21, 7));
        wb.PasteSpecial(wb.Copy(s, 1, 1, 1, 3), s, 5, 1, PasteWhat.All, PasteOp.Add, false);     // somma con origine formula su cella vuota
        Assert.Equal("0+(A5*10)", wb.EditText(s, 5, 3).TrimStart('=')); Assert.Equal(1040.0, s.GetValue(5, 3) is double d ? d : -1);
        wb.Do("d", () => { wb.SetValue(s, 41, 1, 5.0); wb.SetFormula(s, 41, 3, "A41+1"); wb.SetFormula(s, 43, 3, "A41-2"); });
        wb.PasteSpecial(wb.Copy(s, 1, 3, 1, 3), s, 41, 3, PasteWhat.All, PasteOp.Add, false);        // la formula di destinazione va sempre tra parentesi (Excel)
        Assert.Equal("(A41+1)+(A41*10)", wb.EditText(s, 41, 3).TrimStart('=')); Assert.Equal(56.0, s.GetValue(41, 3));
        wb.PasteSpecial(wb.Copy(s, 1, 3, 1, 3), s, 43, 3, PasteWhat.All, PasteOp.Subtract, false);
        Assert.Equal("(A41-2)-(A43*10)", wb.EditText(s, 43, 3).TrimStart('='));
    }

    [Fact]
    public void ExtendedX14RulesFollowCutPasteAndSheetRename()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; wb.AddSheet("Altro"); wb.SetValue(s, 1, 1, 1.0);
        string p = Tmp("x14b-" + Guid.NewGuid().ToString("N") + ".xlsx"); XlsxWriter.Save(wb, p);
        const string ext = "<extLst><ext uri=\"{78C0D931-6437-407d-A8A1-4F73C1A1C5C4}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:dataValidations count=\"1\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:dataValidation type=\"list\"><x14:formula1><xm:f>Altro!$A$2:$A$4</xm:f></x14:formula1><xm:sqref>B2:B4</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>";
        try
        {
            using (var z = ZipFile.Open(p, ZipArchiveMode.Update))
            {
                var e = z.Entries.First(x => x.FullName.StartsWith("xl/worksheets/sheet")); string xml; using (var r = new StreamReader(e.Open())) xml = r.ReadToEnd();
                xml = xml.Replace("</worksheet>", ext + "</worksheet>"); string name = e.FullName; e.Delete(); using var w = new StreamWriter(z.CreateEntry(name).Open(), new UTF8Encoding(false)); w.Write(xml);
            }
            var w2 = XlsxReader.Open(p); var a = w2.Sheets[0]; var b = w2.Sheets[1];
            w2.Paste(w2.Copy(a, 2, 2, 4, 2, true), a, 2, 4);              // taglia B2:B4 e incolla in D2:D4: la regola segue
            w2.Paste(w2.Copy(b, 2, 1, 4, 1, true), b, 2, 3);              // taglia Altro!A2:A4 in C2:C4: l'elenco segue
            w2.RenameSheet(b, "Elenchi");                                // e il nome del foglio
            XlsxWriter.Save(w2, p);
            string All() { using var zz = ZipFile.OpenRead(p); return string.Concat(zz.Entries.Where(x => x.FullName.StartsWith("xl/worksheets/sheet")).Select(x => new StreamReader(x.Open()).ReadToEnd())); }
            Assert.Contains("<xm:sqref>D2:D4</xm:sqref>", All()); Assert.Contains("<xm:f>Elenchi!$C$2:$C$4</xm:f>", All());
            using (var d = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(p, false)) Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(d));
            var w3 = XlsxReader.Open(p); Assert.Equal("Elenchi", w3.Sheets[1].Name);
            w2.Undo(); w2.Undo(); w2.Undo(); XlsxWriter.Save(w2, p);                // Annulla tutto: tornano B2:B4 e Altro!$A$2:$A$4
            Assert.Contains("<xm:sqref>B2:B4</xm:sqref>", All()); Assert.Contains("<xm:f>Altro!$A$2:$A$4</xm:f>", All());
        }
        finally { File.Delete(p); }
    }
}
