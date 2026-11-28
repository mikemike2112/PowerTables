using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using PowerTables.Core;
using PowerTables.Core.IO;

namespace PowerTables.Tests;

public class TablesTests
{
    static string Tmp(string n) { string d = Path.Combine(TestUtil.Root, "tests", "work", "tables"); Directory.CreateDirectory(d); return Path.Combine(d, n); }
    static int Errors(string path) { using var d = SpreadsheetDocument.Open(path, false); return new OpenXmlValidator().Validate(d).Count(); }
    static string[] Entries(string path) { using var z = ZipFile.OpenRead(path); return z.Entries.Select(e => e.FullName).ToArray(); }
    static string Part(string path, string entry) { using var z = ZipFile.OpenRead(path); return new StreamReader(z.GetEntry(entry)!.Open()).ReadToEnd(); }

    static (Workbook, Sheet) Data()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () =>
        {
            wb.SetValue(s, 1, 1, "Nome"); wb.SetValue(s, 1, 2, "Nome"); wb.SetValue(s, 1, 3, 5.0);   // duplicato e numero → rinominati
            for (int r = 2; r <= 5; r++) { wb.SetValue(s, r, 1, "r" + r); wb.SetValue(s, r, 2, r * 1.0); wb.SetValue(s, r, 3, r * 2.0); }
        });
        return (wb, s);
    }

    [Fact]
    public void CreateTableFixesHeadersChecksOverlapAndUndoes()
    {
        var (wb, s) = Data();
        var t = wb.CreateTable(s, 1, 1, 5, 3, true);
        Assert.Equal("Tabella1", t.Name);
        Assert.Equal("Nome", s.GetValue(1, 1)); Assert.Equal("Colonna2", s.GetValue(1, 2)); Assert.Equal("Colonna3", s.GetValue(1, 3));
        Assert.Equal(wb.TableLookAt(s, 1, 1)!.Value.Fill, Workbook.TableStyles[0].Header);
        Assert.NotNull(wb.TableLookAt(s, 2, 1)); Assert.Null(wb.TableLookAt(s, 3, 1));
        Assert.Throws<ArgumentException>(() => wb.CreateTable(s, 3, 1, 4, 2, true));    // sovrapposta
        Assert.Throws<ArgumentException>(() => wb.CreateTable(s, 8, 1, 8, 2, true));    // intestazione senza dati
        Assert.Throws<ArgumentException>(() => wb.CreateTable(s, 8, 1, 9, 2, true, "Stile"));
        wb.Undo();
        Assert.Empty(s.Tables); Assert.Equal("Nome", s.GetValue(1, 2)); Assert.Equal(5.0, s.GetValue(1, 3));
        wb.Redo(); Assert.Single(s.Tables);
    }

    [Fact]
    public void TableWithoutHeaderInsertsHeaderRow()
    {
        var (wb, s) = Data();
        wb.CreateTable(s, 2, 1, 5, 2, false);
        var t = s.Tables[0];
        Assert.Equal((2, 1, 6, 2), (t.R1, t.C1, t.R2, t.C2));
        Assert.Equal("Colonna1", s.GetValue(2, 1)); Assert.Equal("r2", s.GetValue(3, 1));
        wb.Undo(); Assert.Equal("r2", s.GetValue(2, 1)); Assert.Empty(s.Tables);
    }

    [Fact]
    public void TableSurvivesSaveFollowsRowsAndHeaderEditsAndCanBeRemoved()
    {
        string p = Tmp("t.xlsx");
        var (wb, s) = Data();
        wb.CreateTable(s, 1, 1, 5, 3, true, "TableStyleMedium3", "Vendite");
        XlsxWriter.Save(wb, p);
        Assert.Equal(0, Errors(p));
        Assert.Contains("xl/tables/table1.xml", Entries(p));
        string tx = Part(p, "xl/tables/table1.xml");
        Assert.Contains("ref=\"A1:C5\"", tx); Assert.Contains("name=\"Vendite\"", tx); Assert.Contains("TableStyleMedium3", tx); Assert.Contains("tablePart", Part(p, "xl/worksheets/sheet1.xml"));

        var w2 = XlsxReader.Open(p); var s2 = w2.Sheets[0];
        Assert.Equal("Vendite", s2.Tables[0].Name); Assert.Equal((1, 1, 5, 3), (s2.Tables[0].R1, s2.Tables[0].C1, s2.Tables[0].R2, s2.Tables[0].C2));
        w2.InsertLines(s2, true, 1, 2);                     // due righe in testa: l'area scende
        w2.Do("h", () => w2.SetValue(s2, 3, 1, "Cliente")); // intestazione rinominata
        XlsxWriter.Save(w2, p);
        Assert.Equal(0, Errors(p));
        tx = Part(p, "xl/tables/table1.xml");
        Assert.Contains("ref=\"A3:C7\"", tx); Assert.Contains("name=\"Cliente\"", tx);

        w2.RemoveTable(s2, s2.Tables[0]);
        XlsxWriter.Save(w2, p);
        Assert.Equal(0, Errors(p));
        Assert.DoesNotContain("xl/tables/table1.xml", Entries(p)); Assert.DoesNotContain("tablePart", Part(p, "xl/worksheets/sheet1.xml"));
        w2.Undo();                                          // ripristina dopo il salvataggio
        XlsxWriter.Save(w2, p);
        Assert.Equal(0, Errors(p));
        Assert.Contains("ref=\"A3:C7\"", Part(p, Entries(p).First(e => e.StartsWith("xl/tables/table"))));
    }

    [Fact]
    public void SecondTableGetsDistinctIdAndName()
    {
        string p = Tmp("t2.xlsx");
        var (wb, s) = Data();
        wb.Do("x", () => { wb.SetValue(s, 1, 6, "A"); wb.SetValue(s, 2, 6, 1.0); });
        wb.CreateTable(s, 1, 1, 5, 3, true); wb.CreateTable(s, 1, 6, 2, 6, true);
        Assert.Equal(["Tabella1", "Tabella2"], s.Tables.Select(t => t.Name).ToArray());
        XlsxWriter.Save(wb, p);
        Assert.Equal(0, Errors(p));
        Assert.Equal(2, Entries(p).Count(e => e.StartsWith("xl/tables/table")));
    }

    [Theory]
    [InlineData("SUM(Dati[Qta])", 20.0)]
    [InlineData("SUM(Dati[[#All],[Qta]])", 20.0)]
    [InlineData("SUM(Dati[[#Data],[Prezzo]])", 6.0)]
    [InlineData("COUNTA(Dati[#Headers])", 5.0)]
    [InlineData("SUM(Dati[[Qta]:[Prezzo]])", 26.0)]
    [InlineData("SUM(Dati[[#Headers],[Qta]:[Prezzo]])", 0.0)]
    [InlineData("SUM(Dati[Qta])+SUM(Dati[Prezzo])", 26.0)]
    [InlineData("Dati[[#This Row],[Qta]]*2", 20.0)]
    [InlineData("[@Qta]*[@Prezzo]", 20.0)]
    [InlineData("[@[Qta]]+1", 11.0)]
    [InlineData("SUM(Dati[Qta] Dati[[#Data],[Prezzo]])", CellError.Null)]
    [InlineData("SUM(Dati[Manca])", CellError.Ref)]
    [InlineData("SUM(Altra[Qta])", CellError.Ref)]
    public void StructuredReferences(string f, object expected)
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () =>
        {
            wb.SetValue(s, 1, 1, "Voce"); wb.SetValue(s, 1, 2, "Qta"); wb.SetValue(s, 1, 3, "Prezzo"); wb.SetValue(s, 1, 5, "Calc");
            wb.SetValue(s, 2, 1, "a"); wb.SetValue(s, 2, 2, 5.0); wb.SetValue(s, 2, 3, 1.0);
            wb.SetValue(s, 3, 1, "b"); wb.SetValue(s, 3, 2, 10.0); wb.SetValue(s, 3, 3, 2.0);   // riga 3: Qta 10, Prezzo 2
            wb.SetValue(s, 4, 1, "c"); wb.SetValue(s, 4, 2, 5.0); wb.SetValue(s, 4, 3, 3.0);
        });
        wb.CreateTable(s, 1, 1, 4, 5, true, null, "Dati");
        wb.Do("f", () => wb.SetFormula(s, 3, 5, f));   // E3, dentro la riga 3 della tabella
        Assert.Equal(expected, s.GetValue(3, 5));
        wb.Do("m", () => wb.SetValue(s, 4, 2, 100.0));  // la dipendenza segue: Qta cambia, il risultato si aggiorna
        if (f == "SUM(Dati[Qta])") Assert.Equal(115.0, s.GetValue(3, 5));
    }

    [Fact]
    public void StructuredReferencesSurviveShiftAndTotalsRow()
    {
        Assert.Equal("Dati[[#This Row],[Qta]]*A2", PowerTables.Core.Formulas.FormulaText.Shift("Dati[[#This Row],[Qta]]*A1", 1, 0));
        Assert.Equal("[@[Qta x]]", PowerTables.Core.Formulas.FormulaText.Shift("[@[Qta x]]", 3, 3));
        Assert.Equal("SUM(Dati[[#This Row],[Qta]],A1)", PowerTables.Core.Formulas.FormulaText.FromUser("SOMMA(Dati[[#Questa riga];[Qta]];A1)"));
        Assert.Throws<PowerTables.Core.Formulas.UnsupportedEx>(() => PowerTables.Core.Formulas.Evaluator.EvalFormula("[1]Foglio1!A1", null!));   // cartella esterna: resta non supportata
    }

    [Fact]
    public void StructuredReferencesFollowColumnAndTableRenameAndConversion()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0]; var o = wb.AddSheet("Altro");
        wb.Do("x", () =>
        {
            wb.SetValue(s, 1, 1, "Qta"); wb.SetValue(s, 1, 2, "Calc");
            wb.SetValue(s, 2, 1, 5.0); wb.SetValue(s, 3, 1, 7.0);
            wb.SetFormula(s, 2, 2, "[@Qta]*2"); wb.SetFormula(s, 3, 2, "[@Qta]*2");
            wb.SetFormula(s, 1, 4, "SUM(Dati[Qta])"); wb.SetFormula(o, 1, 1, "SUM(Dati[[#Data],[Qta]])+SUM(Dati[Calc])");
        });
        wb.CreateTable(s, 1, 1, 3, 2, true, null, "Dati");
        string F(Sheet sh, int r, int c) => wb.EditText(sh, r, c).TrimStart('=');
        wb.Do("h", () => wb.SetValue(s, 1, 1, "Q tà"));                    // intestazione cambiata a mano
        Assert.Equal("SUM(Dati[Q tà])", F(s, 1, 4)); Assert.Equal("[@[Q tà]]*2", F(s, 2, 2));
        Assert.Equal("SUM(Dati[[#Data],[Q tà]])+SUM(Dati[Calc])", F(o, 1, 1)); Assert.Equal(12.0, s.GetValue(1, 4)); Assert.Equal(36.0, o.GetValue(1, 1));
        wb.Undo(); Assert.Equal("SUM(Dati[Qta])", F(s, 1, 4)); Assert.Equal("[@Qta]*2", F(s, 2, 2));
        wb.RenameTable(s, s.Tables[0], "Vendite");
        Assert.Equal("SUM(Vendite[Qta])", F(s, 1, 4)); Assert.Equal("[@Qta]*2", F(s, 2, 2)); Assert.Equal(36.0, o.GetValue(1, 1));
        Assert.Throws<ArgumentException>(() => wb.RenameTable(s, s.Tables[0], "A1"));
        wb.Undo(); Assert.Equal("Dati", s.Tables[0].Name); Assert.Equal("SUM(Dati[Qta])", F(s, 1, 4));
        wb.RenameTable(s, s.Tables[0], "Vendite");
        wb.RemoveTable(s, s.Tables[0]);                                    // converti in intervallo: riferimenti A1
        Assert.Equal("SUM(A2:A3)", F(s, 1, 4)); Assert.Equal("A2*2", F(s, 2, 2)); Assert.Equal("SUM(A2:A3)+SUM(B2:B3)", F(o, 1, 1).Replace("S!", "").Replace(s.Name + "!", ""));
        Assert.Equal(12.0, s.GetValue(1, 4));
        wb.Undo(); Assert.Equal("SUM(Vendite[Qta])", F(s, 1, 4)); Assert.Single(s.Tables);
    }
}
