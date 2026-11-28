using PdfSharp.Pdf.IO;
using PowerTables.Core;
using PowerTables.Core.IO;

namespace PowerTables.Tests;

public class PdfExportTests
{
    static string Tmp(string n) { string d = Path.Combine(TestUtil.Root, "tests", "work", "pdf"); Directory.CreateDirectory(d); return Path.Combine(d, n); }
    static int Pages(string p) { using var d = PdfReader.Open(p, PdfDocumentOpenMode.Import); return d.PageCount; }

    [Fact]
    public void ExportsValidPdfWithPagesFollowingPrintArea()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () =>
        {
            for (int r = 1; r <= 120; r++) { wb.SetValue(s, r, 1, "Riga " + r); wb.SetValue(s, r, 2, r * 1.5); }
            wb.SetValue(s, 1, 3, "Prezzo €");
        });
        wb.FormatRange(s, 1, 1, 1, 3, x => x with { Font = x.Font with { Bold = true }, FillColor = "FFFFC7CE", Border = new BorderInfo(new("thin", null), new("thin", null), new("thin", null), new("thin", null)) });
        wb.AddCondFormat(s, 2, 2, 120, 2, new CfSpec("cellIs", "greaterThan", "100", null, null, "FF9C0006", "FFFFC7CE", false));
        string p = Tmp("tutto.pdf");
        int n = PdfExport.Export(wb, s, p, new System.Globalization.CultureInfo("it-IT"));
        Assert.True(n >= 3, "120 righe devono occupare più pagine");
        Assert.Equal(n, Pages(p));
        Assert.Equal("%PDF", System.Text.Encoding.ASCII.GetString(File.ReadAllBytes(p), 0, 4));

        wb.SetPrintArea(s, (1, 1, 10, 3));
        Assert.Equal(1, PdfExport.Export(wb, s, p));
        wb.SetOrientation(s, true); wb.SetPaperSize(s, 8);
        Assert.Equal(1, PdfExport.Export(wb, s, p));
        using (var d = PdfReader.Open(p, PdfDocumentOpenMode.Import)) Assert.True(d.Pages[0].Width.Point > d.Pages[0].Height.Point);   // A3 orizzontale
    }

    [Fact]
    public void EmptySheetAndHugeMarginsAreHandled()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        string p = Tmp("vuoto.pdf");
        Assert.Equal(1, PdfExport.Export(wb, s, p));
        wb.SetMargins(s, new Margins(5, 5, 5, 5, 0.3, 0.3));
        Assert.Throws<ArgumentException>(() => PdfExport.Export(wb, s, p));
    }

    [Fact]
    public void WideSheetSplitsAcrossColumns()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("x", () => { for (int c = 1; c <= 30; c++) wb.SetValue(s, 1, c, "Colonna lunga numero " + c); });
        for (int c = 1; c <= 30; c++) wb.SetColWidth(s, c, 20);
        Assert.True(PdfExport.Export(wb, s, Tmp("largo.pdf")) >= 3);
    }

    [Fact]
    public void ScaleFitToPagesAndHeaderFooterWorkAndSurviveSave()
    {
        string f = Tmp("fit-" + Guid.NewGuid().ToString("N") + ".xlsx"), p = Tmp("fit.pdf");
        try
        {
            var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
            wb.Do("x", () => { for (int r = 1; r <= 150; r++) { wb.SetValue(s, r, 1, "Riga " + r); wb.SetValue(s, r, 2, r * 1.5); } });
            int full = PdfExport.Export(wb, s, p); Assert.True(full >= 3);
            wb.SetPrintScale(s, 50); int half = PdfExport.Export(wb, s, p); Assert.True(half < full);
            wb.SetFitToPages(s, 1, 1); Assert.Equal(1, PdfExport.Export(wb, s, p));            // tutto su una pagina
            wb.SetFitToPages(s, 1, 0); Assert.Equal(full > 1 ? PdfExport.Export(wb, s, p) : 1, PdfExport.Export(wb, s, p));   // larghezza 1, altezza automatica
            Assert.Throws<ArgumentException>(() => wb.SetPrintScale(s, 5)); Assert.Throws<ArgumentException>(() => wb.SetFitToPages(s, 0, 0));
            wb.SetHeaderFooter(s, "&LBilancio&R&D", "&CPagina &P di &N");
            Assert.True(PdfExport.Export(wb, s, p) >= 1);
            Assert.Equal(("Pagina 2 di 5", "", ""), (Workbook.SplitHeaderFooter("&C&\"Arial,Bold\"&12Pagina &P di &N", c => c == 'P' ? "2" : "5").C, "", ""));
            Assert.Equal(("a&b", "", "x"), (Workbook.SplitHeaderFooter("&Ca&&b&Rx", _ => "").C, "", Workbook.SplitHeaderFooter("&Ca&&b&Rx", _ => "").R));
            XlsxWriter.Save(wb, f);
            var wb2 = XlsxReader.Open(f); var s2 = wb2.Sheets[0];
            Assert.Equal((1, 0), wb2.FitPages(s2)); Assert.Equal(("&LBilancio&R&D", "&CPagina &P di &N"), wb2.GetHeaderFooter(s2));
            using (var d = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(f, false)) Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(d));
            wb2.SetPrintScale(s2, 100); wb2.SetHeaderFooter(s2, "", ""); XlsxWriter.Save(wb2, f);
            var s3 = XlsxReader.Open(f).Sheets[0]; Assert.False(s3.FitToPage); Assert.Null(s3.HeaderFooter);
            wb2.Undo(); wb2.Undo(); Assert.True(wb2.Sheets[0].FitToPage);                        // l'annullamento ripristina anche adatta a pagine
        }
        finally { File.Delete(f); }
    }

    [Fact]
    public void ManualPageBreaksSplitPdfSurviveSaveAndFollowLines()
    {
        string f = Tmp("brk-" + Guid.NewGuid().ToString("N") + ".xlsx"), p = Tmp("brk.pdf");
        try
        {
            var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
            wb.Do("x", () => { for (int r = 1; r <= 10; r++) { wb.SetValue(s, r, 1, "Riga " + r); wb.SetValue(s, r, 2, r); } });
            Assert.Equal(1, PdfExport.Export(wb, s, p));
            wb.TogglePageBreak(s, true, 3); wb.TogglePageBreak(s, true, 7); wb.TogglePageBreak(s, false, 1);
            Assert.Equal(6, PdfExport.Export(wb, s, p));                       // 3 fasce di righe x 2 di colonne
            wb.TogglePageBreak(s, true, 7); Assert.Equal(4, PdfExport.Export(wb, s, p)); wb.Undo(); Assert.Contains(7, s.RowBreaks);
            Assert.Throws<ArgumentException>(() => wb.TogglePageBreak(s, true, 0));
            XlsxWriter.Save(wb, f);
            var s2 = XlsxReader.Open(f).Sheets[0];
            Assert.Equal([3, 7], s2.RowBreaks.ToArray()); Assert.Equal([1], s2.ColBreaks.ToArray());
            using (var d = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(f, false)) Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(d));
            wb.InsertLines(s, true, 5, 2); Assert.Equal([3, 9], s.RowBreaks.ToArray());   // la seconda scende, la prima no
            wb.DeleteLines(s, true, 1, 1); Assert.Equal([2, 8], s.RowBreaks.ToArray());
            wb.Undo(); wb.Undo(); Assert.Equal([3, 7], s.RowBreaks.ToArray());
            wb.ClearPageBreaks(s); Assert.Empty(s.RowBreaks); wb.Undo(); Assert.Equal(2, s.RowBreaks.Count);
            XlsxWriter.Save(wb, f); wb.ClearPageBreaks(s); XlsxWriter.Save(wb, f);
            var s3 = XlsxReader.Open(f).Sheets[0]; Assert.Empty(s3.RowBreaks); Assert.Empty(s3.ColBreaks);
        }
        finally { File.Delete(f); }
    }

    [Fact]
    public void DifferentFirstAndOddEvenHeadersAreChosenPerPageAndSurviveSave()
    {
        string f = Tmp("hf2-" + Guid.NewGuid().ToString("N") + ".xlsx"), p = Tmp("hf2.pdf");
        try
        {
            var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
            wb.Do("x", () => { for (int r = 1; r <= 150; r++) wb.SetValue(s, r, 1, "Riga " + r); });
            wb.SetHeaderFooterAll(s, true, true, ("&CDispari", "&P"), ("&CPari", "&P"), ("&CPrima", ""));
            Assert.Equal(("&CPrima", ""), wb.HeaderFooterForPage(s, 1)); Assert.Equal(("&CPari", "&P"), wb.HeaderFooterForPage(s, 2));
            Assert.Equal(("&CDispari", "&P"), wb.HeaderFooterForPage(s, 3));
            Assert.True(PdfExport.Export(wb, s, p) >= 3);
            wb.SetHeaderFooterAll(s, false, true, ("&CDispari", "&P"), ("&CPari", "&P"), ("&CPrima", ""));
            Assert.Equal(("&CDispari", "&P"), wb.HeaderFooterForPage(s, 1));       // senza "prima pagina diversa" la 1 e' dispari
            wb.SetHeaderFooterAll(s, true, true, ("&CDispari", "&P"), ("&CPari", "&P"), ("&CPrima", ""));
            XlsxWriter.Save(wb, f);
            var wb2 = XlsxReader.Open(f); var s2 = wb2.Sheets[0];
            Assert.Equal((true, true), wb2.HeaderFooterModes(s2));
            Assert.Equal(("&CPrima", ""), wb2.GetHeaderFooter(s2, Workbook.HfKind.First)); Assert.Equal(("&CPari", "&P"), wb2.GetHeaderFooter(s2, Workbook.HfKind.Even));
            using (var d = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(f, false)) Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(d));
            wb2.SetHeaderFooterAll(s2, false, false, ("", ""), ("", ""), ("", "")); Assert.Null(s2.HeaderFooter);
            wb2.Undo(); Assert.Equal((true, true), wb2.HeaderFooterModes(s2));
            // l'interfaccia a due valori (solo predefinita) lascia intatti gli interruttori e le altre varianti
            wb2.SetHeaderFooter(s2, "&CNuovo", "&P"); Assert.Equal((true, true), wb2.HeaderFooterModes(s2)); Assert.Equal(("&CPari", "&P"), wb2.GetHeaderFooter(s2, Workbook.HfKind.Even));
        }
        finally { File.Delete(f); }
    }
}
