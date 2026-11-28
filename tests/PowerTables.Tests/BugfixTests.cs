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
}
