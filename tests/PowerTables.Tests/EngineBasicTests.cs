using PowerTables.Core;
using PowerTables.Core.IO;
using PowerTables.Core.Formulas;
using System.Globalization;

namespace PowerTables.Tests;

public class EngineBasicTests
{
    static object? Calc(string f)
    {
        var wb = new Workbook(); var s = wb.AddSheet("S");
        wb.Do("t", () => { wb.SetValue(s, 1, 1, 10.0); wb.SetValue(s, 2, 1, 20.0); wb.SetValue(s, 3, 1, "x"); wb.SetFormula(s, 1, 3, f); });
        return s.GetValue(1, 3);
    }

    [Theory]
    [InlineData("1+2*3", 7.0)]
    [InlineData("-2^2", 4.0)]
    [InlineData("SUM(A1:A2)", 30.0)]
    [InlineData("IF(A1>5,\"big\",\"small\")", "big")]
    [InlineData("A1&A3", "10x")]
    [InlineData("VLOOKUP(20,A1:A2,1,FALSE)", 20.0)]
    [InlineData("DATE(1900,2,29)", 60.0)]
    [InlineData("DAY(60)", 29.0)]
    [InlineData("WEEKDAY(1)", 1.0)]
    [InlineData("ROUND(2.675,2)", 2.68)]
    [InlineData("COUNTIF(A1:A3,\">5\")", 2.0)]
    public void Basics(string f, object expected) => Assert.Equal(expected, Calc(f));

    [Theory]
    [InlineData("SUM(A1:A3 A2:B2)", 20.0)]
    [InlineData("A1:A3 A2:B2", 20.0)]
    [InlineData("SUM(A1:A2 A2)+1", 21.0)]
    [InlineData("SUM(A1:A2 B1:B2)", CellError.Null)]
    [InlineData("SUM(A1:A3 Altro!A1)", CellError.Value)]
    public void IntersectionOperator(string f, object expected)
    {
        var wb = new Workbook(); var s = wb.AddSheet("S"); wb.AddSheet("Altro");
        wb.Do("t", () => { wb.SetValue(s, 1, 1, 10.0); wb.SetValue(s, 2, 1, 20.0); wb.SetValue(s, 3, 1, "x"); wb.SetFormula(s, 1, 3, f); });
        Assert.Equal(expected, s.GetValue(1, 3));
        Assert.Equal(f, FormulaText.ToDisplay(s.Get(1, 3).F!.Text));   // il testo con lo spazio si conserva
    }

    // valori noti di Excel (tolleranza 1e-6)
    [Theory]
    [InlineData("SUMSQ(1,2,3)", 14.0)]
    [InlineData("COMBIN(5,2)", 10.0)]
    [InlineData("PERMUT(5,2)", 20.0)]
    [InlineData("QUARTILE(A1:A2,1)", 12.5)]
    [InlineData("SLOPE(A1:A2,{1;2})", 10.0)]
    [InlineData("INTERCEPT(A1:A2,{1;2})", 0.0)]
    [InlineData("FORECAST(3,A1:A2,{1;2})", 30.0)]
    [InlineData("GEOMEAN(1,4)", 2.0)]
    [InlineData("HARMEAN(1,4)", 1.6)]
    [InlineData("AVEDEV(1,2,3,4)", 1.0)]
    [InlineData("DEVSQ(1,2,3,4)", 5.0)]
    [InlineData("SLN(30000,7500,10)", 2250.0)]
    [InlineData("EFFECT(0.0525,4)", 0.0535426673707584)]
    [InlineData("NOMINAL(0.053543,4)", 0.0525000)]
    [InlineData("DAYS360(DATE(2011,1,30),DATE(2011,2,1))", 1.0)]
    [InlineData("DAYS360(DATE(2011,1,1),DATE(2011,12,31))", 360.0)]
    [InlineData("DAYS360(DATE(2011,1,1),DATE(2011,12,31),TRUE)", 359.0)]
    [InlineData("IRR({-70000,12000,15000,18000,21000,26000})", 0.0866309480365)]
    [InlineData("RATE(48,-200,8000)", 0.0077014724882)]
    public void MoreFunctions(string f, double expected) => Assert.Equal(expected, Assert.IsType<double>(Calc(f)), 5e-6);

    [Theory]
    [InlineData("SUM((A1,A2))", 30.0)]
    [InlineData("SUM((A1:A2,A1))", 40.0)]
    [InlineData("COUNT((A1:A3,A1))", 3.0)]
    [InlineData("MAX((A1,A2),5)", 20.0)]
    [InlineData("SUM((A1,A2) A2)", CellError.Value)]   // ponytail: intersezione di un'unione non supportata
    public void UnionOperator(string f, object expected) => Assert.Equal(expected, Calc(f));

    [Fact] public void UnionAloneIsValueError() => Assert.Equal(CellError.Value, Calc("(A1,A2)"));

    [Fact] public void DivZero() => Assert.Equal(CellError.Div0, Calc("1/0"));

    [Fact]
    public void IncrementalRecalcAndCycle()
    {
        var wb = new Workbook(); var s = wb.AddSheet("S");
        wb.Do("a", () => { wb.SetValue(s, 1, 1, 1.0); wb.SetFormula(s, 1, 2, "A1*2"); wb.SetFormula(s, 1, 3, "B1+1"); });
        Assert.Equal(3.0, s.GetValue(1, 3));
        wb.Do("b", () => wb.SetValue(s, 1, 1, 5.0));
        Assert.Equal(11.0, s.GetValue(1, 3));
        wb.Do("c", () => wb.SetFormula(s, 1, 1, "C1"));
        Assert.NotEmpty(wb.Cycles);
        wb.Undo();
        Assert.Equal(11.0, s.GetValue(1, 3));
    }

    [Fact]
    public void SaveReopen()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("a", () => { wb.SetValue(s, 1, 1, 7.0); wb.SetValue(s, 2, 1, "ciao"); wb.SetFormula(s, 1, 2, "A1*3"); wb.SetFormula(s, 3, 1, "XLOOKUP(7,A1:A1,A1:A1)"); });
        var p = Path.Combine(Path.GetTempPath(), "pt-" + Guid.NewGuid().ToString("N") + ".xlsx");
        XlsxWriter.Save(wb, p);
        var wb2 = XlsxReader.Open(p);
        var s2 = wb2.Sheets[0];
        Assert.Equal(21.0, s2.GetValue(1, 2));
        Assert.Equal("ciao", s2.GetValue(2, 1));
        Assert.Equal("_xlfn.XLOOKUP(7,A1:A1,A1:A1)", s2.Get(3, 1).F!.Text);
        File.Delete(p);
    }
}

public class Scratch
{
    [Fact]
    public void WriteSample()
    {
        var wb = XlsxWriter.CreateNew(); var s = wb.Sheets[0];
        wb.Do("a", () =>
        {
            wb.SetValue(s, 1, 1, 7.0); wb.SetValue(s, 2, 1, "ciao & <b>"); wb.SetFormula(s, 1, 2, "A1*3");
            wb.SetFormula(s, 3, 1, "XLOOKUP(7,A1:A1,A1:A1)"); wb.SetValue(s, 4, 1, true); wb.SetValue(s, 5, 1, CellError.NA);
            wb.SetFormula(s, 6, 1, "DATE(2024,2,29)"); wb.SetFormula(s, 7, 1, "TEXT(1234.5,\"0.00\")&\"x\"");
        });
        Directory.CreateDirectory(@"C:\dev\powertables\tests\work");
        XlsxWriter.Save(wb, @"C:\dev\powertables\tests\work\first.xlsx");
    }
}

/// <summary>Stato globale XlDate.Is1904: collezione non parallela per non disturbare gli altri test.</summary>
[Collection("UiCollection")]
public class Date1904Tests
{
    [Fact]
    public void Workbook1904_DatesUseThe1904Epoch()
    {
        XlDate.Is1904 = true;
        try
        {
            var wb = new Workbook(); var s = wb.AddSheet("S");
            wb.Do("t", () => { wb.SetFormula(s, 1, 1, "DATE(2024,3,15)"); wb.SetFormula(s, 1, 2, "YEAR(43904)*10000+MONTH(43904)*100+DAY(43904)"); wb.SetFormula(s, 1, 3, "TEXT(0,\"yyyy-mm-dd\")"); wb.SetFormula(s, 1, 4, "WEEKDAY(0)"); });
            Assert.Equal(43904.0, s.GetValue(1, 1));
            Assert.Equal(20240315.0, s.GetValue(1, 2));
            Assert.Equal("1904-01-01", s.GetValue(1, 3));
            Assert.Equal(6.0, s.GetValue(1, 4));   // 1/1/1904 era un venerdì
        }
        finally { XlDate.Is1904 = false; }
    }
}
