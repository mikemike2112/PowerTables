using System.Text.Json;
using System.Windows.Automation;

namespace PowerTables.Tests;

/// <summary>Correzioni recenti verificate con l'app reale (input vero). Usa il blocco ui.lock.</summary>
[Collection("UiCollection"), Trait("Category", "Ui")]
public class FixesUiTests
{
    static string Cell(JsonElement d, string a) => d.GetProperty("cells").TryGetProperty(a, out var c) ? c.GetProperty("text").GetString()! : "";

    static bool Checked(UiDriver ui, string name) => ((TogglePattern)ui.Find(name)!.GetCurrentPattern(TogglePattern.Pattern)).Current.ToggleState == ToggleState.On;

    [Fact]
    public void Backspace_OutsideEdit_ClearsOnlyActiveCell_EscRestores()
    {
        using var lk = UiLock.Acquire();
        using var ui = UiDriver.Launch();
        ui.EnterValue(1, 1, "abc", "abc"); ui.EnterValue(1, 2, "x", "x");
        // selezione A1:B1 (attiva A1): Backspace entra in modifica con la cella vuota; Esc ripristina
        ui.Retry(() => { var (x1, y1) = ui.CellCenter(1, 1); var (x2, y2) = ui.CellCenter(1, 2); ui.DragFrom(x1, y1, x2, y2); ui.Key("{BACKSPACE}"); }, () => ui.TryProbe(out var p) && p["edit"] == "1");
        ui.Key("{ESC}");
        ui.WaitProbe("edit", "0");
        var d = ui.DumpUntil(x => Cell(x, "A1") == "abc");
        Assert.Equal("abc", Cell(d, "A1")); Assert.Equal("x", Cell(d, "B1"));
        // di nuovo Backspace, poi Invio: svuota solo A1, B1 resta
        ui.Retry(() => { var (x1, y1) = ui.CellCenter(1, 1); var (x2, y2) = ui.CellCenter(1, 2); ui.DragFrom(x1, y1, x2, y2); ui.Key("{BACKSPACE}"); }, () => ui.TryProbe(out var p) && p["edit"] == "1");
        ui.Key("{ENTER}");
        d = ui.DumpUntil(x => Cell(x, "A1") == "");
        Assert.Equal("", Cell(d, "A1")); Assert.Equal("x", Cell(d, "B1"));
        ui.KillOwn();
    }

    [Fact]
    public void Sort_UsesBlockSelection_NotCurrentRegion()
    {
        using var lk = UiLock.Acquire();
        using var ui = UiDriver.Launch();
        ui.EnterValue(1, 1, "c", "c"); ui.EnterValue(2, 1, "a", "a"); ui.EnterValue(3, 1, "b", "b"); ui.EnterValue(4, 1, "0", "0");
        ui.EnterValue(1, 2, "3", "3"); ui.EnterValue(2, 2, "1", "1"); ui.EnterValue(3, 2, "2", "2");
        ui.Retry(() => { var (x1, y1) = ui.CellCenter(1, 1); var (x2, y2) = ui.CellCenter(3, 2); ui.DragFrom(x1, y1, x2, y2); }, () => ui.TryProbe(out var p) && p["sel"] == "1,1,3,2");
        ui.ClickUntil("Tab_Dati", "Ordina dalla A alla Z"); ui.Click("Ordina dalla A alla Z");
        var d = ui.DumpUntil(x => Cell(x, "A1") == "a");
        Assert.Equal("a,b,c,0", string.Join(',', "A1 A2 A3 A4".Split().Select(a => Cell(d, a))));   // A4 fuori selezione: resta
        Assert.Equal("1,2,3", string.Join(',', "B1 B2 B3".Split().Select(a => Cell(d, a))));          // le righe si spostano intere
        ui.KillOwn();
    }

    [Fact]
    public void AltGr_Characters_AreTyped_IntoCell()
    {
        using var lk = UiLock.Acquire();
        using var ui = UiDriver.Launch();
        ui.Retry(() => { ui.ClickCell(1, 1); ui.TypeAltGr("{"); ui.Type("a"); ui.TypeAltGr("}@[]#"); ui.Key("{ENTER}"); }, () => Cell(ui.Dump(), "A1") != "");
        Assert.Equal("{a}@[]#", Cell(ui.DumpUntil(x => Cell(x, "A1") == "{a}@[]#"), "A1"));
        ui.KillOwn();
    }

    [Fact]
    public void GridAndHeadingsCheckboxes_FollowActiveSheet()
    {
        using var lk = UiLock.Acquire();
        using var ui = UiDriver.Launch();
        ui.ClickUntil("Tab_Visualizza", "Intestazioni");
        ui.Retry(() => ui.Click("Intestazioni"), () => !ui.Dump().GetProperty("headings").GetBoolean());
        ui.Click("Griglia");
        Assert.False(Checked(ui, "Griglia")); Assert.False(Checked(ui, "Intestazioni"));
        ui.Click("+");                                                     // nuovo foglio: tutto acceso
        ui.WaitProbe("sheet", "Foglio2");
        Assert.True(Checked(ui, "Griglia")); Assert.True(Checked(ui, "Intestazioni"));
        Assert.True(ui.DumpUntil(x => x.GetProperty("sheet").GetString() == "Foglio2").GetProperty("headings").GetBoolean());
        ui.Click("Foglio1");                                               // torno al primo: le caselle seguono
        ui.WaitProbe("sheet", "Foglio1");
        Assert.False(Checked(ui, "Griglia")); Assert.False(Checked(ui, "Intestazioni"));
        ui.KillOwn();
    }

    [Fact]
    public void Save_ToReadOnlyTarget_ShowsWarning_AppStaysAlive()
    {
        using var lk = UiLock.Acquire();
        string f = Path.Combine(Path.GetTempPath(), "pt-ro-" + Guid.NewGuid().ToString("N") + ".xlsx");
        File.Copy(TestUtil.Corpus("office-made", "mixed-budget.xlsx"), f);
        File.SetAttributes(f, FileAttributes.ReadOnly);
        try
        {
            using var ui = UiDriver.Launch(f);
            ui.EnterValue(1, 1, "zz", "zz");
            ui.Retry(() => ui.Key("^s"), () => ui.Find("Dlg_Ok", 800) != null);
            ui.InvokeId("Dlg_Ok");
            Assert.False(ui.Proc.HasExited);
            Assert.Equal("1", ui.Probe()["modified"]);                       // l'app risponde e il documento resta modificato
            ui.KillOwn();
        }
        finally { File.SetAttributes(f, FileAttributes.Normal); File.Delete(f); }
    }

    [Fact]
    public void CommandSearch_FindsClearFilter()
    {
        using var lk = UiLock.Acquire();
        using var ui = UiDriver.Launch();
        ui.SetValueId("SearchBox", "Cancella filtro");
        Assert.NotNull(ui.Find("Cancella filtro   ·   Dati", 4000));
        ui.Click("Cancella filtro   ·   Dati");
        Assert.Null(ui.Find("Cancella filtro   ·   Dati", 1200));            // il popup si chiude dopo l'esecuzione
        Assert.True(ui.TryProbe(out _));
        ui.KillOwn();
    }

    [Fact]
    public void Screenshot_800px_SavedToDocs()
    {
        using var lk = UiLock.Acquire();
        using var ui = UiDriver.Launch();
        ui.ResizeTo(800, 700);
        Assert.NotNull(ui.Find("Incolla", 3000));
        string path = Path.Combine(TestUtil.Root, "docs", "resp-800.png");
        ui.Screenshot(path);
        Assert.True(new FileInfo(path).Length > 1000);
        ui.KillOwn();
    }
}
