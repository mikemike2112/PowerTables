using PowerTables.Core.Formulas;

namespace PowerTables.Core;

public sealed partial class Workbook
{
    /// <summary>Sostituisce oggetti di disegno con copie modificate (nuovo nome: il salvataggio riscrive ancoraggio e grafico). Da chiamare in una transazione; annullabile.</summary>
    void RemapObjects(Func<Sheet, SheetObject, SheetObject?> map)
    {
        var l = new List<(Sheet S, SheetObject Old, SheetObject New)>();
        foreach (var sh in Sheets)
            foreach (var o in sh.Objects.ToList())
                if (map(sh, o) is { } n) l.Add((sh, o, n));
        if (l.Count == 0) return;
        void Apply(bool redo)
        {
            foreach (var (sh, o, n) in l)
            {
                int i = sh.Objects.IndexOf(redo ? o : n);
                if (i >= 0) sh.Objects[i] = redo ? n : o;
                sh.LayoutDirty = true;
            }
        }
        Apply(true);
        AddUndo(() => Apply(false), () => Apply(true));
    }

    static SheetObject CloneObject(SheetObject o, ChartSpec? chart = null) => new()
    {
        Name = NewObjName(), Kind = o.Kind, R1 = o.R1, C1 = o.C1, R2 = o.R2, C2 = o.C2, Image = o.Image, ImageExt = o.ImageExt, Text = o.Text, Geom = o.Geom, Chart = chart ?? o.Chart,
    };

    /// <summary>Riferimenti dei grafici: applica <paramref name="f"/> a valori e categorie di ogni serie; null se nulla cambia.</summary>
    static ChartSpec? MapChart(ChartSpec? c, Func<string, string> f)
    {
        if (c == null) return null;
        bool ch = false;
        var ser = c.Series.Select(s => { var v = f(s.Values); var k = s.Categories == null ? null : f(s.Categories); ch |= v != s.Values || k != s.Categories; return s with { Values = v, Categories = k }; }).ToList();
        return ch ? c with { Series = ser } : null;
    }

    /// <summary>Taglia/incolla: nomi definiti, aree di stampa, formattazione condizionale, convalide, collegamenti e grafici che puntano interamente al blocco tagliato lo seguono.
    /// ponytail: le regole di formattazione/convalida spostate col blocco non riscrivono le proprie formule (i relativi seguono l'ancora; gli assoluti restano); le regole parzialmente nel blocco non si dividono.</summary>
    void MoveBlockRefs(Sheet src, Sheet dest, int r1, int c1, int r2, int c2, int dr, int dc)
    {
        string sn = src.Name, dn = dest.Name; bool same = ReferenceEquals(src, dest);
        string Mv(string t, string ctx) => FormulaText.MoveRefs(t, ctx, sn, dn, r1, c1, r2, c2, dr, dc, ctx);

        // nomi e aree di stampa
        var oldN = new Dictionary<string, string>(Names); var oldL = new Dictionary<(int, string), string>(LocalNames); var oldP = Sheets.Select(x => x.PrintArea).ToArray();
        foreach (var k in Names.Keys.ToList()) Names[k] = Mv(Names[k], "");
        foreach (var k in LocalNames.Keys.ToList()) LocalNames[k] = Mv(LocalNames[k], "");
        foreach (var sh in Sheets) if (sh.PrintArea != null) sh.PrintArea = Mv(sh.PrintArea, "");
        var newN = new Dictionary<string, string>(Names); var newL = new Dictionary<(int, string), string>(LocalNames); var newP = Sheets.Select(x => x.PrintArea).ToArray();
        if (!newN.SequenceEqual(oldN) || !newL.SequenceEqual(oldL) || !newP.SequenceEqual(oldP))
        {
            void Names_(Dictionary<string, string> n, Dictionary<(int, string), string> l, string?[] p)
            {
                Replace(Names, n); Replace(LocalNames, l);
                for (int i = 0; i < p.Length && i < Sheets.Count; i++) Sheets[i].PrintArea = p[i];
                NamesDirty = true; InvalidateGraph(); _formulasChanged = true; FormulasChangedSinceOpen = true;
                foreach (var sh in Sheets) foreach (var kv in sh.Cells) if (kv.Value.F != null) _changed.Add((sh, kv.Key));
            }
            NamesDirty = true;
            AddUndo(() => Names_(oldN, oldL, oldP), () => Names_(newN, newL, newP));
        }

        // formattazione condizionale, convalide, collegamenti
        (Sheet S, List<System.Xml.Linq.XElement> Cf, List<System.Xml.Linq.XElement> Dv, List<System.Xml.Linq.XElement> Lk)[] Snap() => Sheets.Select(x => (x, CloneList(x.CondFmt), CloneList(x.DataVal), CloneList(x.Links))).ToArray();
        var before = Snap();
        bool Inside((int R1, int C1, int R2, int C2) x) => x.R1 >= r1 && x.R2 <= r2 && x.C1 >= c1 && x.C2 <= c2;
        foreach (var sh in Sheets)
            foreach (var (list, attr) in new[] { (sh.CondFmt, "sqref"), (sh.DataVal, "sqref"), (sh.Links, "ref") })
                foreach (var e in list.ToList())
                {
                    bool moved = false;
                    if (ReferenceEquals(sh, src))
                    {
                        var rects = ParseSqref((string?)e.Attribute(attr) ?? "");
                        if (rects.Count > 0 && rects.All(Inside))
                        {
                            e.SetAttributeValue(attr, FormatSqref(rects.Select(x => (x.R1 + dr, x.C1 + dc, x.R2 + dr, x.C2 + dc))));
                            moved = true;
                            if (!same) { list.Remove(e); (ReferenceEquals(list, src.CondFmt) ? dest.CondFmt : ReferenceEquals(list, src.DataVal) ? dest.DataVal : dest.Links).Add(e); }
                        }
                    }
                    if (!moved && attr == "sqref")
                        foreach (var f in e.Descendants().Where(x => x.Name.LocalName is "formula" or "formula1" or "formula2")) f.Value = Mv(f.Value, sh.Name);
                }
        var after = Snap();
        bool changed = false;
        for (int i = 0; i < before.Length; i++)
            changed |= !SameXml(before[i].Cf, after[i].Cf) || !SameXml(before[i].Dv, after[i].Dv) || !SameXml(before[i].Lk, after[i].Lk);
        if (changed)
        {
            void Put((Sheet S, List<System.Xml.Linq.XElement> Cf, List<System.Xml.Linq.XElement> Dv, List<System.Xml.Linq.XElement> Lk)[] v)
            {
                foreach (var (s, cf, dv, lk) in v) { SetList(s.CondFmt, cf); SetList(s.DataVal, dv); SetList(s.Links, lk); s.CfVersion++; s.LayoutDirty = true; }
            }
            foreach (var sh in Sheets) { sh.CfVersion++; sh.LayoutDirty = true; }
            AddUndo(() => Put(before), () => Put(after));
        }

        // grafici
        RemapObjects((sh, o) => MapChart(o.Chart, t => Mv(t, "")) is { } c ? CloneObject(o, c) : null);
    }

    static bool SameXml(List<System.Xml.Linq.XElement> a, List<System.Xml.Linq.XElement> b) => a.Count == b.Count && a.Zip(b).All(p => System.Xml.Linq.XNode.DeepEquals(p.First, p.Second));
}
