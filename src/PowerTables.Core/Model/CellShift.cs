using PowerTables.Core.Formulas;

namespace PowerTables.Core;

public sealed partial class Workbook
{
    /// <summary>Inserisci celle: il blocco r1:r2 x c1:c2 diventa vuoto e le celle sotto (shiftDown) o a destra si spostano.</summary>
    public void InsertCells(Sheet s, int r1, int c1, int r2, int c2, bool shiftDown) => ShiftCells(s, r1, c1, r2, c2, shiftDown, true);

    /// <summary>Elimina celle: il blocco sparisce e le celle sotto (shiftUp) o a destra riempiono il vuoto.</summary>
    public void DeleteCells(Sheet s, int r1, int c1, int r2, int c2, bool shiftUp) => ShiftCells(s, r1, c1, r2, c2, shiftUp, false);

    /// <summary>Spostamento di celle singole. Rifiutato (InvalidOperationException, nulla cambia) se tocca celle unite attraversate dal bordo, tabelle, filtri o formule matriciali.
    /// ponytail: i riferimenti che attraversano il bordo della fascia non si estendono, e regole x14 (extLst) non si spostano.</summary>
    void ShiftCells(Sheet s, int r1, int c1, int r2, int c2, bool vertical, bool insert)
    {
        if (r2 < r1) (r1, r2) = (r2, r1);
        if (c2 < c1) (c1, c2) = (c2, c1);
        int at = vertical ? r1 : c1, n = vertical ? r2 - r1 + 1 : c2 - c1 + 1, p1 = vertical ? c1 : r1, p2 = vertical ? c2 : r2;
        int max = vertical ? Addr.MaxRow : Addr.MaxCol, count = insert ? n : -n;
        int Ax(int r, int c) => vertical ? r : c;
        int Pp(int r, int c) => vertical ? c : r;
        bool InBand(int pa, int pb) => pb >= p1 && pa <= p2;
        // --- controlli (prima di toccare qualcosa) ---
        foreach (var m in s.Merges)
        {
            int a = Ax(m.R1, m.C1), b = Ax(m.R2, m.C2), pa = Pp(m.R1, m.C1), pb = Pp(m.R2, m.C2);
            if (b < at || !InBand(pa, pb)) continue;
            if (pa < p1 || pb > p2 || (a < at && b >= at) || (!insert && a >= at && a < at + n && b >= at + n)) throw new InvalidOperationException("Impossibile: l'operazione interessa celle unite.");
        }
        foreach (var t in s.Tables) if (Ax(t.R2, t.C2) >= at && InBand(Pp(t.R1, t.C1), Pp(t.R2, t.C2))) throw new InvalidOperationException("Impossibile: l'operazione interessa una tabella.");
        if (s.Filter is { } fl && Ax(fl.R2, fl.C2) >= at && InBand(Pp(fl.R1, fl.C1), Pp(fl.R2, fl.C2))) throw new InvalidOperationException("Impossibile: l'operazione interessa un'area con filtro.");
        bool Moves(long k) { int r = Addr.Row(k), c = Addr.Col(k); return Ax(r, c) >= at && Pp(r, c) >= p1 && Pp(r, c) <= p2; }
        foreach (var kv in s.Cells)
        {
            if (!Moves(kv.Key)) continue;
            if (kv.Value.F is { Opaque: true }) throw new InvalidOperationException("Impossibile: l'operazione interessa una formula matriciale.");
            if (insert && Ax(Addr.Row(kv.Key), Addr.Col(kv.Key)) + n > max && !kv.Value.IsEmpty) throw new InvalidOperationException("Impossibile: ci sono celle in fondo al foglio che andrebbero perse.");
        }
        // --- formule di tutti i fogli ---
        var fch = new List<(Sheet S, long K, FormulaInfo Old, FormulaInfo New)>();
        foreach (var sh in Sheets)
            foreach (var kv in sh.Cells)
                if (kv.Value.F is { Opaque: false } f)
                {
                    string nt = FormulaText.AdjustLines(f.Text, sh.Name, s.Name, vertical, at, count, p1, p2);
                    if (nt != f.Text) fch.Add((sh, kv.Key, f, new FormulaInfo { Text = nt, CellAttrs = f.CellAttrs }));
                }
        var oldCells = new Dictionary<long, Cell>(s.Cells); var oldRich = new Dictionary<long, (string, string)>(s.Rich);
        var oldCmts = new Dictionary<long, CellComment>(s.Comments); var oldMerges = new List<MergeRange>(s.Merges);
        var oldNames = new Dictionary<string, string>(Names); var oldLocal = new Dictionary<(int, string), string>(LocalNames);
        var oldPrint = Sheets.Select(x => x.PrintArea).ToArray();
        var oldSecs = Sheets.Select(x => (x, CloneList(x.CondFmt), CloneList(x.DataVal), CloneList(x.Links))).ToList();
        long Map(long k, out bool gone)
        {
            gone = false; int r = Addr.Row(k), c = Addr.Col(k);
            if (!Moves(k)) return k;
            int a = Ax(r, c);
            if (!insert && a < at + n) { gone = true; return 0; }
            int na = a + count;
            return vertical ? Addr.Key(na, c) : Addr.Key(r, na);
        }
        // formattazioni condizionali, convalide, collegamenti: intervalli e formule seguono lo spostamento
        string AdjRef(string text, string host) => FormulaText.AdjustLines(text, host, s.Name, vertical, at, count, p1, p2);
        void AdjustSections()
        {
            foreach (var sh in Sheets)
            {
                bool own = ReferenceEquals(sh, s);
                foreach (var list in new[] { sh.CondFmt, sh.DataVal })
                {
                    foreach (var e in list.ToList())
                    {
                        if (own && (string?)e.Attribute("sqref") is { } sq)
                        {
                            string nq = string.Join(' ', sq.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(x => AdjRef(x, s.Name)).Where(x => !x.Contains("#REF!")));
                            if (nq.Length == 0) { list.Remove(e); continue; }
                            e.SetAttributeValue("sqref", nq);
                        }
                        foreach (var fe in e.Descendants().Where(x => x.Name.LocalName is "formula" or "formula1" or "formula2")) fe.Value = AdjRef(fe.Value, sh.Name);
                    }
                }
                foreach (var lk in sh.Links)
                {
                    if (own && (string?)lk.Attribute("ref") is { } rf) lk.SetAttributeValue("ref", AdjRef(rf, s.Name) is var nr && !nr.Contains("#REF!") ? nr : rf);   // ponytail: collegamento su una cella eliminata resta dov'era
                    if ((string?)lk.Attribute("location") is { } loc) lk.SetAttributeValue("location", AdjRef(loc, sh.Name));
                }
                sh.CfVersion++; sh.LayoutDirty = true;
            }
        }
        void Apply(bool redo)
        {
            foreach (var (sh, k, o, nw) in fch) { var c = sh.Get(Addr.Row(k), Addr.Col(k)); c.F = redo ? nw : o; sh.Cells[k] = c; }
            if (redo)
            {
                var cells = new Dictionary<long, Cell>(); foreach (var kv in new Dictionary<long, Cell>(s.Cells)) { long nk = Map(kv.Key, out bool g); if (!g) cells[nk] = kv.Value; }
                var rich = new Dictionary<long, (string, string)>(); foreach (var kv in s.Rich) { long nk = Map(kv.Key, out bool g); if (!g) rich[nk] = kv.Value; }
                var cm = new Dictionary<long, CellComment>(); foreach (var kv in s.Comments) { long nk = Map(kv.Key, out bool g); if (!g) { cm[nk] = kv.Value; if (nk != kv.Key) kv.Value.Orig = null; } }
                Replace(s.Cells, cells); Replace(s.Rich, rich); Replace(s.Comments, cm);
                var mg = new List<MergeRange>();
                foreach (var m in oldMerges)
                {
                    int a = Ax(m.R1, m.C1), b = Ax(m.R2, m.C2);
                    if (!(InBand(Pp(m.R1, m.C1), Pp(m.R2, m.C2)) && a >= at)) { mg.Add(m); continue; }
                    if (!insert && b < at + n) continue;   // tutta nell'area eliminata
                    mg.Add(vertical ? new MergeRange(m.R1 + count, m.C1, m.R2 + count, m.C2) : new MergeRange(m.R1, m.C1 + count, m.R2, m.C2 + count));
                }
                s.Merges.Clear(); s.Merges.AddRange(mg);
                AdjustSections();
                foreach (var sh in Sheets) if (sh.PrintArea != null) sh.PrintArea = FormulaText.AdjustLines(sh.PrintArea, "", s.Name, vertical, at, count, p1, p2);
                foreach (var k in Names.Keys.ToList()) Names[k] = FormulaText.AdjustLines(Names[k], "", s.Name, vertical, at, count, p1, p2);
                foreach (var k in LocalNames.Keys.ToList()) LocalNames[k] = FormulaText.AdjustLines(LocalNames[k], "", s.Name, vertical, at, count, p1, p2);
            }
            else
            {
                Replace(s.Cells, oldCells); Replace(s.Rich, oldRich); Replace(s.Comments, oldCmts); foreach (var cm in oldCmts.Values) cm.Orig = null;
                s.Merges.Clear(); s.Merges.AddRange(oldMerges);
                foreach (var (x, cf, dv, lk) in oldSecs) { SetList(x.CondFmt, CloneList(cf)); SetList(x.DataVal, CloneList(dv)); SetList(x.Links, CloneList(lk)); x.CfVersion++; x.LayoutDirty = true; }
                Replace(Names, oldNames); Replace(LocalNames, oldLocal);
                for (int i = 0; i < oldPrint.Length && i < Sheets.Count; i++) Sheets[i].PrintArea = oldPrint[i];
            }
            s.CommentsDirty = true; s.RecomputeExtent(); s.LayoutDirty = true; NamesDirty = true;
            foreach (var k in oldCells.Keys) s.MarkRowDirty(Addr.Row(k));
            foreach (var k in s.Cells.Keys) s.MarkRowDirty(Addr.Row(k));
            foreach (var (sh, k, _, _) in fch) sh.MarkRowDirty(Addr.Row(k));
            InvalidateGraph(); _formulasChanged = true; FormulasChangedSinceOpen = true;
            foreach (var sh in Sheets) foreach (var kv in sh.Cells) if (kv.Value.F != null) _changed.Add((sh, kv.Key));
        }
        Do(insert ? "Inserisci celle" : "Elimina celle", () =>
        {
            Apply(true); AddUndo(() => Apply(false), () => Apply(true));
            RemapObjects((sh, o) => MapChart(o.Chart, t => FormulaText.AdjustLines(t, sh.Name, s.Name, vertical, at, count, p1, p2)) is { } c ? CloneObject(o, c) : null);
        });
    }
}
