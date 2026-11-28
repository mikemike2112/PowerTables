using PowerTables.Core.Formulas;

namespace PowerTables.Core;

public sealed partial class Workbook
{
    /// <summary>Inserisce <paramref name="count"/> righe (o colonne) prima di <paramref name="at"/>, aggiornando riferimenti delle formule.</summary>
    public void InsertLines(Sheet s, bool rows, int at, int count = 1)
    {
        if (count < 1 || at < 1) return;
        int lim = rows ? Addr.MaxRow : Addr.MaxCol, used = rows ? s.MaxRow : s.MaxCol;
        if (at <= used && used + count > lim) throw new InvalidOperationException("Impossibile inserire: ci sono celle in fondo al foglio che andrebbero perse.");
        Lines(s, rows, at, count, rows ? "Inserisci righe" : "Inserisci colonne");
    }

    /// <summary>Elimina <paramref name="count"/> righe (o colonne) da <paramref name="at"/>; i riferimenti eliminati diventano #REF!.</summary>
    public void DeleteLines(Sheet s, bool rows, int at, int count = 1)
    {
        if (count < 1 || at < 1) return;
        Lines(s, rows, at, -count, rows ? "Elimina righe" : "Elimina colonne");
    }

    void Lines(Sheet s, bool rows, int at, int count, string name)
    {
        // formule matriciali/dinamiche (XML originale con l'intervallo ref=): spostarle lo renderebbe incoerente → si rifiuta prima di toccare qualcosa
        foreach (var kv in s.Cells)
            if (kv.Value.F is { Opaque: true } && (rows ? Addr.Row(kv.Key) : Addr.Col(kv.Key)) >= at && (count > 0 || (rows ? Addr.Row(kv.Key) : Addr.Col(kv.Key)) >= at - count))
                throw new InvalidOperationException("Impossibile: l'operazione sposterebbe una formula matriciale o dinamica (" + Addr.A1(Addr.Row(kv.Key), Addr.Col(kv.Key)) + ").");
        // istantanea per l'annullamento
        var oldCells = new Dictionary<long, Cell>(s.Cells);
        var oldRows = new Dictionary<int, RowInfo>(s.Rows);
        var oldCols = new Dictionary<int, ColInfo>(s.Cols);
        var oldMerges = new List<MergeRange>(s.Merges);
        var oldRich = new Dictionary<long, (string, string)>(s.Rich);
        var oldComments = new Dictionary<long, CellComment>(s.Comments);
        var oldFilter = s.Filter;
        var oldFilterCopy = oldFilter == null ? null : new AutoFilterState { R1 = oldFilter.R1, C1 = oldFilter.C1, R2 = oldFilter.R2, C2 = oldFilter.C2, Allowed = new(oldFilter.Allowed), Dirty = true };
        int oldMaxR = s.MaxRow, oldMaxC = s.MaxCol;
        var oldCf = CloneList(s.CondFmt); var oldDv = CloneList(s.DataVal); var oldLk = CloneList(s.Links); var oldTb = s.Tables.Select(t => t.Clone()).ToList();
        var oldOthers = Sheets.Where(x => !ReferenceEquals(x, s)).Select(x => (x, CloneList(x.CondFmt), CloneList(x.DataVal), CloneList(x.Links))).ToList();

        int Map(int v) { var m = FormulaText.MapSpan(v, v, at, count); return m == null ? 0 : m.Value.Lo; }
        long MapKey(long k, out bool gone)
        {
            int r = Addr.Row(k), c = Addr.Col(k);
            int n = Map(rows ? r : c);
            gone = n == 0;
            return gone ? 0 : rows ? Addr.Key(n, c) : Addr.Key(r, n);
        }

        var op = new LineOp(s.Name, rows, at, count);
        var inv = new LineOp(s.Name, rows, at, -count);
        var oldNames = new Dictionary<string, string>(Names); var oldLocal = new Dictionary<(int, string), string>(LocalNames);
        var oldPrint = Sheets.Select(x => x.PrintArea).ToArray();
        void AdjustNames()
        {
            NamesDirty = true;
            foreach (var sh in Sheets) if (sh.PrintArea != null) sh.PrintArea = FormulaText.AdjustLines(sh.PrintArea, "", s.Name, rows, at, count);
            foreach (var k in Names.Keys.ToList()) Names[k] = FormulaText.AdjustLines(Names[k], "", s.Name, rows, at, count);
            foreach (var k in LocalNames.Keys.ToList()) LocalNames[k] = FormulaText.AdjustLines(LocalNames[k], "", s.Name, rows, at, count);
        }
        void RestoreNames() { Replace(Names, oldNames); Replace(LocalNames, oldLocal); for (int i = 0; i < oldPrint.Length && i < Sheets.Count; i++) Sheets[i].PrintArea = oldPrint[i]; }
        // grafici (riferimenti delle serie, anche di altri fogli) e ancoraggio degli oggetti di questo foglio
        void AdjustObjects() => RemapObjects((sh, o) =>
        {
            var chart = MapChart(o.Chart, t => FormulaText.AdjustLines(t, sh.Name, s.Name, rows, at, count));
            int a1 = rows ? o.R1 : o.C1, a2 = rows ? o.R2 : o.C2;
            if (ReferenceEquals(sh, s))
            {
                var m = FormulaText.MapSpan(a1, a2, at, count) ?? (at, at);
                (a1, a2) = (m.Item1, Math.Max(m.Item1, Math.Min(m.Item2, rows ? Addr.MaxRow : Addr.MaxCol)));
            }
            if (chart == null && a1 == (rows ? o.R1 : o.C1) && a2 == (rows ? o.R2 : o.C2)) return null;
            var n = CloneObject(o, chart);
            if (rows) (n.R1, n.R2) = (a1, a2); else (n.C1, n.C2) = (a1, a2);
            return n;
        });
        var oldBreaks = (rows ? s.RowBreaks : s.ColBreaks).ToList();
        Action undoPivots = () => { };
        Begin(name);
        try
        {
            // formule di tutti i fogli
            var fchanges = new List<(Sheet S, long K, FormulaInfo Old, FormulaInfo New)>();
            foreach (var sh in Sheets)
                foreach (var kv in sh.Cells)
                    if (kv.Value.F is { Opaque: false } f)
                    {
                        string nt = FormulaText.AdjustLines(f.Text, sh.Name, s.Name, rows, at, count);
                        if (nt != f.Text) fchanges.Add((sh, kv.Key, f, new FormulaInfo { Text = nt, CellAttrs = f.CellAttrs }));
                    }
            void ApplyFormulas(bool redo)
            {
                foreach (var (sh, k, o, n) in fchanges)
                {
                    var c = sh.Get(Addr.Row(k), Addr.Col(k)); c.F = redo ? n : o; sh.Cells[k] = c;
                }
            }
            // ricostruzione del foglio
            void Remap()
            {
                var curCells = new Dictionary<long, Cell>(s.Cells); var curRich = new Dictionary<long, (string, string)>(s.Rich);
                var curRows = new Dictionary<int, RowInfo>(s.Rows); var curCols = new Dictionary<int, ColInfo>(s.Cols);
                var curMerges = new List<MergeRange>(s.Merges); var curFilter = s.Filter;
                var cells = new Dictionary<long, Cell>(curCells.Count);
                foreach (var kv in curCells) { long nk = MapKey(kv.Key, out bool gone); if (!gone) cells[nk] = kv.Value; }
                var rich = new Dictionary<long, (string, string)>();
                foreach (var kv in curRich) { long nk = MapKey(kv.Key, out bool gone); if (!gone) rich[nk] = kv.Value; }
                Replace(s.Cells, cells);
                Replace(s.Rich, rich);
                var cmts = new Dictionary<long, CellComment>(); foreach (var kv in s.Comments.ToList()) { long nk = MapKey(kv.Key, out bool gone); if (!gone) { cmts[nk] = kv.Value; if (nk != kv.Key) kv.Value.Orig = null; } }
                Replace(s.Comments, cmts); s.CommentsDirty = true;   // i commenti seguono le celle (il salvataggio toglie il vecchio e scrive il nuovo indirizzo)
                if (rows) { var d = new Dictionary<int, RowInfo>(); foreach (var kv in curRows) { int n = Map(kv.Key); if (n != 0) d[n] = kv.Value; } Replace(s.Rows, d); }
                else { var d = new Dictionary<int, ColInfo>(); foreach (var kv in curCols) { int n = Map(kv.Key); if (n != 0) d[n] = kv.Value; } Replace(s.Cols, d); }
                s.Merges.Clear();
                foreach (var m in curMerges)
                {
                    var sp = FormulaText.MapSpan(rows ? m.R1 : m.C1, rows ? m.R2 : m.C2, at, count);
                    if (sp == null) continue;
                    var nm = rows ? new MergeRange(sp.Value.Lo, m.C1, sp.Value.Hi, m.C2) : new MergeRange(m.R1, sp.Value.Lo, m.R2, sp.Value.Hi);
                    if (nm.R1 != nm.R2 || nm.C1 != nm.C2) s.Merges.Add(nm);
                }
                s.Filter = null;
                if (curFilter is { } f && FormulaText.MapSpan(rows ? f.R1 : f.C1, rows ? f.R2 : f.C2, at, count) is { } fs)
                {
                    var nf = new AutoFilterState { R1 = f.R1, C1 = f.C1, R2 = f.R2, C2 = f.C2, Dirty = true };
                    if (rows) { nf.R1 = fs.Lo; nf.R2 = fs.Hi; nf.Allowed = new(f.Allowed); }
                    else
                    {
                        nf.C1 = fs.Lo; nf.C2 = fs.Hi;
                        foreach (var kv in f.Allowed) { int n = Map(kv.Key); if (n != 0) nf.Allowed[n] = kv.Value; }
                    }
                    s.Filter = nf;
                }
                s.RecomputeExtent();
                AdjustSections(s, rows, at, count);
                undoPivots = AdjustFilePivots(s, rows, at, count);
                {   // interruzioni di pagina manuali: seguono le righe/colonne (quelle sulle righe eliminate spariscono)
                    var set = rows ? s.RowBreaks : s.ColBreaks; var moved = new List<int>();
                    foreach (var id in set) { if (count > 0) moved.Add(id >= at ? id + count : id); else if (id < at) moved.Add(id); else if (id >= at - count) moved.Add(id + count); }
                    set.Clear(); foreach (var id in moved) set.Add(id);
                }
                foreach (var sh in Sheets.Where(x => !ReferenceEquals(x, s)))   // convalide/formattazioni di altri fogli che puntano a questo (es. elenco da un altro foglio)
                {
                    foreach (var fe in sh.CondFmt.Concat(sh.DataVal).SelectMany(e => e.Descendants()).Where(x => x.Name.LocalName is "formula" or "formula1" or "formula2")) fe.Value = FormulaText.AdjustLines(fe.Value, sh.Name, s.Name, rows, at, count);
                    foreach (var lk in sh.Links) if ((string?)lk.Attribute("location") is { } loc) lk.SetAttributeValue("location", FormulaText.AdjustLines(loc, sh.Name, s.Name, rows, at, count));   // collegamenti interni
                    sh.CfVersion++; sh.LayoutDirty = true;
                }
                Touch();
            }
            void Restore()
            {
                Replace(s.Cells, oldCells); Replace(s.Rich, oldRich);  Replace(s.Comments, oldComments); foreach (var cm in oldComments.Values) cm.Orig = null; s.CommentsDirty = true; Replace(s.Rows, oldRows); Replace(s.Cols, oldCols);
                s.Merges.Clear(); s.Merges.AddRange(oldMerges);
                s.Filter = oldFilterCopy == null ? null : new AutoFilterState { R1 = oldFilterCopy.R1, C1 = oldFilterCopy.C1, R2 = oldFilterCopy.R2, C2 = oldFilterCopy.C2, Allowed = new(oldFilterCopy.Allowed), Dirty = true };
                s.MaxRow = oldMaxR; s.MaxCol = oldMaxC;
                { var set = rows ? s.RowBreaks : s.ColBreaks; set.Clear(); foreach (var id in oldBreaks) set.Add(id); }
                undoPivots();
                SetList(s.CondFmt, oldCf); SetList(s.DataVal, oldDv); SetList(s.Links, oldLk); s.CfVersion++; foreach (var (x, cf, dv, lk) in oldOthers) { SetList(x.CondFmt, cf); SetList(x.DataVal, dv); SetList(x.Links, lk); x.CfVersion++; x.LayoutDirty = true; } s.Tables.Clear(); s.Tables.AddRange(oldTb.Select(t => t.Clone()));
                Touch();
            }
            // righe da riscrivere nel file + ricalcolo di tutte le formule
            void Touch()
            {
                s.LayoutDirty = true;
                foreach (var k in oldCells.Keys) s.MarkRowDirty(Addr.Row(k));
                foreach (var k in s.Cells.Keys) s.MarkRowDirty(Addr.Row(k));
                foreach (var r in oldRows.Keys) s.MarkRowDirty(r);
                foreach (var r in s.Rows.Keys) s.MarkRowDirty(r);
                foreach (var (sh, k, _, _) in fchanges) sh.MarkRowDirty(Addr.Row(k));
                InvalidateGraph();
                _formulasChanged = true; FormulasChangedSinceOpen = true;
                foreach (var sh in Sheets) foreach (var kv in sh.Cells) if (kv.Value.F != null) _changed.Add((sh, kv.Key));
            }
            ApplyFormulas(true); Remap(); AdjustNames(); AdjustObjects(); s.LineOps.Add(op);
            AddUndo(() =>
            {
                ApplyFormulas(false); Restore(); RestoreNames();
                if (s.LineOps.Count > 0 && ReferenceEquals(s.LineOps[^1], op)) s.LineOps.RemoveAt(s.LineOps.Count - 1); else s.LineOps.Add(inv); // ponytail: dopo un salvataggio l'annullo di un'eliminazione non riespande CF/convalida → memorizzare la regola originale
            }, () => { ApplyFormulas(true); Remap(); AdjustNames(); s.LineOps.Add(op); });
        }
        finally { End(); }
    }

    static void Replace<K, V>(Dictionary<K, V> d, Dictionary<K, V> src) where K : notnull
    {
        if (ReferenceEquals(d, src)) return;
        d.Clear(); foreach (var kv in src) d[kv.Key] = kv.Value;
    }
}
