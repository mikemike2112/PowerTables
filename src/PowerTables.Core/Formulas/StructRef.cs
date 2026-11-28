using System.Globalization;

namespace PowerTables.Core.Formulas;

/// <summary>Riferimenti strutturati di tabella: Tabella1[Col], Tabella1[[#This Row],[Col]], [@Col], Tabella1[#All], Tabella1[[Col1]:[Col2]].
/// Si risolvono a un intervallo A1 al momento del calcolo (la tabella può cambiare area). Riga dei totali: solo con #Totals/#All.</summary>
public static class StructRef
{
    static List<string> SplitTop(string s, char sep)
    {
        var l = new List<string>(); int depth = 0, last = 0;
        for (int i = 0; i < s.Length; i++)
        {
            char c = s[i];
            if (c == '\'') i++;
            else if (c == '[') depth++;
            else if (c == ']') depth--;
            else if (c == sep && depth == 0) { l.Add(s[last..i]); last = i + 1; }
        }
        l.Add(s[last..]);
        return l;
    }

    static string Unwrap(string x)
    {
        x = x.Trim();
        if (x.Length >= 2 && x[0] == '[' && x[^1] == ']') x = x[1..^1];
        var sb = new System.Text.StringBuilder();
        for (int i = 0; i < x.Length; i++) { if (x[i] == '\'' && i + 1 < x.Length) i++; sb.Append(x[i]); }
        return sb.ToString();
    }

    /// <summary>Tabella citata (nome vuoto = quella che contiene la cella) e il resto del testo "[...]".</summary>
    static (Sheet S, TableDef T, string Spec) Find(string text, Workbook wb, Sheet sheet, int row, int col)
    {
        int ix = text.IndexOf('[');
        string name = text[..ix], spec = text[ix..];
        if (name.Length == 0)
        {
            var t = row > 0 ? wb.TableAt(sheet, row, col) : null;
            return t == null ? throw new ExcelEx(CellError.Ref) : (sheet, t, spec);
        }
        foreach (var sh in wb.Sheets) foreach (var t in sh.Tables) if (string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase)) return (sh, t, spec);
        throw new ExcelEx(CellError.Ref);
    }

    /// <summary>Intervallo A1 del riferimento. row = riga della cella con la formula (0 = sconosciuta: "questa riga" diventa tutta l'area dati, per le dipendenze).</summary>
    public static RangeRef Resolve(string text, Workbook wb, Sheet sheet, int row, int col)
    {
        var (sh, t, spec) = Find(text, wb, sheet, row, col);
        string inner = spec[1..^1];
        bool all = false, data = false, headers = false, totals = false, thisRow = false;
        var cols = new List<string>(); bool colRange = false;
        if (inner.StartsWith('@'))
        {
            thisRow = true; string rest = inner[1..];
            if (rest.Length > 0) { cols.Add(Unwrap(rest)); }
        }
        else
            foreach (var part in SplitTop(inner, ','))
            {
                var ends = SplitTop(part, ':');
                if (ends.Count == 2) { cols.Add(Unwrap(ends[0])); cols.Add(Unwrap(ends[1])); colRange = true; continue; }
                string u = Unwrap(part);
                switch (u.ToLowerInvariant())
                {
                    case "#all": all = true; break;
                    case "#data": data = true; break;
                    case "#headers": headers = true; break;
                    case "#totals": totals = true; break;
                    case "#this row": thisRow = true; break;
                    default: if (u.StartsWith('#')) throw new ExcelEx(CellError.Ref); cols.Add(u); break;
                }
            }
        int hdr = t.NoHeader ? 0 : 1, tot = t.Totals ? 1 : 0;
        int dataLo = t.R1 + hdr, dataHi = t.R2 - tot, r1, r2;
        if (thisRow)
        {
            if (row == 0) (r1, r2) = (dataLo, dataHi);
            else if (!ReferenceEquals(sh, sheet) || row < dataLo || row > dataHi) throw new ExcelEx(CellError.Value);
            else r1 = r2 = row;
        }
        else if (all || (headers && (data || totals)) || (data && totals)) (r1, r2) = (headers || all ? t.R1 : dataLo, totals || all ? t.R2 : dataHi);
        else if (headers) { if (t.NoHeader) throw new ExcelEx(CellError.Ref); r1 = r2 = t.R1; }
        else if (totals) { if (!t.Totals) throw new ExcelEx(CellError.Ref); r1 = r2 = t.R2; }
        else (r1, r2) = (dataLo, dataHi);
        if (r2 < r1) throw new ExcelEx(CellError.Ref);
        int c1 = t.C1, c2 = t.C2;
        if (cols.Count > 0)
        {
            int Idx(string n)
            {
                for (int c = t.C1; c <= t.C2; c++)
                {
                    string h = t.NoHeader ? "Column" + (c - t.C1 + 1) : Convert.ToString(sh.Get(t.R1, c).Value, CultureInfo.InvariantCulture) ?? "";
                    if (string.Equals(h, n, StringComparison.OrdinalIgnoreCase)) return c;
                }
                throw new ExcelEx(CellError.Ref);
            }
            c1 = Idx(cols[0]); c2 = colRange ? Idx(cols[1]) : c1;
            if (c2 < c1) (c1, c2) = (c2, c1);
        }
        return new RangeRef(sh, r1, c1, r2, c2);
    }
}
