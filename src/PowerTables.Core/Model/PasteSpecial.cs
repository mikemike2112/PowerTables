using PowerTables.Core.Formulas;

namespace PowerTables.Core;

public enum PasteWhat { All, Formulas, Values, Formats }
public enum PasteOp { None, Add, Subtract, Multiply, Divide }

public sealed partial class Workbook
{
    /// <summary>Incolla speciale (da copia, non da taglia): contenuto (tutto, formule, valori, formati), operazione con le celle di destinazione e trasposizione.
    /// Trasponi: i riferimenti relativi delle formule si spostano dello scarto fra la cella d'origine e quella di arrivo (come una copia normale). Operazione su una formula di destinazione: =(formula)op valore.
    /// ponytail: le formule matriciali (opache) diventano valori; l'operazione usa il valore (non la formula) dell'origine.</summary>
    public (int R2, int C2) PasteSpecial(ClipData clip, Sheet s, int r, int c, PasteWhat what, PasteOp op, bool transpose)
    {
        int rows = transpose ? clip.Cols : clip.Rows, cols = transpose ? clip.Rows : clip.Cols;
        int r2 = Math.Min(Addr.MaxRow, r + rows - 1), c2 = Math.Min(Addr.MaxCol, c + cols - 1);
        Do("Incolla speciale", () =>
        {
            for (int i = 0; i < clip.Rows; i++)
                for (int j = 0; j < clip.Cols; j++)
                {
                    int tr = r + (transpose ? j : i), tc = c + (transpose ? i : j);
                    if (tr > r2 || tc > c2) continue;
                    var src = clip.Cells[i, j]; var dst = s.Get(tr, tc); var nc = dst;
                    // formula d'origine adattata alla cella di arrivo (con Trasponi i riferimenti dentro l'area si trasportano nella posizione trasposta)
                    string? moved = src.F is { Opaque: false } sf
                        ? (transpose ? FormulaText.TransposeRefs(sf.Text, clip.Source.Name, clip.Row, clip.Col, clip.Row + clip.Rows - 1, clip.Col + clip.Cols - 1, r, c, tr - (clip.Row + i), tc - (clip.Col + j))
                                     : FormulaText.Shift(sf.Text, tr - (clip.Row + i), tc - (clip.Col + j)))
                        : null;
                    if (what == PasteWhat.Formats) nc.Style = src.Style;
                    else
                    {
                        bool keepFormula = what != PasteWhat.Values && op == PasteOp.None;
                        nc = src;
                        if (src.F != null) nc.F = keepFormula && moved != null ? new FormulaInfo { Text = moved } : null;
                        if (what != PasteWhat.All) nc.Style = dst.Style;
                        string sym = op switch { PasteOp.Add => "+", PasteOp.Subtract => "-", PasteOp.Multiply => "*", _ => "/" };
                        if (op != PasteOp.None && moved != null && what != PasteWhat.Values && dst.Kind is CellKind.Num or CellKind.Empty or CellKind.Bool)
                        {
                            // origine formula: la destinazione diventa =<dest>op(<formula d'origine>), dest = formula, numero o 0 se vuota (come Excel)
                            string left = dst.F is { Opaque: false } lf ? (op is PasteOp.Multiply or PasteOp.Divide ? "(" + lf.Text + ")" : lf.Text)
                                : dst.Kind == CellKind.Empty ? "0" : (dst.Kind == CellKind.Bool ? (dst.Num != 0 ? "TRUE" : "FALSE") : dst.Num.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
                            nc = dst; nc.F = new FormulaInfo { Text = left + sym + "(" + moved + ")", CellAttrs = dst.F?.CellAttrs };
                            if (what == PasteWhat.All) nc.Style = src.Style;
                        }
                        else if (op != PasteOp.None && src.Kind == CellKind.Num && dst.Kind is CellKind.Num or CellKind.Empty)
                        {
                            double a = dst.Kind == CellKind.Num ? dst.Num : 0, b = src.Num;
                            if (op == PasteOp.Divide && b == 0) { nc.Kind = CellKind.Err; nc.Num = (int)CellError.Div0; nc.Obj = null; }
                            else
                            {
                                nc.Kind = CellKind.Num; nc.Obj = null;
                                nc.Num = op switch { PasteOp.Add => a + b, PasteOp.Subtract => a - b, PasteOp.Multiply => a * b, _ => a / b };
                            }
                            nc.F = null; if (what == PasteWhat.All) nc.Style = src.Style;
                            if (dst.F is { Opaque: false } df)   // formula di destinazione: si compone =(formula)op valore, il valore si ricalcola
                            {
                                nc = dst; nc.F = new FormulaInfo { Text = "(" + df.Text + ")" + sym + src.Num.ToString("R", System.Globalization.CultureInfo.InvariantCulture), CellAttrs = df.CellAttrs };
                                if (what == PasteWhat.All) nc.Style = src.Style;
                            }
                        }
                        else if (op != PasteOp.None) { nc = dst; }   // origine o destinazione non numerica: la cella resta com'è
                    }
                    Write(s, tr, tc, nc);
                }
        });
        return (r2, c2);
    }
}
