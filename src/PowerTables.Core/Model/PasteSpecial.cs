using PowerTables.Core.Formulas;

namespace PowerTables.Core;

public enum PasteWhat { All, Formulas, Values, Formats }
public enum PasteOp { None, Add, Subtract, Multiply, Divide }

public sealed partial class Workbook
{
    /// <summary>Incolla speciale (da copia, non da taglia): contenuto (tutto, formule, valori, formati), operazione con le celle di destinazione e trasposizione.
    /// ponytail: con Trasponi le formule diventano valori; con un'operazione la formula di destinazione diventa il suo valore → adattare i riferimenti / comporre la formula come Excel.</summary>
    public (int R2, int C2) PasteSpecial(ClipData clip, Sheet s, int r, int c, PasteWhat what, PasteOp op, bool transpose)
    {
        int rows = transpose ? clip.Cols : clip.Rows, cols = transpose ? clip.Rows : clip.Cols;
        int r2 = Math.Min(Addr.MaxRow, r + rows - 1), c2 = Math.Min(Addr.MaxCol, c + cols - 1);
        int dr = r - clip.Row, dc = c - clip.Col;
        Do("Incolla speciale", () =>
        {
            for (int i = 0; i < clip.Rows; i++)
                for (int j = 0; j < clip.Cols; j++)
                {
                    int tr = r + (transpose ? j : i), tc = c + (transpose ? i : j);
                    if (tr > r2 || tc > c2) continue;
                    var src = clip.Cells[i, j]; var dst = s.Get(tr, tc); var nc = dst;
                    if (what == PasteWhat.Formats) nc.Style = src.Style;
                    else
                    {
                        bool keepFormula = what != PasteWhat.Values && !transpose && op == PasteOp.None;
                        nc = src;
                        if (src.F != null) nc.F = keepFormula && !src.F.Opaque ? new FormulaInfo { Text = FormulaText.Shift(src.F.Text, dr, dc) } : null;
                        if (what != PasteWhat.All) nc.Style = dst.Style;
                        if (op != PasteOp.None && src.Kind == CellKind.Num && dst.Kind is CellKind.Num or CellKind.Empty)
                        {
                            double a = dst.Kind == CellKind.Num ? dst.Num : 0, b = src.Num;
                            if (op == PasteOp.Divide && b == 0) { nc.Kind = CellKind.Err; nc.Num = (int)CellError.Div0; nc.Obj = null; }
                            else
                            {
                                nc.Kind = CellKind.Num; nc.Obj = null;
                                nc.Num = op switch { PasteOp.Add => a + b, PasteOp.Subtract => a - b, PasteOp.Multiply => a * b, _ => a / b };
                            }
                            nc.F = null; if (what == PasteWhat.All) nc.Style = what == PasteWhat.All ? src.Style : dst.Style;
                        }
                        else if (op != PasteOp.None) { nc = dst; }   // origine o destinazione non numerica: la cella resta com'è
                    }
                    Write(s, tr, tc, nc);
                }
        });
        return (r2, c2);
    }
}
