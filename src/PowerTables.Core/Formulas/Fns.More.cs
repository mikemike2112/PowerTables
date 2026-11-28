namespace PowerTables.Core.Formulas;

/// <summary>Funzioni statistiche, finanziarie e di data più usate che mancavano (valori confrontati con quelli noti di Excel nei test).</summary>
public static partial class Fns
{
    static (List<double> Y, List<double> X)? Pairs(object?[] a)
    {
        var y = Flat(a[0]).OfType<double>().ToList(); var x = Flat(a[1]).OfType<double>().ToList();
        return x.Count != y.Count || x.Count < 2 ? null : (y, x);
    }

    /// <summary>Pendenza, intercetta e R² della retta ai minimi quadrati; null se la x non varia.</summary>
    static (double Slope, double Icpt, double R2)? Fit(List<double> y, List<double> x)
    {
        double mx = x.Average(), my = y.Average(), sxy = 0, sxx = 0, syy = 0;
        for (int i = 0; i < x.Count; i++) { sxy += (x[i] - mx) * (y[i] - my); sxx += (x[i] - mx) * (x[i] - mx); syy += (y[i] - my) * (y[i] - my); }
        if (sxx == 0) return null;
        return (sxy / sxx, my - sxy / sxx * mx, syy == 0 ? 1 : sxy * sxy / (sxx * syy));
    }

    static double Comb(double n, double k) { double r = 1; for (int i = 1; i <= k; i++) r = r * (n - k + i) / i; return Math.Round(r); }

    static void RegisterMore()
    {
        R("SUMSQ", 1, 255, (cx, a) => Nums(a).Sum(d => d * d));
        R("GEOMEAN", 1, 255, (cx, a) => { var l = Nums(a).ToList(); return l.Count == 0 || l.Any(d => d <= 0) ? CellError.Num : Math.Exp(l.Average(Math.Log)); });
        R("HARMEAN", 1, 255, (cx, a) => { var l = Nums(a).ToList(); return l.Count == 0 || l.Any(d => d <= 0) ? CellError.Num : l.Count / l.Sum(d => 1 / d); });
        R("AVEDEV", 1, 255, (cx, a) => { var l = Nums(a).ToList(); if (l.Count == 0) return CellError.Num; double m = l.Average(); return l.Average(d => Math.Abs(d - m)); });
        R("DEVSQ", 1, 255, (cx, a) => { var l = Nums(a).ToList(); if (l.Count == 0) return CellError.Num; double m = l.Average(); return l.Sum(d => (d - m) * (d - m)); });
        foreach (var n in new[] { "QUARTILE", "QUARTILE.INC" })
            R(n, 2, 2, (cx, a) =>
            {
                double q = Math.Truncate(V.Num(V.Scalar(a[1], cx)));
                return q is < 0 or > 4 ? CellError.Num : Percentile(cx, [a[0], q / 4]);
            });
        R("SLOPE", 2, 2, (cx, a) => Pairs(a) is { } p && Fit(p.Y, p.X) is { } f ? f.Slope : CellError.Div0);
        R("INTERCEPT", 2, 2, (cx, a) => Pairs(a) is { } p && Fit(p.Y, p.X) is { } f ? f.Icpt : CellError.Div0);
        R("RSQ", 2, 2, (cx, a) => Pairs(a) is { } p && p.Y.Distinct().Count() > 1 && Fit(p.Y, p.X) is { } f ? f.R2 : CellError.Div0);
        foreach (var n in new[] { "FORECAST", "FORECAST.LINEAR" })
            R(n, 3, 3, (cx, a) => Pairs([a[1], a[2]]) is { } p && Fit(p.Y, p.X) is { } f ? f.Icpt + f.Slope * V.Num(V.Scalar(a[0], cx)) : CellError.Div0);
        foreach (var (n, samp) in new[] { ("COVARIANCE.P", false), ("COVAR", false), ("COVARIANCE.S", true) })
        {
            bool s = samp;
            R(n, 2, 2, (cx, a) =>
            {
                if (Pairs(a) is not { } p) return CellError.NA;
                double mx = p.X.Average(), my = p.Y.Average(), t = 0;
                for (int i = 0; i < p.X.Count; i++) t += (p.X[i] - mx) * (p.Y[i] - my);
                return t / (s ? p.X.Count - 1 : p.X.Count);
            });
        }
        S("COMBIN", 2, 2, a => { double n = Math.Truncate(V.Num(a[0])), k = Math.Truncate(V.Num(a[1])); return n < 0 || k < 0 || k > n ? CellError.Num : Comb(n, k); }, true);
        S("PERMUT", 2, 2, a => { double n = Math.Truncate(V.Num(a[0])), k = Math.Truncate(V.Num(a[1])); if (n < 0 || k < 0 || k > n) return CellError.Num; double r = 1; for (int i = 0; i < k; i++) r *= n - i; return r; }, true);
        S("SQRTPI", 1, 1, a => { double x = V.Num(a[0]); return x < 0 ? CellError.Num : Math.Sqrt(x * Math.PI); }, true);
        S("SLN", 3, 3, a => V.Num(a[2]) == 0 ? CellError.Div0 : (V.Num(a[0]) - V.Num(a[1])) / V.Num(a[2]));
        S("EFFECT", 2, 2, a => { double r = V.Num(a[0]), n = Math.Truncate(V.Num(a[1])); return r <= 0 || n < 1 ? CellError.Num : Math.Pow(1 + r / n, n) - 1; });
        S("NOMINAL", 2, 2, a => { double r = V.Num(a[0]), n = Math.Truncate(V.Num(a[1])); return r <= 0 || n < 1 ? CellError.Num : n * (Math.Pow(1 + r, 1 / n) - 1); });
        S("DAYS360", 2, 3, a =>
        {
            double s1 = Math.Floor(Serial(a[0])), s2 = Math.Floor(Serial(a[1])); bool eu = a.Length > 2 && V.Bool(a[2]);
            var (y1, m1, d1) = XlDate.FromSerial(s1); var (y2, m2, d2) = XlDate.FromSerial(s2);
            static bool LastFeb(int y, int m, int d) => m == 2 && d == DateTime.DaysInMonth(y, 2);   // ponytail: 1900 trattato come anno non bisestile → bug del 29/02/1900 non riprodotto
            if (eu) { if (d1 == 31) d1 = 30; if (d2 == 31) d2 = 30; }
            else
            {
                if (LastFeb(y1, m1, d1)) { if (LastFeb(y2, m2, d2)) d2 = 30; d1 = 30; }
                if (d2 == 31 && d1 >= 30) d2 = 30;
                if (d1 == 31) d1 = 30;
            }
            return (double)((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1));
        }, true);
        R("IRR", 1, 2, (cx, a) =>
        {
            var v = Nums([a[0]]).ToList();
            if (!v.Any(d => d > 0) || !v.Any(d => d < 0)) return CellError.Num;
            double g = a.Length > 1 ? V.Num(V.Scalar(a[1], cx)) : 0.1;
            for (int it = 0; it < 100; it++)
            {
                double f = 0, df = 0;
                for (int i = 0; i < v.Count; i++) { double p = Math.Pow(1 + g, i); f += v[i] / p; df -= i * v[i] / (p * (1 + g)); }
                if (df == 0 || double.IsNaN(f)) return CellError.Num;
                double ng = g - f / df;
                if (ng <= -1) ng = (g - 1) / 2;
                if (Math.Abs(ng - g) < 1e-12) return ng;
                g = ng;
            }
            return CellError.Num;
        });
        S("RATE", 3, 6, a =>
        {
            double n = V.Num(a[0]), pmt = V.Num(a[1]), pv = V.Num(a[2]), fv = a.Length > 3 && a[3] is not Missing ? V.Num(a[3]) : 0, type = a.Length > 4 && a[4] is not Missing ? (V.Num(a[4]) != 0 ? 1 : 0) : 0, g = a.Length > 5 && a[5] is not Missing ? V.Num(a[5]) : 0.1;
            if (n <= 0) return CellError.Num;
            double F(double r) => r == 0 ? pv + pmt * n + fv : pv * Math.Pow(1 + r, n) + pmt * (1 + r * type) * (Math.Pow(1 + r, n) - 1) / r + fv;
            for (int it = 0; it < 100; it++)
            {
                double f = F(g), h = 1e-7, df = (F(g + h) - f) / h;   // ponytail: derivata numerica
                if (df == 0 || double.IsNaN(f)) return CellError.Num;
                double ng = g - f / df;
                if (ng <= -1) ng = (g - 1) / 2;
                if (Math.Abs(ng - g) < 1e-12) return ng;
                g = ng;
            }
            return CellError.Num;
        });
    }
}
