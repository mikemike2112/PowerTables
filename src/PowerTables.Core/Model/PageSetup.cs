using System.Text;
using System.Globalization;
using System.Xml.Linq;

namespace PowerTables.Core;

/// <summary>Margini in pollici (come nel file).</summary>
public readonly record struct Margins(double Left, double Right, double Top, double Bottom, double Header, double Footer)
{
    public static readonly Margins Normal = new(0.7, 0.7, 0.75, 0.75, 0.3, 0.3), Wide = new(1, 1, 1, 1, 0.5, 0.5), Narrow = new(0.25, 0.25, 0.75, 0.75, 0.3, 0.3);
}

public sealed partial class Workbook
{
    /// <summary>Formati carta supportati: (codice OOXML, nome, larghezza mm, altezza mm in verticale).</summary>
    public static readonly (int Code, string Name, double W, double H)[] PaperSizes =
    [
        (9, "A4", 210, 297), (8, "A3", 297, 420), (11, "A5", 148, 210), (1, "Lettera", 215.9, 279.4), (5, "Legale", 215.9, 355.6),
    ];

    public Margins GetMargins(Sheet s)
    {
        var m = s.PageMargins;
        double A(string n, double d) => m != null && double.TryParse((string?)m.Attribute(n), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : d;
        return new(A("left", 0.7), A("right", 0.7), A("top", 0.75), A("bottom", 0.75), A("header", 0.3), A("footer", 0.3));
    }

    public bool IsLandscape(Sheet s) => (string?)s.PageSetup?.Attribute("orientation") == "landscape";

    public int PaperSize(Sheet s) => (int?)s.PageSetup?.Attribute("paperSize") ?? 9;

    public bool PrintGridLines(Sheet s) => (bool?)s.PrintOptions?.Attribute("gridLines") ?? false;

    public void SetMargins(Sheet s, Margins m)
    {
        if (m.Left < 0 || m.Right < 0 || m.Top < 0 || m.Bottom < 0 || m.Header < 0 || m.Footer < 0 || m.Left + m.Right >= 20 || m.Top + m.Bottom >= 20) throw new ArgumentException("Margini non validi.");
        string F(double d) => d.ToString("R", CultureInfo.InvariantCulture);
        ChangeSections(s, "Margini", () => s.PageMargins = new XElement(MainX + "pageMargins", new XAttribute("left", F(m.Left)), new XAttribute("right", F(m.Right)), new XAttribute("top", F(m.Top)), new XAttribute("bottom", F(m.Bottom)), new XAttribute("header", F(m.Header)), new XAttribute("footer", F(m.Footer))));
    }

    public void SetOrientation(Sheet s, bool landscape) =>
        ChangeSections(s, "Orientamento", () => (s.PageSetup ??= new XElement(MainX + "pageSetup")).SetAttributeValue("orientation", landscape ? "landscape" : "portrait"));

    public void SetPaperSize(Sheet s, int code)
    {
        if (!PaperSizes.Any(p => p.Code == code)) throw new ArgumentException("Formato carta non supportato.");
        ChangeSections(s, "Dimensioni", () => (s.PageSetup ??= new XElement(MainX + "pageSetup")).SetAttributeValue("paperSize", code));
    }

    public void SetPrintGridLines(Sheet s, bool on) =>
        ChangeSections(s, "Griglia: stampa", () =>
        {
            s.PrintOptions ??= new XElement(MainX + "printOptions");
            s.PrintOptions.SetAttributeValue("gridLines", on ? 1 : null);
            if (!s.PrintOptions.HasAttributes) s.PrintOptions = null;
        });

    // ---- scala, adatta a pagine, intestazione e piè di pagina ----
    /// <summary>Scala di stampa in percentuale (10-400); 100 se non impostata.</summary>
    public int PrintScale(Sheet s) => (int?)s.PageSetup?.Attribute("scale") ?? 100;
    /// <summary>Adatta a pagine: (larghezza, altezza) in pagine, 0 = automatico; null se l'opzione è spenta.</summary>
    public (int W, int H)? FitPages(Sheet s) => s.FitToPage ? ((int?)s.PageSetup?.Attribute("fitToWidth") ?? 1, (int?)s.PageSetup?.Attribute("fitToHeight") ?? 1) : null;

    public void SetPrintScale(Sheet s, int percent)
    {
        if (percent < 10 || percent > 400) throw new ArgumentException("La scala deve essere fra 10% e 400%.");
        ChangeSections(s, "Scala", () => { (s.PageSetup ??= new XElement(MainX + "pageSetup")).SetAttributeValue("scale", percent == 100 ? null : percent); s.FitToPage = false; });
    }

    /// <summary>Adatta la stampa a width x height pagine (0 = automatico, almeno uno dei due positivo).</summary>
    public void SetFitToPages(Sheet s, int width, int height)
    {
        if (width < 0 || height < 0 || width > 32767 || height > 32767 || (width == 0 && height == 0)) throw new ArgumentException("Numero di pagine non valido.");
        ChangeSections(s, "Adatta a pagine", () =>
        {
            var ps = s.PageSetup ??= new XElement(MainX + "pageSetup");
            ps.SetAttributeValue("fitToWidth", width == 1 ? null : width); ps.SetAttributeValue("fitToHeight", height == 1 ? null : height);
            s.FitToPage = true;
        });
    }

    public void ClearFitToPages(Sheet s) => ChangeSections(s, "Adatta a pagine", () => s.FitToPage = false);

    /// <summary>Testo di intestazione/piè di pagina nel formato di Excel (&amp;L sinistra, &amp;C centro, &amp;R destra, &amp;P pagina, &amp;N pagine, &amp;D data, &amp;A foglio, &amp;F file); "" se assente.</summary>
    public (string Header, string Footer) GetHeaderFooter(Sheet s) => (s.HeaderFooter?.Element(MainX + "oddHeader")?.Value ?? "", s.HeaderFooter?.Element(MainX + "oddFooter")?.Value ?? "");

    public void SetHeaderFooter(Sheet s, string header, string footer)
    {
        if (header.Length > 255 || footer.Length > 255) throw new ArgumentException("Intestazione e piè di pagina possono avere al massimo 255 caratteri.");
        ChangeSections(s, "Intestazione e piè di pagina", () =>
        {
            var hf = s.HeaderFooter ??= new XElement(MainX + "headerFooter");
            hf.Element(MainX + "oddHeader")?.Remove(); hf.Element(MainX + "oddFooter")?.Remove();
            var els = new List<XElement>(); if (header.Length > 0) els.Add(new XElement(MainX + "oddHeader", header)); if (footer.Length > 0) els.Add(new XElement(MainX + "oddFooter", footer));
            hf.AddFirst(els);   // ordine dello schema: oddHeader, oddFooter, poi gli eventuali elementi di pagine pari/prima
            if (header.Length == 0 && footer.Length == 0 && !hf.HasElements && !hf.HasAttributes) s.HeaderFooter = null;
        });
    }

    /// <summary>Divide un testo di intestazione in (sinistra, centro, destra) togliendo i codici di formato; sostituisce &amp;P &amp;N &amp;D &amp;T &amp;F &amp;A.</summary>
    public static (string L, string C, string R) SplitHeaderFooter(string code, Func<char, string> field)
    {
        var parts = new StringBuilder[3] { new(), new(), new() }; int cur = 1;
        for (int i = 0; i < code.Length; i++)
        {
            char ch = code[i];
            if (ch != '&' || i + 1 >= code.Length) { parts[cur].Append(ch); continue; }
            char n = code[++i];
            switch (n)
            {
                case 'L': cur = 0; break; case 'C': cur = 1; break; case 'R': cur = 2; break;
                case '&': parts[cur].Append('&'); break;
                case 'P' or 'N' or 'D' or 'T' or 'F' or 'A': parts[cur].Append(field(n)); break;
                case '"': { int e = code.IndexOf('"', i + 1); i = e < 0 ? code.Length : e; break; }
                case 'K': i += Math.Min(6, code.Length - i - 1); break;
                default: if (char.IsAsciiDigit(n)) { while (i + 1 < code.Length && char.IsAsciiDigit(code[i + 1])) i++; } break;   // &B &I &U &S &nn: formato ignorato
            }
        }
        return (parts[0].ToString(), parts[1].ToString(), parts[2].ToString());
    }

    /// <summary>Inserisce (o toglie, se già presente) un'interruzione manuale dopo la riga/colonna <paramref name="id"/>.</summary>
    public void TogglePageBreak(Sheet s, bool rowBreak, int id, bool? on = null)
    {
        if (id < 1 || id >= (rowBreak ? Addr.MaxRow : Addr.MaxCol)) throw new ArgumentException("Posizione dell'interruzione non valida.");
        var set = rowBreak ? s.RowBreaks : s.ColBreaks; bool had = set.Contains(id), want = on ?? !had;
        if (had == want) return;
        Do(want ? "Inserisci interruzione di pagina" : "Rimuovi interruzione di pagina", () =>
        {
            void Set(bool v) { if (v) set.Add(id); else set.Remove(id); s.LayoutDirty = true; }
            Set(want); AddUndo(() => Set(had), () => Set(want));
        });
    }

    public void ClearPageBreaks(Sheet s)
    {
        if (s.RowBreaks.Count == 0 && s.ColBreaks.Count == 0) return;
        var rb = s.RowBreaks.ToList(); var cb = s.ColBreaks.ToList();
        Do("Rimuovi interruzioni di pagina", () =>
        {
            void Set(bool clear) { s.RowBreaks.Clear(); s.ColBreaks.Clear(); if (!clear) { foreach (var x in rb) s.RowBreaks.Add(x); foreach (var x in cb) s.ColBreaks.Add(x); } s.LayoutDirty = true; }
            Set(true); AddUndo(() => Set(false), () => Set(true));
        });
    }

    // ---- intestazioni diverse per prima pagina e pagine pari/dispari ----
    public enum HfKind { Odd, Even, First }

    static readonly (string H, string F)[] HfNames = [("oddHeader", "oddFooter"), ("evenHeader", "evenFooter"), ("firstHeader", "firstFooter")];

    /// <summary>(prima pagina diversa, pari/dispari diverse).</summary>
    public (bool DiffFirst, bool DiffOddEven) HeaderFooterModes(Sheet s) =>
        (s.HeaderFooter?.Attribute("differentFirst") is { } a && (a.Value is "1" or "true"), s.HeaderFooter?.Attribute("differentOddEven") is { } b && (b.Value is "1" or "true"));

    public (string Header, string Footer) GetHeaderFooter(Sheet s, HfKind kind)
    {
        var (h, f) = HfNames[(int)kind];
        return (s.HeaderFooter?.Element(MainX + h)?.Value ?? "", s.HeaderFooter?.Element(MainX + f)?.Value ?? "");
    }

    /// <summary>Imposta tutte le varianti (Odd = predefinita e dispari, Even = pari, First = prima pagina) e i due interruttori; le varianti non attive restano scritte ma Excel le ignora.</summary>
    public void SetHeaderFooterAll(Sheet s, bool diffFirst, bool diffOddEven, (string H, string F) odd, (string H, string F) even, (string H, string F) first)
    {
        foreach (var t in new[] { odd, even, first }) if (t.H.Length > 255 || t.F.Length > 255) throw new ArgumentException("Intestazione e piè di pagina possono avere al massimo 255 caratteri.");
        ChangeSections(s, "Intestazione e piè di pagina", () =>
        {
            var hf = s.HeaderFooter ??= new XElement(MainX + "headerFooter");
            foreach (var (h, f) in HfNames) { hf.Element(MainX + h)?.Remove(); hf.Element(MainX + f)?.Remove(); }
            var els = new List<XElement>();
            var vals = new[] { odd, even, first };
            for (int k = 0; k < 3; k++)
            {
                if (vals[k].H.Length > 0) els.Add(new XElement(MainX + HfNames[k].H, vals[k].H));
                if (vals[k].F.Length > 0) els.Add(new XElement(MainX + HfNames[k].F, vals[k].F));
            }
            hf.AddFirst(els);   // ordine dello schema: odd, even, first (intestazione poi piè)
            hf.SetAttributeValue("differentOddEven", diffOddEven ? 1 : null); hf.SetAttributeValue("differentFirst", diffFirst ? 1 : null);
            if (!hf.HasElements && !hf.HasAttributes) s.HeaderFooter = null;
        });
    }

    /// <summary>Testo di intestazione e piè da usare nella pagina <paramref name="page"/> (1 = prima), secondo gli interruttori del foglio.</summary>
    public (string Header, string Footer) HeaderFooterForPage(Sheet s, int page)
    {
        var (first, oe) = HeaderFooterModes(s);
        if (first && page == 1) return GetHeaderFooter(s, HfKind.First);
        return GetHeaderFooter(s, oe && page % 2 == 0 ? HfKind.Even : HfKind.Odd);
    }
}
