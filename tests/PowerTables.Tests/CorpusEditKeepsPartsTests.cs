using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using PowerTables.Core.IO;

namespace PowerTables.Tests;

/// <summary>Apre ogni file del corpus Excel, modifica tre celle del primo foglio, salva e verifica che ogni parte non toccata sia identica (XML normalizzato)
/// e che nel foglio modificato restino identici tutti gli elementi tranne la riga nuova e la dimensione. Nessun Excel: solo confronto dei package.</summary>
public class CorpusEditKeepsPartsTests
{
    public static IEnumerable<object[]> Files() => Directory.GetFiles(TestUtil.Corpus("office-made"), "*.xlsx").Select(f => new object[] { Path.GetFileName(f) }).OrderBy(x => (string)x[0]);

    static string C14N(XNode n)
    {
        var sb = new System.Text.StringBuilder();
        void W(XNode x)
        {
            switch (x)
            {
                case XElement e:
                    sb.Append('<').Append(e.Name);
                    foreach (var a in e.Attributes().OrderBy(a => a.Name.ToString(), StringComparer.Ordinal)) if (!a.IsNamespaceDeclaration) sb.Append(' ').Append(a.Name).Append("=\"").Append(a.Value).Append('"');
                    sb.Append('>'); foreach (var c in e.Nodes()) W(c); sb.Append("</").Append(e.Name).Append('>'); break;
                case XText t: sb.Append(t.Value); break;
            }
        }
        W(n);
        return sb.ToString();
    }

    static XDocument Load(ZipArchiveEntry e) { using var s = e.Open(); return XDocument.Load(XmlReader.Create(s, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }), LoadOptions.PreserveWhitespace); }

    [Theory, MemberData(nameof(Files))]
    public void EditThreeCells_LeavesEveryOtherPartUntouched(string f)
    {
        string orig = TestUtil.Corpus("office-made", f), tmp = Path.Combine(Path.GetTempPath(), "pt-edit-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            var wb = XlsxReader.Open(orig); RtFixture.ApplyEdit(wb); XlsxWriter.Save(wb, tmp);
            var bad = new List<string>();
            using var a = ZipFile.OpenRead(orig); using var b = ZipFile.OpenRead(tmp);
            var an = a.Entries.Select(e => e.FullName).ToHashSet(); var bn = b.Entries.Select(e => e.FullName).ToHashSet();
            foreach (var n in an.Except(bn)) if (n != "xl/calcChain.xml") bad.Add("parte persa: " + n);
            foreach (var n in bn.Except(an)) bad.Add("parte nuova: " + n);
            var changedSheets = new List<string>();
            foreach (var e in a.Entries)
            {
                if (!bn.Contains(e.FullName) || e.FullName == "[Content_Types].xml" || e.FullName.EndsWith(".rels")) continue;
                var o = b.GetEntry(e.FullName)!;
                bool xml = e.FullName.EndsWith(".xml") || e.FullName.EndsWith(".vml");
                bool same;
                if (xml) { try { same = C14N(Load(e).Root!) == C14N(Load(o).Root!); } catch (XmlException) { same = false; } }
                else { using var s1 = e.Open(); using var s2 = o.Open(); using var m1 = new MemoryStream(); using var m2 = new MemoryStream(); s1.CopyTo(m1); s2.CopyTo(m2); same = m1.ToArray().AsSpan().SequenceEqual(m2.ToArray()); }
                if (same) continue;
                if (e.FullName.StartsWith("xl/worksheets/sheet")) changedSheets.Add(e.FullName); else bad.Add("parte cambiata: " + e.FullName);
            }
            if (changedSheets.Count != 1) bad.Add("fogli cambiati: " + changedSheets.Count + " " + string.Join(",", changedSheets));
            foreach (var sn in changedSheets)
            {
                var da = Load(a.GetEntry(sn)!).Root!; var db = Load(b.GetEntry(sn)!).Root!;
                var ea = da.Elements().Where(x => x.Name.LocalName is not ("sheetData" or "dimension")).Select(C14N).ToList();
                var eb = db.Elements().Where(x => x.Name.LocalName is not ("sheetData" or "dimension")).Select(C14N).ToList();
                if (!ea.SequenceEqual(eb)) bad.Add($"{sn}: elementi del foglio diversi (fuori da dati e dimensione): " + string.Join(" | ", ea.Except(eb).Concat(eb.Except(ea)).Select(x => x[..Math.Min(80, x.Length)])));
                var ra = da.Descendants().Where(x => x.Name.LocalName == "row").ToDictionary(x => (string)x.Attribute("r")!, C14N);
                var rb = db.Descendants().Where(x => x.Name.LocalName == "row").ToDictionary(x => (string)x.Attribute("r")!, C14N);
                foreach (var kv in ra)
                    if ((!rb.TryGetValue(kv.Key, out var y) || y != kv.Value) && !System.Text.RegularExpressions.Regex.IsMatch(kv.Value, @"(TODAY|NOW|RAND|RANDBETWEEN|OFFSET|INDIRECT)\(")) bad.Add($"{sn}: riga {kv.Key} diversa");   // le righe con formule volatili si ricalcolano: ok
                if (rb.Count - ra.Count != 1) bad.Add($"{sn}: righe nuove {rb.Count - ra.Count} (attesa 1)");
            }
            Assert.True(bad.Count == 0, f + ":\n" + string.Join("\n", bad));
        }
        finally { try { File.Delete(tmp); } catch { } }
    }
}
