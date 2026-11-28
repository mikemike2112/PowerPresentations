namespace PowerPresentations.Core;

/// <summary>A capo e paginazione delle note per PDF e stampa (la misura del testo la dà il chiamante).</summary>
public static class NoteLayout
{
    /// <summary>Spezza il testo in righe larghe al massimo `width` (a capo sulle parole; \n e \v iniziano una riga nuova). Una parola più larga della riga si spezza a caratteri.</summary>
    public static List<string> Wrap(string text, double width, Func<string, double> measure)
    {
        var lines = new List<string>();
        foreach (var para in text.Replace("\r\n", "\n").Replace('\r', '\n').Replace('\v', '\n').Split('\n'))
        {
            var cur = "";
            foreach (var word in para.Split(' '))
            {
                if (measure(word) > width)
                {
                    if (cur.Length > 0) { lines.Add(cur); cur = ""; }
                    foreach (var ch in word) { if (cur.Length > 0 && measure(cur + ch) > width) { lines.Add(cur); cur = ""; } cur += ch; }
                    continue;
                }
                var t = cur.Length == 0 ? word : cur + " " + word;
                if (cur.Length > 0 && measure(t) > width) { lines.Add(cur); cur = word; } else cur = t;
            }
            lines.Add(cur);
        }
        return lines;
    }

    /// <summary>Divide le righe in pagine: la prima ne contiene `first`, le successive `next` (almeno 1 ciascuna).</summary>
    public static List<List<string>> Paginate(IReadOnlyList<string> lines, int first, int next)
    {
        var pages = new List<List<string>>(); int i = 0, cap = Math.Max(1, first);
        do { pages.Add(lines.Skip(i).Take(cap).ToList()); i += cap; cap = Math.Max(1, next); } while (i < lines.Count);
        return pages;
    }
}
