using PowerPresentations.Core;
using PowerPresentations.Core.Rendering;

namespace PowerPresentations.Tests;

/// <summary>Sequenze casuali (ma ripetibili) di comandi su ogni file del corpus: salvataggio, riapertura, validatore Open XML, render di tutte le slide.</summary>
public class FuzzTests
{
    static readonly Dictionary<int, int> Ok = new();
    public static string Stats() { lock (Ok) return string.Join(" ", Ok.OrderBy(k => k.Key).Select(k => k.Key + "=" + k.Value)); }

    [Theory, MemberData(nameof(Env.CorpusFiles), MemberType = typeof(Env))]
    public void RandomCommandSequences_SaveReopenValidate(string name)
    {
        var src = Env.CorpusPath(name); var dst = Path.Combine(Env.Work, "fuzz-" + name);
        foreach (int run in new[] { 1, 2, 3 })
        {
            var rnd = new Random(name.Sum(c => c) * 31 + run); var log = new List<string>();
            try
            {
                using (var d = PptxDocument.Open(src))
                {
                    var undo = new List<byte[]>(); var redo = new List<byte[]>();
                    for (int step = 0; step < 60 && d.Slides.Count > 0; step++)
                    {
                        int s = rnd.Next(d.Slides.Count); var ids = d.ShapeIds(s); int pick() => ids.Count == 0 ? 0 : ids[rnd.Next(ids.Count)];
                        int op = rnd.Next(14); log.Add($"{step}:op{op}@s{s}");
                        if (op is not (12 or 13)) { undo.Add(d.Snapshot()); redo.Clear(); }
                        try
                        {
                            lock (Ok) Ok[op] = Ok.GetValueOrDefault(op) + 1;   // tentativi per tipo di comando
                            switch (op)
                            {
                                case 0: d.AddShape(s, "rect", rnd.Next(0, 600), rnd.Next(0, 300), rnd.Next(20, 200), rnd.Next(20, 150)); break;
                                case 1: d.AddTextBox(s, rnd.Next(0, 600), rnd.Next(0, 300), 150, 40, "casuale " + step); break;
                                case 2: { int id = pick(); if (id != 0) d.SetShapeBox(s, id, rnd.Next(0, 500), rnd.Next(0, 300), rnd.Next(10, 300), rnd.Next(10, 200)); break; }
                                case 3: { var g = ids.OrderBy(_ => rnd.Next()).Take(2).ToList(); if (g.Count == 2) d.GroupShapes(s, g); break; }
                                case 4: { var g = ids.Where(i => d.GroupChildIds(s, i).Count > 0).ToList(); if (g.Count > 0) d.UngroupShape(s, g[rnd.Next(g.Count)]); break; }
                                case 5:
                                    {
                                        var hits = new SlideRenderer(d).Render(s).Hits; var sel = hits.OrderBy(_ => rnd.Next()).Take(3).Select(h => (h.Id, h.Box)).ToList();
                                        var mode = new[] { "left", "center", "right", "top", "middle", "bottom", "hdist", "vdist" }[rnd.Next(8)];
                                        foreach (var (id, b) in ShapeAlign.Apply(sel, mode)) d.SetShapeBox(s, id, b.X, b.Y, b.W, b.H); break;
                                    }
                                case 6: { int id = pick(); if (id != 0) d.PasteShapes(s, d.CopyShapes(s, new[] { id })); break; }
                                case 7: { int id = pick(); if (id != 0) d.DeleteShape(s, id); break; }
                                case 8: { int id = pick(); if (id != 0) d.SetFormat(s, id, bold: rnd.Next(2) == 0, italic: rnd.Next(2) == 0, sizePt: rnd.Next(8, 40), colorHex: "C00000"); break; }
                                case 9: { int id = pick(); if (id != 0) d.ArrangeShape(s, id, (ZMove)rnd.Next(4)); break; }
                                case 10: { int id = pick(); if (id != 0) d.SetShapeText(s, id, "testo " + step); break; }
                                case 11: { int id = pick(); if (id != 0) d.SetAlignment(s, id, new[] { "l", "ctr", "r", "just" }[rnd.Next(4)]); break; }
                                case 12: if (undo.Count > 0) { redo.Add(d.Snapshot()); d.Restore(undo[^1]); undo.RemoveAt(undo.Count - 1); } break;
                                default: if (redo.Count > 0) { undo.Add(d.Snapshot()); d.Restore(redo[^1]); redo.RemoveAt(redo.Count - 1); } break;
                            }
                        }
                        catch (Exception ex) when (ex is NotSupportedException or KeyNotFoundException or ArgumentException or InvalidOperationException) { lock (Ok) Ok[100 + op] = Ok.GetValueOrDefault(100 + op) + 1; if (op is not (12 or 13)) { d.Restore(undo[^1]); undo.RemoveAt(undo.Count - 1); } }   // rifiuto previsto: come l'app, nessuna modifica
                    }
                    d.SaveAs(dst);
                }
                // errori già presenti nell'originale (elencati in COMPAT.md) possono moltiplicarsi copiando un oggetto: contano solo i tipi di errore nuovi
                Assert.Empty(RoundTripTests.Errors(dst).Distinct().Except(RoundTripTests.Errors(src)).ToList());
                File.WriteAllText(Path.Combine(Env.Work, "fuzz-stats.txt"), Stats());
                using var r = PptxDocument.Open(dst); var rr = new SlideRenderer(r);
                for (int i = 0; i < r.Slides.Count; i++) rr.Render(i);
            }
            catch (Exception ex) { throw new Xunit.Sdk.XunitException($"{name} run {run}: {ex.GetType().Name}: {ex.Message}\nsequenza: {string.Join(" ", log)}", ex); }
        }
    }
}
