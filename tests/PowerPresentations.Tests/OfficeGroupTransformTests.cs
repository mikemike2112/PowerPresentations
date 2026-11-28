using System.Text.Json;
using PowerPresentations.Core;
using PowerPresentations.Core.Rendering;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace PowerPresentations.Tests;

/// <summary>Gruppi ruotati/ribaltati/con scala non uniforme: posizione e rotazione dei figli secondo PowerPoint (GroupItems) contro il nostro render.</summary>
[Collection("Desktop"), Trait("Category", "OfficeCom")]
public class OfficeGroupTransformTests
{
    // (nome, rotazione 60000esimi, flipH, flipV, scala x, scala y): scala = ext/chExt
    public static IEnumerable<object[]> Cases() => new[]
    {
        new object[] { "rot30", 1800000, false, false, 1.0, 1.0 }, new object[] { "rot90", 5400000, false, false, 1.0, 1.0 }, new object[] { "flipH", 0, true, false, 1.0, 1.0 },
        new object[] { "flipV-rot45", 2700000, false, true, 1.0, 1.0 }, new object[] { "scale", 0, false, false, 1.6, 0.7 }, new object[] { "scale-rot90", 5400000, false, false, 1.6, 0.7 },
        new object[] { "scale-flip-rot30", 1800000, true, false, 0.8, 1.4 },
    };

    [Theory, MemberData(nameof(Cases))]
    public void GroupChildren_MatchOfficePositions(string name, int rot, bool fh, bool fv, double kx, double ky)
    {
        var dir = Directory.CreateDirectory(Path.Combine(Env.Work, "office-grp")).FullName; var f = Path.Combine(dir, name + ".pptx");
        using (var d = PptxDocument.Open(Env.CorpusPath("group-shapes.pptx")))
        {
            var tg = d.Slides[0].Slide!.Descendants<P.GroupShape>().First().GroupShapeProperties!.TransformGroup!;
            // la scala si applica cambiando l'estensione del gruppo attorno al suo centro (offset spostato di conseguenza)
            double cx = tg.Offset!.X!.Value + tg.Extents!.Cx!.Value / 2.0, cy = tg.Offset.Y!.Value + tg.Extents.Cy!.Value / 2.0;
            long w = (long)(tg.Extents.Cx.Value * kx), h = (long)(tg.Extents.Cy.Value * ky);
            tg.Extents.Cx = w; tg.Extents.Cy = h; tg.Offset.X = (long)(cx - w / 2.0); tg.Offset.Y = (long)(cy - h / 2.0);
            if (rot != 0) tg.Rotation = rot; if (fh) tg.HorizontalFlip = true; if (fv) tg.VerticalFlip = true;
            d.SaveAs(f);
        }
        var r = ComRunner.Inspect(new[] { f })[Path.GetFullPath(f)]; Assert.True(ComRunner.Ok(r), ComRunner.Error(r));
        var grp = ComRunner.Slide(r, 0).GetProperty("shapes").EnumerateArray().First(s => s.TryGetProperty("items", out _));
        using var ours = PptxDocument.Open(f); var dl = new SlideRenderer(ours).Render(0);
        foreach (var it in grp.GetProperty("items").EnumerateArray())
        {
            var nm = it.GetProperty("name").GetString()!; int id = (int)ours.Slides[0].Slide!.Descendants<P.NonVisualDrawingProperties>().First(n => n.Name?.Value == nm).Id!.Value;
            var pts = dl.Items.OfType<PathItem>().Where(p => p.ShapeId == id).SelectMany(p => p.Segs).Where(s => s.Kind != SegKind.Close).SelectMany(s => s.Kind == SegKind.Cubic ? new[] { (s.X1, s.Y1), (s.X2, s.Y2), (s.X3, s.Y3) } : new[] { (s.X1, s.Y1) }).ToList();   // anche punti di controllo e finali delle curve: l'insieme di un'ellisse è simmetrico rispetto al centro (il solo primo punto no, e ruotata di 30° sfalsa il centro)
            double ox = (pts.Min(p => p.Item1) + pts.Max(p => p.Item1)) / 2, oy = (pts.Min(p => p.Item2) + pts.Max(p => p.Item2)) / 2;   // centro del riquadro visivo = centro della forma (rettangolo, ellisse)
            double px = it.GetProperty("l").GetDouble() + it.GetProperty("w").GetDouble() / 2, py = it.GetProperty("t").GetDouble() + it.GetProperty("h").GetDouble() / 2;
            Assert.True(Math.Abs(ox - px) < 1.5 && Math.Abs(oy - py) < 1.5, $"{name}/{nm}: atteso (Office) centro ({px:F1},{py:F1}) rot {it.GetProperty("rot").GetDouble()} fh {it.GetProperty("fh").GetInt32()} fv {it.GetProperty("fv").GetInt32()} — ottenuto (nostro) ({ox:F1},{oy:F1})");
        }
    }
}
