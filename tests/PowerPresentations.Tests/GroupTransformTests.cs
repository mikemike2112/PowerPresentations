using PowerPresentations.Core;
using PowerPresentations.Core.Rendering;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace PowerPresentations.Tests;

public class GroupTransformTests
{
    // gruppo di group-shapes.pptx: riquadro (400,200,250,150) → centro (525,275); figlio id 2 a (400,200,150,100) senza trasformazioni
    static (double x0, double y0, double x1, double y1) Bounds(PptxDocument d, int id)
    {
        var pts = new SlideRenderer(d).Render(0).Items.OfType<PathItem>().Where(p => p.ShapeId == id).SelectMany(p => p.Segs).Where(s => s.Kind != SegKind.Close).Select(s => (s.X1, s.Y1)).ToList();
        return (pts.Min(p => p.X1), pts.Min(p => p.Y1), pts.Max(p => p.X1), pts.Max(p => p.Y1));
    }

    static PptxDocument Open(Action<A.TransformGroup> edit)
    {
        var d = PptxDocument.Open(Env.CorpusPath("group-shapes.pptx"));
        edit(d.Slides[0].Slide!.Descendants<P.GroupShape>().First().GroupShapeProperties!.TransformGroup!); return d;
    }

    [Fact]
    public void GroupRotation90_RotatesChildAroundGroupCenter()
    {
        using var d = Open(t => t.Rotation = 5400000);
        var b = Bounds(d, 2);   // centro figlio (475,250) → (550,225); 150x100 ruotato di 90° = 100 x 150
        Assert.Equal(500, b.x0, 0.5); Assert.Equal(600, b.x1, 0.5); Assert.Equal(150, b.y0, 0.5); Assert.Equal(300, b.y1, 0.5);
        int g = d.ShapeIds(0).First(i => d.GroupChildIds(0, i).Count > 0);
        Assert.Equal(90, new SlideRenderer(d).Render(0).HitRot[g], 1e-6);   // hit-test del gruppo ruotato
    }

    [Fact]
    public void GroupFlipH_MirrorsChildPosition()
    {
        using var d = Open(t => t.HorizontalFlip = true);
        var b = Bounds(d, 2);   // centro x 475 → 575, stessa larghezza
        Assert.Equal(500, b.x0, 0.5); Assert.Equal(650, b.x1, 0.5); Assert.Equal(200, b.y0, 0.5); Assert.Equal(300, b.y1, 0.5);
    }

    [Fact]
    public void NoGroupTransform_ChildUnchanged()
    {
        using var d = Open(_ => { });
        var b = Bounds(d, 2); Assert.Equal(400, b.x0, 0.5); Assert.Equal(550, b.x1, 0.5); Assert.Equal(200, b.y0, 0.5); Assert.Equal(300, b.y1, 0.5);
    }
}

public class UngroupTransformTests
{
    static RectD VisualBox(PptxDocument d, int id) { var pts = new SlideRenderer(d).Render(0).Items.OfType<PathItem>().Where(p => p.ShapeId == id).SelectMany(p => p.Segs).Where(s => s.Kind != SegKind.Close).ToList(); return new RectD(pts.Min(p => p.X1), pts.Min(p => p.Y1), pts.Max(p => p.X1) - pts.Min(p => p.X1), pts.Max(p => p.Y1) - pts.Min(p => p.Y1)); }

    [Theory]
    [InlineData(5400000, false, false)]
    [InlineData(0, true, false)]
    [InlineData(2700000, true, true)]
    public void Ungroup_TransformedGroup_ChildKeepsVisualPosition(int rot, bool fh, bool fv)
    {
        using var d = PptxDocument.Open(Env.CorpusPath("group-shapes.pptx"));
        var tg = d.Slides[0].Slide!.Descendants<P.GroupShape>().First().GroupShapeProperties!.TransformGroup!;
        if (rot != 0) tg.Rotation = rot; if (fh) tg.HorizontalFlip = true; if (fv) tg.VerticalFlip = true;
        int g = d.ShapeIds(0).First(i => d.GroupChildIds(0, i).Count > 0); var kids = d.GroupChildIds(0, g).ToList();
        var before = kids.ToDictionary(k => k, k => VisualBox(d, k));
        d.UngroupShape(0, g);
        foreach (var k in kids) { var a = VisualBox(d, k); Assert.Equal(before[k].X, a.X, 1); Assert.Equal(before[k].Y, a.Y, 1); Assert.Equal(before[k].W, a.W, 1); Assert.Equal(before[k].H, a.H, 1); }
    }

    [Fact]
    public void Nested_GroupOfGroupAndShape_UngroupKeepsInnerGroup()
    {
        using var d = PptxDocument.Open(Env.CorpusPath("group-shapes.pptx"));
        int inner = d.ShapeIds(0).First(i => d.GroupChildIds(0, i).Count > 0); var kids = d.GroupChildIds(0, inner);
        int s = d.AddShape(0, "rect", 50, 50, 40, 40);
        int outer = d.GroupShapes(0, new[] { inner, s });
        Assert.Equal(kids.Concat(new[] { inner, s }).ToHashSet(), d.GroupChildIds(0, outer));
        Assert.Equal(kids, d.GroupChildIds(0, inner));
        d.UngroupShape(0, outer);
        Assert.Contains(inner, d.ShapeIds(0)); Assert.Equal(kids, d.GroupChildIds(0, inner));
    }
}
