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

public class GroupChildTests
{
    static (PptxDocument d, int g) Open() { var d = PptxDocument.Open(Env.CorpusPath("group-shapes.pptx")); return (d, d.ShapeIds(0).First(i => d.GroupChildIds(0, i).Count > 0)); }

    [Fact]
    public void ChildAt_FindsChildUnderPoint_AlsoInRotatedGroup()
    {
        var (d, g) = Open(); using var _ = d;
        var dl = new SlideRenderer(d).Render(0);
        Assert.Equal(2, dl.ChildAt(g, 410, 210).Id);                 // g1 occupa (400,200,150,100)
        Assert.Equal(3, dl.ChildAt(g, 600, 330).Id);                 // g2 in basso a destra
        Assert.Equal(0, dl.ChildAt(g, 100, 100).Id); Assert.Equal(0, dl.ChildAt(g + 99, 410, 210).Id);
        d.Slides[0].Slide!.Descendants<P.GroupShape>().First().GroupShapeProperties!.TransformGroup!.Rotation = 5400000;   // g1 ora ha centro (550,225), 100x150 a video
        dl = new SlideRenderer(d).Render(0);
        Assert.Equal(2, dl.ChildAt(g, 550, 160).Id);                 // sopra il vecchio riquadro: dentro solo se la rotazione è applicata
        Assert.Equal(0, dl.ChildAt(g, 410, 210).Id);
    }

    [Fact]
    public void MoveChild_InGroup_ShiftsOnlyThatChild()
    {
        var (d, g) = Open(); using var _ = d;
        var b = new SlideRenderer(d).Render(0).ChildHits.First(c => c.Id == 2).Box;
        d.SetShapeBox(0, 2, b.X + 20, b.Y + 10, b.W, b.H);
        var dl = new SlideRenderer(d).Render(0); var n = dl.ChildHits.First(c => c.Id == 2).Box;
        Assert.Equal(b.X + 20, n.X, 0.5); Assert.Equal(b.Y + 10, n.Y, 0.5); Assert.Equal(b.W, n.W, 0.5);
        var other = dl.ChildHits.First(c => c.Id == 3).Box; Assert.Equal(500, other.X, 0.5); Assert.Equal(250, other.Y, 0.5);   // l'altro figlio non si è mosso
    }

    [Theory]
    [InlineData(1800000, false, false, 1.0, 1.0)]
    [InlineData(5400000, true, false, 1.0, 1.0)]
    [InlineData(2700000, false, true, 1.6, 0.7)]
    [InlineData(0, true, true, 0.8, 1.4)]
    public void MoveAndResizeChild_InTransformedGroup_LandsWhereAsked(int rot, bool fh, bool fv, double kx, double ky)
    {
        var (d, g) = Open(); using var _ = d;
        var tg = d.Slides[0].Slide!.Descendants<P.GroupShape>().First().GroupShapeProperties!.TransformGroup!;
        double cx = tg.Offset!.X!.Value + tg.Extents!.Cx!.Value / 2.0, cy = tg.Offset.Y!.Value + tg.Extents.Cy!.Value / 2.0; long w = (long)(tg.Extents.Cx.Value * kx), h = (long)(tg.Extents.Cy.Value * ky);
        tg.Extents.Cx = w; tg.Extents.Cy = h; tg.Offset.X = (long)(cx - w / 2.0); tg.Offset.Y = (long)(cy - h / 2.0);
        if (rot != 0) tg.Rotation = rot; if (fh) tg.HorizontalFlip = true; if (fv) tg.VerticalFlip = true;
        var b = new SlideRenderer(d).Render(0).ChildHits.First(c => c.Id == 2).Box;
        d.SetShapeBox(0, 2, b.X + 17, b.Y - 9, b.W, b.H);   // solo spostamento: il riquadro a video si sposta esattamente di (17,-9)
        var n = new SlideRenderer(d).Render(0).ChildHits.First(c => c.Id == 2).Box;
        Assert.Equal(b.X + 17, n.X, 0.5); Assert.Equal(b.Y - 9, n.Y, 0.5); Assert.Equal(b.W, n.W, 0.5); Assert.Equal(b.H, n.H, 0.5);
        d.SetShapeBox(0, 2, n.X - 5, n.Y + 5, n.W + 20, n.H + 10);   // ridimensionamento
        var r = new SlideRenderer(d).Render(0).ChildHits.First(c => c.Id == 2).Box;
        Assert.Equal(n.X - 5, r.X, 0.5); Assert.Equal(n.Y + 5, r.Y, 0.5); Assert.Equal(n.W + 20, r.W, 0.5); Assert.Equal(n.H + 10, r.H, 0.5);
    }

    [Fact]
    public void DeleteChildren_EmptyGroupDisappears_FileValid()
    {
        var src = Env.CorpusPath("group-shapes.pptx"); var dst = Path.Combine(Env.Work, "group-delchild.pptx");
        using (var d = PptxDocument.Open(src))
        {
            int g = d.ShapeIds(0).First(i => d.GroupChildIds(0, i).Count > 0);
            d.DeleteShape(0, 2); Assert.Contains(g, d.ShapeIds(0)); Assert.Single(d.GroupChildIds(0, g));
            d.DeleteShape(0, 3); Assert.DoesNotContain(g, d.ShapeIds(0));
            d.SaveAs(dst);
        }
        Assert.Empty(RoundTripTests.NewErrors(src, dst));
    }
}

public class PresetShapeTests
{
    [Theory]
    [InlineData("heart")] [InlineData("lightningBolt")] [InlineData("wedgeRectCallout")] [InlineData("flowChartDecision")] [InlineData("flowChartTerminator")]
    [InlineData("flowChartInputOutput")] [InlineData("donut")] [InlineData("can")] [InlineData("cloud")] [InlineData("wedgeEllipseCallout")] [InlineData("flowChartPreparation")] [InlineData("flowChartConnector")] [InlineData("flowChartMerge")] [InlineData("flowChartExtract")]
    public void NewPresets_AreNotRectangles_StayInsideBox_AndFileIsValid(string prst)
    {
        var src = Env.CorpusPath("title-slide.pptx"); var dst = Path.Combine(Env.Work, "preset-" + prst + ".pptx");
        using (var d = PptxDocument.Open(src))
        {
            int id = d.AddShape(0, prst, 100, 100, 200, 120);
            var pts = new SlideRenderer(d).Render(0).Items.OfType<PathItem>().Where(p => p.ShapeId == id).SelectMany(p => p.Segs).Where(s => s.Kind != SegKind.Close).ToList();
            Assert.False(pts.Count == 4 && pts.All(s => (Math.Abs(s.X1 - 100) < 0.5 || Math.Abs(s.X1 - 300) < 0.5) && (Math.Abs(s.Y1 - 100) < 0.5 || Math.Abs(s.Y1 - 220) < 0.5)), prst + " disegnata come rettangolo");
            double tol = prst is "wedgeRectCallout" or "wedgeEllipseCallout" or "cloud" ? 60 : 1;   // la coda del fumetto esce dal riquadro
            if (prst != "heart") Assert.All(pts, s => { Assert.InRange(s.X1, 100 - tol, 300 + tol); Assert.InRange(s.Y1, 100 - tol, 220 + tol); });   // il cuore ha punti di controllo oltre il riquadro (la curva no)
            d.SaveAs(dst);
        }
        Assert.Empty(RoundTripTests.NewErrors(src, dst));
    }

    [Fact]
    public void WedgeCallout_TailPointsTowardsTip()
    {
        using var d = PptxDocument.Open(Env.CorpusPath("title-slide.pptx"));
        int id = d.AddShape(0, "wedgeRectCallout", 100, 100, 200, 120);   // adj predefiniti: punta in basso a sinistra (x=-20,8% , y=+62,5%)
        var pts = new SlideRenderer(d).Render(0).Items.OfType<PathItem>().Where(p => p.ShapeId == id).SelectMany(p => p.Segs).Where(s => s.Kind != SegKind.Close).ToList();
        Assert.Contains(pts, s => Math.Abs(s.X1 - (200 - 0.20833 * 200)) < 0.5 && Math.Abs(s.Y1 - (160 + 0.625 * 120)) < 0.5);
    }

    [Fact]
    public void Cloud_OutlineCloses_Can_HasLighterLid()
    {
        using var d = PptxDocument.Open(Env.CorpusPath("title-slide.pptx"));
        int cl = d.AddShape(0, "cloud", 100, 100, 432, 432), cn = d.AddShape(0, "can", 100, 100, 200, 120);
        var dl = new SlideRenderer(d).Render(0);
        var segs = dl.Items.OfType<PathItem>().First(p => p.ShapeId == cl).Segs.Where(s => s.Kind != SegKind.Close).ToList();
        Assert.True(Math.Abs(segs[0].X1 - segs[^1].X3) < 4 && Math.Abs(segs[0].Y1 - segs[^1].Y3) < 4, "il contorno della nuvola deve chiudersi");   // 1% del lato (spazio 43200)
        var can = dl.Items.OfType<PathItem>().Where(p => p.ShapeId == cn).ToList();
        Assert.Equal(2, can.Count); var body = (SolidFill)can[0].Fill!; var lid = (SolidFill)can[1].Fill!;
        Assert.True(lid.Color.R > body.Color.R && lid.Color.G > body.Color.G && lid.Color.B > body.Color.B);   // coperchio schiarito
    }
}
