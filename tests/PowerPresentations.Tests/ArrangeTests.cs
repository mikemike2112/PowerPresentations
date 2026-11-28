using PowerPresentations.Core;
using PowerPresentations.Core.Rendering;

namespace PowerPresentations.Tests;

public class ArrangeTests
{
    static RectD Box(PptxDocument d, int id) => new SlideRenderer(d).Render(0).Hits.First(h => h.Id == id).Box;

    [Fact]
    public void ZOrder_FrontBackForwardBackward()
    {
        using var d = PptxDocument.Open(Env.CorpusPath("title-slide.pptx"));
        int a = d.AddShape(0, "rect", 10, 10, 50, 50), b = d.AddShape(0, "rect", 20, 20, 50, 50), c = d.AddShape(0, "rect", 30, 30, 50, 50);
        List<int> Order() => d.ShapeIds(0).Where(i => i == a || i == b || i == c).ToList();
        Assert.False(d.ArrangeShape(0, c, ZMove.Front)); Assert.True(d.ArrangeShape(0, a, ZMove.Front)); Assert.Equal(new[] { b, c, a }, Order());
        Assert.True(d.ArrangeShape(0, a, ZMove.Backward)); Assert.Equal(new[] { b, a, c }, Order());
        Assert.True(d.ArrangeShape(0, c, ZMove.Back)); Assert.Equal(c, Order()[0]); Assert.False(d.ArrangeShape(0, c, ZMove.Backward));
        while (Order()[2] != c) Assert.True(d.ArrangeShape(0, c, ZMove.Forward));   // supera anche i segnaposto, come in PowerPoint
        Assert.Throws<KeyNotFoundException>(() => d.ArrangeShape(0, 9999, ZMove.Front));
    }

    [Fact]
    public void Group_ThenUngroup_KeepsPositions_FileValid()
    {
        var src = Env.CorpusPath("title-slide.pptx"); var dst = Path.Combine(Env.Work, "arrange-group.pptx");
        using (var d = PptxDocument.Open(src))
        {
            int a = d.AddShape(0, "rect", 100, 100, 50, 40), b = d.AddShape(0, "ellipse", 300, 200, 60, 80);
            var (ba, bb) = (Box(d, a), Box(d, b));
            int g = d.GroupShapes(0, new[] { a, b });
            var gb = Box(d, g); Assert.Equal(100, gb.X, 1); Assert.Equal(100, gb.Y, 1); Assert.Equal(260, gb.W, 1); Assert.Equal(180, gb.H, 1);
            Assert.Equal(new HashSet<int> { a, b }, d.GroupChildIds(0, g));
            d.SaveAs(dst); using (var r = PptxDocument.Open(dst)) Assert.Equal(g, r.ShapeIds(0).Single(i => r.GroupChildIds(0, i).Count == 2));
            Assert.Equal(new HashSet<int> { a, b }, d.UngroupShape(0, g).ToHashSet());
            Assert.Equal(ba.X, Box(d, a).X, 1); Assert.Equal(bb.Y, Box(d, b).Y, 1); Assert.Equal(bb.W, Box(d, b).W, 1);
            Assert.Throws<KeyNotFoundException>(() => d.UngroupShape(0, g));
            Assert.Throws<NotSupportedException>(() => d.GroupShapes(0, new[] { a }));
            d.SaveAs(dst);
        }
        Assert.Empty(RoundTripTests.NewErrors(src, dst));
    }

    [Fact]
    public void Ungroup_ScaledGroup_AppliesScaleToChildren()
    {
        RectD Kid(bool scale)
        {
            using var d = PptxDocument.Open(Env.CorpusPath("group-shapes.pptx"));
            int g = d.ShapeIds(0).First(i => d.GroupChildIds(0, i).Count > 0); var kid = d.GroupChildIds(0, g).First(); var gb = Box(d, g);
            if (scale) d.SetShapeBox(0, g, gb.X, gb.Y, gb.W * 2, gb.H);   // gruppo allargato: i figli seguono la scala
            d.UngroupShape(0, g); return Box(d, kid);
        }
        var (one, two) = (Kid(false), Kid(true));
        Assert.Equal(one.W * 2, two.W, 1); Assert.Equal(one.H, two.H, 1);
    }
}

public class ShapeAlignTests
{
    static readonly (int, RectD)[] S = { (1, new RectD(0, 0, 10, 10)), (2, new RectD(50, 30, 20, 10)), (3, new RectD(20, 60, 10, 40)) };

    [Fact]
    public void Align_ToSelectionBounds()
    {
        Assert.All(ShapeAlign.Apply(S, "left"), a => Assert.Equal(0, a.Box.X));
        Assert.All(ShapeAlign.Apply(S, "right"), a => Assert.Equal(70, a.Box.X + a.Box.W));
        Assert.All(ShapeAlign.Apply(S, "middle"), a => Assert.Equal(50, a.Box.Y + a.Box.H / 2));
        Assert.All(ShapeAlign.Apply(S, "center"), a => Assert.Equal(35, a.Box.X + a.Box.W / 2));
    }

    [Fact]
    public void Distribute_EqualGaps_OuterFixed_NeedsThree()
    {
        var h = ShapeAlign.Apply(S, "hdist").OrderBy(a => a.Box.X).ToList();   // 0..70 totale, larghezze 10+10+20 → gap 15
        Assert.Equal(new[] { 0.0, 25.0, 50.0 }, h.Select(a => a.Box.X).ToArray());
        Assert.Throws<NotSupportedException>(() => ShapeAlign.Apply(S.Take(2).ToList(), "hdist"));
        Assert.Throws<NotSupportedException>(() => ShapeAlign.Apply(S.Take(1).ToList(), "left"));
    }
}
