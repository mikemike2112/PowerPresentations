using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace PowerPresentations.Core;

public enum ZMove { Front, Back, Forward, Backward }

/// <summary>Ordine di sovrapposizione, raggruppa e separa: toccano solo l'albero delle forme della slide.</summary>
public sealed partial class PptxDocument
{
    static bool IsShapeEl(OpenXmlElement e) => e is P.Shape or P.Picture or P.GroupShape or P.GraphicFrame or P.ConnectionShape;

    static uint? IdOfEl(OpenXmlElement e) => e.Descendants<P.NonVisualDrawingProperties>().FirstOrDefault()?.Id?.Value;

    P.ShapeTree Tree(int slide) => Slide(slide).Slide!.CommonSlideData!.ShapeTree!;

    OpenXmlElement TopEl(P.ShapeTree t, int id) =>
        t.Elements().FirstOrDefault(e => IsShapeEl(e) && IdOfEl(e) == (uint)id) ?? throw new KeyNotFoundException($"Forma {id} non trovata tra le forme della slide.");

    /// <summary>Offset/estensione scritti nel file (gli oggetti veri, modificabili); null se la forma eredita la posizione.</summary>
    static (A.Offset Off, A.Extents Ext)? XfOf(OpenXmlElement e)
    {
        A.Offset? o; A.Extents? x;
        switch (e)
        {
            case P.Shape s: o = s.ShapeProperties?.Transform2D?.Offset; x = s.ShapeProperties?.Transform2D?.Extents; break;
            case P.Picture p: o = p.ShapeProperties?.Transform2D?.Offset; x = p.ShapeProperties?.Transform2D?.Extents; break;
            case P.ConnectionShape c: o = c.ShapeProperties?.Transform2D?.Offset; x = c.ShapeProperties?.Transform2D?.Extents; break;
            case P.GraphicFrame g: o = g.Transform?.Offset; x = g.Transform?.Extents; break;
            case P.GroupShape g: o = g.GroupShapeProperties?.TransformGroup?.Offset; x = g.GroupShapeProperties?.TransformGroup?.Extents; break;
            default: return null;
        }
        return o?.X != null && o.Y != null && x?.Cx != null && x.Cy != null ? (o, x) : null;
    }

    /// <summary>Porta la forma (di primo livello) davanti/dietro. Ritorna false se non cambia nulla (già in cima/fondo).</summary>
    public bool ArrangeShape(int slide, int id, ZMove move)
    {
        var t = Tree(slide); var el = TopEl(t, id);
        var shapes = t.Elements().Where(IsShapeEl).ToList(); int i = shapes.IndexOf(el);
        switch (move)
        {
            case ZMove.Front: if (i == shapes.Count - 1) return false; el.Remove(); shapes[^1].InsertAfterSelf(el); break;
            case ZMove.Back: if (i == 0) return false; el.Remove(); shapes[0].InsertBeforeSelf(el); break;
            case ZMove.Forward: if (i == shapes.Count - 1) return false; el.Remove(); shapes[i + 1].InsertAfterSelf(el); break;
            default: if (i == 0) return false; el.Remove(); shapes[i - 1].InsertBeforeSelf(el); break;
        }
        Dirty = true; return true;
    }

    /// <summary>Raggruppa forme di primo livello (almeno due, con posizione propria): il gruppo prende il posto della più alta. Ritorna l'id del gruppo.</summary>
    public int GroupShapes(int slide, IReadOnlyCollection<int> ids)
    {
        var sp = Slide(slide); var t = Tree(slide);
        if (ids.Distinct().Count() < 2) throw new NotSupportedException("Servono almeno due forme per raggruppare.");
        var els = ids.Distinct().Select(i => TopEl(t, i)).ToList();
        var sel = t.Elements().Where(e => els.Contains(e)).ToList();   // ordine di sovrapposizione originale
        long x0 = long.MaxValue, y0 = long.MaxValue, x1 = long.MinValue, y1 = long.MinValue;
        foreach (var e in sel)
        {
            if (e is P.Shape { NonVisualShapeProperties.ApplicationNonVisualDrawingProperties.PlaceholderShape: not null }) throw new NotSupportedException("Un segnaposto non si può raggruppare.");
            var (o, x) = XfOf(e) ?? throw new NotSupportedException("Una forma senza posizione propria non si può raggruppare.");
            // ponytail: riquadro non ruotato dei figli (PowerPoint usa quello ruotato) → solo il riquadro del gruppo cambia, il disegno no
            x0 = Math.Min(x0, o.X!.Value); y0 = Math.Min(y0, o.Y!.Value); x1 = Math.Max(x1, o.X.Value + x.Cx!.Value); y1 = Math.Max(y1, o.Y.Value + x.Cy!.Value);
        }
        int id = NextShapeId(sp);
        var grp = new P.GroupShape(
            new P.NonVisualGroupShapeProperties(new P.NonVisualDrawingProperties { Id = (uint)id, Name = "Gruppo " + (id - 1) }, new P.NonVisualGroupShapeDrawingProperties(), new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup(new A.Offset { X = x0, Y = y0 }, new A.Extents { Cx = x1 - x0, Cy = y1 - y0 }, new A.ChildOffset { X = x0, Y = y0 }, new A.ChildExtents { Cx = x1 - x0, Cy = y1 - y0 })));
        sel[^1].InsertAfterSelf(grp);
        foreach (var e in sel) { e.Remove(); grp.AppendChild(e); }
        foreach (var i in ids.Distinct()) DropAnimationsOf(sp, i);   // come PowerPoint: raggruppando si perdono le animazioni dei singoli oggetti (un spTgt su un figlio renderebbe il file da riparare)
        Dirty = true; return id;
    }

    /// <summary>Separa un gruppo di primo livello: i figli tornano nella slide con la posizione che avevano a video. Ritorna gli id dei figli.</summary>
    public List<int> UngroupShape(int slide, int id)
    {
        var t = Tree(slide); var grp = TopEl(t, id) as P.GroupShape ?? throw new NotSupportedException("La forma selezionata non è un gruppo.");
        var tg = grp.GroupShapeProperties?.TransformGroup;
        if (tg?.Offset?.X == null || tg.Extents?.Cx == null || tg.ChildOffset?.X == null || tg.ChildExtents?.Cx == null) throw new NotSupportedException("Il gruppo non ha una trasformazione valida.");
        if ((tg.Rotation?.Value ?? 0) != 0 || tg.HorizontalFlip?.Value == true || tg.VerticalFlip?.Value == true) throw new NotSupportedException("Un gruppo ruotato o ribaltato non si può separare.");   // ponytail: i figli non assorbono rotazione/ribaltamento del gruppo → estenderlo con la composizione delle trasformazioni
        double kx = tg.ChildExtents.Cx!.Value > 0 ? (double)tg.Extents.Cx.Value / tg.ChildExtents.Cx.Value : 1, ky = tg.ChildExtents.Cy!.Value > 0 ? (double)tg.Extents.Cy!.Value / tg.ChildExtents.Cy.Value : 1;
        var kids = grp.Elements().Where(IsShapeEl).ToList(); var ids = new List<int>();
        if (grp.Elements().Any(e => !IsShapeEl(e) && e is not P.NonVisualGroupShapeProperties and not P.GroupShapeProperties)) throw new NotSupportedException("Il gruppo contiene elementi che non si possono separare senza perderli.");   // es. mc:AlternateContent: meglio rifiutare che perdere dati

        foreach (var e in kids)
        {
            if (XfOf(e) is { } xf)
            {
                xf.Off.X = tg.Offset.X!.Value + (long)Math.Round((xf.Off.X!.Value - tg.ChildOffset.X.Value) * kx); xf.Off.Y = tg.Offset.Y!.Value + (long)Math.Round((xf.Off.Y!.Value - tg.ChildOffset.Y!.Value) * ky);
                xf.Ext.Cx = (long)Math.Round(xf.Ext.Cx!.Value * kx); xf.Ext.Cy = (long)Math.Round(xf.Ext.Cy!.Value * ky);
            }
            ids.Add((int)(IdOfEl(e) ?? 0));
        }
        foreach (var e in kids) { e.Remove(); grp.InsertBeforeSelf(e); }
        grp.Remove(); DropAnimationsOf(Slide(slide), id); Dirty = true; return ids;
    }
}

/// <summary>Allinea e distribuisci rispetto al riquadro della selezione (come PowerPoint con più forme selezionate). Ritorna i nuovi riquadri.</summary>
public static class ShapeAlign
{
    public static List<(int Id, Rendering.RectD Box)> Apply(IReadOnlyList<(int Id, Rendering.RectD Box)> s, string mode)
    {
        bool dist = mode is "hdist" or "vdist";
        if (s.Count < (dist ? 3 : 2)) throw new NotSupportedException(dist ? "Per distribuire servono almeno tre forme." : "Per allineare servono almeno due forme.");
        double l = s.Min(a => a.Box.X), t = s.Min(a => a.Box.Y), r = s.Max(a => a.Box.X + a.Box.W), b = s.Max(a => a.Box.Y + a.Box.H);
        var res = s.ToList();
        if (!dist)
            return s.Select(a => (a.Id, mode switch
            {
                "left" => a.Box with { X = l }, "right" => a.Box with { X = r - a.Box.W }, "center" => a.Box with { X = (l + r - a.Box.W) / 2 },
                "top" => a.Box with { Y = t }, "bottom" => a.Box with { Y = b - a.Box.H }, "middle" => a.Box with { Y = (t + b - a.Box.H) / 2 },
                _ => throw new ArgumentException("Modo non valido: " + mode)
            })).ToList();
        bool h = mode == "hdist";
        var ord = s.OrderBy(a => h ? a.Box.X : a.Box.Y).ToList();
        double total = h ? r - l : b - t, sizes = ord.Sum(a => h ? a.Box.W : a.Box.H), gap = (total - sizes) / (ord.Count - 1), pos = h ? l : t;
        var outp = new List<(int, Rendering.RectD)>();
        foreach (var a in ord) { outp.Add((a.Id, h ? a.Box with { X = pos } : a.Box with { Y = pos })); pos += (h ? a.Box.W : a.Box.H) + gap; }
        return outp;
    }
}
