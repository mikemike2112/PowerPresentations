using System.Xml.Linq;

namespace PowerPresentations.Core.Rendering;

/// <summary>Geometrie predefinite (subset) e personalizzate (custGeom) in coordinate locali [0,w]x[0,h].</summary>
public static class Geometry
{
    static Seg M(double x, double y) => new(SegKind.Move, x, y);
    static Seg L(double x, double y) => new(SegKind.Line, x, y);
    static Seg C(double a, double b, double c, double d, double e, double f) => new(SegKind.Cubic, a, b, c, d, e, f);
    static readonly Seg Z = new(SegKind.Close);

    static List<Seg> Poly(params (double x, double y)[] p)
    {
        var l = new List<Seg> { M(p[0].x, p[0].y) };
        for (int i = 1; i < p.Length; i++) l.Add(L(p[i].x, p[i].y));
        l.Add(Z); return l;
    }

    public static List<Seg> Ellipse(double cx, double cy, double rx, double ry)
    {
        const double k = 0.5522847498;
        return new List<Seg>
        {
            M(cx + rx, cy),
            C(cx + rx, cy + k * ry, cx + k * rx, cy + ry, cx, cy + ry),
            C(cx - k * rx, cy + ry, cx - rx, cy + k * ry, cx - rx, cy),
            C(cx - rx, cy - k * ry, cx - k * rx, cy - ry, cx, cy - ry),
            C(cx + k * rx, cy - ry, cx + rx, cy - k * ry, cx + rx, cy), Z
        };
    }

    static List<Seg> RoundRect(double w, double h, double r)
    {
        const double k = 0.5522847498;
        double q = r * (1 - k);
        return new List<Seg>
        {
            M(r, 0), L(w - r, 0), C(w - q, 0, w, q, w, r), L(w, h - r), C(w, h - q, w - q, h, w - r, h),
            L(r, h), C(q, h, 0, h - q, 0, h - r), L(0, r), C(0, q, q, 0, r, 0), Z
        };
    }

    /// <summary>Costruisce il tracciato di un prstGeom con i parametri adj del file.</summary>
    public static List<Seg> Preset(string prst, double w, double h, Func<string, double?> adj)
    {
        double ss = Math.Min(w, h);
        double A(string n, double d) => adj(n) is { } v ? v / 100000.0 : d / 100000.0;
        switch (prst)
        {
            case "ellipse": return Ellipse(w / 2, h / 2, w / 2, h / 2);
            case "roundRect": return RoundRect(w, h, ss * Math.Clamp(A("adj", 16667), 0, 0.5));
            case "triangle": { double a = A("adj", 50000); return Poly((w * a, 0), (w, h), (0, h)); }
            case "rtTriangle": return Poly((0, 0), (w, h), (0, h));
            case "diamond": return Poly((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2));
            case "parallelogram": { double o = Math.Min(ss * A("adj", 25000), w); return Poly((o, 0), (w, 0), (w - o, h), (0, h)); }
            case "trapezoid": { double o = ss * A("adj", 25000); return Poly((o, 0), (w - o, 0), (w, h), (0, h)); }
            case "pentagon": case "homePlate": { double o = ss * A("adj", 50000); return Poly((0, 0), (w - o, 0), (w, h / 2), (w - o, h), (0, h)); }
            case "chevron": { double o = ss * A("adj", 50000); return Poly((0, 0), (w - o, 0), (w, h / 2), (w - o, h), (0, h), (o, h / 2)); }
            case "hexagon": { double o = ss * A("adj", 25000); return Poly((o, 0), (w - o, 0), (w, h / 2), (w - o, h), (o, h), (0, h / 2)); }
            case "octagon": { double o = ss * A("adj", 29289); return Poly((o, 0), (w - o, 0), (w, o), (w, h - o), (w - o, h), (o, h), (0, h - o), (0, o)); }
            case "plus": case "mathPlus": { double o = ss * A("adj", 25000); return Poly((o, 0), (w - o, 0), (w - o, o), (w, o), (w, h - o), (w - o, h - o), (w - o, h), (o, h), (o, h - o), (0, h - o), (0, o), (o, o)); }
            case "rightArrow": { double t = h * (1 - A("adj1", 50000)) / 2, hd = Math.Min(ss * A("adj2", 50000), w); return Poly((0, t), (w - hd, t), (w - hd, 0), (w, h / 2), (w - hd, h), (w - hd, h - t), (0, h - t)); }
            case "leftArrow": { double t = h * (1 - A("adj1", 50000)) / 2, hd = Math.Min(ss * A("adj2", 50000), w); return Poly((w, t), (hd, t), (hd, 0), (0, h / 2), (hd, h), (hd, h - t), (w, h - t)); }
            case "upArrow": { double t = w * (1 - A("adj1", 50000)) / 2, hd = Math.Min(ss * A("adj2", 50000), h); return Poly((t, h), (t, hd), (0, hd), (w / 2, 0), (w, hd), (w - t, hd), (w - t, h)); }
            case "downArrow": { double t = w * (1 - A("adj1", 50000)) / 2, hd = Math.Min(ss * A("adj2", 50000), h); return Poly((t, 0), (t, h - hd), (0, h - hd), (w / 2, h), (w, h - hd), (w - t, h - hd), (w - t, 0)); }
            case "star5":
                {
                    var p = new (double, double)[10];
                    double cy = h / 2 + h * 0.025, ro = h / 1.9, ri = ro * 0.382, sx = w / h;
                    for (int i = 0; i < 10; i++) { double a = -Math.PI / 2 + i * Math.PI / 5, r = i % 2 == 0 ? ro : ri; p[i] = (w / 2 + Math.Cos(a) * r * sx, cy + Math.Sin(a) * r); }
                    return Poly(p);
                }
            case "line": case "straightConnector1": return new List<Seg> { M(0, 0), L(w, h) };
            case "bentConnector3": return new List<Seg> { M(0, 0), L(w / 2, 0), L(w / 2, h), L(w, h) };
            case "bentConnector2": return new List<Seg> { M(0, 0), L(w, 0), L(w, h) };
            case "flowChartProcess": case "flowChartPredefinedProcess": case "flowChartInternalStorage": return Poly((0, 0), (w, 0), (w, h), (0, h));
            case "flowChartDecision": return Poly((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2));
            case "flowChartTerminator": return RoundRect(w, h, ss / 2);
            case "flowChartAlternateProcess": return RoundRect(w, h, ss / 6);
            case "flowChartInputOutput": { double o = w * 0.2; return Poly((o, 0), (w, 0), (w - o, h), (0, h)); }
            case "flowChartPreparation": return Poly((w * 0.2, 0), (w * 0.8, 0), (w, h / 2), (w * 0.8, h), (w * 0.2, h), (0, h / 2));
            case "flowChartConnector": return Ellipse(w / 2, h / 2, w / 2, h / 2);
            case "flowChartMerge": return Poly((0, 0), (w, 0), (w / 2, h));
            case "flowChartExtract": return Poly((w / 2, 0), (w, h), (0, h));
            case "lightningBolt": return Poly((0.39 * w, 0), (0.60 * w, 0.28 * h), (0.51 * w, 0.31 * h), (0.77 * w, 0.56 * h), (0.68 * w, 0.60 * h), (w, h), (0.46 * w, 0.69 * h), (0.55 * w, 0.66 * h), (0.25 * w, 0.37 * h), (0.33 * w, 0.33 * h), (0, 0.15 * h));   // ponytail: sagoma approssimata, non i punti esatti di PowerPoint
            case "heart":
                return new List<Seg> { M(0.5 * w, h), C(0.22 * w, 0.82 * h, 0, 0.58 * h, 0, 0.3 * h), C(0, 0.1 * h, 0.15 * w, 0, 0.3 * w, 0), C(0.4 * w, 0, 0.5 * w, 0.1 * h, 0.5 * w, 0.25 * h), C(0.5 * w, 0.1 * h, 0.6 * w, 0, 0.7 * w, 0), C(0.85 * w, 0, w, 0.1 * h, w, 0.3 * h), C(w, 0.58 * h, 0.78 * w, 0.82 * h, 0.5 * w, h), Z };   // ponytail: curve approssimate
            case "wedgeRectCallout": case "wedgeRoundRectCallout":   // ponytail: il fumetto arrotondato ha angoli vivi; la coda parte dal lato più vicino alla punta
                {
                    double tx = w / 2 + A("adj1", -20833) * w, ty = h / 2 + A("adj2", 62500) * h, dx = (tx - w / 2) / w, dy = (ty - h / 2) / h;
                    bool pos = (Math.Abs(dy) >= Math.Abs(dx) ? dx : dy) > 0;   // la punta è nella metà destra/bassa → base della coda a 7/12..5/6
                    double b1 = pos ? 7.0 / 12 : 1.0 / 6, b2 = pos ? 5.0 / 6 : 5.0 / 12;
                    var pts = new List<(double, double)> { (0, 0) };
                    if (Math.Abs(dy) >= Math.Abs(dx) && dy < 0) pts.AddRange(new[] { (w * b1, 0.0), (tx, ty), (w * b2, 0.0) });
                    pts.Add((w, 0));
                    if (Math.Abs(dy) < Math.Abs(dx) && dx > 0) pts.AddRange(new[] { (w, h * b1), (tx, ty), (w, h * b2) });
                    pts.Add((w, h));
                    if (Math.Abs(dy) >= Math.Abs(dx) && dy > 0) pts.AddRange(new[] { (w * b2, h), (tx, ty), (w * b1, h) });
                    pts.Add((0, h));
                    if (Math.Abs(dy) < Math.Abs(dx) && dx < 0) pts.AddRange(new[] { (0.0, h * b2), (tx, ty), (0.0, h * b1) });
                    return Poly(pts.ToArray());
                }
            case "donut":
                {
                    double dr = ss * A("adj", 25000), rx = w / 2, ry = h / 2, cx = w / 2, cy = h / 2, ix = Math.Max(0.01, rx - dr), iy = Math.Max(0.01, ry - dr); const double k = 0.5522847498;
                    var l = Ellipse(cx, cy, rx, ry);   // esterno orario, interno antiorario: il foro resta tale con qualunque regola di riempimento
                    l.AddRange(new[] { M(cx + ix, cy), C(cx + ix, cy - k * iy, cx + k * ix, cy - iy, cx, cy - iy), C(cx - k * ix, cy - iy, cx - ix, cy - k * iy, cx - ix, cy), C(cx - ix, cy + k * iy, cx - k * ix, cy + iy, cx, cy + iy), C(cx + k * ix, cy + iy, cx + ix, cy + k * iy, cx + ix, cy), Z });
                    return l;
                }
            case "can":
                {
                    double y1 = ss * A("adj", 25000) / 2, k = 0.5522847498, rx = w / 2;
                    y1 = Math.Min(y1, h / 2 - 0.01);
                    return new List<Seg>
                    {
                        M(0, y1), C(0, y1 - k * y1, rx - k * rx, 0, rx, 0), C(rx + k * rx, 0, w, y1 - k * y1, w, y1), L(w, h - y1), C(w, h - y1 + k * y1, rx + k * rx, h, rx, h), C(rx - k * rx, h, 0, h - y1 + k * y1, 0, h - y1), Z,
                        M(0, y1), C(0, y1 + k * y1, rx - k * rx, 2 * y1, rx, 2 * y1), C(rx + k * rx, 2 * y1, w, y1 + k * y1, w, y1)   // bordo anteriore del coperchio (solo contorno)
                    };
                }
            case "cloud":   // ponytail: nuvola a 9 lobi su un'ellisse, non la sagoma esatta di PowerPoint
                {
                    const int n = 9; var l = new List<Seg>(); double cx = w / 2, cy = h / 2, rx = w * 0.42, ry = h * 0.40;
                    (double, double) P(int i) { double a = 2 * Math.PI * i / n - Math.PI / 2; return (cx + rx * Math.Cos(a), cy + ry * Math.Sin(a)); }
                    var p0 = P(0); l.Add(M(p0.Item1, p0.Item2));
                    for (int i = 0; i < n; i++)
                    {
                        var a = P(i); var b = P(i + 1); double am = 2 * Math.PI * (i + 0.5) / n - Math.PI / 2, bump = 1.45;
                        double mx = cx + rx * bump * Math.Cos(am), my = cy + ry * bump * Math.Sin(am);   // il lobo sporge oltre l'ellisse
                        l.Add(C(a.Item1 + (mx - a.Item1) * 0.9, a.Item2 + (my - a.Item2) * 0.9, b.Item1 + (mx - b.Item1) * 0.9, b.Item2 + (my - b.Item2) * 0.9, b.Item1, b.Item2));
                    }
                    l.Add(Z); return l;
                }
            case "wedgeEllipseCallout":   // ponytail: contorno a poligono (48 punti) con la coda verso la punta
                {
                    double tx = w / 2 + A("adj1", -20833) * w, ty = h / 2 + A("adj2", 62500) * h, th = Math.Atan2((ty - h / 2) / (h / 2), (tx - w / 2) / (w / 2)), gap = 0.22;
                    var pts = new List<(double, double)>();
                    for (int i = 0; i <= 48; i++) { double t = th + gap + (2 * Math.PI - 2 * gap) * i / 48; pts.Add((w / 2 + w / 2 * Math.Cos(t), h / 2 + h / 2 * Math.Sin(t))); }
                    pts.Add((tx, ty)); return Poly(pts.ToArray());
                }
            // ponytail: ogni altra geometria predefinita (nuvolette di pensiero, onde, stelle a più punte…) è disegnata come rettangolo → aggiungere il caso in questo switch
            default: return Poly((0, 0), (w, 0), (w, h), (0, h));
        }
    }

    /// <summary>custGeom: moveTo/lnTo/cubicBezTo/quadBezTo/close; arcTo ignorato (ponytail: gli archi dei freeform non sono disegnati).</summary>
    public static List<List<Seg>> Custom(XElement cust, double w, double h)
    {
        var res = new List<List<Seg>>();
        var pl = cust.Element(Ns.A + "pathLst"); if (pl == null) return res;
        foreach (var path in pl.Elements(Ns.A + "path"))
        {
            double pw = (double?)path.Attribute("w") ?? 0, ph = (double?)path.Attribute("h") ?? 0;
            double sx = pw > 0 ? w / pw : 1, sy = ph > 0 ? h / ph : 1;
            (double, double) P(XElement pt) => (((double?)pt.Attribute("x") ?? 0) * sx, ((double?)pt.Attribute("y") ?? 0) * sy);
            var segs = new List<Seg>(); double lx = 0, ly = 0;
            foreach (var c in path.Elements())
            {
                var pts = c.Elements(Ns.A + "pt").Select(P).ToArray();
                switch (c.Name.LocalName)
                {
                    case "moveTo" when pts.Length > 0: segs.Add(M(pts[0].Item1, pts[0].Item2)); (lx, ly) = pts[0]; break;
                    case "lnTo" when pts.Length > 0: segs.Add(L(pts[0].Item1, pts[0].Item2)); (lx, ly) = pts[0]; break;
                    case "cubicBezTo" when pts.Length == 3: segs.Add(C(pts[0].Item1, pts[0].Item2, pts[1].Item1, pts[1].Item2, pts[2].Item1, pts[2].Item2)); (lx, ly) = pts[2]; break;
                    case "quadBezTo" when pts.Length == 2:
                        segs.Add(C(lx + 2.0 / 3 * (pts[0].Item1 - lx), ly + 2.0 / 3 * (pts[0].Item2 - ly), pts[1].Item1 + 2.0 / 3 * (pts[0].Item1 - pts[1].Item1), pts[1].Item2 + 2.0 / 3 * (pts[0].Item2 - pts[1].Item2), pts[1].Item1, pts[1].Item2));
                        (lx, ly) = pts[1]; break;
                    case "close": segs.Add(Z); break;
                }
            }
            if (segs.Count > 0) res.Add(segs);
        }
        return res;
    }

    /// <summary>Applica ribaltamento e rotazione attorno al centro del riquadro e traslazione.</summary>
    public static List<Seg> Place(IEnumerable<Seg> segs, double ox, double oy, double w, double h, double rotDeg, bool flipH, bool flipV)
    {
        double rad = rotDeg * Math.PI / 180, cs = Math.Cos(rad), sn = Math.Sin(rad);
        (double, double) T(double x, double y)
        {
            if (flipH) x = w - x;
            if (flipV) y = h - y;
            double dx = x - w / 2, dy = y - h / 2;
            return (ox + w / 2 + dx * cs - dy * sn, oy + h / 2 + dx * sn + dy * cs);
        }
        var r = new List<Seg>();
        foreach (var s in segs)
        {
            var (a, b) = T(s.X1, s.Y1); var (c, d) = T(s.X2, s.Y2); var (e, f) = T(s.X3, s.Y3);
            r.Add(s.Kind switch { SegKind.Move or SegKind.Line => s with { X1 = a, Y1 = b }, SegKind.Cubic => new Seg(SegKind.Cubic, a, b, c, d, e, f), _ => s });
        }
        return r;
    }
}
