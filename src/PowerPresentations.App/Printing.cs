using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using PowerPresentations.Core;
using PowerPresentations.Core.Rendering;

namespace PowerPresentations.App;

/// <summary>Stampa: una diapositiva per pagina (esclude le nascoste, come PowerPoint), centrata e in scala.</summary>
public static class SlidePrint
{
    public static FixedDocument Build(PptxDocument doc, SlideRenderer r, double pageW, double pageH, int from = 1, int to = int.MaxValue, bool notes = false)
    {   // from/to: numeri di pagina stampata (1 = prima slide non nascosta), estremi inclusi
        var fd = new FixedDocument();
        fd.DocumentPaginator.PageSize = new Size(pageW, pageH);
        int n = 0;
        for (int i = 0; i < doc.Slides.Count; i++)
        {
            if (doc.IsHidden(i)) continue;
            n++; if (n < from || n > to) continue;
            var dl = r.Render(i);
            if (notes) { AddNotesPage(fd, doc, dl, i, pageW, pageH); continue; }
            double k = Math.Min((pageW - 48) / dl.Width, (pageH - 48) / dl.Height);
            var img = new Image { Source = SlideDrawing.ToBitmap(dl, (int)Math.Clamp(dl.Width * k * 2.5, 800, 3200)), Width = dl.Width * k, Height = dl.Height * k, Stretch = Stretch.Fill };
            var page = new FixedPage { Width = pageW, Height = pageH, Background = Brushes.White };
            FixedPage.SetLeft(img, (pageW - img.Width) / 2); FixedPage.SetTop(img, (pageH - img.Height) / 2);
            page.Children.Add(img);
            var pc = new PageContent(); ((System.Windows.Markup.IAddChild)pc).AddChild(page);
            fd.Pages.Add(pc);
        }
        return fd;
    }

    /// <summary>Pagina note (come nel PDF): slide in alto, note a capo sotto; le note oltre la pagina si tagliano (ponytail → più pagine).</summary>
    static void AddNotesPage(FixedDocument fd, PptxDocument doc, DisplayList dl, int i, double pageW, double pageH)
    {
        double w = pageW - 96, k = w / dl.Width, h = dl.Height * k;
        var img = new Image { Source = SlideDrawing.ToBitmap(dl, (int)Math.Clamp(w * 2.5, 800, 3200)), Width = w, Height = h, Stretch = Stretch.Fill };
        var frame = new Border { BorderBrush = Brushes.Gray, BorderThickness = new Thickness(0.75), Child = img };
        var txt = new TextBlock { Text = doc.GetNotes(i), FontFamily = new FontFamily("Arial"), FontSize = 14, TextWrapping = TextWrapping.Wrap, Width = w, Height = Math.Max(0, pageH - 48 - h - 24 - 48), TextTrimming = TextTrimming.None };
        var page = new FixedPage { Width = pageW, Height = pageH, Background = Brushes.White };
        FixedPage.SetLeft(frame, 48); FixedPage.SetTop(frame, 48); FixedPage.SetLeft(txt, 48); FixedPage.SetTop(txt, 48 + h + 24);
        page.Children.Add(frame); page.Children.Add(txt);
        var pc = new PageContent(); ((System.Windows.Markup.IAddChild)pc).AddChild(page); fd.Pages.Add(pc);
    }

    /// <summary>Scrive la stessa pagina che andrebbe in stampa su un file XPS (usato dal test, senza stampante né dialoghi).</summary>
    public static int WriteXps(PptxDocument doc, string path, int from = 1, int to = int.MaxValue, bool notes = false)
    {
        var fd = notes ? Build(doc, new SlideRenderer(doc), 793.7, 1122.5, from, to, true) : Build(doc, new SlideRenderer(doc), 1122.5, 793.7, from, to);   // A4 a 96 dpi: orizzontale, verticale per le pagine note
        if (File.Exists(path)) File.Delete(path);
        using var pkg = System.IO.Packaging.Package.Open(path, FileMode.Create);
        using var xps = new System.Windows.Xps.Packaging.XpsDocument(pkg);
        System.Windows.Xps.Packaging.XpsDocument.CreateXpsDocumentWriter(xps).Write(fd.DocumentPaginator);
        return fd.Pages.Count;
    }
}
