using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using PowerPresentations.Core;
using PowerPresentations.Core.Rendering;


namespace PowerPresentations.App;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        DispatcherUnhandledException += (_, ev) => { ThemedDialog.Notify(MainWindow, "Errore imprevisto", ev.Exception.Message + "\nIl file aperto non è stato modificato su disco.", DialogKind.Error); ev.Handled = true; };
        var a = e.Args;
        // modalità da riga di comando per i test visivi: --render-png <pptx> <cartella> [larghezza] | --export-pdf <pptx> <pdf>
        if (a.Length >= 3 && a[0] == "--mask-iou")   // sagome (pixel non bianchi) di due PNG: intersezione su unione (test OfficeCom delle forme)
        {
            try
            {
                bool[] M(string f, out int w, out int h)
                {
                    var c = new System.Windows.Media.Imaging.FormatConvertedBitmap(BitmapFrame.Create(new Uri(Path.GetFullPath(f)), BitmapCreateOptions.None, BitmapCacheOption.OnLoad), PixelFormats.Bgra32, null, 0);
                    w = c.PixelWidth; h = c.PixelHeight; var px = new byte[w * h * 4]; c.CopyPixels(px, w * 4, 0);
                    return Enumerable.Range(0, w * h).Select(i => px[i * 4] < 235 || px[i * 4 + 1] < 235 || px[i * 4 + 2] < 235).ToArray();
                }
                var m1 = M(a[1], out var w1, out var h1); var m2 = M(a[2], out var w2, out var h2);
                if (w1 != w2 || h1 != h2) { Console.Error.WriteLine($"dimensioni {w1}x{h1} contro {w2}x{h2}"); Shutdown(2); return; }
                long inter = 0, uni = 0; for (int i = 0; i < m1.Length; i += 3) { if (m1[i] && m2[i]) inter++; if (m1[i] || m2[i]) uni++; }
                Console.Out.WriteLine((uni == 0 ? 0 : (double)inter / uni).ToString("F4", System.Globalization.CultureInfo.InvariantCulture)); Shutdown(0);
            }
            catch (Exception ex) { Console.Error.WriteLine(ex.Message); Shutdown(1); }
            return;
        }
        if (a.Length >= 3 && a[0] == "--perf-make")   // <out> <modello.pptx>: presentazione di carico: 200 slide, ognuna con un JPEG 4000x3000 (byte distinti)
        {
            try
            {
                using var d = PptxDocument.Open(a[2]);
                while (d.Slides.Count < 200) d.DuplicateSlide(0);
                var wb = new WriteableBitmap(4000, 3000, 96, 96, PixelFormats.Bgr24, null); var px = new byte[4000 * 3000 * 3];
                for (int s = 0; s < 200; s++)   // un'immagine diversa per slide (byte e part distinti)
                {
                    var rnd = new Random(s);
                    for (int i = 0; i < px.Length; i += 3) { px[i] = (byte)(i / 40000 + s); px[i + 1] = (byte)(rnd.Next(24) + (i / 3) % 4000 / 20); px[i + 2] = (byte)((i / 12000) % 251); }
                    wb.WritePixels(new Int32Rect(0, 0, 4000, 3000), px, 4000 * 3, 0);
                    var enc = new JpegBitmapEncoder { QualityLevel = 70 }; enc.Frames.Add(BitmapFrame.Create(wb)); using var ms = new MemoryStream(); enc.Save(ms);
                    d.AddPicture(s, ms.ToArray(), 100, 100, 400, 300);
                }
                d.SaveAs(a[1]); Shutdown(0);
            }
            catch (Exception ex) { Console.Error.WriteLine(ex.Message); Shutdown(1); }
            return;
        }
        if (a.Length >= 2 && a[0] == "--perf")   // tempi di apertura, miniature, cambio slide e salvataggio (test di carico)
        {
            try
            {
                var sw = System.Diagnostics.Stopwatch.StartNew(); long Lap() { var t = sw.ElapsedMilliseconds; sw.Restart(); return t; }
                using var d = PptxDocument.Open(a[1]); long open = Lap();
                var r = new SlideRenderer(d); for (int i = 0; i < d.Slides.Count; i++) SlideDrawing.ToBitmap(r.Render(i), 320); long thumbs = Lap();
                for (int i = 0; i < 5; i++) SlideDrawing.ToBitmap(r.Render(d.Slides.Count / 2 + i), 1280); long view = Lap() / 5;
                var tmp = Path.Combine(Path.GetTempPath(), "pp-perf-" + Guid.NewGuid().ToString("N") + ".pptx"); d.SaveAs(tmp); long save = Lap(); File.Delete(tmp); d.Snapshot(); long snap = Lap();
                Console.Out.WriteLine($"{{\"slides\":{d.Slides.Count},\"openMs\":{open},\"thumbsMs\":{thumbs},\"viewMs\":{view},\"saveMs\":{save},\"snapMs\":{snap},\"workingSetMb\":{Environment.WorkingSet / 1048576}}}");
                Shutdown(0);
            }
            catch (Exception ex) { Console.Error.WriteLine(ex.Message); Shutdown(1); }
            return;
        }
        if (a.Length >= 3 && a[0] == "--render-png")
        {
            try
            {
                using var d = PptxDocument.Open(a[1]); Directory.CreateDirectory(a[2]);
                var r = new SlideRenderer(d); int w = a.Length > 3 ? int.Parse(a[3]) : 1280;
                for (int i = 0; i < d.Slides.Count; i++) SlideDrawing.SavePng(SlideDrawing.ToBitmap(r.Render(i), w), Path.Combine(a[2], $"slide{i + 1:00}.png"));
                Shutdown(0);
            }
            catch (Exception ex) { Console.Error.WriteLine(ex.Message); Shutdown(1); }
            return;
        }
        if (a.Length >= 3 && a[0] == "--export-pdf")
        {
            try { using var d = PptxDocument.Open(a[1]); PdfExporter.Export(d, a[2]); Shutdown(0); }
            catch (Exception ex) { Console.Error.WriteLine(ex.Message); Shutdown(1); }
            return;
        }
        if (a.Length >= 3 && a[0] == "--print-xps")
        {
            try { using var d = PptxDocument.Open(a[1]); Console.Out.WriteLine(a.Length >= 6 && a[5] == "notes" ? SlidePrint.WriteXps(d, a[2], int.Parse(a[3]), int.Parse(a[4]), true) : a.Length >= 5 ? SlidePrint.WriteXps(d, a[2], int.Parse(a[3]), int.Parse(a[4])) : SlidePrint.WriteXps(d, a[2])); Shutdown(0); }
            catch (Exception ex) { Console.Error.WriteLine(ex.Message); Shutdown(1); }
            return;
        }
        if (a.Length >= 4 && a[0] == "--transition-frames")
        {
            // test della riproduzione: cattura la finestra di presentazione prima, a metà e dopo il passaggio alla slide a[2] (indice da 0)
            ShutdownMode = ShutdownMode.OnExplicitShutdown;
            var d = PptxDocument.Open(a[1]); int idx = int.Parse(a[2]);
            var c = new ShowController(d, new SlideRenderer(d), idx - 1);
            var w = new PresentationWindow(c) { WindowStyle = WindowStyle.SingleBorderWindow, ResizeMode = ResizeMode.NoResize, Width = 700, Height = 420, WindowStartupLocation = WindowStartupLocation.Manual, Left = 40, Top = 40 };
            w.Show();
            void At(int ms, Action act) { var t = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(ms) }; t.Tick += (_, _) => { t.Stop(); act(); }; t.Start(); }
            void Cap(string n) { var el = (FrameworkElement)w.Content; el.UpdateLayout(); var rtb = new System.Windows.Media.Imaging.RenderTargetBitmap((int)el.ActualWidth, (int)el.ActualHeight, 96, 96, System.Windows.Media.PixelFormats.Pbgra32); rtb.Render(el); SlideDrawing.SavePng(rtb, a[3] + "-" + n + ".png"); }
            At(1200, () => { Cap("0-prima"); c.Next(); At(230, () => Cap("1-meta")); At(1800, () => { Cap("2-dopo"); d.Dispose(); Shutdown(0); }); });
            return;
        }
        ShutdownMode = ShutdownMode.OnMainWindowClose;   // chiudere la finestra principale chiude anche presentazione e vista relatore
        var win = new MainWindow(); 
        if (a.Length >= 1 && File.Exists(a[0])) win.OpenFile(a[0]);
        win.Show();
        if (a.Length >= 3 && a[1] == "--screenshot") win.ScheduleScreenshot(a[2], a.Length > 3 ? a[3] : null);
    }
}
