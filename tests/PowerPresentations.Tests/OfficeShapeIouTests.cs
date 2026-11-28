using System.Diagnostics;
using System.Text;
using PowerPresentations.Core;

namespace PowerPresentations.Tests;

/// <summary>Quanto le forme predefinite approssimate somigliano a quelle di PowerPoint: sagoma (pixel non bianchi) a 1280 px, intersezione su unione.</summary>
[Collection("Desktop"), Trait("Category", "OfficeCom")]
public class OfficeShapeIouTests
{
    // (prst, soglia IoU): i controlli esatti (rect, ellipse) devono essere quasi identici, le approssimazioni più larghe
    static readonly (string Prst, double Min)[] Cases =
    {
        ("rect", 0.97), ("ellipse", 0.97), ("diamond", 0.97), ("flowChartDecision", 0.97), ("flowChartTerminator", 0.98), ("flowChartInputOutput", 0.90), ("flowChartPreparation", 0.90),
        ("flowChartConnector", 0.97), ("flowChartMerge", 0.93), ("flowChartExtract", 0.93), ("heart", 0.97), ("lightningBolt", 0.97), ("wedgeRectCallout", 0.90),
        ("wedgeEllipseCallout", 0.85), ("donut", 0.93), ("can", 0.98), ("cloud", 0.95),
    };

    [Fact]
    public void NewPresets_SilhouetteMatchesPowerPoint()
    {
        var dir = Directory.CreateDirectory(Path.Combine(Env.Work, "office-iou")).FullName; var files = new List<string>();
        foreach (var (prst, _) in Cases)
        {
            var f = Path.Combine(dir, prst + ".pptx"); files.Add(f);
            using var d = PptxDocument.Open(Env.CorpusPath("title-slide.pptx"));
            foreach (var id in d.ShapeIds(0).ToList()) d.DeleteShape(0, id);
            d.AddShape(0, prst, 230, 120, 500, 300); d.SaveAs(f);
        }
        var pngs = Path.Combine(dir, "office"); var r = ComRunner.Inspect(files, pngDir: pngs);
        var report = new StringBuilder(); var fails = new List<string>();
        foreach (var (prst, min) in Cases)
        {
            var f = Path.Combine(dir, prst + ".pptx"); Assert.True(ComRunner.Ok(r[Path.GetFullPath(f)]), prst + ": " + ComRunner.Error(r[Path.GetFullPath(f)]));
            var ours = Path.Combine(dir, "ours-" + prst); Directory.CreateDirectory(ours);
            var exe = Path.Combine(Env.Repo, "src", "PowerPresentations.App", "bin", "Debug", "net10.0-windows", "PowerPresentations.App.exe");
            using (var p = Process.Start(new ProcessStartInfo(exe, $"--render-png \"{f}\" \"{ours}\" 1280") { UseShellExecute = false, CreateNoWindow = true })!) Assert.True(p.WaitForExit(60000));
            using var q = Process.Start(new ProcessStartInfo(exe, $"--mask-iou \"{Path.Combine(pngs, prst, "slide01.png")}\" \"{Path.Combine(ours, "slide01.png")}\"") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true })!;
            var qo = q.StandardOutput.ReadToEndAsync(); var qe = q.StandardError.ReadToEndAsync(); Assert.True(q.WaitForExit(60000)); Assert.True(q.ExitCode == 0, prst + ": " + qe.Result);
            double iou = double.Parse(qo.Result.Trim(), System.Globalization.CultureInfo.InvariantCulture); report.AppendLine($"{prst}	{iou:F3}	(soglia {min})");
            if (iou < min) fails.Add($"{prst}: IoU {iou:F3} < {min}");
        }
        File.WriteAllText(Path.Combine(dir, "iou.txt"), report.ToString());
        Assert.True(fails.Count == 0, string.Join("; ", fails) + "\nTutti:\n" + report);
    }
}
