using System.Diagnostics;
using System.IO.Compression;

namespace PowerPresentations.Tests;

/// <summary>Comandi dell'app provati dalla riga di comando, senza mouse né tastiera reali (quindi senza blocco UI).</summary>
[Collection("Desktop"), Trait("Category", "Ui")]
public class AppCommandTests
{
    static string Exe => Path.Combine(Env.Repo, "src", "PowerPresentations.App", "bin", "Debug", "net10.0-windows", "PowerPresentations.App.exe");

    [Fact]
    public void Print_WritesOnePagePerVisibleSlide_ToXps()
    {
        Assert.True(File.Exists(Exe), "Compilare prima l'app: dotnet build");
        var src = Env.CorpusPath("hidden-slide.pptx"); var xps = Path.Combine(Env.Work, "print.xps");
        using var p = Process.Start(new ProcessStartInfo(Exe, $"--print-xps \"{src}\" \"{xps}\"") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true })!;
        var so = p.StandardOutput.ReadToEndAsync(); var se = p.StandardError.ReadToEndAsync();
        Assert.True(p.WaitForExit(60000), "app non terminata"); Assert.True(p.ExitCode == 0, se.Result);
        using var d = Core.PptxDocument.Open(src);
        int visible = Enumerable.Range(0, d.Slides.Count).Count(i => !d.IsHidden(i)); Assert.True(visible < d.Slides.Count);   // il file ha una slide nascosta
        using var z = ZipFile.OpenRead(xps);
        Assert.Equal(visible, z.Entries.Count(e => e.FullName.EndsWith(".fpage", StringComparison.OrdinalIgnoreCase)));
    }

    [Fact]
    public void Print_PageRange_WritesOnlyThoseVisiblePages()
    {
        Assert.True(File.Exists(Exe), "Compilare prima l'app: dotnet build");
        var src = Env.CorpusPath("layouts-all.pptx"); var xps = Path.Combine(Env.Work, "print-range.xps");
        using var d = Core.PptxDocument.Open(src); Assert.True(Enumerable.Range(0, d.Slides.Count).Count(i => !d.IsHidden(i)) >= 3);
        using var p = Process.Start(new ProcessStartInfo(Exe, $"--print-xps \"{src}\" \"{xps}\" 2 3") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true })!;
        var so = p.StandardOutput.ReadToEndAsync(); var se = p.StandardError.ReadToEndAsync();
        Assert.True(p.WaitForExit(60000), "app non terminata"); Assert.True(p.ExitCode == 0, se.Result);
        using var z = ZipFile.OpenRead(xps);
        Assert.Equal(2, z.Entries.Count(e => e.FullName.EndsWith(".fpage", StringComparison.OrdinalIgnoreCase)));
    }

    [Fact]
    public void Print_Notes_WritesPortraitNotesPagePerVisibleSlide()
    {
        Assert.True(File.Exists(Exe), "Compilare prima l'app: dotnet build");
        var src = Env.CorpusPath("hidden-slide.pptx"); var xps = Path.Combine(Env.Work, "print-notes.xps");
        using var p = Process.Start(new ProcessStartInfo(Exe, $"--print-xps \"{src}\" \"{xps}\" 1 999 notes") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true })!;
        var so = p.StandardOutput.ReadToEndAsync(); var se = p.StandardError.ReadToEndAsync();
        Assert.True(p.WaitForExit(60000), "app non terminata"); Assert.True(p.ExitCode == 0, se.Result);
        using var d = Core.PptxDocument.Open(src); int visible = Enumerable.Range(0, d.Slides.Count).Count(i => !d.IsHidden(i));
        using var z = ZipFile.OpenRead(xps);
        var pages = z.Entries.Where(e => e.FullName.EndsWith(".fpage", StringComparison.OrdinalIgnoreCase)).ToList(); Assert.Equal(visible, pages.Count);
        using var r = new StreamReader(pages[0].Open()); var head = r.ReadToEnd();
        var m = System.Text.RegularExpressions.Regex.Match(head, "Width=\"([0-9.]+)\" Height=\"([0-9.]+)\""); Assert.True(m.Success); Assert.True(double.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture) > double.Parse(m.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture));   // verticale
    }

    [Fact]
    public void Print_LongNotes_ContinueOnNextPages()
    {
        Assert.True(File.Exists(Exe), "Compilare prima l'app: dotnet build");
        var src = Path.Combine(Env.Work, "print-long-notes.pptx"); var xps = Path.Combine(Env.Work, "print-long-notes.xps");
        int visible;
        using (var d = Core.PptxDocument.Open(Env.CorpusPath("hidden-slide.pptx")))
        {
            visible = Enumerable.Range(0, d.Slides.Count).Count(i => !d.IsHidden(i)); int first = Enumerable.Range(0, d.Slides.Count).First(i => !d.IsHidden(i));
            d.SetNotes(first, string.Join(char.ToString((char)10), Enumerable.Range(1, 150).Select(i => "Riga di nota numero " + i))); d.SaveAs(src);
        }
        using var p = Process.Start(new ProcessStartInfo(Exe, $"--print-xps \"{src}\" \"{xps}\" 1 999 notes") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true })!;
        var so = p.StandardOutput.ReadToEndAsync(); var se = p.StandardError.ReadToEndAsync();
        Assert.True(p.WaitForExit(60000), "app non terminata"); Assert.True(p.ExitCode == 0, se.Result);
        using var z = ZipFile.OpenRead(xps);
        Assert.True(z.Entries.Count(e => e.FullName.EndsWith(".fpage", StringComparison.OrdinalIgnoreCase)) >= visible + 2);   // 150 righe non stanno in una pagina
    }

    /// <summary>Carico: 200 slide, ognuna con un JPEG 4000x3000. Misura (non solo verifica) apertura, miniature, cambio slide, salvataggio; scrive i tempi in work/perf.json.</summary>
    [Fact, Trait("Category", "Load")]
    public void Perf_200Slides_BigImages_WithinBudget()
    {
        Assert.True(File.Exists(Exe), "Compilare prima l'app: dotnet build");
        var src = Path.Combine(Env.Work, "perf-200.pptx");
        using (var mk = Process.Start(new ProcessStartInfo(Exe, $"--perf-make \"{src}\" \"{Env.CorpusPath("title-slide.pptx")}\"") { UseShellExecute = false, RedirectStandardError = true, CreateNoWindow = true })!)
        { var e = mk.StandardError.ReadToEndAsync(); Assert.True(mk.WaitForExit(10 * 60000)); Assert.True(mk.ExitCode == 0, e.Result); }
        using var p = Process.Start(new ProcessStartInfo(Exe, $"--perf \"{src}\"") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true })!;
        var so = p.StandardOutput.ReadToEndAsync(); var se = p.StandardError.ReadToEndAsync();
        Assert.True(p.WaitForExit(15 * 60000), "app non terminata"); Assert.True(p.ExitCode == 0, se.Result);
        var json = so.Result.Trim().Split((char)10).Last().Trim(); File.WriteAllText(Path.Combine(Env.Work, "perf.json"), json);
        using var doc = System.Text.Json.JsonDocument.Parse(json); var r = doc.RootElement;
        Assert.Equal(200, r.GetProperty("slides").GetInt32());
        Assert.True(r.GetProperty("openMs").GetInt64() < 10000, json); Assert.True(r.GetProperty("thumbsMs").GetInt64() < 60000, json);
        Assert.True(r.GetProperty("viewMs").GetInt64() < 1500, json); Assert.True(r.GetProperty("saveMs").GetInt64() < 20000, json); Assert.True(r.GetProperty("snapMs").GetInt64() < 8000, json);
        Assert.True(r.GetProperty("workingSetMb").GetInt64() < 2500, json);
    }
}
