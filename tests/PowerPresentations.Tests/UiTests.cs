using System.Diagnostics;
using System.Text.Json;

namespace PowerPresentations.Tests;

/// <summary>Prove sulla UI reale (WPF) avviata come processo: UI Automation, input reale del mouse/tastiera, screenshot. Solo processi PowerPresentations.App avviati dal test.</summary>
/// <summary>Blocco condiviso con le altre app: chi ha ui.lock può usare mouse e tastiera reali. Una cartella più vecchia di 20 minuti è abbandonata.</summary>
public sealed class UiLockFixture : IDisposable
{
    const string Lock = @"C:\dev\_office-ref\ui.lock";
    readonly bool _own;
    public UiLockFixture()
    {
        var deadline = DateTime.UtcNow.AddMinutes(45);
        while (true)
        {
            // controllo+creazione atomici fra processi (anche altre app della suite): Mutex di sistema tenuto solo qui
            using (var m = new Mutex(false, @"Global\PowerSuiteUiLock"))
            {
                bool got; try { got = m.WaitOne(TimeSpan.FromSeconds(30)); } catch (AbandonedMutexException) { got = true; }
                if (got)
                {
                    try
                    {
                        try { if (Directory.Exists(Lock) && DateTime.UtcNow - Directory.GetCreationTimeUtc(Lock) > TimeSpan.FromMinutes(20)) Directory.Delete(Lock); } catch (IOException) { }   // blocco abbandonato
                        try { if (!Directory.Exists(Lock)) { Directory.CreateDirectory(Lock); _own = true; return; } } catch (IOException) { }
                    }
                    finally { m.ReleaseMutex(); }
                }
            }
            if (DateTime.UtcNow > deadline) throw new TimeoutException("Blocco UI non ottenuto: un'altra app sta usando mouse e tastiera.");
            Thread.Sleep(5000);
        }
    }
    public void Dispose() { if (_own) { try { Directory.Delete(Lock); } catch (IOException) { } } }
}

[Collection("Desktop"), Trait("Category", "Ui")]
public class UiTests : IClassFixture<UiLockFixture>
{
    public UiTests(UiLockFixture _) { }

    static string Run(string script, string args, int timeoutMs = 120000)
    {
        var exe = Path.Combine(Env.Repo, "src", "PowerPresentations.App", "bin", "Debug", "net10.0-windows", "PowerPresentations.App.exe");
        Assert.True(File.Exists(exe), "Compilare prima l'app: dotnet build");
        using var p = Process.Start(new ProcessStartInfo("powershell", $"-NoProfile -ExecutionPolicy Bypass -File \"{Path.Combine(Env.Tools, script)}\" {args}") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true })!;
        var so = p.StandardOutput.ReadToEndAsync(); var se = p.StandardError.ReadToEndAsync();
        if (!p.WaitForExit(timeoutMs)) { try { p.Kill(true); } catch (InvalidOperationException) { } Assert.Fail("script UI non terminato: " + script); }
        Assert.True(p.ExitCode == 0, se.Result + so.Result);
        return so.Result;
    }

    [Fact]
    public void RealWindow_Transition_Duplicate_DragReorder_Save_Fullscreen_Show()
    {
        var shots = Directory.CreateDirectory(Path.Combine(Env.Work, "ui")).FullName;
        var json = Run("ui-smoke.ps1", $"-Shots \"{shots}\"").Trim().Split('\n').Last().Trim();
        using var d = JsonDocument.Parse(json); var r = d.RootElement;
        Assert.Equal(4, r.GetProperty("thumbnails").GetInt32());                                  // duplica
        Assert.Equal(4, r.GetProperty("savedSlideCount").GetInt32());                             // salvato con Ctrl+S
        Assert.Equal("Piano trimestrale | Obiettivi | Piano trimestrale | Risultati", r.GetProperty("savedTitles").GetString()); // drag & drop reale: copia davanti, originale spostata in 3ª
        Assert.Equal("True,False,True,True", r.GetProperty("savedFade").GetString());             // transizione applicata dal clic e copiata dalla duplicazione
        Assert.True(r.GetProperty("showWindow").GetBoolean());                                    // F5: finestra "Presentazione"
        Assert.Matches(@"^\d{3,}x\d{3,}$", r.GetProperty("showSize").GetString()!); // dimensione della finestra di presentazione (a schermo intero: pari allo schermo principale)
        Assert.True(r.GetProperty("closed").GetBoolean());                                        // chiusura senza dialoghi: documento non sporco dopo il salvataggio
        Assert.True(new FileInfo(Path.Combine(shots, "app-schermo-intero-reale-2.png")).Length > 5000);
    }

    [Fact]
    public void PowersTab_RealClickTogglesTheme_PersistsAcrossRestart_CorruptSettingsDoNotCrash()
    {
        var shots = Directory.CreateDirectory(Path.Combine(Env.Work, "ui-powers")).FullName;
        var json = Run("ui-powers.ps1", $"-Shots \"{shots}\"").Trim().Split((char)10).Last().Trim();
        using var d = JsonDocument.Parse(json); var r = d.RootElement;
        Assert.True(r.GetProperty("defaultDarkInFile").GetBoolean());                          // prima apertura: nessun file, tema scuro
        Assert.Contains("\"Dark\":false", r.GetProperty("settingsAfterToggle").GetString());   // clic reale sull'interruttore -> salvato
        Assert.True(r.GetProperty("restartLuminance").GetInt32() > 180);                       // riavvio: parte chiaro
        Assert.Equal(0, r.GetProperty("corruptExit").GetInt32());                              // file corrotto: nessun crash
        Assert.True(r.GetProperty("corruptLuminance").GetInt32() < 60);                        // e si torna al tema scuro predefinito
        Assert.True(new FileInfo(Path.Combine(shots, "powers-scuro.png")).Length > 5000 && new FileInfo(Path.Combine(shots, "powers-chiaro.png")).Length > 5000);
    }

    static string Sha(string f) => Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(f)));

    [Theory]
    [InlineData("fade", null)] [InlineData("push", "l")] [InlineData("wipe", "r")] [InlineData("cover", "u")] [InlineData("pull", "l")]
    public void TransitionPlayback_ShowsAnIntermediateFrame(string kind, string? dir)
    {
        var f = Env.Copy("mixed-realistic-1.pptx", "-play-" + kind);
        using (var d = Core.PptxDocument.Open(f)) { d.SetTransition(1, kind, dir, "slow"); d.SaveAs(f); }
        var prefix = Path.Combine(Env.Work, "play-" + kind);
        var exe = Path.Combine(Env.Repo, "src", "PowerPresentations.App", "bin", "Debug", "net10.0-windows", "PowerPresentations.App.exe");
        using var p = Process.Start(new ProcessStartInfo(exe, $"--transition-frames \"{f}\" 1 \"{prefix}\"") { UseShellExecute = false })!;
        Assert.True(p.WaitForExit(60000), "app non terminata"); Assert.Equal(0, p.ExitCode);
        string a = Sha(prefix + "-0-prima.png"), m = Sha(prefix + "-1-meta.png"), z = Sha(prefix + "-2-dopo.png");
        Assert.NotEqual(a, z);   // la slide cambia
        Assert.NotEqual(m, a);   // a metà animazione il fotogramma non è più la slide di partenza
        Assert.NotEqual(m, z);   // e non è ancora quella di arrivo: la transizione viene davvero riprodotta
    }

    [Fact]
    public void RealInput_UndoRedo_Buttons_And_CtrlZY_FileTab_CloseAsksToSave()
    {
        var json = Run("ui-undo.ps1", "").Trim().Split((char)10).Last().Trim();
        using var d = JsonDocument.Parse(json); var r = d.RootElement;
        Assert.Equal(4, r.GetProperty("afterDuplicate").GetInt32());
        Assert.Equal(3, r.GetProperty("afterUndo").GetInt32());                 // pulsante Annulla
        Assert.Equal(4, r.GetProperty("afterRedo").GetInt32());                 // pulsante Ripristina
        Assert.True(r.GetProperty("backstage").GetBoolean());                   // scheda File a tutta pagina
        Assert.Equal(3, r.GetProperty("afterCtrlZ").GetInt32());                // Ctrl+Z
        Assert.Equal(4, r.GetProperty("afterCtrlY").GetInt32());                // Ctrl+Y dopo Ctrl+Z (il fuoco non va perso)
        Assert.True(r.GetProperty("dialogShown").GetBoolean());                 // documento modificato: chiedere se salvare
        Assert.True(r.GetProperty("closed").GetBoolean());                      // risposta No: l'app si chiude
    }

    [Fact]
    public void WindowResize_CompactsRibbon_AndMaximizeButtonFollowsState_UiaOnly()
    {
        var shots = Directory.CreateDirectory(Path.Combine(Env.Work, "ui-resize")).FullName;
        var json = Run("ui-resize.ps1", $"-Shots \"{shots}\"").Trim().Split((char)10).Last().Trim();
        using var d = JsonDocument.Parse(json); var r = d.RootElement;
        Assert.Equal("Ingrandisci", r.GetProperty("maxNameNormal").GetString());                 // finestra: si può ingrandire
        Assert.Contains("Ripristina gi", r.GetProperty("maxNameMaximized").GetString());          // ingrandita: si può ripristinare
        Assert.Equal("Ingrandisci", r.GetProperty("maxNameBack").GetString());
        foreach (var n in new[] { "massimizzata", "1100", "800", "640" }) Assert.True(new FileInfo(Path.Combine(shots, $"resize-{n}.png")).Length > 8000, n);
        Assert.True(r.GetProperty("overflowButton").GetBoolean());                               // a 800 px compare "Altri comandi"
        Assert.Equal("Seleziona,Trova e sostituisci", r.GetProperty("overflowItems").GetString());   // il gruppo che non ci sta finisce nel menu
        Assert.StartsWith("800x", r.GetProperty("w640").GetString());                            // larghezza minima raggiunta (640 DIP a scala 125%)
    }

    [Fact]
    public void PresentationAndPresenterWindows_Render()
    {
        var o = Path.Combine(Env.Work, "ui-present.png");
        Run("screenshot.ps1", $"-File \"{Env.CorpusPath("notes-speaker.pptx")}\" -Out \"{o}\" -Mode present");
        Assert.True(new FileInfo(Path.Combine(Env.Work, "ui-present-presentazione.png")).Length > 5000);
        Assert.True(new FileInfo(Path.Combine(Env.Work, "ui-present-relatore.png")).Length > 5000);
    }

    [Fact]
    public void MainWindow_RendersCorpusFile_AndSlideSorterView()
    {
        Run("screenshot.ps1", $"-File \"{Env.CorpusPath("layouts-all.pptx")}\" -Out \"{Path.Combine(Env.Work, "ui-sorter.png")}\" -Mode sorter");
        Assert.True(new FileInfo(Path.Combine(Env.Work, "ui-sorter.png")).Length > 10000);
    }

    [Fact]
    public void RealInput_Commands_Clipboard_FindReplace_Bullets_Link_Grid_ApplyAll()
    {
        var work = Directory.CreateDirectory(Path.Combine(Env.Work, "ui-cmd")).FullName;
        string find, repl = "Progetto"; int n;
        using (var d = Core.PptxDocument.Open(Env.CorpusPath("mixed-realistic-1.pptx")))
        {
            n = d.ShapeIds(0).Count; Assert.True(n >= 2);
            find = new Core.Rendering.SlideRenderer(d).Render(0).Items.OfType<Core.Rendering.TextItem>().First().Text.Split(' ')[0];
        }
        var json = Run("ui-commands.ps1", $"-Find \"{find}\" -Repl \"{repl}\" -Work \"{work}\"", 240000).Trim().Split((char)10).Last().Trim();
        using var j = JsonDocument.Parse(json); var r = j.RootElement;
        Assert.False(r.TryGetProperty("error", out var err), json + " :: " + err);
        Assert.Contains("forme selezionate", r.GetProperty("afterSelectAll").GetString());                       // Ctrl+A reale
        int Shapes(string f) { using var d = Core.PptxDocument.Open(Path.Combine(work, f)); return d.ShapeIds(0).Count; }
        Assert.Equal(2 * n, Shapes("pasted.pptx"));                                                              // Ctrl+C, Ctrl+V
        Assert.Equal(n, Shapes("undone.pptx"));                                                                  // Ctrl+Z: un solo annulla
        Assert.Equal(0, Shapes("cut.pptx")); Assert.Equal(n, Shapes("cutpasted.pptx"));                          // Ctrl+X, Ctrl+V
        using (var d = Core.PptxDocument.Open(Path.Combine(work, "replaced.pptx")))
        {
            var all = string.Join("|", Enumerable.Range(0, d.Slides.Count).SelectMany(i => d.ShapeIds(i).Select(id => d.GetShapeText(i, id))));
            Assert.DoesNotContain(find, all); Assert.Contains(repl, all);                                        // Trova e sostituisci
        }
        using (var d = Core.PptxDocument.Open(Path.Combine(work, "shape.pptx")))
        {
            int first = d.ShapeIds(0)[0];
            Assert.Equal("bullet", d.GetBullet(0, first)); Assert.Equal("https://example.org/ui", d.GetHyperlink(0, first));   // Seleziona, Elenco puntato, Collegamento
        }
        foreach (var k in new[] { "Griglia", "Righello" }) { Assert.True(r.GetProperty(k + "-enabled").GetBoolean()); Assert.True(r.GetProperty(k + "-on").GetBoolean()); }
        using (var d = Core.PptxDocument.Open(Path.Combine(work, "trans.pptx"))) for (int i = 0; i < d.Slides.Count; i++) Assert.Equal("fade", d.GetTransition(i).Kind);   // Applica a tutte
        Assert.True(r.GetProperty("videoEnabled").GetBoolean());
        Assert.False(r.GetProperty("iconsPresent").GetBoolean()); Assert.False(r.GetProperty("registraPresent").GetBoolean());   // Icone e Registra tolti dal ribbon
    }

    [Fact]
    public void RealInput_CommentsPane_ListEditDelete_OneCtrlZ_SlideSwitch()
    {
        var work = Directory.CreateDirectory(Path.Combine(Env.Work, "ui-comments")).FullName; var shots = Directory.CreateDirectory(Path.Combine(work, "shots")).FullName;
        var src = Path.Combine(work, "in.pptx");
        using (var d = Core.PptxDocument.Open(Env.CorpusPath("mixed-realistic-1.pptx"))) { d.AddComment(0, "Primo"); d.AddComment(0, "Secondo"); CommentEditTests.AddReply(d, 0, "0", "Risposta"); d.SaveAs(src); }
        var orig = PptxComments(src);
        var json = Run("ui-comments.ps1", $"-Src \"{src}\" -Work \"{work}\" -Shots \"{shots}\"", 240000).Trim().Split((char)10).Last().Trim();
        using var j = JsonDocument.Parse(json); var r = j.RootElement;
        Assert.False(r.TryGetProperty("error", out var err), json + " :: " + err);
        Assert.False(r.GetProperty("paneBefore").GetBoolean());                                   // riquadro chiuso all'avvio
        Assert.Equal(3, r.GetProperty("listedButtons").GetInt32());                               // Commento apre il riquadro: commento, risposta, commento
        foreach (var t in new[] { "Primo", "Risposta", "Secondo", "Autore" }) Assert.Contains(t, r.GetProperty("listedTexts").GetString());
        var ed = PptxComments(Path.Combine(work, "edited.pptx"));                                 // Modifica con clic e tastiera reali
        Assert.Equal(new[] { "Primo", "Risposta", "Secondo modificato" }, ed.Select(c => c.Text));
        Assert.Equal(orig.Select(c => (c.Author, c.Created, c.Id)), ed.Select(c => (c.Author, c.Created, c.Id)));   // autore e data originali
        Assert.True(r.GetProperty("confirmShown").GetBoolean());                                  // conferma perché ha una risposta
        Assert.Equal(1, r.GetProperty("afterDeleteButtons").GetInt32());
        Assert.Equal(new[] { "Secondo modificato" }, PptxComments(Path.Combine(work, "deleted.pptx")).Select(c => c.Text));   // commento e risposta spariti
        Assert.Equal(3, r.GetProperty("afterUndoButtons").GetInt32());                            // un solo Ctrl+Z
        Assert.Equal(new[] { "Primo", "Risposta", "Secondo modificato" }, PptxComments(Path.Combine(work, "undone.pptx")).Select(c => c.Text));
        Assert.Equal(0, r.GetProperty("otherSlideButtons").GetInt32());                           // altra slide: il riquadro si aggiorna
        Assert.Contains("Nessun commento", r.GetProperty("otherSlideTexts").GetString());
        Assert.Equal(3, r.GetProperty("backButtons").GetInt32());
        foreach (var n in new[] { "commenti-riquadro", "commenti-dopo-elimina", "commenti-altra-slide" }) Assert.True(new FileInfo(Path.Combine(shots, n + ".png")).Length > 8000, n);
    }

    static IReadOnlyList<Core.CommentInfo> PptxComments(string f) { using var d = Core.PptxDocument.Open(f); return d.GetComments(0); }

    static void BuildSession(string work)
    {
        // senza diapositive: stesso file con l'elenco delle slide vuoto
        var nosl = Path.Combine(work, "nosl.pptx"); File.Copy(Env.CorpusPath("title-slide.pptx"), nosl, true);
        using (var z = System.IO.Compression.ZipFile.Open(nosl, System.IO.Compression.ZipArchiveMode.Update))
        {
            var e = z.GetEntry("ppt/presentation.xml")!; string x; using (var r = new StreamReader(e.Open())) x = r.ReadToEnd(); e.Delete();
            using var w = new StreamWriter(z.CreateEntry("ppt/presentation.xml").Open(), new System.Text.UTF8Encoding(false)); w.Write(System.Text.RegularExpressions.Regex.Replace(x, "<p:sldId [^>]*/>", ""));
        }
        object P(double x, double y) => new { x, y };
        using (var d = Core.PptxDocument.Open(Env.CorpusPath("title-slide.pptx")))
        {
            var (sw, sh) = d.SlideSize;
            int rot = d.AddShape(0, "rect", 150, 200, 300, 40);
            d.Slides[0].Slide!.Descendants<DocumentFormat.OpenXml.Presentation.Shape>().First(q => q.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id!.Value == (uint)rot).ShapeProperties!.Transform2D!.Rotation = 2700000;   // 45 gradi
            var clip = new Core.ShapeClip(); clip.Shapes.Add("<p:cxnSp xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><p:nvCxnSpPr><p:cNvPr id=\"2\" name=\"Linea\"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x=\"1270000\" y=\"4064000\"/><a:ext cx=\"2540000\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln></p:spPr></p:cxnSp>");
            int line = d.PasteShapes(0, clip)[0];
            int tb = d.AddTextBox(0, 500, 100, 200, 50, "x"); d.SetShapeText(0, tb, "riga unoriga due");
            d.SaveAs(Path.Combine(work, "s1.pptx"));
            var lb = new Core.Rendering.SlideRenderer(d).Render(0).Hits.First(h => h.Id == line).Box; var tbb = new Core.Rendering.SlideRenderer(d).Render(0).Hits.First(h => h.Id == tb).Box;
            using var g = Core.PptxDocument.Open(Env.CorpusPath("group-shapes.pptx"));
            int gid = g.ShapeIds(0).First(i => g.ShapeLabel(0, i).StartsWith("Gruppo") || g.ShapeLabel(0, i).StartsWith("Group"));
            g.SetShapeText(0, g.GroupChildIds(0, gid).First(c => g.TextBodies(0, c).Count > 0), "nel gruppo");
            g.SaveAs(Path.Combine(work, "g.pptx"));
            var gb = new Core.Rendering.SlideRenderer(g).Render(0).Hits.First(h => h.Id == gid).Box; var (gw, gh) = g.SlideSize;
            File.WriteAllText(Path.Combine(work, "layout.json"), JsonSerializer.Serialize(new { w = sw, h = sh, rotId = rot, lineId = line, tbId = tb,
                rotAlong = P(300 + 100 * Math.Cos(Math.PI / 4), 220 + 100 * Math.Sin(Math.PI / 4)), rotAcross = P(400, 220),
                line = new { x = lb.X, y = lb.Y, w = lb.W }, text = new { x = tbb.X, y = tbb.Y, h = tbb.H }, group = new { cx = gb.X + gb.W / 2, cy = gb.Y + gb.H / 2 }, gw, gh, gsz = new Core.Rendering.SlideRenderer(g).Render(0).Items.OfType<Core.Rendering.TextItem>().First(t => t.Text.Contains("nel")).Size }));
        }
    }

    [Fact]
    public void RealInput_Session_NoSlides_RotatedHit_ThinLine_SoftBreak_Undo_Group()
    {
        var work = Directory.CreateDirectory(Path.Combine(Env.Work, "ui-session")).FullName; var shots = Directory.CreateDirectory(Path.Combine(work, "shots")).FullName;
        BuildSession(work);
        var json = Run("ui-session.ps1", $"-Work \"{work}\" -Shots \"{shots}\"", 300000).Trim().Split((char)10).Last().Trim();
        using var d = JsonDocument.Parse(json); var r = d.RootElement;
        Assert.False(r.TryGetProperty("error", out var err), json + " :: " + err);
        var lay = JsonDocument.Parse(File.ReadAllText(Path.Combine(work, "layout.json"))).RootElement; int rot = lay.GetProperty("rotId").GetInt32(), line = lay.GetProperty("lineId").GetInt32();
        Assert.False(r.GetProperty("noSlIcone").GetBoolean()); Assert.False(r.GetProperty("noSlRegistra").GetBoolean());
        Assert.Contains("non ha diapositive", r.GetProperty("noSlStatusRibbon").GetString()); Assert.True(r.GetProperty("noSlAlive").GetBoolean());   // nessuna eccezione con 0 slide
        Assert.EndsWith("forma " + rot, r.GetProperty("rotAlong").GetString());                       // clic dentro la forma ruotata
        Assert.DoesNotContain("forma " + rot, r.GetProperty("rotAcross").GetString());                // clic nel riquadro non ruotato ma fuori dalla forma
        Assert.EndsWith("forma " + line, r.GetProperty("line").GetString());                          // linea sottile
        Assert.True(r.GetProperty("lineXml").GetBoolean()); Assert.True(r.GetProperty("textBr").GetBoolean()); Assert.True(r.GetProperty("insertUndo").GetBoolean());
        Assert.Contains("forma ", r.GetProperty("groupSel").GetString()); Assert.True(r.GetProperty("groupMoved").GetBoolean(), r.GetProperty("groupXs").GetString()); Assert.True(r.GetProperty("groupFmt").GetBoolean());
        double dx = r.GetProperty("groupDx").GetDouble(), exp = r.GetProperty("groupDxExp").GetDouble();
        Assert.InRange(dx, exp * 0.85, exp * 1.15);                                                   // spostamento ≈ trascinamento (nessun evento doppio)
        Assert.Equal("riga dueZ", r.GetProperty("textVal").GetString());                              // una sola Z digitata
        Assert.Equal((int)(Math.Round(lay.GetProperty("gsz").GetDouble()) + 2) * 100, r.GetProperty("groupSz").GetInt32());   // un solo A+
    }

    [Fact]
    public void RealInput_Arrange_GroupUngroup_ZOrder_Align()
    {
        var work = Directory.CreateDirectory(Path.Combine(Env.Work, "ui-arrange")).FullName; var shots = Directory.CreateDirectory(Path.Combine(work, "shots")).FullName;
        int a, b, c; double sw, sh;
        using (var d = Core.PptxDocument.Open(Env.CorpusPath("title-slide.pptx")))
        {
            (sw, sh) = d.SlideSize; a = d.AddShape(0, "rect", 100, 440, 80, 60); b = d.AddShape(0, "ellipse", 300, 420, 80, 60); c = d.AddShape(0, "rect", 500, 460, 80, 60);
            d.SaveAs(Path.Combine(work, "arr.pptx"));
        }
        object P(double x, double y) => new { x, y };
        File.Copy(Env.CorpusPath("group-shapes.pptx"), Path.Combine(work, "grp.pptx"), true); double gw, gh; using (var gd = Core.PptxDocument.Open(Path.Combine(work, "grp.pptx"))) (gw, gh) = gd.SlideSize;
        File.WriteAllText(Path.Combine(work, "layout.json"), JsonSerializer.Serialize(new { w = sw, h = sh, gw, gh, aId = a, bId = b, cId = c, a = P(140, 470), b = P(340, 450), c = P(540, 490), g1 = P(475, 250) }));
        var json = Run("ui-arrange.ps1", $"-Work \"{work}\" -Shots \"{shots}\"", 300000).Trim().Split((char)10).Last().Trim();
        using var doc = JsonDocument.Parse(json); var r = doc.RootElement;
        Assert.False(r.TryGetProperty("error", out var err), json + " :: " + err);
        Assert.True(r.GetProperty("grouped").GetBoolean()); Assert.True(r.GetProperty("ungrouped").GetBoolean());
        Assert.True(r.GetProperty("frontLast").GetBoolean()); Assert.True(r.GetProperty("backFirst").GetBoolean());
        var xs = r.GetProperty("leftXs").GetString()!.Split(',').Select(long.Parse).ToList();
        Assert.Equal(3, xs.Count); Assert.All(xs, x => Assert.Equal(100L * 12700, x));   // allineate al bordo sinistro della selezione (100 pt)
        Assert.EndsWith("forma 2", r.GetProperty("enterSel").GetString());                          // doppio clic su un gruppo selezionato: seleziona il figlio sotto il cursore
        double kdx = r.GetProperty("kidDx").GetDouble(), kexp = r.GetProperty("kidDxExp").GetDouble(); Assert.InRange(kdx, kexp * 0.85, kexp * 1.15);   // il figlio si sposta come il mouse
        Assert.Equal(r.GetProperty("kid2X0").GetInt64(), r.GetProperty("kid2X1").GetInt64());      // l'altro figlio non si muove
        Assert.EndsWith("forma 4", r.GetProperty("exitSel").GetString());                           // Esc: torna al gruppo (id 4)
    }
}
