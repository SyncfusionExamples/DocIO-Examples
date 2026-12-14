using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using Syncfusion.Pdf;
using System.Diagnostics;
using System.Threading.Channels;

// Usage:
//   LoadTest generate <folder>                         -> creates 10 complex Word documents
//   LoadTest single <folder> <out>                     -> per-document baseline
//   LoadTest run <folder> <out>                        -> 1/4/10 simultaneous, Task.Run (the sample's approach)
//   LoadTest strategy <name> <count> <same|diff> <folder> <out>
//        name: sequential | taskrun | parallel | semaphore | channel | threads | process | processcapped
//   LoadTest worker <docx> <pdf>                       -> internal: converts one file (used by process strategies)
if (args.Length < 2) { Console.WriteLine("see Program.cs for usage"); return; }

if (args[0] == "generate") { ComplexDocumentFactory.GenerateAll(args[1]); return; }
if (args[0] == "worker") { ConvertOne(File.ReadAllBytes(args[1]), args[2]); return; }

// Same conversion code as WordService.ConvertWordToPdf in the Blazor sample.
static void ConvertOne(byte[] content, string outputPath)
{
    using MemoryStream inputStream = new(content);
    using WordDocument document = new(inputStream, FormatType.Docx);
    using DocIORenderer renderer = new();
    using PdfDocument pdf = renderer.ConvertToPDF(document);
    using FileStream fs = new(outputPath, FileMode.Create, FileAccess.Write);
    pdf.Save(fs);
}

if (args[0] == "strategy") { await RunStrategy(args[1], int.Parse(args[2]), args[3], args[4], args[5]); return; }

string input = args[1];
string output = args[2];
Directory.CreateDirectory(output);
var files = Directory.GetFiles(input, "*.docx").OrderBy(f => f).ToList();
var contents = files.Select(File.ReadAllBytes).ToList();

// Per-document baseline: converts each document alone and reports pages.
if (args[0] == "single")
{
    ConvertOne(contents[0], Path.Combine(output, "warmup.pdf"));
    for (int i = 0; i < files.Count; i++)
    {
        string o = Path.Combine(output, $"single_{i}.pdf");
        var sw = Stopwatch.StartNew();
        ConvertOne(contents[i], o);
        int pages = System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(o, System.Text.Encoding.Latin1), @"/Type\s*/Page[^s]").Count;
        Console.WriteLine($"SINGLE|{Path.GetFileName(files[i])}|{contents[i].Length / 1024}KB|{pages} pages|{sw.Elapsed.TotalSeconds:F2}s");
    }
    return;
}

static TimeSpan Run(List<(byte[] c, string o)> jobs)
{
    var sw = Stopwatch.StartNew();
    Task.WaitAll(jobs.Select(j => Task.Run(() => ConvertOne(j.c, j.o))).ToArray());
    return sw.Elapsed;
}

// Warm-up (not measured): loads assemblies and fonts.
ConvertOne(contents[0], Path.Combine(output, "warmup.pdf"));

foreach (int n in new[] { 1, 4, 10 })
{
    var same = Enumerable.Range(0, n).Select(i => (contents[0], Path.Combine(output, $"same_{n}_{i}.pdf"))).ToList();
    var diff = Enumerable.Range(0, n).Select(i => (contents[i % contents.Count], Path.Combine(output, $"diff_{n}_{i}.pdf"))).ToList();
    var ts = Run(same);
    var td = Run(diff);
    Console.WriteLine($"RESULT|{n}|{ts.TotalSeconds:F2}|{td.TotalSeconds:F2}|WorkingSet {Process.GetCurrentProcess().WorkingSet64 / 1048576}MB");
}

// Runs one strategy in a fresh process so that peak memory is not polluted by earlier runs.
static async Task RunStrategy(string name, int count, string mode, string input, string output)
{
    Directory.CreateDirectory(output);
    var files = Directory.GetFiles(input, "*.docx").OrderBy(f => f).ToList();
    var paths = Enumerable.Range(0, count).Select(i => mode == "same" ? files[0] : files[i % files.Count]).ToList();
    var jobs = paths.Select((p, i) => (Path: p, Out: Path.Combine(output, $"{name}_{mode}_{count}_{i}.pdf"))).ToList();
    var data = paths.Distinct().ToDictionary(p => p, File.ReadAllBytes);
    int cap = Environment.ProcessorCount;

    // Warm-up (not measured) for in-process strategies.
    if (!name.StartsWith("process")) ConvertOne(data[files[0]], Path.Combine(output, "warmup.pdf"));

    var sw = Stopwatch.StartNew();
    switch (name)
    {
        case "sequential":
            foreach (var j in jobs) ConvertOne(data[j.Path], j.Out);
            break;
        case "taskrun":
            await Task.WhenAll(jobs.Select(j => Task.Run(() => ConvertOne(data[j.Path], j.Out))));
            break;
        case "parallel":
            await Parallel.ForEachAsync(jobs, new ParallelOptions { MaxDegreeOfParallelism = cap },
                (j, ct) => { ConvertOne(data[j.Path], j.Out); return ValueTask.CompletedTask; });
            break;
        case "semaphore":
        {
            using var gate = new SemaphoreSlim(cap);
            await Task.WhenAll(jobs.Select(async j =>
            {
                await gate.WaitAsync();
                try { await Task.Run(() => ConvertOne(data[j.Path], j.Out)); }
                finally { gate.Release(); }
            }));
            break;
        }
        case "channel":
        {
            var ch = Channel.CreateBounded<(string Path, string Out)>(cap);
            var workers = Enumerable.Range(0, cap).Select(_ => Task.Run(async () =>
            {
                await foreach (var j in ch.Reader.ReadAllAsync()) ConvertOne(data[j.Path], j.Out);
            })).ToArray();
            foreach (var j in jobs) await ch.Writer.WriteAsync(j);
            ch.Writer.Complete();
            await Task.WhenAll(workers);
            break;
        }
        case "threads":
        {
            var threads = jobs.Select(j => new Thread(() => ConvertOne(data[j.Path], j.Out))).ToList();
            threads.ForEach(t => t.Start());
            threads.ForEach(t => t.Join());
            break;
        }
        case "process":
        case "processcapped":
        {
            using var gate = new SemaphoreSlim(name == "process" ? count : cap);
            string dll = typeof(Program).Assembly.Location;
            await Task.WhenAll(jobs.Select(async j =>
            {
                await gate.WaitAsync();
                try
                {
                    var psi = new ProcessStartInfo("dotnet", $"\"{dll}\" worker \"{j.Path}\" \"{j.Out}\"") { RedirectStandardError = true };
                    using var p = Process.Start(psi)!;
                    await p.WaitForExitAsync();
                    if (p.ExitCode != 0) throw new Exception("worker failed: " + await p.StandardError.ReadToEndAsync());
                }
                finally { gate.Release(); }
            }));
            break;
        }
        default: throw new ArgumentException("unknown strategy " + name);
    }
    sw.Stop();
    string peak = name.StartsWith("process") ? "n/a" : $"{Process.GetCurrentProcess().PeakWorkingSet64 / 1048576}";
    Console.WriteLine($"STRAT|{name}|{mode}|{count}|{sw.Elapsed.TotalSeconds:F2}|{peak}");
}
