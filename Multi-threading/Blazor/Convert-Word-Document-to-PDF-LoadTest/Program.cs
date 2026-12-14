using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using Syncfusion.Pdf;
using System.Diagnostics;

// Usage:
//   LoadTest generate <folder>            -> creates 10 complex Word documents
//   LoadTest run <folder> <outFolder>     -> runs the load scenarios
if (args.Length < 2) { Console.WriteLine("generate <folder> | run <folder> <out>"); return; }

if (args[0] == "generate") { ComplexDocumentFactory.GenerateAll(args[1]); return; }

string input = args[1];
string output = args[2];
Directory.CreateDirectory(output);
var files = Directory.GetFiles(input, "*.docx").OrderBy(f => f).ToList();
var contents = files.Select(File.ReadAllBytes).ToList();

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

static TimeSpan Run(List<(byte[] c, string o)> jobs)
{
    var sw = Stopwatch.StartNew();
    Task.WaitAll(jobs.Select(j => Task.Run(() => ConvertOne(j.c, j.o))).ToArray());
    return sw.Elapsed;
}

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
