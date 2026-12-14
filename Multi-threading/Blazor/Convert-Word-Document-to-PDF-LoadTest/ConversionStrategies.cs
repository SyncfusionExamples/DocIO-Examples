using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using Syncfusion.Pdf;
using System.Threading.Channels;

public enum ConversionStrategy { TaskRun, Parallel, Semaphore, Channel, Threads }

public static class ConversionStrategies
{
    // Converts one Word document to PDF. AutoDetectComplexScript is required so that
    // Hindi (Devanagari) text is shaped correctly.
    // beforeRender lets the caller change the document first (for example run a mail merge).
    public static void ConvertOne(byte[] content, string outputPath, Action<WordDocument>? beforeRender = null)
    {
        using MemoryStream inputStream = new(content);
        using WordDocument document = new(inputStream, FormatType.Docx);
        beforeRender?.Invoke(document);

        // Raised only when a font is not installed (for example Mangal on Linux).
        document.FontSettings.SubstituteFont += (_, e) =>
        {
            if (e.OriginalFontName == "Mangal") e.AlternateFontName = "Noto Sans Devanagari";
        };
        using DocIORenderer renderer = new();
        renderer.Settings.AutoDetectComplexScript = true;
        using PdfDocument pdf = renderer.ConvertToPDF(document);
        using FileStream fs = new(outputPath, FileMode.Create, FileAccess.Write);
        pdf.Save(fs);
    }

    public static string DisplayName(ConversionStrategy strategy) => strategy switch
    {
        ConversionStrategy.TaskRun => "Task.Run + WhenAll",
        ConversionStrategy.Parallel => "Parallel.ForEachAsync (limited)",
        ConversionStrategy.Semaphore => "SemaphoreSlim (limited)",
        ConversionStrategy.Channel => "Channel workers (limited)",
        _ => "Thread objects"
    };

    // True when the approach limits how many conversions run at once.
    public static bool IsLimited(ConversionStrategy strategy) =>
        strategy is ConversionStrategy.Parallel or ConversionStrategy.Semaphore or ConversionStrategy.Channel;

    // maxConcurrency is used only by the limited approaches (Parallel, Semaphore, Channel).
    public static async Task RunAsync(ConversionStrategy strategy, IReadOnlyList<(byte[] Content, string OutputPath)> jobs, int maxConcurrency)
    {
        maxConcurrency = Math.Max(1, maxConcurrency);
        switch (strategy)
        {
            case ConversionStrategy.TaskRun:
                await Task.WhenAll(jobs.Select(j => Task.Run(() => ConvertOne(j.Content, j.OutputPath))));
                break;

            case ConversionStrategy.Parallel:
                await Parallel.ForEachAsync(jobs, new ParallelOptions { MaxDegreeOfParallelism = maxConcurrency },
                    (j, _) => { ConvertOne(j.Content, j.OutputPath); return ValueTask.CompletedTask; });
                break;

            case ConversionStrategy.Semaphore:
            {
                using var gate = new SemaphoreSlim(maxConcurrency);
                await Task.WhenAll(jobs.Select(async j =>
                {
                    await gate.WaitAsync();
                    try { await Task.Run(() => ConvertOne(j.Content, j.OutputPath)); }
                    finally { gate.Release(); }
                }));
                break;
            }

            case ConversionStrategy.Channel:
            {
                var channel = Channel.CreateBounded<(byte[] Content, string OutputPath)>(maxConcurrency);
                var workers = Enumerable.Range(0, maxConcurrency).Select(_ => Task.Run(async () =>
                {
                    await foreach (var j in channel.Reader.ReadAllAsync()) ConvertOne(j.Content, j.OutputPath);
                })).ToArray();
                foreach (var j in jobs) await channel.Writer.WriteAsync(j);
                channel.Writer.Complete();
                await Task.WhenAll(workers);
                break;
            }

            default:
            {
                var threads = jobs.Select(j => new Thread(() => ConvertOne(j.Content, j.OutputPath))).ToList();
                threads.ForEach(t => t.Start());
                await Task.Run(() => threads.ForEach(t => t.Join()));
                break;
            }
        }
    }
}
