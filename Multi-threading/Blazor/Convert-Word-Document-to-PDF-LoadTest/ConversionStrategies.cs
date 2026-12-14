using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using Syncfusion.Pdf;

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

    // Converts all jobs at the same time. A SemaphoreSlim limits how many run at once.
    public static async Task RunAsync(IReadOnlyList<(byte[] Content, string OutputPath)> jobs, int maxConcurrency)
    {
        using var gate = new SemaphoreSlim(Math.Max(1, maxConcurrency));
        await Task.WhenAll(jobs.Select(async j =>
        {
            await gate.WaitAsync();
            try { await Task.Run(() => ConvertOne(j.Content, j.OutputPath)); }
            finally { gate.Release(); }
        }));
    }
}
