using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using Syncfusion.Pdf;
using System.Diagnostics;

namespace Convert_Word_Document_to_PDF.Data
{
    public class WordService
    {
        private readonly IWebHostEnvironment _environment;

        public WordService(IWebHostEnvironment environment)
        {
            _environment = environment;
        }

        public async Task<string> RunLoadTest(int concurrentCount)
        {
            if (concurrentCount < 1)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(concurrentCount),
                    "Concurrent count must be greater than zero.");
            }

            string inputPath = Path.Combine(
                _environment.WebRootPath,
                "Template.docx");

            string outputFolder = Path.Combine(
                _environment.WebRootPath,
                "Output");

            Directory.CreateDirectory(outputFolder);

            Stopwatch stopwatch = Stopwatch.StartNew();

            // Start all conversions concurrently.
            Task[] tasks = Enumerable.Range(1, concurrentCount)
                .Select(i => Task.Run(() =>
                {
                    string outputPath = Path.Combine(
                        outputFolder,
                        $"Output_{concurrentCount}_{i}.pdf");

                    ConvertWordToPdf(inputPath, outputPath);
                }))
                .ToArray();

            // Wait for all conversions to complete.
            await Task.WhenAll(tasks);

            stopwatch.Stop();

            TimeSpan elapsed = stopwatch.Elapsed;

            return $"Concurrent conversions: {concurrentCount}\n" +
                   $"Total execution time: " +
                   $"{(int)elapsed.TotalMinutes} min " +
                   $"{elapsed.Seconds} sec " +
                   $"{elapsed.Milliseconds} ms";
        }

        public void ConvertWordToPdf(
            string inputPath,
            string outputPath)
        {
            // Open the Word document.
            using (FileStream inputStream = new FileStream(
                inputPath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.Read))
            using (WordDocument document = new WordDocument(
                inputStream,
                FormatType.Docx))
            using (DocIORenderer renderer = new DocIORenderer())
            {
                // Convert Word document to PDF.
                using (PdfDocument pdfDocument =
                    renderer.ConvertToPDF(document))
                {
                    // Save the PDF document.
                    using (FileStream outputStream = new FileStream(
                        outputPath,
                        FileMode.Create,
                        FileAccess.Write))
                    {
                        pdfDocument.Save(outputStream);
                    }
                }
            }
        }
    }
}