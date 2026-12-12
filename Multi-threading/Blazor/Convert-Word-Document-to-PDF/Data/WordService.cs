using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using Syncfusion.Pdf;
using System.Diagnostics;

namespace Convert_Word_Document_to_PDF.Data
{
    public record ConversionResult(IReadOnlyList<string> OutputFiles, TimeSpan Elapsed);

    public class WordService
    {
        private readonly string _outputFolder;

        public WordService(IWebHostEnvironment environment)
        {
            _outputFolder = Path.Combine(environment.WebRootPath, "Output");
        }

        // Converts one document the requested number of times, all at the same time.
        public Task<ConversionResult> ConvertSingleAsync(
            string fileName,
            byte[] content,
            int occurrences)
        {
            string baseName = Path.GetFileNameWithoutExtension(fileName);

            List<(string OutputName, byte[] Content)> jobs = Enumerable.Range(1, occurrences)
                .Select(i => ($"{baseName}_{i}.pdf", content))
                .ToList();

            return ConvertAllAsync(jobs);
        }

        // Converts every document in the selected folder at the same time.
        public Task<ConversionResult> ConvertMultipleAsync(
            IEnumerable<(string FileName, byte[] Content)> documents)
        {
            List<(string OutputName, byte[] Content)> jobs = documents
                .Select(d => (Path.GetFileNameWithoutExtension(d.FileName) + ".pdf", d.Content))
                .ToList();

            return ConvertAllAsync(jobs);
        }

        private async Task<ConversionResult> ConvertAllAsync(
            List<(string OutputName, byte[] Content)> jobs)
        {
            Directory.CreateDirectory(_outputFolder);

            Stopwatch stopwatch = Stopwatch.StartNew();

            // Start every conversion on its own thread-pool thread.
            Task[] tasks = jobs
                .Select(job => Task.Run(() => ConvertWordToPdf(
                    job.Content,
                    Path.Combine(_outputFolder, job.OutputName))))
                .ToArray();

            await Task.WhenAll(tasks);

            stopwatch.Stop();

            return new ConversionResult(
                jobs.Select(job => job.OutputName).ToList(),
                stopwatch.Elapsed);
        }

        public void ConvertWordToPdf(byte[] content, string outputPath)
        {
            using MemoryStream inputStream = new MemoryStream(content);
            using WordDocument document = new WordDocument(inputStream, FormatType.Docx);
            using DocIORenderer renderer = new DocIORenderer();
            using PdfDocument pdfDocument = renderer.ConvertToPDF(document);
            using FileStream outputStream = new FileStream(outputPath, FileMode.Create, FileAccess.Write);

            pdfDocument.Save(outputStream);
        }
    }
}
