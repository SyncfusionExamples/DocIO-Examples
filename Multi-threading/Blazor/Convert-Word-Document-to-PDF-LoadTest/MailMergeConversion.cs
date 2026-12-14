// Mail merges the same template many times at the same time and converts each result to PDF.
// A SemaphoreSlim limits how many run at once.
public static class MailMergeConversion
{
    public static async Task RunAsync(byte[] template, IReadOnlyList<string> outputPaths, int maxConcurrency)
    {
        using var gate = new SemaphoreSlim(Math.Max(1, maxConcurrency));
        await Task.WhenAll(outputPaths.Select(async (path, index) =>
        {
            await gate.WaitAsync();
            try
            {
                await Task.Run(() => ConversionStrategies.ConvertOne(template, path, doc => LoanTemplate.Merge(doc, index)));
            }
            finally { gate.Release(); }
        }));
    }
}
