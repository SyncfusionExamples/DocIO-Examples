namespace LoadTest.Services;

// Creates the 10 complex sample documents (with Hindi text) on first use and keeps them on disk.
public class DocumentStore
{
    private const int ExpectedCount = 10;
    private readonly string _folder;
    private readonly SemaphoreSlim _lock = new(1, 1);

    public DocumentStore(IWebHostEnvironment environment)
    {
        _folder = Path.Combine(environment.ContentRootPath, "App_Data", "Documents");
    }

    public async Task<IReadOnlyList<string>> GetDocumentPathsAsync(bool regenerate = false)
    {
        await _lock.WaitAsync();
        try
        {
            if (regenerate && Directory.Exists(_folder)) Directory.Delete(_folder, true);
            if (!Directory.Exists(_folder) || Directory.GetFiles(_folder, "*.docx").Length < ExpectedCount)
                await Task.Run(() => ComplexDocumentFactory.GenerateAll(_folder));
            return Directory.GetFiles(_folder, "*.docx").OrderBy(f => f).ToList();
        }
        finally { _lock.Release(); }
    }
}
