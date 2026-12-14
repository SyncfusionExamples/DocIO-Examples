using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Running;

// Run with:  dotnet run -c Release -- --filter "*"
// Each benchmark converts the same set of jobs once per iteration, so only a few
// iterations are used: a conversion takes seconds, not nanoseconds.
BenchmarkSwitcher.FromAssembly(typeof(ConversionBenchmarks).Assembly).Run(args);

[Config(typeof(Config))]
[MemoryDiagnoser]
public class ConversionBenchmarks
{
    private class Config : ManualConfig
    {
        public Config() => AddJob(Job.Default
            .WithLaunchCount(1).WithWarmupCount(1).WithIterationCount(3)
            .WithInvocationCount(1).WithUnrollFactor(1));
    }

    [Params(4)] public int Count;
    [Params(true, false)] public bool SameDocument;

    [ParamsAllValues] public ConversionStrategy Strategy;

    private List<(byte[] Content, string OutputPath)> _jobs = new();

    [GlobalSetup]
    public void Setup()
    {
        string folder = Path.Combine(Path.GetTempPath(), "docio-bench-docs");
        if (!Directory.Exists(folder) || Directory.GetFiles(folder, "*.docx").Length < 10)
            ComplexDocumentFactory.GenerateAll(folder);
        string output = Path.Combine(Path.GetTempPath(), "docio-bench-out");
        Directory.CreateDirectory(output);
        var files = Directory.GetFiles(folder, "*.docx").OrderBy(f => f).Select(File.ReadAllBytes).ToList();
        _jobs = Enumerable.Range(0, Count)
            .Select(i => (SameDocument ? files[0] : files[i % files.Count], Path.Combine(output, $"{i}.pdf")))
            .ToList();
    }

    [Benchmark]
    public Task Convert() => ConversionStrategies.RunAsync(Strategy, _jobs, Environment.ProcessorCount);
}
