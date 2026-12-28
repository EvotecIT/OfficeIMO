using BenchmarkDotNet.Attributes;

namespace OfficeIMO.Jupyter.Benchmarks.Comparisons;

/// <summary>Compares loading a notebook and reading the kind, source and printed text of every cell.</summary>
[MemoryDiagnoser]
public class NotebookReadBenchmarks {
    private byte[] _file = [];

    [Params(NotebookCorpus.Small, NotebookCorpus.Large)]
    public string Scale { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        _file = NotebookCorpus.CreateFile(Scale);
        NotebookValidation.RecordRead("OfficeIMO", Scale, NotebookWorkflows.ReadOfficeIMO(_file));
        NotebookValidation.RecordRead("Microsoft.DotNet.Interactive.Documents", Scale, NotebookWorkflows.ReadMicrosoft(_file));
        NotebookValidation.RecordRead("Verso", Scale, NotebookWorkflows.ReadVerso(_file));
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public object OfficeIMO() => NotebookWorkflows.ReadOfficeIMO(_file);

    [Benchmark]
    [BenchmarkCategory("library:Microsoft.DotNet.Interactive.Documents", "case:Default")]
    public object Microsoft() => NotebookWorkflows.ReadMicrosoft(_file);

    [Benchmark]
    [BenchmarkCategory("library:Verso", "case:Default")]
    public object Verso() => NotebookWorkflows.ReadVerso(_file);
}

/// <summary>
/// Compares loading a notebook, replacing the source of one code cell and saving everything else as it was. Verso is
/// left out: it saves notebooks without their cell ids and cell metadata.
/// </summary>
[MemoryDiagnoser]
public class NotebookEditBenchmarks {
    private const int EditedCell = 11;
    private byte[] _file = [];

    [Params(NotebookCorpus.Small, NotebookCorpus.Large)]
    public string Scale { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        _file = NotebookCorpus.CreateFile(Scale);
        NotebookValidation.RecordEdit("OfficeIMO", Scale, _file, EditedCell, OfficeIMO());
        NotebookValidation.RecordEdit("Microsoft.DotNet.Interactive.Documents", Scale, _file, EditedCell, Microsoft());
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO() => NotebookWorkflows.EditOfficeIMO(_file, EditedCell);

    [Benchmark]
    [BenchmarkCategory("library:Microsoft.DotNet.Interactive.Documents", "case:Default")]
    public byte[] Microsoft() => NotebookWorkflows.EditMicrosoft(_file, EditedCell);
}
