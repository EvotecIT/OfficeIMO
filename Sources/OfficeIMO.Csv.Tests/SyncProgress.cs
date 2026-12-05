namespace OfficeIMO.Csv.Tests;

/// <summary>Reports progress on the calling thread, so assertions see every report immediately.</summary>
internal sealed class SyncProgress<T>(Action<T> report) : IProgress<T> {
    public void Report(T value) => report(value);
}
