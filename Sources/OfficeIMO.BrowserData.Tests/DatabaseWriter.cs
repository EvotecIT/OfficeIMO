using System.Globalization;
using System.Diagnostics;

namespace OfficeIMO.BrowserData.Tests;

/// <summary>
/// Another process that moves amounts between the rows of a database without a break, as a busy browser would. SQLite's locks
/// on Unix belong to a process, so a writer inside the test process would prove little.
/// </summary>
internal sealed class DatabaseWriter : IDisposable {
    internal const int Rows = 200, Amount = 100;
    private readonly Process _process;

    internal DatabaseWriter(string path, string journalMode) {
        var start = new ProcessStartInfo { UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardOutput = true };
        string arguments = $"\"{path}\" {journalMode}";
#if NETFRAMEWORK
        (start.FileName, start.Arguments) = (typeof(DatabaseWriter).Assembly.Location, arguments);
#else
        (start.FileName, start.Arguments) = (Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? "dotnet", $"\"{typeof(DatabaseWriter).Assembly.Location}\" {arguments}");
#endif
        _process = Process.Start(start)!;
        Assert.Equal("ready", _process.StandardOutput.ReadLine());
    }

    /// <summary>Stops the writer and returns how many changes it made, or what stopped it earlier.</summary>
    internal string Stop() {
        _process.StandardInput.Close();
        string result = _process.StandardOutput.ReadToEnd().Trim();
        _process.WaitForExit();
        return result;
    }

    public void Dispose() {
        if (!_process.HasExited) _process.Kill();
        _process.WaitForExit();
        _process.Dispose();
    }

    private static int Main(string[] arguments) {
        string mode = arguments[1];
        using var engine = new SqliteEngine(arguments[0]);
        engine.Run($"PRAGMA journal_mode={mode}").Run("CREATE TABLE t(a INTEGER PRIMARY KEY, amount INT, filler BLOB)")
            .Run($"WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<{Rows}) INSERT INTO t SELECT i, {Amount}, randomblob(2000) FROM n")
            // Without waiting for the disk there are more changes in the same time. The log starts anew often.
            .Run("PRAGMA synchronous=OFF").Run("PRAGMA wal_autocheckpoint=60").Run("PRAGMA cache_size=4");
        Console.WriteLine("ready");
        var stop = Task.Run(Console.In.ReadToEnd);
        var random = new Random(1);
        long changes = 0;
        try {
            for (; !stop.IsCompleted; changes++) {
                engine.Run("BEGIN IMMEDIATE");
                for (int step = 0; step < 4; step++)
                    engine.Run("UPDATE t SET amount=amount-1 WHERE a=$1", random.Next(1, Rows / 2)).Run("UPDATE t SET amount=amount+1 WHERE a=$1", random.Next(Rows / 2, Rows + 1));
                engine.Run("COMMIT");
                // A browser rests between its changes. A copy needs such a moment, unless there is a log.
                if (changes % 8 == 0) Thread.Sleep(random.Next(mode == "WAL" ? 3 : 25));
            }
        } catch (Microsoft.Data.Sqlite.SqliteException exception) {
            Console.WriteLine("failed: " + exception.Message);
            return 1;
        }
        Console.WriteLine(changes.ToString(CultureInfo.InvariantCulture));
        return 0;
    }
}
