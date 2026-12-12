using System.Security.Cryptography;
using OfficeIMO.Access;

// Filesystem notifications depend on host scheduling. This is an opt-in run, outside the CI suite.
internal static class OfflineSaveVerification {
    internal static void Run(string scratch) {
        string root = Path.Combine(Path.GetFullPath(scratch), "access-offline-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        Console.WriteLine(root);
        Exercise(root, AccessFileFormat.Mdb, ".mdb", ".ldb");
        Exercise(root, AccessFileFormat.Accdb, ".accdb", ".laccdb");
    }

    private static void Exercise(string root, AccessFileFormat format, string extension, string lockExtension) {
        string folder = Path.Combine(root, format.ToString());
        Directory.CreateDirectory(folder);
        string source = Path.Combine(folder, "original" + extension);
        string copy = Path.Combine(folder, "copy" + extension);
        string replacement = Path.Combine(folder, "replacement" + extension);
        string sidecar = Path.ChangeExtension(copy, lockExtension);
        using (var model = AccessDocument.Create(new AccessCreateOptions { Format = format })) {
            var table = model.Tables.Add("Items");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Label", AccessDataType.ShortText, 50);
            table.Columns.Add("Payload", AccessDataType.Binary);
            table.Indexes.AddPrimaryKey("PK_Items", "Id");
            table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Label"] = "Original", ["Payload"] = new byte[16 * 1024 * 1024] });
            model.Save(source);
        }
        var original = Fingerprint(source);
        using var document = AccessDocument.Load(source);
        document.Tables["Items"].EditRows([AccessRowEdit.Update(1, new AccessRowValues { ["Label"] = "Edited" })]);
        using var cancellation = new CancellationTokenSource();
        Check<OperationCanceledException>(folder, cancellation.Cancel,
            () => document.Save(cancellationToken: cancellation.Token), "cancel save-back during staging");
        if (Fingerprint(source) != original) throw new IOException("Cancellation changed the original file.");
        Check<IOException>(folder, () => File.WriteAllText(sidecar, "open"),
            () => document.Save(copy), "destination lock appeared while staging a copy");
        if (File.Exists(copy) || Fingerprint(source) != original) throw new IOException("Published a locked copy or changed the source.");
        File.Delete(sidecar);
        document.Save(copy);
        using (var saved = AccessDocument.Load(copy)) {
            using var rows = saved.Tables["Items"].OpenDataReader();
            if (!rows.Read() || rows.GetString(1) != "Edited") throw new InvalidDataException("Retry lost the edit.");
        }
        File.WriteAllBytes(replacement, RandomNumberGenerator.GetBytes(256));
        var external = Fingerprint(replacement);
        Check<IOException>(folder, () => File.Replace(replacement, source, null),
            () => document.Save(), "another writer replaced the file during save-back");
        if (Fingerprint(source) != external) throw new IOException("Save displaced another writer's content.");
        Console.WriteLine($"{format} verified. Original {original}, retry {Fingerprint(copy)}");
    }

    private static string Fingerprint(string path) {
        using var file = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(file));
    }

    private static void Check<T>(string folder, Action inject, Action save, string scenario) where T : Exception {
        var injected = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var watcher = new FileSystemWatcher(folder, "*.tmp") { NotifyFilter = NotifyFilters.FileName };
        int invoked = 0;
        watcher.Created += (_, _) => {
            if (Interlocked.Exchange(ref invoked, 1) != 0) return;
            try {
                inject();
                injected.SetResult();
            } catch (Exception error) { injected.SetException(error); }
        };
        watcher.EnableRaisingEvents = true;
        Exception? failure = null;
        try { save(); } catch (Exception error) { failure = error; }
        injected.Task.WaitAsync(TimeSpan.FromSeconds(5)).GetAwaiter().GetResult();
        if (failure is not T) throw new InvalidOperationException("Did not observe the expected refusal: " + scenario, failure);
        if (Directory.EnumerateFiles(folder, "*.tmp").Any()) throw new IOException("Save left staged data in the target directory.");
        Console.WriteLine($"Passed: {scenario} ({failure.GetType().Name})");
    }
}
