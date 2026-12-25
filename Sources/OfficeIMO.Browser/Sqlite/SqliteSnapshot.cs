namespace OfficeIMO.Browser;

/// <summary>
/// Copies a database that its program may be writing to, so that the file and its write-ahead log belong together. The copies
/// are temporary files only the current user can read, and they disappear when they are closed.
/// </summary>
internal static class SqliteSnapshot {
    private const int Attempts = 10;
    private const int SharingViolation = unchecked((int)0x80070020), LockViolation = unchecked((int)0x80070021);
    private const string Changing = "kept changing while it was read. Close the browser and try again.";

    /// <summary>Runs in every attempt once the files are copied and before they are checked; tests use it to write to the database there.</summary>
    internal static readonly AsyncLocal<Action?> CopiedForTests = new();

    /// <exception cref="IOException">The program keeps the file locked, or kept changing it.</exception>
    internal static SqliteDatabase Open(string path, long maximumBytes, CancellationToken cancellationToken) {
        for (int attempt = 1; ; attempt++) {
            cancellationToken.ThrowIfCancellationRequested();
            Stream? file = null, log = null;
            try {
                string? problem = Copy(path, maximumBytes, out file, out log, cancellationToken);
                if (problem == null) {
                    var database = new SqliteDatabase(file, log, cancellationToken);
                    (file, log) = (null, null);
                    return database;
                }
                if (attempt == Attempts) throw new IOException($"'{Path.GetFileName(path)}' {problem}");
            } catch (IOException exception) when (exception.HResult is SharingViolation or LockViolation) {
                throw new IOException($"The browser keeps '{Path.GetFileName(path)}' locked while it runs. Close all its windows, and its background apps in the system tray, and try again.", exception);
            } catch (UnauthorizedAccessException) when (attempt < Attempts && CanRead(path)) {
                // Windows refuses access to a journal or log for the moment in which it is being deleted.
            } finally {
                file?.Dispose();
                log?.Dispose();
            }
            cancellationToken.WaitHandle.WaitOne(attempt * 50);
        }
    }

    /// <summary>Copies the pair and returns null, or says why the copies may not belong together.</summary>
    /// <remarks>
    /// With a log, the program changes the database only by moving pages over from it. The log is read last, so it still holds
    /// every page that moved while the database was read, unless it was started anew. That changes its header first, so the
    /// header must be the same before the database is read, in the copy, and after the log is read. Without a log, the
    /// program changes the file itself and keeps the old pages in a journal meanwhile. Two equal readings with no journal in
    /// use between them are then the content of that moment.
    /// </remarks>
    private static string? Copy(string path, long maximumBytes, out Stream file, out Stream? log, CancellationToken cancellationToken) {
        log = null;
        byte[] before = Start(path + "-wal", SqliteLog.HeaderLength);
        file = Temporary();
        long size = CopyTo(path, file, maximumBytes, 0, cancellationToken);
        if (before.Length > 0) {
            log = Temporary();
            try {
                CopyTo(path + "-wal", log, maximumBytes, size, cancellationToken);
            } catch (FileNotFoundException) {
                return Changing;
            }
            CopiedForTests.Value?.Invoke();
            var after = new byte[SqliteLog.HeaderLength];
            log.Position = 0;
            return SqliteDatabase.Fill(log, after, after.Length) == after.Length && after.SequenceEqual(before)
                && Start(path + "-wal", SqliteLog.HeaderLength).SequenceEqual(before) ? null : Changing;
        }
        CopiedForTests.Value?.Invoke();
        // SQLite clears or removes the journal when a change is complete.
        if (Start(path + "-journal", 1) is { Length: 1 } journal && journal[0] != 0)
            return "holds an unfinished change. Start the browser and close it again, so that it can repair the file, and try again.";
        return IsSame(path, file, cancellationToken) && Start(path + "-wal", 1).Length == 0 ? null : Changing;
    }

    // Pages are read whole and from everywhere, so a buffer would only read more than is needed.
    private static Stream Temporary() => OfficeTemporaryFile.CreateHandleOnly("officeimo-browser-", ".tmp", 1, FileOptions.None);

    // A lock would keep the browser from writing, or this from reading.
    internal static FileStream Shared(string path) => OfficePathIdentity.OpenForReadWithoutLock(path, 81920);

    private static bool CanRead(string path) {
        try {
            Shared(path).Dispose();
            return true;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            return false;
        }
    }

    /// <summary>The first bytes of a file, or none when it is missing or shorter.</summary>
    private static byte[] Start(string path, int length) {
        try {
            using FileStream stream = Shared(path);
            var bytes = new byte[length];
            return SqliteDatabase.Fill(stream, bytes, length) == length ? bytes : Array.Empty<byte>();
        } catch (FileNotFoundException) {
            return Array.Empty<byte>();
        }
    }

    private static long CopyTo(string path, Stream target, long maximumBytes, long total, CancellationToken cancellationToken) {
        using FileStream source = Shared(path);
        var buffer = new byte[81920];
        for (int read; (read = source.Read(buffer, 0, buffer.Length)) > 0;) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((total += read) > maximumBytes) {
                throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserHistoryLoadOptions.MaxInputBytes), maximumBytes,
                    message: "The browser's database is larger than the configured limit.");
            }
            target.Write(buffer, 0, read);
        }
        target.Flush();
        return total;
    }

    private static bool IsSame(string path, Stream copy, CancellationToken cancellationToken) {
        using FileStream source = Shared(path);
        copy.Position = 0;
        byte[] first = new byte[81920], second = new byte[81920];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = SqliteDatabase.Fill(source, first, first.Length);
            if (read != SqliteDatabase.Fill(copy, second, second.Length)) return false;
            if (read == 0) return true;
            for (int index = 0; index < read; index++) if (first[index] != second[index]) return false;
        }
    }
}
