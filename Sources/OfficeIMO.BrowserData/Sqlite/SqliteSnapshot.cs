namespace OfficeIMO.BrowserData;

/// <summary>
/// Copies a database that its program may be writing to, so that the file and its write-ahead log belong together. The copies
/// are temporary files only the current user can read, and they disappear when they are closed.
/// </summary>
internal static class SqliteSnapshot {
    private const int Attempts = 10, FileHeaderLength = 100;
    private const int SharingViolation = unchecked((int)0x80070020), LockViolation = unchecked((int)0x80070021);
    private const string Changing = "kept changing while it was read. Close the browser and try again.";
    private const string Unfinished = "holds an unfinished change. Start the browser and close it again, so that it can repair the file, and try again.";

    /// <summary>The moments of an attempt at which tests write to the database.</summary>
    internal enum Step {
        /// <summary>A part of the file was copied.</summary>
        Copying,
        /// <summary>The files are copied, but not checked.</summary>
        Copied,
        /// <summary>A part of the file is about to be compared with the copy.</summary>
        Comparing
    }

    internal static readonly AsyncLocal<Action<Step>?> StepForTests = new();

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
            } catch (UnauthorizedAccessException exception) when (CanRead(path)) {
                // Windows refuses access to a journal or log for the moment in which it is being deleted.
                if (attempt == Attempts) throw new IOException($"'{Path.GetFileName(path)}' {Changing}", exception);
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
    /// program changes the file itself and keeps the old pages in a journal meanwhile. The file is therefore read twice. No
    /// journal may be in use before, between and after the parts of both readings, and the header, which counts the changes, must
    /// stay the same. Equal readings are then the content of one moment. What this can't see is a change that was written and
    /// taken back while one part was read, and again in the same way while that part was compared, or one of a program that
    /// keeps no journal on disk. A log that is shorter than its header holds no page, so SQLite and this read the file as if it had none.
    /// </remarks>
    private static string? Copy(string path, long maximumBytes, out Stream file, out Stream? log, CancellationToken cancellationToken) {
        log = null;
        byte[] before = Start(path + "-wal", SqliteLog.HeaderLength), header = Start(path, FileHeaderLength);
        file = Temporary();
        long size = CopyTo(path, file, maximumBytes, 0, before.Length > 0 ? null : path + "-journal", cancellationToken);
        if (size < 0) return Unfinished;
        if (before.Length > 0) {
            log = Temporary();
            try {
                CopyTo(path + "-wal", log, maximumBytes, size, null, cancellationToken);
            } catch (FileNotFoundException) {
                return Changing;
            }
            StepForTests.Value?.Invoke(Step.Copied);
            var after = new byte[SqliteLog.HeaderLength];
            log.Position = 0;
            return SqliteDatabase.Fill(log, after, after.Length) == after.Length && after.SequenceEqual(before)
                && Start(path + "-wal", SqliteLog.HeaderLength).SequenceEqual(before) ? null : Changing;
        }
        StepForTests.Value?.Invoke(Step.Copied);
        bool isSame = IsSame(path, file, cancellationToken);
        if (IsInUse(path + "-journal")) return Unfinished;
        return isSame && Start(path, FileHeaderLength).SequenceEqual(header) && Start(path + "-wal", SqliteLog.HeaderLength).Length == 0 ? null : Changing;
    }

    // SQLite writes the journal before any page of the database, and clears or removes it when the change is complete.
    private static bool IsInUse(string journal) => Start(journal, 1) is { Length: 1 } first && first[0] != 0;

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

    /// <summary>Copies a file and returns the total size, or -1 when the journal is in use before or after a part of it was read.</summary>
    private static long CopyTo(string path, Stream target, long maximumBytes, long total, string? journal, CancellationToken cancellationToken) {
        using FileStream source = Shared(path);
        var buffer = new byte[81920];
        if (journal != null && IsInUse(journal)) return -1;
        for (int read; (read = source.Read(buffer, 0, buffer.Length)) > 0;) {
            cancellationToken.ThrowIfCancellationRequested();
            StepForTests.Value?.Invoke(Step.Copying);
            if (journal != null && IsInUse(journal)) return -1;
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
            StepForTests.Value?.Invoke(Step.Comparing);
            if (IsInUse(path + "-journal")) return false;
            int read = SqliteDatabase.Fill(source, first, first.Length);
            if (read != SqliteDatabase.Fill(copy, second, second.Length)) return false;
            if (read == 0) return true;
            for (int index = 0; index < read; index++) if (first[index] != second[index]) return false;
        }
    }
}
