using System.Globalization;
using Microsoft.Data.Sqlite;

namespace OfficeIMO.BrowserData.Tests;

public sealed class SqliteDatabaseTests {
    private static readonly int[] PageSizes = { 512, 1024, 4096, 16384, 65536 };

    /// <summary>Tables with random columns, keys and values, in a file with random settings.</summary>
    private static Dictionary<string, string> Fill(SqliteEngine engine, Random random, int seed, int rows = 400) {
        engine.Run($"PRAGMA page_size={PageSizes[seed % PageSizes.Length]}").Run($"PRAGMA encoding='{new[] { "UTF-8", "UTF-16le", "UTF-16be" }[seed % 3]}'")
            .Run($"PRAGMA auto_vacuum={seed % 4 % 3}").Run("PRAGMA journal_mode=" + (seed % 2 == 0 ? "DELETE" : "WAL"));
        var queries = new Dictionary<string, string>();
        string[] types = { "INTEGER", "INT", "TEXT", "VARCHAR(20)", "REAL", "DOUBLE PRECISION", "BLOB", "", "NUMERIC", "LONGVARCHAR", "\"odd, type\"" };
        for (int table = 0; table < 4; table++) {
            string name = table == 3 ? "odd \"name\", (x" : "t" + table;
            int count = random.Next(1, 9);
            var columns = Enumerable.Range(0, count).Select(index => $"\"c {index}\" {types[random.Next(types.Length)]}{(random.Next(4) == 0 ? " DEFAULT (7) CHECK (1 IN (1, 2))" : "")}").ToList();
            bool isPlain = table < 2;
            string order = "rowid";
            if (isPlain && random.Next(2) == 0) columns.Insert(random.Next(count + 1), "/* the key, */ id INTEGER PRIMARY KEY AUTOINCREMENT -- comment, too\n");
            else if (!isPlain) {
                columns.Insert(random.Next(count + 1), "k1 TEXT NOT NULL COLLATE BINARY");
                columns.Insert(random.Next(count + 1), "[k2] INTEGER");
                columns.Add("CONSTRAINT pk PRIMARY KEY (\"k2\", k1 COLLATE BINARY)");
                order = "k2, k1";
            }
            string quoted = "\"" + name.Replace("\"", "\"\"") + "\"";
            engine.Run($"CREATE TABLE {quoted}({string.Join(",", columns)}){(isPlain ? "" : " WITHOUT ROWID")}");
            queries.Add(name, $"SELECT * FROM {quoted} ORDER BY {order}");
            string[] names = engine.Read($"SELECT name FROM pragma_table_info('{name}')").Select(line => line.Substring(1)).ToArray();
            engine.Run("BEGIN");
            for (int row = random.Next(rows); row >= 0; row--) {
                object?[] values = names.Select(column => column == "id" ? null : column == "k1" ? (object)(row.ToString(CultureInfo.InvariantCulture) + "-" + Value(random))
                    : column == "k2" ? random.Next(5) : Value(random)).ToArray();
                engine.Run($"INSERT INTO {quoted} VALUES({string.Join(",", values.Select((_, index) => "$" + (index + 1)))})", values);
            }
            engine.Run("COMMIT");
            if (random.Next(2) == 0) engine.Run($"DELETE FROM {quoted} WHERE \"{names[0]}\" IS NOT NULL AND abs(random()) % 3 = 0");
            if (isPlain) engine.Run($"ALTER TABLE {quoted} ADD COLUMN late {(random.Next(2) == 0 ? "TEXT DEFAULT 'it''s, late'" : "REAL DEFAULT -5")}");
        }
        return queries;
    }

    private static object? Value(Random random) {
        switch (random.Next(9)) {
            case 0: return null;
            case 1: return (long)random.Next(-3, 3);
            case 2: return random.Next(2) == 0 ? long.MinValue >> random.Next(64) : long.MaxValue >> random.Next(64);
            case 3: return random.NextDouble() * 1e6 - 5e5;
            case 4: return (double)random.Next(100);
            case 5: return string.Empty;
            case 6 or 7: return string.Concat(Enumerable.Repeat("zażółć 😀 ", random.Next(random.Next(10) == 0 ? 3000 : 12)));
            default:
                var bytes = new byte[random.Next(random.Next(10) == 0 ? 20000 : 40)];
                random.NextBytes(bytes);
                return bytes;
        }
    }

    [Fact]
    public void RandomTablesReadLikeInTheRealEngine() {
        for (int seed = 0; seed < 60; seed++) {
            using var folder = new TemporaryFolder();
            using var engine = new SqliteEngine(folder.At("test.db"));
            Dictionary<string, string> queries = Fill(engine, new Random(seed), seed);

            using SqliteDatabase database = SqliteSnapshot.Open(engine.Path, long.MaxValue, default);

            foreach (KeyValuePair<string, string> query in queries)
                Assert.True(engine.Read(query.Value).SequenceEqual(SqliteEngine.Read(database, query.Key)), $"Table {query.Key} of seed {seed} differs.");
            SqliteTable table = database.Find("t0")!;
            foreach (SqliteRow row in database.Rows(table, default).Take(20)) Assert.Equal(row.Value("late"), database.Find(table, row.RowId)!.Value("late"));
            Assert.Null(database.Find(table, long.MaxValue));
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(32)]
    public void ReservedSpaceAtTheEndOfPagesIsLeftOut(int reserve) {
        using var folder = new TemporaryFolder();
        // Only a database opened by a URI accepts one for the copy.
        using var engine = new SqliteEngine("file:" + folder.At("test.db").Replace('\\', '/'));
        engine.Run("PRAGMA page_size=512").Run("PRAGMA auto_vacuum=1").Run("CREATE TABLE t(a, b)").Run("CREATE TABLE w(a PRIMARY KEY, b) WITHOUT ROWID")
            .Run("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<300) INSERT INTO t SELECT i, randomblob(i*7) FROM n").Run("INSERT INTO w SELECT a, b FROM t")
            .Run($"VACUUM INTO 'file:{folder.At("reserved.db").Replace('\\', '/')}?reserve={reserve}'");
        byte[] file = File.ReadAllBytes(folder.At("reserved.db"));

        Assert.Equal(reserve, file[20]);
        using SqliteDatabase database = SqliteEngine.Open(file);
        Assert.Equal(engine.Read("SELECT * FROM t"), SqliteEngine.Read(database, "t"));
        Assert.Equal(engine.Read("SELECT * FROM w ORDER BY a"), SqliteEngine.Read(database, "w"));
    }

    [Fact]
    public void StatementsWithUnusualFormsKeepTheirColumns() {
        using var folder = new TemporaryFolder();
        using var engine = new SqliteEngine(folder.At("test.db"));
        engine.Run("CREATE TABLE desc_key(a INTEGER PRIMARY KEY DESC, b)").Run("INSERT INTO desc_key VALUES(9, 'x')")
            .Run("CREATE TABLE table_key(b, a INTEGER, PRIMARY KEY(a DESC))").Run("INSERT INTO table_key VALUES('y', 8)")
            .Run("CREATE TABLE int_key(a INT PRIMARY KEY, b)").Run("INSERT INTO int_key VALUES(7, 'z')")
            .Run("CREATE TABLE made(a INT, v AS (a * 2), s TEXT GENERATED ALWAYS AS (a || ', x') STORED, c)").Run("INSERT INTO made(a, c) VALUES(3, 'last')")
            .Run("CREATE TABLE strict_one(a INTEGER PRIMARY KEY, b ANY) STRICT, WITHOUT ROWID").Run("INSERT INTO strict_one VALUES(1, 2)")
            .Run("CREATE TABLE copied AS SELECT 1 AS \"a b\", 'q' AS c").Run("CREATE VIEW seen AS SELECT 1").Run("CREATE TABLE empty(a)")
            .Run("CREATE TABLE late(a)").Run("INSERT INTO late VALUES(1)").Run("ALTER TABLE late ADD COLUMN h INT DEFAULT 0x10").Run("ALTER TABLE late ADD COLUMN n TEXT DEFAULT 1.5")
            .Run("ALTER TABLE late ADD COLUMN t DEFAULT TRUE").Run("ALTER TABLE late ADD COLUMN i INTEGER DEFAULT '12'").Run("ALTER TABLE late ADD COLUMN e REAL DEFAULT 1e3").Run("ALTER TABLE late ADD COLUMN z DEFAULT NULL");
        using SqliteDatabase database = SqliteSnapshot.Open(engine.Path, long.MaxValue, default);

        foreach (string table in new[] { "desc_key", "table_key", "int_key", "strict_one", "copied", "empty", "late" })
            Assert.Equal(engine.Read($"SELECT * FROM {table}"), SqliteEngine.Read(database, table));
        Assert.Equal(engine.Read("SELECT a, s, c FROM made"), SqliteEngine.Read(database, "made"));
        Assert.Null(database.Find("seen"));
        SqliteRow row = database.Rows(database.Find("made")!, default).Single();
        Assert.Throws<NotSupportedException>(() => row.Value("v"));
        Assert.Null(row.Value("missing"));
    }

    [Fact]
    public void TheLogCountsUpToItsLastCompleteTransaction() {
        using var folder = new TemporaryFolder();
        using var engine = new SqliteEngine(folder.At("test.db"));
        engine.Run("PRAGMA journal_mode=WAL").Run("PRAGMA wal_autocheckpoint=0").Run("CREATE TABLE t(a, b)").Run("INSERT INTO t VALUES(1, 'in the file')").Run("PRAGMA wal_checkpoint(TRUNCATE)");
        byte[] before = SqliteEngine.Bytes(engine.Path);
        engine.Run("INSERT INTO t VALUES(2, 'in the log')").Run("UPDATE t SET b='changed' WHERE a=1");
        // The small cache makes SQLite write pages of the open transaction to the log.
        engine.Run("PRAGMA cache_size=1").Run("BEGIN").Run("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<200) INSERT INTO t SELECT i, randomblob(3000) FROM n").Run("DELETE FROM t WHERE a=2");
        byte[] log = SqliteEngine.Bytes(engine.Path + "-wal");
        Assert.True(log.Length > 100_000);
        string[] committed = { "i1 | tchanged", "i2 | tin the log" };

        using (SqliteDatabase live = SqliteSnapshot.Open(engine.Path, long.MaxValue, default)) Assert.Equal(committed, SqliteEngine.Read(live, "t"));
        using (SqliteDatabase alone = SqliteEngine.Open(before)) Assert.Equal(new[] { "i1 | tin the file" }, SqliteEngine.Read(alone, "t"));

        engine.Run("COMMIT");
        byte[] complete = SqliteEngine.Bytes(engine.Path + "-wal");
        using (SqliteDatabase all = SqliteEngine.Open(before, complete)) Assert.Equal(engine.Read("SELECT * FROM t"), SqliteEngine.Read(all, "t"));
        // One wrong byte in the big transaction takes all of it away, and a wrong header the whole log.
        complete[complete.Length - 5000] ^= 1;
        using (SqliteDatabase damaged = SqliteEngine.Open(before, complete)) Assert.Equal(committed, SqliteEngine.Read(damaged, "t"));
        complete[17] ^= 1;
        using (SqliteDatabase ignored = SqliteEngine.Open(before, complete)) Assert.Equal(new[] { "i1 | tin the file" }, SqliteEngine.Read(ignored, "t"));

        // After a checkpoint the log starts again over its old frames.
        engine.Run("PRAGMA wal_checkpoint(RESTART)").Run("DELETE FROM t WHERE a>1").Run("INSERT INTO t VALUES(5, 'new')");
        using SqliteDatabase again = SqliteSnapshot.Open(engine.Path, long.MaxValue, default);
        Assert.Equal(engine.Read("SELECT * FROM t"), SqliteEngine.Read(again, "t"));
    }

    [Fact]
    public void ALogShorterThanItsHeaderHoldsNothing() {
        using var folder = new TemporaryFolder();
        string path = folder.At("test.db");
        using (var writer = new SqliteEngine(path)) writer.Run("PRAGMA journal_mode=WAL").Run("CREATE TABLE t(a)").Run("INSERT INTO t VALUES('kept')");
        File.WriteAllBytes(path + "-wal", new byte[24]);

        using (SqliteDatabase database = SqliteSnapshot.Open(path, long.MaxValue, default)) Assert.Equal(new[] { "tkept" }, SqliteEngine.Read(database, "t"));
        using var engine = new SqliteEngine(path);
        Assert.Equal(new[] { "tkept" }, engine.Read("SELECT * FROM t"));
    }

#if NET
    [Fact]
    public void AJournalThatStaysClosedIsReportedAsAChangeInProgress() {
        // Windows refuses access to a journal while it is being deleted. Missing permissions look the same to the reader.
        if (OperatingSystem.IsWindows() || Environment.UserName == "root") return;
        using var folder = new TemporaryFolder();
        using var engine = new SqliteEngine(folder.At("test.db"));
        engine.Run("CREATE TABLE t(a)");
        string journal = folder.Write("test.db-journal", "");
        File.SetUnixFileMode(journal, UnixFileMode.None);

        IOException refused = Assert.Throws<IOException>(() => SqliteSnapshot.Open(engine.Path, long.MaxValue, default));
        Assert.Contains("kept changing", refused.Message);
        Assert.IsType<UnauthorizedAccessException>(refused.InnerException);

        File.SetUnixFileMode(engine.Path, UnixFileMode.None);
        Assert.Throws<UnauthorizedAccessException>(() => SqliteSnapshot.Open(engine.Path, long.MaxValue, default));
    }
#endif

    [Fact]
    public void AnUnfinishedChangeIsRefused() {
        using var folder = new TemporaryFolder();
        using var engine = new SqliteEngine(folder.At("test.db"));
        engine.Run("PRAGMA cache_size=1").Run("CREATE TABLE t(a)").Run("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<300) INSERT INTO t SELECT randomblob(900) FROM n");
        engine.Run("BEGIN").Run("UPDATE t SET a=zeroblob(900)");

        IOException refused = Assert.Throws<IOException>(() => SqliteSnapshot.Open(engine.Path, long.MaxValue, default));
        Assert.Contains("unfinished change", refused.Message);

        engine.Run("ROLLBACK").Run("PRAGMA journal_mode=PERSIST").Run("DELETE FROM t WHERE rowid>10");
        Assert.True(new FileInfo(engine.Path + "-journal").Length > 0);
        using SqliteDatabase database = SqliteSnapshot.Open(engine.Path, long.MaxValue, default);
        Assert.Equal(engine.Read("SELECT * FROM t"), SqliteEngine.Read(database, "t"));
    }

    [Theory]
    [InlineData("WAL")]
    [InlineData("DELETE")]
    public void AChangeBetweenCopyingAndCheckingMakesANewCopy(string mode) {
        using var folder = new TemporaryFolder();
        using var engine = new SqliteEngine(folder.At("test.db"));
        engine.Run($"PRAGMA journal_mode={mode}").Run("CREATE TABLE t(a)").Run("INSERT INTO t VALUES('old')");
        int copies = 0;
        bool keepsChanging = false;
        SqliteSnapshot.StepForTests.Value = step => {
            if (step != SqliteSnapshot.Step.Copied) return;
            // The checkpoint moves the log's pages into the database, and the next change starts the log anew.
            if (copies++ == 0 || keepsChanging) engine.Run("PRAGMA wal_checkpoint(RESTART)").Run("UPDATE t SET a=$1", "new " + copies);
        };
        try {
            using (SqliteDatabase database = SqliteSnapshot.Open(engine.Path, long.MaxValue, default))
                Assert.Equal(new[] { "tnew 1" }, SqliteEngine.Read(database, "t"));
            Assert.Equal(2, copies);

            keepsChanging = true;
            Assert.Contains("kept changing", Assert.Throws<IOException>(() => SqliteSnapshot.Open(engine.Path, long.MaxValue, default)).Message);
        } finally {
            SqliteSnapshot.StepForTests.Value = null;
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AChangeTakenBackAndRepeatedIsNotCopied(bool isOpenBefore) {
        using var folder = new TemporaryFolder();
        using var engine = new SqliteEngine(folder.At("test.db"));
        engine.Run("PRAGMA cache_size=1").Run("CREATE TABLE t(a)").Run("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<300) INSERT INTO t SELECT randomblob(900) FROM n");
        bool isChanging = false;
        // With so small a cache SQLite writes the pages of an open transaction to the file. Both readings then see the same ones.
        void Change(bool start) {
            if (isChanging == start) return;
            isChanging = start;
            if (start) engine.Run("BEGIN").Run("UPDATE t SET a=zeroblob(900)");
            else engine.Run("ROLLBACK");
        }
        Change(isOpenBefore);
        SqliteSnapshot.StepForTests.Value = step => Change(start: step != SqliteSnapshot.Step.Copied);
        try {
            Assert.Contains("unfinished change", Assert.Throws<IOException>(() => SqliteSnapshot.Open(engine.Path, long.MaxValue, default)).Message);
        } finally {
            SqliteSnapshot.StepForTests.Value = null;
        }
        Change(start: false);
        using SqliteDatabase database = SqliteSnapshot.Open(engine.Path, long.MaxValue, default);
        Assert.Equal(engine.Read("SELECT * FROM t"), SqliteEngine.Read(database, "t"));
    }

    [Theory]
    [InlineData("WAL")]
    [InlineData("DELETE")]
    [InlineData("TRUNCATE")]
    [InlineData("PERSIST")]
    public void ADatabaseAnotherProgramWritesIsCopiedWholeAndUndisturbed(string mode) {
        using var folder = new TemporaryFolder();
        string path = folder.At("test.db");
        int read = 0;
        // A reader that locks the file would stop the writer.
        File.WriteAllBytes(path, Array.Empty<byte>());
        using FileStream held = SqliteSnapshot.Shared(path);
        using var writer = new DatabaseWriter(path, mode);
        var states = new HashSet<string>();
        // On a busy machine the writer may change little during the first copies.
        int rounds = 0;
        var elapsed = System.Diagnostics.Stopwatch.StartNew();
        for (; rounds < 60 || (read <= 10 || states.Count <= 5) && elapsed.Elapsed < TimeSpan.FromSeconds(30); rounds++) {
            try {
                using SqliteDatabase database = SqliteSnapshot.Open(path, long.MaxValue, default);
                long[] amounts = database.Rows(database.Find("t")!, default).Select(row => row.Integer("amount")!.Value).ToArray();
                Assert.Equal(DatabaseWriter.Rows, amounts.Length);
                Assert.Equal(DatabaseWriter.Rows * DatabaseWriter.Amount, amounts.Sum());
                states.Add(string.Join(",", amounts));
                read++;
            } catch (IOException exception) when (exception.Message.Contains("kept changing") || exception.Message.Contains("unfinished")) { }
        }
        string changes = writer.Stop();
        Assert.True(long.TryParse(changes, out long count) && count > 100, $"The writer reports: {changes}");
        Assert.True(read > 10 && states.Count > 5, $"{read} of {rounds} copies worked, with {states.Count} different contents.");
    }

    [Fact]
    public void DamagedFilesGiveAnErrorOrTheRowsOfTheRealEngine() {
        int refused = 0, compared = 0;
        for (int seed = 0; seed < 8; seed++) {
            using var folder = new TemporaryFolder();
            Dictionary<string, string> queries;
            using (var engine = new SqliteEngine(folder.At("test.db"))) {
                queries = Fill(engine, new Random(seed), seed * 5, rows: 80);
                engine.Run("PRAGMA journal_mode=DELETE");
            }
            byte[] file = File.ReadAllBytes(folder.At("test.db"));
            var random = new Random(seed);
            for (int round = 0; round < 40; round++) {
                byte[] damaged = (byte[])file.Clone();
                // Half of the changes hit page headers and row pointers, where they do the most harm.
                for (int change = random.Next(1, 4); change > 0; change--) {
                    int at = random.Next(damaged.Length);
                    if (round % 2 == 0) at = at / 512 * 512 + random.Next(40);
                    damaged[at] = (byte)random.Next(256);
                }
                string[][]? rows = null;
                try {
                    using SqliteDatabase database = SqliteEngine.Open(damaged);
                    // Damage can also take a table's name away.
                    if (queries.Keys.All(table => database.Find(table) != null)) rows = queries.Keys.Select(table => SqliteEngine.Read(database, table)).ToArray();
                } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException) {
                    refused++;
                }
                string path = folder.Write("damaged.db", damaged);
                try {
                    using var engine = new SqliteEngine(path);
                    if ((string?)engine.Scalar("PRAGMA integrity_check") != "ok") continue;
                    string[][] expected = queries.Values.Select(engine.Read).ToArray();
                    Assert.True(rows != null, $"Round {round} of seed {seed} is intact but was refused.");
                    for (int table = 0; table < expected.Length; table++) {
                        Assert.Equal(expected[table].Length, rows![table].Length);
                        // The two decoders differ in how they show text that isn't valid.
                        for (int row = 0; row < expected[table].Length; row++)
                            if (!Invalid(expected[table][row]) && !Invalid(rows[table][row])) Assert.Equal(expected[table][row], rows[table][row]);
                    }
                    compared++;
                } catch (SqliteException) { }
            }
            foreach (int length in new[] { file.Length - 1, file.Length / 2, 512, 99, 1 })
                Assert.Throws<InvalidDataException>(() => SqliteEngine.Open(file.Take(length).ToArray()).Dispose());
        }
        Assert.True(refused > 10 && compared > 50, $"{refused} refused, {compared} compared");

        static bool Invalid(string row) => row.IndexOfAny(new[] { '\uFFFD', '\0' }) >= 0;
    }

    [Fact]
    public void DamagedTableDefinitionsGiveOnlyTheDocumentedErrors() {
        string[] statements = {
            "CREATE TABLE moz_bookmarks(a GENERATED AS)",
            "CREATE TABLE t(id INTEGER PRIMARY KEY DESC, \"b \"\"c\" VARCHAR(20) NOT NULL DEFAULT 'it''s', [d] REAL DEFAULT -1.5e+3, e AS (a * (2 + 1)) STORED, f INT DEFAULT (0x10) CHECK (f IN (1, 2)))",
            "CREATE TABLE t(k1 TEXT COLLATE BINARY, k2 INTEGER, v GENERATED ALWAYS AS (k2 || ', x') VIRTUAL, /* note */ CONSTRAINT pk PRIMARY KEY (k2 DESC, k1), FOREIGN KEY(k1) REFERENCES o(a)) WITHOUT ROWID, STRICT -- end"
        };
        string[] parts = { "(", ")", ",", "'", "\"", "[", "]", "/*", "--", "-", "+", ".", "0x", "1e", "AS", "DEFAULT", "PRIMARY", "KEY", "PRIMARY KEY", "PRIMARY KEY(", "WITHOUT", "STORED", " ", "\0" };
        var random = new Random(4848);
        int read = 0, refused = 0;
        foreach (string statement in statements) {
            for (int length = 0; length <= statement.Length; length++) {
                Try(statement.Substring(0, length));
                Try(statement.Substring(0, length) + ")");
            }
            for (int round = 0; round < 20_000; round++) {
                string sql = statement;
                for (int change = random.Next(1, 5); change > 0; change--) {
                    int at = random.Next(sql.Length), length = Math.Min(random.Next(8), sql.Length - at);
                    sql = random.Next(3) switch {
                        0 => sql.Remove(at, 1).Insert(at, ((char)random.Next(1, 256)).ToString()),
                        1 => sql.Remove(at, length) + " ",
                        _ => sql.Insert(at, parts[random.Next(parts.Length)])
                    };
                }
                Try(sql);
            }
        }
        Assert.True(read > 1000 && refused > 1000, $"{read} read, {refused} refused");

        void Try(string sql) {
            try {
                var table = new SqliteTable("t", 2, sql);
                foreach (SqliteColumn column in table.Columns) Assert.InRange(column.Position, -1, table.Columns.Count - 1);
                Assert.InRange(table.RowIdColumn, -1, table.HasRowId ? table.Columns.Count - 1 : -1);
                read++;
                foreach (SqliteColumn column in table.Columns) _ = column.Default;
            } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException) {
                refused++;
            } catch (Exception exception) {
                Assert.Fail($"{exception.GetType().Name} for {sql}");
            }
        }
    }

    [Fact]
    public void LoopsAndSharedPagesEnd() {
        using var folder = new TemporaryFolder();
        using (var engine = new SqliteEngine(folder.At("test.db")))
            engine.Run("PRAGMA page_size=512").Run("CREATE TABLE t(a)").Run("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<40) INSERT INTO t SELECT randomblob(2000) FROM n");
        byte[] file = File.ReadAllBytes(folder.At("test.db"));
        const int root = 512;
        Assert.Equal(5, file[root]);
        byte[] loop = (byte[])file.Clone();
        // The last child of the root is the root.
        (loop[root + 8], loop[root + 9], loop[root + 10], loop[root + 11]) = (0, 0, 0, 2);
        Assert.Contains("used twice", Assert.Throws<InvalidDataException>(() => Rows(loop)).Message);
        using (SqliteDatabase database = SqliteEngine.Open(loop)) Assert.Contains("too deep", Assert.Throws<InvalidDataException>(() => database.Find(database.Find("t")!, long.MaxValue)).Message);

        // Every overflow page points to the first one.
        int leaf = (file[root + 12] << 8 | file[root + 13]) + root, first = leaf >= 0 ? (int)SqliteDatabase.Number(file, leaf) : 0;
        int cell = (first - 1) * 512 + (file[(first - 1) * 512 + 8] << 8 | file[(first - 1) * 512 + 9]);
        int chain = Enumerable.Range(cell, 512).First(at => SqliteDatabase.Number(file, at) is > 2 and < 200 && file[at] == 0 && file[at + 1] == 0 && at > cell + 30);
        int overflow = (int)SqliteDatabase.Number(file, chain);
        byte[] ring = (byte[])file.Clone();
        ring[(overflow - 1) * 512 + 3] = (byte)overflow;
        ring[(overflow - 1) * 512 + 2] = (byte)(overflow >> 8);
        Assert.Contains("used twice", Assert.Throws<InvalidDataException>(() => Rows(ring)).Message);

        // Two rows point to one overflow page. Each reads well alone, also twice.
        int page = (first - 1) * 512, other = page + (file[page + 10] << 8 | file[page + 11]);
        int otherChain = Enumerable.Range(other, 512).First(at => SqliteDatabase.Number(file, at) is > 2 and < 200 && file[at] == 0 && file[at + 1] == 0 && at > other + 30);
        byte[] shared = (byte[])file.Clone();
        Array.Copy(file, chain, shared, otherChain, 4);
        using (SqliteDatabase database = SqliteEngine.Open(shared)) {
            SqliteTable table = database.Find("t")!;
            Assert.NotNull(database.Find(table, 1));
            Assert.NotNull(database.Find(table, 1));
            Assert.Contains("used twice", Assert.Throws<InvalidDataException>(() => database.Find(table, 2)).Message);
        }

        static int Rows(byte[] bytes) {
            using SqliteDatabase database = SqliteEngine.Open(bytes);
            return SqliteEngine.Read(database, "t").Length;
        }
    }

    [Fact]
    public void EmptyAndForeignFilesAreTold() {
        using (SqliteDatabase empty = SqliteEngine.Open(Array.Empty<byte>())) Assert.Empty(empty.Tables);
        Assert.Contains("isn't an SQLite database", Assert.Throws<InvalidDataException>(() => SqliteEngine.Open(new byte[4096])).Message);
        using var folder = new TemporaryFolder();
        using var engine = new SqliteEngine(folder.At("test.db"));
        engine.Run("CREATE TABLE t(a)").Run("INSERT INTO t VALUES('kept'), ('secret')").Run("DELETE FROM t WHERE a='secret'");
        Assert.Contains("secret", Encoding.ASCII.GetString(SqliteEngine.Bytes(engine.Path)));
        using SqliteDatabase database = SqliteSnapshot.Open(engine.Path, long.MaxValue, default);
        Assert.Equal(new[] { "tkept" }, SqliteEngine.Read(database, "t"));
        Assert.Throws<OfficeLimitExceededException>(() => SqliteSnapshot.Open(engine.Path, 1000, default));
    }
}
