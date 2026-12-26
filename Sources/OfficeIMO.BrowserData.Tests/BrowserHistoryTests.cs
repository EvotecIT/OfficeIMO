namespace OfficeIMO.BrowserData.Tests;

public sealed class BrowserHistoryTests {
    private const string Moment = "2026-02-03T04:05:06.1234560";

    private static string Show(BrowserVisit visit) =>
        $"{visit.Time?.UtcDateTime:yyyy-MM-ddTHH:mm:ss.fffffff}|{visit.Url}|{visit.Title}|{visit.Type}|{visit.VisitCount}|{visit.Duration}|{visit.IsSynced}|{visit.IsHidden}";

    private static string Show(BrowserDownload download) =>
        $"{download.Started?.UtcDateTime:yyyy-MM-ddTHH:mm:ss.fffffff}|{download.Ended?.UtcDateTime:HH:mm:ss.fff}|{download.Url}|{download.Path}|{download.FileName}|{download.State}|{download.ReceivedBytes}|{download.TotalBytes}";

    [Theory]
    [InlineData(BrowserKind.Chromium,
        Moment + "|https://example.com/a?token=secret#part|Start|Typed|3|00:00:00.9000000|False|False",
        "2026-02-03T05:05:06.1234560|https://www.example.org/|Redirect|Link|1||False|True",
        "2026-02-04T04:05:06.1234560|https://example.com/b|=1+1 <b>|Reload|2|00:00:02|True|False",
        "2026-02-04T05:05:06.1234560|https://example.com/b|=1+1 <b>|Bookmark|2||True|False")]
    [InlineData(BrowserKind.Firefox,
        Moment + "|https://example.com/a|Start|Typed|3|||False",
        "2026-02-03T05:05:06.1234560|https://ads.example.net/||Embedded|1|||True",
        "2026-02-04T04:05:06.1234560|https://example.com/a|Start|Reload|3|||False",
        Moment + "|https://files.example.com/r%20x.pdf||Download|0|||False")]
    [InlineData(BrowserKind.Safari,
        Moment + "|https://example.com/a|Start|Unknown|2||False|False",
        Moment + "|https://example.org/old||Unknown|1||False|True",
        "2026-02-03T04:05:06.0000000|https://example.com/a|Start|Unknown|2||True|False")]
    public void EachBrowsersVisitsHaveTheirTimeAndKind(BrowserKind browser, params string[] expected) {
        using var folder = new TemporaryFolder();
        using BrowserHistory history = HistoryFiles.Profile(folder, browser).LoadHistory();
        Assert.Equal(expected, history.GetVisits().Select(Show));
    }

    [Theory]
    [InlineData(BrowserKind.Chromium,
        Moment + "|04:05:07.623|https://files.example.com/report.pdf?key=secret|C:\\Users\\me\\report.pdf|report.pdf|Complete|100|100",
        "2026-02-03T05:05:06.1234560||https://example.org/b.zip|/home/me/b.zip|b.zip|Canceled|7|",
        Moment + "|04:05:06.123||||Failed|5|50")]
    [InlineData(BrowserKind.Firefox, Moment + "|04:05:07.623|https://files.example.com/r%20x.pdf|C:\\Users\\me\\r x.pdf|r x.pdf|Complete|2048|2048")]
    [InlineData(BrowserKind.Safari,
        "2026-02-03T04:05:06.0000000|04:05:09.000|https://example.com/s.zip|/Users/me/Downloads/s.zip|s.zip|Complete|64|64",
        "||https://example.com/t.zip|||Unknown|1|9")]
    public void EachBrowsersDownloadsAreListed(BrowserKind browser, params string[] expected) {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, browser);
        if (browser == BrowserKind.Safari) folder.Write("Safari/Downloads.plist", HistoryFiles.SafariDownloads);
        using BrowserHistory history = profile.LoadHistory();
        Assert.Equal(expected, history.GetDownloads().Select(Show));
    }

    [Fact]
    public void SafarisDownloadsAreThoseOfTheMomentItWasOpened() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Safari);
        string path = folder.Write("Safari/Downloads.plist", HistoryFiles.SafariDownloads);
        using var cancellation = new CancellationTokenSource();
        using (BrowserHistory history = profile.LoadHistory()) {
            File.WriteAllText(path, "changed");
            Assert.Equal(2, history.GetDownloads().Count());
            File.Delete(path);
            using IEnumerator<BrowserDownload> downloads = history.GetDownloads(cancellation.Token).GetEnumerator();
            Assert.True(downloads.MoveNext());
            cancellation.Cancel();
            Assert.ThrowsAny<OperationCanceledException>(() => downloads.MoveNext());
        }
        // A list that can't be read doesn't take the visits away.
        folder.Write("Safari/Downloads.plist", new byte[200_000]);
        using BrowserHistory limited = profile.LoadHistory(new BrowserHistoryLoadOptions { MaxInputBytes = 150_000 });
        Assert.Equal(3, limited.GetVisits().Count());
        Assert.ThrowsAny<IOException>(() => limited.GetDownloads().ToArray());
    }

    [Fact]
    public void FiltersKeepAPeriodAndSites() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Chromium);
        DateTimeOffset first = new DateTimeOffset(2026, 2, 3, 4, 5, 6, TimeSpan.Zero).AddTicks(1234560);

        // The start counts, the end doesn't.
        Assert.Equal(new[] { "Start", "Redirect" }, Titles(new BrowserHistoryLoadOptions { Since = first, Before = first.AddDays(1) }));
        Assert.Equal(new[] { "=1+1 <b>" }, Titles(new BrowserHistoryLoadOptions { Since = first.AddDays(1).AddTicks(1) }));
        Assert.Equal(new[] { "Redirect" }, Titles(new BrowserHistoryLoadOptions { Hosts = { "Example.ORG" } }));
        Assert.Empty(Titles(new BrowserHistoryLoadOptions { Hosts = { "ample.org" } }));
        using (BrowserHistory files = profile.LoadHistory(new BrowserHistoryLoadOptions { Hosts = { "example.com" }, Before = first.AddMinutes(1) }))
            Assert.Equal("report.pdf", Assert.Single(files.GetDownloads()).FileName);
        Assert.Throws<ArgumentException>(() => profile.LoadHistory(new BrowserHistoryLoadOptions { Since = first, Before = first }));
        Assert.Throws<ArgumentException>(() => profile.LoadHistory(new BrowserHistoryLoadOptions { Hosts = { "https://example.com/" } }));

        string[] Titles(BrowserHistoryLoadOptions options) {
            using BrowserHistory history = profile.LoadHistory(options);
            return history.GetVisits().Select(visit => visit.Title).ToArray();
        }
    }

    [Theory]
    [InlineData("https://example.com/a?token=secret#part", "https://example.com/a", "example.com")]
    [InlineData("https://me:secret@example.com:8080/a@b#x", "https://example.com:8080/a@b", "example.com")]
    [InlineData("https://example.com#access=secret", "https://example.com", "example.com")]
    [InlineData("http://me@[2001:db8::1]:80/?q", "http://[2001:db8::1]:80/", "[2001:db8::1]")]
    [InlineData("about:blank?secret", "about:blank", "")]
    [InlineData("view-source:https://me:secret@example.com/a@b", "view-source:https://example.com/a@b", "")]
    [InlineData("https://example.com:8080/@me/https://me:secret@example.net/", "https://example.com:8080/@me/https://example.net/", "example.com")]
    public void PrivatePartsOfAnAddressCanBeRemoved(string url, string expected, string host) {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Chromium, engine => engine.Run("DELETE FROM visits WHERE id>1").Run("UPDATE urls SET url=$1 WHERE id=1", url));
        using BrowserHistory history = profile.LoadHistory(new BrowserHistoryLoadOptions { RemoveQueryStrings = true });
        Assert.Equal(expected, Assert.Single(history.GetVisits()).Url);
        Assert.Equal(host, history.GetTopSites().SingleOrDefault()?.Host ?? "");
        Assert.DoesNotContain(history.GetDownloads(), download => download.Url.Contains("secret"));
    }

    // Columns newer Chromium versions have, and visits that use them. Older databases without them are read above.
    private static void WithSources(SqliteEngine engine) => engine
        .Run("ALTER TABLE visits ADD COLUMN opener_visit INTEGER").Run("ALTER TABLE visits ADD COLUMN external_referrer_url TEXT")
        .Run("UPDATE visits SET opener_visit=0,external_referrer_url=''")
        .Run("DELETE FROM visits WHERE id=4")
        .Run("UPDATE visits SET from_visit=1,transition=$1 WHERE id=2", 0x10000000)
        .Run("UPDATE visits SET from_visit=2 WHERE id=3")
        .Run("INSERT INTO visits(id,url,visit_time,from_visit,transition,opener_visit,external_referrer_url) VALUES" + string.Join(",", new[] {
            // Opened in a new tab; from an app; its source is gone; a link without a source; a search.
            (10, 0, 0x30000000, 1, "''"), (11, 0, 0x30000000, 0, "'https://me:secret@mail.example.net/read?key=secret#x'"), (12, 99, 0x30000000, 0, "''"),
            (13, 0, 0x30000000, 0, "''"), (14, 0, 0x32000005, 0, "''"),
            // Back to a typed page; Enter on the address of the open page; no kind the library knows.
            (15, 14, 0x33000001, 0, "''"), (16, 0, 0x32000008, 0, "''"), (17, 0, 0x300000FF, 0, "''")
        }.Select(visit => $"({visit.Item1},3,{HistoryFiles.Chromium + visit.Item1},{visit.Item2},{visit.Item3},{visit.Item4},{visit.Item5})")))
        .Run("ALTER TABLE downloads ADD COLUMN referrer VARCHAR").Run("ALTER TABLE downloads ADD COLUMN tab_url VARCHAR").Run("ALTER TABLE downloads ADD COLUMN mime_type VARCHAR")
        .Run("UPDATE downloads SET tab_url='https://example.com/list?token=secret',referrer='https://example.com/',mime_type='application/pdf' WHERE id=1")
        // The tab shows the address that was asked for.
        .Run("UPDATE downloads SET tab_url='https://example.org/b.zip',referrer='https://www.example.org/?s=secret',mime_type='' WHERE id=2")
        .Run("UPDATE downloads SET tab_url='',referrer='' WHERE id=3");

    private static string Source(string? url, object? more) => $"{url ?? "?"}|{more ?? "?"}";

    [Fact]
    public void ChromiumSaysWhereVisitsAndDownloadsCameFrom() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Chromium, WithSources);
        using (BrowserHistory history = profile.LoadHistory()) {
            Assert.Equal(new[] {
                "|True", "https://example.com/a?token=secret#part|False", "https://www.example.org/|False", "|False",
                "https://example.com/a?token=secret#part|False", "https://me:secret@mail.example.net/read?key=secret#x|False", "?|False", "?|False", "|False",
                "https://example.com/b|False", "?|True", "?|?"
            }, history.GetVisits().Select(visit => Source(visit.SourceUrl, visit.IsTyped)));
            Assert.Equal(new[] { "https://example.com/list?token=secret|application/pdf", "https://www.example.org/?s=secret|?", "|?" },
                history.GetDownloads().Select(download => Source(download.SourceUrl, download.MimeType)));
        }
        // The page of another site isn't shown to somebody who asked for one site.
        using BrowserHistory filtered = profile.LoadHistory(new BrowserHistoryLoadOptions { Hosts = { "example.com" } });
        Assert.DoesNotContain(filtered.GetVisits(), visit => visit.SourceUrl?.Contains("example.org") == true || visit.SourceUrl?.Contains("example.net") == true);
        Assert.Contains(filtered.GetVisits(), visit => visit.SourceUrl == "https://example.com/a?token=secret#part");
    }

    [Fact]
    public void FirefoxAndSafariSayWhatTheyKnowOfTheSource() {
        using var folder = new TemporaryFolder();
        using (BrowserHistory firefox = HistoryFiles.Profile(folder, BrowserKind.Firefox, engine =>
            engine.Run($"INSERT INTO moz_historyvisits VALUES(5,99,1,{HistoryFiles.Unix},1,0),(6,0,1,{HistoryFiles.Unix},1,0),(7,0,1,{HistoryFiles.Unix},3,0),(8,0,1,{HistoryFiles.Unix},0,0)")).LoadHistory()) {
            Assert.Equal(new[] { "|True", "https://example.com/a|False", "https://example.com/a|False", "https://example.com/a|False", "?|False", "?|False", "|False", "?|?" },
                firefox.GetVisits().Select(visit => Source(visit.SourceUrl, visit.IsTyped)));
            Assert.Equal("https://example.com/a|?", Assert.Single(firefox.GetDownloads().Select(download => Source(download.SourceUrl, download.MimeType))));
        }
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Safari, engine => engine.Run("UPDATE history_visits SET redirect_source=2 WHERE id=1"));
        folder.Write("Safari/Downloads.plist", HistoryFiles.SafariDownloads);
        using BrowserHistory safari = profile.LoadHistory();
        Assert.Equal(new[] { "https://example.org/old|?", "?|?", "?|?" }, safari.GetVisits().Select(visit => Source(visit.SourceUrl, visit.IsTyped)));
        Assert.All(safari.GetDownloads(), download => Assert.Equal("?|?", Source(download.SourceUrl, download.MimeType)));
    }

    [Fact]
    public void SourcesLoseTheirPrivatePartsEverywhere() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Chromium, WithSources);
        var options = new BrowserHistoryLoadOptions { RemoveQueryStrings = true };
        BrowserBackup.Create(new[] { profile }, folder.At("backup.zip"), new BrowserBackupOptions { History = options });
        BrowserBackup.Create(new[] { profile }, folder.At("complete.zip"), new BrowserBackupOptions { History = new BrowserHistoryLoadOptions() });
        BrowserBackupProfile stripped = Assert.Single(BrowserBackup.Load(folder.At("backup.zip")).Profiles), complete = Assert.Single(BrowserBackup.Load(folder.At("complete.zip")).Profiles);
        using BrowserHistory live = profile.LoadHistory(options), saved = stripped.LoadHistory(), later = complete.LoadHistory(options);
        string[] visits = live.GetVisits().Select(visit => Source(visit.SourceUrl, visit.IsTyped)).ToArray(), downloads = live.GetDownloads().Select(download => Source(download.SourceUrl, download.MimeType)).ToArray();
        Assert.Contains("https://mail.example.net/read|False", visits);
        Assert.Contains("https://example.com/list|application/pdf", downloads);

        // A backup keeps the difference between no source and an unknown one, and strips what was saved complete.
        foreach (BrowserHistory history in new[] { saved, later }) {
            Assert.Equal(visits, history.GetVisits().Select(visit => Source(visit.SourceUrl, visit.IsTyped)));
            Assert.Equal(downloads, history.GetDownloads().Select(download => Source(download.SourceUrl, download.MimeType)));
        }
        foreach (BrowserHistory history in new[] { live, saved, later }) {
            foreach (string extension in new[] { "csv", "json", "html" }) {
                history.SaveVisits(folder.At("visits." + extension));
                history.SaveDownloads(folder.At("downloads." + extension));
                string text = File.ReadAllText(folder.At("visits." + extension)) + File.ReadAllText(folder.At("downloads." + extension));
                Assert.DoesNotContain("secret", text);
                Assert.Contains("https://mail.example.net/read", text);
                Assert.Contains("application/pdf", text);
            }
        }
        Assert.Contains("<a href=\"https://mail.example.net/read\">", File.ReadAllText(folder.At("visits.html")));
    }

    [Fact]
    public void ReportsCountWhatWasShown() {
        using var folder = new TemporaryFolder();
        using BrowserHistory history = HistoryFiles.Profile(folder, BrowserKind.Chromium, engine =>
            engine.Run($"INSERT INTO visits(url,visit_time,transition) SELECT 2,{HistoryFiles.Chromium}+value,{0x30000000} FROM (SELECT 0 AS value UNION SELECT 1)").Run("UPDATE urls SET hidden=0")).LoadHistory();
        // The first half of the redirect doesn't count.
        Assert.Equal(new[] { "example.com 3", "www.example.org 2" }, history.GetTopSites().Select(site => $"{site.Host} {site.VisitCount}"));
        BrowserSiteVisits top = Assert.Single(history.GetTopSites(1));
        Assert.Equal(TimeSpan.FromHours(25), top.LastVisit - top.FirstVisit);
        Assert.Equal(new[] { "2026-02-03 3 2", "2026-02-04 2 1" }, Days(TimeZoneInfo.Utc));
        // At 04:05 UTC it is still the day before in this zone.
        Assert.Equal(new[] { "2026-02-02 3 2", "2026-02-03 1 1", "2026-02-04 1 1" }, Days(TimeZoneInfo.CreateCustomTimeZone("west", TimeSpan.FromHours(-5), "west", "west")));

        string[] Days(TimeZoneInfo zone) => history.GetDailyVisits(zone).Select(day => $"{day.Date:yyyy-MM-dd} {day.VisitCount} {day.SiteCount}").ToArray();
    }

    [Fact]
    public void ExportsAreCompleteAndHarmless() {
        using var folder = new TemporaryFolder();
        using BrowserHistory history = HistoryFiles.Profile(folder, BrowserKind.Chromium, engine => engine.Run("UPDATE urls SET url='javascript:alert(\"x\")' WHERE id=2")).LoadHistory();

        OfficeConversionReport report = history.SaveVisits(folder.At("a.csv"));
        string[] rows = File.ReadAllLines(folder.At("a.csv"));
        Assert.Equal("Time,Url,Title,Type,VisitCount,DurationSeconds,IsSynced,IsHidden,SourceUrl,IsTyped", rows[0]);
        Assert.Equal("2026-02-03T04:05:06.123456Z,https://example.com/a?token=secret#part,Start,Typed,3,0.9,false,false,,true", rows[1]);
        Assert.Contains(",'=1+1 <b>,", rows[3]);
        Assert.Equal(5, rows.Length);
        Assert.Equal(new[] { (OfficeConversionLossKind.Omission, true), (OfficeConversionLossKind.Approximation, true) }, report.Diagnostics.Select(item => (item.LossKind, item.Message.Contains(item.LossKind == OfficeConversionLossKind.Omission ? "no longer knows" : "apostrophe"))));

        history.SaveDownloads(folder.At("a.json"));
        OfficeIMO.Json.JsonData json = OfficeIMO.Json.JsonData.Parse(File.ReadAllText(folder.At("a.json")));
        Assert.True(json.TryGetProperty("downloads", out OfficeIMO.Json.JsonData downloads));
        Assert.Equal(3, downloads.Items.Count);
        Assert.True(downloads.Items[0].TryGetProperty("receivedBytes", out OfficeIMO.Json.JsonData size));
        Assert.Equal(100, size.GetDouble());

        history.SaveVisits(folder.At("a.html"), new BrowserHistorySaveOptions { TimeZone = TimeZoneInfo.Utc });
        string page = File.ReadAllText(folder.At("a.html"));
        Assert.Contains("<td>example.com</td><td>3</td>", page);
        Assert.Contains("=1+1 &lt;b&gt;", page);
        Assert.Contains("<td>javascript:alert(&quot;x&quot;)</td>", page);
        Assert.Contains("<a href=\"https://example.com/b\">", page);

        Assert.Throws<OfficeConversionException>(() => history.SaveVisits(folder.At("strict.json"), new BrowserHistorySaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.False(File.Exists(folder.At("strict.json")));
        Assert.Throws<NotSupportedException>(() => history.SaveVisits(folder.At("a.xlsx")));
        history.Dispose();
        Assert.Throws<ObjectDisposedException>(() => history.GetVisits());
    }

    [Fact]
    public void ReadingSaysWhatItLeftOut() {
        using var folder = new TemporaryFolder();
        using BrowserHistory history = HistoryFiles.Profile(folder, BrowserKind.Chromium).LoadHistory();

        IEnumerable<BrowserVisit> visits = history.GetVisits();
        using (IEnumerator<BrowserVisit> partial = visits.GetEnumerator()) partial.MoveNext();
        Assert.Empty(history.Diagnostics);
        Assert.Equal(4, visits.Count());
        OfficeDiagnostic omitted = Assert.Single(history.Diagnostics);
        // Every pass over the same result counts from zero.
        Assert.Equal(4, visits.Count());
        Assert.Equal(omitted.Message, Assert.Single(history.Diagnostics).Message);
        Assert.Contains("(1 item)", omitted.Message);
        Assert.Equal(OfficeConversionLossKind.Omission, omitted.LossKind);
        Assert.Contains("no longer knows", omitted.Message);
        Assert.Equal(3, history.GetDownloads().Count());
        Assert.Empty(history.Diagnostics);
    }

    [Fact]
    public void HtmlSaysWhichTextItCannotHold() {
        using var folder = new TemporaryFolder();
        using BrowserHistory history = HistoryFiles.Profile(folder, BrowserKind.Chromium, engine => engine.Run("DELETE FROM visits WHERE id>1").Run("UPDATE urls SET title=$1 WHERE id=1", "a\u0001b\u0002")
            .Run("UPDATE downloads SET target_path=$1 WHERE id=1", "/home/me/\u0001.pdf")).LoadHistory();
        var strict = new BrowserHistorySaveOptions { LossPolicy = OfficeLossPolicy.Fail };
        foreach (OfficeConversionReport report in new[] { history.SaveVisits(folder.At("a.html")), history.SaveDownloads(folder.At("b.html")) }) {
            OfficeDiagnostic lost = Assert.Single(report.Diagnostics);
            Assert.Equal((OfficeConversionLossKind.Omission, true), (lost.LossKind, lost.Message.Contains("Control characters are removed (1 item)")));
        }
        Assert.Throws<OfficeConversionException>(() => history.SaveVisits(folder.At("c.html"), strict));
        Assert.Throws<OfficeConversionException>(() => history.SaveDownloads(folder.At("c.html"), strict));
        history.SaveVisits(folder.At("c.json"), strict);
    }

    [Theory]
    [InlineData(BrowserHistoryFormat.Csv, "Started,Ended,FileName,Path,Url,State,ReceivedBytes,TotalBytes,SourceUrl,MimeType")]
    [InlineData(BrowserHistoryFormat.Json, "{\"browser\":\"Safari\",\"downloads\":[]}")]
    [InlineData(BrowserHistoryFormat.Html, "<th>Started</th>")]
    public void AnEmptyListIsStillAFile(BrowserHistoryFormat format, string expected) {
        using var folder = new TemporaryFolder();
        using BrowserHistory history = HistoryFiles.Profile(folder, BrowserKind.Safari).LoadHistory();
        using var output = new MemoryStream();
        history.SaveDownloads(output, new BrowserHistorySaveOptions { Format = format });
        Assert.Contains(expected, Encoding.UTF8.GetString(output.ToArray()).Replace("\n", ""));
    }

    [Fact]
    public void ProblemsSayWhatToDo() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Chromium);
        string path = folder.At("Chromium/Default/History");
        Assert.Throws<OfficeLimitExceededException>(() => profile.LoadHistory(new BrowserHistoryLoadOptions { MaxInputBytes = 1000 }));
        if (Path.DirectorySeparatorChar == '\\') {
            using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Assert.Contains("Close all its windows", Assert.Throws<IOException>(() => profile.LoadHistory()).Message);
        }
        // The root page of the visits is damaged, which only reading them can find.
        byte[] file = File.ReadAllBytes(path);
        using (var engine = new SqliteEngine(path)) file[(int)(((long)engine.Scalar("SELECT rootpage FROM sqlite_master WHERE name='visits'")! - 1) * (long)engine.Scalar("PRAGMA page_size")!)] = 99;
        File.WriteAllBytes(path, file);
        using (BrowserHistory history = profile.LoadHistory()) Assert.Throws<OfficeInvalidFileException>(() => history.GetVisits().ToArray());
        File.WriteAllText(path, new string('x', 5000));
        Assert.Throws<OfficeInvalidFileException>(() => profile.LoadHistory());
        File.Delete(path);
        Assert.Throws<FileNotFoundException>(() => profile.LoadHistory());
    }

    [Fact]
    public void ABackupHoldsHistoryOnlyWhenAsked() {
        using var folder = new TemporaryFolder();
        // The longest visit is one of 60 years.
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Chromium, engine => engine.Run("UPDATE visits SET visit_duration=1900000000123456 WHERE id=1"));
        folder.Write("Chromium/Default/Bookmarks", File.ReadAllBytes(BrowserTestFiles.Fixture("chrome-159.json")));
        BrowserBackupProfile without = Assert.Single(BrowserBackup.Create(new[] { profile }, folder.At("plain.zip")).Profiles);
        Assert.False(without.HasHistory);
        Assert.Throws<InvalidOperationException>(() => without.LoadHistory());

        BrowserBackup.Create(new[] { profile }, folder.At("full.zip"), new BrowserBackupOptions { History = new BrowserHistoryLoadOptions { RemoveQueryStrings = true } });
        using (var archive = System.IO.Compression.ZipFile.OpenRead(folder.At("full.zip"))) {
            Assert.Equal(new[] { "profiles/1/history/downloads.jsonl", "profiles/1/history/visits.jsonl" }, archive.Entries.Select(entry => entry.FullName).Where(name => name.Contains("history")).OrderBy(name => name));
            foreach (var entry in archive.Entries) {
                using var reader = new StreamReader(entry.Open());
                Assert.DoesNotContain("secret", reader.ReadToEnd());
            }
        }
        BrowserBackup backup = BrowserBackup.Load(folder.At("full.zip"));
        Assert.Contains(backup.Diagnostics, diagnostic => diagnostic.Message.Contains("no longer knows"));
        using BrowserHistory saved = Assert.Single(backup.Profiles).LoadHistory(), live = profile.LoadHistory(new BrowserHistoryLoadOptions { RemoveQueryStrings = true });
        Assert.Equal(live.GetVisits().Select(Show), saved.GetVisits().Select(Show));
        Assert.Equal(TimeSpan.FromTicks(19000000001234560), saved.GetVisits().First().Duration);
        Assert.Equal(live.GetDownloads().Select(Show), saved.GetDownloads().Select(Show));
        Assert.Equal(4, backup.Profiles[0].LoadBookmarks().GetBookmarks().Count);
    }

    [Fact]
    public void AnAddressSharedByManyRowsIsReadOnce() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Firefox,
            engine => engine.Run("INSERT INTO moz_bookmarks(id,type,fk,parent,position,title) VALUES(20,1,1,3,3,'Again')")
                .Run("UPDATE moz_places SET url='https://example.com/a?q=1' WHERE id=1"));

        string[] addresses = profile.LoadBookmarks().GetBookmarks().Select(bookmark => bookmark.Url).Where(url => url == "https://example.com/a?q=1").ToArray();
        Assert.Equal(2, addresses.Length);
        Assert.Same(addresses[0], addresses[1]);

        // Leaving out the query string makes a new text, once for each page.
        using BrowserHistory history = profile.LoadHistory(new BrowserHistoryLoadOptions { RemoveQueryStrings = true });
        string[] shown = history.GetVisits().Select(visit => visit.Url).Where(url => url == "https://example.com/a").ToArray();
        Assert.Equal(2, shown.Length);
        Assert.Same(shown[0], shown[1]);
        // So is the host the reports count by.
        BrowserVisit[] visits = history.GetVisits().Where(visit => visit.Url == "https://example.com/a").ToArray();
        Assert.Same(visits[0].Host, visits[1].Host);
    }

    [Fact]
    public void FirefoxBookmarksAreReadAsTheyAreNow() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Firefox);
        folder.Write("Firefox/bookmarkbackups/bookmarks-2026-03-01.json", File.ReadAllBytes(BrowserTestFiles.Fixture("firefox-backup.json")));
        const string date = "2026-02-03T04:05:06.1234560+00:00|";
        string[] expected = {
            "toolbar/Folder/|" + date,
            "toolbar/Folder/Inside -> https://ads.example.net/|||work||",
            "toolbar/---|" + date,
            "toolbar/Last -> https://example.com/a|" + date + "2026-02-03T05:05:06.1234560+00:00|news,work|ex|"
        };
        BrowserBookmarks bookmarks = profile.LoadBookmarks();
        Assert.Equal(expected, BrowserTestFiles.Describe(bookmarks));
        Assert.Contains("\"postData\":\"q=%s\"", BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.FirefoxJson).Replace(" ", ""));

        // A database that can't be read leaves the older backup, which says how old it is.
        string path = folder.At("Firefox/places.sqlite");
        byte[] newer = File.ReadAllBytes(path);
        newer[19] = 3;
        using (var engine = new SqliteEngine(path)) engine.Run("PRAGMA writable_schema=ON").Run("UPDATE sqlite_master SET sql='CREATE TABLE moz_bookmarks(a GENERATED AS)' WHERE name='moz_bookmarks'");
        AssertOlder("defined in a way this library can't read");
        File.WriteAllBytes(path, newer);
        AssertOlder("newer SQLite version");
        File.WriteAllText(path, new string('x', 5000));
        AssertOlder("isn't an SQLite database");

        void AssertOlder(string reason) {
            BrowserBookmarks older = profile.LoadBookmarks();
            Assert.Contains(older.GetBookmarks(), bookmark => bookmark.Title == "Tagged");
            Assert.Contains(older.LoadDiagnostics, diagnostic => diagnostic.Message.Contains("backup from 2026-03-01") && diagnostic.Message.Contains(reason));
        }
    }

    [Fact]
    public void AnImportIsPlannedWithTheBookmarksItsStateDescribes() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Firefox);
        BrowserBookmarks source = BrowserBookmarks.Create();
        source.Toolbar.AddBookmark("Has it", "https://example.com/a");
        using var engine = new SqliteEngine(folder.At("Firefox/places.sqlite"));
        int copies = 0;
        // Firefox takes the bookmark out after the first reading and puts it back after planning.
        SqliteSnapshot.StepForTests.Value = step => {
            if (step == SqliteSnapshot.Step.Copied) copies++;
            else if (step == SqliteSnapshot.Step.Copying && copies == 1) engine.Run("UPDATE moz_bookmarks SET fk=2 WHERE id=7");
        };
        BrowserRestorePlan plan;
        try {
            plan = profile.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("import.html") });
        } finally {
            SqliteSnapshot.StepForTests.Value = null;
        }
        engine.Run("UPDATE moz_bookmarks SET fk=1 WHERE id=7");
        Assert.Empty(plan.Changes.Added);
        Assert.Null(plan.Apply().OutputPath);
    }

    [Fact]
    public void AFirefoxImportLeavesOutWhatTheDatabaseHas() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Firefox);
        BrowserBookmarks source = BrowserBookmarks.Create();
        source.Toolbar.AddBookmark("Has it", "https://example.com/a");
        source.Toolbar.AddBookmark("New", "https://example.com/new");
        BrowserRestorePlan plan = profile.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("import.html") });
        Assert.DoesNotContain(plan.Diagnostics, diagnostic => diagnostic.Message.Contains("twice"));

        // Firefox adds visits all the time. Only a changed bookmark makes the plan out of date.
        string path = folder.At("Firefox/places.sqlite");
        using (var engine = new SqliteEngine(path)) engine.Run("INSERT INTO moz_historyvisits VALUES(9,0,1,1,1,0)");
        Assert.Equal("New", Assert.Single(BrowserBookmarks.Load(plan.Apply().OutputPath!).GetBookmarks()).Title);
        BrowserRestorePlan late = profile.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("late.html") });
        using (var engine = new SqliteEngine(path)) engine.Run("DELETE FROM moz_bookmarks WHERE id=7");
        Assert.Contains("Plan it again", Assert.ThrowsAny<Exception>(() => late.Apply()).Message);
        Assert.False(File.Exists(folder.At("late.html")));

        // Without a readable database and backup everything is in the file, and the plan says what that means.
        File.WriteAllText(path, new string('x', 5000));
        BrowserRestorePlan blind = profile.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("blind.html") });
        Assert.Contains(blind.Diagnostics, diagnostic => diagnostic.Message.Contains("can end up twice"));
        Assert.Equal(2, BrowserBookmarks.Load(blind.Apply().OutputPath!).GetBookmarks().Count);
    }
}
