using System.IO.Compression;
using OfficeIMO.Excel;
using OfficeIMO.Tool.Agent;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class AgentRankedSearchTests {
    private const string Markdown =
        "# Travel\n\nBook travel through the portal. Revenue rules are separate.\n\n" +
        "# Revenue\n\nRevenue grew. Subscription revenue and services revenue rose.\n\n" +
        "# Notes\n\nArrows like -> and => appear in the appendix.\n";

    [Fact]
    public async Task DocumentSearchRanksHitsAndPagesInRankOrder() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-agent-ranked-" + Guid.NewGuid().ToString("N") + ".md");
        try {
            await File.WriteAllTextAsync(path, Markdown);
            var service = new OfficeImoAgentService();

            AgentSearchResult all = await service.SearchAsync(path, "REVENUE", take: 10);
            Assert.True(all.Results.Count >= 2);
            Assert.All(all.Results, hit => Assert.NotNull(hit.Score));
            Assert.Equal(all.Results.Select(static hit => hit.Score!.Value).OrderByDescending(static score => score),
                all.Results.Select(static hit => hit.Score!.Value));
            Assert.Contains("Subscription revenue", all.Results[0].Snippet, StringComparison.Ordinal);

            AgentSearchResult first = await service.SearchAsync(path, "revenue", take: 1);
            Assert.Equal(1, first.NextCursor);
            AgentSearchResult second = await service.SearchAsync(path, "revenue", take: 1, cursor: 1);
            Assert.Equal(all.Results[0].Id, Assert.Single(first.Results).Id);
            Assert.Equal(all.Results[1].Id, Assert.Single(second.Results).Id);

            AgentSearchHit phrase = Assert.Single((await service.SearchAsync(path, "\"services revenue\"")).Results);
            Assert.Equal(all.Results[0].Id, phrase.Id);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task DocumentSearchDoesNotAdvertiseContinuationAfterRankedWorkLimit() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string path = Path.Combine(temporary.Path, "terms.md");
        await File.WriteAllTextAsync(path, string.Join("\n\n", Enumerable.Range(0, 130)
            .Select(index => "# Section " + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\n\nledgerterm" +
                index.ToString("D3", System.Globalization.CultureInfo.InvariantCulture))));
        var service = new OfficeImoAgentService();

        AgentSearchResult last = await service.SearchAsync(path, "ledgerterm*", take: 10, cursor: 120);
        Assert.Equal(8, last.Returned);
        Assert.True(last.SearchLimitReached);
        Assert.True(last.Truncated);
        Assert.Null(last.NextCursor);

        AgentSearchResult afterLast = await service.SearchAsync(path, "ledgerterm*", take: 10, cursor: 128);
        Assert.Empty(afterLast.Results);
        Assert.True(afterLast.SearchLimitReached);
        Assert.Null(afterLast.NextCursor);
    }

    [Fact]
    public async Task SearchAndFetchKeepWorkbookRangeCoordinates() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string path = Path.Combine(temporary.Path, "workbook.xlsx");
        using (ExcelDocument workbook = ExcelDocument.Create(path)) {
            ExcelSheet sheet = workbook.AddSheet("PeriodDetail");
            sheet.Cell(1, 1).SetValue("Name");
            sheet.Cell(2, 1).SetValue("Budgetmarker");
            workbook.Save();
        }
        var service = new OfficeImoAgentService();

        AgentSearchResult search = await service.SearchAsync(path, "Budgetmarker");
        AgentSearchHit hit = Assert.Single(search.Results);
        Assert.Equal("PeriodDetail", hit.Location?.Sheet);
        Assert.Equal("A1:A2", hit.Location?.A1Range);
        Assert.Null(hit.Location?.Page);
        Assert.Equal("read", search.Extraction?.Status);

        AgentFetchResult fetch = await service.FetchAsync(search.SourceId, hit.Id);
        Assert.Equal(hit.Location!.Sheet, fetch.Location?.Sheet);
        Assert.Equal(hit.Location.A1Range, fetch.Location?.A1Range);
        Assert.Contains("Budgetmarker", fetch.Content, StringComparison.Ordinal);
    }

    [Fact]
    public async Task EmptyImageSearchReportsThatRecognitionIsNeeded() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string path = Path.Combine(temporary.Path, "page.png");
        await File.WriteAllBytesAsync(path, Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII="));
        var service = new OfficeImoAgentService();

        AgentSearchResult search = await service.SearchAsync(path, "Invoice");
        Assert.Empty(search.Results);
        Assert.Equal("needs-ocr", search.Extraction?.Status);
        Assert.Equal(1, search.Extraction?.OcrCandidateCount);
        Assert.Null(search.NextCursor);
    }

    [Fact]
    public async Task SearchFetchesTheMatchingArchiveMemberWhenBasenamesRepeat() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string path = Path.Combine(temporary.Path, "records.zip");
        using (ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Create)) {
            await WriteEntryAsync(archive, "a/notes.md", "# Notes\n\nAlphaarchive marker.");
            await WriteEntryAsync(archive, "b/notes.md", "# Notes\n\nBetaarchive marker.");
        }

        var service = new OfficeImoAgentService();
        AgentSearchResult first = await service.SearchAsync(path, "Alphaarchive");
        AgentSearchResult second = await service.SearchAsync(path, "Betaarchive");
        AgentSearchHit firstHit = Assert.Single(first.Results);
        AgentSearchHit secondHit = Assert.Single(second.Results);
        Assert.NotEqual(firstHit.Id, secondHit.Id);
        Assert.EndsWith("::a/notes.md", firstHit.Location?.Path, StringComparison.Ordinal);
        Assert.EndsWith("::b/notes.md", secondHit.Location?.Path, StringComparison.Ordinal);
        AgentFetchResult fetch = await service.FetchAsync(second.SourceId, secondHit.Id);
        Assert.Equal(secondHit.Location?.Path, fetch.Location?.Path);
        Assert.Contains("Betaarchive marker.", fetch.Content, StringComparison.Ordinal);
        Assert.DoesNotContain("Alphaarchive marker.", fetch.Content, StringComparison.Ordinal);

        string legacyId = AgentOpaqueId.Decode(secondHit.Id).Value.Split('|', 3)[2];
        Assert.Equal(legacyId, AgentOpaqueId.Decode(firstHit.Id).Value.Split('|', 3)[2]);
        await Assert.ThrowsAsync<AgentUsageException>(() =>
            service.FetchAsync(second.SourceId, AgentOpaqueId.Encode("block", legacyId)));

        string other = Path.Combine(temporary.Path, "copy.zip");
        File.Copy(path, other);
        AgentSearchResult otherSource = await service.SearchAsync(other, "Betaarchive");
        Assert.NotEqual(second.SourceId, otherSource.SourceId);
        await Assert.ThrowsAsync<AgentUsageException>(() => service.FetchAsync(otherSource.SourceId, secondHit.Id));

        static async Task WriteEntryAsync(ZipArchive archive, string name, string content) {
            using var writer = new StreamWriter(archive.CreateEntry(name).Open());
            await writer.WriteAsync(content);
        }
    }

    [Fact]
    public async Task BoundedFetchContinuesWithoutSplittingUnicodeCharacters() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string path = Path.Combine(temporary.Path, "unicode.md");
        const string prefix = "Marker ";
        string content = prefix + string.Concat(Enumerable.Repeat("\U0001f34e", 64));
        await File.WriteAllTextAsync(path, content);
        var service = new OfficeImoAgentService();
        AgentSearchResult search = await service.SearchAsync(path, "Marker");
        string id = Assert.Single(search.Results).Id;

        var fetched = new StringBuilder();
        int cursor = 0;
        while (true) {
            AgentFetchResult fetch = await service.FetchAsync(search.SourceId, id, cursor,
                maxOutputCharacters: OfficeImoAgentService.MinimumOutputCharacters);
            Assert.NotEmpty(fetch.Content);
            Assert.False(char.IsHighSurrogate(fetch.Content[^1]));
            fetched.Append(fetch.Content);
            if (fetch.NextCursor is not int next) break;
            Assert.InRange(next, cursor + 1, content.Length);
            cursor = next;
        }
        Assert.Equal(content, fetched.ToString());
        await Assert.ThrowsAsync<AgentUsageException>(() => service.FetchAsync(search.SourceId, id, prefix.Length + 1));
    }

    [Fact]
    public async Task QueriesWithoutWordsKeepLiteralMatching() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-agent-literal-" + Guid.NewGuid().ToString("N") + ".md");
        try {
            await File.WriteAllTextAsync(path, Markdown);
            var service = new OfficeImoAgentService();

            AgentSearchHit arrow = Assert.Single((await service.SearchAsync(path, "->")).Results);
            Assert.Null(arrow.Score);
            Assert.Contains("->", arrow.Snippet, StringComparison.Ordinal);

            AgentSearchResult fragment = await service.SearchAsync(path, "ubscript");
            Assert.All(fragment.Results, hit => Assert.Null(hit.Score));
            Assert.NotEmpty(fragment.Results);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
