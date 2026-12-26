using System.Globalization;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class ThunderbirdSummaryReaderTests {
    private const string Header = "// <!-- <mdb:mork:z v=\"1.4\"/> -->\n";

    [Fact]
    public void ReadsFolderInfoAndMessageRowsFromSummaryFixture() {
        ThunderbirdSummary summary = ReadFixture("Inbox.msf");

        ThunderbirdSummaryFolderInfo folder = Assert.IsType<ThunderbirdSummaryFolderInfo>(summary.FolderInfo);
        Assert.Equal("Inbox", folder.Name);
        Assert.Equal(3, folder.MessageCount);
        Assert.Equal(1, folder.UnreadCount);
        Assert.Equal(0x1F40, folder.FolderLength);
        Assert.Equal(0x200, folder.ExpungedBytes);
        Assert.Equal(3u, folder.HighWaterMessageKey);
        Assert.Equal("UTF-8", folder.CharacterSet);
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(0x65A00100), folder.FolderDate);

        Assert.Equal(new uint[] { 1, 2, 3 }, summary.Messages.Select(message => message.Key));
        ThunderbirdSummaryMessage first = summary.Messages[0];
        Assert.Equal("Quarterly report", first.Subject);
        Assert.Equal("Alice Example <alice@example.com>", first.Sender);
        Assert.Equal("report-1@example.com", first.MessageId);
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(0x65A00000), first.Date);
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(0x65A00010), first.ReceivedDate);
        Assert.Equal(1234, first.Length);
        Assert.Equal(12, first.LineCount);
        Assert.Equal("0", first.StoreToken);
        Assert.Equal(ThunderbirdMessageFlags.Read, first.Flags);
        Assert.True(first.IsRead);

        ThunderbirdSummaryMessage second = summary.Messages[1];
        Assert.Equal("Re: Zażółć gęślą jaźń", second.Subject);
        Assert.Equal("Zoë <zoe@example.com>", second.Sender);
        Assert.Equal("carol@example.com, dave@example.com", second.CcList);
        Assert.True(second.IsRead && second.IsFlagged && second.IsReplied);
        Assert.True((second.Flags & ThunderbirdMessageFlags.HasAttachments) != 0);
        Assert.Equal(new[] { "$important", "todo" }, second.Keywords);
        Assert.Equal(1u, second.ThreadParentKey);

        ThunderbirdSummaryMessage third = summary.Messages[2];
        Assert.Equal("Notes (draft) and a back\\slash", third.Subject);
        Assert.False(third.IsRead);

        ThunderbirdSummaryTable threads = Assert.Single(summary.Tables,
            table => table.Kind == "ns:msg:db:table:kind:thread");
        Assert.Equal(2, threads.Rows.Count);
        Assert.Empty(summary.Diagnostics);
    }

    [Fact]
    public void AbortedGroupDoesNotChangeRows() {
        ThunderbirdSummary summary = ReadFixture("Inbox.msf");

        Assert.Equal("Quarterly report", summary.Messages[0].Subject);
        Assert.True(summary.Messages[0].IsRead);
    }

    [Fact]
    public void CutsReplaceRowCellsAndRemoveRowsFromTables() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(82=flags)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=First)(^82=1)] [2(^81=Second)] }\n" +
            "@$${1{@[-1(^81=First edited)]{1:^80 -2}@$$}1}@\n";

        ThunderbirdSummary summary = Read(text);

        ThunderbirdSummaryMessage message = Assert.Single(summary.Messages);
        Assert.Equal("First edited", message.Subject);
        Assert.False(message.Cells.ContainsKey("flags"));
    }

    [Fact]
    public void InterruptedTrailingGroupIsReportedAndIgnored() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Kept)] }\n" +
            "@$${2{@[1(^81=Half written)]";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal("Kept", Assert.Single(summary.Messages).Subject);
        Assert.Contains(summary.Diagnostics, diagnostic => diagnostic.Code == "THUNDERBIRD_SUMMARY_GROUP_INCOMPLETE");
    }

    [Fact]
    public void LoadReportNamesAnInterruptedGroup() {
        var reports = new List<OfficeConversionReport>();
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Kept)] }\n" +
            "@$${2{@[1(^81=Half written)]";

        Read(text, new ThunderbirdSummaryLoadOptions { OnReport = reports.Add });

        Assert.Contains(Assert.Single(reports).Diagnostics,
            diagnostic => diagnostic.Code == "THUNDERBIRD_SUMMARY_GROUP_INCOMPLETE");
    }

    [Fact]
    public void UnterminatedGroupFollowedByAnotherGroupIsIgnored() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Kept)] }\n" +
            "@$${1{@[1(^81=Half written)]\n" +
            "@$${2{@[2(^81=Next)]{1:^80 2}@$$}2}@\n";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal(new[] { "Kept", "Next" }, summary.Messages.Select(message => message.Subject));
        Assert.Contains(summary.Diagnostics, diagnostic => diagnostic.Code == "THUNDERBIRD_SUMMARY_GROUP_INCOMPLETE");
    }

    [Fact]
    public void GroupClosedWithAnotherIdIsIgnored() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Original)] }\n" +
            "@$${1{@[1(^81=Changed)]@$$}2}@\n";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal("Original", Assert.Single(summary.Messages).Subject);
        Assert.Contains(summary.Diagnostics, diagnostic => diagnostic.Code == "THUNDERBIRD_SUMMARY_GROUP_INCOMPLETE");
    }

    [Fact]
    public void GroupIdsAreComparedAsHexadecimalNumbers() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Original)] }\n" +
            "@$${1{@[1(^81=Changed)]@$$}01}@\n";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal("Changed", Assert.Single(summary.Messages).Subject);
        Assert.Empty(summary.Diagnostics);
    }

    [Fact]
    public void RowPositionSuffixMovesRowsWithinTable() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=First)] [2(^81=Second)] [3(^81=Third)] }\n" +
            "@$${1{@{1:^80 3!\n  0 [1(^81=First edited)]!5}@$$}1}@\n";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal(new[] { "Third", "Second", "First edited" }, summary.Messages.Select(message => message.Subject));
    }

    [Fact]
    public void RowPositionsHoldInATableOfThousandsOfRows() {
        const int count = 5000;
        var expected = new List<string>();
        var rows = new StringBuilder();
        for (int id = 1; id <= count; id++) {
            // Every row goes to the front, the middle or the end, and every seventh one moves again later.
            int position = (id % 3) switch { 0 => 0, 1 => expected.Count / 2, _ => expected.Count };
            string name = id.ToString("X", CultureInfo.InvariantCulture);
            expected.Insert(position, name);
            rows.Append(name).Append('!').Append(position.ToString("X", CultureInfo.InvariantCulture)).Append(' ');
        }
        for (int id = 7; id <= count; id += 7) {
            string name = id.ToString("X", CultureInfo.InvariantCulture);
            expected.Remove(name);
            expected.Insert(id / 2, name);
            rows.Append(name).Append('!').Append((id / 2).ToString("X", CultureInfo.InvariantCulture)).Append(' ');
        }
        const string head = Header + "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)>\n[1:^80 (^81=First)]\n";

        ThunderbirdSummary summary = Read(head + "{1:^80 " + rows + "}\n{2:^80 1 }\n");

        Assert.Equal(expected, summary.Tables[0].Rows.Select(row => row.Id));
        // Tables that list one row share it. Copies would let a small file fill the memory.
        Assert.Same(summary.Tables[0].Rows.Single(row => row.Id == "1"), Assert.Single(summary.Tables[1].Rows));
    }

    [Fact]
    public void RawLineBreaksStayInValuesWhileBackslashContinuesLine() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(82=sender)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=One\nTwo)(^82=Ali\\\nce)] }\n";

        ThunderbirdSummary summary = Read(text);

        ThunderbirdSummaryMessage message = Assert.Single(summary.Messages);
        Assert.Equal("One\nTwo", message.Subject);
        Assert.Equal("Alice", message.Sender);
    }

    [Fact]
    public void AcceptsLineBreaksBeforeValueSeparators() {
        string text = Header +
            "< <(a\n  =c)> (80=ns:msg:db:row:scope:msgs:all)(81\n  =subject)(82=sender)(83=ns:msg:db:table:kind:msgs)>\n" +
            "<(90\n  = Hello)>\n" +
            "{1:^80 {(k^83:c)} [1(^81\n  ^90)(sender\n  =Alice)] }\n";

        ThunderbirdSummary summary = Read(text);

        ThunderbirdSummaryMessage message = Assert.Single(summary.Messages);
        Assert.Equal(" Hello", message.Subject);
        Assert.Equal("Alice", message.Sender);
        Assert.Empty(summary.Diagnostics);
    }

    [Fact]
    public void PaddedIdentifiersNameTheSameRowAndAtom() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "<(9A=Atom subject)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Original)] }\n" +
            "@$${1{@[01(^0081^009a)]@$$}1}@\n";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal("Atom subject", Assert.Single(summary.Messages).Subject);
        Assert.Empty(summary.Diagnostics);
    }

    [Fact]
    public void HeaderDecodingWarningsRespectDiagnosticBound() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81==?x-nonexistent?B?SGVsbG8=?=)] [2(^81==?x-nonexistent?B?SGVsbG8=?=)] }\n";

        Assert.NotEmpty(Read(text).Diagnostics);
        Assert.Single(Read(text, new ThunderbirdSummaryLoadOptions { MaxDiagnostics = 1 }).Diagnostics);
    }

    [Fact]
    public void ProjectionStopsWhenCancellationIsRequested() {
        byte[] data = Encoding.UTF8.GetBytes(Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=First)] [2(^81=Second)] }\n");
        var diagnostics = new List<EmailDiagnostic>();
        var parser = new MorkParser(data, ThunderbirdSummaryLoadOptions.Defaults, diagnostics);
        parser.Parse(CancellationToken.None);
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() => ThunderbirdSummaryReader.Project(parser, diagnostics,
            ThunderbirdSummaryLoadOptions.Defaults, cancellation.Token));
    }

    [Fact]
    public void RejectsDataWithoutMorkHeader() {
        var exception = Assert.Throws<OfficeInvalidFileException>(() => Read("From sender@example.com\n"));

        Assert.Equal(0, exception.Offset);
        Assert.Contains("line 1)", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ReportsLineOfUnterminatedValue() {
        string text = Header + "< <(a=c)> (80=subject)>\n<(90=never closed\n";

        var exception = Assert.Throws<OfficeInvalidFileException>(() => Read(text));

        Assert.Contains("not terminated", exception.Message, StringComparison.Ordinal);
        Assert.Contains("line 4)", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RejectsInvalidByteEscape() {
        string text = Header + "<(90=bad $Z1 escape)>\n";

        Assert.Throws<OfficeInvalidFileException>(() => Read(text));
    }

    [Fact]
    public void EnforcesRowAndInputBounds() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)>\n" +
            "{1:^80 [1(^81=a)] [2(^81=b)] }\n";

        var rows = Assert.Throws<OfficeLimitExceededException>(() =>
            Read(text, new ThunderbirdSummaryLoadOptions { MaxRows = 1 }));
        Assert.Equal(nameof(ThunderbirdSummaryLoadOptions.MaxRows), rows.LimitName);
        Assert.Throws<OfficeLimitExceededException>(() =>
            Read(text, new ThunderbirdSummaryLoadOptions { MaxInputBytes = 16 }));
        Assert.Throws<OfficeLimitExceededException>(() =>
            Read(text, new ThunderbirdSummaryLoadOptions { MaxValueBytes = 4 }));
    }

    [Fact]
    public void ReportsUnresolvedAtomReferences() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)>\n" +
            "{1:^80 [1(^81^C7)] }\n";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal(string.Empty, Assert.Single(summary.Messages).Subject);
        Assert.Contains(summary.Diagnostics, diagnostic => diagnostic.Code == "THUNDERBIRD_SUMMARY_UNRESOLVED_ATOM");
    }

    [Fact]
    public void AbortMarkerInsideCommentDoesNotEndGroup() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Original)] }\n" +
            "@$${1{@[1(^81=Changed)] // @$$}~~}@ is only a comment\n" +
            "@$$}1}@\n";

        ThunderbirdSummary summary = Read(text);

        Assert.Equal("Changed", Assert.Single(summary.Messages).Subject);
        Assert.Empty(summary.Diagnostics);
    }

    [Fact]
    public void IncompleteGroupWarningRespectsDiagnosticBound() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(83=ns:msg:db:table:kind:msgs)>\n" +
            "{1:^80 {(k^83:c)} [1(^81=Kept)] }\n" +
            "@$${2{@[1(^81=Half written)]";

        ThunderbirdSummary summary = Read(text, new ThunderbirdSummaryLoadOptions { MaxDiagnostics = 0 });

        Assert.Equal("Kept", Assert.Single(summary.Messages).Subject);
        Assert.Empty(summary.Diagnostics);
    }

    [Theory]
    [InlineData("\r", 2)]
    [InlineData("\r\n", 2)]
    [InlineData("\n\r", 3)]
    public void ErrorLinesCountEveryLineEndingStyle(string lineEnding, int expectedLine) {
        string text = "// <!-- <mdb:mork:z v=\"1.4\"/> -->" + lineEnding + "!";

        var exception = Assert.Throws<OfficeInvalidFileException>(() => Read(text));

        Assert.Contains($"line {expectedLine})", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void OutOfRangeNumbersAreReportedAsMissingInsteadOfWrapping() {
        string text = Header +
            "< <(a=c)> (80=ns:msg:db:row:scope:msgs:all)(81=subject)(82=threadParent)(83=ns:msg:db:table:kind:msgs)\n" +
            "  (84=msgThreadId)(9E=ns:msg:db:row:scope:dbfolderinfo:all)(9F=ns:msg:db:table:kind:dbfolderinfo)\n" +
            "  (A0=numMsgs)(A5=highWaterKey)(A6=folderSize)(A7=size)>\n" +
            "{1:^9E {(k^9F:c)} [1:^9E(^A0=FFFFFFFF00000000)(^A5=100000000)(^A6=FFFFFFFFFFFFFFFF)] }\n" +
            "{1:^80 {(k^83:c)} [1(^81=One)(^82=100000000)(^84=FFFFFFFF)(^A7=8000000000000000)] }\n";

        ThunderbirdSummary summary = Read(text);

        ThunderbirdSummaryFolderInfo folder = Assert.IsType<ThunderbirdSummaryFolderInfo>(summary.FolderInfo);
        Assert.Null(folder.MessageCount);
        Assert.Null(folder.HighWaterMessageKey);
        Assert.Null(folder.FolderLength);
        ThunderbirdSummaryMessage message = Assert.Single(summary.Messages);
        Assert.Null(message.ThreadParentKey);
        Assert.Null(message.Length);
        Assert.Equal(uint.MaxValue, message.ThreadId);
    }

    private static ThunderbirdSummary ReadFixture(string name) {
        using Stream stream = typeof(ThunderbirdSummaryReaderTests).Assembly.GetManifestResourceStream(
            "OfficeIMO.Email.Tests.Fixtures.Thunderbird." + name)!;
        return ThunderbirdSummary.Load(stream);
    }

    private static ThunderbirdSummary Read(string text, ThunderbirdSummaryLoadOptions? options = null) {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(text));
        return ThunderbirdSummary.Load(stream, options);
    }
}
