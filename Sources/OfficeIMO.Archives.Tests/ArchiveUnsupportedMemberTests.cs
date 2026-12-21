using System.IO.Compression;
using System.Runtime.InteropServices;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveUnsupportedMemberTests {
    // The policy follows the target: Windows and macOS destinations do not tell names apart by case, Linux ones do.
    private static readonly bool Windows = RuntimeInformation.IsOSPlatform(OSPlatform.Windows);
    private static readonly bool FoldsCase = Windows || RuntimeInformation.IsOSPlatform(OSPlatform.OSX);

    [Theory]
    [InlineData("zip")]
    [InlineData("tar")]
    [InlineData("cab")]
    [InlineData("7z")]
    [InlineData("rar5")]
    public void RepeatedNamesFailUnlessTheCallerSkipsOrRenamesThem(string format) {
        byte[] archive = Repeated(format);
        using var fixture = new ArchiveFixtures();
        string package = fixture.Package(archive);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(package, fixture.Destination));
        Assert.False(Directory.Exists(fixture.Destination));

        string skipped = Path.Combine(fixture.Root, "skipped"), renamed = Path.Combine(fixture.Root, "renamed");
        ArchiveExtractionResult result = Extract(package, skipped, ArchiveUnsupportedMember.Skip);
        Assert.Equal(new[] { "aa.txt" }, result.Files.Select(file => file.RelativePath));
        Assert.Equal("1", File.ReadAllText(Path.Combine(skipped, "aa.txt")));
        ArchiveExtractionAdjustment adjustment = Assert.Single(result.AdjustedMembers);
        Assert.Equal("aa.txt", adjustment.Name);
        Assert.Null(adjustment.RelativePath);

        result = Extract(package, renamed, ArchiveUnsupportedMember.Rename);
        Assert.Equal(new[] { "aa (2).txt", "aa.txt" }, result.Files.Select(file => file.RelativePath));
        Assert.Equal("1", File.ReadAllText(Path.Combine(renamed, "aa.txt")));
        Assert.Equal("2", File.ReadAllText(Path.Combine(renamed, "aa (2).txt")));
        Assert.Equal("aa (2).txt", Assert.Single(result.AdjustedMembers).RelativePath);
    }

    [Fact]
    public void NamesFollowTheRulesOfTheTargetPlatform() {
        byte[] archive = Zip("aux.c", "a:b", "Docs/one", "docs/two", "docs/ONE", "file", "file/inner");
        using var fixture = new ArchiveFixtures();
        ArchiveExtractionResult result = Extract(fixture.Package(archive), fixture.Destination, ArchiveUnsupportedMember.Rename);

        string[] expected = Windows
            ? new[] { "aux_.c", "a_b", "Docs/one", "Docs/two", "Docs/ONE (2)", "file", "file (2)/inner" }
            : new[] { "aux.c", "a:b", "Docs/one", FoldsCase ? "Docs/two" : "docs/two", FoldsCase ? "Docs/ONE (2)" : "docs/ONE", "file", "file (2)/inner" };
        Assert.Equal(expected.OrderBy(path => path, StringComparer.Ordinal), result.Files.Select(file => file.RelativePath));
        Assert.Equal(new[] { "1", "2", "3", "4", "5", "6", "7" },
            expected.Select(path => File.ReadAllText(Path.Combine(fixture.Destination, path))));
    }

    [Theory]
    [InlineData("aux.c", "aux_.c")]
    [InlineData("CON .txt", "CON_ .txt")]
    [InlineData("a:b?", "a_b_")]
    [InlineData("name. ", "name._")]
    public void WindowsReplacementsAreValidWindowsNames(string name, string expected) {
        string replaced = ArchivePaths.Portable(name, windows: true);
        Assert.Equal(expected, replaced);
        ArchivePaths.ValidateSegment(replaced);
    }

    [Fact]
    public void ShortenedNamesStayUsable() {
        Assert.Equal("_", ArchivePaths.Portable(new string(' ', 256), windows: false));
        Assert.Equal("CON_", ArchivePaths.Portable("CON" + new string(' ', 253), windows: true));
        ArchivePaths.ValidateSegment(ArchivePaths.Portable(new string(' ', 256), windows: true));
    }

    [Fact]
    public void ANameOfDotsThatIsTooLongStillExtracts() {
        using var fixture = new ArchiveFixtures();
        ArchiveExtractionResult result = Extract(fixture.Package(Zip(new string('.', 256), new string('.', 300))), fixture.Destination,
            ArchiveUnsupportedMember.Rename);
        Assert.Equal(2, result.Files.Count);
        Assert.All(result.Files, file => Assert.True(File.Exists(Path.Combine(fixture.Destination, file.RelativePath))));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EveryShortenedOrNumberedNameIsAUsableName(bool windows) {
        // Long names built from what shortening trims or uncovers, each as a file twice and as a folder.
        var members = new List<(string, ArchiveEntryKind, string?)>();
        foreach (string start in new[] { "", ".", "..", "CON", "CON.", "a", "\ud83d\ude00" })
            foreach (char fill in ". b")
                foreach (string end in new[] { "", ".", "..", " ", ". ", " .", ".txt" })
                    foreach (int length in new[] { 251, 255, 256, 300 }) {
                        string name = start + new string(fill, length - start.Length - end.Length) + end;
                        members.Add((name, ArchiveEntryKind.File, null));
                        members.Add((name, ArchiveEntryKind.File, null));
                        members.Add((name + "/x", ArchiveEntryKind.File, null));
                    }
        string?[] paths = Choose(ArchiveUnsupportedMember.Rename, windows ? ArchivePaths.NameRules.Windows : ArchivePaths.NameRules.Exact, members.ToArray()).Paths;
        Assert.Equal(paths.Length, paths.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        foreach (string segment in paths.SelectMany(path => path!.Split('/'))) {
            Assert.InRange(System.Text.Encoding.UTF8.GetByteCount(segment), 1, 255);
            Assert.False(segment is "." or "..");
            if (windows) ArchivePaths.ValidateSegment(segment);
        }
    }

    [Fact]
    public void SkippingDoesNotDependOnAnEarlierFolderWithTheReplacementName() {
        string usable = Windows ? "a_b" : new string('a', 255), refused = Windows ? "a:b" : new string('a', 256);
        using var fixture = new ArchiveFixtures();
        ArchiveExtractionResult result = Extract(fixture.Package(Zip(usable + "/one", refused + "/two")), fixture.Destination,
            ArchiveUnsupportedMember.Skip);
        Assert.Equal(usable + "/one", Assert.Single(result.Files).RelativePath);
        Assert.Equal(refused + "/two", Assert.Single(result.AdjustedMembers).Name);
    }

    [Fact]
    public void ExcludedMembersDoNotReserveTheirNames() {
        using var fixture = new ArchiveFixtures();
        int calls = 0;
        ArchiveExtractionResult result = ArchiveReader.Extract(fixture.Package(Repeated("zip")), fixture.Destination,
            new ArchiveExtractionOptions { UnsupportedMembers = ArchiveUnsupportedMember.Skip, IncludeFile = _ => calls++ == 1 });
        Assert.Equal("2", File.ReadAllText(Path.Combine(fixture.Destination, Assert.Single(result.Files).RelativePath)));
        Assert.Empty(result.AdjustedMembers);
    }

    [Theory]
    [InlineData("../escape")]
    [InlineData("a/../../escape")]
    [InlineData("/escape")]
    [InlineData("C:/escape")]
    public void PathsThatLeaveTheDestinationFailUnderEveryPolicy(string name) {
        using var fixture = new ArchiveFixtures();
        string package = fixture.Package(Zip(name, "ok"));
        foreach (ArchiveUnsupportedMember policy in new[] { ArchiveUnsupportedMember.Skip, ArchiveUnsupportedMember.Rename })
            Assert.Throws<OfficeInvalidFileException>(() => Extract(package, fixture.Destination, policy));
        Assert.False(Directory.Exists(fixture.Destination));
    }

    [Fact]
    public void DevicesAreLeftOutAndReported() {
        using var fixture = new ArchiveFixtures();
        string package = fixture.Package(TarArchiveTests.Build((TarArchiveTests.TarHeader("dev/null", '3', 0), null),
            (TarArchiveTests.TarHeader("ok", '0', 1), new[] { (byte)'!' })));
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(package, fixture.Destination));
        ArchiveExtractionResult result = Extract(package, fixture.Destination, ArchiveUnsupportedMember.Rename);
        Assert.Equal("ok", Assert.Single(result.Files).RelativePath);
        ArchiveExtractionAdjustment device = Assert.Single(result.AdjustedMembers);
        Assert.Equal(("dev/null", ArchiveEntryKind.Special, null), (device.Name, device.Kind, device.RelativePath));
    }

    [Fact]
    public void LinksToLinksThatAreLeftOutAreLeftOutToo() {
        // "second" comes before the link it needs, and "third" is a hard link to it.
        byte[] archive = TarArchiveTests.Build(
            (TarArchiveTests.TarHeader("third", '1', 0, "second"), null),
            (TarArchiveTests.TarHeader("second", '2', 0, "first"), null),
            (TarArchiveTests.TarHeader("first", '2', 0, "dev"), null),
            (TarArchiveTests.TarHeader("dev", '3', 0), null));
        using var fixture = new ArchiveFixtures();
        ArchiveExtractionResult result = Extract(fixture.Package(archive), fixture.Destination, ArchiveUnsupportedMember.Skip);
        Assert.Empty(result.Links);
        Assert.Equal(new[] { "dev", "first", "second", "third" }, result.AdjustedMembers.Select(member => member.Name));
    }

    [Fact]
    public void ALinkGoesOnlyWhenThePathItNamesWasLeftOut() {
        // "a" is left out and "A" is not: they are different members where names are exact, even when a merge compares
        // the links it creates without case.
        var result = Choose(ArchiveUnsupportedMember.Skip, ArchivePaths.NameRules.Exact, ("A", ArchiveEntryKind.File, null),
            ("dev", ArchiveEntryKind.Special, null), ("a", ArchiveEntryKind.SymbolicLink, "dev"),
            ("hard", ArchiveEntryKind.HardLink, "A"), ("soft", ArchiveEntryKind.SymbolicLink, "A"));
        Assert.Equal(new[] { "dev", "a" }, result.LeftOut);
        Assert.Equal(2, result.Links);
    }

    [Fact]
    public void LinksFindTheFileWhoseNameALinkThatWasLeftOutHeld() {
        (string, ArchiveEntryKind, string?)[] members = {
            ("dev", ArchiveEntryKind.Special, null), ("early", ArchiveEntryKind.HardLink, "x"), ("chain", ArchiveEntryKind.SymbolicLink, "y"),
            ("x", ArchiveEntryKind.SymbolicLink, "dev"), ("x", ArchiveEntryKind.File, null),
            ("y", ArchiveEntryKind.SymbolicLink, "gone"), ("y", ArchiveEntryKind.SymbolicLink, "dev"), ("y", ArchiveEntryKind.File, null),
            ("gone", ArchiveEntryKind.HardLink, "dev"), ("hard", ArchiveEntryKind.HardLink, "x"),
            ("soft", ArchiveEntryKind.SymbolicLink, "x"), ("through", ArchiveEntryKind.SymbolicLink, "x/../early")
        };
        var result = Choose(ArchiveUnsupportedMember.Rename, ArchivePaths.NameRules.Exact, members);
        Assert.Equal(new[] { "x (2)", "y (3)", "x (2)", "x (2)" }, result.Targets);
        Assert.Equal(new[] { "dev", "gone", "through", "x", "y", "y" }, result.LeftOut.OrderBy(name => name, StringComparer.Ordinal));

        // Skip left the files out as well, so nothing is there to link to.
        Assert.Equal(0, Choose(ArchiveUnsupportedMember.Skip, ArchivePaths.NameRules.Exact, members).Links);
    }

    [Fact]
    public void AFolderAnswersForALinkThatWasLeftOutOnlyToSymbolicLinks() {
        var result = Choose(ArchiveUnsupportedMember.Rename, ArchivePaths.NameRules.Exact, ("dev", ArchiveEntryKind.Special, null),
            ("x", ArchiveEntryKind.SymbolicLink, "dev"), ("x/one", ArchiveEntryKind.File, null),
            ("soft", ArchiveEntryKind.SymbolicLink, "x"), ("hard", ArchiveEntryKind.HardLink, "x"));
        Assert.Equal(new[] { "x (2)" }, result.Targets);
        Assert.Equal(new[] { "dev", "x", "hard" }, result.LeftOut);
    }

    [Theory]
    [InlineData(ArchiveUnsupportedMember.Skip)]
    [InlineData(ArchiveUnsupportedMember.Rename)]
    public void ATargetThatRunsThroughAnAdjustedLinkIsNotRedirected(ArchiveUnsupportedMember policy) {
        // "li:k/../one" is a file next to the folder the link leads to, not "one" itself.
        (string, ArchiveEntryKind, string?)[] members = {
            ("one", ArchiveEntryKind.File, null), ("sub/deep/two", ArchiveEntryKind.File, null),
            ("li:k", ArchiveEntryKind.SymbolicLink, "sub/deep"), ("through", ArchiveEntryKind.SymbolicLink, "li:k/../one")
        };
        if (policy == ArchiveUnsupportedMember.Rename) Assert.Throws<IOException>(() => Choose(policy, ArchivePaths.NameRules.Windows, members));
        else Assert.Equal(new[] { "li:k", "through" }, Choose(policy, ArchivePaths.NameRules.Windows, members).LeftOut);
    }

    [Theory]
    // Different folders stay apart when their replacement names are the same, in either order.
    [InlineData("a_b/one a:b/one a:b/two", "a_b/one a_b (2)/one a_b (2)/two", "a_b/one")]
    [InlineData("a:b/one a_b/one A:B/two", "a_b/one a_b (2)/one a_b/two", "a_b/one")]
    // Folders that differ only by case are one, whatever happened to their name.
    [InlineData("x x/one X/two X/ONE", "x x (2)/one x (2)/two x (2)/ONE (2)", "x")]
    [InlineData("aux/in/one AUX/IN/two", "aux_/in/one aux_/in/two", "")]
    public void FoldersKeepTheirIdentityUnderWindowsRules(string names, string renamed, string kept) {
        (string, ArchiveEntryKind, string?)[] members = names.Split(' ').Select(name => (name, ArchiveEntryKind.File, (string?)null)).ToArray();
        Assert.Equal(renamed.Replace(" (", "~("), string.Join(" ", Choose(ArchiveUnsupportedMember.Rename, ArchivePaths.NameRules.Windows, members)
            .Paths.Select(path => path!.Replace(" (", "~("))));
        Assert.Equal(kept, string.Join(" ", Choose(ArchiveUnsupportedMember.Skip, ArchivePaths.NameRules.Windows, members).Paths.Where(path => path != null)));
    }

    [Fact]
    public void LinksReachTheRightOneOfTwoFoldersWithTheSameReplacementName() {
        (string, ArchiveEntryKind, string?)[] members = {
            ("a_b/one", ArchiveEntryKind.File, null), ("a?b/one", ArchiveEntryKind.File, null), ("a?b/deep/two", ArchiveEntryKind.File, null),
            ("hard", ArchiveEntryKind.HardLink, "a?b/one"), ("a?b/up", ArchiveEntryKind.SymbolicLink, "../a_b/one"),
            ("folder", ArchiveEntryKind.SymbolicLink, "a?b/deep"), ("missing", ArchiveEntryKind.SymbolicLink, "a?b/n:one"),
            ("around", ArchiveEntryKind.SymbolicLink, "a?b/../a_b/one")
        };
        var result = Choose(ArchiveUnsupportedMember.Rename, ArchivePaths.NameRules.Windows, members);
        Assert.Equal(new[] { "a_b (2)/one", "../a_b/one", "a_b (2)/deep", "a_b/one" }, result.Targets);
        // No member has the last name, so there is nothing a usable name could stand for.
        Assert.Equal(new[] { "missing" }, result.LeftOut);

        result = Choose(ArchiveUnsupportedMember.Skip, ArchivePaths.NameRules.Windows, members);
        Assert.Equal(new[] { "a_b/one" }, result.Targets);
        Assert.Equal(new[] { "a?b/one", "a?b/deep/two", "a?b/up", "hard", "folder", "missing" }, result.LeftOut);
    }

    /// <summary>Chooses paths and links under another platform's rules, as a merge into an existing folder does.</summary>
    private static (string?[] Paths, string[] LeftOut, int Links, string[] Targets) Choose(ArchiveUnsupportedMember policy, ArchivePaths.NameRules rules,
        params (string Name, ArchiveEntryKind Kind, string? Target)[] members) {
        var limits = new ArchiveLimits(new ArchiveExtractionOptions { UnsupportedMembers = policy, Links = ArchiveExtractionLink.Create });
        var paths = new ArchivePaths(limits, rules: rules);
        var chosen = new string?[members.Length];
        var files = new List<ExtractedArchiveFile>();
        for (int index = 0; index < members.Length; index++) {
            var (name, kind, target) = members[index];
            if ((chosen[index] = paths.Select(name, kind)) is not { } path) continue;
            if (kind == ArchiveEntryKind.File) files.Add(new ExtractedArchiveFile(path, 1));
            else limits.LinkPlan.Add(limits.Links, path, kind, target, "TAR");
        }
        limits.LinkPlan.Validate(files, distinctNames: false);
        return (chosen, limits.Adjusted.Where(member => member.RelativePath == null).Select(member => member.Name).ToArray(),
            limits.LinkPlan.Count, limits.LinkPlan.Targets.ToArray());
    }

    [Fact]
    public void NamesThatDifferByCaseStayApartOnlyWhereTheDestinationKeepsThemApart() {
        ArchiveLinkPlan Plan(params (string Path, string Target)[] links) {
            var plan = new ArchiveLinkPlan(260, 32);
            foreach (var (path, target) in links)
                plan.Add(ArchiveExtractionLink.Create, path, ArchiveEntryKind.SymbolicLink, target, "TAR");
            return plan;
        }
        ExtractedArchiveFile[] files = { new("data", 1) };
        Plan(("DATA", "data")).Validate(files, distinctNames: true);
        Assert.Throws<IOException>(() => Plan(("DATA", "data")).Validate(files, distinctNames: false));

        if (!FoldsCase || Windows) return;
        // A folding volume, as a case-sensitive system can also mount: "A" would leave through "d", which is "D".
        using var fixture = new ArchiveFixtures();
        Directory.CreateDirectory(fixture.Destination);
        ArchiveLinkPlan escaping = Plan(("A", "d/../out"), ("D", "."));
        escaping.Validate(Array.Empty<ExtractedArchiveFile>(), distinctNames: true);
        Assert.Throws<IOException>(() => escaping.Create(fixture.Destination, Array.Empty<ExtractedArchiveFile>(),
            ArchiveExtractionConflict.Fail, fresh: true, default));
        File.WriteAllText(Path.Combine(fixture.Destination, "data"), "1");
        ArchiveLinkPlan covering = Plan(("DATA", "data"));
        covering.Validate(files, distinctNames: true);
        Assert.Throws<IOException>(() => covering.Create(fixture.Destination, files, ArchiveExtractionConflict.Overwrite, fresh: true, default));
        Assert.Equal("1", File.ReadAllText(Path.Combine(fixture.Destination, "data")));
    }

#if NET6_0_OR_GREATER
    [Fact]
    public void LinksKeepTheMemberTheirTargetNames() {
        if (Windows) return;
        byte[] archive = TarArchiveTests.Build(
            // A device leaves its name to the next member, and a file keeps its name when a folder needs it too.
            (TarArchiveTests.TarHeader("x:y", '3', 0), null),
            (TarArchiveTests.TarHeader("x:y", '0', 1), new[] { (byte)'1' }),
            (TarArchiveTests.TarHeader("x:y/data", '0', 1), new[] { (byte)'2' }),
            (TarArchiveTests.TarHeader("data", '0', 1), new[] { (byte)'3' }),
            (TarArchiveTests.TarHeader("DATA", '2', 0, "data"), null),
            (TarArchiveTests.TarHeader("hard", '1', 0, "x:y"), null),
            (TarArchiveTests.TarHeader("inner", '2', 0, "./x:y/data"), null),
            (TarArchiveTests.TarHeader("soft", '2', 0, "./x:y"), null));
        using var fixture = new ArchiveFixtures();
        ArchiveExtractionResult result = Extract(fixture.Package(archive), fixture.Destination, ArchiveUnsupportedMember.Rename);
        string other = FoldsCase ? "DATA (2)" : "DATA";
        Assert.Equal(new[] { other, "hard", "inner", "soft" }, result.Links);
        Assert.Equal(new[] { "3", "1", "2", "1" }, result.Links.Select(link => File.ReadAllText(Path.Combine(fixture.Destination, link))));
        Assert.Equal("./x:y (2)/data", new FileInfo(Path.Combine(fixture.Destination, "inner")).LinkTarget);
    }

    [Fact]
    public void LinksFollowRenamedMembersAndGoWithSkippedOnes() {
        if (Windows) return;
        // "x" is a file and a folder, so the folder and everything below it moves.
        byte[] archive = TarArchiveTests.Build(
            (TarArchiveTests.TarHeader("x", '0', 1), new[] { (byte)'1' }),
            (TarArchiveTests.TarHeader("x/data", '0', 1), new[] { (byte)'2' }),
            (TarArchiveTests.TarHeader("sub/soft", '2', 0, "../x/data"), null),
            (TarArchiveTests.TarHeader("hard", '1', 0, "x/data"), null));
        using var fixture = new ArchiveFixtures();
        string package = fixture.Package(archive), skipped = Path.Combine(fixture.Root, "skipped");
        ArchiveExtractionResult result = Extract(package, fixture.Destination, ArchiveUnsupportedMember.Rename);
        Assert.Equal(new[] { "hard", "sub/soft" }, result.Links);
        Assert.Equal("../x (2)/data", new FileInfo(Path.Combine(fixture.Destination, "sub", "soft")).LinkTarget);
        Assert.Equal("2", File.ReadAllText(Path.Combine(fixture.Destination, "sub", "soft")));
        Assert.Equal("2", File.ReadAllText(Path.Combine(fixture.Destination, "hard")));

        result = Extract(package, skipped, ArchiveUnsupportedMember.Skip);
        Assert.Empty(result.Links);
        Assert.Equal(new[] { "x/data", "sub/soft", "hard" }, result.AdjustedMembers.Select(member => member.Name));

        // A renamed folder does not let a link out of the destination.
        string escaping = Path.Combine(fixture.Root, "escaping.tar");
        File.WriteAllBytes(escaping, TarArchiveTests.Build((TarArchiveTests.TarHeader("x", '0', 1), new[] { (byte)'1' }),
            (TarArchiveTests.TarHeader("x/up", '2', 0, "../../out"), null)));
        Assert.Throws<IOException>(() => Extract(escaping, Path.Combine(fixture.Root, "out"), ArchiveUnsupportedMember.Rename));
    }
#endif

    private static ArchiveExtractionResult Extract(string package, string destination, ArchiveUnsupportedMember policy) =>
        ArchiveReader.Extract(package, destination, new ArchiveExtractionOptions { UnsupportedMembers = policy, Links = ArchiveExtractionLink.Create });

    /// <summary>A ZIP whose members hold "1", "2" and so on.</summary>
    private static byte[] Zip(params string[] names) {
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            for (int index = 0; index < names.Length; index++) {
                using var writer = new StreamWriter(zip.CreateEntry(names[index]).Open());
                writer.Write(index + 1);
            }
        }
        return output.ToArray();
    }

    /// <summary>An archive with two different files named "aa.txt".</summary>
    private static byte[] Repeated(string format) {
        byte[] one = { (byte)'1' }, two = { (byte)'2' };
        switch (format) {
            case "zip": return Zip("aa.txt", "aa.txt");
            case "tar": return TarArchiveTests.Build((TarArchiveTests.TarHeader("aa.txt", '0', 1), one), (TarArchiveTests.TarHeader("aa.txt", '0', 1), two));
            case "cab": return ArchiveFixtures.StoredCab(("aa.txt", one), ("aa.txt", two));
            case "7z":
                using (var output = new MemoryStream()) {
                    TestArchives.Write(new ArchiveFormat(ArchiveContainer.SevenZip, ArchiveCompression.Stored), output,
                        new[] { ArchiveWriteEntry.File("aa.txt", one), ArchiveWriteEntry.File("ab.txt", two) });
                    byte[] bytes = output.ToArray(), name = Encoding.Unicode.GetBytes("ab.txt");
                    SevenZipArchiveTests.RewriteNextHeader(bytes, (data, start) => {
                        int at = start;
                        while (!data.Skip(at).Take(name.Length).SequenceEqual(name)) at++;
                        data[at + 2] = (byte)'a';
                    });
                    return bytes;
                }
            default:
                // Signature, main header, two stored files and the end record of a RAR 5 archive.
                return Encoding.ASCII.GetBytes("Rar!\x1a\x07\x01\0").Concat(Rar5Block(1, 0, 0)).Concat(Rar5File(one)).Concat(Rar5File(two))
                    .Concat(Rar5Block(5, 0, 0)).ToArray();
        }
    }

    private static byte[] Rar5File(byte[] data) => Rar5Block(new byte[] { 2, 2, (byte)data.Length, 4, (byte)data.Length, 0 }
        .Concat(BitConverter.GetBytes(OfficeIMO.Drawing.OfficeCrc32.Compute(data, 0, data.Length))).Concat(new byte[] { 0, 1, 6 })
        .Concat(Encoding.ASCII.GetBytes("aa.txt")).ToArray()).Concat(data).ToArray();

    private static byte[] Rar5Block(params byte[] fields) {
        byte[] sized = new[] { (byte)fields.Length }.Concat(fields).ToArray();
        return BitConverter.GetBytes(OfficeIMO.Drawing.OfficeCrc32.Compute(sized, 0, sized.Length)).Concat(sized).ToArray();
    }
}
