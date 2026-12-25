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

    // "x" and "a?x" stand for the name under test; Windows rules make "a?x" unusable and turn it into "a_x". Members are
    // files ("x"), folders ("x/in"), links ("x>target") and a device ("dev!").
    // The expected columns are: a hard link and a symbolic link to the name, the same two to "in" below it, and a symbolic
    // link that passes the name and comes back, "name/../one". "out" is left out and "refused" fails the extraction.
    //
    // The rule: a path means the first member extracted for it, where only symbolic links can mean a folder. A hard link
    // names a listed member whatever is above it. Any other target that runs through a link follows that link: refused when
    // it is created, left out when it is not. Files, folders and missing names on the way do not matter.
    [Theory]
    // One member with the name: kept, renamed or left out.
    [InlineData("Rename", "", "x", "refused | x | refused | x/in | x/../one")]
    [InlineData("Rename", "", "a?x", "out | out | out | out | one")]
    [InlineData("Rename", "x", "x", "x | x | refused | x/in | x/../one")]
    [InlineData("Rename", "a?x", "a?x", "a_x | a_x | out | out | one")]
    [InlineData("Skip", "a?x", "a?x", "out | out | out | out | one")]
    [InlineData("Rename", "x/in", "x", "refused | x | x/in | x/in | x/../one")]
    [InlineData("Rename", "a?x/in", "a?x", "refused | a_x | a_x/in | a_x/in | one")]
    [InlineData("Skip", "a?x/in", "a?x", "out | out | out | out | one")]
    [InlineData("Rename", "x>one", "x", "refused | refused | refused | refused | refused")]
    [InlineData("Rename", "a?x>one", "a?x", "refused | refused | refused | refused | refused")]
    [InlineData("Skip", "a?x>one", "a?x", "out | out | out | out | out")]
    [InlineData("Rename", "x>dev", "x", "out | out | out | out | out")]
    [InlineData("Rename", "a?x>dev", "a?x", "out | out | out | out | out")]
    [InlineData("Rename", "x>y y>z z>dev", "x", "out | out | out | out | out")]
    // A file or folder behind a link that is created.
    [InlineData("Rename", "x>one x", "x", "refused | refused | refused | refused | refused")]
    [InlineData("Rename", "x>one x/in", "x", "refused | refused | x (2)/in | refused | refused")]
    [InlineData("Skip", "x>one x/in", "x", "refused | refused | out | refused | refused")]
    // A file or folder behind a link that is left out.
    [InlineData("Rename", "x>dev x", "x", "x (2) | x (2) | out | out | out")]
    [InlineData("Rename", "x>dev x/in", "x", "out | x (2) | x (2)/in | out | out")]
    [InlineData("Rename", "a?x>dev a?x/in", "a?x", "out | a_x (2) | a_x (2)/in | out | out")]
    [InlineData("Rename", "x>dev x x/in", "x", "x (2) | x (2) | x (3)/in | out | out")]
    [InlineData("Rename", "x>dev x/in x", "x", "x (3) | x (2) | x (2)/in | out | out")]
    [InlineData("Rename", "x>y x>dev x y>dev", "x", "x (3) | x (3) | out | out | out")]
    [InlineData("Skip", "x>dev x", "x", "out | out | out | out | out")]
    [InlineData("Skip", "x>dev x/in", "x", "out | out | out | out | out")]
    // A folder or file that comes first keeps the name.
    [InlineData("Rename", "x/in x", "x", "x (2) | x | x/in | x/in | x/../one")]
    [InlineData("Rename", "a?x/in a?x", "a?x", "a_x (2) | a_x | a_x/in | a_x/in | one")]
    [InlineData("Skip", "x/in x", "x", "out | x | x/in | x/in | x/../one")]
    [InlineData("Rename", "x/in x>one", "x", "refused | x | x/in | x/in | x/../one")]
    [InlineData("Rename", "a?x/in a?x>one", "a?x", "refused | a_x | a_x/in | a_x/in | one")]
    [InlineData("Rename", "x/in x>dev", "x", "out | x | x/in | x/in | x/../one")]
    [InlineData("Rename", "x x/in", "x", "x | x | x (2)/in | x (2)/in | x/../one")]
    [InlineData("Skip", "x x/in", "x", "x | x | out | out | x/../one")]
    [InlineData("Rename", "x x>dev", "x", "x | x | refused | x/in | x/../one")]
    // A device never has the name.
    [InlineData("Rename", "x! x", "x", "x | x | refused | x/in | x/../one")]
    [InlineData("Rename", "x! x/in", "x", "out | x | x/in | x/in | x/../one")]
    [InlineData("Rename", "x! x>one", "x", "refused | refused | refused | refused | refused")]
    public void LinksMeanTheFirstMemberExtractedForTheirTarget(string policy, string members, string name, string expected) {
        string[] targets = { name, name, name + "/in", name + "/in", name + "/../one" }, outcomes = expected.Split('|');
        string[] all = members.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Concat(new[] { "one", "dev!" }).ToArray();
        for (int column = 0; column < targets.Length; column++) {
            var reference = ("ref", column is 0 or 2 ? ArchiveEntryKind.HardLink : ArchiveEntryKind.SymbolicLink, (string?)targets[column]);
            // The place of the link in the archive does not matter.
            for (int position = 0; position <= all.Length; position++)
                Assert.Equal((column, position, outcomes[column].Trim()), (column, position, Outcome(policy, ArchivePaths.NameRules.Windows,
                    all.Take(position).Select(Member).Append(reference).Concat(all.Skip(position).Select(Member)).ToArray())));
        }
    }

    [Theory]
    // A link starts from the folder it is in, even when another link has that folder's name.
    [InlineData("Windows", "Rename", "x>dev x/in", "x/ref>../one", "../one")]
    [InlineData("Windows", "Rename", "x>one x/in", "x/ref>../one", "../one")]
    [InlineData("Windows", "Rename", "x>one x/in", "x/ref>in", "in")]
    [InlineData("Windows", "Rename", "x>one x/in", "x/ref>../x/in", "refused")]
    [InlineData("Windows", "Rename", "x>one x/in x/y/z", "ref>x/y/../in", "refused")]
    [InlineData("Windows", "Rename", "x>dev x/in x/y/z", "ref>x/y/../in", "out")]
    [InlineData("Windows", "Rename", "x x/in x/y/z", "ref>x/y/../in", "x (2)/in")]
    [InlineData("Windows", "Rename", "x>one x/in x/y/z", "ref=x/y/../in", "x (2)/in")]
    [InlineData("Windows", "Rename", "x>dev x/in", "x/ref>../x/../one", "out")]
    [InlineData("Windows", "Rename", "x>dev x/in", "ref>x/../x/in", "out")]
    // A name that only a renamed member has is not one the archive knows.
    [InlineData("Windows", "Rename", "x x", "ref>x (2)", "out")]
    [InlineData("Windows", "Rename", "x x/in", "ref>x (2)/in", "out")]
    [InlineData("Windows", "Rename", "x x", "ref=x (2)", "out")]
    [InlineData("Windows", "Rename", "x x x (2)", "ref>x (2)", "x (2) (2)")]
    // Case matters only where names are exact.
    [InlineData("Exact", "Skip", "X x>dev", "ref=X", "X")]
    [InlineData("Exact", "Skip", "X x>dev", "ref>X", "X")]
    [InlineData("Exact", "Skip", "X/in x>dev", "ref>X/../one", "X/../one")]
    [InlineData("Folding", "Rename", "x>dev", "ref>X", "out")]
    // A folder keeps every spelling the archive gives it.
    [InlineData("Folding", "Rename", "x/in X/two X>dev", "ref>X", "x")]
    [InlineData("Folding", "Rename", "x/in X/two X>dev", "ref>X/two", "x/two")]
    [InlineData("Folding", "Rename", "x/in X/two X>dev", "ref>X/../one", "one")]
    [InlineData("Folding", "Rename", "x/in X/y/two X/Y/z X/Y>dev", "ref>X/Y", "x/y")]
    [InlineData("Folding", "Rename", "x/in X/two X>one", "ref>X", "x")]
    [InlineData("Folding", "Rename", "x>dev X/in", "ref>x", "out")]
    [InlineData("Folding", "Rename", "x>dev", "ref>X/../one", "out")]
    [InlineData("Folding", "Rename", "x>one", "ref>X/../one", "refused")]
    [InlineData("Windows", "Rename", "a?x>dev", "ref>A?X/../one", "out")]
    public void LinksMeanWhatTheArchiveNames(string rules, string policy, string members, string reference, string expected) {
        (string, ArchiveEntryKind, string?)[] all = members.Replace(" (", "~(").Split(' ').Select(text => Member(text.Replace('~', ' ')))
            .Concat(new[] { Member("one"), Member("dev!") }).ToArray();
        var kind = (ArchivePaths.NameRules)Enum.Parse(typeof(ArchivePaths.NameRules), rules);
        Assert.Equal(expected, Outcome(policy, kind, all.Append(Member(reference)).ToArray()));
        // A link in a folder also makes that folder, so only a separate one can come first.
        if (reference.StartsWith("ref", StringComparison.Ordinal)) Assert.Equal(expected, Outcome(policy, kind, all.Prepend(Member(reference)).ToArray()));
    }

    private static (string Name, ArchiveEntryKind Kind, string? Target) Member(string text) {
        int mark = text.IndexOfAny(new[] { '>', '=' });
        if (mark > 0) return (text.Substring(0, mark), text[mark] == '>' ? ArchiveEntryKind.SymbolicLink : ArchiveEntryKind.HardLink, text.Substring(mark + 1));
        return text.EndsWith("!", StringComparison.Ordinal) ? (text.TrimEnd('!'), ArchiveEntryKind.Special, null) : (text, ArchiveEntryKind.File, null);
    }

    /// <summary>The target the link named "ref" is created with, "out" or "refused".</summary>
    private static string Outcome(string policy, ArchivePaths.NameRules rules, (string Name, ArchiveEntryKind Kind, string? Target)[] members) {
        try {
            var result = Choose((ArchiveUnsupportedMember)Enum.Parse(typeof(ArchiveUnsupportedMember), policy), rules, members);
            string path = result.Paths[Array.FindIndex(members, member => member.Name.EndsWith("ref", StringComparison.Ordinal))]!;
            return result.Links.TryGetValue(path, out string? target) ? target : "out";
        } catch (IOException) { return "refused"; }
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
        Assert.Equal(new[] { "a_b (2)/one", "../a_b/one", "a_b (2)/deep", "a_b/one" }, result.Links.Values);
        // No member has the last name, so there is nothing a usable name could stand for.
        Assert.Equal(new[] { "missing" }, result.LeftOut);

        result = Choose(ArchiveUnsupportedMember.Skip, ArchivePaths.NameRules.Windows, members);
        Assert.Equal(new[] { "a_b/one" }, result.Links.Values);
        Assert.Equal(new[] { "a?b/one", "a?b/deep/two", "a?b/up", "hard", "folder", "missing" }, result.LeftOut);
    }

    /// <summary>Chooses paths and links under another platform's rules, as a merge into an existing folder does.</summary>
    private static (string?[] Paths, string[] LeftOut, Dictionary<string, string> Links) Choose(ArchiveUnsupportedMember policy, ArchivePaths.NameRules rules,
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
            limits.LinkPlan.Targets.ToDictionary(link => link.Path, link => link.Target));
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

        if (Windows) return;
        using var fixture = new ArchiveFixtures();
        // The volume decides here, not the system: macOS can use case-sensitive ones and Linux can mount folding ones.
        File.WriteAllText(Path.Combine(fixture.Root, "case"), string.Empty);
        if (!File.Exists(Path.Combine(fixture.Root, "CASE"))) return;
        // "A" would leave through "d", which is "D".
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
                        new[] { ArchiveWriteEntry.File("aa.txt", one), ArchiveWriteEntry.File("ab.txt", two) },
                        new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Stored });
                    byte[] bytes = output.ToArray(), name = Encoding.Unicode.GetBytes("ab.txt");
                    SevenZipArchiveTests.RewriteNextHeader(bytes, (data, start) => {
                        int at = data.AsSpan(start).IndexOf(name);
                        Assert.True(at >= 0, "The 7z header doesn't hold the name as plain text.");
                        data[start + at + 2] = (byte)'a';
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
