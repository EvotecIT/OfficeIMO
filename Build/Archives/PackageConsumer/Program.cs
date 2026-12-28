using System.Security.Cryptography;
using System.IO.Compression;
using System.Text.Json;
using OfficeIMO.Archives;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

#if NET8_0_OR_GREATER
if (args.Length > 0 && args[0] == "--zip64-writer-evidence")
    return OfficeIMO.Archives.Qualification.Zip64WriterEvidence.Run(args.Skip(1).ToArray());
if (args.Length > 0 && args[0] == "--cab-staging-failure-evidence")
    return OfficeIMO.Archives.Qualification.CabinetCopyEvidence.RunStagingFailure(args.Skip(1).ToArray());
if (args.Length > 0 && args[0] == "--cab-copy-evidence")
    return OfficeIMO.Archives.Qualification.CabinetCopyEvidence.Run(args.Skip(1).ToArray());
if (args.Length > 0 && args[0] == "--member-copy-evidence")
    return OfficeIMO.Archives.Qualification.CabinetCopyEvidence.RunMember(args.Skip(1).ToArray());
if (args.Length > 0 && args[0] == "--large-input-evidence")
    return OfficeIMO.Archives.Qualification.LargeInputEvidence.Run(args.Skip(1).ToArray());
if (args.Length > 0 && args[0] == "--cab-read-evidence")
    return OfficeIMO.Archives.Qualification.CabinetReadEvidence.Run(args.Skip(1).ToArray());
if (args.Length > 0 && args[0] == "--reader-snapshot-evidence")
    return OfficeIMO.Archives.Qualification.ReaderSnapshotEvidence.Run(args.Skip(1).ToArray());
if (args.Length > 0 && args[0] == "--snapshot-restore-evidence")
    return OfficeIMO.Archives.Qualification.ReaderSnapshotEvidence.RunRestoreFailure(args.Skip(1).ToArray());
#endif

// Opt-in consumer of packed public APIs. It does not download or execute archive contents.
if (args.Length < 3) throw new ArgumentException("Expected: <ZIP corpus> <fresh output directory> <JSON report> [MSI] [independent MSI payload directory] [makecab CAB] [original member]");
string corpus = Path.GetFullPath(args[0]);
string output = Path.GetFullPath(args[1]);
if (Directory.Exists(output)) throw new IOException("Use a fresh task-owned output directory.");
Directory.CreateDirectory(output);
var results = new List<object>();
using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(corpus, "manifest.json")));
foreach (var fixture in manifest.RootElement.GetProperty("fixtures").EnumerateArray()) {
    string name = fixture.GetProperty("file").GetString()!;
    string path = Path.Combine(corpus, name);
    string inputHash = Hash(File.ReadAllBytes(path));
    Require(inputHash == fixture.GetProperty("sha256").GetString(), "Fixture hash mismatch: " + name);
    int? codePage = fixture.GetProperty("legacyCodePage").ValueKind == JsonValueKind.Null ? null : fixture.GetProperty("legacyCodePage").GetInt32();
    if (codePage.HasValue) {
        // Without a policy an unflagged name reads as UTF-8 when it is that. Any other still lists, but is not extracted.
        bool readable = fixture.GetProperty("readableWithoutCodePage").GetBoolean();
        string?[] names = fixture.GetProperty("entries").EnumerateArray().Select(e => e.GetProperty("name").GetString()).ToArray();
        using var unpoliced = ArchiveReader.Open(path);
        Require(unpoliced.Entries.Count == names.Length, "Entry count mismatch without a policy: " + name);
        if (readable) Require(unpoliced.Entries.Select(e => e.RawName).SequenceEqual(names), "Name mismatch without a policy: " + name);
        bool refused = false;
        try { ArchiveReader.Extract(path, Path.Combine(output, "unpoliced-" + name)); }
        catch (NotSupportedException) { refused = true; }
        Require(refused != readable, (readable ? "Readable name refused" : "Undecodable name extracted") + " without a policy: " + name);
    }
    using var inspection = ArchiveReader.Open(path, new() { ZipLegacyCodePage = codePage });
    var traversal = inspection.Traverse(new() { DeterministicOrder = false });
    var entries = fixture.GetProperty("entries").EnumerateArray().ToArray();
    Require(entries.Length == inspection.Entries.Count, "Entry count mismatch");
    Require(traversal.Entries.Select(e => e.RawName).SequenceEqual(entries.Select(e => e.GetProperty("name").GetString())), "Traversal name mismatch");
    using var batch = inspection.ReadMembers(inspection.Entries.Select(e => e.Ordinal).ToArray(), 64L * 1024 * 1024);
    for (int i = 0; i < entries.Length; i++) {
        var expected = entries[i];
        Require(batch.Members[i].Entry.RawName == expected.GetProperty("name").GetString(), "Name mismatch");
        Require(HashStream(batch.Members[i].Content) == expected.GetProperty("sha256").GetString(), "Member hash mismatch");
        using var copied = new MemoryStream(); inspection.CopyTo(i, copied);
        Require(Hash(copied.ToArray()) == expected.GetProperty("sha256").GetString(), "Verified copy mismatch");
    }
    Require(inspection.Verify().Members.All(m => m.Status == ArchiveVerificationStatus.Verified), "Verification failed");
    var read = inspection.ReadFiles();
    Require(read.Count == entries.Length, "Memory read count mismatch");
    for (int i = 0; i < entries.Length; i++) {
        Require(read[i].Entry.RawName == entries[i].GetProperty("name").GetString(), "Memory read name mismatch");
        Require(Hash(read[i].Bytes.ToArray()) == entries[i].GetProperty("sha256").GetString(), "Memory read payload mismatch");
    }
    var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler(new() { ZipLegacyCodePage = codePage }).Build();
    var chunks = reader.Enumerate(path, new() { ComputeHashes = false }).ToArray();
    Require(chunks.Any(c => c.Text.Contains("Zażółć")) && chunks.All(c => !(c.Warnings?.Any() ?? false)), "Reader payload mismatch");
    using var oracleInput = File.OpenRead(path);
    using var timestampOracle = new ZipArchive(oracleInput, ZipArchiveMode.Read);
    var expectedTimes = entries.Select((entry, index) => new {
        // ZipArchive reads only the local DOS time, so the manifest holds the UTC time of members that store one.
        Name = entry.GetProperty("name").GetString()!, Time = entry.TryGetProperty("modifiedUtc", out var modified)
            ? modified.GetDateTime() : timestampOracle.Entries[index].LastWriteTime.UtcDateTime
    }).ToDictionary(entry => entry.Name, entry => entry.Time, StringComparer.Ordinal);
    foreach (var chunk in chunks) {
        string virtualPath = chunk.Location.Path ?? throw new InvalidDataException("Reader member path is missing");
        int separator = virtualPath.LastIndexOf("::", StringComparison.Ordinal);
        Require(separator >= 0, "Reader member path has no container boundary");
        string memberName = virtualPath.Substring(separator + 2);
        DateTime expectedTime = expectedTimes[memberName];
        // Reader treats UTC years before 1980 as sentinels and uses the archive's source metadata.
        if (expectedTime.Year < 1980) expectedTime = File.GetLastWriteTimeUtc(path);
        Require(chunk.SourceLastWriteUtc == expectedTime, "Reader timestamp differs from the stored time: " + memberName);
    }
    var extracted = ArchiveReader.Extract(path, Path.Combine(output, name), new() { ZipLegacyCodePage = codePage });
    Require(extracted.Files.Count == entries.Length, "Extracted count mismatch");
    foreach (var expected in entries) {
        string relative = expected.GetProperty("name").GetString()!;
        Require(extracted.Files.Any(f => f.RelativePath == relative), "Extracted name mismatch");
        Require(Hash(File.ReadAllBytes(Path.Combine(output, name, relative))) == expected.GetProperty("sha256").GetString(), "Extracted payload mismatch");
    }
    // Legacy fixtures require the same explicit policy for filesystem publication.
    results.Add(new { file = name, sha256 = inputHash, members = entries.Length, encoding = codePage, verified = true });
}
if (args.Length >= 5) {
    using var msi = ArchiveReader.Open(args[3]);
    using var batch = msi.ReadMembers(msi.Entries.Select(e => e.Ordinal).ToArray(), 128L * 1024 * 1024);
    var actual = batch.Members.Select(m => HashStream(m.Content)).OrderBy(h => h, StringComparer.Ordinal).ToArray();
    var expected = ExpectedMsiHashes(args[4]);
    Require(actual.SequenceEqual(expected), "MSI payload differs from independent extraction");
    foreach (var entry in msi.Entries) {
        using var copied = new MemoryStream(); msi.CopyTo(entry.Ordinal, copied); copied.Position = 0;
        Require(HashStream(copied) == actualHash(entry.Ordinal), "Verified MSI copy mismatch");
    }
    var extracted = ArchiveReader.Extract(args[3], Path.Combine(output, "msi"));
    var published = extracted.Files.Select(f => Hash(File.ReadAllBytes(Path.Combine(output, "msi", f.RelativePath)))).OrderBy(h => h, StringComparer.Ordinal);
    Require(published.SequenceEqual(expected), "Published MSI payload mismatch");
    results.Add(new { file = Path.GetFileName(args[3]), sha256 = Hash(File.ReadAllBytes(args[3])), members = actual.Length, verified = true });
    string actualHash(int ordinal) {
        batch.Members[ordinal].Content.Position = 0;
        return HashStream(batch.Members[ordinal].Content);
    }
}
if (args.Length >= 7) {
    using var cab = ArchiveReader.Open(args[5]);
    using var member = cab.OpenRead(0);
    Require(HashStream(member) == Hash(File.ReadAllBytes(args[6])), "Native makecab member mismatch");
    Require(cab.Verify(new[] { 0 }).Members.All(m => m.Status == ArchiveVerificationStatus.Verified), "Native CAB verification failed");
    using var copied = new MemoryStream(); cab.CopyTo(0, copied);
    Require(Hash(copied.ToArray()) == Hash(File.ReadAllBytes(args[6])), "Native CAB verified copy mismatch");
    results.Add(new { file = Path.GetFileName(args[5]), sha256 = Hash(File.ReadAllBytes(args[5])), verified = true });
}
File.WriteAllText(args[2], JsonSerializer.Serialize(new {
    runtime = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription,
    os = System.Runtime.InteropServices.RuntimeInformation.OSDescription,
    assembly = typeof(ArchiveReader).Assembly.GetName().Version?.ToString(), results
}, new JsonSerializerOptions { WriteIndented = true }));
Console.WriteLine($"Qualified {results.Count} packed-consumer scenarios.");
return 0;

static string Hash(byte[] bytes) { using var sha = SHA256.Create(); return Hex(sha.ComputeHash(bytes)); }
static string HashStream(Stream stream) { using var sha = SHA256.Create(); return Hex(sha.ComputeHash(stream)); }
static string Hex(byte[] bytes) => BitConverter.ToString(bytes).Replace("-", "").ToLowerInvariant();
static string[] ExpectedMsiHashes(string path) {
    if (!File.Exists(path)) return Directory.GetFiles(path, "*", SearchOption.AllDirectories)
        .Select(p => Hash(File.ReadAllBytes(p))).OrderBy(h => h, StringComparer.Ordinal).ToArray();
    using var manifest = JsonDocument.Parse(File.ReadAllText(path));
    return manifest.RootElement.GetProperty("members").EnumerateArray().Select(m => m.GetProperty("sha256").GetString()!)
        .OrderBy(h => h, StringComparer.Ordinal).ToArray();
}
static void Require(bool value, string message) { if (!value) throw new InvalidDataException(message); }
