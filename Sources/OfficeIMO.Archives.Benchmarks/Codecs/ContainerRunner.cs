using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using OfficeIMO.Benchmarks;

namespace OfficeIMO.Archives.Benchmarks.Codecs;

/// <summary>
/// The container comparison. Every archive a library creates must be read back by every reader of that format with the
/// same files and bytes, and every reader must return the source files from the reference archive, before timing.
/// </summary>
internal static class ContainerRunner {
    internal static int Run(string[] args) {
        bool large = !args.Contains("--no-large", StringComparer.OrdinalIgnoreCase);
        bool validateOnly = args.Contains("--validate-only", StringComparer.OrdinalIgnoreCase);
        string? only = CodecRunner.ReadOption(args, "--format");
        string? rar5 = CodecRunner.ReadOption(args, "--rar5");
        // Writes every created archive to a folder, so an independent archiver can test them.
        string? dump = CodecRunner.ReadOption(args, "--dump");
        IReadOnlyList<ContainerInput> inputs = CodecCorpus.ContainerInputs(large);
        IReadOnlyList<CreateLane> creators = ContainerLanes.Creators();
        IReadOnlyList<ReadLane> readers = ContainerLanes.Readers();
        var notes = new SortedSet<string>(StringComparer.Ordinal);

        var readRows = new StringBuilder()
            .AppendLine("| Format | Input | Files | MB | Library | ms | MB/s | Allocated MB |")
            .AppendLine("| --- | --- | ---: | ---: | --- | ---: | ---: | ---: |");
        var createRows = new StringBuilder()
            .AppendLine("| Format | Input | Files | MB | Library | ms | MB/s | Allocated MB | Archive / input |")
            .AppendLine("| --- | --- | ---: | ---: | --- | ---: | ---: | ---: | ---: |");
        var listRows = new StringBuilder()
            .AppendLine("| Format | Input | Files | Library | ms | Allocated MB |")
            .AppendLine("| --- | --- | ---: | --- | ---: | ---: |");

        foreach (string format in ContainerLanes.CreatedFormats) {
            if (only != null && !string.Equals(only, format, StringComparison.OrdinalIgnoreCase)) continue;
            CreateLane[] formatCreators = creators.Where(lane => lane.Format == format).ToArray();
            ReadLane[] formatReaders = readers.Where(lane => lane.Format == format).ToArray();
            CreateLane reference = formatCreators.Single(lane => lane.Library == ContainerLanes.ReferenceCreator(format));
            foreach (ContainerInput input in inputs) {
                // The 7z writers keep the whole archive in memory; the large mixed file is left to the streaming formats.
                if (format == "7z-lzma2" && input.TotalBytes > 64L * 1024 * 1024) continue;
                var archives = new byte[formatCreators.Length][];
                for (int index = 0; index < formatCreators.Length; index++) {
                    archives[index] = formatCreators[index].Create(input);
                    if (dump != null) {
                        Directory.CreateDirectory(dump);
                        File.WriteAllBytes(Path.Combine(dump, $"{input.Kind}-{input.Size}.{formatCreators[index].Library.Split(' ')[0]}.{format}"), archives[index]);
                    }
                    foreach (ReadLane reader in formatReaders) _ = Check(reader, archives[index], input, formatCreators[index].Library, notes);
                }
                byte[] archive = reference.Create(input);
                for (int index = 0; index < archives.Length; index++) RequireCompression(format, input, formatCreators[index].Library, archives[index], archive);
                if (format.StartsWith("zip", StringComparison.Ordinal) || format == "tar.gz") RequireChecksums(format, formatReaders, archive);
                ListLane[] listers = ContainerLanes.Listers().Where(lane => lane.Format == format && CheckListing(lane, archive, input, format, notes)).ToArray();
                Console.Error.WriteLine($"validated {format} {input.Name}: {formatCreators.Length} writers x {formatReaders.Length} readers, {listers.Length} listers");
                if (validateOnly) continue;

                int repeat = LaneTimer.RepeatFor(input.TotalBytes), rounds = LaneTimer.RoundsFor(input.TotalBytes);
                ReadLane[] timedReaders = formatReaders.Where(reader => Check(reader, archive, input, reference.Library, notes)).ToArray();
                LaneTimer.Measurement[] read = LaneTimer.Measure(timedReaders.Select(reader => (Action)(() => reader.ReadAll(archive))).ToArray(), rounds, repeat);
                for (int index = 0; index < timedReaders.Length; index++) readRows.AppendLine(Row(format, input, timedReaders[index].Library, read[index]));
                AppendListing(listRows, format, input, archive, listers, rounds, repeat);
                LaneTimer.Measurement[] created = LaneTimer.Measure(formatCreators.Select(creator => (Action)(() => creator.Create(input))).ToArray(), rounds, repeat);
                for (int index = 0; index < formatCreators.Length; index++) {
                    double ratio = (double)archives[index].Length / input.TotalBytes;
                    createRows.AppendLine(Row(format, input, formatCreators[index].Library, created[index]) + string.Create(CultureInfo.InvariantCulture, $" {ratio:P1} |"));
                }
                Console.Error.WriteLine($"timed {format} {input.Name}");
            }
        }

        var readOnly = new List<(string Format, ContainerInput Input, byte[] Archive)>();
        if (only == null || string.Equals(only, "cab", StringComparison.OrdinalIgnoreCase)) {
            foreach (ContainerInput input in inputs.Where(static input => input.TotalBytes <= 64L * 1024 * 1024)) {
                byte[] cabinet = ContainerLanes.CreateCabinet(input);
                if (dump != null) {
                    Directory.CreateDirectory(dump);
                    File.WriteAllBytes(Path.Combine(dump, $"{input.Kind}-{input.Size}.OfficeIMO.cab"), cabinet);
                }
                readOnly.Add(("cab", input, cabinet));
            }
        }
        if (rar5 != null) {
            byte[] archive = File.ReadAllBytes(rar5);
            // The fixture's own contents are its expected files: they come from the independent archiver's listing.
            ReadLane officeimo = readers.Single(static lane => lane.Format == "rar5" && lane.Library == "OfficeIMO");
            readOnly.Add(("rar5", new ContainerInput("fixture", Path.GetFileName(rar5), officeimo.ReadAll(archive).Select(static file => (file.Path, file.Data.ToArray())).ToList()), archive));
        }
        foreach ((string format, ContainerInput input, byte[] archive) in readOnly) {
            if (only != null && !string.Equals(only, format, StringComparison.OrdinalIgnoreCase)) continue;
            ReadLane[] formatReaders = readers.Where(lane => lane.Format == format).ToArray();
            ListLane[] formatListers = ContainerLanes.Listers().Where(lane => lane.Format == format).ToArray();
            string producer = format == "cab" ? "OfficeIMO" : "the fixture";
            formatReaders = formatReaders.Where(reader => Check(reader, archive, input, producer, notes)).ToArray();
            // As with readers, an OfficeIMO listing failure stops the run; a comparison lister's failure is noted and
            // that lister is not timed.
            formatListers = formatListers.Where(lister => CheckListing(lister, archive, input, format, notes)).ToArray();
            Console.Error.WriteLine($"validated {format} {input.Name}: {formatReaders.Length} readers, {formatListers.Length} listers");
            if (validateOnly) continue;
            int repeat = LaneTimer.RepeatFor(input.TotalBytes), rounds = LaneTimer.RoundsFor(input.TotalBytes);
            LaneTimer.Measurement[] read = LaneTimer.Measure(formatReaders.Select(reader => (Action)(() => reader.ReadAll(archive))).ToArray(), rounds, repeat);
            for (int index = 0; index < formatReaders.Length; index++) readRows.AppendLine(Row(format, input, formatReaders[index].Library, read[index]));
            AppendListing(listRows, format, input, archive, formatListers, rounds, repeat);
            Console.Error.WriteLine($"timed {format} {input.Name}");
        }

        string report = "Read every file into memory (every reader reads the reference writer's archive)\n\n" + readRows +
            "\nCreate from in-memory files (archive / input is the archive size over the files' total size)\n\n" + createRows +
            "\nList without reading contents\n\n" + listRows +
            "\nArchives one comparison library could not read from another (OfficeIMO must read every one; anything else is listed here)\n\n" +
            (notes.Count == 0 ? "None.\n" : string.Join("\n", notes.Select(static note => "- " + note)) + "\n");
        Console.Write(report);
        string? output = CodecRunner.ReadOption(args, "--output");
        if (output != null) File.WriteAllText(Path.GetFullPath(output), report);
        return 0;
    }

    private static void AppendListing(StringBuilder rows, string format, ContainerInput input, byte[] archive, ListLane[] listers, int rounds, int repeat) {
        LaneTimer.Measurement[] listed = LaneTimer.Measure(listers.Select(lister => (Action)(() => lister.List(archive))).ToArray(), rounds, Math.Max(repeat, 16));
        for (int index = 0; index < listers.Length; index++) {
            rows.AppendLine(string.Create(CultureInfo.InvariantCulture,
                $"| {format} | {input.Name} | {input.Files.Count} | {listers[index].Library} | {listed[index].Milliseconds:F3} | {listed[index].AllocatedBytes / 1048576D:F3} |"));
        }
    }

    // OfficeIMO failing to read stops the run; any other reader failing is recorded, including on OfficeIMO-written output.
    private static bool Check(ReadLane reader, byte[] archive, ContainerInput input, string writer, ISet<string> notes) {
        if (reader.Library == "OfficeIMO") {
            Require(reader, archive, input, writer);
            return true;
        }
        try {
            Require(reader, archive, input, writer);
            return true;
        } catch (InvalidDataException exception) {
            notes.Add($"{reader.Library} cannot read {reader.Format} written by {writer}: {(exception.InnerException ?? exception).Message}");
            return false;
        }
    }

    private static bool CheckListing(ListLane lister, byte[] archive, ContainerInput input, string format, ISet<string> notes) {
        string? problem;
        try {
            var listed = lister.List(archive);
            problem = listed.Select(static file => (file.Path, file.Length))
                .SequenceEqual(input.Files.Select(static file => (file.Path, (long)file.Data.Length)))
                ? null : $"{lister.Library} listed {format} {input.Name} differently.";
        } catch (Exception exception) when (lister.Library != "OfficeIMO") {
            problem = $"{lister.Library} could not list {format} {input.Name}: {exception.Message}";
        }
        if (problem == null) return true;
        if (lister.Library == "OfficeIMO") throw new InvalidDataException(problem);
        notes.Add(problem);
        return false;
    }

    /// <summary>Stops the run if a writer's archive is far larger than the reference writer's, which means that it stored what
    /// the others compress. Readers accept that, but the lane would be timed for work it did not do.</summary>
    private static void RequireCompression(string format, ContainerInput input, string writer, byte[] archive, byte[] reference) {
        if (archive.Length > 4096 + reference.Length * 1.5)
            throw new InvalidDataException($"{writer} wrote {archive.Length} bytes of {format} for {input.Name}, where the reference writer needs {reference.Length}.");
    }

    /// <summary>Stops the run if a ZIP or tar.gz lane returns content whose recorded CRC-32 is wrong, so that all lanes do the same work.</summary>
    private static void RequireChecksums(string format, ReadLane[] readers, byte[] archive) {
        byte[] damaged = (byte[])archive.Clone();
        if (format == "tar.gz") {
            damaged[damaged.Length - 8] ^= 1;
        } else {
            int directory = BinaryPrimitives.ReadInt32LittleEndian(damaged.AsSpan(damaged.Length - 6));
            damaged[directory + 16] ^= 1;
            damaged[BinaryPrimitives.ReadInt32LittleEndian(damaged.AsSpan(directory + 42)) + 14] ^= 1;
        }
        foreach (ReadLane reader in readers) {
            bool rejected = false;
            try { reader.ReadAll(damaged); } catch (Exception) { rejected = true; }
            if (!rejected) throw new InvalidDataException($"{reader.Library} returned a {reader.Format} file with a wrong checksum.");
        }
    }

    private static void Require(ReadLane reader, byte[] archive, ContainerInput input, string writer) {
        IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)> files;
        try {
            files = reader.ReadAll(archive);
        } catch (Exception exception) {
            throw new InvalidDataException($"{reader.Library} could not read the {reader.Format} that {writer} made of {input.Name}.", exception);
        }
        // Readers may return members in archive order; compare by path so writers that reorder entries still match.
        var expected = input.Files.ToDictionary(static file => file.Path, static file => file.Data, StringComparer.Ordinal);
        if (files.Count != expected.Count) {
            throw new InvalidDataException($"{reader.Library} read {files.Count} files from the {reader.Format} that {writer} made of {input.Name}, expected {expected.Count}.");
        }
        // Each expected file is matched once, so a repeated path cannot stand in for a missing one.
        foreach ((string path, ReadOnlyMemory<byte> data) in files) {
            if (!expected.Remove(path, out byte[]? source) || !source.AsSpan().SequenceEqual(data.Span)) {
                throw new InvalidDataException($"{reader.Library} read {path} from the {reader.Format} that {writer} made of {input.Name} with different contents.");
            }
        }
    }

    private static string Row(string format, ContainerInput input, string library, LaneTimer.Measurement measurement) =>
        string.Create(CultureInfo.InvariantCulture,
            $"| {format} | {input.Name} | {input.Files.Count} | {input.TotalBytes / 1048576D:F1} | {library} | {measurement.Milliseconds:F3} | {input.TotalBytes / 1048576D / (measurement.Milliseconds / 1000D):F0} | {measurement.AllocatedBytes / 1048576D:F2} |");
}
