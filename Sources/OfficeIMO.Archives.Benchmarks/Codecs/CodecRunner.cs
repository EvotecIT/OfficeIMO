using System.Globalization;
using System.Text;
using OfficeIMO.Benchmarks;

namespace OfficeIMO.Archives.Benchmarks.Codecs;

/// <summary>
/// The single-stream codec comparison. Every encoder's output is first decoded by every decoder of the same codec and
/// must give back the input byte for byte; only then are the lanes timed.
/// </summary>
internal static class CodecRunner {
    internal static int Run(string[] args) {
        bool large = !args.Contains("--no-large", StringComparer.OrdinalIgnoreCase);
        bool validateOnly = args.Contains("--validate-only", StringComparer.OrdinalIgnoreCase);
        string? only = ReadOption(args, "--codec");
        IReadOnlyList<CodecInput> inputs = CodecCorpus.StreamInputs(large);
        IReadOnlyList<EncodeLane> encoders = CodecLanes.Encoders();
        IReadOnlyList<DecodeLane> decoders = CodecLanes.Decoders();
        var notes = new SortedSet<string>(StringComparer.Ordinal);

        var decodeRows = new StringBuilder()
            .AppendLine("| Codec | Input | Library | ms | MiB/s | Allocated MiB |")
            .AppendLine("| --- | --- | --- | ---: | ---: | ---: |");
        var encodeRows = new StringBuilder()
            .AppendLine("| Codec | Input | Library | Level | ms | MiB/s | Allocated MiB | Ratio |")
            .AppendLine("| --- | --- | --- | --- | ---: | ---: | ---: | ---: |");

        foreach (string codec in CodecLanes.Codecs) {
            if (only != null && !string.Equals(only, codec, StringComparison.OrdinalIgnoreCase)) continue;
            EncodeLane[] codecEncoders = encoders.Where(lane => lane.Codec == codec).ToArray();
            DecodeLane[] codecDecoders = decoders.Where(lane => lane.Codec == codec).ToArray();
            EncodeLane reference = codecEncoders.Single(lane => lane.Library == CodecLanes.ReferenceEncoder(codec) && lane.Level == "default");
            foreach (CodecInput input in inputs) {
                var outputs = new byte[codecEncoders.Length][];
                var readsReference = new bool[codecDecoders.Length];
                for (int index = 0; index < codecEncoders.Length; index++) {
                    outputs[index] = codecEncoders[index].Encode(input.Data);
                    for (int lane = 0; lane < codecDecoders.Length; lane++) {
                        bool read = Check(codecDecoders[lane], outputs[index], input, codecEncoders[index], notes);
                        if (ReferenceEquals(codecEncoders[index], reference)) readsReference[lane] = read;
                    }
                }
                if (codec == "gzip") RequireChecksum(codecDecoders, reference.Encode(input.Data), input);
                Console.Error.WriteLine($"validated {codec} {input.Name}: {codecEncoders.Length} encoders x {codecDecoders.Length} decoders");
                if (validateOnly) continue;

                int repeat = LaneTimer.RepeatFor(input.Data.Length), rounds = LaneTimer.RoundsFor(input.Data.Length);
                byte[] compressed = reference.Encode(input.Data);
                // A comparison decoder that could not read the reference output is listed in the notes, not timed.
                DecodeLane[] timedDecoders = codecDecoders.Where((_, lane) => readsReference[lane]).ToArray();
                LaneTimer.Measurement[] decoded = LaneTimer.Measure(
                    timedDecoders.Select(decoder => (Action)(() => decoder.Decode(compressed, input.Data.Length))).ToArray(), rounds, repeat);
                for (int index = 0; index < timedDecoders.Length; index++) {
                    decodeRows.AppendLine(Row(codec, input.Name, timedDecoders[index].Library, decoded[index], input.Data.Length));
                }
                LaneTimer.Measurement[] encoded = LaneTimer.Measure(
                    codecEncoders.Select(encoder => (Action)(() => encoder.Encode(input.Data))).ToArray(), rounds, repeat);
                for (int index = 0; index < codecEncoders.Length; index++) {
                    double ratio = (double)outputs[index].Length / input.Data.Length;
                    encodeRows.AppendLine(Row(codec, input.Name, codecEncoders[index].Library + " | " + codecEncoders[index].Level,
                        encoded[index], input.Data.Length) + string.Create(CultureInfo.InvariantCulture, $" {ratio:P1} |"));
                }
                Console.Error.WriteLine($"timed {codec} {input.Name}");
            }
        }

        string report = "Decompression (every decoder reads the reference encoder's default output)\n\n" + decodeRows +
            "\nCompression (ratio is compressed size over input size)\n\n" + encodeRows +
            "\nStreams one comparison library could not read from another (OfficeIMO must read every one; anything else is listed here)\n\n" +
            (notes.Count == 0 ? "None.\n" : string.Join("\n", notes.Select(static note => "- " + note)) + "\n");
        Console.Write(report);
        string? output = ReadOption(args, "--output");
        if (output != null) File.WriteAllText(Path.GetFullPath(output), report);
        return 0;
    }

    /// <summary>Returns whether the decoder gave back the input. OfficeIMO failures stop the run; a comparison
    /// decoder's failure is noted.</summary>
    private static bool Check(DecodeLane decoder, byte[] compressed, CodecInput input, EncodeLane encoder, ISet<string> notes) {
        if (decoder.Library == "OfficeIMO") {
            Require(decoder, compressed, input, encoder);
            return true;
        }
        try {
            Require(decoder, compressed, input, encoder);
            return true;
        } catch (InvalidDataException exception) {
            notes.Add($"{decoder.Library} cannot read {encoder.Codec} written by {encoder.Library} at {encoder.Level}: {(exception.InnerException ?? exception).Message}");
            return false;
        }
    }

    /// <summary>Stops the run if a gzip lane returns content whose recorded CRC-32 is wrong, so that all lanes do the same work.</summary>
    private static void RequireChecksum(DecodeLane[] decoders, byte[] compressed, CodecInput input) {
        compressed[^8] ^= 1;
        foreach (DecodeLane decoder in decoders) {
            bool rejected = false;
            try { decoder.Decode(compressed, input.Data.Length); } catch (Exception) { rejected = true; }
            if (!rejected) throw new InvalidDataException($"{decoder.Library} returned gzip content with a wrong checksum.");
        }
    }

    private static void Require(DecodeLane decoder, byte[] compressed, CodecInput input, EncodeLane encoder) {
        byte[] decoded;
        try {
            decoded = decoder.Decode(compressed, input.Data.Length);
        } catch (Exception exception) {
            throw new InvalidDataException($"{decoder.Library} could not read {encoder.Library} {encoder.Level} {encoder.Codec} of {input.Name}.", exception);
        }
        if (!decoded.AsSpan().SequenceEqual(input.Data)) {
            throw new InvalidDataException($"{decoder.Library} decoded {encoder.Library} {encoder.Level} {encoder.Codec} of {input.Name} to different bytes.");
        }
    }

    private static string Row(string codec, string input, string library, LaneTimer.Measurement measurement, long bytes) =>
        string.Create(CultureInfo.InvariantCulture,
            $"| {codec} | {input} | {library} | {measurement.Milliseconds:F3} | {bytes / 1048576D / (measurement.Milliseconds / 1000D):F0} | {measurement.AllocatedBytes / 1048576D:F2} |");

    internal static string? ReadOption(string[] args, string option) {
        for (int index = 0; index < args.Length - 1; index++) {
            if (string.Equals(args[index], option, StringComparison.OrdinalIgnoreCase)) return args[index + 1];
        }
        return null;
    }
}
