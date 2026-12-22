using System.Text;
using OfficeIMO.Yaml.Benchmarks.Adapters;
using OfficeIMO.Yaml.Tests.Conformance;
using Mz = Meziantou.Framework.Yaml;
using MzEvents = Meziantou.Framework.Yaml.Events;
using MzNodes = Meziantou.Framework.Yaml.Nodes;

namespace OfficeIMO.Yaml.Benchmarks.Workloads;

/// <summary>
/// Meziantou.Framework.Yaml in every lane, each through the API it documents for that job.
/// <list type="bullet">
/// <item>Parse: <see cref="Mz.Utf8YamlReader"/> over UTF-8 bytes encoded once outside timing, materializing each scalar,
/// anchor, alias and tag as a string, as the other lanes do.</item>
/// <item>Load: the read-only <see cref="Mz.YamlDocument"/> over the same bytes. It decodes scalars on demand, so the
/// lane also reads every value, which the reference trees do while loading.</item>
/// <item>Load and save, edit and save: the editable <see cref="MzNodes.YamlStream"/>, saved so that unchanged text is
/// copied from the input.</item>
/// <item>Emit: its emitter replays its own parsing events.</item>
/// </list>
/// </summary>
internal sealed class MeziantouYamlLibrary : IYamlReferenceLibrary {
    private readonly Dictionary<string, byte[]> _utf8 = new(ReferenceEqualityComparer.Instance);

    public static MeziantouYamlLibrary Instance { get; } = new();

    public string Name => "Meziantou.Framework.Yaml";

    public IYamlConformanceEngine Conformance { get; } = new MeziantouYamlConformanceEngine();

    public int ParseEvents(string yaml) {
        var reader = new Mz.Utf8YamlReader(Utf8(yaml));
        // The reader has no tokens for the stream's start and end, which the event count includes.
        int count = 2;
        while (reader.Read()) {
            switch (reader.TokenKind) {
                case Mz.Utf8YamlTokenKind.Scalar:
                    _ = reader.GetString();
                    ReadProperties(ref reader);
                    break;
                case Mz.Utf8YamlTokenKind.MappingStart:
                case Mz.Utf8YamlTokenKind.SequenceStart:
                    ReadProperties(ref reader);
                    break;
                case Mz.Utf8YamlTokenKind.Alias:
                    // The token is the '*' indicator and the name.
                    _ = Encoding.UTF8.GetString(reader.TokenSpan[1..]);
                    break;
                case Mz.Utf8YamlTokenKind.ByteOrderMark:
                case Mz.Utf8YamlTokenKind.Directive:
                case Mz.Utf8YamlTokenKind.DocumentEndMarker:
                    // Not events of the YAML event stream.
                    continue;
            }

            count++;
        }

        return count;
    }

    private static void ReadProperties(ref Mz.Utf8YamlReader reader) {
        if (reader.AnchorLength > 0) _ = Encoding.UTF8.GetString(reader.AnchorName);
        if (reader.TagLength > 0) _ = reader.GetTag();
    }

    public int LoadTree(string yaml) {
        using Mz.YamlDocument document = Mz.YamlDocument.Parse(Utf8(yaml));
        int count = 0;
        for (int i = 0; i < document.DocumentCount; i++) count += Count(document.GetDocumentRoot(i));
        return count;
    }

    public string LoadAndSave(string yaml) => MzNodes.YamlStream.Load(new StringReader(yaml)).ToStringPreservingFormatting();

    public string EditAndSave(string yaml) {
        MzNodes.YamlStream stream = MzNodes.YamlStream.Load(new StringReader(yaml));
        if (stream.Count > 0 && stream[0].Contents is { } root && FindFirst(root) is { } scalar) scalar.Value = "edited";
        return stream.ToStringPreservingFormatting();
    }

    public object CaptureEvents(string yaml) {
        Mz.IParser parser = Mz.Parser.CreateParser(new StringReader(yaml));
        var events = new List<MzEvents.ParsingEvent>();
        while (parser.MoveNext()) events.Add(parser.Current!);
        return events;
    }

    public string Emit(object events) {
        var output = new StringWriter();
        var emitter = new Mz.Emitter(output);
        foreach (MzEvents.ParsingEvent item in (List<MzEvents.ParsingEvent>)events) emitter.Emit(item);
        return output.ToString();
    }

    // The same value as the other lanes: the first mapping in document order whose first value is a scalar.
    private static MzNodes.YamlValue? FindFirst(MzNodes.YamlNode node) {
        if (node is MzNodes.YamlMapping mapping) {
            foreach (KeyValuePair<MzNodes.YamlNode, MzNodes.YamlNode?> entry in mapping) {
                if (entry.Value is MzNodes.YamlValue value) return value;
                break;
            }
            foreach (KeyValuePair<MzNodes.YamlNode, MzNodes.YamlNode?> entry in mapping) {
                if (FindFirst(entry.Key) is { } inKey) return inKey;
                if (entry.Value is not null && FindFirst(entry.Value) is { } inValue) return inValue;
            }
        } else if (node is MzNodes.YamlSequence sequence) {
            foreach (MzNodes.YamlNode child in sequence) {
                if (FindFirst(child) is { } found) return found;
            }
        }

        return null;
    }

    // Inputs are encoded on first use, which validation does during setup, so timed calls reuse the bytes.
    private byte[] Utf8(string yaml) {
        lock (_utf8) {
            if (!_utf8.TryGetValue(yaml, out byte[]? bytes)) {
                bytes = Encoding.UTF8.GetBytes(yaml);
                _utf8.Add(yaml, bytes);
            }

            return bytes;
        }
    }

    private static int Count(Mz.YamlElement element) {
        switch (element.Kind) {
            case Mz.YamlElementKind.Alias:
                return Count(element.ResolveAlias());
            case Mz.YamlElementKind.Sequence: {
                int count = 1;
                foreach (Mz.YamlElement item in element.EnumerateSequence()) count += Count(item);
                return count;
            }
            case Mz.YamlElementKind.Mapping: {
                int count = 1;
                foreach (KeyValuePair<Mz.YamlElement, Mz.YamlElement> entry in element.EnumerateMapping()) count += Count(entry.Key) + Count(entry.Value);
                return count;
            }
            default:
                _ = element.GetString();
                return 1;
        }
    }
}
