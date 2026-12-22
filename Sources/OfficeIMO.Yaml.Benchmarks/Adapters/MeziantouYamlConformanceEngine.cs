using OfficeIMO.Yaml.Tests.Conformance;
using Mz = Meziantou.Framework.Yaml;
using MzEvents = Meziantou.Framework.Yaml.Events;

namespace OfficeIMO.Yaml.Benchmarks.Adapters;

/// <summary>
/// Meziantou.Framework.Yaml through its event parser, its read-only UTF-8 document for loading and its editable stream
/// for saving. Loading resolves each node's text with the shared YAML 1.2 core-schema resolver, as the other adapters do.
/// </summary>
internal sealed class MeziantouYamlConformanceEngine : IYamlConformanceEngine {
    public string Name => "Meziantou.Framework.Yaml";

    // The stream copies the text it was loaded from when nothing changed, so an unchanged save is lossless.
    public YamlEngineFeatures Features => YamlEngineFeatures.Events | YamlEngineFeatures.Load | YamlEngineFeatures.RoundTrip | YamlEngineFeatures.Lossless;

    public IReadOnlyList<YamlTestEvent> Parse(byte[] yaml) {
        Mz.IParser parser = Mz.Parser.CreateParser(new StringReader(YamlTextEncoding.Decode(yaml, out _)));
        var events = new List<YamlTestEvent>();
        while (parser.MoveNext()) events.Add(Convert(parser.Current!));
        return events;
    }

    public IReadOnlyList<YamlConformanceNode> Load(byte[] yaml) {
        using Mz.YamlDocument document = Mz.YamlDocument.Parse(YamlTextEncoding.Decode(yaml, out _));
        var documents = new List<YamlConformanceNode>();
        for (int i = 0; i < document.DocumentCount; i++) documents.Add(ToNode(document.GetDocumentRoot(i), 0));
        return documents;
    }

    /// <inheritdoc />
    public byte[] Emit(IReadOnlyList<YamlTestEvent> events) => throw new NotSupportedException();

    public byte[] RoundTrip(byte[] yaml) {
        string text = YamlTextEncoding.Decode(yaml, out YamlTextEncoding encoding);
        return encoding.Encode(Mz.Nodes.YamlStream.Load(new StringReader(text)).ToStringPreservingFormatting());
    }

    private static YamlTestEvent Convert(MzEvents.ParsingEvent value) => value switch {
        MzEvents.StreamStart => YamlTestEvent.StreamStart(),
        MzEvents.StreamEnd => YamlTestEvent.StreamEnd(),
        MzEvents.DocumentStart start => YamlTestEvent.DocumentStart(!start.IsImplicit),
        MzEvents.DocumentEnd end => YamlTestEvent.DocumentEnd(!end.IsImplicit),
        MzEvents.MappingStart map => YamlTestEvent.MappingStart(map.Style == Mz.YamlStyle.Flow, map.Anchor, map.Tag),
        MzEvents.MappingEnd => YamlTestEvent.MappingEnd(),
        MzEvents.SequenceStart sequence => YamlTestEvent.SequenceStart(sequence.Style == Mz.YamlStyle.Flow, sequence.Anchor, sequence.Tag),
        MzEvents.SequenceEnd => YamlTestEvent.SequenceEnd(),
        MzEvents.Scalar scalar => YamlTestEvent.Scalar(scalar.Value, Style(scalar.Style), scalar.Anchor, scalar.Tag),
        MzEvents.AnchorAlias alias => YamlTestEvent.Alias(alias.Value),
        _ => throw new NotSupportedException("Unknown Meziantou.Framework.Yaml event " + value.GetType().Name + ".")
    };

    private static YamlConformanceNode ToNode(Mz.YamlElement element, int depth) {
        if (depth > 1000) throw new InvalidOperationException("Nesting is too deep or recursive.");
        switch (element.Kind) {
            case Mz.YamlElementKind.Alias:
                return ToNode(element.ResolveAlias(), depth + 1);
            case Mz.YamlElementKind.Scalar:
                return YamlCoreSchema.Resolve(element.GetString() ?? string.Empty, element.ScalarStyle is Mz.ScalarStyle.Plain or Mz.ScalarStyle.Any, element.Tag);
            case Mz.YamlElementKind.Sequence: {
                var items = new List<YamlConformanceNode>();
                foreach (Mz.YamlElement child in element.EnumerateSequence()) items.Add(ToNode(child, depth + 1));
                return YamlConformanceNode.Sequence(items);
            }
            default: {
                var entries = new List<KeyValuePair<YamlConformanceNode, YamlConformanceNode>>();
                foreach (KeyValuePair<Mz.YamlElement, Mz.YamlElement> entry in element.EnumerateMapping()) {
                    entries.Add(new(ToNode(entry.Key, depth + 1), ToNode(entry.Value, depth + 1)));
                }

                return YamlConformanceNode.Mapping(entries);
            }
        }
    }

    private static YamlTestScalarStyle Style(Mz.ScalarStyle style) => style switch {
        Mz.ScalarStyle.SingleQuoted => YamlTestScalarStyle.SingleQuoted,
        Mz.ScalarStyle.DoubleQuoted => YamlTestScalarStyle.DoubleQuoted,
        Mz.ScalarStyle.Literal => YamlTestScalarStyle.Literal,
        Mz.ScalarStyle.Folded => YamlTestScalarStyle.Folded,
        _ => YamlTestScalarStyle.Plain
    };
}
