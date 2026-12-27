using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal sealed class MsgNamedPropertyMap {
    private const string Storage = "__nameid_version1.0";
    private readonly Dictionary<ushort, MapiNamedProperty> _properties;

    private MsgNamedPropertyMap(Dictionary<ushort, MapiNamedProperty> properties) => _properties = properties;

    internal MapiNamedProperty? Get(ushort propertyId) => _properties.TryGetValue(propertyId, out MapiNamedProperty? value) ? value : null;

    internal static MsgNamedPropertyMap Read(OfficeCompoundFile compound, IList<EmailDiagnostic> diagnostics, MsgParserState state) =>
        new(MapiNamedPropertyStreams.Read(Stream(compound, "00030102"), Stream(compound, "00020102"), Stream(compound, "00040102"),
            allowEmptySet: false, (code, message, severity) =>
                diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_NAMEID_" + code, message, severity, Storage)), state.CancellationToken));

    private static byte[] Stream(OfficeCompoundFile compound, string tag) =>
        compound.Streams.TryGetValue(string.Concat(Storage, "/__substg1.0_", tag), out byte[]? bytes) ? bytes : Array.Empty<byte>();
}
