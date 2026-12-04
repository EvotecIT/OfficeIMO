using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the captured root scalar values associated with a saved query result.</summary>
internal static class CrystalSavedReportParameters {
    private const int MaxPromptMirrorBytes = 16_384;
    private static readonly XNamespace PromptNamespace = "http://www.crystaldecisions.com/report";
    private static readonly XNamespace InstanceNamespace = "http://www.w3.org/2001/XMLSchema-instance";

    internal static IReadOnlyList<ReportParameter> Read(byte[] data, IReadOnlyList<ReportParameter> parameters,
        IReadOnlyList<CrystalParameterBinding> bindings, OfficeLegacyImportLimits limits, CancellationToken token) {
        if (parameters.Count > limits.MaxItems) {
            throw new OfficeInspectionResourceLimitException("crystal-saved-parameters", nameof(limits.MaxItems), limits.MaxItems);
        }
        var records = new CrystalRecordReader(data);
        Require(records.ReadRecord(0x012f, 0x0700).Matches([0, 1, 0, 0, 0, 0]), "The saved parameter stream does not declare one root data source.");
        Require(records.ReadRecord(0x003b, 0x0701).Matches([0, 0, 0, 1, 0, 1, 0, 0]), "The saved parameter data source identity is unsupported.");
        var header = records.ReadRecord(0x0030, 0x0701);
        Require(header.ReadUInt16() == 1 && header.ReadUInt16() == parameters.Count && bindings.Count == parameters.Count
            && header.Matches(new byte[12]), "The saved parameter count or scope differs from the report definition.");
        int remainingCharacters = limits.MaxTextCharacters;
        var saved = new ReportParameter[parameters.Count];
        for (int i = 0; i < saved.Length; i++) {
            token.ThrowIfCancellationRequested();
            var value = records.ReadRecord(0x0031, 0x0702);
            int ordinal = value.ReadInt32();
            Require(ordinal < saved.Length && saved[ordinal] is null && bindings[ordinal].Identifier == ordinal,
                "The saved parameter identity is duplicated or cannot be bound to the report definition.");
            var parameter = parameters[ordinal];
            Require(parameter.ValueType == typeof(double) && value.ReadNarrow() == (int)CrystalSavedFieldType.Number
                && value.ReadUInt16() == 0 && value.ReadUInt16() == 1 && value.ReadInt32() == 8,
                "The saved parameter is outside the qualified numeric scalar profile.");
            double number = value.ReadNumberInHundredths();
            Require(parameter.AcceptsValue(number) && value.ReadUInt16() == 0 && value.ReadUInt16() == 0 && value.ReadUInt16() == 1,
                "The saved parameter value or its scalar markers are unsupported.");
            int promptingInfo = value.ReadUInt16();
            Require(promptingInfo is 0 or 1, "The saved parameter has unsupported prompt metadata.");
            if (promptingInfo == 1) ReadPromptMirror(value, number, limits.MaxTextCharacters, ref remainingCharacters);
            int labels = value.ReadUInt16();
            Require(labels is 0 or 1, "The saved scalar parameter has unsupported value labels.");
            if (labels == 1) value.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            Require(value.Remaining == 0, "The saved parameter has additional value data.");
            saved[ordinal] = parameter.WithSavedValue(number, bindings[ordinal].IsCommand);
        }
        Require(records.ReadRecord(0x0077, 0x0701).Matches([0, 0, 0, 0])
            && records.ReadRecord(0x0033, 0x0701).Remaining == 0 && records.ReadRecord(0x003c, 0x0701).Remaining == 0
            && records.ReadRecord(0x0130, 0x0700).Remaining == 0 && records.Remaining == 0,
            "The saved parameter stream does not end at the qualified root boundary.");
        return saved;
    }

    private static void ReadPromptMirror(CrystalRecordReader value, double number, int characterLimit, ref int remainingCharacters) {
        int length = value.ReadInt32();
        Require(length > 0 && length <= MaxPromptMirrorBytes, "The saved parameter prompt metadata exceeds the supported size.");
        if (length > remainingCharacters) {
            throw new OfficeInspectionResourceLimitException("crystal-saved-parameters", nameof(OfficeLegacyImportLimits.MaxTextCharacters),
                characterLimit);
        }
        remainingCharacters -= length;
        using var buffer = new MemoryStream(value.ReadBytes(length), writable: false);
        try {
            using var reader = XmlReader.Create(buffer, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = length
            });
            XElement? root = XDocument.Load(reader).Root;
            var objects = OnlyChild(root, "MetaObject");
            var values = OnlyChild(objects, "Object");
            var scalar = OnlyChild(values, "Value");
            Require(root?.Name == PromptNamespace + "CRMetaObjects" &&
                OnlyMetadata(root, "MetaObject") && OnlyMetadata(objects, "Object", "Properties") &&
                OnlyMetadata(values, "Value") && OnlyMetadata(scalar, "IsNull", "Value", "Description") &&
                (string?)values?.Attribute(InstanceNamespace + "type") == "Values" &&
                (string?)scalar?.Attribute(InstanceNamespace + "type") == "DiscreteValue" &&
                ReadScalarText(scalar, "IsNull") == "false" &&
                double.TryParse(ReadScalarText(scalar, "Value"), NumberStyles.Float, CultureInfo.InvariantCulture, out double mirrored) &&
                mirrored == number, "The saved prompt metadata does not confirm the stored numeric value.");
        } catch (XmlException ex) {
            throw Unsupported("The saved parameter prompt metadata is malformed.", ex);
        }
    }

    private static XElement? OnlyChild(XElement? value, string name) {
        var candidates = value?.Elements(PromptNamespace + name).Take(2).ToArray();
        return candidates?.Length == 1 ? candidates[0] : null;
    }

    private static bool OnlyMetadata(XElement? value, params string[] children) =>
        value is not null && value.Attribute(InstanceNamespace + "nil") is null &&
        value.Elements().All(child => child.Name.Namespace == PromptNamespace && children.Contains(child.Name.LocalName));

    private static string? ReadScalarText(XElement? parent, string name) {
        var value = OnlyChild(parent, name);
        return value is { HasElements: false, HasAttributes: false } ? value.Value : null;
    }

    private static void Require(bool accepted, string message) {
        if (!accepted) throw Unsupported(message);
    }

    internal static ReportException Unsupported(string message, Exception? inner = null) =>
        new("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", "Data Command", message + " Supply fresh application rows.", inner);
}
