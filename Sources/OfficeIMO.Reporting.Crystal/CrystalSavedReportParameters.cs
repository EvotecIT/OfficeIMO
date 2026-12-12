using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the captured root scalar values associated with a saved query result.</summary>
internal static class CrystalSavedReportParameters {
    private const int MaxPromptMirrorBytes = 16_384;
    private static readonly XNamespace PromptNamespace = "http://www.crystaldecisions.com/report";
    private static readonly XNamespace InstanceNamespace = "http://www.w3.org/2001/XMLSchema-instance";

    internal static IReadOnlyList<ReportParameter> Read(byte[] data, IReadOnlyList<ReportParameter> parameters,
        IReadOnlyList<CrystalParameterBinding> bindings, OfficeLegacyImportLimits limits, CancellationToken token,
        bool singleCommandProfile = false, IReadOnlyList<int>? emptyChildScopes = null,
        ReportRecordSelection.NumberAtLeastParameter? fixedSelection = null) {
        if (parameters.Count > limits.MaxItems) {
            throw new OfficeInspectionResourceLimitException("crystal-saved-parameters", nameof(limits.MaxItems), limits.MaxItems);
        }
        if (fixedSelection is not null) {
            Require(parameters.Count == 1 && parameters[0].Name == fixedSelection.Parameter && parameters[0].ValueType == typeof(double),
                "The saved selection does not match the numeric parameter.");
        }
        var records = new CrystalRecordReader(data);
        Require(records.ReadRecord(0x012f, 0x0700).Matches([0, 1, 0, 0, 0, 0]), "The saved parameter stream does not declare one root data source.");
        var source = records.ReadRecord(0x003b, 0x0701);
        Require(source.ReadUInt16() == 0 && source.ReadUInt16() == 1, "The saved parameter data source identity is unsupported.");
        int childCount = source.ReadUInt16() - 1;
        Require(childCount >= 0 && source.Matches([0, 0]), "The saved parameter data source identity is unsupported.");
        bool linkedProfile = childCount != 0;
        HashSet<int>? childIds = null;
        if (linkedProfile) {
            if (singleCommandProfile || emptyChildScopes is null || emptyChildScopes.Count != childCount) {
                throw Unsupported("The saved parameter scopes do not match the report definition.");
            }
            childIds = new HashSet<int>(emptyChildScopes);
            Require(childIds.Count == childCount && !childIds.Contains(0), "The expected saved parameter scopes are unsupported.");
        }
        var header = records.ReadRecord(0x0030, 0x0701);
        Require(header.ReadUInt16() == 1 && header.ReadUInt16() == parameters.Count && bindings.Count == parameters.Count
            && (!singleCommandProfile || (parameters.Count == 1 && (bindings[0].IsCommand || fixedSelection is not null)))
            && header.Matches(new byte[12]), "The saved parameter count or scope differs from the report definition.");
        var bindingOrdinals = new Dictionary<int, int>(bindings.Count);
        for (int ordinal = 0; ordinal < bindings.Count; ordinal++) {
            token.ThrowIfCancellationRequested();
            int identifier = bindings[ordinal].Identifier;
            Require(!bindingOrdinals.ContainsKey(identifier), "The report parameter identifiers are ambiguous.");
            bindingOrdinals.Add(identifier, ordinal);
        }
        // The root catalog three slots before the rows also carries mixed scalar captures.
        // Keep the single-text profile tied to its separate slot and command binding.
        bool mixedRoot = !singleCommandProfile && !linkedProfile && bindings.Any(binding => binding.IsCommand)
            && parameters.Any(parameter => parameter.ValueType == typeof(double))
            && parameters.Any(parameter => parameter.ValueType == typeof(string));
        int remainingCharacters = limits.MaxTextCharacters;
        var saved = new ReportParameter[parameters.Count];
        for (int i = 0; i < saved.Length; i++) {
            token.ThrowIfCancellationRequested();
            var value = records.ReadRecord(0x0031, 0x0702);
            int identifier = value.ReadInt32();
            Require(bindingOrdinals.TryGetValue(identifier, out int ordinal) && saved[ordinal] is null,
                "The saved parameter identity is duplicated or cannot be bound to the report definition.");
            var parameter = parameters[ordinal];
            bool readText = (singleCommandProfile || linkedProfile || mixedRoot) && parameter.ValueType == typeof(string);
            object scalar = ReadScalar(value, parameter, readText, limits.MaxTextCharacters, ref remainingCharacters);
            Require(parameter.AcceptsValue(scalar) && value.ReadUInt16() == 0 && value.ReadUInt16() == 0 && value.ReadUInt16() == 1,
                "The saved parameter value or its scalar markers are unsupported.");
            int promptingInfo = value.ReadUInt16();
            Require(promptingInfo == 0 || (promptingInfo == 1 && (scalar is double || linkedProfile || mixedRoot)),
                "The saved parameter has unsupported prompt metadata.");
            if (promptingInfo == 1) ReadPromptMirror(value, scalar, limits.MaxTextCharacters, ref remainingCharacters);
            // The short single-command capture can end after the prompt marker; a validated numeric mirror can also end the record.
            bool optionalLabels = scalar is double && (singleCommandProfile || promptingInfo == 1);
            int labels = optionalLabels && value.Remaining == 0 ? 0 : value.ReadUInt16();
            Require(labels == 0 || (labels == 1 && (scalar is double || (mixedRoot && promptingInfo == 1))), "The saved scalar parameter has unsupported value labels.");
            if (labels == 1) value.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            Require(value.Remaining == 0, "The saved parameter has additional value data.");
            saved[ordinal] = parameter.WithSavedValue(scalar, bindings[ordinal].IsCommand || fixedSelection is not null);
        }
        ReadGroupEnd(records);
        for (int i = 0; i < childCount; i++) {
            token.ThrowIfCancellationRequested();
            var group = records.ReadRecord(0x0030, 0x0701);
            Require(group.ReadUInt16() == 0 && group.ReadUInt16() == 0 && childIds!.Remove(group.ReadUInt16())
                && group.Matches(new byte[14]), "The saved child parameter scope is duplicated, populated, or unknown.");
            ReadGroupEnd(records);
        }
        Require(records.ReadRecord(0x003c, 0x0701).Remaining == 0
            && records.ReadRecord(0x0130, 0x0700).Remaining == 0 && records.Remaining == 0,
            "The saved parameter stream does not end at the qualified root boundary.");
        return saved;
    }

    private static void ReadGroupEnd(CrystalRecordReader records) =>
        Require(records.ReadRecord(0x0077, 0x0701).Matches([0, 0, 0, 0]) && records.ReadRecord(0x0033, 0x0701).Remaining == 0,
            "The saved parameter group does not end at its declared boundary.");

    private static object ReadScalar(CrystalRecordReader value, ReportParameter parameter, bool readText,
        int characterLimit, ref int remainingCharacters) {
        var type = readText ? CrystalSavedFieldType.String : CrystalSavedFieldType.Number;
        Require(parameter.ValueType == (readText ? typeof(string) : typeof(double))
            && value.ReadNarrow() == (int)type && value.ReadUInt16() == 0 && value.ReadUInt16() == 1,
            "The saved parameter is outside the qualified scalar profile.");
        int length = value.ReadInt32();
        if (!readText) {
            Require(length == 8, "The saved numeric parameter has an unsupported width.");
            return value.ReadNumberInHundredths();
        }

        Require(length is >= 1 and <= 65535 && value.ReadInt32() == length,
            "The saved text command parameter has an unsupported width or contradictory lengths.");
        return value.ReadNameValue(length, characterLimit, ref remainingCharacters);
    }

    private static void ReadPromptMirror(CrystalRecordReader value, object capturedValue, int characterLimit, ref int remainingCharacters) {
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
            string? mirror = ReadScalarText(scalar, "Value");
            bool agrees = capturedValue is string text ? string.Equals(mirror, text, StringComparison.Ordinal)
                : double.TryParse(mirror, NumberStyles.Float, CultureInfo.InvariantCulture, out double mirrored)
                  && mirrored == (double)capturedValue;
            Require(root?.Name == PromptNamespace + "CRMetaObjects" &&
                OnlyMetadata(root, "MetaObject") && OnlyMetadata(objects, "Object", "Properties") &&
                OnlyMetadata(values, "Value") && OnlyMetadata(scalar, "IsNull", "Value", "Description") &&
                (string?)values?.Attribute(InstanceNamespace + "type") == "Values" &&
                (string?)scalar?.Attribute(InstanceNamespace + "type") == "DiscreteValue" &&
                ReadScalarText(scalar, "IsNull") == "false" && agrees,
                "The saved prompt metadata does not confirm the stored value.");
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
