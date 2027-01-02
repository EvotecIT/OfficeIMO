using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the captured root scalar values associated with a saved query result.</summary>
internal static class CrystalSavedReportParameters {
    private const int MaxPromptMirrorBytes = 16_384;
    private static readonly XNamespace PromptNamespace = "http://www.crystaldecisions.com/report";
    private static readonly XNamespace InstanceNamespace = "http://www.w3.org/2001/XMLSchema-instance";

    internal static IReadOnlyList<ReportParameter> Read(byte[] data, IReadOnlyList<ReportParameter> parameters,
        IReadOnlyList<CrystalParameterBinding> bindings, LegacyImportLimits limits, CancellationToken token,
        bool singleCommandProfile = false, IReadOnlyList<int>? emptyChildScopes = null,
        ReportRecordSelection.NumberAtLeastParameter? fixedSelection = null,
        IReadOnlyList<CrystalSubreportInvocation>? invocations = null, bool displayPair = false) {
        if (parameters.Count > limits.MaxItems) {
            throw OfficeInspectionLimit.Exceeded("crystal-saved-parameters", nameof(limits.MaxItems), limits.MaxItems);
        }
        if (fixedSelection is not null) {
            Require(parameters.Count == 1 && parameters[0].Name == fixedSelection.Parameter && parameters[0].ValueType == typeof(double),
                "The saved selection does not match the numeric parameter.");
        }
        if (displayPair) {
            Require(IsDisplayPair(parameters) && !singleCommandProfile && fixedSelection is null && emptyChildScopes is null
                && invocations is null && !bindings.Any(item => item.IsCommand), "The saved display parameter profile is inconsistent.");
        }
        var records = new CrystalRecordReader(data);
        var directory = records.ReadRecord(0x012f, 0x0700);
        int sources = directory.ReadUInt16();
        Require(sources is 1 or 2 && directory.Matches(new byte[4]), "The saved parameter source count is unsupported.");
        double[]? linkedValues = sources == 2 ? ReadLinkedValues(records, invocations, parameters, token) : null;
        var source = records.ReadRecord(0x003b, 0x0701);
        int sourceId = displayPair || linkedValues is not null ? 1 : 0;
        Require(source.ReadUInt16() == sourceId && source.ReadUInt16() == 1, "The saved parameter data source identity is unsupported.");
        int childCount = source.ReadUInt16() - 1;
        Require(childCount >= 0 && source.Matches([0, 0]), "The saved parameter data source identity is unsupported.");
        bool linkedProfile = childCount != 0;
        Require((linkedValues is null || (linkedProfile && bindings.Any(item => item.IsCommand))) && (!displayPair || !linkedProfile),
            "The saved parameters require matching child scopes.");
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
            && (!singleCommandProfile || bindings.Any(item => item.IsCommand) || (parameters.Count == 1 && fixedSelection is not null))
            && header.Matches(new byte[12]), "The saved parameter count or scope differs from the report definition.");
        // Two or more parameters always carry the complete value records of a mixed capture.
        singleCommandProfile &= parameters.Count == 1;
        var bindingOrdinals = new Dictionary<int, int>(bindings.Count);
        for (int ordinal = 0; ordinal < bindings.Count; ordinal++) {
            token.ThrowIfCancellationRequested();
            int identifier = bindings[ordinal].Identifier;
            Require(!bindingOrdinals.ContainsKey(identifier), "The report parameter identifiers are ambiguous.");
            bindingOrdinals.Add(identifier, ordinal);
        }
        // Only a mixed display pair or a mixed command capture permits root text
        // with prompt metadata outside a linked report.
        bool mixedRoot = displayPair || !singleCommandProfile && !linkedProfile && bindings.Any(binding => binding.IsCommand)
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
            Require(linkedValues is null || scalar.Equals(linkedValues[ordinal]), "The child parameter differs from its linked parent value.");
            Require(parameter.AcceptsValue(scalar) && value.ReadUInt16() == 0 && value.ReadUInt16() == 0 && value.ReadUInt16() == 1,
                "The saved parameter value or its scalar markers are unsupported.");
            int promptingInfo = value.ReadUInt16();
            Require(promptingInfo == 0 || (promptingInfo == 1 && (scalar is double or bool || linkedProfile || mixedRoot)),
                "The saved parameter has unsupported prompt metadata.");
            Require(promptingInfo == 1 || (!displayPair && linkedValues is null), "The saved parameter requires prompt confirmation.");
            if (promptingInfo == 1) ReadPromptMirror(value, scalar, limits.MaxTextCharacters, ref remainingCharacters);
            // The short single-command capture can end after the prompt marker; a validated numeric mirror can also end the record.
            bool optionalLabels = scalar is double && (singleCommandProfile || promptingInfo == 1);
            int labels = optionalLabels && value.Remaining == 0 ? 0 : value.ReadUInt16();
            Require(labels == 0 || (labels == 1 && (scalar is double || (mixedRoot && promptingInfo == 1))), "The saved scalar parameter has unsupported value labels.");
            if (labels == 1) value.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            Require(value.Remaining == 0, "The saved parameter has additional value data.");
            saved[ordinal] = parameter.WithSavedValue(scalar, bindings[ordinal].IsCommand || fixedSelection is not null || linkedValues is not null);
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

    internal static bool IsDisplayPair(IReadOnlyList<ReportParameter> parameters) =>
        parameters.Count == 2 && parameters.All(item => !item.AllowsNull && !item.AllowsRange && !item.AllowsMultipleValues)
            && parameters.Any(item => item.ValueType == typeof(double)) && parameters.Any(item => item.ValueType == typeof(string));

    // The first source holds copies of the parent prompt values in one linked
    // subdocument. Bind each by its child identifier before checking the root.
    private static double[] ReadLinkedValues(CrystalRecordReader records, IReadOnlyList<CrystalSubreportInvocation>? invocations,
        IReadOnlyList<ReportParameter> parameters, CancellationToken token) {
        var source = records.ReadRecord(0x003b, 0x0701);
        Require(source.ReadInt32() == 0 && source.ReadUInt16() == 0, "The linked parameter source is unsupported.");
        int id = source.ReadUInt16();
        Require(id > 0 && source.Matches([0, 1, 0, 0]), "The linked parameter source scope is unsupported.");
        var scope = records.ReadRecord(0x0030, 0x0701);
        Require(scope.ReadInt32() == 0 && scope.ReadUInt16() == id && scope.ReadUInt16() == parameters.Count
            && scope.Matches([.. new byte[11], 1]), "The linked parameter group differs from its source.");
        var matches = invocations?.Where(child => child.Subdocument == id).Take(2).ToArray();
        if (matches is not { Length: 1 } || parameters.Count != 2 || matches[0].Links.Count != parameters.Count) {
            throw Unsupported("The linked parameter source has no unique child invocation.");
        }
        var copy = new double[parameters.Count];
        var seen = new HashSet<int>();
        for (int i = 0; i < parameters.Count; i++) {
            token.ThrowIfCancellationRequested();
            var value = records.ReadRecord(0x0031, 0x0702);
            int identifier = value.ReadInt32();
            var links = matches[0].Links.Where(link => link.ParameterIdentifier == identifier).ToArray();
            if (links.Length != 1 || links[0] is not { SourceKind: CrystalLinkSourceKind.Parameter, SourceType: CrystalSavedFieldType.Number,
                ParameterType: CrystalSavedFieldType.Number } link || (uint)link.SourceOrdinal >= parameters.Count
                || !seen.Add(link.SourceOrdinal) || !link.MatchesParentAlias(parameters[link.SourceOrdinal].Name)) {
                throw Unsupported("The captured child parameter is not bound to a unique parent prompt.");
            }
            Require(value.Consume([6, 0, 0, 0, 1, 0, 0, 0, 8]), "The linked parameter requires a numeric scalar.");
            copy[link.SourceOrdinal] = value.ReadNumberInHundredths();
            Require(value.Matches([0, 0, 0, 0, 0, 1, 0, 0, 0, 0]), "The linked parameter has additional value settings.");
        }
        ReadGroupEnd(records);
        Require(records.ReadRecord(0x003c, 0x0701).Remaining == 0, "The linked parameter source has no closing boundary.");
        return copy;
    }

    private static void ReadGroupEnd(CrystalRecordReader records) =>
        Require(records.ReadRecord(0x0077, 0x0701).Matches([0, 0, 0, 0]) && records.ReadRecord(0x0033, 0x0701).Remaining == 0,
            "The saved parameter group does not end at its declared boundary.");

    private static object ReadScalar(CrystalRecordReader value, ReportParameter parameter, bool readText,
        int characterLimit, ref int remainingCharacters) {
        bool readFlag = parameter.ValueType == typeof(bool);
        var type = readText ? CrystalSavedFieldType.String : readFlag ? CrystalSavedFieldType.Boolean : CrystalSavedFieldType.Number;
        Require(parameter.ValueType == (readText ? typeof(string) : readFlag ? typeof(bool) : typeof(double))
            && value.ReadNarrow() == (int)type && value.ReadUInt16() == 0 && value.ReadUInt16() == 1,
            "The saved parameter is outside the qualified scalar profile.");
        int length = value.ReadInt32();
        if (readFlag) {
            int flag = length == sizeof(ushort) ? value.ReadUInt16() : -1;
            Require(flag is 0 or 1, "The saved yes or no parameter has an unsupported value.");
            return flag == 1;
        }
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
            throw OfficeInspectionLimit.Exceeded("crystal-saved-parameters", nameof(LegacyImportLimits.MaxTextCharacters),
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
                : capturedValue is bool flag ? mirror == (flag ? "true" : "false")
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
