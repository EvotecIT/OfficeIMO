namespace OfficeIMO.Reporting.Crystal;

internal enum CrystalLinkSourceKind {
    Field = 0,
    Formula = 1,
    Parameter = 5
}

// The source ordinal identifies the declaration. The serialized reference retains the
// table qualifier for a later binding check against the query or saved-data catalog.
internal sealed record CrystalSubreportLink(CrystalLinkSourceKind SourceKind, string SourceReference, int SourceOrdinal,
    string SourceDeclaration, CrystalSavedFieldType SourceType, int ParameterIdentifier, string ParameterName,
    CrystalSavedFieldType ParameterType);

internal sealed record CrystalSubreportInvocation(string ObjectName, int Subdocument, string ReportName,
    IReadOnlyList<CrystalSubreportLink> Links);

/// <summary>Reads native subreport invocation and link metadata without executing either report.</summary>
internal sealed class CrystalSubreportReader {
    private const ushort Schema = 0x0700;
    private readonly OfficeLegacyImportLimits _limits;
    private readonly List<NamedValue> _fields = new();
    private readonly List<NamedValue> _formulas = new();
    private readonly List<NamedValue> _parameters = new();
    private readonly Dictionary<int, Child> _children = new();
    private int _remainingCharacters;
    private int _remainingItems;

    private CrystalSubreportReader(OfficeLegacyImportLimits limits) {
        _limits = limits;
        _remainingCharacters = limits.MaxTextCharacters;
        _remainingItems = limits.MaxItems;
    }

    internal static IReadOnlyList<CrystalSubreportInvocation> Read(byte[] definition, Func<int, byte[]> readChild,
        OfficeLegacyImportLimits limits, CancellationToken token) => new CrystalSubreportReader(limits).Read(definition, readChild, token);

    private IReadOnlyList<CrystalSubreportInvocation> Read(byte[] definition, Func<int, byte[]> readChild, CancellationToken token) {
        var invocations = new List<CrystalSubreportInvocation>();
        var records = new CrystalRecordReader(definition);
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            switch (tag) {
                case 0x0073:
                    Require(schema == Schema, "Database field declaration");
                    _fields.Add(ReadNamedValue(record.ReadRecord(0x0072, Schema)));
                    break;
                case 0x0077:
                    Require(schema == Schema, "Formula declaration");
                    _formulas.Add(ReadNamedValue(record.ReadRecord(0x0076, Schema)));
                    break;
                case 0x007a when schema == 0x0701:
                    _parameters.Add(ReadNamedValue(record));
                    break;
                case 0x00a3:
                    Require(schema == Schema, "Subreport object");
                    ClaimItem();
                    invocations.Add(ReadInvocation(record, records, readChild, token));
                    break;
                case 0x00a4: case 0x0103: case 0x0104: case 0x0105: case 0x0106:
                    throw Unsupported("Detached subreport link or object boundary");
            }
        }
        return invocations.AsReadOnly();
    }

    private CrystalSubreportInvocation ReadInvocation(CrystalRecordReader record, CrystalRecordReader records,
        Func<int, byte[]> readChild, CancellationToken token) {
        var geometry = record.ReadRecord(0x009e, Schema);
        geometry.Skip(16);
        string objectName = ReadName(geometry);
        int subdocument = record.ReadInt32();
        Require(objectName.Length != 0 && subdocument > 0 && record.Matches([
            0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0]), "Subreport invocation settings");
        records.ReadRecord(0x00be, Schema);
        records.ReadRecord(0x00fd, Schema);
        records.ReadRecord(0x00ed, Schema);
        records.ReadRecord(0x0101, Schema);
        records.ReadRecord(0x0008, Schema);
        Require(records.ReadRecord(0x0102, Schema).Remaining == 0, "Subreport font boundary");

        var collection = records.ReadRecord(0x0104, Schema);
        var countRecord = collection.ReadRecord(0x0103, Schema);
        int count = countRecord.ReadUInt16();
        Require(collection.Remaining == 0 && countRecord.Remaining == 0, "Subreport link count");
        if (!_children.TryGetValue(subdocument, out var child)) {
            child = ReadChild(readChild(subdocument), token);
            _children.Add(subdocument, child);
        }
        var links = new List<CrystalSubreportLink>();
        var targets = new HashSet<int>();
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            ClaimItem();
            var link = records.ReadRecord(0x0106, Schema);
            int destination = link.ReadUInt16();
            Require(targets.Add(destination), "Duplicate subreport link destination");
            links.Add(ReadLink(link, child.Parameters, destination));
        }
        Require(records.ReadRecord(0x0105, Schema).Remaining == 0 && records.ReadRecord(0x00a4, Schema).Remaining == 0,
            "Subreport link and object boundaries");
        return new CrystalSubreportInvocation(objectName, subdocument, child.Name, links.AsReadOnly());
    }

    private Child ReadChild(byte[] definition, CancellationToken token) {
        var records = new CrystalRecordReader(definition);
        var header = records.ReadRecord(0x0064, Schema);
        Require(header.ReadUInt16() is 12 or 14 && header.Consume([0, 0, 0, 0, 0]), "Subreport header");
        string name = ReadName(header);
        Require(name.Length != 0, "Subreport name");
        var parameters = new Dictionary<int, NamedValue>();
        var parameterNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            Require(tag is not (0x00a3 or 0x00a4 or >= 0x0103 and <= 0x0106), "Nested subreport object or link");
            if (tag != 0x007a || schema != 0x0701) continue;
            var parameter = ReadNamedValue(record);
            int identifier = record.ReadUInt16();
            Require(parameter.Name.Length != 0 && parameterNames.Add(parameter.Name) && !parameters.ContainsKey(identifier),
                "Empty or duplicate child parameter identity");
            parameters.Add(identifier, parameter);
        }
        return new Child(name, parameters);
    }

    private CrystalSubreportLink ReadLink(CrystalRecordReader link, IReadOnlyDictionary<int, NamedValue> parameters, int destination) {
        string source = ReadName(link);
        var kind = (CrystalLinkSourceKind)link.ReadNarrow();
        int ordinal = link.ReadUInt16();
        Require(link.ReadUInt16() == 1 && link.Remaining == 0, "Subreport link settings");
        var declarations = kind switch {
            CrystalLinkSourceKind.Field => _fields,
            CrystalLinkSourceKind.Formula => _formulas,
            CrystalLinkSourceKind.Parameter => _parameters,
            _ => throw Unsupported("Subreport source kind")
        };
        Require(ordinal < declarations.Count && parameters.ContainsKey(destination), "Unresolved subreport link");
        var parent = declarations[ordinal];
        var child = parameters[destination];
        Require(kind switch {
            CrystalLinkSourceKind.Field => source.Length > parent.Name.Length + 1
                && source.EndsWith("." + parent.Name, StringComparison.Ordinal),
            CrystalLinkSourceKind.Formula => source == "@" + parent.Name,
            _ => source == "?" + parent.Name
        }, "Conflicting subreport source reference");
        Require(child.Type is CrystalSavedFieldType.Number or CrystalSavedFieldType.String
            && (parent.Type == child.Type || (parent.Type == CrystalSavedFieldType.Int32 && child.Type == CrystalSavedFieldType.Number)),
            "Subreport link value type");
        return new CrystalSubreportLink(kind, source, ordinal, parent.Name, parent.Type, destination, child.Name, child.Type);
    }

    private NamedValue ReadNamedValue(CrystalRecordReader declaration) {
        ClaimItem();
        var metadata = declaration.ReadRecord(0x0071, Schema);
        string name = ReadName(metadata);
        return new NamedValue(name, (CrystalSavedFieldType)metadata.ReadNarrow());
    }

    private string ReadName(CrystalRecordReader record) => record.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters);

    private void ClaimItem() {
        if (_remainingItems == 0) {
            throw new OfficeInspectionResourceLimitException("crystal-subreport-links", nameof(OfficeLegacyImportLimits.MaxItems), _limits.MaxItems);
        }
        _remainingItems--;
    }

    private static void Require(bool accepted, string option) {
        if (!accepted) throw Unsupported(option);
    }

    private static ReportException Unsupported(string option) =>
        new("CRYSTAL_SUBREPORT_UNSUPPORTED", "Contents", option + " is outside the supported subreport link profile.");

    private sealed record NamedValue(string Name, CrystalSavedFieldType Type);
    private sealed record Child(string Name, IReadOnlyDictionary<int, NamedValue> Parameters);
}
