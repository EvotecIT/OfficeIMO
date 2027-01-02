using System.Collections.ObjectModel;
using System.Globalization;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Model;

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
    CrystalSavedFieldType ParameterType) {
    internal int? SelectionField { get; init; }
    internal bool MatchesParentAlias(string alias) => SourceKind == CrystalLinkSourceKind.Parameter && SourceDeclaration == alias;
}

internal sealed record CrystalSubreportInvocation(ReportSubreportSite Site, int Subdocument, string ReportName,
    IReadOnlyList<CrystalSubreportLink> Links) {
    internal (int Offset, int Length) RecordSpan { get; init; }
    internal bool IsOnDemand { get; init; }
    internal string? ProblemCode { get; init; }
}

/// <summary>Reads native subreport invocation and link metadata without executing either report.</summary>
internal sealed partial class CrystalSubreportReader {
    private const ushort Schema = 0x0700;
    private readonly LegacyImportLimits _limits;
    private readonly List<NamedValue> _fields = new();
    private readonly List<NamedValue> _formulas = new();
    private readonly List<NamedValue> _parameters = new();
    private readonly List<ReportParameter> _boundParameters = new();
    private readonly HashSet<string> _parentParameterNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<int, Child> _children = new();
    private readonly Dictionary<int, string> _unlinkedChildren = new();
    private readonly bool _compileData;
    private readonly bool _allowUnlinked;
    private int _remainingCharacters;
    private int _remainingItems;
    private IReadOnlyList<CrystalDatabaseField> _rootFieldDeclarations = Array.Empty<CrystalDatabaseField>();

    private CrystalSubreportReader(LegacyImportLimits limits, bool compileData = false, bool allowUnlinked = false) {
        _limits = limits;
        _compileData = compileData;
        _allowUnlinked = allowUnlinked;
        _remainingCharacters = limits.MaxTextCharacters;
        _remainingItems = limits.MaxItems;
    }

    internal static IReadOnlyList<CrystalSubreportInvocation> Read(byte[] definition, Func<int, byte[]> readChild,
        LegacyImportLimits limits, CancellationToken token) =>
        new CrystalSubreportReader(limits, allowUnlinked: true).Read(definition, readChild, token);

    internal static void Inspect(byte[] definition, Func<int, byte[]> readChild, LegacyImportLimits limits,
        CancellationToken token, List<CrystalSubreportInvocation> placements) =>
        new CrystalSubreportReader(limits, allowUnlinked: true).Read(definition, readChild, token, inspected: placements);

    /// <summary>Reads the requested placements without opening definitions for other children.</summary>
    internal static IReadOnlyList<CrystalSubreportInvocation> ReadChildPlacements(byte[] definition, int subdocument,
        Func<int, byte[]> readChild, LegacyImportLimits limits, CancellationToken token) =>
        new CrystalSubreportReader(limits, allowUnlinked: true).Read(definition, readChild, token, subdocument);

    /// <summary>Validates root placement spans and returns a compiler for invocations that declare links.</summary>
    internal static Func<ReportLinkedDataPlan>? ReadRootData(byte[] definition, Func<int, byte[]> readChild,
        LegacyImportLimits limits, CancellationToken token, out IReadOnlyList<CrystalSubreportInvocation> invocations,
        bool expandOnDemand = false) {
        var reader = new CrystalSubreportReader(limits, compileData: true, allowUnlinked: true);
        invocations = reader.Read(definition, readChild, token);
        // The print plan is the only consumer of an expanded on-demand target.
        // Parent table exports and the standalone link reader keep their usual scope.
        var linked = invocations.Where(item => (expandOnDemand || !item.IsOnDemand) && item.Links.Count != 0).ToArray();
        var required = linked.Where(item => !item.IsOnDemand).ToArray();
        if (required.Length != 0 && required.Length != linked.Length) {
            // Expansion can only block the printed pages. Check the links that the data needs on their own first.
            var mandatory = new CrystalSubreportReader(limits, compileData: true, allowUnlinked: true);
            mandatory.Read(definition, readChild, token);
            mandatory.CompileLinkedData(required, token);
        }
        return linked.Length == 0 ? null : () => reader.CompileLinkedData(linked, token);
    }

    internal static ReportLinkedDataPlan ReadLinkedData(byte[] definition, Func<int, byte[]> readChild,
        LegacyImportLimits limits, CancellationToken token) => ReadLinkedData(definition, readChild, limits, token, out _);

    internal static ReportLinkedDataPlan ReadLinkedData(byte[] definition, Func<int, byte[]> readChild,
        LegacyImportLimits limits, CancellationToken token, out IReadOnlyList<CrystalSubreportInvocation> invocations) {
        var reader = new CrystalSubreportReader(limits, compileData: true);
        invocations = reader.Read(definition, readChild, token);
        return reader.CompileLinkedData(invocations, token);
    }

    private ReportLinkedDataPlan CompileLinkedData(IReadOnlyList<CrystalSubreportInvocation> invocations, CancellationToken token) {
        var definitions = new Dictionary<int, ReportLinkedChildDefinition>();
        var children = new List<ReportLinkedChild>();
        Require(invocations.Count > 0, "Missing linked data invocation");
        var band = invocations[0].Site.Band;
        Require(band is ReportBandKind.PageHeader or ReportBandKind.Detail or ReportBandKind.ReportFooter, "Unsupported linked data band");
        foreach (var invocation in invocations) {
            token.ThrowIfCancellationRequested();
            Require(invocation.Site.Band == band && invocation.Links.Count > 0, "Mixed bands or unlinked data invocation");
            if (!definitions.TryGetValue(invocation.Subdocument, out var definition)) {
                var child = _children[invocation.Subdocument];
                var fields = child.Fields.ToDictionary(field => field.Name, field => field.Name, StringComparer.Ordinal);
                var types = child.Fields.ToDictionary(field => field.Name, field => field.ClrType, StringComparer.Ordinal);
                var dataset = new ReportDataset(CrystalLayoutReader.DatasetName, new ReadOnlyDictionary<string, string>(fields),
                    new ReadOnlyDictionary<string, Type>(types));
                definition = new ReportLinkedChildDefinition("Subdocument " + invocation.Subdocument.ToString(CultureInfo.InvariantCulture),
                    child.Name, dataset, Array.AsReadOnly(child.BoundParameters.ToArray()));
                definitions.Add(invocation.Subdocument, definition);
            }
            Require(invocation.Links.Count == definition.Parameters.Count, "Unbound child parameters");
            var links = new List<ReportSubreportLink>();
            foreach (var link in invocation.Links) {
                token.ThrowIfCancellationRequested();
                links.Add(CompileLink(link, band));
            }
            ReportExpression? suppress = null;
            if (_linkedSectionVisibility.TryGetValue(invocation.Site.SectionOrdinal, out int condition)) {
                if (condition >= 0) suppress = ReadLinkedFormula(condition, band, suppress: true);
                else {
                    Require(invocations.Count == 1 && invocation.Links.Count == 1 && invocation.Links[0].SelectionField.HasValue,
                        "Unconditional detail link");
                    suppress = new CrystalStaticExpression("False", _ => false);
                }
            }
            children.Add(new ReportLinkedChild(invocation.Site, definition, links.AsReadOnly(), suppress));
        }
        return new ReportLinkedDataPlan(_boundParameters, children,
            band is ReportBandKind.Detail or ReportBandKind.ReportFooter ? CreateParentDataset() : null);
    }

    private IReadOnlyList<CrystalSubreportInvocation> Read(byte[] definition, Func<int, byte[]> readChild, CancellationToken token,
        int? requestedSubdocument = null, List<CrystalSubreportInvocation>? inspected = null) {
        // Root prompts may name a database field as their lookup, as the regular compile accepts.
        if (_compileData) _rootFieldDeclarations = CrystalDatabaseField.ReadDeclarations(definition, _limits, token);
        var invocations = inspected ?? new List<CrystalSubreportInvocation>();
        var records = new CrystalRecordReader(definition);
        int sectionOrdinal = -1;
        ushort? activeBand = null;
        bool inDetailArea = false;
        bool detailAreaValidated = false;
        CrystalRecordReader? detailAreaFormat = null;
        CrystalRecordReader? section = null;
        CrystalRecordReader? sectionFormat = null;
        (int Height, int Flags, int ObjectCount) sectionHeader = default;
        string? sectionName = null;
        var objectNames = new HashSet<string>(StringComparer.Ordinal);
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            int recordOffset = definition.Length - records.Remaining;
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag is >= 0x008d and <= 0x009a) {
                if ((tag & 1) != 0) {
                    Require(activeBand is null && schema == Schema, "Subreport section nesting");
                    activeBand = tag;
                    section = record.ReadRecord(0x008c, Schema);
                    sectionFormat = null;
                    sectionOrdinal++;
                    sectionName = null;
                    objectNames.Clear();
                } else {
                    Require(activeBand + 1 == tag && schema == Schema && record.Remaining == 0, "Subreport section boundary");
                    activeBand = null;
                    section = null;
                }
                continue;
            }
            switch (tag) {
                case 0x0086 when _compileData:
                    Require(!inDetailArea && schema == Schema, "Detail area framing");
                    inDetailArea = true;
                    detailAreaValidated = false;
                    detailAreaFormat = null;
                    break;
                case 0x0087 when _compileData:
                    Require(inDetailArea && schema == Schema && record.Remaining == 0, "Detail area boundary");
                    inDetailArea = false;
                    break;
                case 0x0073:
                    Require(schema == Schema, "Database field declaration");
                    _fields.Add(ReadNamedValue(record.ReadRecord(0x0072, Schema)));
                    break;
                case 0x0077:
                    Require(schema == Schema, "Formula declaration");
                    var formula = record.ReadRecord(0x0076, Schema);
                    var formulaName = ReadNamedValue(formula, out var metadata);
                    if (_compileData) _formulaBodies.Add(new NativeFormula(formula, metadata, record));
                    _formulas.Add(formulaName);
                    break;
                case 0x007a when schema == 0x0701:
                    if (_compileData) {
                        var parameter = ReadBoundParameter(record).Parameter;
                        Require(_parentParameterNames.Add(parameter.Name), "Duplicate parent parameter");
                        _boundParameters.Add(parameter);
                        _parameters.Add(new NamedValue(parameter.Name, NativeType(parameter)));
                    } else {
                        _parameters.Add(ReadNamedValue(record));
                    }
                    break;
                case 0x00ff when _compileData && activeBand is (0x0095 or 0x008f) && sectionFormat is null:
                    Require(schema == Schema, "Linked section format schema");
                    sectionFormat = record;
                    break;
                case 0x00ff when _compileData && inDetailArea && activeBand is null && detailAreaFormat is null:
                    Require(schema == Schema, "Detail area format schema");
                    detailAreaFormat = record;
                    break;
                case 0x00a3:
                    if (schema != Schema || activeBand is not ushort bandTag || section is null) throw Unsupported("Subreport object scope");
                    ClaimItem();
                    if (sectionName is null) {
                        sectionHeader = (section.ReadSignedInt32(), section.ReadUInt16(), section.ReadUInt16());
                        sectionName = ReadName(section);
                        Require(sectionName.Length != 0, "Subreport section name");
                    }
                    Require(objectNames.Count < sectionHeader.ObjectCount, "Subreport placements exceed the section object count");
                    var frame = ReadInvocationFrame(record, records, inspected is not null);
                    var band = ReadBandKind(bandTag);
                    var site = new ReportSubreportSite(band, sectionName, sectionOrdinal, frame.ObjectName);
                    Require(objectNames.Add(site.ObjectName), "Duplicate subreport placement");
                    if (requestedSubdocument is int requested && frame.Subdocument != requested) {
                        SkipLinks(frame.LinkCount, records, token);
                        break;
                    }
                    bool linkedData = _compileData && frame.LinkCount != 0;
                    if (linkedData && band == ReportBandKind.Detail) {
                        if (sectionHeader.Height < 0) throw new InvalidDataException("The linked detail subreport section height exceeds the supported range.");
                        Require(sectionHeader is { Height: > 0, Flags: 0, ObjectCount: > 0 }, "Detail subreport section header");
                        Require(!_linkedSectionVisibility.ContainsKey(sectionOrdinal), "Multiple detail child objects in one section");
                        if (!inDetailArea || detailAreaFormat is null || sectionFormat is null) {
                            throw Unsupported("Missing detail area or section format");
                        }
                        if (!detailAreaValidated) {
                            ValidateDetailArea(detailAreaFormat);
                            detailAreaValidated = true;
                        }
                        // Selection is encoded on the section and link, independently of
                        // how many other fields are printed next to this object.
                        int visibility = ReadLinkedVisibility(sectionFormat, ReportBandKind.Detail, _allowUnlinked && frame.LinkCount == 1);
                        Require(visibility < 0 || sectionHeader.ObjectCount == 1, "Conditional detail subreport section header");
                        _linkedSectionVisibility.Add(sectionOrdinal, visibility);
                    }
                    if (linkedData && band == ReportBandKind.ReportFooter && !_linkedSectionVisibility.ContainsKey(sectionOrdinal)) {
                        if (sectionFormat is null) throw Unsupported("Missing report footer section format");
                        _linkedSectionVisibility.Add(sectionOrdinal, ReadLinkedVisibility(sectionFormat, ReportBandKind.ReportFooter));
                    }
                    var invocation = inspected is null
                        ? ReadInvocation(frame, site, records, readChild, token)
                        : InspectInvocation(frame, site, records, readChild, token);
                    invocations.Add(invocation with { RecordSpan = (recordOffset, definition.Length - records.Remaining - recordOffset) });
                    break;
                case 0x00a4: case 0x0103: case 0x0104: case 0x0105: case 0x0106:
                    throw Unsupported("Detached subreport link or object boundary");
            }
        }
        Require(activeBand is null && !inDetailArea, "Unclosed subreport section or area");
        return invocations.AsReadOnly();
    }

    private CrystalSubreportInvocation InspectInvocation(SubreportFrame frame, ReportSubreportSite site,
        CrystalRecordReader records, Func<int, byte[]> readChild, CancellationToken token) {
        // A missing child or an unsupported link can only be isolated after verifying
        // the complete link collection and both closing records on the original cursor.
        var cursor = records.Fork();
        try {
            var invocation = ReadInvocation(frame, site, cursor, readChild, token);
            records.Skip(cursor.Position - records.Position);
            return frame.KnownSettings ? invocation : invocation with { ProblemCode = "CRYSTAL_SUBREPORT_SETTINGS_UNSUPPORTED" };
        } catch (Exception error) when (error is ReportException or NotSupportedException) {
            SkipLinks(frame.LinkCount, records, token);
            return new CrystalSubreportInvocation(site, frame.Subdocument, string.Empty, Array.Empty<CrystalSubreportLink>()) {
                IsOnDemand = frame.IsOnDemand,
                ProblemCode = (error as ReportException)?.Code ?? "CRYSTAL_SUBREPORT_UNSUPPORTED"
            };
        }
    }

    private void SkipLinks(int count, CrystalRecordReader records, CancellationToken token) {
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            ClaimItem();
            records.ReadRecord(0x0106, Schema);
        }
        ReadInvocationBoundary(records);
    }

    private SubreportFrame ReadInvocationFrame(CrystalRecordReader record, CrystalRecordReader records, bool inspecting) {
        var geometry = record.ReadRecord(0x009e, Schema);
        geometry.Skip(16);
        string objectName = ReadName(geometry);
        int subdocument = record.ReadInt32();
        Require(objectName.Length != 0 && subdocument > 0, "Subreport invocation identity");
        bool known = ReadInvocationSettings(record, out bool onDemand);
        Require(known || inspecting, "Subreport invocation settings");
        records.ReadRecord(0x00be, Schema);
        var objectFormat = records.ReadRecord(0x00fd, Schema);
        var objectBorder = records.ReadRecord(0x00ed, Schema);
        records.ReadRecord(0x0101, Schema);
        records.ReadRecord(0x0008, Schema);
        Require(records.ReadRecord(0x0102, Schema).Remaining == 0, "Subreport font boundary");

        int count = ReadLinkCount(records);
        return new SubreportFrame(objectName, subdocument, count, onDemand, objectFormat, objectBorder, known);
    }

    internal static bool ReadInvocationSettings(CrystalRecordReader record, out bool onDemand) {
        int flag = record.Remaining == 22 ? record.PeekByte(3) : -1;
        onDemand = flag == 1;
        return flag is 0 or 1 && record.Consume([0, 1, 0, (byte)flag]) && record.Matches([
            0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0]);
    }

    internal static bool MatchesChildBounds(CrystalRecordReader geometry, bool legacy) =>
        geometry.Matches(legacy ? [.. new byte[11], 1, 0] : [.. new byte[11], 1, 0, .. Enumerable.Repeat(byte.MaxValue, 8)]);

    internal static int ReadLinkCount(CrystalRecordReader records) {
        var collection = records.ReadRecord(0x0104, Schema);
        var countRecord = collection.ReadRecord(0x0103, Schema);
        int count = countRecord.ReadUInt16();
        Require(collection.Remaining == 0 && countRecord.Remaining == 0, "Subreport link count");
        return count;
    }

    private CrystalSubreportInvocation ReadInvocation(SubreportFrame frame, ReportSubreportSite site, CrystalRecordReader records,
        Func<int, byte[]> readChild, CancellationToken token) {
        Require(!frame.IsOnDemand || frame.LinkCount == 0
            || (_allowUnlinked && site.Band == ReportBandKind.Detail), "On-demand subreport links");
        if (frame.LinkCount == 0) {
            Require(_allowUnlinked, "Unlinked subreport invocation");
            ReadInvocationBoundary(records);
            if (!_unlinkedChildren.TryGetValue(frame.Subdocument, out string? name)) {
                var childRecords = new CrystalRecordReader(readChild(frame.Subdocument));
                name = ReadChildName(childRecords, allowLegacyUnlinked: true);
                while (childRecords.Remaining != 0) ReadChildRecord(childRecords, token, out _, out _);
                _unlinkedChildren.Add(frame.Subdocument, name);
            }
            return new CrystalSubreportInvocation(site, frame.Subdocument, name, Array.Empty<CrystalSubreportLink>()) {
                IsOnDemand = frame.IsOnDemand
            };
        }

        bool fieldSelection = site.Band == ReportBandKind.Detail && frame.LinkCount == 1 &&
            _linkedSectionVisibility.TryGetValue(site.SectionOrdinal, out int condition) && condition < 0;
        if (_compileData && site.Band is (ReportBandKind.Detail or ReportBandKind.ReportFooter)) {
            ValidateLinkedObject(frame.Format, frame.Border, site.Band, fieldSelection);
        }
        if (!_children.TryGetValue(frame.Subdocument, out var child)) {
            child = ReadChild(readChild(frame.Subdocument), site.Band, token, fieldSelection);
            _children.Add(frame.Subdocument, child);
        }
        var links = new List<CrystalSubreportLink>();
        var targets = new HashSet<int>();
        for (int i = 0; i < frame.LinkCount; i++) {
            token.ThrowIfCancellationRequested();
            ClaimItem();
            var link = records.ReadRecord(0x0106, Schema);
            int destination = link.ReadUInt16();
            Require(targets.Add(destination), "Duplicate subreport link destination");
            var binding = ReadLink(link, child.Parameters, destination);
            // An explicit parameter link supplies a value without filtering the child.
            // Selection links additionally identify the matching child field.
            if (frame.IsOnDemand && binding.SelectionField.HasValue) {
                Require(frame.LinkCount == 1 && binding.SourceType == CrystalSavedFieldType.Int32,
                    "On-demand subreport field selection");
            }
            if (_compileData) {
                Require(fieldSelection == binding.SelectionField.HasValue, "Subreport selection link scope");
                if (binding.SelectionField is int index) {
                    Require(index < child.Fields.Count && child.Fields[index].Type == CrystalSavedFieldType.Int32,
                        "Linked selection field");
                }
            }
            if (child.RetainedAliases.TryGetValue(destination, out string? alias)) {
                Require(binding.MatchesParentAlias(alias),
                    "Unmatched retained child parameter alias");
            }
            links.Add(binding);
        }
        ReadInvocationBoundary(records);
        return new CrystalSubreportInvocation(site, frame.Subdocument, child.Name, links.AsReadOnly()) { IsOnDemand = frame.IsOnDemand };
    }

    internal static void ReadInvocationBoundary(CrystalRecordReader records) =>
        Require(records.ReadRecord(0x0105, Schema).Remaining == 0 && records.ReadRecord(0x00a4, Schema).Remaining == 0,
            "Subreport link and object boundaries");

    internal static ReportBandKind ReadBandKind(ushort band) => band switch {
        0x008d => ReportBandKind.ReportHeader,
        0x008f => ReportBandKind.ReportFooter,
        0x0091 => ReportBandKind.PageHeader,
        0x0093 => ReportBandKind.PageFooter,
        0x0095 => ReportBandKind.Detail,
        0x0097 => ReportBandKind.GroupHeader,
        0x0099 => ReportBandKind.GroupFooter,
        _ => throw Unsupported("Subreport section kind")
    };

    private string ReadChildName(CrystalRecordReader records, bool allowLegacyUnlinked = false) {
        var header = records.ReadRecord(0x0064, Schema);
        int major = header.ReadUInt16();
        bool knownHeader = major switch {
            12 or 14 => header.Consume([0, 0, 0, 0, 0]),
            10 when allowLegacyUnlinked => header.Consume([0, 2, 0, 0, 0]),
            _ => false
        };
        Require(knownHeader, "Subreport header");
        string name = ReadName(header);
        Require(name.Length != 0, "Subreport name");
        return name;
    }

    private Child ReadChild(byte[] definition, ReportBandKind parentBand, CancellationToken token, bool fieldSelection) {
        var records = new CrystalRecordReader(definition);
        string name = ReadChildName(records);
        var parameters = new Dictionary<int, NamedValue>();
        var parameterNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var boundParameters = new List<ReportParameter>();
        var retainedAliases = new Dictionary<int, string>();
        var fields = new List<CrystalDatabaseField>();
        var fieldNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while (records.Remaining != 0) {
            var record = ReadChildRecord(records, token, out ushort tag, out ushort? schema);
            if (_compileData && tag == 0x0073) {
                Require(schema == Schema, "Child field schema");
                var field = ReadNamedValue(record.ReadRecord(0x0072, Schema));
                Require(field.Name.Length != 0 && fieldNames.Add(field.Name), "Empty or duplicate child field");
                fields.Add(new CrystalDatabaseField(field.Name, field.Type));
            }
            if (tag != 0x007a || schema != 0x0701) continue;
            NamedValue parameter;
            int identifier;
            if (_compileData) {
                var bound = ReadBoundParameter(record, parentBand, fieldSelection);
                identifier = bound.Identifier;
                parameter = new NamedValue(bound.Parameter.Name, NativeType(bound.Parameter));
                boundParameters.Add(bound.Parameter);
                if (bound.RetainedAlias is { } alias) retainedAliases[identifier] = alias;
            } else {
                parameter = ReadNamedValue(record);
                identifier = record.ReadUInt16();
            }
            Require(parameter.Name.Length != 0 && parameterNames.Add(parameter.Name) && !parameters.ContainsKey(identifier),
                "Empty or duplicate child parameter identity");
            parameters.Add(identifier, parameter);
        }
        Require(!_compileData || fields.Count > 0, "Missing child dataset");
        return new Child(name, parameters, fields, boundParameters, retainedAliases);
    }

    private static CrystalRecordReader ReadChildRecord(CrystalRecordReader records, CancellationToken token, out ushort tag, out ushort? schema) {
        token.ThrowIfCancellationRequested();
        var record = records.ReadRecord(out tag, out schema);
        Require(tag is not (0x00a3 or 0x00a4 or >= 0x0103 and <= 0x0106), "Nested subreport object or link");
        return record;
    }

    private (int Identifier, ReportParameter Parameter, string? RetainedAlias) ReadBoundParameter(CrystalRecordReader record,
        ReportBandKind? childBand = null, bool fieldSelection = false) {
        ClaimItem();
        return CrystalParameterReader.ReadDeclaration(record,
            childBand.HasValue ? Array.Empty<CrystalDatabaseField>() : _rootFieldDeclarations, _limits,
            ref _remainingCharacters, ref _remainingItems, allowLinkedProfile: true, childBand: childBand, isChild: childBand.HasValue,
            lookupByDeclaration: true, fieldSelection: fieldSelection);
    }

    private static CrystalSavedFieldType NativeType(ReportParameter parameter) =>
        parameter.ValueType == typeof(double) ? CrystalSavedFieldType.Number : CrystalSavedFieldType.String;

    private CrystalSubreportLink ReadLink(CrystalRecordReader link, IReadOnlyDictionary<int, NamedValue> parameters, int destination) {
        string source = ReadName(link);
        var kind = (CrystalLinkSourceKind)link.ReadNarrow();
        int ordinal = link.ReadUInt16();
        int? selectionField = null;
        if (link.Remaining == 5 && kind == CrystalLinkSourceKind.Field && link.Consume([0, 0, 0])) {
            selectionField = link.ReadUInt16();
            Require(selectionField != 0xffff, "Subreport link selection index");
        } else {
            Require(link.ReadUInt16() == 1 && link.Remaining == 0, "Subreport link settings");
        }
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
        return new CrystalSubreportLink(kind, source, ordinal, parent.Name, parent.Type, destination, child.Name, child.Type) {
            SelectionField = selectionField
        };
    }

    private NamedValue ReadNamedValue(CrystalRecordReader declaration) => ReadNamedValue(declaration, out _);

    private NamedValue ReadNamedValue(CrystalRecordReader declaration, out CrystalRecordReader metadata) {
        ClaimItem();
        metadata = declaration.ReadRecord(0x0071, Schema);
        string name = ReadName(metadata);
        return new NamedValue(name, (CrystalSavedFieldType)metadata.ReadNarrow());
    }

    private string ReadName(CrystalRecordReader record) => record.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters);

    private void ClaimItem() {
        if (_remainingItems == 0) {
            throw OfficeInspectionLimit.Exceeded("crystal-subreport-links", nameof(LegacyImportLimits.MaxItems), _limits.MaxItems);
        }
        _remainingItems--;
    }

    private static void Require(bool accepted, string option) {
        if (!accepted) throw Unsupported(option);
    }

    private static ReportException Unsupported(string option) =>
        new("CRYSTAL_SUBREPORT_UNSUPPORTED", "Contents", option + " is outside the supported subreport link profile.");

    private sealed record NamedValue(string Name, CrystalSavedFieldType Type);
    private sealed record SubreportFrame(string ObjectName, int Subdocument, int LinkCount, bool IsOnDemand,
        CrystalRecordReader Format, CrystalRecordReader Border, bool KnownSettings);
    private sealed record Child(string Name, IReadOnlyDictionary<int, NamedValue> Parameters,
        IReadOnlyList<CrystalDatabaseField> Fields, IReadOnlyList<ReportParameter> BoundParameters,
        IReadOnlyDictionary<int, string> RetainedAliases);
}
