using System.Data;
using System.Globalization;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>One allowance for the tree, including declarations, their references and diagnostic locations.</summary>
internal sealed class CrystalDefinitionBudget(LegacyImportLimits limits, bool checkReadiness = false) {
    // When search also compiles the report, reuse only the resources checked in
    // this file and scope. No compound reader or stream is stored in this cache.
    private readonly Dictionary<string, CrystalPrintResources.Cache>? _resources = checkReadiness ? new() : null;

    internal CrystalPrintResources.Cache? Resources(string prefix) {
        if (_resources is null) return null;
        if (!_resources.TryGetValue(prefix, out var cache)) _resources.Add(prefix, cache = new());
        return cache;
    }

    internal bool? SavedAllocationValid { get; set; }
    internal Dictionary<string, CrystalSavedDirectory>? SavedDirectories { get; } =
        checkReadiness ? new(StringComparer.OrdinalIgnoreCase) : null;

    internal LegacyImportLimits Limits { get; } = limits;
    internal CrystalPrintResources.PixelBudget Pixels { get; } = new(limits.MaxImagePixels);
    internal int Items = limits.MaxItems;
    internal int Characters = limits.MaxTextCharacters;

    internal void Claim() {
        if (Items == 0) throw OfficeInspectionLimit.Exceeded("crystal-report-definition", nameof(Limits.MaxItems), Limits.MaxItems);
        Items--;
    }

    internal void Charge(string text) {
        if (text.Length > Characters)
            throw OfficeInspectionLimit.Exceeded("crystal-report-definition", nameof(Limits.MaxTextCharacters), Limits.MaxTextCharacters);
        Characters -= text.Length;
    }

    internal LegacyImportLimits Remaining() {
        var remaining = Limits.Clone();
        remaining.MaxItems = Items;
        remaining.MaxTextCharacters = Characters;
        return remaining;
    }

    internal string Text(CrystalRecordReader record, bool literal = false) =>
        record.ReadName(Limits.MaxTextCharacters, ref Characters, utf8Text: literal);
}

/// <summary>Reads declarations from the validated record boundaries. An unknown record cannot displace its successor.</summary>
internal sealed partial class CrystalDefinitionReader(CrystalDefinitionBudget budget, CancellationToken token, string prefix) {
    private const ushort Schema = 0x0700;
    private readonly List<CrystalDatabaseField> _fields = [];
    private readonly List<CrystalFormula> _formulas = [];
    private readonly List<ReportParameter> _parameters = [];
    private readonly List<CrystalOrder> _groups = [];
    private readonly List<CrystalOrder> _sorts = [];
    private readonly List<CrystalTotal> _summaries = [];
    private readonly List<CrystalTotal> _running = [];
    private readonly List<CrystalSubreport> _children = [];
    private readonly List<OfficeDiagnostic> _findings = [];
    private readonly List<(int Offset, CrystalRecordReader Record)> _prompts = [];
    private readonly CrystalPageSetup _page = new();
    private string? _name;
    private int _major;
    private bool _missingField;
    private readonly List<CrystalVariable> _variables = [];
    private readonly List<(string Name, string Expression)> _expressions = [];
    private readonly List<(int Expression, string Name, int? FieldIndex)> _sqlOperands = [];
    private int? _variableCount;
    private int _variableOffset;
    private (int Offset, CrystalRecordReader Record)? _promptDirectory;
    private bool _saveDataRead;
    private string? _querySession;

    internal IReadOnlyList<CrystalDatabaseField>? Declarations => _missingField ? null : _fields;

    internal bool HasSubreports { get; private set; }

    internal void Read(byte[] data, CrystalSubreportInvocation? placement = null) {
        var records = new CrystalRecordReader(data);
        while (records.Remaining > 0) {
            token.ThrowIfCancellationRequested();
            int offset = records.Position;
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            try {
                if (schema == Schema || (schema == 0x0701 && tag is 0x0029 or 0x0043 or 0x0044 or 0x0061 or 0x0062 or 0x007a)) {
                    ReadDeclaration(record, tag, schema.Value, offset, records);
                } else {
                    if (tag is CrystalChartRecords.OpeningTag or CrystalChartRecords.MapOpening)
                        CrystalChartRecords.Skip(records, token, map: tag == CrystalChartRecords.MapOpening, closingSchema: schema);
                    else if (tag == CrystalCrossTabRecords.OpeningTag)
                        CrystalCrossTabRecords.ReadBody(records, token, closingSchema: schema);
                    if (tag == 0x0073) _missingField = true;
                    Unknown(offset);
                }
            } catch (Exception error) when (error is NotSupportedException or ReportException) {
                if (tag == 0x0073) _missingField = true;
                Unknown(offset);
            }
        }
        FinishPageSetup();
        FinishLayout();
        FinishStructure();
        CheckConditionReferences();
        if (_variableCount is not null) Unknown(_variableOffset);
        if (_declaredSpecialFields is not null) Unknown(_directoryOffset);
        bool calendarWeek = BindGroupNames();
        AttachMeasures();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var links = placement is { Links.Count: > 0 } ? placement.Links.ToDictionary(link => link.ParameterIdentifier) : null;
        foreach (var (offset, record) in _prompts) {
            token.ThrowIfCancellationRequested();
            try {
                // Parameters without a link in this placement keep their ordinary declaration.
                var profile = links is not null && links.ContainsKey(CrystalParameterReader.ReadIdentifier(record.Fork())) ? links : null;
                var parameter = placement is null
                    ? CrystalParameterReader.ReadInventoryParameter(record, _missingField ? [] : _fields,
                        budget.Limits, ref budget.Characters, ref budget.Items, _major, names)
                    : CrystalParameterReader.Read(record, _missingField ? [] : _fields, budget.Limits, ref budget.Characters,
                        ref budget.Items, profile, placement.Site.Band, isChild: true, isVersionFourteen: _major == 14).Parameter;
                _parameters.Add(parameter);
            } catch (Exception error) when (error is NotSupportedException or ReportException) {
                Note("CRYSTAL_PARAMETER_UNSUPPORTED", At(offset), "A parameter declaration could not be fully read.");
            }
        }
        ReadFieldStyles(calendarWeek);
    }

    private void ReadDeclaration(CrystalRecordReader record, ushort tag, ushort schema, int offset, CrystalRecordReader records) {
        if (_detail != DetailPart.None && ReadDirectDetail(tag, record, offset)) return;
        switch (tag) {
            case 0x0064 when offset == 0 && record.Remaining >= 5:
                int major = record.ReadUInt16();
                int minor = record.ReadUInt16();
                if (record.ReadNarrow() == 0 && (minor == 0 || major == 10 && minor == 2)) _major = major;
                if (record.Remaining >= 2) {
                    if (record.ReadUInt16() != 0) Unknown(offset);
                    if (record.Remaining >= 5) _name = budget.Text(record, literal: true);
                }
                if (record.Remaining != 0 || _major is not (10 or 11 or 12 or 14)) Unknown(offset);
                break;
            case 0x0160:
                if (_saveDataRead || record.Remaining < 9) throw new NotSupportedException();
                bool compact = _major == 11 && record.Remaining == 39;
                var profile = CrystalReportProgram.TabularOnlyOptions(record, compact, _major == 12, _major == 14);
                if (profile is not null ? record.Matches(profile) : CrystalReportProgram.ReadReportOptions(record, _major == 10, compact))
                    _saveDataRead = true;
                else Unknown(offset);
                break;
            case 0x016d:
                if (_promptDirectory.HasValue) Unknown(offset);
                else _promptDirectory = (offset, record);
                break;
            case 0x0116:
                if (_variableCount is not null || record.Remaining != 2) throw new NotSupportedException();
                _variableCount = record.ReadUInt16();
                _variableOffset = offset;
                break;
            case 0x0118 when _variableCount is > 0:
                budget.Claim();
                _variableCount--;
                string name = budget.Text(record);
                var type = record.ReadNarrow() switch { 1 => CrystalFieldType.Number, 7 => CrystalFieldType.String, _ => throw new NotSupportedException() };
                bool shared = record.ReadNarrow() switch { 0 => true, 1 => false, _ => throw new NotSupportedException() };
                _variables.Add(new CrystalVariable(name, type, shared));
                if (record.Remaining != 0) Unknown(offset);
                break;
            case 0x0117 when _variableCount.HasValue:
                if (record.Remaining != 0 || _variableCount != 0) Unknown(offset);
                _variableCount = null;
                break;
            case CrystalSqlExpressionDeclaration.Tag:
                budget.Claim();
                var expression = CrystalSqlExpressionDeclaration.ReadHeader(record, budget.Limits.MaxTextCharacters,
                    ref budget.Characters);
                // Keep inert SQL even when binding a dialect, qualified operand or dependency is impossible.
                _expressions.Add((expression.Name, expression.Source));
                var sql = CrystalSqlExpressionDeclaration.ReadBody(record, expression.Metadata, expression.Name, expression.Source,
                    budget.Limits.MaxTextCharacters, ref budget.Characters, Declarations, declarationNames: true);
                if (sql.ProjectedCurrency is { } projection) {
                    budget.Claim();
                    _sqlOperands.Add((_expressions.Count - 1, projection, null));
                }
                if (sql.DayDifference is { } dates) {
                    budget.Claim();
                    budget.Claim();
                    _sqlOperands.Add((_expressions.Count - 1, dates.Left.Name, dates.Left.Index));
                    _sqlOperands.Add((_expressions.Count - 1, dates.Right.Name, dates.Right.Index));
                }
                break;
            case 0x0073:
                budget.Claim();
                var field = CrystalDatabaseField.ReadDeclaration(record, budget.Limits, ref budget.Characters, out bool complete);
                _fields.Add(field);
                if (!complete || !Enum.IsDefined(typeof(CrystalSavedFieldType), field.Type)) Unknown(offset);
                break;
            case 0x0079:
                int labelIndex = _labelCount++;
                var label = CrystalReportProgram.ReadGroupNameMetadata(record, _major == 14);
                budget.Claim();
                _labels.Add(labelIndex, (offset, label.Scope, label.Level, label.Length, label.Deferred));
                break;
            case 0x0077:
                int formulaIndex = _formulaCount++;
                if (CrystalReportProgram.ReadSourceFormula(record, budget.Limits, ref budget.Characters, ref budget.Items,
                    out bool sourceComplete) is { } formula) {
                    formula.Slot = formulaIndex;
                    _formulas.Add(formula);
                    if (formula.Kind == 0)
                        _fieldFormulas.Add(formulaIndex, formula);
                    if (formula.Kind == 5) _orderFormulas.Add(formulaIndex, formula);
                    if (formula.Kind == 6) _propertyFormulas.Add(formulaIndex, formula);
                    if (formula.Syntax == CrystalFormulaSyntax.Unknown || formula.Purpose == CrystalFormulaPurpose.Unknown) sourceComplete = false;
                }
                if (!sourceComplete) Unknown(offset);
                break;
            case 0x007a when schema == 0x0701:
                budget.Claim();
                _prompts.Add((offset, record));
                break;
            case 0x00e5:
            case 0x0029 when schema == 0x0701:
                bool group = tag == 0x00e5;
                ReadOrder(record, group, offset, group ? _groups : _sorts);
                break;
            case 0x00e6 when record.Remaining == 0:
                break;
            case 0x007f:
            case 0x0080:
                budget.Claim();
                int ordinal = tag == 0x007f ? _summaryCount++ : -1;
                var total = CrystalReportProgram.ReadSourceTotal(record, tag == 0x0080, budget.Limits, ref budget.Characters, _major,
                    out var matrix, out bool understood);
                if (ordinal >= 0) _totalTypes.Add(ordinal, total);
                if (!understood) Unknown(offset);
                else if (total.Change is { } trigger) _fieldBindings.Add((offset, trigger));
                if (matrix is int id) {
                    _matrixTotals.Add((id, offset, total, ordinal));
                    if (total.Binding.Pool == 0) _fieldBindings.Add((offset, (total.Field, 0, total.Binding.Index)));
                } else (tag == 0x0080 ? _running : _summaries).Add(total);
                break;
            case 0x0003:
            case 0x0005:
                ReadPrinter(record, records, tag == 0x0003, offset);
                break;
            case 0x006c:
                ReadColumns(record, offset);
                break;
            case 0x0066:
                ReadPageSetup(record, offset);
                break;
            case 0x018e:
                if (_page.WidthTwips.HasValue) Unknown(offset);
                int width = record.ReadInt32();
                int height = record.ReadInt32();
                if (width > 0 && height > 0) {
                    _page.WidthTwips = width;
                    _page.HeightTwips = height;
                } else Unknown(offset);
                if (record.Remaining > 0) {
                    for (int i = 0; i < 4; i++) {
                        if (Reference(record) != (string.Empty, 0, 0xffff)) throw new NotSupportedException();
                    }
                    if (record.Remaining != 0 && record.ReadUInt16() != 1 || record.Remaining is not (0 or 2 or 4)) throw new NotSupportedException();
                    if (record.Remaining != 0) _paperExtension = (offset, record.Remaining);
                    if (!record.Matches(new byte[record.Remaining])) Unknown(offset);
                }
                break;
            default:
                if (!ReadMetadata(record, tag, schema, offset) && !ReadStructure(record, tag, offset) && !ReadLayout(record, tag, offset, records)) Unknown(offset);
                break;
        }
    }

    private (string Name, int Pool, int Index) Reference(CrystalRecordReader record) =>
        record.ReadReference(budget.Limits.MaxTextCharacters, ref budget.Characters);

    private void ReadOrder(CrystalRecordReader record, bool group, int offset, List<CrystalOrder> keys) {
        var reference = Reference(record);
        int interval = group ? record.ReadNarrow() : 0;
        int direction = record.ReadNarrow();
        var key = new CrystalOrder(reference.Name, direction is 0 or 1 ? direction == 1 : null,
            interval switch { 1 => CrystalGroupInterval.Week, 4 => CrystalGroupInterval.Month, 5 => CrystalGroupInterval.Quarter, 7 => CrystalGroupInterval.Year, _ => null }) {
            Binding = (reference.Pool, reference.Index)
        };
        budget.Claim();
        keys.Add(key);
        if (!key.Descending.HasValue || (interval != 0 && key.Interval is null)
            || reference.Pool is not (0 or 1) && (group || reference.Pool != 2)
            || reference.Name.Length == 0 || reference.Index == 0xffff) Unknown(offset);
        if (!group || record.Remaining == 0) {
            if (reference.Pool == 0) _fieldBindings.Add((offset, reference));
            if (record.Remaining != 0) Unknown(offset);
            return;
        }

        if (record.ReadNarrow() != 0) throw new NotSupportedException();
        budget.Text(record);
        int top = record.ReadUInt16();
        int mode = record.ReadUInt16();
        if (mode == 1 && top > 0) key.TopCount = top;
        if (mode != 1 && (mode != 0 || top != 0)) Unknown(offset);
        budget.Text(record);
        var label = Reference(record);
        var order = Reference(record);
        // Labels, sort formulas and parent columns may be declared later in the stream.
        // Defer resolution without changing their serialized slot numbers.
        key.Name = label.Name;
        key.OrderFormula = order.Name;
        if (label.Pool != 4 || order.Pool != 1) Unknown(offset);
        _groupBindings.Add(new GroupBinding(key, offset, reference, label.Index, order.Index, top, record,
            null, ReferenceEquals(keys, _groups) ? keys.Count - 1 : null,
            StandardOrder: direction == 0 && mode == 1 && top == 0 && label.Pool == 4 && label.Index == keys.Count - 1
                && order.Pool == 1 && record.Remaining != 71));
    }

    internal void AddChild(CrystalSubreportInvocation invocation, CrystalReportDefinition? definition) {
        var child = new CrystalSubreport(invocation, definition);
        var (offset, length) = invocation.RecordSpan;
        if (_embedded.TryGetValue(offset, out var item) && length == item.Length
            && item.Id == invocation.Subdocument && item.Name == child.ObjectName
            && item.Count == child.Links.Count && item.OnDemand == child.OnDemand)
            _embedded.Remove(offset);
        budget.Claim();
        budget.Charge(child.Name);
        budget.Charge(child.ObjectName);
        foreach (var link in child.Links) {
            budget.Claim();
            budget.Charge(link.Source);
            budget.Charge(link.Parameter);
        }
        _children.Add(child);
    }

    internal void IncludeFindings(IEnumerable<OfficeDiagnostic> findings) => _findings.AddRange(findings);

    internal static string At(int offset) => "Contents@" + offset.ToString(CultureInfo.InvariantCulture);

    private void Unknown(int offset) {
        if (_fieldStyle is { } style && (offset == style.Offset || offset == style.Current)) style.Reported = true;
        Note("CRYSTAL_DEFINITION_PARTIAL", At(offset), "Some content at this definition offset was not interpreted.");
    }

    internal void Note(string code, string location, string message) {
        budget.Claim();
        _findings.Add(new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Warning, message, prefix + location,
            "Crystal", OfficeConversionLossKind.Unassessed));
    }

    internal CrystalReportDefinition Finish() {
        foreach (var offset in _embedded.Keys) Unknown(offset);
        return Definition();
    }

    // Search has already recorded a limit blocker. Publish only bounded names
    // and findings here, without allocating diagnostics for unfinished placements.
    internal CrystalReportDefinition PartialForSearch() => Definition();

    private CrystalReportDefinition Definition() => new() {
        Name = _name,
        Properties = _properties,
        Findings = new ReportReadOnlyList<OfficeDiagnostic>(_findings),
        Fields = new ReportReadOnlyList<CrystalField>(_fields.Select(field =>
            new CrystalField(field.Name, FieldType(field.Type)) {
                IsSingleCharacter = field.IsSingleCharacter
            })),
        Formulas = new ReportReadOnlyList<CrystalFormula>(_formulas),
        Variables = new ReportReadOnlyList<CrystalVariable>(_variables),
        SqlExpressions = new ReportReadOnlyList<(string, string)>(_expressions),
        SqlOperands = new ReportReadOnlyList<(int, string, int?)>(_sqlOperands),
        DeclaredSavedRows = Directory.Index?.RecordCount ?? (Directory is { Present: true, Diagnostic: null } ? 0 : null),
        SavedFields = _savedFields,
        Parameters = new ReportReadOnlyList<ReportParameter>(_parameters),
        Groups = new ReportReadOnlyList<CrystalOrder>(_groups),
        Sorts = new ReportReadOnlyList<CrystalOrder>(_sorts),
        Summaries = new ReportReadOnlyList<CrystalTotal>(_summaries),
        RunningTotals = new ReportReadOnlyList<CrystalTotal>(_running),
        Subreports = new ReportReadOnlyList<CrystalSubreport>(_children),
        PageSetup = _page,
        Sections = new ReportReadOnlyList<CrystalSection>(_sections),
        UnplacedObjects = new ReportReadOnlyList<CrystalReportObject>(_unplaced),
        QuerySession = _querySession
    };

    private static CrystalFieldType FieldType(CrystalSavedFieldType type) => type switch {
        CrystalSavedFieldType.Int16 => CrystalFieldType.Int16,
        CrystalSavedFieldType.Int32 => CrystalFieldType.Int32,
        CrystalSavedFieldType.Number => CrystalFieldType.Number,
        CrystalSavedFieldType.Currency => CrystalFieldType.Currency,
        CrystalSavedFieldType.Boolean => CrystalFieldType.Boolean,
        CrystalSavedFieldType.Date => CrystalFieldType.Date,
        CrystalSavedFieldType.Time => CrystalFieldType.Time,
        CrystalSavedFieldType.DateTime => CrystalFieldType.DateTime,
        CrystalSavedFieldType.String => CrystalFieldType.String,
        CrystalSavedFieldType.Memo => CrystalFieldType.Memo,
        CrystalSavedFieldType.Picture => CrystalFieldType.Picture,
        _ => CrystalFieldType.Unknown
    };
}
