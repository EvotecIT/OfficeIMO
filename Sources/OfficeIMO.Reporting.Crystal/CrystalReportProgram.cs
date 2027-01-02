using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Compiles the data-affecting classic report records separately from printed layout.</summary>
internal sealed partial class CrystalReportProgram {
    private const ushort Schema = 0x0700;
    internal const int MaximumFormulaReferences = 64;
    private static readonly StringComparer GroupComparer =
        StringComparer.Create(CultureInfo.GetCultureInfo("en-US"), ignoreCase: false);
    private readonly IReadOnlyList<CrystalDatabaseField> _fields;
    private HashSet<string>? _sqlCurrencyFields;
    private readonly Dictionary<int, CrystalStaticExpression> _sqlDayDifferences = new();
    private readonly long? _promptStreamLength;
    private readonly LegacyImportLimits _limits;
    private readonly IReadOnlyDictionary<int, CrystalSubreportLink>? _parameterLinks;
    private readonly ReportBandKind? _childBand;
    private readonly bool _isChild;
    private readonly List<ReportRecordSummary> _sums = new();
    private readonly List<ReportRecordSort> _sorts = new();
    private readonly HashSet<string> _sortFields = new(StringComparer.Ordinal);
    private readonly List<(ReportRecordSummary Summary, int InputOrdinal)> _calculatedSummaries = new();
    private readonly List<RunningSumSource> _runningSumSources = new();
    private readonly HashSet<string> _runningSumNames = new(StringComparer.OrdinalIgnoreCase);
    private (string Field, int Ordinal)? _orderGuard;
    private (string Name, int Pool, int Index)? _numericGroupSource;
    private (string Name, int Pool, int Index)? _numericGroupOrderSource;
    private int _groupOrderOrdinal;
    private int _topGroupCount;
    private (string Name, int Index)? _groupSort;
    private readonly List<ReportParameter> _parameters = new();
    private readonly List<CrystalParameterBinding> _parameterBindings = new();
    private readonly HashSet<string> _parameterNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<int, CrystalComputedField> _computedFields = new();
    private readonly HashSet<string> _computedNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<int> _formulaSlots = new();
    private readonly Dictionary<int, CrystalPrintCondition> _printConditions = new();
    private int _formulaOrdinal;
    private ReportRecordGroup? _group;
    private Func<DataRow, ReportScope, CancellationToken, bool>? _include;
    private ReportRecordSelection? _selection;
    private bool _recordSelectionUsesParameters;
    private bool _modernIntegerSelection;
    private int _remainingCharacters;
    private int _remainingParameterItems;

    private CrystalReportProgram(IReadOnlyList<CrystalDatabaseField> fields, long? promptStreamLength, LegacyImportLimits limits,
        CrystalSubreportInvocation? invocation) {
        _fields = fields;
        _promptStreamLength = promptStreamLength;
        _limits = limits;
        _isChild = invocation is not null;
        if (invocation is { Links.Count: > 0 }) {
            _parameterLinks = invocation.Links.ToDictionary(link => link.ParameterIdentifier);
            _childBand = invocation.Site.Band;
        }
        _remainingCharacters = limits.MaxTextCharacters;
        _remainingParameterItems = limits.MaxItems;
    }

    internal static CrystalCompiledDefinition Read(byte[] definition,
        IReadOnlyList<CrystalDatabaseField> fields, long? promptStreamLength, LegacyImportLimits limits,
        CancellationToken cancellationToken, CrystalSubreportInvocation? invocation = null,
        Func<IReadOnlyList<CrystalSubreportInvocation>>? loadRootInvocations = null) {
        try {
            return new CrystalReportProgram(fields, promptStreamLength, limits, invocation).Compile(definition, cancellationToken, loadRootInvocations);
        } catch (NotSupportedException exception) {
            throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents", exception.Message, exception);
        }
    }

    private CrystalCompiledDefinition Compile(byte[] definition, CancellationToken token,
        Func<IReadOnlyList<CrystalSubreportInvocation>>? loadRootInvocations) {
        // Raw snapshots follow storage order. Every executable binding below indexes
        // the field list by the declaration ordinal from Contents.
        for (int i = 0; i < _fields.Count; i++) {
            token.ThrowIfCancellationRequested();
            Require(_fields[i] is not CrystalSavedIndexCatalog.Field saved || saved.DeclarationIndex == i,
                "Nonsequential saved field bindings");
        }
        var records = new CrystalRecordReader(definition);
        bool reportOptions = false;
        byte[]? savedOptions = null;
        bool tabularOnlyOptions = false;
        bool thumbnail = false;
        bool monthOptions = false;
        bool xiSelectionOptions = false;
        bool isVersionTwelve = false;
        int compactXiOptionsEnd = -1;
        bool promptOptions = false;
        bool isLegacyTen = false;
        bool isVersionEleven = false;
        bool isVersionFourteen = false;
        bool printerSettings = false;
        bool groupName = false;
        int summaryOrdinal = 0;
        int sqlOrdinal = 0;
        Dictionary<int, CrystalSubreportInvocation>? rootInvocations = null;
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            int recordOffset = definition.Length - records.Remaining;
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            Require(schema == Schema || (schema == 0x0701 && tag is 0x0029 or 0x0043 or 0x0044 or 0x0061 or 0x0062 or 0x007a),
                $"Definition schema for record {tag:x4}");
            switch (tag) {
                case 0x0064 when recordOffset == 0 && record.Remaining >= 5:
                    int major = record.ReadUInt16();
                    int minor = record.ReadUInt16();
                    bool ordinaryRelease = record.Consume([0]);
                    isLegacyTen = ordinaryRelease && (major, minor) == (10, 2);
                    isVersionEleven = ordinaryRelease && (major, minor) == (11, 0);
                    isVersionTwelve = ordinaryRelease && (major, minor) == (12, 0);
                    isVersionFourteen = ordinaryRelease && (major, minor) == (14, 0);
                    break;
                case 0x0029 when schema == 0x0701:
                    ReadSort(record);
                    break;
                case 0x0003:
                case 0x0005:
                    Require(!printerSettings, "Duplicate printer settings");
                    CrystalPrinterSettings.Read(record, records, Require, value => ReadString(value), namedPrinter: tag == 0x0003);
                    printerSettings = true;
                    break;
                case 0x00e5:
                    if (_group is null) _group = ReadGroup(record, records, token, isVersionFourteen, isVersionEleven);
                    else ReadNestedGroup(record, isVersionEleven, isVersionFourteen);
                    break;
                case 0x00b1 when isVersionFourteen && !_isChild:
                    record.ReadRecord(0x00ae, Schema);
                    var picture = record.ReadPictureBinding(_limits.MaxTextCharacters, ref _remainingCharacters, allowThumbnail: true);
                    thumbnail = picture.Thumbnail;
                    Require(Resolve((picture.Name, 0, picture.Index)).IsApplicationPicture, "Application picture reference");
                    break;
                case 0x00b2 when isVersionFourteen && !_isChild:
                    Require(record.Remaining == 0, "Application picture end");
                    break;
                case 0x0077:
                    ReadFormula(record, _formulaOrdinal++, isLegacyTen, isVersionEleven, isVersionFourteen);
                    break;
                case 0x007f:
                    ReadSummary(record, summaryOrdinal++, isVersionEleven, isVersionFourteen);
                    break;
                case 0x0080:
                    ReadRunningSum(record, isVersionFourteen);
                    break;
                case CrystalSqlExpressionDeclaration.Tag:
                    ReadSqlExpressionDeclaration(record, sqlOrdinal++, isVersionFourteen);
                    break;
                case 0x0079:
                    ReadGroupName(record, ref groupName, isVersionFourteen, isVersionEleven);
                    break;
                case CrystalCrossTabRecords.OpeningTag:
                    ReadCrossTabAxes(record, records, token, isVersionEleven, isVersionFourteen);
                    break;
                case 0x00b6 when isVersionEleven && !_isChild:
                    ReadMapGrid(record, records);
                    break;
                case CrystalChartRecords.OpeningTag:
                    ReadProgramChart(record, records, isVersionTwelve, isVersionFourteen);
                    break;
                case 0x018b:
                    Require(record.ReadInt32() == 0 && record.Remaining == 0, "Interactive sort override");
                    break;
                case 0x0160: // ReportOptions
                    bool compactXiOptions = isVersionEleven && record.Remaining == 39;
                    if (reportOptions) {
                        // Version 12 can repeat a print layout after the saved-data selection.
                        // Validate both copies of the options and the second empty slot.
                        // The data model is shared. Choosing a print layout remains unsupported.
                        Require(savedOptions is not null && record.Matches(savedOptions) && _formulaSlots.Contains(23)
                            && records.Remaining != 0, "Duplicate report options");
                        ReadRepeatedEmptySelection(records.ReadRecord(0x0077, Schema));
                        _formulaOrdinal++;
                        savedOptions = null;
                        tabularOnlyOptions = true;
                        break;
                    }
                    if (!_isChild && isVersionTwelve && record.Remaining == 43 && record.PeekByte(4) == 0 && record.PeekByte(6) == 1) {
                        savedOptions = record.ReadBytes(43);
                        record = new CrystalRecordReader(savedOptions);
                    }
                    var tabularProfile = _isChild ? null : TabularOnlyOptions(record, compactXiOptions, isVersionTwelve, isVersionFourteen);
                    tabularOnlyOptions = tabularProfile is not null;
                    monthOptions = isVersionFourteen && tabularProfile is not null && tabularProfile[6] == 0;
                    xiSelectionOptions = compactXiOptions && tabularProfile is not null && tabularProfile[2] == 1;
                    Require(tabularProfile is not null ? record.Matches(tabularProfile) : ReadReportOptions(record, isLegacyTen, compactXiOptions),
                        "Unqualified report options");
                    reportOptions = true;
                    if (compactXiOptions) compactXiOptionsEnd = records.Position;
                    break;
                case 0x0170:
                    // The observed XI pair carries no active options and belongs to the preceding compact record.
                    Require(recordOffset == compactXiOptionsEnd && record.Matches(new byte[18]) && records.Remaining > 0,
                        "Unqualified legacy report metadata");
                    var end = records.ReadRecord(out ushort endTag, out ushort? endSchema);
                    Require(endTag == 0x0171 && endSchema == Schema && end.Remaining == 0, "Unqualified legacy report metadata");
                    break;
                case 0x016d:
                    Require(!promptOptions, "Duplicate prompt metadata");
                    CrystalParameterReader.ReadPromptDirectory(record, _promptStreamLength, isVersionEleven,
                        allowSharedText: isVersionFourteen && !_isChild);
                    promptOptions = true;
                    break;
                case 0x007a when schema == 0x0701:
                    var (parameter, binding) = CrystalParameterReader.Read(record, _fields, _limits,
                        ref _remainingCharacters, ref _remainingParameterItems, _parameterLinks, _childBand, _isChild, isVersionFourteen);
                    Require(_parameterNames.Add(parameter.Name), "Duplicate report parameter");
                    _parameters.Add(parameter);
                    _parameterBindings.Add(binding);
                    break;
                case 0x0116 when HasReportVariables:
                    ReadVariableDirectory(record, records, token);
                    break;
                case 0x00a3 when loadRootInvocations is not null:
                    rootInvocations ??= loadRootInvocations().ToDictionary(item => item.RecordSpan.Offset);
                    if (!rootInvocations.TryGetValue(recordOffset, out var linked)) throw Unsupported("Unvalidated subreport object");
                    foreach (var link in linked.Links) {
                        if (link.SourceKind == CrystalLinkSourceKind.Field) {
                            Require(Resolve((link.SourceReference, 0, link.SourceOrdinal)).Type == link.SourceType,
                                "Linked parent field type");
                        }
                    }
                    int openingLength = definition.Length - records.Remaining - recordOffset;
                    int bodyLength = linked.RecordSpan.Length - openingLength;
                    Require(bodyLength > 0 && bodyLength <= records.Remaining, "Unvalidated subreport object boundary");
                    records.Skip(bodyLength);
                    break;
                // Definition framing, inert database descriptors and saved-data and authoring metadata.
                case 0x0001: case 0x0002: case 0x0043: case 0x0044: case 0x0061: case 0x0062:
                case 0x0064: case 0x0065: case 0x006f: case 0x0070: case 0x0073: case 0x0078:
                case 0x0114: case 0x0115: case 0x0116: case 0x0117: case 0x0142: case 0x015f:
                case 0x016a: case 0x016b: case 0x0178: case 0x0179: case 0x017a: case 0x017b:
                case 0x017c: case 0x0189: case 0x018a: case 0x018c: case 0x018f:
                // Printable objects, bands and formatting do not add records to the tabular export.
                case 0x0008: case 0x0009: case 0x0066: case 0x0067: case 0x006c:
                case >= 0x0082 and <= 0x009d and not 0x008c: case 0x009f: case 0x00a0:
                case 0x00a5: case 0x00a6: case 0x00aa: case 0x00ab: case 0x00ac: case 0x00ad: case 0x00af: case 0x00b0:
                case 0x00bd: case 0x00be: case 0x00bf: case >= 0x00c0 and <= 0x00c5:
                case 0x00e6: case 0x00ea: case 0x00eb: case 0x00ed: case 0x00ef: case 0x00f1:
                case 0x00f3: case 0x00f5: case 0x00f7: case 0x00f9: case 0x00fb: case 0x00fd:
                case 0x00ff: case 0x0101: case 0x0102: case 0x0108: case 0x0109: case 0x010a: case 0x010b:
                case >= 0x010d and <= 0x0110: case 0x0112: case 0x0166: case 0x018e:
                    break;
                default:
                    throw Unsupported($"Definition record {tag:x4}");
            }
        }

        bool hasNoLegacyPrompts = isLegacyTen && _promptStreamLength is null && _parameters.Count == 0;
        Require(reportOptions && (promptOptions || hasNoLegacyPrompts) && _formulaSlots.Contains(1) && _formulaSlots.Contains(2)
            && (isLegacyTen || isVersionEleven || _formulaSlots.Contains(23)), "Missing report options or selection records");
        Require((_parameters.Count != 0) == (_promptStreamLength is > 0), "Unmatched report parameter declarations");
        Require(_parameterLinks is null || _parameters.Count == _parameterLinks.Count, "Unmatched subreport parameter links");
        Require(!HasReportVariables || _declaredVariables is not null, "Unmatched report variable directory");
        Require(!monthOptions || _monthGridLabels.Count != 0, "Unmatched monthly report options");
        tabularOnlyOptions |= _mapAxes.Count != 0 || _monthGridLabels.Count != 0;
        bool procedureGroups = _parameters.Any(input => input.Name.StartsWith("@", StringComparison.Ordinal));
        Require(procedureGroups == _hasProcedureMaximum, "Procedure group and running maximum declarations");
        if (procedureGroups) ValidateProcedureGroups(isVersionFourteen, rootInvocations is not null, tabularOnlyOptions);
        BindNestedGroups(isVersionEleven, rootInvocations is not null, tabularOnlyOptions, procedureGroups);
        Require(!_sums.Any(s => s.CurrencyAggregate) || _group?.NumericKey is not null, "XI currency aggregate group");
        bool textRegister = isVersionFourteen && tabularOnlyOptions && !monthOptions && IsSingleTextGroup(rootInvocations is not null);
        Require(groupName == (_group is not null) && (!_deferredReportGroupName || _group?.NamedCurrency is not null
            || _compactRootGroup || textRegister),
            "Unmatched group name metadata");
        Require(_group is null ? _orderGuard is null && !_sums.Any(sum => sum.InGroup)
                && !_calculatedSummaries.Any(item => item.Summary.InGroup)
            : _orderGuard == (_group.Field, _groupOrderOrdinal), "Conditional group order or unresolved summary scope");
        Require(_numericGroupSource == _numericGroupOrderSource, "Unmatched calculated group direction operand");
        BindNamedGroupOrder();
        BindTopGroups();
        var runningSums = BindDeclarativeFormulas(token, isVersionFourteen);
        if (isVersionFourteen && _groupSelection is { } distinct) BindDistinctSelection(distinct);
        else BindCurrencySelection(xiSelectionOptions);
        Require(!tabularOnlyOptions || (((_include is null && _selection is null) || (_compactSelectionGroup && _selection is ReportRecordSelection.TextSet))
            && _topGroupCount == 0
            && _readPassNumbers.Count == 0 && rootInvocations is null), "Unqualified record operations with tabular-only options");
        Require(thumbnail || (!_usesThumbnailVisibility && !_sums.Any(item => item.GroupLevel > 1
            && item.Operation is ReportSummaryOperation.Average or ReportSummaryOperation.Count)),
            "Thumbnail report conditions and summaries");
        if (thumbnail) {
            Require(tabularOnlyOptions && _group?.Child?.Child is { Child: null } && _group.ParentIdField is null
                && _fields.Count == 13 && _fields[11].IsApplicationPicture && _group.Child.IsCalendarWeek == false
                && _parameters.Count == 0 && _selection is null && _include is null && !_isChild && rootInvocations is null
                && _chartGrids.Count == 0 && _crossTabAxes.Count == 0 && _mapAxes.Count == 0, "Tabular picture groups");
        } else {
            Require(!_fields.Any(item => item.IsApplicationPicture) || _group?.ParentIdField is not null, "Application picture group");
        }
        if (_group?.ParentIdField is not null) {
            Require(!_isChild && rootInvocations is null && _group.Child is null && _sorts.Count == 0
                && _parameters.Count == 0 && _include is null && _readPassNumbers.Count == 0 && _runningSumSources.Count == 0
                && _calculatedSummaries.Count == 0 && _sums.All(item => !item.InGroup && item.Operation == ReportSummaryOperation.Count
                    && item.Field == _group.Field) && _chartGrids.Count == 0 && _crossTabAxes.Count == 0 && !tabularOnlyOptions,
                "Hierarchy record operations");
        }
        bool onDemandLink = rootInvocations?.Values.Any(item => item.IsOnDemand && item.Links.Count != 0) == true;
        if (onDemandLink) {
            Require(isVersionFourteen && rootInvocations!.Count == 1 && _sharedNumber is null && _modernIntegerSelection
                && _parameters.Count == 0 && _group is null && _selection is ReportRecordSelection.RowPredicate predicate
                && predicate.Field == rootInvocations.Values.Single().Links[0].SourceReference, "On-demand detail link scope");
        }
        Require(!_modernIntegerSelection || onDemandLink || _sharedNumber is not null, "Integer selection without a qualified link");
        ValidateSharedNumber(rootInvocations);
        ValidateVariableDirectory();
        BindPrintConditions(token);
        var fields = _fields.ToDictionary(field => field.Name, field => field.Name, StringComparer.Ordinal);
        var types = _fields.ToDictionary(field => field.Name, field => field.ClrType, StringComparer.Ordinal);
        var execution = new ReportRecordExecution(_include, _group, _sums, _selection, _sorts, _readPassNumbers);
        var crossTabs = BindCrossTabs();
        bool integerMatrix = isVersionFourteen && !monthOptions && _monthGridLabels.Count == 0 && _mapAxes.Count == 0
            && _group is null && crossTabs.Count == 1 && crossTabs[0].IsIntegerRowSum;
        return new CrystalCompiledDefinition(new ReportDataset(CrystalLayoutReader.DatasetName, fields, types, execution),
            _parameters, _parameterBindings, _computedFields, _recordSelectionUsesParameters, _printConditions, _sums, runningSums,
            crossTabs, _chartGrids) {
                SharedNumber = _sharedNumber, LinkedSumField = _linkedSumField,
                SqlDayDifferences = _sqlDayDifferences, HasProcedureGroups = procedureGroups,
                HasTabularOnlyOptions = tabularOnlyOptions && !textRegister && !integerMatrix,
                VariableCount = _declaredVariables?.Count ?? 0, IsVersionTen = isLegacyTen,
                IsVersionEleven = isVersionEleven, IsVersionTwelve = isVersionTwelve, IsVersionFourteen = isVersionFourteen
            };
    }

    private void ReadSort(CrystalRecordReader record) {
        var reference = ReadReference(record);
        int direction = record.ReadNarrow();
        if (reference.Pool == 2) {
            Require(direction == 1 && record.Remaining == 0 && _groupSort is null, "Group summary sort direction or duplicate key");
            _groupSort = (reference.Name, reference.Index);
            return;
        }

        var field = Resolve(reference);
        Require(field.Type is CrystalSavedFieldType.String or CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime or CrystalSavedFieldType.Number
            or CrystalSavedFieldType.Currency or CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32,
            "Unsupported record sort value type");
        Require(direction is 0 or 1 && record.Remaining == 0 && _sortFields.Add(field.Name), "Record sort direction or duplicate key");
        if (_sorts.Count >= _limits.MaxItems) {
            throw OfficeInspectionLimit.Exceeded("crystal-record-sort", nameof(_limits.MaxItems), _limits.MaxItems);
        }
        IComparer<string?>? comparison = field.Type == CrystalSavedFieldType.String
            ? (field.IsSingleCharacter ? CrystalCharacterSort.Comparer : GroupComparer) : null;
        Func<string, string>? orderKey = field.Type == CrystalSavedFieldType.String && !field.IsSingleCharacter ? WordOrderKey : null;
        _sorts.Add(new ReportRecordSort(field.Name, direction == 1, comparison, orderKey, IsCalendarDate: field.Type == CrystalSavedFieldType.Date));
    }

    // The version 14 deferred label uses the full text key. Qualify page output only
    // for the plain, unfiltered register with no dependent calculations or summaries.
    private bool IsSingleTextGroup(bool hasInvocations) =>
        !_isChild && !hasInvocations && _deferredReportGroupName && _groupNameOrdinal == 1
        && _fields.Count == 1 && _fields[0].Type == CrystalSavedFieldType.String && _group?.Field == _fields[0].Name
        && _numericGroupSource is null && _nestedGroups.Count == 0 && _sorts.Count == 0 && _parameters.Count == 0
        && _sums.Count == 0 && _calculatedSummaries.Count == 0 && _runningSumSources.Count == 0
        && _printConditions.Count == 0 && _declarativeFormulas.Count == 0 && !HasReportVariables
        && _formulaOrdinal == 4 && _computedFields.Count == 0 && _crossTabAxes.Count == 0
        && _chartGridSources.Count == 0 && _mapAxes.Count == 0 && _monthGridLabels.Count == 0;

    private ReportRecordGroup ReadGroup(CrystalRecordReader record, CrystalRecordReader records, CancellationToken token,
        bool isVersionFourteen, bool isVersionEleven) {
        var source = ReadReference(record);
        bool calculated = isVersionFourteen && source.Pool == 1 && source.Name.StartsWith("@", StringComparison.Ordinal);
        var field = calculated ? null : Resolve(source);
        if (field?.Type == CrystalSavedFieldType.Currency) return ReadNamedCurrencyGroup(field.Name, record, records, token);
        int interval = record.ReadNarrow();
        bool calendarMonth = isVersionFourteen && interval == 4 && (field?.Type == CrystalSavedFieldType.Date
            || (field?.Type == CrystalSavedFieldType.DateTime && _monthGridLabels.Count != 0));
        bool integer = (isVersionEleven || isVersionFourteen) && !_isChild && field?.Type == CrystalSavedFieldType.Int32;
        Require(calendarMonth || ((calculated || integer || field?.Type == CrystalSavedFieldType.String) && interval == 0),
            "Unqualified group key type or group intervals");
        int direction = record.ReadNarrow();
        Require(direction == 0 && record.ReadNarrow() == 0, "Non-ascending group order");
        ReadString(record); // The catch-all label is serialized even when other groups are discarded.
        _topGroupCount = record.ReadUInt16();
        int topMode = record.ReadUInt16();
        _compactSelectionGroup = topMode == 0 && _topGroupCount == 0 && isVersionEleven && !_isChild
            && field?.Type == CrystalSavedFieldType.String && !_deferredReportGroupName;
        Require((topMode == 1 || _compactSelectionGroup) && (!(calendarMonth || calculated) || _topGroupCount == 0), "Top N group selection");
        ReadString(record);
        ReadReportGroupReferences(record);
        _compactRootGroup = isVersionEleven && _deferredReportGroupName && (_nestedNameCount == 1 || integer || _mapAxes.Count != 0) && _topGroupCount == 0;
        Require(!integer || _compactRootGroup || (isVersionFourteen && _topGroupCount == 0 && _nestedNameCount == 0),
            "Integer group options");
        string? parent = ReadGroupOptions(record, _topGroupCount, compactAxis: _compactRootGroup || _compactSelectionGroup,
            instance: isVersionFourteen && integer && _topGroupCount == 0 ? field : null);
        if (calculated) {
            _numericGroupSource = source;
            return new ReportRecordGroup(source.Name, StringComparer.Ordinal);
        }
        if (integer) return IntegerGroup(source.Name) with { ParentIdField = parent };
        if (calendarMonth) return new ReportRecordGroup(source.Name, StringComparer.Ordinal) { IsCalendarMonth = true };
        // The observed Crystal word order ignores apostrophes and hyphens in the primary sort key.
        // Group identity continues to use the original text.
        return new ReportRecordGroup(source.Name, GroupComparer, WordOrderKey) {
            IgnoresSortPunctuation = true
        };
    }

    private void ReadReportGroupReferences(CrystalRecordReader record) {
        Require(ReadReference(record) == ("Group #1 Name", 4, 0), "Nonstandard group name reference");
        var (orderName, orderPool, orderOrdinal) = ReadReference(record);
        Require(orderName == "@Group #1 Order" && orderPool == 1, "Unqualified group direction reference");
        _groupOrderOrdinal = orderOrdinal;
    }

    private static string WordOrderKey(string value) => value.Replace("'", "").Replace("-", "");

    private void BindTopGroups() {
        Require((_topGroupCount != 0) == (_groupSort is not null), "Unmatched Top N group count and summary sort");
        if (_groupSort is not { } sort) return;

        var summary = _sums.SingleOrDefault(item => item.Index == sort.Index);
        Require(_group is not null && summary is { Operation: ReportSummaryOperation.Sum, InGroup: true, AsPercentageOfReport: false, Calculation: null }
            && sort.Name == "Sum of " + summary.Field
            && _fields.Any(field => field.Name == summary.Field && field.Type == CrystalSavedFieldType.Currency),
            "Top N requires a grouped Currency sum");
        _group = _group! with { TopGroups = new ReportTopGroups(summary!.Field, _topGroupCount) };
    }

    private string? ReadGroupOptions(CrystalRecordReader record, int topGroupCount = 0, bool compactAxis = false,
        CrystalDatabaseField? instance = null) =>
        ReadGroupOptions(record, topGroupCount, compactAxis, ReadReference, instance, Resolve);

    internal static string? ReadGroupOptions(CrystalRecordReader record, int topGroupCount, bool compactAxis,
        Func<CrystalRecordReader, (string Name, int Pool, int Index)> readReference,
        CrystalDatabaseField? instance = null, Func<(string Name, int Pool, int Index), CrystalDatabaseField>? resolve = null) {
        void ReadUnset(CrystalRecordReader source) =>
            Require(readReference(source) == (string.Empty, 0, 0xffff), "Additional grouping or summary expression");

        Require(record.ReadUInt16() == 0xffff && record.ReadUInt16() == 0, "Alternative group order");
        for (int i = 0; i < 4; i++) Require(record.ReadUInt16() == 0, "Suppressed or custom group values");
        ReadUnset(record);
        string? parent = null;
        int hierarchy = record.ReadUInt16();
        if (hierarchy == 1 && instance is not null && resolve is not null) {
            var parentId = resolve(readReference(record));
            Require(parentId.Type == CrystalSavedFieldType.Int32 && parentId != instance
                && resolve(readReference(record)) == instance, "Hierarchy parent and instance IDs");
            parent = parentId.Name;
        } else {
            Require(hierarchy == 0, "Hierarchical groups");
            ReadUnset(record);
            ReadUnset(record);
        }
        Require(record.ReadNarrow() == 0 && record.ReadInt32() == 0 && record.ReadInt32() == 0
            && record.ReadUInt16() == 0 && record.ReadUInt16() == 0, "Custom group ordering");
        ReadUnset(record);
        Require(record.ReadUInt16() == 0, "Custom group ordering");
        ReadUnset(record);
        record.Skip(2); // Reserved producer word.
        if (compactAxis) {
            Require(record.Remaining == 0, "Compact cross-tab axis options");
            return null;
        }
        Require(record.ReadUInt16() == topGroupCount && record.ReadInt32() == 0 && record.ReadInt32() == 0
            && record.ReadNarrow() == 0 && record.Remaining == 0, "Extended group options");
        return parent;
    }

    private static (CrystalRecordReader Formula, CrystalRecordReader Metadata, string Name,
        (string Name, int Pool, int Index)[] Dependencies, string Source, int Kind) ReadFormulaHeader(CrystalRecordReader wrapper,
        int limit, ref int remaining) {
        var formula = wrapper.ReadRecord(0x0076, Schema);
        var metadata = formula.ReadRecord(0x0071, Schema);
        string name = metadata.ReadName(limit, ref remaining);
        int references = formula.ReadUInt16();
        Require(references <= MaximumFormulaReferences, "Formula dependency limit");
        var dependencies = new (string Name, int Pool, int Index)[references];
        for (int i = 0; i < references; i++) dependencies[i] = formula.ReadReference(limit, ref remaining);
        string originalSource = formula.ReadName(limit, ref remaining, allowFormulaWhitespace: true);
        return (formula, metadata, name, dependencies, originalSource, formula.ReadNarrow());
    }

    private void ReadRepeatedEmptySelection(CrystalRecordReader wrapper) {
        var (formula, metadata, name, dependencies, source, kind) = ReadFormulaHeader(wrapper, _limits.MaxTextCharacters, ref _remainingCharacters);
        Require(kind == 23 && name == "Saved Data Selection" && dependencies.Length == 0 && source.Length == 0
            && metadata.Matches([8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]) && formula.Matches(new byte[19])
            && wrapper.Matches(new byte[4]), "Repeated saved-data selection");
    }

    private void ReadFormula(CrystalRecordReader wrapper, int ordinal, bool isLegacyTen, bool isVersionEleven, bool isVersionFourteen) {
        var (formula, metadata, name, dependencies, originalSource, kind) = ReadFormulaHeader(wrapper, _limits.MaxTextCharacters, ref _remainingCharacters);
        int references = dependencies.Length;
        string source = originalSource;
        if (kind == 6) {
            ReadPrintCondition(ordinal, name, source, dependencies, metadata, formula, wrapper, isVersionEleven, isVersionFourteen);
            return;
        }
        if (kind == 17) {
            // This empty XI slot occupies an ordinal but declares no calculated value.
            Require(isVersionEleven && name == "No Summarized Field" && references == 0 && originalSource.Length == 0
                && metadata.Matches([8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]) && formula.Matches(new byte[19])
                && wrapper.Matches([0, 0, 0, 0]) && _formulaSlots.Add(kind), "Unqualified empty summary formula slot");
            return;
        }
        source = source.Trim();
        if (kind == 0) {
            if (isVersionEleven && !_isChild && source == "GroupSelection" && references == 0) {
                Require(name.Length != 0 && _computedNames.Add(name)
                    && metadata.Matches([11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254])
                    && formula.Matches(new byte[19]) && wrapper.Matches(new byte[4]), "GroupSelection display slot");
                _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.String, null,
                    "GroupSelection requires the print context."));
                return;
            }
            if (isVersionFourteen && TryReadSharedNumber(ordinal, name, source, dependencies, metadata, formula, wrapper)) return;
            try {
                ReadCalculatedField(ordinal, name, originalSource, source, dependencies, metadata, formula, wrapper, isVersionFourteen);
            } catch (ReportException ex) when (ex.Code == "CRYSTAL_DATA_UNSUPPORTED" && ex.Location == "Contents") {
                throw new ReportException(ex.Code, name, ex.Message, ex);
            }
            return;
        }
        string expectedName = kind switch {
            1 => "Record Selection",
            2 => "Group Selection",
            5 => "Group #1 Order",
            23 => "Saved Data Selection",
            _ => string.Empty
        };
        bool crossTabOrder = kind == 5 && name != expectedName && IsCrossTabOrderName(name);
        bool chartGridOrder = (isVersionFourteen || isVersionEleven) && kind == 5 && IsChartGridOrderName(name);
        int nestedLevel = kind == 5 ? NestedOrderLevel(name, isVersionEleven, isVersionFourteen) : 0;
        bool nestedOrder = nestedLevel != 0;
        Require(nestedOrder || crossTabOrder || chartGridOrder || (expectedName.Length != 0
            && (name == expectedName || (kind is 1 or 2 && name == expectedName.Replace(' ', '_')))
            && _formulaSlots.Add(kind)), "Formula name or slot");
        Require(kind == 5
            ? metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8])
            : metadata.Matches([8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]), "Formula value metadata");
        byte hasSource = source.Length == 0 ? (byte)0 : (byte)1;
        bool emptySelection = originalSource.Length == 0 && references == 0 && kind is 1 or 2 or 23;
        int attributeLength = formula.Remaining;
        if (isLegacyTen && attributeLength == 17 && kind is 1 or 2) {
            Require(emptySelection && formula.Matches(new byte[17]) && wrapper.Matches([0, 0, 0, 0]), "Formula attributes");
            return;
        }
        Require(formula.Consume([0, 0]), "Formula attributes");
        int sourceFlag = formula.ReadNarrow();
        if (isVersionEleven && !_isChild && kind == 1 && emptySelection && sourceFlag == 1) {
            // XI can retain both selection flags when clearing the expression. No source
            // bytes or dependency may remain, and the rest of the record must be empty.
            Require(attributeLength == 19 && formula.Matches([.. new byte[7], 1, .. new byte[8]])
                && wrapper.Matches(new byte[4]), "Formula attributes");
            return;
        }
        if (kind == 2 && (isVersionEleven || isVersionFourteen) && !_isChild && sourceFlag == 1 && hasSource == 1 && references == 1) {
            Require(attributeLength == 19 && formula.Matches([0, 1, .. new byte[14]]) && wrapper.Matches(new byte[4])
                && dependencies[0].Pool == 2, "Group selection attributes");
            _groupSelection = (source, dependencies[0].Name, dependencies[0].Index);
            return;
        }
        if (kind == 2 && emptySelection && sourceFlag == 1) {
            // This producer retains the two group-selection markers even after clearing its source.
            Require(attributeLength == 19 && formula.Matches([0, 1, .. new byte[14]]) && wrapper.Matches([0, 0, 0, 0]), "Formula attributes");
            return;
        }
        // The linked detail producer can retain active-selection flags on its empty Record Selection slot.
        bool linkedEmptySelection = _childBand == ReportBandKind.Detail && kind == 1 && emptySelection && sourceFlag == 1;
        Require((sourceFlag == hasSource || linkedEmptySelection) && formula.Consume(new byte[7]), "Formula attributes");
        int selectionFlag = formula.ReadNarrow();
        // This producer option is qualified only on selection slots with no source or dependencies.
        bool validTail = emptySelection switch {
            true when linkedEmptySelection => formula.Matches([0, 0, 0, 0, 0, 1, 0, 0]),
            true => formula.Consume([0, 0, 0, 0, 0]) && formula.Remaining == 3 && formula.ReadNarrow() is 0 or 1 && formula.Matches([0, 0]),
            false => formula.Matches(new byte[8])
        };
        int expectedSelectionFlag = kind == 1 && (linkedEmptySelection || hasSource != 0) ? 1 : 0;
        bool selectsPresentDate = isVersionFourteen && kind == 1 && references == 1 && dependencies[0].Pool == 0
            && Resolve(dependencies[0]) is { Type: CrystalSavedFieldType.Date } date
            && SelectionMatches(source, @"not\s+IsNull\s*\(\s*" + Regex.Escape("{" + date.Name + "}") + @"\s*\)");
        bool integerSelection = (isVersionEleven || isVersionFourteen) && !_isChild && kind == 1 && references == 1 && dependencies[0].Pool == 0
            && Resolve(dependencies[0]).Type == CrystalSavedFieldType.Int32 && selectionFlag == 0;
        Require((integerSelection || selectionFlag == expectedSelectionFlag || (kind == 1 && references == 2 && selectionFlag == 0)
                || (selectsPresentDate && selectionFlag == 0))
            && validTail
            && wrapper.Matches([0, 0, 0, 0]), "Formula attributes");
        if (source.Length == 0) {
            Require(!nestedOrder && !crossTabOrder && !chartGridOrder && references == 0, "Empty formula with dependencies");
            return;
        }
        if (kind == 1 && dependencies.Any(reference => reference.Pool == 5 && (uint)reference.Index < (uint)_parameters.Count
            && _parameters[reference.Index].AllowsNull)) {
            ReadOptionalSelection(source, dependencies);
            return;
        }
        if (kind == 1 && isVersionEleven && !_isChild && references is 1 or 2 && dependencies.All(item => item.Pool == 0)
            && Resolve(dependencies[0]).Type == CrystalSavedFieldType.String && TryReadTextSet(source, dependencies)) return;
        _modernIntegerSelection |= integerSelection && isVersionFourteen;
        if (integerSelection || (kind == 1 && isVersionFourteen && dependencies.Length >= 2 && dependencies.All(reference => reference.Pool == 0))) {
            ReadFieldSelection(source, dependencies, isVersionFourteen);
            return;
        }
        if (kind == 1 && references == 2) {
            ReadParameterizedSelection(source, dependencies[0], dependencies[1]);
            return;
        }

        Require(references == 1, "Formula dependencies");
        var operand = dependencies[0];
        if (nestedOrder) {
            var key = Resolve(operand);
            int level = nestedLevel;
            Require((key.Type == CrystalSavedFieldType.String || (isVersionEleven && key.Type == CrystalSavedFieldType.Int32)
                    || (isVersionFourteen && level == 2 && key.Type == CrystalSavedFieldType.DateTime))
                && IsAscendingNullGuard(source, key.Name)
                && !_nestedOrders.ContainsKey(level), "Unqualified nested group order");
            _nestedOrders.Add(level, (key.Name, ordinal));
            return;
        }
        if (chartGridOrder) {
            Require((operand.Pool == 0 || (isVersionFourteen && operand.Pool == 1)) && IsAscendingNullGuard(source, operand.Name)
                && !_chartGridOrder.ContainsKey(name), "Detail value grid order formula");
            _chartGridOrder.Add(name, (operand, ordinal));
            return;
        }
        if (kind == 5 && !crossTabOrder && isVersionFourteen && operand.Pool == 1) {
            Require(IsAscendingNullGuard(source, operand.Name), "Dynamic group direction");
            _numericGroupOrderSource = operand;
            _orderGuard = (operand.Name, ordinal);
            return;
        }
        var field = Resolve(operand);
        if (selectsPresentDate) {
            Require(_include is null, "Duplicate record selection");
            _include = (row, _, _) => row[field.Name] is DateTime;
            _selection = new ReportRecordSelection.NotNull(field.Name);
            return;
        }
        if (kind == 5) {
            if (!crossTabOrder && field.Type == CrystalSavedFieldType.Currency) {
                _namedGroupOrder = source;
            } else {
                Require(IsAscendingNullGuard(source, field.Name), "Dynamic group direction");
            }
            if (crossTabOrder) {
                Require(!_crossTabOrder.ContainsKey(name), "Duplicate cross-tab order formula");
                _crossTabOrder.Add(name, (field, ordinal));
            } else {
                _orderGuard = (field.Name, ordinal);
            }
            return;
        }
        Require(kind == 1 && field.Type == CrystalSavedFieldType.String && _include is null, "Selection formula");
        string prefix = "{" + field.Name + "}";
        Require(source.StartsWith(prefix, StringComparison.Ordinal), "Selection field reference");
        string operation = source.Substring(prefix.Length).TrimStart();
        Require(operation.StartsWith("=", StringComparison.Ordinal), "Selection comparison operator");
        string literal = operation.Substring(1).Trim();
        Require(literal.Length >= 2 && literal[0] == '"' && literal[literal.Length - 1] == '"'
            && literal.IndexOf('"', 1) == literal.Length - 1 && literal.IndexOf('\\') < 0, "Selection string literal");
        string value = literal.Substring(1, literal.Length - 2);
        _include = (row, scope, _) => row[field.Name] is string text && SelectionTextEquals(text, value, scope);
        _selection = new ReportRecordSelection.TextEquals(field.Name, value);
    }

    private static bool IsAscendingNullGuard(string source, string operand) =>
        source == "if IsNull ({" + operand + "})\r\nthen 2\r\nelse 2";

    private void ReadParameterizedSelection(string source, (string Name, int Pool, int Index) first,
        (string Name, int Pool, int Index) second) {
        var (fieldReference, parameterReference) = first.Pool == 0 ? (first, second) : (second, first);
        var field = Resolve(fieldReference);
        Require(parameterReference.Pool == 5 && (uint)parameterReference.Index < (uint)_parameters.Count, "Unresolved selection parameter");
        var parameter = _parameters[parameterReference.Index];
        Require(parameterReference.Name == "?" + parameter.Name && _include is null, "Conflicting selection parameter");
        string fieldToken = Regex.Escape("{" + field.Name + "}");
        string parameterToken = Regex.Escape("{?" + parameter.Name + "}");
        if (_linkedSumField is not null && _parameterLinks is { Count: 1 }
            && _parameterLinks.Values.Single().SelectionField == fieldReference.Index
            && field.Type == CrystalSavedFieldType.Int32 && parameter.ValueType == typeof(double)
            && SelectionMatches(source, fieldToken + @"\s*=\s*" + parameterToken)) {
            _include = (row, scope, _) => row[field.Name] is int key && key == scope.Parameter<double>(parameter.Name);
            _selection = new ReportRecordSelection.LinkedIntegerEquals(field.Name, parameter.Name);
        } else if (field.Type == CrystalSavedFieldType.Number && parameter.ValueType == typeof(double)
            && SelectionMatches(source, fieldToken + @"\s*>=\s*" + parameterToken)) {
            _include = (row, scope, _) => row[field.Name] is double number
                && CrystalDeclarativeFormula.Finite(number, field.Name) >= scope.Parameter<double>(parameter.Name);
            _selection = new ReportRecordSelection.NumberAtLeastParameter(field.Name, parameter.Name);
        } else if (field.Type == CrystalSavedFieldType.String && parameter.ValueType == typeof(string)
            && SelectionMatches(source, fieldToken + @"\s*=\s*" + parameterToken)) {
            _include = (row, scope, _) => row[field.Name] is string text
                && SelectionTextEquals(text, scope.Parameter<string>(parameter.Name), scope);
            _selection = new ReportRecordSelection.TextEqualsParameter(field.Name, parameter.Name);
        } else if (field.Type == CrystalSavedFieldType.String && parameter.ValueType == typeof(string)
            && SelectionMatches(source, $@"if\s+{parameterToken}\s*=\s*""""\s+then\s+true\s+else\s+"
                + $@"{fieldToken}\s+like\s+""\*""\s*\+\s*{parameterToken}\s*\+\s*""\*""")) {
            _include = (row, scope, token) => {
                string pattern = scope.Parameter<string>(parameter.Name);
                return pattern.Length == 0 || (row[field.Name] is string text && CrystalLike.ContainsMatch(text, pattern, scope, token));
            };
            _selection = new ReportRecordSelection.TextContainsPatternParameter(field.Name, parameter.Name);
        } else {
            throw Unsupported("Parameterized selection formula");
        }
        _recordSelectionUsesParameters = true;
    }

    private static bool SelectionTextEquals(string value, string expected, ReportScope scope) {
        if (value.Length != expected.Length) return false;
        scope.SpendWork(value.Length);
        return string.Equals(value, expected, StringComparison.Ordinal);
    }

    private static readonly TimeSpan SelectionMatchTimeout = TimeSpan.FromSeconds(1);

    private static bool SelectionMatches(string source, string expression) {
        try {
            return Regex.IsMatch(source, @"\A" + expression + @"\z", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase,
                SelectionMatchTimeout);
        } catch (RegexMatchTimeoutException exception) {
            throw new ReportException("CRYSTAL_SELECTION_TIMEOUT", "Record Selection",
                "The record selection formula is too complex to recognise within the time limit.", exception);
        }
    }

    private void ReadCalculatedField(int ordinal, string name, string originalSource, string source,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata,
        CrystalRecordReader formula, CrystalRecordReader wrapper, bool isVersionFourteen) {
        Require(name.Length != 0 && _computedNames.Add(name) && wrapper.Matches([0, 0, 0, 0]), "Calculated field binding");
        if (references.Length == 0 && originalSource.Length == 0) {
            // The empty expression retains its last type tag but has no executable value.
            var placeholder = (CrystalSavedFieldType)metadata.PeekByte(0);
            Require(placeholder is CrystalSavedFieldType.String or CrystalSavedFieldType.DateTime
                && metadata.Matches([(byte)placeholder, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254])
                && formula.Matches(new byte[19]), "Empty calculated field attributes");
            _computedFields.Add(ordinal, new CrystalComputedField(name, placeholder, null));
            return;
        }
        if (formula.Remaining == 19 && formula.PeekByte(15) == 1) {
            ReadBasicCalculatedField(ordinal, name, originalSource, references, metadata, formula);
            return;
        }
        var tokens = new CrystalFormulaTokens(originalSource, name);
        var first = tokens.Read();
        if (ReadDeclarativeFormula(ordinal, name, originalSource, references, metadata, formula, tokens, first, isVersionFourteen)) return;

        Require(references.Length == 1 && metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), "Calculated number binding");
        var field = Resolve(references[0]);
        if (field.Type == CrystalSavedFieldType.String) {
            Require(formula.Matches([0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0]),
                "Local number formula attributes");
            var compiled = CrystalLocalNumberFormula.Compile(name, originalSource, field.Name);
            _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.Number, compiled));
            return;
        }

        Require(field.Type == CrystalSavedFieldType.Number
            && formula.Matches([0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            "Calculated number formula attributes");
        ReadCalculatedNumber(ordinal, name, source, field);
    }

    private void ReadCalculatedNumber(int ordinal, string name, string source, CrystalDatabaseField field) {
        const string number = @"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)";
        var terms = Regex.Match(source, @"\A" + Regex.Escape("{" + field.Name + "}")
            + $@"\s*\*\s*({number})\s*/\s*({number})\z", RegexOptions.CultureInvariant);
        if (!terms.Success || !double.TryParse(terms.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double multiplier)
            || !double.TryParse(terms.Groups[2].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double divisor)
            || double.IsInfinity(multiplier) || double.IsInfinity(divisor) || divisor == 0) {
            throw Unsupported("Calculated number formula");
        }
        var expression = new CrystalStaticExpression(name, scope => {
            object? value = scope.CurrentRecordField(field.Name);
            if (value is not double numeric) return null;
            double result = numeric * multiplier / divisor;
            if (double.IsNaN(result) || double.IsInfinity(result)) {
                throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The calculated report number must be finite.");
            }
            return result;
        }, definition: new ReportExpressionDefinition.ScaledNumber(field.Name, multiplier, divisor));
        _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.Number, expression));
    }

    private static ReportSummaryOperation SummaryOperation(int operation, bool isVersionEleven, bool isVersionFourteen) =>
        operation switch {
            0 => ReportSummaryOperation.Sum,
            1 when isVersionEleven || isVersionFourteen => ReportSummaryOperation.Average,
            3 when isVersionFourteen => ReportSummaryOperation.SampleStandardDeviation,
            4 when isVersionFourteen => ReportSummaryOperation.Maximum,
            5 when isVersionFourteen => ReportSummaryOperation.Minimum,
            6 when isVersionFourteen || isVersionEleven => ReportSummaryOperation.Count,
            9 when isVersionFourteen => ReportSummaryOperation.DistinctCount,
            _ => throw Unsupported("Summary operation")
        };

    private void ReadSummary(CrystalRecordReader wrapper, int ordinal, bool isVersionEleven, bool isVersionFourteen) {
        var (operation, reference, asPercentage, kind, level, metadata) = ReadSummaryRecord(wrapper);
        var operationKind = SummaryOperation(operation, isVersionEleven, isVersionFourteen);
        var field = reference.Pool == 1 ? null : Resolve(reference);
        bool xiCurrencySum = isVersionEleven && kind == 1 && level <= 2 && operation == 0 && field is null
            && metadata.Remaining == 17 && metadata.PeekByte(5) == (byte)CrystalSavedFieldType.Currency;
        var type = field?.Type ?? (xiCurrencySum ? CrystalSavedFieldType.Currency : CrystalSavedFieldType.Number);
        bool xiCurrencyAggregate = isVersionEleven && kind == 1 && level == 1 && type == CrystalSavedFieldType.Currency
            && operationKind is ReportSummaryOperation.Count or ReportSummaryOperation.Average;
        bool isCrossTab = kind == 0 && level is > 0 and <= byte.MaxValue;
        bool nestedSummary = isVersionFourteen && kind == 1 && level is >= 2 and <= MaxTextGroupLevels
            && (operationKind is ReportSummaryOperation.Sum or ReportSummaryOperation.Average && field?.Type == CrystalSavedFieldType.Number
                || operationKind is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount && field?.Type == CrystalSavedFieldType.Int32);
        bool xiIntegerSum = isVersionEleven && kind == 1 && level <= 2 && operation == 0 && type == CrystalSavedFieldType.Int32
            && metadata.Remaining == 17 && metadata.PeekByte(5) == (byte)CrystalSavedFieldType.Number;
        bool isRecordScope = nestedSummary || xiIntegerSum || xiCurrencySum || (kind == 1 && level is 0 or 1);
        bool isCount = operationKind is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount;
        Require(operationKind switch {
            ReportSummaryOperation.Sum => type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency or CrystalSavedFieldType.Int32,
            ReportSummaryOperation.Average when isVersionEleven =>
                xiCurrencyAggregate || (field is not null && type == CrystalSavedFieldType.Currency && isCrossTab),
            ReportSummaryOperation.Count when isVersionEleven => xiCurrencyAggregate,
            ReportSummaryOperation.Average => type == CrystalSavedFieldType.Number && isRecordScope,
            ReportSummaryOperation.Count =>
                field is not null && type is CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Number or CrystalSavedFieldType.String && isRecordScope,
            ReportSummaryOperation.DistinctCount => field is not null && type == CrystalSavedFieldType.Int32 && isRecordScope,
            _ => field is not null && type == CrystalSavedFieldType.Number && isRecordScope
        }, "Summary operand type or scope");
        Require(!asPercentage || (operationKind == ReportSummaryOperation.Sum && !xiCurrencySum
            && type == CrystalSavedFieldType.Currency && kind == 1 && level == 1),
            "Percentage summary field or scope");
        bool sumIntegerAsNumber = xiIntegerSum || (isVersionFourteen && isRecordScope && operationKind == ReportSummaryOperation.Sum
            && type == CrystalSavedFieldType.Int32 && metadata.Remaining == 17 && metadata.PeekByte(5) == (byte)CrystalSavedFieldType.Number);
        var resultType = isCount ? CrystalSavedFieldType.Int32
            : asPercentage || sumIntegerAsNumber ? CrystalSavedFieldType.Number : type;
        byte resultWidth = isCount ? (byte)4 : (byte)8;
        ReadSummaryType(metadata, resultType, resultWidth);
        var definition = new ReportRecordSummary(ordinal, reference.Name, level != 0, operationKind) {
            SumCalculatedCurrency = xiCurrencySum, GroupLevel = level, AsPercentageOfReport = asPercentage,
            SumIntegerAsNumber = sumIntegerAsNumber, CurrencyAggregate = xiCurrencyAggregate
        };
        if (field is null) {
            Require(isRecordScope && (xiCurrencySum || operationKind == ReportSummaryOperation.Average || level == 0
                || (isVersionFourteen && operationKind == ReportSummaryOperation.Sum)),
                "Calculated summary scope");
            _calculatedSummaries.Add((definition, reference.Index));
        } else if (isCrossTab) {
            if (!_crossTabMeasures.TryGetValue(level, out var measures)) {
                measures = new List<CrystalCrossTabMeasureBinding>(2);
                _crossTabMeasures.Add(level, measures);
            }
            Require(measures.Count == operation, "Cross-tab measure sequence");
            measures.Add(new CrystalCrossTabMeasureBinding(field, ordinal,
                operation == 0 ? ReportCrossTabOperation.Sum : ReportCrossTabOperation.Average));
        } else {
            Require(isRecordScope, "Unsupported summary scope");
            _sums.Add(definition with { Field = field.Name });
        }
    }

    private (int Operation, (string Name, int Pool, int Index) Field, bool Percentage, int Kind, int Level, CrystalRecordReader Metadata)
        ReadSummaryRecord(CrystalRecordReader wrapper) =>
        ReadSummaryRecord(wrapper, _limits.MaxTextCharacters, ref _remainingCharacters);

    private static (int Operation, (string Name, int Pool, int Index) Field, bool Percentage, int Kind, int Level, CrystalRecordReader Metadata)
        ReadSummaryRecord(CrystalRecordReader wrapper, int limit, ref int remaining) {
        var summary = wrapper.ReadRecord(0x007e, Schema);
        var metadata = summary.ReadRecord(0x0071, Schema);
        int operation = summary.ReadNarrow();
        Require(summary.ReadNarrow() == 0 && summary.ReadUInt16() == 0, "Summary options");
        var reference = summary.ReadReference(limit, ref remaining);
        Require(summary.ReadReference(limit, ref remaining) == (string.Empty, 0, 0xffff), "Additional grouping or summary expression");
        int percentageMode = summary.ReadUInt16();
        Require(percentageMode switch {
            0 => summary.Matches([0, 0]),
            1 => summary.Matches([0, 0, 0, 0]),
            _ => false
        }, "Conditional summary or percentage denominator");
        int kind = wrapper.ReadUInt16();
        int level = wrapper.ReadUInt16();
        Require(wrapper.Remaining == 0, "Unsupported summary scope");
        return (operation, reference, percentageMode == 1, kind, level, metadata);
    }

    private static void ReadSummaryType(CrystalRecordReader metadata, CrystalSavedFieldType type, byte width) =>
        Require(MatchesSummaryType(metadata, type, width), "Summary type metadata");

    private static bool MatchesSummaryType(CrystalRecordReader metadata, CrystalSavedFieldType type, byte width) =>
        metadata.Matches([0, 0, 0, 1, 0, (byte)type, 0, width, 0, 0, 0, 1, 0, 0, 0, 0, width]);

    private void ReadSqlExpressionDeclaration(CrystalRecordReader record, int ordinal, bool isVersionFourteen) {
        var declaration = CrystalSqlExpressionDeclaration.Read(record, _limits.MaxTextCharacters, ref _remainingCharacters,
            isVersionFourteen && !_isChild ? _fields : null);
        if (declaration.DayDifference is { } difference) _sqlDayDifferences.Add(ordinal, difference);
        if (declaration.ProjectedCurrency is not { } fieldName) return;
        _sqlCurrencyFields ??= new HashSet<string>(
            _fields.Where(field => field.Type == CrystalSavedFieldType.Currency).Select(field => field.Name), StringComparer.Ordinal);
        Require(_sqlCurrencyFields.Contains(fieldName), "SQL expression projection");
    }

    private static (string Name, CrystalSavedFieldType Type, CrystalRecordReader Metadata, int Operation,
        (string Name, int Pool, int Index) Field, int Evaluation) ReadRunningHeader(CrystalRecordReader wrapper, int limit, ref int remaining) {
        var summary = wrapper.ReadRecord(0x007e, Schema);
        var metadata = summary.ReadRecord(0x0071, Schema);
        string name = "#" + metadata.ReadName(limit, ref remaining);
        var type = (CrystalSavedFieldType)metadata.ReadNarrow();
        int operation = summary.ReadNarrow();
        Require(summary.ReadNarrow() == 0 && summary.ReadUInt16() == 0, "Running total operation");
        var value = summary.ReadReference(limit, ref remaining);
        Require(summary.ReadReference(limit, ref remaining) == (string.Empty, 0, 0xffff)
            && summary.Matches([0, 0, 0, 0]), "Running sum summary options");
        return (name, type, metadata, operation, value, wrapper.ReadUInt16());
    }

    private static bool MatchesRunningType(CrystalRecordReader metadata, CrystalSavedFieldType type, bool isVersionFourteen) =>
        isVersionFourteen && type == CrystalSavedFieldType.String ? metadata.Matches([0, 16, 0, 0, 0, 1, 0, 0, 0, 0, 32])
            : type is CrystalSavedFieldType.Currency or CrystalSavedFieldType.Number
                && metadata.Matches([0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]);

    private void ReadRunningSum(CrystalRecordReader wrapper, bool isVersionFourteen) {
        var (name, type, metadata, operation, value, evaluationMode) =
            ReadRunningHeader(wrapper, _limits.MaxTextCharacters, ref _remainingCharacters);
        bool text = isVersionFourteen && type == CrystalSavedFieldType.String;
        Require(name.Length > 1 && MatchesRunningType(metadata, type, isVersionFourteen), "Running sum type metadata");
        bool maximum = isVersionFourteen && operation == 4 && (text || type == CrystalSavedFieldType.Number);
        Require(!text && operation == 0 || maximum, "Running total operation");
        string? changeField = null;
        if (maximum) {
            Require(evaluationMode == 0 && Resolve(value).Type == type,
                "Running maximum evaluation mode or operand");
        } else if (type == CrystalSavedFieldType.Currency) {
            Require(evaluationMode == 1 && Resolve(value).Type == type, "Currency running sum evaluation mode or operand");
            var change = Resolve(ReadReference(wrapper));
            Require(change.Type == CrystalSavedFieldType.Int32, "Running sum change field");
            changeField = change.Name;
        } else {
            Require(evaluationMode == 0 && value.Pool == 1, "Calculated running sum evaluation mode or operand");
        }
        Require(wrapper.ReadUInt16() == 0 && wrapper.Remaining == 0, "Running sum reset mode");
        Require(_runningSumNames.Add(name), "Duplicate running sum name");
        // This declaration is unused in the qualified procedure layout. Leave
        // the expression table empty so every reference to it fails binding.
        if (text) {
            Require(!_hasProcedureMaximum && value.Index == 0, "Procedure group maximum source");
            _hasProcedureMaximum = true;
        } else {
            _runningSumSources.Add(new RunningSumSource(name, type, value, changeField, maximum));
        }
    }

    private sealed record RunningSumSource(string Name, CrystalSavedFieldType Type,
        (string Name, int Pool, int Index) Value, string? ChangeField, bool Maximum);

    private CrystalDatabaseField Resolve((string Name, int Pool, int Index) reference) {
        Require(reference.Pool == 0 && (uint)reference.Index < (uint)_fields.Count
            && _fields[reference.Index].Name == reference.Name, "Unresolved database reference");
        return _fields[reference.Index];
    }

    private (string Name, int Pool, int Index) ReadReference(CrystalRecordReader reader) =>
        reader.ReadReference(_limits.MaxTextCharacters, ref _remainingCharacters);

    private string ReadString(CrystalRecordReader reader, bool allowWhitespace = false) =>
        reader.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters, allowWhitespace);

    // These option sets qualify only for data output. Check record and group
    // selection separately and never infer rendering defaults from these bytes.
    internal static byte[]? TabularOnlyOptions(CrystalRecordReader record, bool compactXi, bool versionTwelve, bool versionFourteen) {
        if (compactXi && record.PeekByte(20) == 1) {
            return [0, 1, 2, 0, 0, 0, 1, 0, 1, 0, 2, .. new byte[5], 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 1,
                .. new byte[9], 1, 0, 1];
        }
        if (compactXi && record.PeekByte(2) == 1) {
            return [0, 1, 1, 0, 0, 0, 1, 0, 1, 0, 1, 0, 1, 0, 0, 0, 1, .. new byte[7], 1, .. new byte[11], 1, 0, 1];
        }
        if (versionTwelve && record.Remaining == 43 && record.PeekByte(4) == 1) {
            return [0, 1, 2, 0, 1, 0, 1, 0, 1, 0, 2, .. new byte[5], 1, .. new byte[7], 1, 0, 1,
                .. new byte[9], 1, 0, 1, .. new byte[4]];
        }
        if (versionFourteen && record.Remaining == 45 && record.PeekByte(10) == 1 && record.PeekByte(6) == 0) {
            return [0, 1, 2, .. new byte[7], 1, .. new byte[5], 1, .. new byte[7], 1, .. new byte[11], 1, 0, 1, .. new byte[6]];
        }
        return versionFourteen && record.Remaining == 45 && record.PeekByte(10) == 1
            ? [0, 1, 2, 0, 0, 0, 1, 0, 1, 0, 1, .. new byte[5], 1, .. new byte[7], 1,
                .. new byte[11], 1, 0, 1, .. new byte[6]] : null;
    }

    internal static bool ReadReportOptions(CrystalRecordReader record, bool isLegacyTen, bool compactXiOptions) {
        bool shortOptions = isLegacyTen && record.Remaining == 35;
        if ((!shortOptions && !compactXiOptions && record.Remaining is not (43 or 45))
            || !record.Consume([0, 1, 2, 0, 0])) return false;
        int saveData = record.ReadUInt16();
        int saveSummaries = record.ReadUInt16();
        if ((saveData, saveSummaries) is not ((0, 0) or (1, 1))
            || !record.Consume([0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0])) return false;
        if (shortOptions) return saveData == 1 && record.Remaining == 0;
        if (compactXiOptions) return record.Matches([0, 1, 0, 1]);
        return record.Consume([0, 1, 0, 1, 0, 0, 0, 0]) && (record.Remaining == 0 || record.Matches([0, 0]));
    }

    private static void Require(bool accepted, string feature) {
        if (!accepted) throw Unsupported(feature);
    }

    private static ReportException Unsupported(string feature) =>
        new("CRYSTAL_DATA_UNSUPPORTED", "Contents", feature + " is outside the supported native record execution profile.");
}
