using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private readonly Dictionary<int, (string Field, int Ordinal)> _nestedOrders = new();
    private readonly List<(ReportRecordGroup Group, int Ordinal)> _nestedGroups = new();
    private const int MaxTextGroupLevels = 7;

    private static int NestedOrderLevel(string name, bool isVersionEleven, bool isVersionFourteen) {
        int maximum = isVersionFourteen ? MaxTextGroupLevels : isVersionEleven ? 2 : 0;
        for (int level = 2; level <= maximum; level++) {
            if (name == GroupLabel(level) + " Order") return level;
        }
        return 0;
    }

    internal static string GroupLabel(int level) => "Group #" + level.ToString(System.Globalization.CultureInfo.InvariantCulture);

    private int _nestedNameCount;
    private bool _compactRootGroup;

    private static ReportRecordGroup IntegerGroup(string field) => new(field, StringComparer.Ordinal) {
        NumericKey = new CrystalStaticExpression(field, scope => scope.CurrentRecordField(field) is int value ? (double?)value : null)
    };

    private void ReadNestedGroup(CrystalRecordReader record, bool isVersionEleven, bool isVersionFourteen) {
        int level = _nestedGroups.Count + 2;
        Require((isVersionFourteen && level <= MaxTextGroupLevels) || (isVersionEleven && level == 2), "Multiple groups");
        var key = Resolve(ReadReference(record));
        bool integer = isVersionEleven && key.Type == CrystalSavedFieldType.Int32;
        bool weekly = isVersionFourteen && level == 2 && key.Type == CrystalSavedFieldType.DateTime;
        Require((key.Type == CrystalSavedFieldType.String || integer || weekly)
            && record.ReadNarrow() == (weekly ? 1 : 0) && record.Consume([0, 0]), "Nested group key or direction");
        ReadString(record);
        Require(record.ReadUInt16() == 0 && record.ReadUInt16() == 1, "Nested group Top N");
        ReadString(record);
        string prefix = GroupLabel(level);
        Require(ReadReference(record) == (prefix + " Name", 4, level - 1), "Nested group name reference");
        var direction = ReadReference(record);
        Require(direction.Pool == 1 && direction.Name == "@" + prefix + " Order", "Nested group direction reference");
        ReadGroupOptions(record, compactAxis: isVersionEleven);
        var group = key.Type switch {
            CrystalSavedFieldType.Int32 => IntegerGroup(key.Name),
            CrystalSavedFieldType.DateTime => new ReportRecordGroup(key.Name, StringComparer.Ordinal) { IsCalendarWeek = true },
            _ => new ReportRecordGroup(key.Name, GroupComparer, WordOrderKey) { IgnoresSortPunctuation = true }
        };
        _nestedGroups.Add((group, direction.Index));
    }

    private bool _hasProcedureMaximum;

    private void ValidateProcedureGroups(bool versionFourteen, bool hasChildren, bool tabularOnly) {
        // This profile uses two nested groups on the same text column. The
        // procedure is inert. The caller supplies both its arguments and its rows.
        Require(versionFourteen && !_isChild && !hasChildren && !tabularOnly && _sorts.Count == 0
            && _selection is null && _include is null && _groupSelection is null && _readPassPrograms.Count == 0
            && _declarativeFormulas.Count == 0 && _calculatedSummaries.Count == 0 && _chartGrids.Count == 0
            && _crossTabAxes.Count == 0 && _fields.Count == 3 && _fields[0].Type == CrystalSavedFieldType.String
            && _fields[1].Type == CrystalSavedFieldType.Memo && _fields[2].Type == CrystalSavedFieldType.Number
            && _group?.Field == _fields[0].Name && _nestedGroups.Count == 1 && _nestedGroups[0].Group.Field == _group.Field
            && _runningSumSources.Count == 0
            && _sums.Count == 1 && _sums[0] is { GroupLevel: 0, Operation: ReportSummaryOperation.Sum }
            && _sums[0].Field == _fields[2].Name, "Procedure group operations");
        Require(_parameters.Count == 5 && _parameters[0].ValueType == typeof(DateTime) && _parameters[1].ValueType == typeof(double)
            && _parameterBindings.Select(binding => binding.IsCommand).SequenceEqual(new[] { true, true, false, false, false })
            && _parameters.Take(2).All(input => input.Name.StartsWith("@", StringComparison.Ordinal))
            && _parameters.Skip(2).All(input => input.ValueType == typeof(string) && !input.AllowsNull
                && !input.AllowsMultipleValues && input.Choices.Count == 0), "Procedure group parameters");
    }

    private void BindNestedGroups(bool isVersionEleven, bool hasChildren, bool tabularOnly, bool procedureGroups) {
        int count = _nestedGroups.Count;
        Require(_nestedNameCount == count && _nestedOrders.Count == count
            && _sums.All(sum => sum.GroupLevel <= count + 1), "Unmatched nested group or summary level");
        if (isVersionEleven && (_calculatedSummaries.Any(item => item.Summary.SumCalculatedCurrency)
            || _sums.Any(sum => sum.SumIntegerAsNumber))) {
            Require(count == 1 && tabularOnly, "XI nested sum options");
        }
        if (count == 0) {
            Require(!_compactRootGroup || _group?.NumericKey is not null || _mapAxes.Count != 0, "Missing nested group");
            return;
        }
        Require(_group is { IsCalendarMonth: false, NamedCurrency: null } && _numericGroupSource is null
            && _topGroupCount == 0 && _compactRootGroup == isVersionEleven && _deferredReportGroupName == isVersionEleven
            && !_isChild && !hasChildren && _groupNameOrdinal == count + 1
            && (_runningSumSources.Count == 0 || (!isVersionEleven && !procedureGroups && !tabularOnly
                && _runningSumSources.All(item => item.Type == CrystalSavedFieldType.Number && item.Value.Pool == 0)))
            && _sums.All(sum => !sum.AsPercentageOfReport)
            && _calculatedSummaries.All(item => item.Summary.SumCalculatedCurrency && !item.Summary.AsPercentageOfReport)
            && !_declarativeFormulas.Values.Any(formula => formula.UsesScopedSummaries || formula.RequiresReportSummary || formula.ReportSumInput is not null),
            "Nested report group operations");
        Require(count == 1 || !_nestedGroups[0].Group.IsCalendarWeek, "Additional weekly group levels");
        var keys = new HashSet<string>(StringComparer.Ordinal) { _group!.Field };
        ReportRecordGroup? child = null;
        for (int i = count - 1; i >= 0; i--) {
            var (group, ordinal) = _nestedGroups[i];
            Require(_nestedOrders.TryGetValue(i + 2, out var guard) && guard == (group.Field, ordinal)
                && (keys.Add(group.Field) || procedureGroups), "Nested group order binding");
            child = group with { Child = child };
        }
        _group = _group with { Child = child };
    }
}
