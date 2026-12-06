using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private static readonly byte[] NamedGroupOptions = [
        255, 255, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1,
        0, 0, 255, 255, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0,
        0, 1, 0, 0, 255, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
        0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 0, 0,
        1, 0, 0, 255, 255];

    private string? _namedGroupOrder;
    private bool _deferredReportGroupName;
    private int _reportGroupNameLength;

    private ReportRecordGroup ReadNamedCurrencyGroup(string field, CrystalRecordReader record, CrystalRecordReader records,
        CancellationToken token) {
        Require(record.Consume([0, 3, 3]), "Currency group intervals or sort options");
        ReadString(record); // Inactive Top N catch-all label.
        Require(record.ReadUInt16() == 0 && record.ReadUInt16() is 0 or 1, "Top N on a specified-order group");
        string otherLabel = ReadString(record);
        ReadReportGroupReferences(record);

        // The classic specified-order shape has separate option fields and unused references.
        // Its final producer word varies independently of the group configuration.
        Require(record.Remaining == NamedGroupOptions.Length + 2 && record.Consume(NamedGroupOptions), "Specified-order group options");
        record.Skip(2);

        int count = CrystalNamedGroupRecords.ReadCount(records);
        if (count > _limits.MaxItems) {
            throw new OfficeInspectionResourceLimitException("crystal-named-group", nameof(_limits.MaxItems), _limits.MaxItems);
        }
        var rules = new ReportNamedCurrencyGroup[count];
        for (int i = 0; i < rules.Length; i++) {
            token.ThrowIfCancellationRequested();
            var rule = CrystalNamedGroupRecords.ReadRule(records);
            string label = ReadString(rule);
            string source = ReadString(rule, allowWhitespace: true);
            Require(label.Length != 0 && rule.Remaining == 0, "Named group label or condition record");
            rules[i] = new ReportNamedCurrencyGroup(label, CrystalNamedGroupFormula.ReadInterval(source, field, label));
        }
        CrystalNamedGroupRecords.ReadEnd(records);
        Require(otherLabel.Length != 0, "Specified-order group catch-all name");
        return new ReportRecordGroup(field, GroupComparer) {
            NamedCurrency = new ReportNamedCurrencyGroups(Array.AsReadOnly(rules), otherLabel)
        };
    }

    private void BindNamedGroupOrder() {
        if (_group?.NamedCurrency is { } named) {
            Require(_namedGroupOrder is not null, "Missing named group ordering formula");
            Require(_reportGroupNameLength == 255 && named.OtherLabel.Length < _reportGroupNameLength
                && named.Rules.All(rule => rule.Label.Length < _reportGroupNameLength), "Named group label metadata width");
            CrystalNamedGroupFormula.ValidateOrder(_namedGroupOrder!, _group.Field, named.Rules);
        } else {
            Require(_namedGroupOrder is null, "Unmatched named group ordering formula");
        }
    }
}

internal static class CrystalNamedGroupRecords {
    private const ushort Schema = 0x0700;
    private const int MaximumRules = 64;

    internal static int ReadCount(CrystalRecordReader records) {
        var directory = records.ReadRecord(0x00e7, Schema);
        if (directory.Remaining == 3 && directory.ReadUInt16() == 0 && directory.ReadNarrow() is int count and > 0 and <= MaximumRules) {
            return count;
        }
        throw new NotSupportedException("Unqualified specified-order group directory.");
    }

    internal static CrystalRecordReader ReadRule(CrystalRecordReader records) => records.ReadRecord(0x00e9, Schema);

    internal static void ReadEnd(CrystalRecordReader records) {
        if (records.ReadRecord(0x00e8, Schema).Remaining != 0 || records.ReadRecord(0x00e6, Schema).Remaining != 0) {
            throw new NotSupportedException("Unqualified specified-order group boundary.");
        }
    }
}
