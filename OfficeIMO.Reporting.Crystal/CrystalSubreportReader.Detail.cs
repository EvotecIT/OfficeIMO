using System.Collections.ObjectModel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalSubreportReader {
    private readonly List<NativeFormula> _formulaBodies = new();
    private readonly Dictionary<int, int> _detailVisibility = new();
    private readonly Dictionary<int, string> _detailFields = new();
    private readonly Dictionary<(int Ordinal, bool Suppresses), ReportExpression> _detailExpressions = new();

    private ReportSubreportLink CompileLink(CrystalSubreportLink link, ReportBandKind band) {
        switch (link.SourceKind) {
            case CrystalLinkSourceKind.Parameter:
                return new ReportSubreportLink(link.SourceDeclaration, link.ParameterName, "Crystal", link.SourceReference);
            case CrystalLinkSourceKind.Field when band == ReportBandKind.Detail:
                AddDetailField(link.SourceReference, link.SourceOrdinal);
                return new ReportSubreportLink(link.SourceReference, link.ParameterName, "Crystal", link.SourceReference,
                    ReportLinkValueKind.Field);
            case CrystalLinkSourceKind.Formula when band == ReportBandKind.Detail:
                var formula = ReadDetailFormula(link.SourceOrdinal, suppress: false);
                return new ReportSubreportLink(link.SourceDeclaration, link.ParameterName, "Crystal", link.SourceReference,
                    ReportLinkValueKind.Formula, formula);
            default:
                throw Unsupported("Link source outside the qualified parent scope");
        }
    }

    private int ReadDetailVisibility(CrystalRecordReader wrapper) {
        var properties = wrapper.ReadRecord(0x00fe, Schema);
        Require(properties.Matches([4, 0, 1, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0,
            255, 255, 255, 255, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            "Detail subreport section attributes");
        var condition = ReadDetailReference(wrapper);
        Require(condition.Name == "@Section_Visibility" && condition.Pool == 1, "Detail subreport visibility reference");
        RequireUnsetDetailReferences(wrapper, 13);
        return condition.Ordinal;
    }

    private void ValidateDetailArea(CrystalRecordReader wrapper) {
        var properties = wrapper.ReadRecord(0x00fe, Schema);
        Require(properties.Matches([4, 0, 1, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            255, 255, 255, 255, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            "Detail subreport area attributes");
        RequireUnsetDetailReferences(wrapper, 14);
    }

    private void ValidateDetailObject(CrystalRecordReader format, CrystalRecordReader border) {
        var properties = format.ReadRecord(0x00fc, Schema);
        Require(properties.Matches([0, 1, 1, 6, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0,
            1, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0, 0, 0]), "Detail child object format");
        RequireUnsetDetailReferences(format, 14);
        border.ReadRecord(0x00ec, Schema);
        RequireUnsetDetailReferences(border, 11);
    }

    private void RequireUnsetDetailReferences(CrystalRecordReader wrapper, int count) {
        for (int i = 0; i < count; i++) {
            Require(ReadDetailReference(wrapper) == (string.Empty, 0, 0xffff), "Additional detail subreport formatting");
        }
        Require(wrapper.Remaining == 0, "Detail subreport format boundary");
    }

    private ReportExpression ReadDetailFormula(int ordinal, bool suppress) {
        if (_detailExpressions.TryGetValue((ordinal, suppress), out var known)) return known;
        Require(ordinal < _formulas.Count, "Unresolved detail formula declaration");
        var declaration = _formulas[ordinal];
        var formula = _formulaBodies[ordinal];
        Require(suppress
            ? declaration.Name == "Section_Visibility" && (int)declaration.Type == 8
                && formula.Metadata.Matches([0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2])
            : declaration.Type == CrystalSavedFieldType.String
                && formula.Metadata.Matches([0, 3, 0, 0, 0, 1, 0, 0, 0, 0, 6]), "Detail formula value metadata");
        Require(formula.Body.ReadUInt16() == 1, "Detail formula dependency count");
        var field = ReadDetailReference(formula.Body);
        Require(field.Pool == 0, "Detail formula dependency pool");
        AddDetailField(field.Name, field.Ordinal);
        string source = formula.Body.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters, allowFormulaWhitespace: true);
        Require((suppress
                ? formula.Body.Matches([6, 22, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0])
                : formula.Body.Matches([0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]))
            && formula.Wrapper.Matches([0, 0, 0, 0]), "Detail formula attributes");
        var expression = CrystalDetailLinkExpression.Parse(declaration.Name, source, name => name == field.Name, suppress);
        _detailExpressions.Add((ordinal, suppress), expression);
        return expression;
    }

    private (string Name, int Pool, int Ordinal) ReadDetailReference(CrystalRecordReader value) =>
        (ReadName(value), value.ReadNarrow(), value.ReadUInt16());

    private void AddDetailField(string name, int ordinal) {
        Require(ordinal < _fields.Count && _fields[ordinal].Type == CrystalSavedFieldType.Int32, "Detail link field value type");
        string declaration = _fields[ordinal].Name;
        Require(declaration.Length != 0 && name.Length > declaration.Length + 1
            && name.EndsWith("." + declaration, StringComparison.Ordinal), "Detail link field reference");
        if (_detailFields.TryGetValue(ordinal, out string? known)) {
            Require(known == name, "Conflicting detail field qualifier");
        } else {
            _detailFields.Add(ordinal, name);
        }
    }

    private ReportDataset CreateDetailDataset() {
        var mappings = new Dictionary<string, string>(StringComparer.Ordinal);
        var types = new Dictionary<string, Type>(StringComparer.Ordinal);
        foreach (var field in _detailFields.OrderBy(pair => pair.Key)) {
            Require(!mappings.ContainsKey(field.Value), "Repeated detail field name");
            mappings.Add(field.Value, field.Value);
            types.Add(field.Value, typeof(int));
        }
        return new ReportDataset(CrystalLayoutReader.DatasetName, new ReadOnlyDictionary<string, string>(mappings),
            new ReadOnlyDictionary<string, Type>(types));
    }

    private sealed record NativeFormula(CrystalRecordReader Body, CrystalRecordReader Metadata, CrystalRecordReader Wrapper);
}
