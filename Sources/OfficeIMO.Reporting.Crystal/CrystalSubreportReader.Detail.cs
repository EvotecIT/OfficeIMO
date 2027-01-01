using System.Collections.ObjectModel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalSubreportReader {
    private readonly List<NativeFormula> _formulaBodies = new();
    private readonly Dictionary<int, int> _linkedSectionVisibility = new();
    private readonly Dictionary<int, string> _parentFields = new();
    private readonly Dictionary<(int Ordinal, bool Suppresses), ReportExpression> _linkedExpressions = new();

    private ReportSubreportLink CompileLink(CrystalSubreportLink link, ReportBandKind band) {
        switch (link.SourceKind) {
            case CrystalLinkSourceKind.Parameter:
                return new ReportSubreportLink(link.SourceDeclaration, link.ParameterName, "Crystal", link.SourceReference);
            case CrystalLinkSourceKind.Field when band == ReportBandKind.Detail:
                AddParentField(link.SourceReference, link.SourceOrdinal);
                return new ReportSubreportLink(link.SourceReference, link.ParameterName, "Crystal", link.SourceReference,
                    ReportLinkValueKind.Field);
            case CrystalLinkSourceKind.Formula when band == ReportBandKind.Detail:
                var formula = ReadLinkedFormula(link.SourceOrdinal, band, suppress: false);
                return new ReportSubreportLink(link.SourceDeclaration, link.ParameterName, "Crystal", link.SourceReference,
                    ReportLinkValueKind.Formula, formula);
            default:
                throw Unsupported("Link source outside the qualified parent scope");
        }
    }

    private int ReadLinkedVisibility(CrystalRecordReader wrapper, ReportBandKind band, bool allowFieldSelection = false) {
        var properties = wrapper.ReadRecord(0x00fe, Schema);
        bool footer = band == ReportBandKind.ReportFooter;
        bool fieldSelection = allowFieldSelection && properties.Remaining > 6 && properties.PeekByte(6) == 1;
        Require(properties.Matches([(byte)(footer ? 2 : 4), 0, (byte)(footer ? 0 : 1), 0, 1, 0, fieldSelection ? (byte)1 : (byte)0, 0, 1, 0, 0, 0, 0, 0, 1,
            .. new byte[8], 255, 255, 255, 255, 0, 1, .. new byte[9], 1, .. new byte[14]]), "Linked subreport section attributes");
        if (fieldSelection) {
            RequireUnsetDetailReferences(wrapper, 14);
            return -1;
        }
        var condition = ReadDetailReference(wrapper);
        Require(condition.Name == "@Section_Visibility" && condition.Pool == 1, "Linked subreport visibility reference");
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

    private void ValidateLinkedObject(CrystalRecordReader format, CrystalRecordReader border, ReportBandKind band, bool fieldSelection) {
        Require(MatchesGrowingChildFormat(format.ReadRecord(0x00fc, Schema), band, fieldSelection), "Linked child object format");
        RequireUnsetDetailReferences(format, 14);
        border.ReadRecord(0x00ec, Schema);
        RequireUnsetDetailReferences(border, 11);
    }

    internal static bool MatchesGrowingChildFormat(CrystalRecordReader properties, ReportBandKind band, bool fieldSelection = false) =>
        properties.Consume([0, 1, 1, 6, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0,
            1, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 6, .. new byte[band == ReportBandKind.Detail ? 8 : 6]])
        && (fieldSelection ? properties.Matches([0, 1, 0, 0, 0, 1, 0, 0, 0, 11, .. System.Text.Encoding.ASCII.GetBytes("Fit to box"), 0])
            : properties.Remaining == 0);

    private void RequireUnsetDetailReferences(CrystalRecordReader wrapper, int count) {
        for (int i = 0; i < count; i++) {
            Require(ReadDetailReference(wrapper) == (string.Empty, 0, 0xffff), "Additional detail subreport formatting");
        }
        Require(wrapper.Remaining == 0, "Detail subreport format boundary");
    }

    private ReportExpression ReadLinkedFormula(int ordinal, ReportBandKind band, bool suppress) {
        if (_linkedExpressions.TryGetValue((ordinal, suppress), out var known)) return known;
        Require(ordinal < _formulas.Count, "Unresolved linked formula declaration");
        var declaration = _formulas[ordinal];
        var formula = _formulaBodies[ordinal];
        Require(suppress
            ? declaration.Name == "Section_Visibility" && (int)declaration.Type == 8
                && formula.Metadata.Matches([0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2])
            : declaration.Type == CrystalSavedFieldType.String
                && formula.Metadata.Matches([0, 3, 0, 0, 0, 1, 0, 0, 0, 0, 6]), "Linked formula value metadata");
        int dependencies = formula.Body.ReadUInt16();
        Require(dependencies == 1 || (dependencies == 2 && suppress && band == ReportBandKind.Detail),
            "Linked formula dependency count");
        var fields = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < dependencies; i++) {
            var field = ReadDetailReference(formula.Body);
            Require(field.Pool == 0 && fields.Add(field.Name), "Linked formula dependency");
            AddParentField(field.Name, field.Ordinal, acceptsNumber: suppress);
        }
        string source = formula.Body.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters, allowFormulaWhitespace: true);
        Require(ReadLinkedFormulaAttributes(formula.Body, suppress, band)
            && formula.Wrapper.Matches([0, 0, 0, 0]), "Linked formula attributes");
        var unused = new HashSet<string>(fields, StringComparer.Ordinal);
        var expression = CrystalLinkedRowExpression.Parse(declaration.Name, source, AcceptField, band, suppress);
        Require(unused.Count == 0, "Unused linked formula dependency");
        _linkedExpressions.Add((ordinal, suppress), expression);
        return expression;

        bool AcceptField(string name) {
            if (!fields.Contains(name)) return false;
            unused.Remove(name);
            return true;
        }
    }

    private static bool ReadLinkedFormulaAttributes(CrystalRecordReader body, bool suppress, ReportBandKind band) {
        if (body.Remaining != 20 || !body.Consume(suppress ? [6, 22, 0, 1] : [0, 0, 0, 1])
            || !body.Consume(new byte[13])) return false;
        int fieldEvaluation = body.ReadNarrow();
        return (fieldEvaluation == 0 || (fieldEvaluation == 1 && band == ReportBandKind.Detail)) && body.Matches([0, 0]);
    }

    private (string Name, int Pool, int Ordinal) ReadDetailReference(CrystalRecordReader value) =>
        (ReadName(value), value.ReadNarrow(), value.ReadUInt16());

    private void AddParentField(string name, int ordinal, bool acceptsNumber = false) {
        Require(ordinal < _fields.Count && (_fields[ordinal].Type == CrystalSavedFieldType.Int32
            || (acceptsNumber && _fields[ordinal].Type == CrystalSavedFieldType.Number)), "Linked parent field value type");
        string declaration = _fields[ordinal].Name;
        Require(declaration.Length != 0 && name.Length > declaration.Length + 1
            && name.EndsWith("." + declaration, StringComparison.Ordinal), "Linked parent field reference");
        if (_parentFields.TryGetValue(ordinal, out string? known)) {
            Require(known == name, "Conflicting linked parent field qualifier");
        } else {
            _parentFields.Add(ordinal, name);
        }
    }

    private ReportDataset CreateParentDataset() {
        var mappings = new Dictionary<string, string>(StringComparer.Ordinal);
        var types = new Dictionary<string, Type>(StringComparer.Ordinal);
        foreach (var field in _parentFields.OrderBy(pair => pair.Key)) {
            Require(!mappings.ContainsKey(field.Value), "Repeated linked parent field name");
            mappings.Add(field.Value, field.Value);
            types.Add(field.Value, _fields[field.Key].Type == CrystalSavedFieldType.Int32 ? typeof(int) : typeof(double));
        }
        return new ReportDataset(CrystalLayoutReader.DatasetName, new ReadOnlyDictionary<string, string>(mappings),
            new ReadOnlyDictionary<string, Type>(types));
    }

    private sealed record NativeFormula(CrystalRecordReader Body, CrystalRecordReader Metadata, CrystalRecordReader Wrapper);
}
