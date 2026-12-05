namespace OfficeIMO.Excel;

/// <summary>A group of worksheet sparklines sharing display settings.</summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed class ExcelSparklineGroup {
    private ExcelSparklineType _type;

    internal ExcelSparklineGroup(ExcelSheet sheet, ExcelSparklineType type) {
        Sheet = sheet;
        _type = type;
    }

    internal int GroupIndex { get; private set; }
    internal OfficeIMO.OpenXml.Internal.OfficeXmlNode Group { get; set; }
    internal ExcelSparklineType LastKnownType => _type;

    internal void RememberPosition(int index, ExcelSparklineType type) {
        GroupIndex = index;
        _type = type;
    }

    /// <summary>Gets the worksheet containing the sparklines.</summary>
    public ExcelSheet Sheet { get; }

    /// <summary>Gets or sets the rendering type for every sparkline in the group.</summary>
    public ExcelSparklineType Type {
        get => Sheet.ReadSparklineGroupType(this, _type);
        set {
            Sheet.EditSparklineGroupType(this, ExcelSheet.SparklineTypeName(value));
            _type = value;
        }
    }
}
