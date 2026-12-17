using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointSlide {
    /// <summary>Adds an editable native table built from typed rows.</summary>
    /// <remarks>
    ///     <see cref="OfficeTableOptions.Name"/> becomes the graphic-frame name. Pass <see cref="PowerPointTableOptions"/> to
    ///     place and style the table. PowerPoint tables have no visible caption, so a non-null
    ///     <see cref="OfficeTableOptions.Caption"/> throws <see cref="NotSupportedException"/>.
    /// </remarks>
    public PowerPointTable AddTable<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(
        IEnumerable<T> rows, OfficeTableOptions? options = null) {
        OfficeIMO.Core.Internal.ObjectDataHelpers.ValidateTableAlignments(options);
        ValidateTableOptions(options);
        PowerPointTableOptions? placement = options as PowerPointTableOptions;
        var table = AddTable(rows, configure: projection => OfficeIMO.Core.Internal.ObjectDataHelpers.ConfigureTableProjection(projection, options),
            includeHeaderRow: options?.IncludeHeaderRow ?? true, placement?.Left, placement?.Top, placement?.Width, placement?.Height);
        ApplyTableOptions(table, options);
        ApplyTableAlignments(table, options);
        return table;
    }
}
