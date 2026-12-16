using System.Management.Automation;
using OfficeIMO;

namespace PSWriteOffice.Foundation;

/// <summary>Binds chart type names, accepting Column and Bar for the clustered column and bar charts.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
public sealed class OfficeChartTypeTransformationAttribute : ArgumentTransformationAttribute {
    /// <inheritdoc />
    public override object Transform(EngineIntrinsics engineIntrinsics, object inputData) {
        object? value = OfficeArgumentValue.Unwrap(inputData);
        if (value is string name) {
            if (string.Equals(name.Trim(), "Column", StringComparison.OrdinalIgnoreCase)) return OfficeChartType.ColumnClustered;
            if (string.Equals(name.Trim(), "Bar", StringComparison.OrdinalIgnoreCase)) return OfficeChartType.BarClustered;
        }
        return inputData;
    }
}
