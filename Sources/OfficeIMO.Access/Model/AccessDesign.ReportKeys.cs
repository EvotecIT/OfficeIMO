namespace OfficeIMO.Access {
    public sealed partial class AccessDesign {
        internal sealed record ReportKey(AccessColumn Column, string? Output = null);

        internal ReportKey? OrderField { get; private set; }
        internal string OutputName(ReportKey field) => field.Output ?? OutputName(field.Column);
        private AccessDataType OutputType(ReportKey field) =>
            field.Output == null ? OutputType(field.Column) : _projection!.Resolve(field.Output).Type;

        private ReportKey QueryKey(string outputName) {
            if (_projection == null) throw new InvalidOperationException("Bind a saved query before choosing an output name.");
            var output = _projection.Resolve(outputName);
            return new ReportKey(output.Column, output.Name);
        }

        private bool SupportsKey(ReportKey field) {
            var type = OutputType(field);
            return IsReportKey(type) || type == AccessDataType.ShortText && field.Column.HasGeneralLegacySort && !field.Column.IsCalculated;
        }

        private static bool IsReportKey(AccessDataType type) => type is AccessDataType.Byte or AccessDataType.Int16
            or AccessDataType.Int32 or AccessDataType.AutoNumber or AccessDataType.Single or AccessDataType.Double
            or AccessDataType.DateTime or AccessDataType.Currency;

        private static bool SupportsReportKey(AccessColumn field) => IsReportKey(field.DataType) ||
            (field.DataType == AccessDataType.ShortText && field.HasGeneralLegacySort && !field.IsCalculated);

        /// <summary>Orders details by an ascending integer, Single, Double, Date/Time, Currency or General Legacy Short Text field.</summary>
        public AccessDesign OrderBy(AccessColumn field) =>
            OrderBy(new ReportKey(field ?? throw new ArgumentNullException(nameof(field))));

        /// <summary>Orders detail rows by a named output of the bound saved query, ascending within each group.</summary>
        public AccessDesign OrderBy(string outputName) => OrderBy(QueryKey(outputName));

        private AccessDesign OrderBy(ReportKey field) {
            field.Column.EnsureAttached();
            if (OrderField != null) throw new InvalidOperationException("Only one detail sort field is supported.");
            if (GroupField != null && OutputName(field).Equals(OutputName(GroupField), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Choose a field distinct from the group key.", nameof(field));
            if (!SupportsKey(field)) throw new ArgumentException("Order by an integer, Single, Double, Date/Time, Currency or General Legacy Short Text field.", nameof(field));
            if (field.Output == null) UseField(field.Column);
            OrderField = field;
            return this;
        }

        /// <summary>Removes the detail sort field without changing grouping or the record source.</summary>
        public AccessDesign RemoveOrdering() {
            if (OrderField == null) throw new InvalidOperationException("The layout has no detail ordering.");
            OrderField = null;
            return this;
        }

        internal ReportKey? GroupField { get; private set; }
        internal int GroupHeaderHeight { get; private set; }
        internal AccessGroupKeepTogether KeepTogether { get; private set; }
        internal int? GroupFooterHeight { get; private set; }

#pragma warning disable RS0026 // A table column and a query output name select different grouping sources.
        /// <summary>Groups a report by integer, Single, Double, Date/Time, Currency or General Legacy Short Text values with a header and optional footer.</summary>
        public AccessDesign GroupBy(AccessColumn field, OfficeLength headerHeight, OfficeLength? footerHeight = null,
            AccessGroupKeepTogether keepTogether = AccessGroupKeepTogether.None) =>
            GroupBy(field, AccessTwips.From(headerHeight, nameof(headerHeight)), AccessTwips.From(footerHeight, nameof(footerHeight)), keepTogether);

        internal AccessDesign GroupBy(AccessColumn field, int headerHeight, int? footerHeight = null,
            AccessGroupKeepTogether keepTogether = AccessGroupKeepTogether.None) =>
            GroupBy(new ReportKey(field ?? throw new ArgumentNullException(nameof(field))), headerHeight, footerHeight, keepTogether);

        /// <summary>Groups a report by a named output of the bound saved query.</summary>
        public AccessDesign GroupBy(string outputName, OfficeLength headerHeight, OfficeLength? footerHeight = null,
            AccessGroupKeepTogether keepTogether = AccessGroupKeepTogether.None) =>
            GroupBy(outputName, AccessTwips.From(headerHeight, nameof(headerHeight)), AccessTwips.From(footerHeight, nameof(footerHeight)), keepTogether);

        internal AccessDesign GroupBy(string outputName, int headerHeight, int? footerHeight = null,
            AccessGroupKeepTogether keepTogether = AccessGroupKeepTogether.None) =>
            GroupBy(QueryKey(outputName), headerHeight, footerHeight, keepTogether);
#pragma warning restore RS0026

        private AccessDesign GroupBy(ReportKey field, int headerHeight, int? footerHeight, AccessGroupKeepTogether keepTogether) {
            if (keepTogether is < AccessGroupKeepTogether.None or > AccessGroupKeepTogether.WithFirstDetail)
                throw new ArgumentOutOfRangeException(nameof(keepTogether));
            field.Column.EnsureAttached();
            if (headerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(headerHeight));
            if (footerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(footerHeight));
            if (GroupField != null) throw new InvalidOperationException("Only one group level is supported.");
            if (OrderField != null && OutputName(field).Equals(OutputName(OrderField), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Choose a field distinct from the detail sort field.", nameof(field));
            if (!SupportsKey(field)) throw new NotSupportedException("Group by an integer, Single, Double, Date/Time, Currency or General Legacy Short Text field.");
            if (field.Output == null) UseField(field.Column);
            KeepTogether = keepTogether;
            GroupField = field;
            GroupHeaderHeight = headerHeight;
            GroupFooterHeight = footerHeight;
            return this;
        }

        /// <summary>Removes the grouping level, its header and footer and their controls. The record source is retained.</summary>
        public AccessDesign RemoveGrouping() {
            if (GroupField == null) throw new InvalidOperationException("The layout has no group.");
            RemoveSectionControls(AccessSection.GroupHeader, AccessSection.GroupFooter);
            GroupField = null;
            GroupHeaderHeight = 0;
            GroupFooterHeight = null;
            KeepTogether = AccessGroupKeepTogether.None;
            return this;
        }
    }
}
