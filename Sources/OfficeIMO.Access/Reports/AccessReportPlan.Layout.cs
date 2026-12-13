using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private readonly Dictionary<AccessSection, AccessDesignerNode> _sections = new();
        private readonly Dictionary<string, AccessExpression> _expressions = new(StringComparer.OrdinalIgnoreCase);

        private readonly AccessPreviewOptions _options;
        private readonly Func<AccessReportPageSettings> _storedSettings;
        private readonly (OfficeFontInfo? Font, OfficeColor? Color) _labelStyle;

        internal AccessReportPlan(AccessDesigner report, AccessPreviewOptions options, CancellationToken cancellation) {
            var layout = AccessDesignReader.ReadForEvaluation(report, _sections, options.Mode, cancellation);
            Definition = report.Definition!;
            _options = options;
            _storedSettings = () => report.ReadPageSettings();
            _labelStyle = AccessDesigner.ReadLabelStyle(Definition);
            RecordSource = layout.RecordSource!;
            IsQuery = layout.Query != null;
            GroupField = layout.GroupField == null ? null : layout.OutputName(layout.GroupField);
            KeepTogether = layout.KeepTogether;
            KeepDetailTogether = layout.DetailKeptTogether;
            OrderField = layout.OrderField == null ? null : layout.OutputName(layout.OrderField);
            RequiredFields = new System.Collections.ObjectModel.ReadOnlyDictionary<string, AccessDataType>(layout.RequiredFields());
            foreach (var control in layout.Controls) {
                if (control.Expression == null) continue;
                _expressions.Add(control.Name, control.Expression);
                if (control.Section is AccessSection.PageHeader or AccessSection.PageFooter &&
                    control.Expression.Fields.Contains("Pages", StringComparer.OrdinalIgnoreCase))
                    RequiresPageCount = true;
            }
        }
    }
}
