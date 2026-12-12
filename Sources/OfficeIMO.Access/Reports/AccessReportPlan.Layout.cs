namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private readonly Dictionary<AccessSection, AccessDesignerNode> _sections = new();
        private readonly Dictionary<string, AccessExpression> _expressions = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, AccessDataType> _fields = new(StringComparer.OrdinalIgnoreCase);
        private readonly string[] _aggregates;

        internal AccessReportPlan(AccessDesigner report) {
            var layout = AccessDesignReader.ReadForEvaluation(report, _sections);
            Definition = report.Definition!;
            RecordSource = layout.Source!.Name;
            GroupField = layout.GroupField?.Name;
            if (layout.GroupField != null) _fields[layout.GroupField.Name] = layout.GroupField.DataType;
            foreach (var control in layout.Controls) {
                if (control.Field != null) _fields[control.Field.Name] = control.Field.DataType;
                if (control.Expression is not AccessExpression expression) continue;
                _expressions.Add(control.Name, expression);
                foreach (string reference in expression.Fields.Concat(expression.AggregateFields))
                    _fields[reference] = layout.Source.Columns[reference].DataType;
            }
            _aggregates = _expressions.Values.SelectMany(e => e.AggregateFields).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }
    }
}
