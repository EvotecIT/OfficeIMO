namespace OfficeIMO.Access {
    /// <summary>Page break policy for one report group.</summary>
    public enum AccessGroupKeepTogether {
        /// <summary>Allow a break after any section.</summary>
        None,
        /// <summary>Move the group to a fresh page if the complete group fits there.</summary>
        WholeGroup,
        /// <summary>Keep the heading with the first detail when both fit on a page.</summary>
        WithFirstDetail
    }

    /// <summary>Supported default views for a native form.</summary>
    public enum AccessFormView {
        /// <summary>Display one record at a time.</summary>
        Single,
        /// <summary>Repeat the Detail section for successive records.</summary>
        Continuous
    }

    /// <summary>Section that owns a control and its relative position.</summary>
    public enum AccessSection {
        /// <summary>Repeats for each record.</summary>
        Detail,
        /// <summary>Precedes the records of each report group.</summary>
        GroupHeader,
        /// <summary>Appears at the top of each report page.</summary>
        PageHeader,
        /// <summary>Appears at the bottom of each report page.</summary>
        PageFooter,
        /// <summary>Follows the records of each report group.</summary>
        GroupFooter,
        /// <summary>Appears once above the form records.</summary>
        FormHeader,
        /// <summary>Appears once below the form records.</summary>
        FormFooter,
        /// <summary>Appears once at the beginning of a report.</summary>
        ReportHeader,
        /// <summary>Appears once at the end of a report.</summary>
        ReportFooter
    }

    /// <summary>A form or report layout.</summary>
    public sealed partial class AccessDesign {
        internal readonly record struct Control(short Kind, string Name, string? Caption, AccessColumn? Field,
            int Left, int Top, int Width, int Height, AccessSection Section, AccessExpression? Expression, string? Output = null, byte[]? Bitmap = null);

        internal readonly List<Control> Controls = new();
        internal readonly HashSet<string> Removed = new(StringComparer.OrdinalIgnoreCase);

        internal bool DesktopForm { get; set; }
        internal readonly Dictionary<AccessSection, string[]> StoredTabOrders = new();
        internal readonly Dictionary<AccessSection, string[]> RequestedTabOrders = new();
        internal readonly Dictionary<string, (AccessColumn Key, AccessColumn Label)> ComboSources = new(StringComparer.OrdinalIgnoreCase);
        internal readonly Dictionary<string, AccessComboBoxLookup> PreviewLookups = new(StringComparer.OrdinalIgnoreCase);

        internal AccessTable? Source { get; private set; }
        internal AccessQueryDefinition? Query { get; private set; }
        internal string? RecordSource => Query?.Name ?? Source?.Name;
        private AccessRecordProjection? _projection;
        internal IEnumerable<string> OutputNames => _projection != null ? _projection.Outputs.Select(o => o.Name)
            : Source != null ? Source.Columns.Select(c => c.Name) : Array.Empty<string>();
        internal string OutputName(AccessColumn field) => _projection?.OutputName(field) ?? field.Name;
        private AccessDataType OutputType(AccessColumn field) => _projection?.OutputType(field) ?? field.DataType;
        internal AccessColumn? FindField(string name) => _projection != null ? _projection.Find(name) :
            Source?.Columns.SingleOrDefault(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

        /// <summary>Creates a layout with one Detail section. The default size is 6 by 2 inches.</summary>
        public AccessDesign(string caption, OfficeLength? width = null, OfficeLength? detailHeight = null)
            : this(caption, AccessTwips.From(width, nameof(width)) ?? 8640, AccessTwips.From(detailHeight, nameof(detailHeight)) ?? 2880) { }

        internal AccessDesign(string caption, int width, int detailHeight) {
            ValidateCaption(caption);
            if (width is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(width));
            if (detailHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(detailHeight));
            Caption = caption;
            WidthTwips = width;
            DetailHeightTwips = detailHeight;
        }

        /// <summary>Caption of the form or report.</summary>
        public string Caption { get; }
        internal int WidthTwips { get; }
        internal int DetailHeightTwips { get; }
        /// <summary>Form or report width.</summary>
        public OfficeLength Width => AccessTwips.Length(WidthTwips);
        /// <summary>Detail section height.</summary>
        public OfficeLength DetailHeight => AccessTwips.Length(DetailHeightTwips);

        internal AccessFormView? View { get; private set; }

        /// <summary>Sets the default form view. Omitting the setting keeps the native continuous view.</summary>
        public AccessDesign FormView(AccessFormView view) {
            if (view is not (AccessFormView.Single or AccessFormView.Continuous))
                throw new ArgumentOutOfRangeException(nameof(view));
            View = view;
            return this;
        }

        /// <summary>Sets the keyboard order of the form's Detail controls.</summary>
        public AccessDesign TabOrder(params string[] controlNames) => TabOrder(AccessSection.Detail, controlNames);

        /// <summary>Sets the keyboard order within one form section without changing drawing order.</summary>
        /// <remarks>List each keyboard input in the final section exactly once. Compact desktop Jet forms support Detail only.</remarks>
        public AccessDesign TabOrder(AccessSection section, params string[] controlNames) {
            if (section is not (AccessSection.Detail or AccessSection.FormHeader or AccessSection.FormFooter))
                throw new ArgumentOutOfRangeException(nameof(section));
            if (controlNames == null) throw new ArgumentNullException(nameof(controlNames));
            if (controlNames.Length > 754) throw new ArgumentException("Supply at most 754 inputs.", nameof(controlNames));
            foreach (var name in controlNames) ValidateName(name);
            RequestedTabOrders[section] = (string[])controlNames.Clone();
            return this;
        }

        /// <summary>Removes one named control from this layout. A missing name is an error.</summary>
        public AccessDesign RemoveControl(string name) {
            ValidateName(name);
            int index = Controls.FindIndex(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (index < 0) throw new ArgumentException("Choose an existing control.", nameof(name));
            Removed.Add(Controls[index].Name);
            if (Controls[index].Kind == 111) ComboSources.Remove(name);
            Controls.RemoveAt(index);
            return this;
        }

        /// <summary>Adds a static label to a section.</summary>
        public AccessDesign Label(string name, string caption, AccessBounds bounds, AccessSection section = AccessSection.Detail) {
            var (left, top, width, height) = bounds.ToTwips(nameof(bounds));
            return Label(name, caption, left, top, width, height, section);
        }

        internal AccessDesign Label(string name, string caption, int left, int top, int width, int height, AccessSection section = AccessSection.Detail) =>
            Add(100, name, caption, null, left, top, width, height, section);

        /// <summary>Adds a two-state check box bound to a Yes/No field.</summary>
        public AccessDesign CheckBox(string name, AccessColumn field, AccessBounds bounds, AccessSection section = AccessSection.Detail) {
            var (left, top, width, height) = bounds.ToTwips(nameof(bounds));
            return CheckBox(name, field, left, top, width, height, section);
        }

        internal AccessDesign CheckBox(string name, AccessColumn field, int left, int top, int width, int height,
            AccessSection section = AccessSection.Detail) {
            if (field == null) throw new ArgumentNullException(nameof(field));
            if (field.DataType != AccessDataType.Boolean) throw new ArgumentException("Bind a Yes/No field.", nameof(field));
            return Add(106, name, null, field, left, top, width, height, section);
        }

        internal static bool SupportsTextBox(AccessDataType type) => type == AccessDataType.ShortText || IsReportKey(type);

        /// <summary>Adds a two-column lookup to the Detail section of a local table form.</summary>
        /// <remarks>Bind an Int32 field to a local Int32 or AutoNumber key and Short Text label.
        /// New combo boxes follow existing inputs unless TabOrder specifies another order. The lookup is stored without executing SQL.</remarks>
        public AccessDesign ComboBox(string name, AccessColumn field, AccessColumn valueField, AccessColumn displayField, AccessBounds bounds) {
            var (left, top, width, height) = bounds.ToTwips(nameof(bounds));
            return ComboBox(name, field, valueField, displayField, left, top, width, height);
        }

        internal AccessDesign ComboBox(string name, AccessColumn field, AccessColumn valueField, AccessColumn displayField,
            int left, int top, int width, int height) {
            if (field == null) throw new ArgumentNullException(nameof(field));
            if (valueField == null) throw new ArgumentNullException(nameof(valueField));
            if (displayField == null) throw new ArgumentNullException(nameof(displayField));
            if (Query != null || (DesktopForm && Source == null))
                throw new NotSupportedException("Choose a form with a local table record source.");
            if ((Source != null && field.Table != Source) || field.DataType != AccessDataType.Int32)
                throw new ArgumentException("Bind an Int32 field from the form's local table.", nameof(field));
            AccessNativeDesigner.ComboSource(field.Document, valueField, displayField);
            Add(111, name, null, field, left, top, width, height, AccessSection.Detail);
            ComboSources.Add(name, (valueField, displayField));
            return this;
        }

        internal string ComboSql(string name) {
            var fields = ComboSources[name];
            return AccessNativeDesigner.ComboSource(Source!.Document, fields.Key, fields.Label);
        }

#pragma warning disable RS0026 // A table column and a query output name select different binding sources.
        /// <summary>Binds a text box to an integer, Single, Double, Short Text, Date/Time or Currency field in the record source.</summary>
        public AccessDesign TextBox(string name, AccessColumn field, AccessBounds bounds, AccessSection section = AccessSection.Detail) {
            var (left, top, width, height) = bounds.ToTwips(nameof(bounds));
            return TextBox(name, field, left, top, width, height, section);
        }

        internal AccessDesign TextBox(string name, AccessColumn field, int left, int top, int width, int height, AccessSection section = AccessSection.Detail) =>
            Add(109, name, null, field ?? throw new ArgumentNullException(nameof(field)), left, top, width, height, section);

        /// <summary>Binds to a named output of the saved query selected with Bind. Use the alias for an aggregate or calculation.</summary>
        public AccessDesign TextBox(string name, string outputName, AccessBounds bounds, AccessSection section = AccessSection.Detail) {
            var (left, top, width, height) = bounds.ToTwips(nameof(bounds));
            return TextBox(name, outputName, left, top, width, height, section);
        }

        internal AccessDesign TextBox(string name, string outputName, int left, int top, int width, int height,
            AccessSection section = AccessSection.Detail) {
            if (_projection == null) throw new InvalidOperationException("Bind a saved query before choosing an output name.");
            var output = _projection.Resolve(outputName);
            if (!SupportsTextBox(output.Type)) throw new NotSupportedException("Choose a query output supported by text boxes.");
            return Add(109, name, null, output.Column, left, top, width, height, section,
                outputName: output.Name);
        }
#pragma warning restore RS0026

        /// <summary>Adds a calculated text box in Detail, a form or page header or footer, or a group or report footer. Page sections can reference the one-based [Page] number and total [Pages].</summary>
        public AccessDesign CalculatedTextBox(string name, AccessExpression expression, AccessBounds bounds, AccessSection section = AccessSection.Detail) {
            var (left, top, width, height) = bounds.ToTwips(nameof(bounds));
            return CalculatedTextBox(name, expression, left, top, width, height, section);
        }

        internal AccessDesign CalculatedTextBox(string name, AccessExpression expression, int left, int top, int width, int height,
            AccessSection section = AccessSection.Detail) {
            ValidateCalculation(expression, section);
            return Add(109, name, null, null, left, top, width, height, section, expression);
        }

        internal static bool IsPageReference(string field) =>
            field.Equals("Page", StringComparison.OrdinalIgnoreCase) || field.Equals("Pages", StringComparison.OrdinalIgnoreCase);

        internal static void ValidateCalculation(AccessExpression expression, AccessSection section) {
            if (expression == null) throw new ArgumentNullException(nameof(expression));
            bool valid = section switch {
                AccessSection.Detail => !expression.HasAggregate,
                AccessSection.PageHeader or AccessSection.PageFooter => !expression.HasAggregate &&
                    expression.Fields.All(field => IsPageReference(field) && expression.AcceptsField(field, AccessDataType.Int32, true)),
                AccessSection.FormHeader or AccessSection.FormFooter => true,
                AccessSection.GroupFooter or AccessSection.ReportFooter => expression.HasAggregate && expression.Fields.Count == 0,
                _ => false
            };
            if (!valid) throw new NotSupportedException("Use row expressions in Detail, row or aggregate expressions in form sections, [Page] and [Pages] in page sections, and totals in group or report footers.");
            if (!expression.Source.StartsWith("=", StringComparison.Ordinal) || expression.Source.Any(char.IsControl))
                throw new ArgumentException("Use a single-line expression beginning with '='.", nameof(expression));
        }

        internal static AccessRecordProjection ResolveFields(AccessDocument document, string? name, bool requireQuery = false) {
            var table = document.Tables.SingleOrDefault(t => t.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            var query = document.Queries.SingleOrDefault(q => q.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (table != null && !table.IsLinked && query == null) {
                if (requireQuery) throw new InvalidOperationException("Bind the designer to a saved query before choosing an output name.");
                return new AccessRecordProjection(table.Columns);
            }
            if (table == null && query != null) return AccessNativeWriter.RequireRecordProjection(document, query);
            throw new NotSupportedException("Use a local table, single-table SELECT, grouped totals query, two-table join or multi-branch UNION as the record source.");
        }

        internal static void ValidateCalculationFields(AccessExpression expression, AccessRecordProjection fields, string name, AccessSection section) {
            if (section is AccessSection.PageHeader or AccessSection.PageFooter) {
                foreach (string field in expression.Fields)
                    if (fields.Find(field) != null)
                        throw new ArgumentException($"Alias the source field '{field}' before using [{field}] in a page section.");
                return;
            }
            foreach (string reference in expression.Fields.Concat(expression.AggregateFields)) {
                var column = fields.Find(reference);
                if (column == null) throw new ArgumentException($"Unknown field '{reference}' in {name}.");
                ValidateBindingName(reference);
                var type = fields.Resolve(reference).Type;
                if (!expression.AcceptsField(reference, type, SupportsReportKey(column)))
                    throw new NotSupportedException($"Unsupported use of {type} field '{reference}'. Check the field type required by the function or operator.");
            }
            foreach (var pair in expression.ComparedFields) {
                bool leftText = fields.Resolve(pair.Left).Type == AccessDataType.ShortText;
                bool rightText = fields.Resolve(pair.Right).Type == AccessDataType.ShortText;
                if (leftText != rightText) throw new NotSupportedException("Compare Short Text fields only with other Short Text fields or text literals.");
            }
        }

        /// <summary>Adds a command button without an event handler.</summary>
        public AccessDesign Button(string name, string caption, AccessBounds bounds, AccessSection section = AccessSection.Detail) {
            var (left, top, width, height) = bounds.ToTwips(nameof(bounds));
            return Button(name, caption, left, top, width, height, section);
        }

        internal AccessDesign Button(string name, string caption, int left, int top, int width, int height, AccessSection section = AccessSection.Detail) =>
            Add(104, name, caption, null, left, top, width, height, section);

        internal int ReportHeaderHeight { get; private set; }
        internal int ReportFooterHeight { get; private set; }

        /// <summary>Adds a report header and footer for labels and report totals.</summary>
        public AccessDesign ReportSections(OfficeLength headerHeight, OfficeLength footerHeight) =>
            ReportSections(AccessTwips.From(headerHeight, nameof(headerHeight)), AccessTwips.From(footerHeight, nameof(footerHeight)));

        internal AccessDesign ReportSections(int headerHeight, int footerHeight) {
            if (headerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(headerHeight));
            if (footerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(footerHeight));
            if (ReportHeaderHeight != 0) throw new InvalidOperationException("Report sections already exist.");
            ReportHeaderHeight = headerHeight;
            ReportFooterHeight = footerHeight;
            return this;
        }

        /// <summary>Removes the report header, footer and their controls.</summary>
        public AccessDesign RemoveReportSections() {
            if (ReportHeaderHeight == 0) throw new InvalidOperationException("The layout has no report sections.");
            RemoveSectionControls(AccessSection.ReportHeader, AccessSection.ReportFooter);
            ReportHeaderHeight = ReportFooterHeight = 0;
            return this;
        }

        internal int FormHeaderHeight { get; private set; }
        internal int FormFooterHeight { get; private set; }

        /// <summary>Adds a form header and footer for fixed controls, current record values and totals.</summary>
        public AccessDesign FormSections(OfficeLength headerHeight, OfficeLength footerHeight) =>
            FormSections(AccessTwips.From(headerHeight, nameof(headerHeight)), AccessTwips.From(footerHeight, nameof(footerHeight)));

        internal AccessDesign FormSections(int headerHeight, int footerHeight) {
            if (headerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(headerHeight));
            if (footerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(footerHeight));
            if (FormHeaderHeight != 0) throw new InvalidOperationException("Form sections already exist.");
            FormHeaderHeight = headerHeight;
            FormFooterHeight = footerHeight;
            return this;
        }

        /// <summary>Removes the form header, footer and their controls.</summary>
        public AccessDesign RemoveFormSections() {
            if (FormHeaderHeight == 0) throw new InvalidOperationException("The layout has no form sections.");
            RemoveSectionControls(AccessSection.FormHeader, AccessSection.FormFooter);
            foreach (var section in new[] { AccessSection.FormHeader, AccessSection.FormFooter }) {
                StoredTabOrders.Remove(section);
                RequestedTabOrders.Remove(section);
            }
            FormHeaderHeight = FormFooterHeight = 0;
            return this;
        }

        internal bool DetailKeptTogether { get; private set; }

        /// <summary>Move the entire Detail section to the next page when its remaining blank space would cross the footer.</summary>
        /// <remarks>Applies to fixed-height reports. Group page breaks are configured separately with GroupBy.</remarks>
        public AccessDesign KeepDetailTogether(bool enabled = true) {
            DetailKeptTogether = enabled;
            return this;
        }

        internal (int Left, int Top, int Right, int Bottom)? Margins { get; private set; }

        /// <summary>Stores single-column report margins without selecting paper or a printer.</summary>
        /// <remarks>Pass the sheet size to ReadPageSettings when paginating.</remarks>
        public AccessDesign PageMargins(OfficeLength left, OfficeLength top, OfficeLength right, OfficeLength bottom) =>
            PageMargins(AccessTwips.From(left, nameof(left)), AccessTwips.From(top, nameof(top)),
                AccessTwips.From(right, nameof(right)), AccessTwips.From(bottom, nameof(bottom)));

        /// <summary>Stores the same margin on all four sides.</summary>
        public AccessDesign PageMargins(OfficeLength margin) => PageMargins(margin, margin, margin, margin);

        internal AccessDesign PageMargins(int left, int top, int right, int bottom) {
            if (left is < 0 or > 31680) throw new ArgumentOutOfRangeException(nameof(left));
            if (top is < 0 or > 31680) throw new ArgumentOutOfRangeException(nameof(top));
            if (right is < 0 or > 31680) throw new ArgumentOutOfRangeException(nameof(right));
            if (bottom is < 0 or > 31680) throw new ArgumentOutOfRangeException(nameof(bottom));
            Margins = (left, top, right, bottom);
            return this;
        }

        internal int PageHeaderHeight { get; private set; }
        internal int PageFooterHeight { get; private set; }

        /// <summary>Adds a report page header and footer.</summary>
        public AccessDesign PageSections(OfficeLength headerHeight, OfficeLength footerHeight) =>
            PageSections(AccessTwips.From(headerHeight, nameof(headerHeight)), AccessTwips.From(footerHeight, nameof(footerHeight)));

        internal AccessDesign PageSections(int headerHeight, int footerHeight) {
            if (headerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(headerHeight));
            if (footerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(footerHeight));
            if (PageHeaderHeight != 0) throw new InvalidOperationException("Page sections already exist.");
            PageHeaderHeight = headerHeight;
            PageFooterHeight = footerHeight;
            return this;
        }

        /// <summary>Removes the paired page sections and all controls they contain.</summary>
        public AccessDesign RemovePageSections() {
            if (PageHeaderHeight == 0) throw new InvalidOperationException("The layout has no page sections.");
            RemoveSectionControls(AccessSection.PageHeader, AccessSection.PageFooter);
            PageHeaderHeight = PageFooterHeight = 0;
            return this;
        }

        private void RemoveSectionControls(AccessSection header, AccessSection footer) {
            for (int i = Controls.Count - 1; i >= 0; i--) {
                var control = Controls[i];
                if (control.Section != header && control.Section != footer) continue;
                Removed.Add(control.Name);
                Controls.RemoveAt(i);
            }
        }

        internal static void ValidateCaption(string caption) {
            if (string.IsNullOrEmpty(caption) || caption.Length > 255 || caption.IndexOf('\0') >= 0)
                throw new ArgumentException("Supply 1 to 255 text characters without nulls.", nameof(caption));
        }

        internal static void ValidateBindingName(string name) {
            // TypeInfo stores field names in ASCII. Spaces are literal in both
            // the field record and the matching Unicode designer properties.
            AccessNamedObject.ValidateName(name);
            if (name[0] == ' ' || name[name.Length - 1] == ' ' || name.Any(c => c != ' ' && !NameCharacter(c)))
                throw new ArgumentException("Use letters A-Z, digits, underscores and internal spaces.", nameof(name));
        }

        private static bool NameCharacter(char c) =>
            c is >= 'A' and <= 'Z' or >= 'a' and <= 'z' or >= '0' and <= '9' or '_';

        internal static void ValidateName(string name) {
            AccessNamedObject.ValidateName(name);
            if (name.Any(c => !NameCharacter(c)))
                throw new ArgumentException("Use letters A-Z, digits and underscores.", nameof(name));
        }

        private AccessDesign Add(short kind, string name, string? caption, AccessColumn? field,
            int left, int top, int width, int height, AccessSection section, AccessExpression? expression = null, string? outputName = null, byte[]? bitmap = null) {
            int sectionHeight = section switch {
                AccessSection.Detail => DetailHeightTwips,
                AccessSection.ReportHeader when ReportHeaderHeight > 0 => ReportHeaderHeight,
                AccessSection.ReportFooter when ReportFooterHeight > 0 => ReportFooterHeight,
                AccessSection.ReportHeader or AccessSection.ReportFooter => throw new InvalidOperationException("Call ReportSections before adding report controls."),
                AccessSection.FormHeader when FormHeaderHeight > 0 => FormHeaderHeight,
                AccessSection.FormFooter when FormFooterHeight > 0 => FormFooterHeight,
                AccessSection.FormHeader or AccessSection.FormFooter => throw new InvalidOperationException("Call FormSections before adding form controls."),
                AccessSection.PageHeader when PageHeaderHeight > 0 => PageHeaderHeight,
                AccessSection.PageFooter when PageFooterHeight > 0 => PageFooterHeight,
                AccessSection.PageHeader or AccessSection.PageFooter => throw new InvalidOperationException("Call PageSections before adding page controls."),
                AccessSection.GroupFooter when GroupFooterHeight is int heightInTwips => heightInTwips,
                AccessSection.GroupFooter => throw new InvalidOperationException("Specify footerHeight in GroupBy before adding group footer controls."),
                AccessSection.GroupHeader when GroupField != null => GroupHeaderHeight,
                AccessSection.GroupHeader => throw new InvalidOperationException("Call GroupBy before adding group header controls."),
                _ => throw new ArgumentOutOfRangeException(nameof(section))
            };
            if (section == AccessSection.ReportHeader && kind is not (100 or 103) ||
                section == AccessSection.ReportFooter && kind is not (100 or 103) && expression == null)
                throw new NotSupportedException("Use labels or embedded images in report sections and aggregate text boxes in the report footer.");
            if (section is AccessSection.PageHeader or AccessSection.PageFooter && kind is not (100 or 103) && expression == null)
                throw new NotSupportedException("Page sections support labels, embedded images and page expressions.");
            ValidateName(name);
            if (name.Equals("Detail", StringComparison.OrdinalIgnoreCase) || Controls.Any(c => name.Equals(c.Name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose a unique control name.", nameof(name));
            if (Controls.Count >= 754) throw new NotSupportedException("The designer control limit was reached.");
            ValidateBounds(WidthTwips, sectionHeight, left, top, width, height);
            if (kind is not (103 or 106 or 109 or 111)) ValidateCaption(caption!);
            if (field != null) {
                field.EnsureAttached();
                if (outputName == null) UseField(field);
            }
            Controls.Add(new Control(kind, name, caption, field, left, top, width, height, section, expression, outputName, bitmap));
            return this;
        }

        internal static void ValidateBounds(int sectionWidth, int sectionHeight, int left, int top, int width, int height) {
            if (left < 0 || left >= sectionWidth) throw new ArgumentOutOfRangeException(nameof(left));
            if (top < 0 || top >= sectionHeight) throw new ArgumentOutOfRangeException(nameof(top));
            if (width < 1 || width > sectionWidth - left) throw new ArgumentOutOfRangeException(nameof(width));
            if (height < 1 || height > sectionHeight - top) throw new ArgumentOutOfRangeException(nameof(height));
        }

        internal Dictionary<string, AccessDataType> RequiredFields() {
            var fields = new Dictionary<string, AccessDataType>(StringComparer.OrdinalIgnoreCase);
            if (GroupField != null) fields[OutputName(GroupField)] = OutputType(GroupField);
            if (OrderField != null) fields[OutputName(OrderField)] = OutputType(OrderField);
            foreach (var control in Controls) {
                if (control.Output != null) fields[control.Output] = _projection!.Resolve(control.Output).Type;
                else if (control.Field != null) fields[OutputName(control.Field)] = OutputType(control.Field);
                if (control.Expression is not AccessExpression expression || control.Section is AccessSection.PageHeader or AccessSection.PageFooter) continue;
                foreach (string reference in expression.Fields.Concat(expression.AggregateFields))
                    fields[reference] = _projection?.Resolve(reference).Type ?? (FindField(reference) is AccessColumn column ? column.DataType :
                        throw new ArgumentException($"Unknown field [{reference}] in {control.Name}."));
            }
            return fields;
        }

        internal void Validate(AccessDocument document) {
            bool Reserved(string name) => name.Equals("Detail", StringComparison.OrdinalIgnoreCase)
                || (GroupFooterHeight.HasValue && name.Equals("GroupFooter1", StringComparison.OrdinalIgnoreCase))
                || (GroupField != null && name.Equals("GroupHeader0", StringComparison.OrdinalIgnoreCase))
                || (ReportHeaderHeight > 0 && (name.Equals("ReportHeader", StringComparison.OrdinalIgnoreCase)
                    || name.Equals("ReportFooter", StringComparison.OrdinalIgnoreCase)))
                || (FormHeaderHeight > 0 && (name.Equals("FormHeader", StringComparison.OrdinalIgnoreCase)
                    || name.Equals("FormFooter", StringComparison.OrdinalIgnoreCase)))
                || (PageHeaderHeight > 0 && (name.Equals("PageHeaderSection", StringComparison.OrdinalIgnoreCase)
                    || name.Equals("PageFooterSection", StringComparison.OrdinalIgnoreCase)));
            if (ComboSources.Count != 0 && Query != null)
                throw new NotSupportedException("Combo boxes require a local table record source.");
            if (Query != null) {
                Query.EnsureAttached();
                ValidateBindingName(Query.Name);
                if (Query.Document != document || !document.Queries.Contains(Query))
                    throw new ArgumentException("Bind to a saved query in this database.");
                var projection = AccessNativeWriter.RequireRecordProjection(document, Query);
                if (_projection == null || !projection.Matches(_projection))
                    throw new InvalidOperationException("The saved query projection changed. Rebuild the design.");
            }
            if (Controls.Any(c => Reserved(c.Name)) || OutputNames.Any(Reserved))
                throw new ArgumentException("Control and field names must differ from section names.");
            if (Source == null) {
                if (Controls.Any(c => c.Expression != null)) throw new InvalidOperationException("Bind a local table, SELECT, two-table join or UNION for calculated controls.");
                return;
            }
            Source.EnsureAttached();
            GroupField?.Column.EnsureAttached();
            OrderField?.Column.EnsureAttached();
            ValidateBindingName(Source.Name);
            if (Source.Document != document || !document.Tables.Contains(Source) || Source.IsLinked)
                throw new ArgumentException("Bind to a local table in this database.");
            var fields = _projection ?? new AccessRecordProjection(Source.Columns);
            foreach (string output in OutputNames) {
                ValidateBindingName(output);
                if (Controls.Any(c => c.Name.Equals(output, StringComparison.OrdinalIgnoreCase)))
                    throw new ArgumentException("Control names and record source fields must be distinct.");
            }
            foreach (var control in Controls) {
                if (control.Expression is AccessExpression expression) {
                    ValidateCalculationFields(expression, fields, control.Name, control.Section);
                    if (control.Section is AccessSection.PageHeader or AccessSection.PageFooter &&
                        Controls.Any(c => expression.Fields.Contains(c.Name, StringComparer.OrdinalIgnoreCase)))
                        throw new ArgumentException("Rename controls that conflict with page references.");
                }
                if (control.Field is not AccessColumn field) continue;
                field.EnsureAttached();
                var binding = control.Output == null ? fields.Resolve(field) : fields.Resolve(control.Output);
                if (binding.Column != field || control.Output != null && Query == null)
                    throw new InvalidOperationException("Rebuild controls that reference changed query outputs.");
                if (control.Kind == 106) {
                    if (binding.Type != AccessDataType.Boolean)
                        throw new NotSupportedException("Bind a Yes/No field from the record source.");
                    continue;
                }
                if (!SupportsTextBox(binding.Type))
                    throw new NotSupportedException("Bind an integer, Single, Double, Short Text, Date/Time or Currency field from the record source.");
            }
            if (GroupField != null && !SupportsKey(GroupField) || OrderField != null && !SupportsKey(OrderField))
                throw new NotSupportedException("Unsupported report key type or collation.");
        }
    }
}
