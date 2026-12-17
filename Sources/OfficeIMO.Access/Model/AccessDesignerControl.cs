using System.Collections;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    /// <summary>Type of a form or report control.</summary>
    public enum AccessControlKind {
        /// <summary>A control type without typed editing support. See the designer Definition for its stored properties.</summary>
        Other,
        /// <summary>Static label.</summary>
        Label,
        /// <summary>Embedded image.</summary>
        Image,
        /// <summary>Command button.</summary>
        Button,
        /// <summary>Check box.</summary>
        CheckBox,
        /// <summary>Text box.</summary>
        TextBox,
        /// <summary>Combo box.</summary>
        ComboBox
    }

    /// <summary>An existing control on a form or report. Setting a property updates the stored designer in place.</summary>
    /// <remarks>Each change keeps the other designer records intact. A stored layout that cannot be changed safely throws NotSupportedException and stays as it was.</remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessDesignerControl {
        private readonly AccessDesigner _designer;

        internal AccessDesignerControl(AccessDesigner designer, AccessSection section, AccessDesignerNode node) {
            _designer = designer;
            Section = section;
            Name = node.Name!;
            Kind = node.NativeKind switch {
                100 => AccessControlKind.Label,
                103 => AccessControlKind.Image,
                104 => AccessControlKind.Button,
                106 => AccessControlKind.CheckBox,
                109 => AccessControlKind.TextBox,
                111 => AccessControlKind.ComboBox,
                _ => AccessControlKind.Other
            };
        }

        private AccessDesignerNode Node => AccessDesignerControlCollection.Read(_designer)
            .FirstOrDefault(item => item.Node.Name!.Equals(Name, StringComparison.OrdinalIgnoreCase)).Node
            ?? throw new InvalidOperationException($"The designer no longer has a control named '{Name}'.");

        /// <summary>Control name.</summary>
        public string Name { get; }
        /// <summary>Control type.</summary>
        public AccessControlKind Kind { get; }
        /// <summary>Section that contains the control.</summary>
        public AccessSection Section { get; }

        /// <summary>Text of a label or button, or null for other controls.</summary>
        public string? Caption {
            get => Node.Caption;
            set => _designer.Document.EditCaption(_designer, Name, value ?? throw new ArgumentNullException(nameof(value)), default);
        }

        /// <summary>Position and size within the section. An embedded image can move but keeps its size.</summary>
        public AccessBounds Bounds {
            get {
                var node = Node;
                return new AccessBounds(AccessTwips.Length(node.LeftTwips.GetValueOrDefault()), AccessTwips.Length(node.LayoutTop),
                    AccessTwips.Length(node.WidthTwips.GetValueOrDefault()), AccessTwips.Length(node.HeightTwips.GetValueOrDefault()));
            }
            set {
                var (left, top, width, height) = value.ToTwips(nameof(value));
                var edit = _designer.GeometryEdit;
                _designer.Document.EditGeometry(_designer, "designer.bounds", (bytes, delta, limit) =>
                    AccessNativeDesigner.SetControlBounds(bytes, Name, left, top, width, height, limit, default,
                        edit, delta, _designer.Document.Profile), default, edit);
            }
        }

        /// <summary>Bound field name or expression, or null for a static control.</summary>
        public string? ControlSource => Node.ControlSource;

        /// <summary>Calculation of a text box in Detail, a form or page section, or a report or group footer. Null when the control shows a field or static text.</summary>
        public AccessExpression? Expression {
            get => Node.ControlSource is string source && source.StartsWith("=", StringComparison.Ordinal) ? AccessExpression.Parse(source) : null;
            set => _designer.Document.EditTextBoxExpression(_designer, Name, value ?? throw new ArgumentNullException(nameof(value)), default);
        }

        /// <summary>Binds this text box to a field of the form or report's local record source.</summary>
        public void Bind(AccessColumn field) =>
            _designer.Document.BindTextBox(_designer, Name, field ?? throw new ArgumentNullException(nameof(field)), null, default);

        /// <summary>Binds this text box to a named output of the saved query behind the form or report.</summary>
        public void Bind(string outputName) {
            if (string.IsNullOrWhiteSpace(outputName)) throw new ArgumentException("Supply the saved query output name.", nameof(outputName));
            _designer.Document.BindTextBox(_designer, Name, null, outputName, default);
        }

        /// <summary>Changes the two-column lookup of a table-bound form combo box without changing its bound field.</summary>
        /// <remarks>Choose a local Int32 or AutoNumber key and a Short Text display field from the same table. The row source is stored without running a query.</remarks>
        public void SetLookup(AccessColumn valueField, AccessColumn displayField) =>
            _designer.Document.EditComboBoxRowSource(_designer, Name, valueField ?? throw new ArgumentNullException(nameof(valueField)),
                displayField ?? throw new ArgumentNullException(nameof(displayField)), default);

        /// <summary>Replaces an embedded ACE 12 image with another of the same pixel size. Shared resources are not changed.</summary>
        public void ReplaceImage(OfficeRasterImage image) =>
            _designer.ReplaceEmbeddedImage(Name, image ?? throw new ArgumentNullException(nameof(image)));
    }

    /// <summary>Named controls of one form or report.</summary>
    public sealed class AccessDesignerControlCollection : IReadOnlyList<AccessDesignerControl> {
        private readonly AccessDesigner _designer;
        private readonly AccessDesignerControl[] _items;

        internal AccessDesignerControlCollection(AccessDesigner designer, AccessSection? section = null) {
            _designer = designer;
            _items = Read(designer).Where(item => section == null || item.Section == section)
                .Select(item => new AccessDesignerControl(designer, item.Section, item.Node)).ToArray();
        }

        internal static IEnumerable<(AccessSection Section, AccessDesignerNode Node)> Read(AccessDesigner designer) {
            foreach (var (section, node) in AccessDesignerSectionCollection.Read(designer))
                foreach (var control in node.DescendantsAndSelf())
                    if (control != node && !string.IsNullOrEmpty(control.Name)) yield return (section, control);
        }

        /// <summary>Control with the given name. Names are not case-sensitive.</summary>
        /// <exception cref="KeyNotFoundException">The form or report has no such control.</exception>
        public AccessDesignerControl this[string name] {
            get {
                if (name == null) throw new ArgumentNullException(nameof(name));
                return _items.FirstOrDefault(item => item.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                    ?? throw new KeyNotFoundException($"'{_designer.Name}' has no control named '{name}'.");
            }
        }

        /// <inheritdoc/>
        public AccessDesignerControl this[int index] => _items[index];
        /// <inheritdoc/>
        public int Count => _items.Length;
        /// <inheritdoc/>
        public IEnumerator<AccessDesignerControl> GetEnumerator() => ((IEnumerable<AccessDesignerControl>)_items).GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>An existing section of a form or report.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessDesignerSection {
        private readonly AccessDesigner _designer;
        internal AccessDesignerSection(AccessDesigner designer, AccessSection kind) {
            _designer = designer;
            Kind = kind;
        }

        /// <summary>Role of the section.</summary>
        public AccessSection Kind { get; }

        /// <summary>Section height. A new height must still fit every control.</summary>
        public OfficeLength Height {
            get => AccessDesignerSectionCollection.Read(_designer).First(item => item.Section == Kind).Node.Height ?? default;
            set => _designer.Resize(Kind, AccessTwips.Positive(value, nameof(value)));
        }

        /// <summary>Named controls in this section.</summary>
        public AccessDesignerControlCollection Controls => new(_designer, Kind);
    }

    /// <summary>Sections of one form or report.</summary>
    public sealed class AccessDesignerSectionCollection : IReadOnlyList<AccessDesignerSection> {
        private readonly AccessDesigner _designer;
        private readonly AccessDesignerSection[] _items;

        internal AccessDesignerSectionCollection(AccessDesigner designer) {
            _designer = designer;
            _items = Read(designer).Select(item => new AccessDesignerSection(designer, item.Section)).ToArray();
        }

        internal static IEnumerable<(AccessSection Section, AccessDesignerNode Node)> Read(AccessDesigner designer) {
            designer.EnsureAttached();
            if (designer.Definition is not { } root)
                throw new NotSupportedException($"The layout of '{designer.Name}' is not decoded. See its Diagnostics.");
            bool report = root.NativeKind == 151;
            foreach (var node in root.Children) {
                AccessSection? section = node.NativeKind switch {
                    152 => AccessSection.Detail,
                    153 => report ? AccessSection.ReportHeader : AccessSection.FormHeader,
                    154 => report ? AccessSection.ReportFooter : AccessSection.FormFooter,
                    155 => AccessSection.PageHeader,
                    156 => AccessSection.PageFooter,
                    157 => AccessSection.GroupHeader,
                    158 => AccessSection.GroupFooter,
                    _ => null
                };
                if (section.HasValue) yield return (section.Value, node);
            }
        }

        /// <summary>Section with the given role.</summary>
        /// <exception cref="KeyNotFoundException">The form or report has no such section.</exception>
        public AccessDesignerSection this[AccessSection kind] =>
            _items.FirstOrDefault(item => item.Kind == kind) ?? throw new KeyNotFoundException($"'{_designer.Name}' has no {kind} section.");

        // AccessSection converts to int, so positional access stays on the interface only.
        AccessDesignerSection IReadOnlyList<AccessDesignerSection>.this[int index] => _items[index];
        /// <inheritdoc/>
        public int Count => _items.Length;
        /// <inheritdoc/>
        public IEnumerator<AccessDesignerSection> GetEnumerator() => ((IEnumerable<AccessDesignerSection>)_items).GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
