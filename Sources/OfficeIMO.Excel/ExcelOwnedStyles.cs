using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>A literal (<c>rgb</c>) or theme (<c>theme</c>) color as a SpreadsheetML color element carries it.</summary>
    internal readonly struct ExcelStyleColor {
        internal ExcelStyleColor(string attribute, string value) {
            Attribute = attribute;
            Value = value;
        }

        internal string Attribute { get; }
        internal string Value { get; }

        /// <summary>The native color the model writes for <paramref name="color"/>.</summary>
        internal static ExcelStyleColor From(OfficeColor color, OfficeTheme theme) {
            uint? index = OfficeIMO.OpenXml.Internal.OfficeOpenXmlThemeColorResolver.GetSpreadsheetThemeColorIndex(color.ThemeSlot);
            return index.HasValue
                ? new ExcelStyleColor("theme", index.Value.ToString(CultureInfo.InvariantCulture))
                : new ExcelStyleColor("rgb", color.Resolve(theme).ToArgbHex());
        }
    }

    internal enum ExcelStyleOperationKind : byte {
        Date,
        Bold,
        Italic,
        Underline,
        Strike,
        VerticalTextAlignment,
        ClearFontProperty,
        FontName,
        FontSize,
        FontColor,
        Fill,
        Border,
        NumberFormat,
        HorizontalAlignment,
        VerticalAlignment,
        WrapText,
        ShrinkToFit,
        TextRotation,
        Indent,
        Locked,
        FormulaHidden,
    }

    /// <summary>Applies style edits to a worksheet package that has not opened its workbook model.</summary>
    internal sealed class ExcelOwnedStyles {
        private readonly OfficeOpcEditablePackage _package;
        private readonly string _partName;
        private readonly ExcelStylesheet _stylesheet;
        private const int AppliedLimit = 65536;
        private readonly Dictionary<AppliedOperation, uint> _applied = new();

        private ExcelOwnedStyles(OfficeOpcEditablePackage package, string partName, ExcelStylesheet stylesheet) {
            _package = package;
            _partName = partName;
            _stylesheet = stylesheet;
        }

        internal bool Changed => _stylesheet.Changed;

        internal static ExcelOwnedStyles? Load(OfficeOpcEditablePackage package, string? partName) {
            if (partName == null) return null;
            using OfficePooledBytes content = package.ReadPart(partName, serializeParsedXml: true);
            // The stylesheet retains its source bytes for unchanged markup. The package read uses a rented buffer.
            var source = new byte[content.Length];
            Array.Copy(content.Array, source, content.Length);
            return new ExcelOwnedStyles(package, partName, ExcelStylesheet.Parse(source));
        }

        internal uint? Apply(uint baseStyle, ExcelStyleOperation operation) {
            if (_applied.TryGetValue(new AppliedOperation(baseStyle, operation), out uint known)) return known;
            uint? style = Derive(baseStyle, operation);
            // Changes past the shared bound are separate instances, which are not worth remembering without limit.
            if (style.HasValue && _applied.Count < AppliedLimit) _applied.Add(new AppliedOperation(baseStyle, operation), style.Value);
            return style;
        }

        // Equal changes are usually one shared instance, so what each derived is found without comparing its arguments.
        private readonly struct AppliedOperation : IEquatable<AppliedOperation> {
            private readonly uint _baseStyle;
            private readonly ExcelStyleOperation _operation;

            internal AppliedOperation(uint baseStyle, ExcelStyleOperation operation) {
                _baseStyle = baseStyle;
                _operation = operation;
            }

            public bool Equals(AppliedOperation other) => _baseStyle == other._baseStyle && ReferenceEquals(_operation, other._operation);
            public override bool Equals(object? obj) => obj is AppliedOperation other && Equals(other);
            public override int GetHashCode() => unchecked((int)(_baseStyle * 0x9E3779B1U)) ^ RuntimeHelpers.GetHashCode(_operation);
        }

        private uint? Derive(uint baseStyle, ExcelStyleOperation operation) {
            if (operation.Text != null) {
                try {
                    XmlConvert.VerifyXmlChars(operation.Text);
                } catch (XmlException) {
                    // Replay reports invalid input through the public cell operation, with its argument name.
                    return null;
                }
            }
            return _stylesheet.TryApplyDeferredCellStyle(baseStyle, operation);
        }

        internal void Write() {
            if (!Changed) return;
            byte[] content = _stylesheet.Write();
            _package.ReplacePart(_partName, content, content.Length);
        }
    }
}
