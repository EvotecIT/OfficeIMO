using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    /// <summary>Settings for form previews and report layout. No setting runs events, macros or queries.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessPreviewOptions {
        /// <summary>Culture for numbers and dates. Default is the invariant culture.</summary>
        public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;
        /// <summary>Local time returned by Now and Date in expressions. Null uses the current time. A UTC value is rejected.</summary>
        public DateTime? AsOf { get; set; }
        /// <summary>Which stored designs are accepted. Default requires a layout without events.</summary>
        public AccessPreviewMode Mode { get; set; }
        /// <summary>Text font. Null uses the stored default, or Arial 8 on a report without one.</summary>
        public OfficeFontInfo? Font { get; set; }
        /// <summary>Display labels for form combo boxes. Without a lookup, a combo box shows its stored key. Not used by reports.</summary>
        public IReadOnlyList<AccessComboBoxLookup>? Lookups { get; set; }
        /// <summary>Zero-based record shown in the header and footer of a continuous form. Not used by reports.</summary>
        public int CurrentRecordIndex { get; set; }

        internal static AccessPreviewOptions Copy(AccessPreviewOptions? options) {
            options ??= new AccessPreviewOptions();
            return new AccessPreviewOptions {
                Culture = options.Culture ?? throw new ArgumentException("Choose a culture.", nameof(options)),
                AsOf = options.AsOf, Mode = options.Mode, Font = options.Font,
                Lookups = options.Lookups, CurrentRecordIndex = options.CurrentRecordIndex
            };
        }

        internal static AccessPreviewOptions ForReport(AccessPreviewOptions? options) {
            var copy = Copy(options);
            if (copy.Lookups != null || copy.CurrentRecordIndex != 0)
                throw new ArgumentException("Lookups and CurrentRecordIndex apply only to forms.", nameof(options));
            return copy;
        }

        internal AccessExpressionContext CreateContext() => new(Culture,
            AsOf is { Kind: not DateTimeKind.Local } time ? time : DateTime.SpecifyKind(AsOf ?? DateTime.Now, DateTimeKind.Unspecified));
    }
}
