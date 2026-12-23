using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Options controlling dependency-free PowerPoint slide image export.
    /// </summary>
    /// <remarks>Slide sizes are measured in points; <see cref="OfficeImageExportOptions.Scale"/> 1 renders at 96 DPI.
    /// <see cref="OfficeOutputOptions.Culture"/> formats chart labels; null keeps them invariant. Other slide text is drawn as stored.</remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointImageExportOptions : OfficeImageExportOptions {
        /// <summary>Default maximum bytes read from one embedded image during export.</summary>
        public static int DefaultMaxEmbeddedImageBytes => 64 * 1024 * 1024;

        /// <summary>Default aggregate embedded-image bytes retained by one slide export.</summary>
        public static long DefaultMaxTotalEmbeddedImageBytes => 256L * 1024 * 1024;

        /// <summary>Default maximum nested group-shape depth.</summary>
        public static int DefaultMaxGroupShapeDepth => 32;

        /// <inheritdoc />
        protected override double LogicalUnitsPerInch => 72D;

        /// <summary>
        /// Slide parts drawn into the image. Defaults to <see cref="PowerPointSlideImageContent.Visible"/>: the background and
        /// every visible shape kind, without hidden shapes or hidden slides.
        /// </summary>
        public PowerPointSlideImageContent Content { get; set; } = PowerPointSlideImageContent.Visible;

        /// <summary>Maximum nested group-shape depth rendered into a shared visual snapshot. Zero skips group content; null removes the limit.</summary>
        public int? MaxGroupShapeDepth { get; set; } = DefaultMaxGroupShapeDepth;

        /// <summary>Maximum bytes read from one embedded image during export.</summary>
        public int MaxEmbeddedImageBytes { get; set; } = DefaultMaxEmbeddedImageBytes;

        /// <summary>Maximum aggregate embedded-image bytes retained by one slide export.</summary>
        public long MaxTotalEmbeddedImageBytes { get; set; } = DefaultMaxTotalEmbeddedImageBytes;

        /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
        public new PowerPointImageExportOptions Clone() => (PowerPointImageExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            PowerPointImageExportOptions target = CopyImageExportOptionsTo(new PowerPointImageExportOptions());
            target.Content = Content;
            target.MaxGroupShapeDepth = MaxGroupShapeDepth;
            target.MaxEmbeddedImageBytes = MaxEmbeddedImageBytes;
            target.MaxTotalEmbeddedImageBytes = MaxTotalEmbeddedImageBytes;
            return target;
        }

        /// <inheritdoc />
        internal override bool FormatsCultureValues => true;

        /// <inheritdoc />
        protected override void ValidateCore() {
            base.ValidateCore();
            if ((Content & ~PowerPointSlideImageContent.All) != 0) {
                throw new ArgumentOutOfRangeException(nameof(Content), Content, "Content contains undefined slide parts.");
            }
            if (MaxGroupShapeDepth.HasValue) ArgumentOutOfRangeException.ThrowIfNegative(MaxGroupShapeDepth.Value, nameof(MaxGroupShapeDepth));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEmbeddedImageBytes, nameof(MaxEmbeddedImageBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalEmbeddedImageBytes, nameof(MaxTotalEmbeddedImageBytes));
        }

        internal bool Includes(PowerPointSlideImageContent part) => (Content & part) == part;
    }

    /// <summary>Slide parts drawn by PowerPoint slide image export.</summary>
    [Flags]
    public enum PowerPointSlideImageContent {
        /// <summary>Nothing beyond the export background color.</summary>
        None = 0,
        /// <summary>The resolved slide, layout or master background.</summary>
        Background = 1,
        /// <summary>Pictures and media placeholders.</summary>
        Pictures = 2,
        /// <summary>Auto-shapes, connectors, OLE objects and unrecognised shapes.</summary>
        AutoShapes = 4,
        /// <summary>Supported SmartArt diagrams.</summary>
        SmartArt = 8,
        /// <summary>Text boxes.</summary>
        TextBoxes = 16,
        /// <summary>Tables.</summary>
        Tables = 32,
        /// <summary>Charts.</summary>
        Charts = 64,
        /// <summary>Shapes marked hidden on the slide.</summary>
        HiddenShapes = 128,
        /// <summary>
        /// Hidden slides, when a presentation exports all its slides. A slide that
        /// <see cref="OfficeImageExportOptions.PageSelector"/> names renders even when hidden, so this flag only
        /// applies without a selector.
        /// </summary>
        HiddenSlides = 256,
        /// <summary>Every shape kind, without the background or hidden content.</summary>
        Shapes = Pictures | AutoShapes | SmartArt | TextBoxes | Tables | Charts,
        /// <summary>The background and every visible shape kind (the default).</summary>
        Visible = Background | Shapes,
        /// <summary>Everything, including hidden shapes and hidden slides.</summary>
        All = Visible | HiddenShapes | HiddenSlides
    }
}
