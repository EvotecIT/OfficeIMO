namespace OfficeIMO.Visio.Stencils {
    /// <summary>
    /// Describes a native connection point discovered from a stencil master.
    /// Coordinates are expressed in the stencil master's local coordinate space.
    /// </summary>
    public sealed class VisioStencilConnectionPoint {
        /// <summary>
        /// Initializes a new stencil connection point definition.
        /// </summary>
        /// <param name="x">X position in the master's local coordinate space.</param>
        /// <param name="y">Y position in the master's local coordinate space.</param>
        /// <param name="dirX">Directional X component.</param>
        /// <param name="dirY">Directional Y component.</param>
        /// <param name="sectionIndex">Original Visio Connection section row index, when present.</param>
        /// <param name="sourceWidth">Native master width used as the source coordinate space, when known.</param>
        /// <param name="sourceHeight">Native master height used as the source coordinate space, when known.</param>
        public VisioStencilConnectionPoint(OfficeLength x, OfficeLength y, double dirX, double dirY, int? sectionIndex = null, OfficeLength? sourceWidth = null, OfficeLength? sourceHeight = null)
            : this(x.ToInches(), y.ToInches(), dirX, dirY, sectionIndex, sourceWidth?.ToInches(), sourceHeight?.ToInches()) {
        }

        internal VisioStencilConnectionPoint(double x, double y, double dirX, double dirY, int? sectionIndex, double? sourceWidth, double? sourceHeight) {
            if (!IsFinite(x)) throw new ArgumentOutOfRangeException(nameof(x), "Connection point X must be finite.");
            if (!IsFinite(y)) throw new ArgumentOutOfRangeException(nameof(y), "Connection point Y must be finite.");
            if (!IsFinite(dirX)) throw new ArgumentOutOfRangeException(nameof(dirX), "Connection point DirX must be finite.");
            if (!IsFinite(dirY)) throw new ArgumentOutOfRangeException(nameof(dirY), "Connection point DirY must be finite.");
            if (sectionIndex.HasValue && sectionIndex.Value < 0) throw new ArgumentOutOfRangeException(nameof(sectionIndex), "Connection point section index must be zero or greater.");
            if (sourceWidth.HasValue && (!IsFinite(sourceWidth.Value) || sourceWidth.Value <= 0)) throw new ArgumentOutOfRangeException(nameof(sourceWidth), "Connection point source width must be positive and finite.");
            if (sourceHeight.HasValue && (!IsFinite(sourceHeight.Value) || sourceHeight.Value <= 0)) throw new ArgumentOutOfRangeException(nameof(sourceHeight), "Connection point source height must be positive and finite.");

            XInches = x;
            YInches = y;
            DirX = dirX;
            DirY = dirY;
            SectionIndex = sectionIndex;
            SourceWidthInches = sourceWidth;
            SourceHeightInches = sourceHeight;
        }

        /// <summary>Local X coordinate.</summary>
        public OfficeLength X => OfficeLength.Inches(XInches);

        internal double XInches { get; }

        /// <summary>Local Y coordinate.</summary>
        public OfficeLength Y => OfficeLength.Inches(YInches);

        internal double YInches { get; }

        /// <summary>Directional X component.</summary>
        public double DirX { get; }

        /// <summary>Directional Y component.</summary>
        public double DirY { get; }

        /// <summary>Original Visio Connection section row index, when present.</summary>
        public int? SectionIndex { get; }

        /// <summary>Native master width used as the source coordinate space, when known.</summary>
        public OfficeLength? SourceWidth => SourceWidthInches.HasValue ? OfficeLength.Inches(SourceWidthInches.Value) : null;

        internal double? SourceWidthInches { get; }

        /// <summary>Native master height used as the source coordinate space, when known.</summary>
        public OfficeLength? SourceHeight => SourceHeightInches.HasValue ? OfficeLength.Inches(SourceHeightInches.Value) : null;

        internal double? SourceHeightInches { get; }

        private static bool IsFinite(double value) {
            return !double.IsNaN(value) && !double.IsInfinity(value);
        }
    }
}
