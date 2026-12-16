namespace OfficeIMO.Visio.Stencils {
    /// <summary>
    /// Options for creating an OfficeIMO-native stencil catalog from a Visio package.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioStencilPackageLoadOptions {
        /// <summary>Receives the report once for the completed catalog.</summary>
        public Action<OfficeConversionReport>? OnReport { get; set; }

        /// <summary>
        /// Gets or sets the catalog display name. Defaults to the package file name.
        /// </summary>
        public string? CatalogName { get; set; }

        /// <summary>
        /// Gets or sets the category assigned to loaded stencil shapes. Defaults to the catalog name.
        /// </summary>
        public string? Category { get; set; }

        /// <summary>
        /// Gets or sets a stable id prefix. Defaults to the normalized package file name.
        /// </summary>
        public string? IdPrefix { get; set; }

        /// <summary>
        /// Gets or sets optional master filters. Values may match the master NameU,
        /// display name, relationship id, numeric id, or normalized slug.
        /// </summary>
        public IEnumerable<string>? MasterNames { get; set; }

        /// <summary>
        /// Gets or sets whether unsupported masters should be included as generic generated masters.
        /// Defaults to false so package loading remains a learning/catalog step, not template ingestion.
        /// </summary>
        public bool IncludeUnsupportedMasters { get; set; }

        /// <summary>
        /// Gets or sets the source package license identifier or license notice.
        /// OfficeIMO records this caller-supplied value but does not infer licensing terms.
        /// </summary>
        public string? SourceLicense { get; set; }

        /// <summary>
        /// Gets or sets source attribution that must travel with catalog manifests.
        /// </summary>
        public string? SourceAttribution { get; set; }

        /// <summary>
        /// Gets or sets whether default stencil sizes should be learned from master shape dimensions when package master parts are available.
        /// Defaults to true.
        /// </summary>
        public bool LearnMasterDimensions { get; set; } = true;

        /// <summary>
        /// Gets or sets whether preview/icon image relationship metadata should be learned from master parts when available.
        /// Defaults to true.
        /// </summary>
        public bool ExtractPreviewImageMetadata { get; set; } = true;

        /// <summary>
        /// Gets or sets whether native master connection points should be learned from master parts when available.
        /// Defaults to true.
        /// </summary>
        public bool ExtractConnectionPointMetadata { get; set; } = true;

        /// <summary>
        /// Gets or sets the default stencil width used when a master's size is not learned. Defaults to 1.8 inches.
        /// </summary>
        public OfficeLength DefaultWidth { get => OfficeLength.Inches(DefaultWidthInches); set => DefaultWidthInches = value.ToInches(); }

        internal double DefaultWidthInches { get; set; } = 1.8;

        /// <summary>
        /// Gets or sets the default stencil height used when a master's size is not learned. Defaults to 0.9 inches.
        /// </summary>
        public OfficeLength DefaultHeight { get => OfficeLength.Inches(DefaultHeightInches); set => DefaultHeightInches = value.ToInches(); }

        internal double DefaultHeightInches { get; set; } = 0.9;
    }
}
