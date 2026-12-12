using OfficeIMO.GoogleWorkspace;

namespace OfficeIMO.Word.GoogleDocs {
    public sealed partial class GoogleDocsSaveOptions {
        /// <summary>Creates an independent copy of the mutable Google Docs export settings.</summary>
        public GoogleDocsSaveOptions Clone() => (GoogleDocsSaveOptions)CloneCore();

        /// <summary>The validated copy one export works on.</summary>
        internal static GoogleDocsSaveOptions CreateEffective(GoogleDocsSaveOptions? options) {
            GoogleDocsSaveOptions effective = options?.Clone() ?? new GoogleDocsSaveOptions();
            effective.Validate();
            return effective;
        }

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            if (Location == null || FidelityPolicy == null || UnsupportedFeatures == null || Tabs == null ||
                Replace == null || RasterFallbackImageOptions == null)
                throw new ArgumentException("Google Docs export option groups cannot be null.");
            var copy = new GoogleDocsSaveOptions {
                Title = Title,
                Location = new GoogleDriveFileLocation {
                    DriveId = Location.DriveId, FolderId = Location.FolderId,
                    ExistingFileId = Location.ExistingFileId, SharedDriveAware = Location.SharedDriveAware
                },
                FidelityPolicy = new GoogleWorkspaceFidelityPolicy { PreflightMode = FidelityPolicy.PreflightMode },
                UnsupportedFeatures = new GoogleDocsUnsupportedFeatureOptions {
                    FloatingContent = UnsupportedFeatures.FloatingContent, Charts = UnsupportedFeatures.Charts,
                    SmartArt = UnsupportedFeatures.SmartArt, ContentControls = UnsupportedFeatures.ContentControls,
                    EmbeddedObjects = UnsupportedFeatures.EmbeddedObjects, Watermarks = UnsupportedFeatures.Watermarks,
                    Comments = UnsupportedFeatures.Comments, Equations = UnsupportedFeatures.Equations
                },
                InlineImageMode = InlineImageMode,
                Tabs = new GoogleDocsTabOptions { Strategy = Tabs.Strategy, TabId = Tabs.TabId },
                Replace = new GoogleDocsReplaceOptions {
                    ConflictMode = Replace.ConflictMode, ExpectedRevisionId = Replace.ExpectedRevisionId
                },
                Comments = Comments,
                RasterFallbackImageOptions = RasterFallbackImageOptions.Clone()
            };
            foreach (string code in FidelityPolicy.AcceptedDiagnosticCodes) copy.FidelityPolicy.AcceptedDiagnosticCodes.Add(code);
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <summary>
        /// Rejects the local output settings: <see cref="Location"/> and the replace options pick the target, and
        /// <see cref="FidelityPolicy"/> decides what happens to unsupported content.
        /// </summary>
        protected override void ValidateCore() {
            RejectLocalOutputSettings("Google Docs export");
            if (Location == null || FidelityPolicy == null || UnsupportedFeatures == null || Tabs == null ||
                Replace == null || RasterFallbackImageOptions == null)
                throw new ArgumentException("Google Docs export option groups cannot be null.");
            RequireDefined(InlineImageMode, nameof(InlineImageMode));
            RequireDefined(Comments, nameof(Comments));
            RequireDefined(Tabs.Strategy, nameof(Tabs));
            RequireDefined(Replace.ConflictMode, nameof(Replace));
            RequireDefined(FidelityPolicy.PreflightMode, nameof(FidelityPolicy));
            foreach (UnsupportedFeatureMode mode in new[] {
                UnsupportedFeatures.FloatingContent, UnsupportedFeatures.Charts, UnsupportedFeatures.SmartArt, UnsupportedFeatures.ContentControls,
                UnsupportedFeatures.EmbeddedObjects, UnsupportedFeatures.Watermarks, UnsupportedFeatures.Comments, UnsupportedFeatures.Equations
            }) RequireDefined(mode, nameof(UnsupportedFeatures));
            // Tabs select content of the existing document only.
            if (Tabs.Strategy == GoogleDocsTabStrategy.SelectedTab && string.IsNullOrWhiteSpace(Tabs.TabId) && !string.IsNullOrWhiteSpace(Location.ExistingFileId))
                throw new ArgumentException("Tabs.TabId is required when SelectedTab is used.", nameof(Tabs));
            RasterFallbackImageOptions.Validate();
        }

        private static void RequireDefined<T>(T value, string name) where T : struct, Enum {
            if (!Enum.IsDefined(typeof(T), value)) throw new ArgumentOutOfRangeException(name, value, "The value is not a defined " + typeof(T).Name + ".");
        }
    }
}
