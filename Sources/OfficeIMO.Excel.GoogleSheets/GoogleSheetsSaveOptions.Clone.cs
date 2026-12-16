using OfficeIMO.GoogleWorkspace;

namespace OfficeIMO.Excel.GoogleSheets {
    public sealed partial class GoogleSheetsSaveOptions {
        /// <summary>Creates an independent copy of the mutable export settings, retaining the progress observer.</summary>
        public GoogleSheetsSaveOptions Clone() => (GoogleSheetsSaveOptions)CloneCore();

        /// <summary>The validated copy one export works on.</summary>
        internal static GoogleSheetsSaveOptions CreateEffective(GoogleSheetsSaveOptions? options) {
            GoogleSheetsSaveOptions effective = options?.Clone() ?? new GoogleSheetsSaveOptions();
            effective.Validate();
            return effective;
        }

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            if (Location == null || FidelityPolicy == null || UnsupportedFeatures == null || Replace == null ||
                Formulas == null || Execution == null || Spreadsheet == null || Protection == null || Identity == null)
                throw new ArgumentException("Google Sheets export option groups cannot be null.");
            var copy = new GoogleSheetsSaveOptions {
                Title = Title,
                Location = new GoogleDriveFileLocation {
                    DriveId = Location.DriveId, FolderId = Location.FolderId,
                    ExistingFileId = Location.ExistingFileId, SharedDriveAware = Location.SharedDriveAware
                },
                FidelityPolicy = new GoogleWorkspaceFidelityPolicy { PreflightMode = FidelityPolicy.PreflightMode },
                UnsupportedFeatures = new GoogleSheetsUnsupportedFeatureOptions {
                    Charts = UnsupportedFeatures.Charts, PivotTables = UnsupportedFeatures.PivotTables,
                    PrintLayout = UnsupportedFeatures.PrintLayout
                },
                Replace = new GoogleSheetsReplaceOptions {
                    ConflictMode = Replace.ConflictMode, ExpectedDriveVersion = Replace.ExpectedDriveVersion
                },
                Formulas = new GoogleSheetsFormulaOptions {
                    UnsupportedFormulaMode = Formulas.UnsupportedFormulaMode,
                    TreatUnknownFunctionsAsUnsupported = Formulas.TreatUnknownFunctionsAsUnsupported
                },
                Execution = new GoogleSheetsExecutionOptions {
                    UseValuesBatchUpdate = Execution.UseValuesBatchUpdate,
                    MaxValueRangesPerRequest = Execution.MaxValueRangesPerRequest,
                    MaxStructuralRequestsPerBatch = Execution.MaxStructuralRequestsPerBatch, Progress = Execution.Progress
                },
                Spreadsheet = new GoogleSheetsSpreadsheetOptions {
                    Locale = Spreadsheet.Locale, TimeZone = Spreadsheet.TimeZone,
                    RecalculationInterval = Spreadsheet.RecalculationInterval
                },
                Protection = new GoogleSheetsProtectionOptions {
                    WarningOnly = Protection.WarningOnly, DomainUsersCanEdit = Protection.DomainUsersCanEdit
                },
                Identity = new GoogleSheetsIdentityOptions {
                    WriteDeveloperMetadata = Identity.WriteDeveloperMetadata, SourceKey = Identity.SourceKey,
                    SourceValue = Identity.SourceValue, SchemaKey = Identity.SchemaKey, SchemaValue = Identity.SchemaValue
                }
            };
            foreach (string code in FidelityPolicy.AcceptedDiagnosticCodes) copy.FidelityPolicy.AcceptedDiagnosticCodes.Add(code);
            foreach (var mapping in Formulas.FunctionMappings) copy.Formulas.FunctionMappings.Add(mapping.Key, mapping.Value);
            foreach (string editor in Protection.EditorEmailAddresses) copy.Protection.EditorEmailAddresses.Add(editor);
            foreach (var ranges in Protection.UnprotectedRangesBySheet)
                copy.Protection.UnprotectedRangesBySheet.Add(ranges.Key, new List<string>(ranges.Value));
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <summary>
        /// Rejects the local output settings: <see cref="Location"/> and the replace options pick the target, and
        /// <see cref="OfficeOutputOptions.LossPolicy"/>, <see cref="UnsupportedFeatures"/> and <see cref="FidelityPolicy"/> decide what happens to unsupported content.
        /// </summary>
        protected override void ValidateCore() {
            RejectLocalOutputSettings("Google Sheets export");
            if (Location == null || FidelityPolicy == null || UnsupportedFeatures == null || Replace == null ||
                Formulas == null || Execution == null || Spreadsheet == null || Protection == null || Identity == null)
                throw new ArgumentException("Google Sheets export option groups cannot be null.");
            if (Execution.MaxValueRangesPerRequest < 1)
                throw new ArgumentOutOfRangeException(nameof(Execution), "MaxValueRangesPerRequest must be positive.");
            if (Execution.MaxStructuralRequestsPerBatch < 1)
                throw new ArgumentOutOfRangeException(nameof(Execution), "MaxStructuralRequestsPerBatch must be positive.");
            RequireDefined(Formulas.UnsupportedFormulaMode, nameof(Formulas));
            RequireDefined(UnsupportedFeatures.Charts, nameof(UnsupportedFeatures));
            RequireDefined(UnsupportedFeatures.PivotTables, nameof(UnsupportedFeatures));
            RequireDefined(UnsupportedFeatures.PrintLayout, nameof(UnsupportedFeatures));
            RequireDefined(Spreadsheet.RecalculationInterval, nameof(Spreadsheet));
            RequireDefined(Replace.ConflictMode, nameof(Replace));
            RequireDefined(FidelityPolicy.PreflightMode, nameof(FidelityPolicy));
        }

        private static void RequireDefined<T>(T value, string name) where T : struct, Enum {
            if (!Enum.IsDefined(typeof(T), value)) throw new ArgumentOutOfRangeException(name, value, "The value is not a defined " + typeof(T).Name + ".");
        }
    }
}
