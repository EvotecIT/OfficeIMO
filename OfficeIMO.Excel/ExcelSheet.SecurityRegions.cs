using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using System.Collections.ObjectModel;
using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>Excel error indicators that may be ignored for one or more cell regions.</summary>
    [Flags]
    public enum ExcelIgnoredErrorKind {
        /// <summary>No ignored error indicators.</summary>
        None = 0,
        /// <summary>Evaluated formula errors.</summary>
        EvaluationError = 1,
        /// <summary>References to empty cells.</summary>
        EmptyCellReference = 2,
        /// <summary>Numbers stored as text.</summary>
        NumberStoredAsText = 4,
        /// <summary>Inconsistent formulas across a range.</summary>
        FormulaRange = 8,
        /// <summary>Formula-specific warnings.</summary>
        Formula = 16,
        /// <summary>Two-digit text years.</summary>
        TwoDigitTextYear = 32,
        /// <summary>Unlocked formula cells.</summary>
        UnlockedFormula = 64,
        /// <summary>Values inconsistent with list data validation.</summary>
        ListDataValidation = 128,
        /// <summary>Calculated-column warnings.</summary>
        CalculatedColumn = 256
    }

    /// <summary>Format-neutral description of an allowed-edit range on a protected worksheet.</summary>
    public sealed class ExcelAllowedEditRangeInfo {
        internal ExcelAllowedEditRangeInfo(string name, IReadOnlyList<string> ranges, bool passwordProtected, string? securityDescriptor) {
            Name = name;
            Ranges = ranges;
            IsPasswordProtected = passwordProtected;
            SecurityDescriptor = securityDescriptor;
        }

        /// <summary>Unique worksheet-scoped name.</summary>
        public string Name { get; }

        /// <summary>Normalized A1 cells and ranges.</summary>
        public IReadOnlyList<string> Ranges { get; }

        /// <summary>Whether package metadata includes a password hash.</summary>
        public bool IsPasswordProtected { get; }

        /// <summary>Optional security descriptor used by Excel permission workflows.</summary>
        public string? SecurityDescriptor { get; }
    }

    /// <summary>Format-neutral description of ignored-error metadata.</summary>
    public sealed class ExcelIgnoredErrorRegionInfo {
        internal ExcelIgnoredErrorRegionInfo(IReadOnlyList<string> ranges, ExcelIgnoredErrorKind errors) {
            Ranges = ranges;
            Errors = errors;
        }

        /// <summary>Normalized A1 cells and ranges.</summary>
        public IReadOnlyList<string> Ranges { get; }

        /// <summary>Error indicators ignored in the regions.</summary>
        public ExcelIgnoredErrorKind Errors { get; }
    }

    public partial class ExcelSheet {
        private const int RegionNamespace = OfficeXmlNamespaces.SpreadsheetML;

        private const ExcelIgnoredErrorKind AllIgnoredErrorKinds =
            ExcelIgnoredErrorKind.EvaluationError
            | ExcelIgnoredErrorKind.EmptyCellReference
            | ExcelIgnoredErrorKind.NumberStoredAsText
            | ExcelIgnoredErrorKind.FormulaRange
            | ExcelIgnoredErrorKind.Formula
            | ExcelIgnoredErrorKind.TwoDigitTextYear
            | ExcelIgnoredErrorKind.UnlockedFormula
            | ExcelIgnoredErrorKind.ListDataValidation
            | ExcelIgnoredErrorKind.CalculatedColumn;

        /// <summary>Lists allowed-edit regions without exposing Open XML types.</summary>
        public IReadOnlyList<ExcelAllowedEditRangeInfo> GetAllowedEditRanges() {
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                var result = new List<ExcelAllowedEditRangeInfo>();
                OfficeXmlNode ranges = WorksheetGridRoot.Child(RegionNamespace, "protectedRanges");
                if (ranges.IsNone) return (IReadOnlyList<ExcelAllowedEditRangeInfo>)result;
                foreach (OfficeXmlNode range in ranges.Children(RegionNamespace, "protectedRange")) {
                    string? name = range.Attribute("name");
                    IReadOnlyList<string> references = ParseRegionReferences(range.Attribute("sqref"));
                    if (string.IsNullOrWhiteSpace(name) || references.Count == 0) continue;
                    result.Add(new ExcelAllowedEditRangeInfo(
                        name!,
                        references,
                        !string.IsNullOrWhiteSpace(range.Attribute("password"))
                            || !string.IsNullOrWhiteSpace(range.Attribute("hashValue")),
                        range.Attribute("securityDescriptor")));
                }
                return new ReadOnlyCollection<ExcelAllowedEditRangeInfo>(result);
            });
        }

        /// <summary>Adds or replaces a named allowed-edit region on a protected worksheet.</summary>
        public void SetAllowedEditRange(
            string name,
            IEnumerable<string> ranges,
            string? password = null,
            string? securityDescriptor = null) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentNullException(nameof(name));
            string normalizedName = name.Trim();
            ValidateAllowedEditRangeXmlText(normalizedName, nameof(name));
            if (!string.IsNullOrWhiteSpace(securityDescriptor)) {
                ValidateAllowedEditRangeXmlText(securityDescriptor!, nameof(securityDescriptor));
            }
            IReadOnlyList<string> normalized = NormalizeRegionReferences(ranges);

            WriteLock(() => {
                OfficeXmlNode worksheet = WorksheetGridRoot;
                if (worksheet.Child(RegionNamespace, "sheetProtection").IsNone) {
                    throw new InvalidOperationException("Allowed-edit ranges require worksheet protection. Call Protect first.");
                }
                OfficeXmlNode container = GetOrInsertRegionChild(worksheet, "protectedRanges");
                OfficeXmlNode target = FindAllowedEditRange(container, normalizedName);
                if (target.IsNone) target = AddRegionChild(container, "protectedRange");
                target.SetAttribute("name", normalizedName);
                target.SetAttribute("sqref", string.Join(" ", normalized));
                target.SetAttribute("password", ExcelProtectionHash.ResolveLegacyHash(password, null));
                target.SetAttribute("algorithmName", null);
                target.SetAttribute("hashValue", null);
                target.SetAttribute("saltValue", null);
                target.SetAttribute("spinCount", null);
                target.SetAttribute("securityDescriptor", string.IsNullOrWhiteSpace(securityDescriptor) ? null : securityDescriptor);
                EnsureWorksheetElementOrder();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
        }

        private static OfficeXmlNode FindAllowedEditRange(OfficeXmlNode container, string name) {
            foreach (OfficeXmlNode range in container.Children(RegionNamespace, "protectedRange")) {
                if (string.Equals(range.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) return range;
            }
            return default;
        }

        private static void ValidateAllowedEditRangeXmlText(string value, string parameterName) {
            try {
                XmlConvert.VerifyXmlChars(value);
            } catch (XmlException exception) {
                throw new ArgumentException(
                    "Allowed-edit range metadata contains characters that are invalid in XML.",
                    parameterName,
                    exception);
            }
        }

        /// <summary>Removes a named allowed-edit region.</summary>
        public bool RemoveAllowedEditRange(string name) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentNullException(nameof(name));
            bool removed = false;
            WriteLock(() => {
                OfficeXmlNode container = WorksheetGridRoot.Child(RegionNamespace, "protectedRanges");
                OfficeXmlNode range = FindAllowedEditRange(container, name.Trim());
                if (range.IsNone) return;
                range.Remove();
                if (container.FirstChild.IsNone) container.Remove();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                removed = true;
            });
            return removed;
        }

        /// <summary>Lists standard ignored-error regions without exposing Open XML types.</summary>
        public IReadOnlyList<ExcelIgnoredErrorRegionInfo> GetIgnoredErrorRegions() {
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                var result = new List<ExcelIgnoredErrorRegionInfo>();
                OfficeXmlNode container = WorksheetGridRoot.Child(RegionNamespace, "ignoredErrors");
                if (container.IsNone) return (IReadOnlyList<ExcelIgnoredErrorRegionInfo>)result;
                foreach (OfficeXmlNode error in container.Children(RegionNamespace, "ignoredError")) {
                    IReadOnlyList<string> references = ParseRegionReferences(error.Attribute("sqref"));
                    if (references.Count == 0) continue;
                    result.Add(new ExcelIgnoredErrorRegionInfo(references, ReadIgnoredErrorKind(error)));
                }
                return new ReadOnlyCollection<ExcelIgnoredErrorRegionInfo>(result);
            });
        }

        /// <summary>Adds ignored-error metadata for one or more regions.</summary>
        public ExcelIgnoredErrorRegionInfo AddIgnoredErrorRegion(IEnumerable<string> ranges, ExcelIgnoredErrorKind errors) {
            IReadOnlyList<string> normalized = NormalizeRegionReferences(ranges);
            if (errors == ExcelIgnoredErrorKind.None || (errors & ~AllIgnoredErrorKinds) != 0) {
                throw new ArgumentOutOfRangeException(nameof(errors));
            }
            WriteLock(() => {
                OfficeXmlNode container = GetOrInsertRegionChild(WorksheetGridRoot, "ignoredErrors");
                OfficeXmlNode ignored = AddRegionChild(container, "ignoredError");
                ignored.SetAttribute("sqref", string.Join(" ", normalized));
                ApplyIgnoredErrorKind(ignored, errors);
                EnsureWorksheetElementOrder();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
            return new ExcelIgnoredErrorRegionInfo(normalized, errors);
        }

        /// <summary>Removes every standard ignored-error region overlapping the supplied A1 cell or range.</summary>
        public int RemoveIgnoredErrorRegions(string range) {
            ExcelReference target = ExcelReference.Parse(AssertLocalRegionReference(ExcelReference.Parse(range), nameof(range)));
            int removed = 0;
            WriteLock(() => {
                OfficeXmlNode container = WorksheetGridRoot.Child(RegionNamespace, "ignoredErrors");
                if (container.IsNone) return;
                foreach (OfficeXmlNode ignored in container.Children(RegionNamespace, "ignoredError").ToList()) {
                    IReadOnlyList<string> references = ParseRegionReferences(ignored.Attribute("sqref"));
                    string[] remaining = references
                        .Where(reference => !ExcelReference.Parse(reference).Intersects(target))
                        .ToArray();
                    if (remaining.Length == references.Count) continue;
                    removed++;
                    if (remaining.Length == 0) ignored.Remove();
                    else ignored.SetAttribute("sqref", string.Join(" ", remaining));
                }
                if (container.FirstChild.IsNone) container.Remove();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
            return removed;
        }

        /// <summary>Clears all standard ignored-error regions.</summary>
        public void ClearIgnoredErrorRegions() {
            WriteLock(() => {
                OfficeXmlNode container = WorksheetGridRoot.Child(RegionNamespace, "ignoredErrors");
                container.RemoveChildren(RegionNamespace, "ignoredError");
                if (container.FirstChild.IsNone) container.Remove();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
        }

        private static OfficeXmlNode GetOrInsertRegionChild(OfficeXmlNode parent, string name) {
            OfficeXmlNode child = parent.Child(RegionNamespace, name);
            return child.Exists ? child : InsertWorksheetElement(parent, name);
        }

        private static OfficeXmlNode AddRegionChild(OfficeXmlNode parent, string name) =>
            parent.InsertBefore(parent.CreateElement(RegionNamespace, name), parent.Child(RegionNamespace, "extLst"));

        private IReadOnlyList<string> NormalizeRegionReferences(IEnumerable<string> ranges) {
            ArgumentNullException.ThrowIfNull(ranges);
            var result = new List<string>();
            foreach (string raw in ranges) {
                ExcelReference reference = ExcelReference.Parse(raw);
                if (reference.Kind != ExcelReferenceKind.Cell && reference.Kind != ExcelReferenceKind.Range) {
                    throw new ArgumentException("Security regions require cell or rectangular range references.", nameof(ranges));
                }
                string normalized = AssertLocalRegionReference(reference, nameof(ranges));
                if (!result.Contains(normalized, StringComparer.OrdinalIgnoreCase)) result.Add(normalized);
            }
            if (result.Count == 0) throw new ArgumentException("At least one security region is required.", nameof(ranges));
            return new ReadOnlyCollection<string>(result);
        }

        private string AssertLocalRegionReference(ExcelReference reference, string parameterName) {
            string? qualifier = reference.Qualifier;
            if (!string.IsNullOrWhiteSpace(qualifier)) {
                string sheet = qualifier!.Trim();
                if (sheet.Length >= 2 && sheet[0] == '\'' && sheet[sheet.Length - 1] == '\'') {
                    sheet = sheet.Substring(1, sheet.Length - 2).Replace("''", "'");
                }
                if (sheet.IndexOf('[') >= 0 || sheet.IndexOf(':') >= 0
                    || !string.Equals(sheet, Name, StringComparison.OrdinalIgnoreCase)) {
                    throw new ArgumentException($"Security region qualifier '{qualifier}' does not target worksheet '{Name}'.", parameterName);
                }
            }
            string normalized = reference.ToString(ExcelReferenceStyle.A1);
            int separator = normalized.LastIndexOf('!');
            return separator >= 0 ? normalized.Substring(separator + 1) : normalized;
        }

        private static IReadOnlyList<string> ParseRegionReferences(string? references) {
            if (string.IsNullOrWhiteSpace(references)) return System.Array.Empty<string>();
            var result = new List<string>();
            foreach (string part in references!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                if (ExcelReference.TryParse(part, out ExcelReference? parsed)
                    && (parsed!.Kind == ExcelReferenceKind.Cell || parsed.Kind == ExcelReferenceKind.Range)) {
                    result.Add(parsed.ToString(ExcelReferenceStyle.A1));
                }
            }
            return new ReadOnlyCollection<string>(result);
        }

        private static ExcelIgnoredErrorKind ReadIgnoredErrorKind(OfficeXmlNode error) {
            ExcelIgnoredErrorKind result = ExcelIgnoredErrorKind.None;
            if (ReadLayoutBoolean(error, "evalError")) result |= ExcelIgnoredErrorKind.EvaluationError;
            if (ReadLayoutBoolean(error, "emptyCellReference")) result |= ExcelIgnoredErrorKind.EmptyCellReference;
            if (ReadLayoutBoolean(error, "numberStoredAsText")) result |= ExcelIgnoredErrorKind.NumberStoredAsText;
            if (ReadLayoutBoolean(error, "formulaRange")) result |= ExcelIgnoredErrorKind.FormulaRange;
            if (ReadLayoutBoolean(error, "formula")) result |= ExcelIgnoredErrorKind.Formula;
            if (ReadLayoutBoolean(error, "twoDigitTextYear")) result |= ExcelIgnoredErrorKind.TwoDigitTextYear;
            if (ReadLayoutBoolean(error, "unlockedFormula")) result |= ExcelIgnoredErrorKind.UnlockedFormula;
            if (ReadLayoutBoolean(error, "listDataValidation")) result |= ExcelIgnoredErrorKind.ListDataValidation;
            if (ReadLayoutBoolean(error, "calculatedColumn")) result |= ExcelIgnoredErrorKind.CalculatedColumn;
            return result;
        }

        private static void ApplyIgnoredErrorKind(OfficeXmlNode error, ExcelIgnoredErrorKind value) {
            error.SetBooleanAttribute("evalError", value.HasFlag(ExcelIgnoredErrorKind.EvaluationError));
            error.SetBooleanAttribute("emptyCellReference", value.HasFlag(ExcelIgnoredErrorKind.EmptyCellReference));
            error.SetBooleanAttribute("numberStoredAsText", value.HasFlag(ExcelIgnoredErrorKind.NumberStoredAsText));
            error.SetBooleanAttribute("formulaRange", value.HasFlag(ExcelIgnoredErrorKind.FormulaRange));
            error.SetBooleanAttribute("formula", value.HasFlag(ExcelIgnoredErrorKind.Formula));
            error.SetBooleanAttribute("twoDigitTextYear", value.HasFlag(ExcelIgnoredErrorKind.TwoDigitTextYear));
            error.SetBooleanAttribute("unlockedFormula", value.HasFlag(ExcelIgnoredErrorKind.UnlockedFormula));
            error.SetBooleanAttribute("listDataValidation", value.HasFlag(ExcelIgnoredErrorKind.ListDataValidation));
            error.SetBooleanAttribute("calculatedColumn", value.HasFlag(ExcelIgnoredErrorKind.CalculatedColumn));
        }
    }
}
