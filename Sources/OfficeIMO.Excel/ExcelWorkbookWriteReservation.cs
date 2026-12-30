using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Options for Excel write-reservation metadata. This is not package encryption and does not protect worksheet or workbook structure.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelWorkbookWriteReservationOptions {
        /// <summary>
        /// Suggests opening the workbook as read-only.
        /// </summary>
        public bool ReadOnlyRecommended { get; set; }

        /// <summary>
        /// Optional user name displayed by Excel-compatible applications for the write reservation.
        /// </summary>
        public string? UserName { get; set; }

        /// <summary>
        /// Optional write-reservation password. This uses Excel's legacy reservation hash and is not encryption.
        /// </summary>
        public string? Password { get; set; }

        /// <summary>
        /// Optional precomputed legacy write-reservation hash. When set, this value is written as-is.
        /// </summary>
        public string? LegacyPasswordHash { get; set; }
    }

    /// <summary>
    /// Snapshot of workbook write-reservation metadata.
    /// </summary>
    public sealed class ExcelWorkbookWriteReservationInfo {
        internal ExcelWorkbookWriteReservationInfo(bool exists, bool readOnlyRecommended, string? userName, string? legacyPasswordHash) {
            Exists = exists;
            ReadOnlyRecommended = readOnlyRecommended;
            UserName = userName;
            LegacyPasswordHash = legacyPasswordHash;
        }

        /// <summary>Gets a value indicating whether the workbook contains a file-sharing/write-reservation node.</summary>
        public bool Exists { get; }

        /// <summary>Gets a value indicating whether Excel-compatible applications should recommend read-only opening.</summary>
        public bool ReadOnlyRecommended { get; }

        /// <summary>Gets the reservation user name when present.</summary>
        public string? UserName { get; }

        /// <summary>Gets the legacy reservation password hash when present.</summary>
        public string? LegacyPasswordHash { get; }

        /// <summary>Gets a value indicating whether a write-reservation password hash is present.</summary>
        public bool HasPasswordHash => !string.IsNullOrWhiteSpace(LegacyPasswordHash);
    }

    public partial class ExcelDocument {
        /// <summary>
        /// Gets workbook write-reservation metadata. This is separate from workbook protection and package encryption.
        /// </summary>
        public ExcelWorkbookWriteReservationInfo GetWriteReservation() => ReadWorkbookMarkup(workbook => {
            OfficeXmlNode sharing = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "fileSharing");
            string? hash = null;
            foreach (OfficeXmlAttribute attribute in sharing.Attributes()) {
                if (attribute.LocalName != "reservationPassword") continue;
                hash = string.IsNullOrWhiteSpace(attribute.Value) ? null : attribute.Value;
                break;
            }

            return new ExcelWorkbookWriteReservationInfo(sharing.Exists,
                sharing.BooleanAttribute("readOnlyRecommended") ?? false, sharing.Attribute("userName"), hash);
        });

        /// <summary>
        /// Writes workbook write-reservation metadata. This is not package encryption and does not protect worksheet or workbook structure.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetWriteReservation(ExcelWorkbookWriteReservationOptions? options = null) {
            var opts = options ?? new ExcelWorkbookWriteReservationOptions { ReadOnlyRecommended = true };
            string? hash = ExcelProtectionHash.ResolveLegacyHash(opts.Password, opts.LegacyPasswordHash);
            string? requestedName = opts.UserName;
            string? userName = string.IsNullOrWhiteSpace(requestedName) ? null : System.Xml.XmlConvert.VerifyXmlChars(requestedName!);
            if (hash != null) System.Xml.XmlConvert.VerifyXmlChars(hash);
            EditWorkbookMarkup(workbook => {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode sharing = workbook.Child(ns, "fileSharing");
                if (sharing.IsNone) {
                    sharing = workbook.CreateElement(ns, "fileSharing");
                    OpenXmlWorkbookElementOrder.InsertInOrder(workbook, sharing);
                }

                sharing.SetBooleanAttribute("readOnlyRecommended", opts.ReadOnlyRecommended ? true : null);
                sharing.SetAttribute("userName", userName);
                sharing.SetAttribute("reservationPassword", hash);
                // The salted hash of another password.
                foreach (string name in new[] { "algorithmName", "hashValue", "saltValue", "spinCount" }) sharing.SetAttribute(name, null);
                return true;
            }, preserveCalculationChain: true);
        }

        /// <summary>
        /// Removes workbook write-reservation metadata.
        /// </summary>
        public void ClearWriteReservation() {
            if (IsPackageDeferred && _deferredReadOnly && !GetWriteReservation().Exists) return;
            EditWorkbookMarkup(workbook => {
                OfficeXmlNode sharing = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "fileSharing");
                if (sharing.IsNone) return false;
                sharing.Remove();
                return true;
            }, preserveCalculationChain: true);
        }
    }
}
