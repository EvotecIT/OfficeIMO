using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides typed access to document-level settings such as protection,
    /// fonts and view options.
    /// </summary>
    public sealed partial class WordSettings {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private readonly WordDocument _document;

        /// <summary>Initializes a settings manager for the specified document.</summary>
        /// <param name="document">Document whose settings are managed.</param>
        internal WordSettings(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            if (document.FileOpenAccess != FileAccess.Read) _ = document.GetSettingsRoot(create: true);
            _document = document;
            document.Settings = this;
        }

        /// <summary>Removes the document's editing restriction and its password.</summary>
        public void Unprotect() => RemoveSetting("documentProtection");

        /// <summary>Gets whether the document enforces an editing restriction.</summary>
        public bool IsProtected => ProtectionType is { } type && type != WordDocumentProtectionType.None;

        /// <summary>
        /// Restricts editing of the document. A password is stored as a salted SHA-512 hash with 100,000 iterations.
        /// A null password keeps any existing password and an empty one removes it.
        /// </summary>
        /// <param name="options">Restriction type and optional password. Defaults to a read-only restriction.</param>
        /// <remarks>
        /// Regions added with <see cref="WordRange.AddEditableRegion(string?)"/> stay editable under
        /// <see cref="WordDocumentProtectionType.ReadOnly"/> and <see cref="WordDocumentProtectionType.Comments"/>.
        /// </remarks>
        public void Protect(WordProtectionOptions? options = null) {
            ProtectionType = options?.Type ?? WordDocumentProtectionType.ReadOnly;
            if (options?.Password is { } password) SetProtectionPassword(password);
        }

        /// <summary>
        /// Gets the editing restriction enforced on the document, or <see langword="null"/> when there is none.
        /// Use <see cref="Protect(WordProtectionOptions?)"/> and <see cref="Unprotect"/> to change it.
        /// </summary>
        public WordDocumentProtectionType? ProtectionType {
            get => ReadSetting("documentProtection").WAttr("edit") switch {
                "none" => WordDocumentProtectionType.None,
                "readOnly" => WordDocumentProtectionType.ReadOnly,
                "comments" => WordDocumentProtectionType.Comments,
                "trackedChanges" => WordDocumentProtectionType.TrackedChanges,
                "forms" => WordDocumentProtectionType.Forms,
                null => null,
                _ => throw InvalidEnumeration()
            };
            internal set {
                if (value == null) {
                    Unprotect();
                    return;
                }
                string token = value switch {
                    WordDocumentProtectionType.None => "none",
                    WordDocumentProtectionType.ReadOnly => "readOnly",
                    WordDocumentProtectionType.Comments => "comments",
                    WordDocumentProtectionType.TrackedChanges => "trackedChanges",
                    WordDocumentProtectionType.Forms => "forms",
                    _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Unknown document protection type.")
                };
                OfficeXmlNode protection = EditProtection();
                if (protection.IsNone) return;
                protection.SetAttribute(W, "edit", token);
                protection.SetAttribute(W, "enforcement", "1");
                MarkChanged();
            }
        }

        /// <summary>Sets document protection using an OfficeIMO-owned value.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal WordSettings SetProtectionType(WordDocumentProtectionType protectionType) {
            ProtectionType = protectionType;
            return this;
        }

        // Stores the restriction password; an empty password removes it and keeps the restriction.
        internal void SetProtectionPassword(string value) {
            {
                if (string.IsNullOrEmpty(value)) {
                    OfficeXmlNode existing = ReadSetting("documentProtection");
                    if (_document.FileOpenAccess == FileAccess.Read) throw new IOException("Cannot change document protection on a read-only document.");
                    if (existing.IsNone || !Security.HasPassword(existing)) return;
                    Security.ClearPassword(existing);
                    MarkChanged();
                    return;
                }
                OfficeXmlNode protection = EditProtection();
                if (protection.IsNone) return;
                if (protection.WAttr("edit") == null) protection.SetAttribute(W, "edit", "readOnly");
                protection.SetAttribute(W, "enforcement", "1");
                Security.SetPassword(protection, value);
                MarkChanged();
            }
        }

        /// <summary>Gets whether the editing restriction has a password.</summary>
        public bool HasProtectionPassword => Security.HasPassword(ReadSetting("documentProtection"));

        /// <summary>
        /// Checks a password against the editing restriction. Hashes written by OfficeIMO and by Word, including the older
        /// SHA-1 form, are verified.
        /// </summary>
        /// <param name="password">Password to check.</param>
        /// <returns>
        /// <see langword="true"/> when the password matches, or when the document has no restriction password.
        /// </returns>
        /// <exception cref="NotSupportedException">The stored hash uses an algorithm other than MD5 or SHA.</exception>
        public bool VerifyProtectionPassword(string password) {
            ArgumentNullException.ThrowIfNull(password);
            return Security.Verify(ReadSetting("documentProtection"), password);
        }

        private OfficeXmlNode EditProtection() {
            if (_document.FileOpenAccess == FileAccess.Read) throw new IOException("Cannot change document protection on a read-only document.");
            OfficeXmlNode settings = _document.GetSettingsRoot();
            if (settings.IsNone) return default;
            return WordSettingsXml.EnsureChild(settings, "documentProtection", WordSettingsXml.SettingsOrder);
        }

        /// <summary>Gets or sets the zoom preset.</summary>
        public WordZoomPreset? ZoomPreset {
            get => ReadSetting("zoom").WVal() is { } token
                ? WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordZoomPreset value) ? value : throw InvalidEnumeration()
                : null;
            set => SetSettingAttribute("zoom", "val", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets character spacing control.</summary>
        public WordCharacterSpacing? CharacterSpacingControl {
            get => ReadSetting("characterSpacingControl").WVal() is { } token
                ? WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordCharacterSpacing value) ? value : throw InvalidEnumeration()
                : null;
            set => SetSettingAttribute("characterSpacingControl", "val", value?.ToOpenXmlToken());
        }

        /// <summary>
        /// Gets or sets the distance between the default tab stops, or null when the document does not set one. Word then
        /// uses half an inch. Setting null removes the setting.
        /// </summary>
        /// <exception cref="ArgumentOutOfRangeException">The distance is negative or more than 22.75 inches.</exception>
        public OfficeLength? DefaultTabStop {
            get => ReadSetting("defaultTabStop").WVal() is { } value && ParseDefaultTabStop(value) is { } twips ? OfficeLength.Points(twips / 20D) : null;
            set {
                long? twips = value?.ToTwips();
                if (twips is < 0 or > short.MaxValue) throw new ArgumentOutOfRangeException(nameof(value), value, "The default tab stop must be between 0 and 22.75 inches.");
                SetSettingAttribute("defaultTabStop", "val", twips?.ToString(CultureInfo.InvariantCulture));
            }
        }

        // The stop is a twips measure: a bare number of twips, or a universal measure such as "36pt".
        // A value that is neither leaves the default stop to the reader, as Word does.
        private static int? ParseDefaultTabStop(string value) {
            if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips))
                return twips is >= short.MinValue and <= short.MaxValue ? twips : null;
            string measure = value.Trim();
            long scale = 1L;
            if (measure.EndsWith("pi", StringComparison.OrdinalIgnoreCase) || measure.EndsWith("pc", StringComparison.OrdinalIgnoreCase)) {
                measure = measure.Substring(0, measure.Length - 2) + "pt";
                scale = 12L;
            }
            if (measure.Length == 0 || !char.IsLetter(measure[measure.Length - 1]) ||
                !OfficeLength.TryParse(measure, out OfficeLength length)) return null;
            // Scale before rounding to twips, so a fractional pica keeps its precision.
            long result = scale == 1L ? length.ToTwips() : OfficeLength.Points(length.ToPoints() * scale).ToTwips();
            return result is >= short.MinValue and <= short.MaxValue ? (int)result : null;
        }

        /// <summary>Gets or sets the zoom percentage.</summary>
        public int? ZoomPercentage {
            get => ReadSetting("zoom").WAttr("percent") is { } percent ? int.Parse(percent, CultureInfo.InvariantCulture) : null;
            set => SetSettingAttribute("zoom", "percent", value?.ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>
        /// Tells Word to update fields when opening the document.
        /// Without this option the document fields require a manual refresh.
        /// </summary>
        public bool UpdateFieldsOnOpen {
            get => ReadSetting("updateFields").WVal() is "true" or "1" or "on";
            set {
                if (SetSettingAttribute("updateFields", "val", value ? "true" : "false")) {
                    _document.ReleaseTableOfContentUpdateFieldsOnOpen();
                }
            }
        }

        /// <summary>Gets or sets the default background color. Automatic color reads as <see langword="null"/>; a theme colour resolves against the document theme.</summary>
        public OfficeColor? BackgroundColor {
            get => Helpers.ParseNativeColor(_document.SettingsDocumentRoot.WChild("background").WAttr("color"));
            set {
                OfficeXmlNode settings = _document.GetSettingsRoot();
                if (settings.IsNone) return;
                WordSettingsXml.SetChild(settings, settings.CreateElement(W, "displayBackgroundShape"), WordSettingsXml.SettingsOrder);
                OfficeXmlNode document = _document.SettingsDocumentRoot;
                if (document.Exists) {
                    WordSettingsXml.EnsureChild(document, "background", WDocumentView.Order)
                        .SetAttribute(W, "color", value.HasValue ? WordRunColor.Resolve(value.Value, _document).ToRgbHex() : null);
                }
                MarkChanged();
            }
        }

        /// <summary>Sets the document's background color.</summary>
        /// <param name="backgroundColor">Color value.</param>
        /// <returns>The current <see cref="WordSettings"/> instance.</returns>
        internal WordSettings SetBackgroundColor(OfficeColor backgroundColor) {
            BackgroundColor = backgroundColor;
            return this;
        }

        /// <summary>Gets or sets whether Word recommends opening the document as read-only.</summary>
        public bool? ReadOnlyRecommended {
            get {
                string? value = ReadSetting("writeProtection").WAttr("recommended");
                return WordXml.ParseOnOff(value) == true;
            }
            set {
                if (value == true) {
                    SetSettingAttribute("writeProtection", "recommended", "1");
                } else {
                    OfficeXmlNode protection = ReadSetting("writeProtection");
                    if (protection.IsNone) return;
                    if (string.IsNullOrEmpty(protection.WAttr("hash"))) protection.Remove();
                    else protection.RemoveAttribute(W, "recommended");
                    MarkChanged();
                }
            }
        }

        /// <summary>
        /// Gets or sets whether the document is marked as final.
        /// Word notifies users that a finalized document should be treated as read-only.
        /// </summary>
        public bool FinalDocument {
            get => _document.CustomProperties.TryGetValue("_MarkAsFinal", out var property) && property?.Value is "1";
            set {
                string newValue = value ? "1" : "0";
                _document.CustomPropertyValues["_MarkAsFinal"] = new OfficeCustomProperty(newValue);
            }
        }

        /// <summary>Gets or sets whether Word tracks revisions.</summary>
        public bool TrackRevisions {
            get => IsSettingEnabled("trackRevisions");
            set {
                SetSettingPresence("trackRevisions", value);
                _document.ResetRevisionRecording();
            }
        }

        /// <summary>Gets or sets whether Word tracks formatting changes.</summary>
        public bool TrackFormatting {
            get => !IsSettingEnabled("doNotTrackFormatting");
            set {
                SetSettingPresence("doNotTrackFormatting", !value);
                _document.ResetRevisionRecording();
            }
        }

        /// <summary>Gets or sets whether Word tracks move operations.</summary>
        public bool TrackMoves {
            get => !IsSettingEnabled("doNotTrackMoves");
            set => SetSettingPresence("doNotTrackMoves", !value);
        }

        private OfficeXmlNode ReadSetting(string name) => _document.GetSettingsRoot().WChild(name);

        private bool SetSettingAttribute(string name, string attributeName, string? value) {
            OfficeXmlNode settings = _document.GetSettingsRoot();
            if (settings.IsNone) return false;
            WordSettingsXml.EnsureChild(settings, name, WordSettingsXml.SettingsOrder).SetAttribute(W, attributeName, value);
            MarkChanged();
            return true;
        }

        private bool IsSettingEnabled(string name) {
            OfficeXmlNode setting = ReadSetting(name);
            return setting.Exists && WordXml.ParseOnOff(setting.WVal()) != false;
        }

        private void SetSettingPresence(string name, bool present) {
            if (!present) {
                RemoveSetting(name);
                return;
            }
            OfficeXmlNode settings = _document.GetSettingsRoot();
            if (settings.IsNone) return;

            OfficeXmlNode setting = settings.WChild(name);
            if (setting.IsNone) {
                WordSettingsXml.AddChild(settings, name, WordSettingsXml.SettingsOrder);
            } else {
                if (WordXml.ParseOnOff(setting.WVal()) != false) return;
                setting.SetAttribute(W, "val", null);
            }
            MarkChanged();
        }

        private void RemoveSetting(string name) {
            OfficeXmlNode setting = ReadSetting(name);
            if (setting.IsNone) return;
            setting.Remove();
            MarkChanged();
        }

        private void MarkChanged() => _document._ownedModel?.MarkChanged();

        private static FormatException InvalidEnumeration() => new("The text value is not a valid enumeration value.");
    }
}
