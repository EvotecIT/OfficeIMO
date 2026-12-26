using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordCompatibilitySettings {
    /// <summary>
    /// Gets or sets whether tab-suffixed numbering uses a custom or default tab
    /// instead of an implicit stop at the paragraph's hanging indent.
    /// </summary>
    /// <remarks>
    /// The DOCX default is false. Word 2013 layout ignores the stored option.
    /// Explicit enabled and disabled values survive DOCX editing and saving.
    /// Native DOC import projects the effective enabled layout. Native DOC saving
    /// cannot retain an explicitly disabled value; save as DOCX to retain it.
    /// </remarks>
    public bool DoNotUseIndentAsNumberingTabStop {
        get => ReadOption("doNotUseIndentAsNumberingTabStop");
        set => SetOption("doNotUseIndentAsNumberingTabStop", value);
    }

    /// <summary>
    /// Whether the tab after a list number stops at the hanging indent even when a custom stop follows it: Word 2013
    /// layout always does this, older layouts unless <see cref="DoNotUseIndentAsNumberingTabStop"/> is set.
    /// </summary>
    internal bool UsesIndentAsHangingTabStop {
        get {
            if (!DoNotUseIndentAsNumberingTabStop) return true;
            if (_document.SourceFormat == WordFileFormat.Doc) return false;
            // The last compatibility mode setting is the one Word applies.
            string? mode = _document.GetSettingsRoot().WChild("compat").WElements("compatSetting")
                .LastOrDefault(setting => setting.WAttr("name") == CompatibilityModeName).WAttr("val");
            return int.TryParse(mode, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int value) && value >= 15;
        }
    }
}
