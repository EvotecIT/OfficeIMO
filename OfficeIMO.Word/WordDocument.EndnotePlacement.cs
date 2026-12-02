using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Gets the effective document-wide placement; Word ignores section-level positions.</summary>
    internal WordEndnotePosition DocumentEndnotePosition {
        get {
            string? token = GetSettingsRoot().WChild("endnotePr").WChild("pos").WVal();
            return token != null && WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordEndnotePosition position)
                ? position : WordEndnotePosition.DocumentEnd;
        }
    }

    /// <summary>Updates placement without changing document or section numbering properties.</summary>
    internal void SetDocumentEndnotePosition(WordEndnotePosition position) {
        OfficeXmlNode settings = GetSettingsRoot(create: true);
        OfficeXmlNode properties = WordSettingsXml.EnsureChild(settings, "endnotePr", WordSettingsXml.SettingsOrder);
        SectionNoteSettings.Set(properties, "pos", position.ToOpenXmlToken());
        _ownedModel?.MarkChanged();
    }
}
