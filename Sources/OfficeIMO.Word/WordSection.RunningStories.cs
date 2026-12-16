using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordSection {
    private const int WStory = OfficeXmlNamespaces.WordprocessingML;
    private bool _ownedStoriesLoaded;

    internal bool HasRunningStoryReference(string element, OfficeHeaderFooterKind kind) {
        string token = kind is OfficeHeaderFooterKind.First ? "first" : kind is OfficeHeaderFooterKind.Even ? "even" : "default";
        foreach (OfficeXmlNode reference in SectionNode.Children(WStory, element)) {
            if (reference.Attribute(WStory, "type") == token) return true;
        }
        return false;
    }

    /// <summary>
    /// Forgets the headers and footers read from the section's references, so references changed in the markup directly are
    /// read again the next time a running story is needed.
    /// </summary>
    internal void InvalidateOwnedStories() {
        if (!_ownedStoriesLoaded) return;
        _ownedStoriesLoaded = false;
        _headers.Default = _headers.Even = _headers.First = null;
        _footers.Default = _footers.Even = _footers.First = null;
    }

    private void ReadOwnedStories(WordPackageModel model) {
        if (_ownedStoriesLoaded) return;
        foreach (OfficeXmlNode reference in SectionNode.Children()) {
            if (reference.Is(WStory, "headerReference")) ReadStory(reference, header: true);
            else if (reference.Is(WStory, "footerReference")) ReadStory(reference, header: false);
        }
        _ownedStoriesLoaded = true;

        void ReadStory(OfficeXmlNode reference, bool header) {
            string? id = reference.Attribute(OfficeXmlNamespaces.Relationships, "id");
            string? part = id == null ? null : model.Package.GetRelationshipTarget(model.MainPartName, id);
            string type = reference.Attribute(WStory, "type") ?? "default";
            string contentType = RunningStoryContentType(header ? "header" : "footer");
            if (part != null && model.Package.GetContentType(part) != contentType) part = null;
            AttachOwnedStory(header, type, part);
        }
    }

    private void AttachOwnedStory(bool header, string type, string? part) {
        if (header) {
            var story = new WordHeader(_document, this, part);
            if (type == "first") _headers.First = story;
            else if (type == "even") _headers.Even = story;
            else _headers.Default = story;
        } else {
            var story = new WordFooter(_document, this, part);
            if (type == "first") _footers.First = story;
            else if (type == "even") _footers.Even = story;
            else _footers.Default = story;
        }
    }

    internal bool TryAddOwnedStory(bool header, string type) {
        if (_document._ownedModel is not { } model) return false;
        ReadOwnedStories(model);
        string relationshipName = header ? "header" : "footer";
        string referenceName = relationshipName + "Reference";
        OfficeXmlNode section = SectionNode;
        foreach (OfficeXmlNode existing in section.Children(WStory, referenceName)) {
            if (existing.Attribute(WStory, "type") == type) return true;
        }

        _ = model.Package.GetRelationships(model.MainPartName);
        string part = model.Package.NumberedPartName("/word/" + relationshipName, ".xml");

        model.Package.CreateXmlPart(part, RunningStoryContentType(relationshipName), WStory, header ? "hdr" : "ftr");
        AddOwnedStoryReference(model, header, type, part);
        return true;
    }

    private void AddOwnedStoryReference(WordPackageModel model, bool header, string type, string part) {
        string relationshipName = header ? "header" : "footer";
        string referenceName = relationshipName + "Reference";
        OfficeXmlNode section;
        string id = model.Package.AddRelationship(model.MainPartName,
            OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + relationshipName, OfficeOpcPartNames.GetRelativeTarget(model.MainPartName, part),
            id: OfficeOpcEditablePackage.RandomRelationshipId());

        section = EditSectionNode();
        OfficeXmlNode reference = section.CreateElement(WStory, referenceName);
        reference.SetAttribute(WStory, "type", type);
        reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
        OfficeXmlNode lastReference = default;
        foreach (OfficeXmlNode child in section.Children()) {
            if (child.Is(WStory, "headerReference") || child.Is(WStory, "footerReference")) lastReference = child;
        }
        section.InsertBefore(reference, lastReference.Exists ? lastReference.NextSibling : section.FirstChild);
        AttachOwnedStory(header, type, part);
        model.MarkChanged();
    }

    private static string RunningStoryContentType(string name) =>
        WordPackageView.WordprocessingMlContentType(name);

    internal bool TrySetOwnedOddEvenStories(bool value) {
        const string name = "evenAndOddHeaders";
        if (!TryGetOwnedStorySettings(out OfficeXmlNode settings)) return false;
        if (value && settings.IsNone) settings = _document.GetSettingsRoot(create: true);

        OfficeXmlNode setting = settings.Child(WStory, name);
        if (value) {
            TryAddOwnedStory(header: true, "even");
            TryAddOwnedStory(header: false, "even");
            if (setting.Exists) {
                setting.SetAttribute(WStory, "val", "true");
            } else {
                OfficeXmlNode next = settings.FirstChild;
                while (next.Exists && !FollowsOddEvenSetting(next)) next = next.NextSibling;
                settings.InsertBefore(settings.CreateElement(WStory, name), next);
            }
        } else if (setting.Exists) {
            setting.Remove();
        } else {
            return true;
        }

        _document._ownedModel!.MarkChanged();
        return true;
    }

    private static bool FollowsOddEvenSetting(OfficeXmlNode node) =>
        node.NamespaceId == WStory && node.LocalName is
            "bookFoldRevPrinting" or "bookFoldPrinting" or "bookFoldPrintingSheets" or
            "drawingGridHorizontalSpacing" or "drawingGridVerticalSpacing" or "displayHorizontalDrawingGridEvery" or
            "displayVerticalDrawingGridEvery" or "doNotUseMarginsForDrawingGridOrigin" or "drawingGridHorizontalOrigin" or
            "drawingGridVerticalOrigin" or "doNotShadeFormData" or "noPunctuationKerning" or "characterSpacingControl" or
            "printTwoOnOne" or "strictFirstAndLastChars" or "noLineBreaksAfter" or "noLineBreaksBefore" or "savePreviewPicture" or
            "doNotValidateAgainstSchema" or "saveInvalidXml" or "ignoreMixedContent" or "alwaysShowPlaceholderText" or
            "doNotDemarcateInvalidXml" or "saveXmlDataOnly" or "useXSLTWhenSaving" or "saveThroughXslt" or "showXMLTags" or
            "alwaysMergeEmptyNamespace" or "updateFields" or "hdrShapeDefaults" or "footnotePr" or "endnotePr" or "compat" or
            "docVars" or "rsids" or "uiCompat97To2003" or "attachedSchema" or "themeFontLang" or "clrSchemeMapping" or "doNotIncludeSubdocsInStats" or
            "doNotAutoCompressPictures" or "forceUpgrade" or "captions" or "readModeInkLockDown" or "smartTagType" or
            "schemaLibrary" or "shapeDefaults" or "doNotEmbedSmartTags" or "decimalSymbol" or "listSeparator" ||
        node.Is(OfficeXmlNamespaces.Math, "mathPr") ||
        node.Is("http://schemas.openxmlformats.org/schemaLibrary/2006/main", "schemaLibrary") ||
        node.NamespaceUri is "http://schemas.microsoft.com/office/word/2010/wordml" or "http://schemas.microsoft.com/office/word/2012/wordml";

    internal bool TryGetOwnedStorySettings(out OfficeXmlNode settings) {
        settings = default;
        if (_document._ownedModel is not { } model) return false;
        string? part = WordOwnedSave.RelatedParts(model, WordPackageView.SettingsRelationshipType)
            .FirstOrDefault();
        if (part == null) return true;
        OfficeXmlTree tree = model.Package.GetXml(part);
        settings = new OfficeXmlNode(tree, tree.Root);
        return true;
    }
}
