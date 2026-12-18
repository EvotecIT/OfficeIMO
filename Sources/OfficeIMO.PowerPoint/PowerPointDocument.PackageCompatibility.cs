using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private void ConfigurePackageMarkupCompatibility(OfficeOpcEditablePackage package) {
        OfficeOpenXmlPackageOptions settings = _deferredPackageOptions!;
        using var view = LegacyPptPackageView.Inspect(this);
        var definitions = view.PackageParts.Where(part => part.Definition.Markup)
            .ToDictionary(part => part.View.Name, part => part.Definition, OfficeAsciiIgnoreCaseComparer.Instance);
        OfficeOpenXmlFileFormatVersion target = settings.MarkupCompatibilityTargetVersion;
        if (_accessMode == OfficeDocumentAccessMode.ReadWrite &&
            settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts) {
            // Eager processing on a writable presentation explicitly converts the package to the selected target.
            foreach (var part in definitions) {
                OfficeXmlTree tree = package.GetXml(part.Key);
                ProcessKnownMarkup(tree, part.Value, target);
                if (tree.IsChanged) MarkPackageEdited();
            }
            return;
        }
        // Parts added later (duplicated or imported slides and their related parts) are matched by content type.
        var definitionsByContentType = new Dictionary<string, LegacyPptPackageParts.Definition>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in view.PackageParts) {
            if (part.Definition.Markup && part.View.ContentType is { Length: > 0 } contentType && !definitionsByContentType.ContainsKey(contentType))
                definitionsByContentType.Add(contentType, part.Definition);
        }
        foreach (var known in PresentationMarkupDefinitions.Append(ChartMarkupDefinition)) {
            if (!definitionsByContentType.ContainsKey(known.Key)) definitionsByContentType.Add(known.Key, known.Value);
        }
        package.SetXmlPartProcessor((name, tree) => {
            if (!definitions.TryGetValue(name, out var definition) &&
                (package.GetContentType(name) is not { } contentType || !definitionsByContentType.TryGetValue(contentType, out definition))) return;
            ProcessKnownMarkup(tree, definition, target, keepSlideTransitions: true);
        });
        if (settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts) {
            foreach (string name in definitions.Keys) _ = package.GetXml(name);
        }
    }

    private const string PresentationContentTypePrefix = "application/vnd.openxmlformats-officedocument.presentationml.";

    private static readonly KeyValuePair<string, LegacyPptPackageParts.Definition>[] PresentationMarkupDefinitions = {
        PresentationMarkup("slide+xml", "sld"),
        PresentationMarkup("slideLayout+xml", "sldLayout"),
        PresentationMarkup("slideMaster+xml", "sldMaster"),
        PresentationMarkup("notesSlide+xml", "notes"),
        PresentationMarkup("notesMaster+xml", "notesMaster"),
        PresentationMarkup("handoutMaster+xml", "handoutMaster")
    };

    private static readonly KeyValuePair<string, LegacyPptPackageParts.Definition> ChartMarkupDefinition =
        new("application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
            new LegacyPptPackageParts.Definition(true, "chartSpace", OfficeXmlNamespaces.Chart));

    private static KeyValuePair<string, LegacyPptPackageParts.Definition> PresentationMarkup(string contentType, string root) =>
        new(PresentationContentTypePrefix + contentType,
            new LegacyPptPackageParts.Definition(true, root, OfficeXmlNamespaces.PresentationML));

    private static void ProcessKnownMarkup(OfficeXmlTree tree, LegacyPptPackageParts.Definition definition,
        OfficeOpenXmlFileFormatVersion target, bool keepSlideTransitions = false) {
        var root = new OfficeXmlNode(tree, tree.Root);
        if (definition.NamespaceUri is { } uri ? root.Is(uri, definition.RootName!)
            : root.Is(definition.NamespaceId, definition.RootName!)) {
            PowerPointMarkupCompatibility.Process(tree, target, keepSlideTransitions && root.Is(OfficeXmlNamespaces.PresentationML, "sld"));
        }
    }

    internal OfficeOpenXmlFileFormatVersion? SlideTransitionCompatibilityTarget => ProcessesMarkupCompatibility
        ? _deferredPackageOptions!.MarkupCompatibilityTargetVersion : null;

    // A package snapshot sees selected branches even in parts the live model has never read.
    // Ordinary saves still retain the unread markup verbatim.
    private static void ApplyMarkupCompatibility(Stream package, long start,
        OfficeOpenXmlFileFormatVersion target, long maximumCharactersInPart) {
        package.Position = start;
        List<LegacyPptPackageParts.Part> markupParts;
        using (var view = LegacyPptPackageView.Open(package, leaveOpen: true)) {
            markupParts = view.PackageParts.Where(part => part.Definition.Markup).ToList();
        }
        using var processed = new MemoryStream();
        package.Position = start;
        using (var copy = OfficeOpcEditablePackage.Open(package, maximumCharactersInPart, leaveOpen: true)) {
            bool changed = false;
            foreach (var part in markupParts) {
                using OfficeOpcEditablePackage.Edit edit = copy.BeginEdit();
                try {
                    OfficeXmlTree tree = copy.GetXml(part.View.Name);
                    ProcessKnownMarkup(tree, part.Definition, target);
                    changed |= tree.IsChanged;
                    edit.Commit();
                } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                    // The writer reports malformed and oversized parts if it consumes them.
                }
            }
            if (!changed) {
                package.Position = start;
                return;
            }
            copy.Save(processed);
        }
        package.Position = start;
        package.SetLength(start);
        processed.Position = 0;
        processed.CopyTo(package);
        package.Position = start;
    }
}
