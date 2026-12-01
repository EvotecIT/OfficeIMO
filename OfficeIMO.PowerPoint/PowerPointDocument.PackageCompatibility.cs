using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private void ConfigurePackageMarkupCompatibility(OfficeOpcEditablePackage package) {
        OfficeOpenXmlLoadSettings settings = _deferredOpenSettings!;
        using var view = LegacyPptPackageView.Inspect(this);
        var definitions = view.PackageParts.Where(part => part.Definition.Markup)
            .ToDictionary(part => part.View.Name, part => part.Definition, OfficeAsciiIgnoreCaseComparer.Instance);
        OfficeOpenXmlFileFormatVersion target = settings.MarkupCompatibilityTargetVersion;
        if (_accessMode == DocumentAccessMode.ReadWrite &&
            settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts) {
            // Eager processing on a writable presentation explicitly converts the package to the selected target.
            foreach (var part in definitions) {
                OfficeXmlTree tree = package.GetXml(part.Key);
                ProcessKnownMarkup(tree, part.Value, target);
                if (tree.IsChanged) MarkPackageEdited();
            }
            return;
        }
        package.SetXmlPartProcessor((name, tree) => {
            if (!definitions.TryGetValue(name, out var definition)) return;
            ProcessKnownMarkup(tree, definition, target, keepSlideTransitions: true);
        });
        if (settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts) {
            foreach (string name in definitions.Keys) _ = package.GetXml(name);
        }
    }

    private static void ProcessKnownMarkup(OfficeXmlTree tree, LegacyPptPackageParts.Definition definition,
        OfficeOpenXmlFileFormatVersion target, bool keepSlideTransitions = false) {
        var root = new OfficeXmlNode(tree, tree.Root);
        if (definition.NamespaceUri is { } uri ? root.Is(uri, definition.RootName!)
            : root.Is(definition.NamespaceId, definition.RootName!)) {
            PowerPointMarkupCompatibility.Process(tree, target, keepSlideTransitions && root.Is(OfficeXmlNamespaces.PresentationML, "sld"));
        }
    }

    internal OfficeOpenXmlFileFormatVersion? SlideTransitionCompatibilityTarget => ProcessesMarkupCompatibility
        ? _deferredOpenSettings!.MarkupCompatibilityTargetVersion : null;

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
