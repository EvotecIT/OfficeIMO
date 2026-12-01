using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    internal const string VbaProjectRelationship = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
    internal const string VbaProjectContentType = "application/vnd.ms-office.vbaProject";
    private const string VbaDataRelationship = "http://schemas.microsoft.com/office/2006/relationships/wordVbaData";
    private const string VbaDataContentType = "application/vnd.ms-word.vbaData+xml";

    internal WordPartView? GetVbaPart(out string? relationshipId) {
        if (IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
        WordPartView? main = WordPackageView.For(this).Main;
        relationshipId = null;
        if (main == null) return null;
        foreach (WordPartRelationship relationship in main.Relationships) {
            if (relationship.Type == VbaProjectRelationship && main.GetPartById(relationship.Id) is { } part &&
                string.Equals(part.ContentType, VbaProjectContentType, StringComparison.OrdinalIgnoreCase)) {
                relationshipId = relationship.Id;
                return part;
            }
        }
        return null;
    }

    internal WordMacroProject InstallVbaBinary(byte[] data) {
        if (_ownedModel is not { } model) return new WordMacroProject(this, ReplaceSdkVbaBinary(data));
        EnsureOwnedVbaWritable();
        using OfficeOpcEditablePackage.Edit edit = model.Package.BeginEdit();
        DeleteOwnedVbaProject(model.Package, model.MainPartName, includePackageRoot: false);
        string id = AddVbaPart(model.Package, model.MainPartName, "vbaProject.bin", VbaProjectContentType, VbaProjectRelationship, (byte[])data.Clone());
        edit.Commit();
        model.MarkChanged();
        return new WordMacroProject(this, id);
    }

    internal void UpdateVbaBinary(byte[]? data, OfficeVbaWriteOptions options, bool ensureVbaData = false) {
        if (_ownedModel is not { } model) {
            UpdateSdkVbaBinary(data, options, ensureVbaData);
            return;
        }

        EnsureOwnedVbaWritable();
        if (options.MaximumRecoveryBytes < 1) throw new ArgumentOutOfRangeException(nameof(options.MaximumRecoveryBytes));
        WordPartView? project = GetVbaPart(out _);
        bool changed = data == null || project == null || !VbaBytesEqual(project, data);
        bool addVbaData = ensureVbaData && project?.FirstPart(VbaDataRelationship) == null;
        if (!changed && !addVbaData) return;
        OfficeOpcEditablePackage package = model.Package;
        string[] signatureIds = project == null || !changed ? Array.Empty<string>() : VbaSignatureRelationships(project).ToArray();
        if (signatureIds.Length > 0 && !options.AllowSignatureRemoval)
            throw new InvalidOperationException("Changing the VBA project invalidates its signatures. Explicit signature removal is required.");
        if (project != null) CheckVbaRecoveryBudget(project, options.MaximumRecoveryBytes);

        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        if (data == null) {
            DeleteOwnedVbaProject(package, model.MainPartName, includePackageRoot: false);
        } else {
            string? existing = project?.PartName;
            if (existing == null) {
                string id = AddVbaPart(package, model.MainPartName, "vbaProject.bin", VbaProjectContentType, VbaProjectRelationship, data);
                existing = package.GetRelationshipTarget(model.MainPartName, id)!;
            } else if (changed) {
                package.ReplacePart(existing, data, data.Length);
                if (signatureIds.Length > 0) {
                    var removed = new HashSet<string>(signatureIds, StringComparer.Ordinal);
                    WordPartView.RemoveOwnedPartRelationships(package, existing,
                        link => link.Attribute("Id") is { } id && removed.Contains(id), removeEmptyRelationshipsPart: true);
                }
            }
            if (addVbaData) AddVbaPart(package, existing, "vbaData.xml", VbaDataContentType, VbaDataRelationship,
                System.Text.Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?><wne:vbaSuppData xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\"/>"));
        }
        edit.Commit();
        model.MarkChanged();
    }

    internal void DeleteVbaBinary() {
        if (_ownedModel is not { } model) {
            DeleteSdkVbaBinary();
            return;
        }
        if (GetVbaPart(out _) == null) return;
        EnsureOwnedVbaWritable();
        using OfficeOpcEditablePackage.Edit edit = model.Package.BeginEdit();
        DeleteOwnedVbaProject(model.Package, model.MainPartName, includePackageRoot: true);
        edit.Commit();
        model.MarkChanged();
    }

    internal static void DeleteOwnedVbaProject(OfficeOpcEditablePackage package, string mainName, bool includePackageRoot) {
        string? part = WordPartView.ReadOwnedRelationships(package, mainName).FirstOrDefault(link => !link.IsExternal &&
            link.Type == VbaProjectRelationship && link.Target is { } target && package.PartExists(target) &&
            string.Equals(package.GetContentType(target), VbaProjectContentType, StringComparison.OrdinalIgnoreCase)).Target;
        if (part == null) return;
        if (includePackageRoot) {
            WordPartView.RemoveOwnedPartRelationships(package, null, link => MatchesTarget(link, OfficeOpcPartNames.GetRelationshipsPartName(null)));
        }
        WordPartView.RemoveOwnedPartRelationships(package, mainName, link => MatchesTarget(link, OfficeOpcPartNames.GetRelationshipsPartName(mainName)));

        bool MatchesTarget(OfficeXmlNode link, string relationshipsPart) =>
            link.Attribute("Type") == VbaProjectRelationship && !string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase) &&
            OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, link.Attribute("Target")) is { } target &&
            OfficeAsciiIgnoreCaseComparer.Instance.Equals(OfficeOpcPackage.GetPartIdentity(part), OfficeOpcPackage.GetPartIdentity(target));
    }

    private static string AddVbaPart(OfficeOpcEditablePackage package, string owner, string fileName, string contentType, string type, byte[] bytes) {
        string directory = owner.Substring(0, owner.LastIndexOf('/') + 1);
        string name = directory + fileName;
        for (int suffix = 2; package.PartExists(name); suffix++) {
            name = directory + Path.GetFileNameWithoutExtension(fileName) + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) + Path.GetExtension(fileName);
        }
        if (fileName.EndsWith(".bin", StringComparison.Ordinal)) package.AddDefaultContentType("bin", contentType);
        package.CreateBinaryPart(name, package.GetContentType(name) == contentType ? null : contentType, bytes);
        return package.AddRelationship(owner, type, OfficeOpcPartNames.GetRelativeTarget(owner, name), id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
    }

    internal static IEnumerable<string> VbaSignatureRelationships(WordPartView project) {
        foreach (WordPartRelationship relationship in project.Relationships) {
            if (project.GetPartById(relationship.Id) is { } part &&
                (relationship.Type.IndexOf("vbaProjectSignature", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    part.ContentType?.IndexOf("vbaProjectSignature", StringComparison.OrdinalIgnoreCase) >= 0))
                yield return relationship.Id;
        }
    }

    internal static byte[] ReadVbaPart(WordPartView part, long? limit = null) {
        using Stream input = part.Package.OpenPartContent(part, default);
        return OfficeStreamReader.ReadAllBytes(input, limit);
    }

    private static bool VbaBytesEqual(WordPartView project, byte[] data) {
        try {
            return ReadVbaPart(project, Math.Max(1L, data.LongLength)).SequenceEqual(data);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            return false;
        }
    }

    private static void CheckVbaRecoveryBudget(WordPartView root, long remaining) {
        foreach (WordPartView part in WordPackageView.EnumerateParts(new[] { root }, 1024)) {
            if (part.Relationships.Any(link => !link.IsExternal && (link.Type.EndsWith("/audio", StringComparison.Ordinal) ||
                link.Type.EndsWith("/video", StringComparison.Ordinal) || link.Type.EndsWith("/media", StringComparison.Ordinal))))
                throw new InvalidDataException("VBA recovery does not support media data-part reference relationships.");
            long length = part.Package.OwnedPackage.TryGetBinaryLength(part.PartName, out long known) ? known : ReadVbaPart(part, Math.Max(1L, remaining)).LongLength;
            remaining -= length;
            if (remaining < 0) throw new InvalidDataException("The VBA recovery subgraph exceeds the configured recovery byte limit.");
        }
    }

    private void EnsureOwnedVbaWritable() {
        if (IsOwnedReadOnly) throw new IOException("Cannot modify readonly container");
    }
}
