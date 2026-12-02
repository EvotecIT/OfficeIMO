using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.OpenXml.Internal;
using System.Diagnostics.CodeAnalysis;
using System.IO.Packaging;
using System.Reflection;

namespace OfficeIMO.Word;

public partial class WordDocument {
    [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.NonPublicProperties)]
    private static readonly Type SdkVbaPackageType = typeof(OpenXmlPackage);

    private string ReplaceSdkVbaBinary(byte[] data) {
        MainDocumentPart main = _wordprocessingDocument.MainDocumentPart
            ?? throw new InvalidOperationException("The document does not contain a main document part.");
        if (main.VbaProjectPart != null) main.DeletePart(main.VbaProjectPart);
        VbaProjectPart part = main.AddNewPart<VbaProjectPart>();
        using var source = new MemoryStream(data, writable: false);
        part.FeedData(source);
        return main.GetIdOfPart(part);
    }

    private void UpdateSdkVbaBinary(byte[]? data, OfficeVbaWriteOptions options, bool ensureVbaData) {
        MainDocumentPart main = _wordprocessingDocument.MainDocumentPart ?? throw new InvalidOperationException("MainDocumentPart is missing.");
        if (data == null) {
            if (main.VbaProjectPart is { } part) OfficeVbaProjectPartEditor.Remove(main, part, options);
            return;
        }
        Action<VbaProjectPart>? initialize = ensureVbaData && main.VbaProjectPart?.VbaDataPart == null ? part => {
            VbaDataPart vbaData = part.AddNewPart<VbaDataPart>();
            vbaData.VbaSuppData = new DocumentFormat.OpenXml.Office.Word.VbaSuppData();
            vbaData.VbaSuppData.Save();
        } : null;
        OfficeVbaProjectPartEditor.Apply(main, main.VbaProjectPart, data, options, out _, initialize);
    }

    private void DeleteSdkVbaBinary() {
        WordprocessingDocument document = _wordprocessingDocument;
        MainDocumentPart? main = document.MainDocumentPart;
        if (main?.VbaProjectPart is not { } part) return;
        PropertyInfo? packageProperty = SdkVbaPackageType.GetProperty("Package", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
        if (packageProperty?.GetValue(document) is Package package) {
            foreach (PackageRelationship relationship in package.GetRelationshipsByType(VbaProjectRelationship).ToArray()) {
                if (relationship.TargetUri == part.Uri) package.DeleteRelationship(relationship.Id);
            }
        }
        main.DeletePart(part);
    }
}
