using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Services.Pdf;

/// <summary>Loads file inspection sources and leaves live documents under caller ownership.</summary>
internal static class PdfInspectionSource {
    internal static void Visit(PSCmdlet command, string source, string[] path, string[] literalPath,
        PdfDocument? document, PdfLoadOptions? options, SecureString? password, bool ignoreRestrictions, Action<PdfDocument> inspect,
        PdfExtractionOutput? output = null) {
        if (source == "Document") {
            if (document?.FilePath is string filePath) output?.Reserve(filePath);
            inspect(document ?? throw new PSArgumentException("Provide a live -Document."));
            return;
        }
        bool literal = source == "LiteralPath";
        var read = PdfCommandUtilities.CreateReadOptions(options, password, ignoreRestrictions);
        if (OfficeSwitch.Get(command.MyInvocation.BoundParameters, "IgnorePermissionRestrictions") is bool ignore)
            read = PdfCommandUtilities.WithPermissionPolicy(read, ignore ? PdfPermissionPolicy.IgnoreRestrictions : PdfPermissionPolicy.Enforce);
        var files = OfficePath.ResolveInputs(command, literal ? literalPath : path, literal);
        // Protect the entire selection before extracting the first attachment.
        if (output != null) {
            foreach (var file in files) output.Reserve(file);
        }
        foreach (var file in files) {
            using var owned = PdfDocument.Load(file, read);
            inspect(owned);
        }
    }
}
