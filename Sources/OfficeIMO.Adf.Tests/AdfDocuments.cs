namespace OfficeIMO.Adf.Tests;

/// <summary>Builds test documents from top-level nodes.</summary>
internal static class AdfDocuments {
    public static AdfDocument Of(IEnumerable<AdfNode> content) {
        AdfDocument document = AdfDocument.Create();
        foreach (AdfNode node in content) document.AddContent(node);
        return document;
    }
}
