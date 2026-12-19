using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfIncrementalAnnotationEditorTests {
    [Fact]
    public void UpdatingOnePropertyKeepsTheStoredColorSpaceOfTheOthers() {
        byte[] source = System.Text.Encoding.ASCII.GetBytes(
            "%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Annots [4 0 R] >>\nendobj\n" +
            "4 0 obj\n<< /Type /Annot /Subtype /Square /Rect [20 20 80 80] /C [0 1 1 0] /IC [0.5] /Contents (Old) >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 5 >>\n%%EOF\n");
        PdfDocument document = PdfDocument.Load(source);

        document.Annotations.Update(4, new PdfAnnotationUpdateOptions { Contents = "New", RegenerateAppearance = true });

        PdfAnnotation annotation = Assert.Single(document.Reader.Annotations());
        Assert.Equal("New", annotation.Contents);
        Assert.Equal(new[] { 0D, 1D, 1D, 0D }, annotation.ColorComponents);
        Assert.Equal(new[] { 0.5D }, annotation.InteriorColorComponents);
        Assert.True(annotation.Color!.Value.ToNormalizedRgb().R > 0.8D && annotation.Color.Value.ToNormalizedRgb().G < 0.3D);
        Assert.Equal(OfficeColor.FromNormalizedRgb(0.5, 0.5, 0.5), annotation.InteriorColor);
        Assert.Throws<ArgumentException>(() => document.Annotations.Update(4, new PdfAnnotationUpdateOptions { Color = OfficeColor.FromRgba(255, 0, 0, 128) }));
    }

    [Fact]
    public void CertifiedP3AnnotationUpdateUsesAppendOnlyRevision() {
        (byte[] signedPdf, int annotationObjectNumber) = BuildCertifiedAnnotatedPdf(
            PdfCertificationPermissionLevel.FormFillingAnnotationsAndSignatures);

        PdfAnnotationEditResult result = PdfAnnotationEditor.UpdateAnnotation(
            signedPdf,
            annotationObjectNumber,
            new PdfAnnotationUpdateOptions {
                Contents = "Updated after certification",
                AllowResidualDataInAppendOnly = true
            });

        Assert.Equal(PdfMutationExecutionMode.AppendOnly, result.MutationPlan.ExecutionMode);
        Assert.NotNull(result.SignatureMutationReport);
        Assert.True(result.SignatureMutationReport!.IsPreservedAppendOnlyMutation);
        Assert.True(HasExactPrefix(result.Bytes, signedPdf));
        PdfAnnotation annotation = Assert.Single(PdfInspector.Inspect(result.Bytes).GetAnnotationsBySubtype("Text"));
        Assert.Equal("Updated after certification", annotation.Contents);
    }

    [Fact]
    public void CertifiedP3AnnotationRemovalUsesAppendOnlyRevision() {
        (byte[] signedPdf, _) = BuildCertifiedAnnotatedPdf(
            PdfCertificationPermissionLevel.FormFillingAnnotationsAndSignatures);

        PdfAnnotationEditResult result = PdfAnnotationEditor.RemoveAnnotations(
            signedPdf,
            new PdfAnnotationRemovalOptions {
                Subtype = "Text",
                AllowResidualDataInAppendOnly = true
            });

        Assert.True(result.Applied);
        Assert.Equal(PdfMutationExecutionMode.AppendOnly, result.MutationPlan.ExecutionMode);
        Assert.True(result.SignatureMutationReport!.IsPreservedAppendOnlyMutation);
        Assert.Empty(PdfInspector.Inspect(result.Bytes).GetAnnotationsBySubtype("Text"));
    }

    [Fact]
    public void CertifiedP3AnnotationRemovalRejectsResidualDataByDefault() {
        (byte[] signedPdf, _) = BuildCertifiedAnnotatedPdf(
            PdfCertificationPermissionLevel.FormFillingAnnotationsAndSignatures);

        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
            PdfAnnotationEditor.RemoveAnnotations(
                signedPdf,
                new PdfAnnotationRemovalOptions { Subtype = "Text" }));

        Assert.Contains("prior revisions", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void CertifiedP2BlocksAnnotationMutation() {
        (byte[] signedPdf, int annotationObjectNumber) = BuildCertifiedAnnotatedPdf(
            PdfCertificationPermissionLevel.FormFillingAndSignatures);

        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfAnnotationEditor.UpdateAnnotation(
                signedPdf,
                annotationObjectNumber,
                new PdfAnnotationUpdateOptions { Contents = "Forbidden update" }));
        PdfMutationPlan plan = exception.Plan;

        Assert.False(plan.CanExecute);
        Assert.Contains("AppendOnly.ActionBlocked.Annotations", plan.BlockerCodes);
        Assert.Contains("AppendOnly.ActionBlocked.Annotations", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UnsignedAnnotationUpdateReturnsFullRewritePreservationProof() {
        byte[] pdf = BuildAnnotatedPdf(out int annotationObjectNumber);

        PdfAnnotationEditResult result = PdfAnnotationEditor.UpdateAnnotation(
            pdf,
            annotationObjectNumber,
            new PdfAnnotationUpdateOptions { Title = "Updated reviewer" });

        Assert.Equal(PdfMutationExecutionMode.FullRewrite, result.MutationPlan.ExecutionMode);
        Assert.NotNull(result.RewritePreservationReport);
        Assert.Null(result.SignatureMutationReport);
        Assert.True(result.RewritePreservationReport!.IsPreserved);
    }

    [Fact]
    public void UnsignedMarkupUpdateRewritesGeometryAndRegeneratesAppearance() {
        byte[] pdf = PdfDocument.Create()
            .HighlightAnnotation("Review", width: 120, height: 14)
            .Paragraph(paragraph => paragraph.AddText("Source"))
            .ToBytes();
        int objectNumber = Assert.Single(PdfInspector.Inspect(pdf).GetAnnotationsBySubtype("Highlight")).ObjectNumber!.Value;

        PdfAnnotationEditResult result = PdfAnnotationEditor.UpdateAnnotation(pdf, objectNumber, new PdfAnnotationUpdateOptions {
            Rectangle = new[] { 20D, 30D, 140D, 50D },
            QuadPoints = new[] { 20D, 50D, 140D, 50D, 20D, 30D, 140D, 30D },
            RegenerateAppearance = true
        });
        PdfAnnotation annotation = Assert.Single(PdfInspector.Inspect(result.Bytes).GetAnnotationsBySubtype("Highlight"));

        Assert.Equal(new[] { 20D, 30D, 140D, 50D }, new[] { annotation.X1, annotation.Y1, annotation.X2, annotation.Y2 });
        Assert.Equal(new[] { 20D, 50D, 140D, 50D, 20D, 30D, 140D, 30D }, annotation.QuadPoints);
        Assert.True(annotation.HasNormalAppearance);
    }

    [Fact]
    public void AnnotationCreationAndUpdateRoundTripRicherVisualStyles() {
        byte[] source = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Styled annotation")).ToBytes();
        PdfAnnotationEditResult created = PdfDocument.Load(source).Annotations.Add(new PdfAnnotationCreateOptions {
            Subtype = "Square",
            Rectangle = new[] { 20D, 30D, 140D, 80D },
            InteriorColor = OfficeColor.FromNormalizedRgb(0.2D, 0.4D, 0.6D),
            Opacity = 0.65D,
            BorderWidth = 3D,
            BorderStyle = PdfBorderStyle.Dashed,
            BorderDashPattern = new[] { 5D, 2D }
        });
        PdfAnnotation annotation = Assert.Single(PdfInspector.Inspect(created.Bytes).GetAnnotationsBySubtype("Square"));

        Assert.Equal(new[] { 0.2D, 0.4D, 0.6D }, annotation.InteriorColorComponents);
        Assert.Equal(0.65D, annotation.Opacity);
        Assert.Equal(3D, annotation.BorderWidth);
        Assert.Equal("Dashed", annotation.BorderStyle);
        Assert.Equal(new[] { 5D, 2D }, annotation.BorderDashPattern);

        PdfAnnotationEditResult updated = PdfDocument.Load(created.Bytes).Annotations.Update(annotation.ObjectNumber!.Value, new PdfAnnotationUpdateOptions {
            InteriorColor = OfficeColor.FromRgb(204, 204, 204),
            Opacity = 0.4D,
            BorderWidth = 1.5D,
            BorderStyle = PdfBorderStyle.Underline
        });
        PdfAnnotation readback = Assert.Single(PdfInspector.Inspect(updated.Bytes).GetAnnotationsBySubtype("Square"));

        Assert.Equal(OfficeColor.FromRgb(204, 204, 204), readback.InteriorColor);
        Assert.Equal(0.4D, readback.Opacity);
        Assert.Equal(1.5D, readback.BorderWidth);
        Assert.Equal("Underline", readback.BorderStyle);
        Assert.Empty(readback.BorderDashPattern);
        Assert.DoesNotContain("/D [5 2]", PdfEncoding.Latin1GetString(updated.Bytes), StringComparison.Ordinal);

        Assert.Throws<ArgumentException>(() => PdfDocument.Load(source).Annotations.Add(new PdfAnnotationCreateOptions {
            Subtype = "Square",
            Rectangle = new[] { 20D, 30D, 140D, 80D },
            BorderStyle = PdfBorderStyle.Dashed,
            BorderDashPattern = new[] { 0D, 0D }
        }));
    }

    [Fact]
    public void CertifiedP3GeometryAndAppearanceUpdateUsesAppendOnlyRevision() {
        (byte[] signedPdf, int annotationObjectNumber) = BuildCertifiedHighlightPdf();

        PdfAnnotationEditResult result = PdfAnnotationEditor.UpdateAnnotation(signedPdf, annotationObjectNumber, new PdfAnnotationUpdateOptions {
            Rectangle = new[] { 24D, 40D, 144D, 56D },
            QuadPoints = new[] { 24D, 56D, 144D, 56D, 24D, 40D, 144D, 40D },
            RegenerateAppearance = true,
            AllowResidualDataInAppendOnly = true
        });

        Assert.Equal(PdfMutationExecutionMode.AppendOnly, result.MutationPlan.ExecutionMode);
        Assert.True(result.SignatureMutationReport!.IsPreservedAppendOnlyMutation);
        Assert.True(HasExactPrefix(result.Bytes, signedPdf));
        PdfAnnotation annotation = Assert.Single(PdfInspector.Inspect(result.Bytes).GetAnnotationsBySubtype("Highlight"));
        Assert.True(annotation.HasNormalAppearance);
        Assert.Equal(24D, annotation.X1);
    }

    private static (byte[] Pdf, int AnnotationObjectNumber) BuildCertifiedAnnotatedPdf(
        PdfCertificationPermissionLevel permission) {
        byte[] source = BuildAnnotatedPdf(out int annotationObjectNumber);
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source,
            new PdfExternalSignatureOptions {
                Profile = PdfSignatureProfile.Certification,
                CertificationPermission = permission,
                FieldName = "Certification",
                ReservedSignatureContentsBytes = 512
            });
        byte[] signed = PdfIncrementalUpdater.ApplyExternalSignature(preparation, new byte[] { 0x30, 0x01, 0x00 });
        return (signed, annotationObjectNumber);
    }

    private static (byte[] Pdf, int AnnotationObjectNumber) BuildCertifiedHighlightPdf() {
        byte[] source = PdfDocument.Create().HighlightAnnotation("Review", 120, 14).Paragraph(p => p.AddText("Source")).ToBytes();
        int objectNumber = Assert.Single(PdfInspector.Inspect(source).GetAnnotationsBySubtype("Highlight")).ObjectNumber!.Value;
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(source, new PdfExternalSignatureOptions {
            Profile = PdfSignatureProfile.Certification,
            CertificationPermission = PdfCertificationPermissionLevel.FormFillingAnnotationsAndSignatures,
            FieldName = "Certification",
            ReservedSignatureContentsBytes = 512
        });
        return (PdfIncrementalUpdater.ApplyExternalSignature(preparation, new byte[] { 0x30, 0x01, 0x00 }), objectNumber);
    }

    private static byte[] BuildAnnotatedPdf(out int annotationObjectNumber) {
        byte[] pdf = PdfDocument.Create()
            .TextAnnotation("Original review note", width: 24, height: 24)
            .Paragraph(paragraph => paragraph.AddText("Annotated source"))
            .ToBytes();
        annotationObjectNumber = Assert.Single(PdfInspector.Inspect(pdf).GetAnnotationsBySubtype("Text")).ObjectNumber!.Value;
        return pdf;
    }

    private static bool HasExactPrefix(byte[] value, byte[] prefix) {
        if (value.Length < prefix.Length) return false;
        for (int i = 0; i < prefix.Length; i++) {
            if (value[i] != prefix[i]) return false;
        }

        return true;
    }
}
