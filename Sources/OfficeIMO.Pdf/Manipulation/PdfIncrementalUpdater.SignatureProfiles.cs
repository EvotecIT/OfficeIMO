using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfIncrementalUpdater {
    internal static PdfSignatureProfile ResolveSignatureProfile(PdfExternalSignatureOptions options) {
        if (options.SubFilter == PdfExternalSignatureSubFilter.DocumentTimestamp) {
            if (options.Profile == PdfSignatureProfile.Certification) {
                throw new ArgumentException("Certification signatures cannot use the document timestamp subfilter.", nameof(options));
            }

            return PdfSignatureProfile.DocumentTimestamp;
        }

        int profile = (int)options.Profile;
        if (profile < (int)PdfSignatureProfile.Approval || profile > (int)PdfSignatureProfile.DocumentTimestamp) {
            throw new ArgumentOutOfRangeException(nameof(options), options.Profile, "Unsupported PDF signature profile.");
        }

        if (options.Profile == PdfSignatureProfile.Certification) {
            int permission = (int)options.CertificationPermission;
            if (permission < 1 || permission > 3) {
                throw new ArgumentOutOfRangeException(nameof(options), options.CertificationPermission, "Certification permission must map to DocMDP /P 1, 2, or 3.");
            }
        }

        return options.Profile;
    }

    private static PdfExternalSignatureSubFilter ResolveSignatureSubFilter(PdfExternalSignatureOptions options) {
        PdfSignatureProfile profile = ResolveSignatureProfile(options);
        if (profile == PdfSignatureProfile.DocumentTimestamp) {
            return PdfExternalSignatureSubFilter.DocumentTimestamp;
        }

        return options.SubFilter;
    }

    private static void ApplySignatureProfile(
        byte[] sourcePdf,
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary catalog,
        PdfDictionary signatureField,
        ExistingSignatureField? existingField,
        int signatureObjectNumber,
        PdfExternalSignatureOptions options,
        PdfSignatureProfile profile,
        PdfLoadOptions readOptions,
        ref int nextObjectNumber,
        ref bool catalogChanged,
        HashSet<int> changedObjects,
        CancellationToken cancellationToken) {
        if (profile == PdfSignatureProfile.Certification) {
            ApplyCertificationReference(
                objects,
                catalog,
                signatureObjectNumber,
                ref catalogChanged,
                changedObjects);
        }

        if (options.VisibleAppearance is not null) {
            if (profile == PdfSignatureProfile.DocumentTimestamp) {
                throw new ArgumentException("Document timestamp signatures do not support visible approval widgets.", nameof(options));
            }

            ApplyVisibleSignatureAppearance(
                sourcePdf,
                objects,
                signatureField,
                existingField,
                options.FieldName,
                options.VisibleAppearance,
                readOptions,
                ref nextObjectNumber,
                changedObjects,
                cancellationToken);
        }
    }

    private static void ApplyCertificationReference(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary catalog,
        int signatureObjectNumber,
        ref bool catalogChanged,
        HashSet<int> changedObjects) {
        PdfDictionary permissions;
        if (catalog.Items.TryGetValue("Perms", out PdfObject? permissionsObject) &&
            permissionsObject is PdfReference permissionsReference &&
            ResolveDictionary(objects, permissionsReference) is PdfDictionary referencedPermissions) {
            permissions = referencedPermissions;
            changedObjects.Add(permissionsReference.ObjectNumber);
        } else if (catalog.Items.TryGetValue("Perms", out permissionsObject) &&
            ResolveDictionary(objects, permissionsObject) is PdfDictionary directPermissions) {
            permissions = directPermissions;
            catalogChanged = true;
        } else {
            permissions = new PdfDictionary();
            catalog.Items["Perms"] = permissions;
            catalogChanged = true;
        }

        permissions.Items["DocMDP"] = new PdfReference(signatureObjectNumber, 0);
    }

    private static void ApplyVisibleSignatureAppearance(
        byte[] sourcePdf,
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary signatureField,
        ExistingSignatureField? existingField,
        string fieldName,
        PdfVisibleSignatureAppearanceOptions options,
        PdfLoadOptions readOptions,
        ref int nextObjectNumber,
        HashSet<int> changedObjects,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ValidateVisibleAppearance(options);
        PdfReadDocument document = PdfReadDocument.Open(sourcePdf, readOptions, cancellationToken);
        // A field that is already on a page keeps its place.
        PdfDictionary? existingWidget = existingField?.Widget;
        (int pageNumber, double fieldWidth, double fieldHeight) = existingWidget is null
            ? (options.PageNumber, options.Width, options.Height)
            : ReadSignatureWidgetPlace(objects, document, existingWidget, existingField!.WidgetReference!, fieldName, options);
        if (pageNumber > document.Pages.Count) {
            throw new ArgumentOutOfRangeException(nameof(options), "Visible signature page exceeds the document page count.");
        }

        PdfReadPage page = document.Pages[pageNumber - 1];
        int pageObjectNumber = page.ObjectNumber;
        if (!objects.TryGetValue(pageObjectNumber, out PdfIndirectObject? pageObject) ||
            pageObject.Value is not PdfDictionary pageDictionary) {
            throw new InvalidOperationException("Visible signature target page object could not be resolved.");
        }

        string appearanceText = string.IsNullOrWhiteSpace(options.Text) ? fieldName : options.Text!;
        // The appearance is laid out as the page is displayed, so text and image stay upright on a rotated page.
        int rotation = page.RotationDegrees;
        bool sideways = rotation == 90 || rotation == 270;
        double width = sideways ? fieldHeight : fieldWidth;
        double height = sideways ? fieldWidth : fieldHeight;
        double imageWidth = options.TextBesideImage && options.ShowText ? width * 0.4D : width;

        PdfWriter.PdfImageStream? imageStream = null;
        int? imageObjectNumber = null;
        byte[]? imageBytes = options.GetImageBytes();
        if (imageBytes is not null) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDocument.PreparedImage prepared = PdfDocument.PrepareImageDocumentSource(imageBytes, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            if (!PdfWriter.TryBuildImageStream(
                    prepared,
                    imageWidth,
                    height,
                    cancellationToken,
                    out PdfWriter.PdfImageStream preparedStream,
                    out string? unsupportedReason)) {
                throw new NotSupportedException(unsupportedReason ?? "Visible signature image format is not supported.");
            }
            cancellationToken.ThrowIfCancellationRequested();

            imageStream = preparedStream;
            int nextImageObjectNumber = nextObjectNumber;
            imageObjectNumber = PdfWriter.AddImageXObjectResource(preparedStream, stream => {
                int number = nextImageObjectNumber++;
                objects[number] = new PdfIndirectObject(number, 0, stream);
                changedObjects.Add(number);
                return number;
            }, PdfFileAssembler.ResolveFileVersion(PdfSyntax.GetHeaderVersion(sourcePdf), document.CatalogVersion));
            nextObjectNumber = nextImageObjectNumber;
        }

        SignatureTextLayout? text = null;
        if (options.ShowText && options.Font is not null) {
            double margin = Math.Min(6D, width * 0.1D);
            double left = imageStream is not null && options.TextBesideImage ? imageWidth + (margin / 2D) : margin;
            text = CreateSignatureTextLayout(options.Font, appearanceText, options.FontSize, left, width - left - margin,
                height * 0.92D, objects, ref nextObjectNumber, changedObjects, cancellationToken);
        }
        int appearanceObjectNumber = nextObjectNumber++;

        objects[appearanceObjectNumber] = new PdfIndirectObject(
            appearanceObjectNumber,
            0,
            BuildVisibleAppearanceStream(options, width, height, rotation, imageWidth, imageStream, imageObjectNumber, text));
        changedObjects.Add(appearanceObjectNumber);

        var appearanceDictionary = new PdfDictionary();
        appearanceDictionary.Items["N"] = new PdfReference(appearanceObjectNumber, 0);
        if (existingWidget is not null) {
            existingWidget.Items["AP"] = appearanceDictionary;
            changedObjects.Add(existingField!.WidgetReference!.ObjectNumber);
            return;
        }

        PdfArray annotations = EnsurePageAnnotations(objects, pageDictionary, changedObjects);
        PdfReference signatureFieldReference = FindSignatureFieldReference(signatureField, objects, changedObjects);
        annotations.Items.Add(signatureFieldReference);
        changedObjects.Add(pageObjectNumber);

        signatureField.Items["Type"] = new PdfName("Annot");
        signatureField.Items["Subtype"] = new PdfName("Widget");
        signatureField.Items["Rect"] = CreateRectangle(options.X, options.Y, options.Width, options.Height);
        signatureField.Items["P"] = new PdfReference(pageObjectNumber, pageObject.Generation);
        signatureField.Items["F"] = new PdfNumber(4);
        signatureField.Items["AP"] = appearanceDictionary;
    }

    private static PdfReference FindSignatureFieldReference(
        PdfDictionary signatureField,
        Dictionary<int, PdfIndirectObject> objects,
        HashSet<int> changedObjects) {
        foreach (KeyValuePair<int, PdfIndirectObject> entry in objects) {
            if (ReferenceEquals(entry.Value.Value, signatureField)) {
                changedObjects.Add(entry.Key);
                return new PdfReference(entry.Key, entry.Value.Generation);
            }
        }

        throw new InvalidOperationException("Visible signature field object was not registered before page annotation wiring.");
    }

    private static PdfArray EnsurePageAnnotations(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary pageDictionary,
        HashSet<int> changedObjects) {
        if (pageDictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject)) {
            if (annotationsObject is PdfReference annotationsReference &&
                ResolveObject(objects, annotationsReference) is PdfArray referencedAnnotations) {
                changedObjects.Add(annotationsReference.ObjectNumber);
                return referencedAnnotations;
            }

            if (ResolveObject(objects, annotationsObject) is PdfArray directAnnotations) {
                return directAnnotations;
            }
        }

        var annotations = new PdfArray();
        pageDictionary.Items["Annots"] = annotations;
        return annotations;
    }

    private static PdfStream BuildVisibleAppearanceStream(
        PdfVisibleSignatureAppearanceOptions options,
        double width,
        double height,
        int rotation,
        double imageWidth,
        PdfWriter.PdfImageStream? imageStream,
        int? imageObjectNumber,
        SignatureTextLayout? text) {
        var resources = new PdfDictionary();
        if (options.ShowText) {
            var fonts = new PdfDictionary();
            fonts.Items["F1"] = text?.Font ?? throw new InvalidOperationException("The embedded signature appearance font was not prepared.");
            resources.Items["Font"] = fonts;
        }
        if (imageObjectNumber.HasValue) {
            var xObjects = new PdfDictionary();
            xObjects.Items["Im1"] = new PdfReference(imageObjectNumber.Value, 0);
            resources.Items["XObject"] = xObjects;
        }
        var dictionary = new PdfDictionary();
        dictionary.Items["Type"] = new PdfName("XObject");
        dictionary.Items["Subtype"] = new PdfName("Form");
        dictionary.Items["FormType"] = new PdfNumber(1);
        dictionary.Items["BBox"] = CreateRectangle(0, 0, width, height);
        if (rotation != 0) dictionary.Items["Matrix"] = CreateUprightMatrix(rotation, width, height);
        dictionary.Items["Resources"] = resources;

        var content = new StringBuilder();
        content.Append("q\n");
        if (options.ShowBackground) {
            content.Append(FormatColor(options.BackgroundColor)).Append(" rg 0 0 ")
                .Append(Format(width)).Append(' ')
                .Append(Format(height)).Append(" re f\n");
        }

        if (imageStream is not null && imageObjectNumber.HasValue) {
            double innerWidth = imageWidth - (options.ImagePadding * 2D);
            double innerHeight = height - (options.ImagePadding * 2D);
            if (innerWidth <= 0D || innerHeight <= 0D) {
                throw new ArgumentOutOfRangeException(nameof(options), "Visible signature image padding leaves no drawable image area.");
            }

            OfficeImageRenderPlan plan = OfficeImageRenderPlan.CreateBottomLeft(
                imageStream.LayoutPixelWidth,
                imageStream.LayoutPixelHeight,
                options.ImagePadding,
                options.ImagePadding,
                innerWidth,
                innerHeight,
                options.ImageFit);
            OfficeImagePlacement placement = plan.ImagePlacement;
            content.Append("q\n");
            if (plan.RequiresTargetClip) {
                content.Append(Format(options.ImagePadding)).Append(' ')
                    .Append(Format(options.ImagePadding)).Append(' ')
                    .Append(Format(innerWidth)).Append(' ')
                    .Append(Format(innerHeight)).Append(" re W n\n");
            }
            new ContentStreamBuilder(content)
                .TransformMatrix(PdfWriter.GetImagePlacementTransform(imageStream, placement))
                .XObject("Im1").RestoreState();
        }

        if (options.ShowText) {
            double textY = Math.Max(Math.Min(2D, height * 0.1D), (height - text!.TextHeight) / 2D) + text.TextHeight - text.FontSize;
            content.Append("BT ").Append(FormatColor(options.TextColor)).Append(" rg /F1 ")
                .Append(Format(text.FontSize)).Append(" Tf ").Append(Format(text.Left)).Append(' ').Append(Format(textY)).Append(" Td");
            if (text.EncodedLines.Count > 1) content.Append(' ').Append(Format(text.Leading)).Append(" TL");
            for (int i = 0; i < text.EncodedLines.Count; i++) {
                content.Append(i == 0 ? " <" : " T* <").Append(text.EncodedLines[i]).Append("> Tj");
            }
            content.Append(" ET\n");
        }
        if (options.ShowBorder) {
            content.Append(FormatColor(options.BorderColor)).Append(" RG 1 w 0.5 0.5 ")
                .Append(Format(Math.Max(0, width - 1))).Append(' ')
                .Append(Format(Math.Max(0, height - 1))).Append(" re S\n");
        }
        content.Append("Q\n");
        return new PdfStream(dictionary, PdfEncoding.Latin1GetBytes(content.ToString()));
    }

    /// <summary>Turns the appearance against the page rotation. Its transformed bounds keep the origin as their corner.</summary>
    private static PdfArray CreateUprightMatrix(int rotation, double width, double height) {
        double[] values = rotation switch {
            90 => new[] { 0D, 1D, -1D, 0D, height, 0D },
            180 => new[] { -1D, 0D, 0D, -1D, width, height },
            _ => new[] { 0D, -1D, 1D, 0D, 0D, width }
        };
        var matrix = new PdfArray();
        foreach (double value in values) matrix.Items.Add(new PdfNumber(value));
        return matrix;
    }

    private static PdfArray CreateRectangle(double x, double y, double width, double height) {
        var rectangle = new PdfArray();
        rectangle.Items.Add(new PdfNumber(x));
        rectangle.Items.Add(new PdfNumber(y));
        rectangle.Items.Add(new PdfNumber(x + width));
        rectangle.Items.Add(new PdfNumber(y + height));
        return rectangle;
    }

    private static void ValidateVisibleAppearance(PdfVisibleSignatureAppearanceOptions options) {
        if (options.ShowText && options.Font is null) {
            throw new ArgumentException("Visible signature text requires an embedded TrueType Font. Set VisibleAppearance.Font or set ShowText to false for an image-only appearance.", nameof(options));
        }
        ValidateFinite(options.X, nameof(options.X));
        ValidateFinite(options.Y, nameof(options.Y));
        ValidateFinite(options.Width, nameof(options.Width));
        ValidateFinite(options.Height, nameof(options.Height));
        ValidateFinite(options.FontSize, nameof(options.FontSize));
        ValidateFinite(options.ImagePadding, nameof(options.ImagePadding));
        if (options.ImagePadding < 0D) {
            throw new ArgumentOutOfRangeException(nameof(options), "Visible signature image padding must be non-negative.");
        }
        if (options.ImageFit != OfficeImageFit.Stretch &&
            options.ImageFit != OfficeImageFit.Contain &&
            options.ImageFit != OfficeImageFit.Cover) {
            throw new ArgumentOutOfRangeException(nameof(options), "Unsupported visible signature image fit mode.");
        }
    }

    private static void ValidateFinite(double value, string parameterName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(parameterName, "Visible signature geometry must be finite.");
        }
    }

    private static string FormatColor(global::OfficeIMO.OfficeColor color) =>
        Format(PdfThemeColors.Rgb(color).R) + " " + Format(PdfThemeColors.Rgb(color).G) + " " + Format(PdfThemeColors.Rgb(color).B);

    // Pages with enlarged units need the extra decimals: 9 points can be a thousandth of a unit.
    private static string Format(double value) => value.ToString("0.########", CultureInfo.InvariantCulture);
}
