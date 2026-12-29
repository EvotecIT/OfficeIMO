using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    /// <summary>What a legacy XML or binary load could not carry into the model, reported through <see cref="VisioLoadOptions.OnReport"/>.</summary>
    private OfficeConversionReport? _importReport;

    /// <summary>The report of a legacy XML or binary import, for adapters that load through the internal stream path.</summary>
    internal OfficeConversionReport? ImportReport => _importReport;

    private static bool IsLegacyXmlPath(string path) =>
        Path.GetExtension(path).ToLowerInvariant() is ".vdx" or ".vsx" or ".vtx";

    private static bool TryGetLegacyXmlFamily(string path, out VisioPackageType family) {
        switch (Path.GetExtension(path).ToLowerInvariant()) {
            case ".vdx": family = VisioPackageType.Drawing; return true;
            case ".vsx": family = VisioPackageType.Stencil; return true;
            case ".vtx": family = VisioPackageType.Template; return true;
            default: family = VisioPackageType.Drawing; return false;
        }
    }

    /// <summary>Whether the bytes start like an XML document: an optional byte order mark, white space, then <c>&lt;</c>, or only white space so far.</summary>
    private static bool LooksLikeXml(byte[] bytes, int count) {
        int index = 0;
        if (count >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) index = 3;
        else if (count >= 2 && ((bytes[0] == 0xFF && bytes[1] == 0xFE) || (bytes[0] == 0xFE && bytes[1] == 0xFF))) return true;
        while (index < count && bytes[index] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') index++;
        // A head that is all whitespace can only be the start of an XML file; the XML reader judges the rest.
        return index < count ? bytes[index] == (byte)'<' : index > 0;
    }

    private static VisioPackageType LegacyXmlFamily(string? path, VisioLoadOptions options) {
        if (options.PackageType is { } requested) return requested;
        return path != null && TryGetLegacyXmlFamily(path, out VisioPackageType family) ? family : VisioPackageType.Drawing;
    }

    /// <summary>Imports Visio 2003 XML into the editable model with a fidelity report.</summary>
    private static VisioDocument LoadLegacyXml(byte[] bytes, VisioPackageType packageType, VisioLoadOptions options,
        CancellationToken cancellationToken) {
        VisioLegacyXmlCodec.ValidateFamily(packageType);
        VisioLoadLimits limits = options.Limits ?? throw new ArgumentNullException(nameof(options));
        if (limits.MaxLegacyXmlCharacters < 1 || limits.MaxLegacyXmlDepth < 1 || limits.MaxLegacyXmlElements < 1)
            throw new ArgumentOutOfRangeException(nameof(options), "Legacy XML limits must be positive.");
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new MemoryStream(bytes, writable: false);
        using var reader = XmlReader.Create(source, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
            MaxCharactersInDocument = limits.MaxLegacyXmlCharacters
        });
        using var bounded = new OfficeXmlLimitingReader(reader, "Visio XML", limits.MaxLegacyXmlDepth,
            limits.MaxLegacyXmlElements, limits.MaxLegacyXmlElements, cancellationToken);
        XDocument xml;
        try {
            xml = XDocument.Load(bounded, LoadOptions.PreserveWhitespace);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Office) {
            // The shared reader names its own budgets; the caller sets them through the legacy XML options.
            bool depth = exception.LimitName == "MaxDepth";
            throw new OfficeLimitExceededException(OfficeLimitOwners.Visio,
                depth ? nameof(VisioLoadLimits.MaxLegacyXmlDepth) : nameof(VisioLoadLimits.MaxLegacyXmlElements),
                depth ? limits.MaxLegacyXmlDepth : limits.MaxLegacyXmlElements, exception.Actual, exception.Message, exception);
        } catch (XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
            throw XmlCharacterLimit(nameof(VisioLoadLimits.MaxLegacyXmlCharacters), limits.MaxLegacyXmlCharacters, exception);
        }
        var report = new VisioXmlConversionReport();
        using MemoryStream normalized = VisioLegacyXmlCodec.ToPackage(xml, packageType, report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] packageBytes = normalized.ToArray();
        ValidatePackageSecurity(packageBytes, options);
        using VisioPackage package = VisioPackage.Open(normalized);
        VisioDocument document = LoadCore(package, null, cancellationToken, limits.MaxPackageXmlCharacters);
        report.Add("VDX_MODEL_PROFILE", "The existing Visio model interprets supported shapes, text, masters and connectors; formula evaluation and advanced rendering follow its documented profile.", OfficeConversionLossKind.Approximation);
        document._importReport = report;
        cancellationToken.ThrowIfCancellationRequested();
        return document;
    }

    /// <summary>Encodes the current drawing, stencil or template as Visio 2003 XML, adding what it can't carry to the save report.</summary>
    private byte[] RenderLegacyXml(OfficeSaveReport saved) {
        VisioLegacyXmlCodec.ValidateFamily(_packageType);
        var report = new VisioXmlConversionReport();
        using VisioPackage package = CreatePackage();
        ReportDroppedContent(package, saved);
        XDocument xml = VisioLegacyXmlCodec.FromPackage(package, report);
        saved.Add(report.Diagnostics);
        using var output = new MemoryStream();
        using (var writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new System.Text.UTF8Encoding(false), Indent = false })) xml.Save(writer);
        return output.ToArray();
    }
}
