using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Pdf;
using OfficeIMO.Internal;

namespace OfficeIMO;

internal static partial class OfficeBatchExecutor {
    private static readonly JsonSerializerOptions ConfigurationJson = new() { IncludeFields = true,
        Converters = { new PdfConfigurationConverter(), new OfficeLengthFingerprintConverter(), new OfficeColorFingerprintConverter(), new CultureFingerprintConverter() } };
    private static readonly OfficeBatchConfigurationJsonContext ConfigurationContext = new(ConfigurationJson);

    // Append-style checkpoints do not describe the destinations derived by this naming rule.
    private static string CaptureConfiguration(OfficeBatchOptions settings) => Hash(string.Join("\n", Schema, "replace-source-extension.v1",
        settings.InputDirectory == null ? "selected-files" : OfficePathIdentity.GetPathIdentityKey(settings.InputDirectory),
        OfficePathIdentity.GetPathIdentityKey(settings.OutputDirectory), settings.TargetExtension));

    private const int FingerprintSaltBytes = 16;
    // OWASP's minimum for PBKDF2-HMAC-SHA1. Derived once per route and run.
    private const int FingerprintIterations = 1_300_000;

    private static string CreateFingerprintSalt() {
        var salt = new byte[FingerprintSaltBytes];
        using (var random = RandomNumberGenerator.Create()) random.GetBytes(salt);
        return OfficeRuntimeCompatibility.ToHexString(salt);
    }

    /// <summary>Rendering settings can hold PDF and document passwords, so receipts only record a salted, deliberately slow derivation of them.</summary>
    private sealed class RenderingFingerprints(OfficeBatchOptions settings, string salt) {
        private readonly ConcurrentDictionary<string, Lazy<string>> _routes = new(StringComparer.Ordinal);
        internal string Get(string routeId) => _routes.GetOrAdd(routeId, id => new Lazy<string>(() => OfficeRuntimeCompatibility.ToHexString(
            OfficeRuntimeCompatibility.DerivePbkdf2Sha1(Encoding.UTF8.GetBytes(CaptureRenderingConfiguration(settings, id)), Encoding.UTF8.GetBytes(salt), FingerprintIterations)))).Value;
    }

    private static string CaptureRenderingConfiguration(OfficeBatchOptions settings, string routeId) {
        OfficeConversionOptions options = settings.ConversionOptions.ForRoute(routeId);
        if (options.Theme != null)
            throw new NotSupportedException("A common Theme is execution-only and requires an ordinary batch without checkpoints.");
        if (options.HtmlPdf?.ResourceResolver != null || options.HtmlPdf?.TextShapingProvider != null || options.MarkdownPdf?.RemoteImageResolver != null ||
            options.MarkdownWord?.ImageSources.Resolver != null || options.HtmlWord?.StyleMissingHandler != null ||
            options.MarkdownPdf?.PdfOptions.ResourcePolicy.AllowRemoteResourceResolution == true ||
            options.HtmlPdf?.ResourcePolicy.AllowRemoteResourceResolution == true)
            throw new NotSupportedException("Runtime resource callbacks and remote resources require an ordinary batch without checkpoints.");
        if (options.MarkdownPdf?.PdfOptions.ResourcePolicy.AllowLocalFileAccess == true && !options.MarkdownPdf.RestrictLocalImagesToBaseDirectory)
            throw new NotSupportedException("Checkpointed Markdown resources must remain inside BaseDirectory. Unrestricted local resources require an ordinary batch without checkpoints.");
        if (options.HtmlLoad != null || options.PdfLoad?.Pipeline != null || options.PdfLoad?.AesCryptographyProvider != null)
            throw new NotSupportedException("Custom source parsers, semantic stages and runtime providers require an ordinary batch without checkpoints.");
        string? registered = OfficeConverter.CaptureRegisteredConfiguration(routeId, options);
        if (!OfficeConverter.IsBuiltinRoute(routeId)) {
            string identity = (registered ?? throw new NotSupportedException("The registered route cannot fingerprint its runtime configuration."))
                + "\n" + settings.MaxXmlCharactersInPart.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (options.Culture != null) identity += "\nCulture=" + JsonSerializer.Serialize(options.Culture, ConfigurationContext.CultureInfo);
            if (options.EpubSave != null) identity += "\nEpubSave=" + OfficeBatchRendererSettings.DescribeEpub(options.EpubSave);
            return Hash(identity);
        }
        using var hash = SHA256.Create();
        using (var stream = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write)) {
            JsonSerializer.Serialize(stream, new OfficeBatchRenderingConfiguration(routeId, settings.OutputProfile, OfficeBatchRendererSettings.Capture(options),
                Environment.MachineName, routeId is "odg-pdf" or "visio-pdf" or "docx-pdf" or "xlsx-pdf" or "pptx-pdf"
                    ? settings.MaxXmlCharactersInPart : 0), ConfigurationContext.OfficeBatchRenderingConfiguration);
            stream.FlushFinalBlock();
        }
        return OfficeRuntimeCompatibility.ToHexString(hash.Hash!);
    }

    internal sealed class PdfConfigurationConverter : JsonConverter<PdfCreateOptions> {
        public override PdfCreateOptions Read(ref Utf8JsonReader reader, Type type, JsonSerializerOptions options) => throw new NotSupportedException();
        public override void Write(Utf8JsonWriter writer, PdfCreateOptions value, JsonSerializerOptions options) {
            if (value.TextShapingProvider != null)
                throw new NotSupportedException("Runtime text shaping providers require an ordinary batch without checkpoints. Embedded font settings support checkpoints.");
            if (value.Encryption?.AesCryptographyProvider != null)
                throw new NotSupportedException("Runtime cryptography providers require an ordinary batch without checkpoints.");
            writer.WriteStartObject();
            writer.WritePropertyName("Settings");
            JsonSerializer.Serialize(writer, value, OfficeBatchPdfSettingsJsonContext.Default.PdfOptions);
            writer.WriteString("ExplicitSettings", value.CheckpointExplicitSettings);
            writer.WriteStartArray("EmbeddedStandardFonts");
            foreach (PdfEmbeddedFont font in value.CheckpointEmbeddedFonts) {
                writer.WriteStartObject();
                writer.WriteString("Slot", font.Font.ToString());
                writer.WriteString("Name", font.FontName);
                writer.WriteBoolean("SyntheticOblique", font.SyntheticOblique);
                writer.WriteString("ProgramSha256", OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(font.DataSnapshot)));
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteEndObject();
        }
    }

    // Include every regular file: Markdown identifies images by bytes, not filename extensions.
    // Reject links so native resource reads cannot escape the fingerprinted tree.
    private static async Task<string> CaptureResourceIdentityAsync(string root, string input, long maximumBytes, CancellationToken token) {
        var resources = new List<(string Path, string Hash)>();
        string inputIdentity = OfficePathIdentity.GetPathIdentityKey(input);
        long bytes = 0;
        foreach (string path in Discover(root, true, token, rejectLinks: true)) {
            // The primary input has its own immutable/retryable hash; do not also make it configuration.
            if (OfficePathIdentity.GetPathIdentityKey(path) == inputIdentity) continue;
            if (resources.Count >= OfficeHtmlResourceResolver.MaximumReferencedResourceCount)
                throw new InvalidDataException("The source resource directory exceeds the checkpoint resource limit.");
            EnsureNoLinks(path);
            using (var file = OpenWithinRoot(path, root, 81920)) bytes = checked(bytes + file.Length);
            if (bytes > maximumBytes) throw new OfficeLimitExceededException("batch", "MaxInputBytes", maximumBytes, message: "The source resources exceed the checkpoint byte budget.");
            resources.Add((OfficePathIdentity.GetPathIdentityKey(path), await HashFileAsync(path, root, "MaxInputBytes", maximumBytes, token).ConfigureAwait(false)));
        }
        return Hash(string.Join("\n", resources.OrderBy(item => item.Path, StringComparer.Ordinal).Select(item => item.Path + "\0" + item.Hash)));
    }

    private static async Task VerifyResourcesAsync(string? root, string input, string? expected, long limit, CancellationToken token) {
        if (root != null && await CaptureResourceIdentityAsync(root, input, limit, token).ConfigureAwait(false) != expected)
            throw new InvalidDataException("Conversion resources changed before publication; no output was replaced.");
    }
}

/// <summary>Writes physical checkpoint dimensions as exact signed whole EMUs.</summary>
internal sealed class OfficeLengthFingerprintConverter : JsonConverter<OfficeLength> {
    public override OfficeLength Read(ref Utf8JsonReader reader, Type type, JsonSerializerOptions options) =>
        throw new NotSupportedException("Rendering fingerprints are write-only.");

    public override void Write(Utf8JsonWriter writer, OfficeLength value, JsonSerializerOptions options) =>
        writer.WriteNumberValue(value.ToEmus());
}

/// <summary>Writes the name of a culture and the number and date settings a caller can change on a copy of it.</summary>
internal sealed class CultureFingerprintConverter : JsonConverter<System.Globalization.CultureInfo> {
    public override System.Globalization.CultureInfo Read(ref Utf8JsonReader reader, Type type, JsonSerializerOptions options) =>
        throw new NotSupportedException("Rendering fingerprints are write-only.");

    public override void Write(Utf8JsonWriter writer, System.Globalization.CultureInfo value, JsonSerializerOptions options) {
        System.Globalization.NumberFormatInfo number = value.NumberFormat;
        System.Globalization.DateTimeFormatInfo date = value.DateTimeFormat;
        writer.WriteStartArray();
        writer.WriteStringValue(value.Name);
        writer.WriteStringValue(date.Calendar.GetType().Name);
        // Decides the century of a two-digit year read from CSV.
        writer.WriteNumberValue(date.Calendar.TwoDigitYearMax);
        foreach (int[] groups in new[] { number.NumberGroupSizes, number.CurrencyGroupSizes, number.PercentGroupSizes })
            writer.WriteStringValue(string.Join(",", groups));
        // The formatted samples cover the separators and the patterns for signs, percent and currency.
        foreach (string format in new[] { "N", "C", "P", "E", "G" }) {
            writer.WriteStringValue(1234567.891.ToString(format, number));
            writer.WriteStringValue((-1234567.891).ToString(format, number));
        }
        foreach (string text in new[] { number.PositiveSign, number.NaNSymbol, number.PositiveInfinitySymbol, number.NegativeInfinitySymbol,
            date.ShortDatePattern, date.LongDatePattern, date.ShortTimePattern, date.LongTimePattern, date.FullDateTimePattern, date.YearMonthPattern, date.MonthDayPattern,
            date.DateSeparator, date.TimeSeparator, date.AMDesignator, date.PMDesignator }
            .Concat(date.MonthNames).Concat(date.AbbreviatedMonthNames).Concat(date.MonthGenitiveNames).Concat(date.AbbreviatedMonthGenitiveNames)
            .Concat(date.DayNames).Concat(date.AbbreviatedDayNames)) writer.WriteStringValue(text);
        writer.WriteEndArray();
    }
}

/// <summary>Retains unresolved roles and exact literal RGB channels in rendering identities.</summary>
internal sealed class OfficeColorFingerprintConverter : JsonConverter<OfficeColor> {
    public override OfficeColor Read(ref Utf8JsonReader reader, Type type, JsonSerializerOptions options) =>
        throw new NotSupportedException("Rendering fingerprints are write-only.");

    public override void Write(Utf8JsonWriter writer, OfficeColor value, JsonSerializerOptions options) {
        writer.WriteStartArray();
        writer.WriteNumberValue((int)value.Role);
        if (!value.IsThemeRole) {
            var channels = value.ToNormalizedRgb();
            writer.WriteNumberValue(channels.R);
            writer.WriteNumberValue(channels.G);
            writer.WriteNumberValue(channels.B);
            writer.WriteNumberValue(value.A);
        }
        writer.WriteEndArray();
    }
}
