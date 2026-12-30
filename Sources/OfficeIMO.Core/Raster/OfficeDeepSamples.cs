namespace OfficeIMO.Drawing;

/// <summary>
/// Collects what an eight-bit <see cref="OfficeRasterImage"/> cannot hold while a picture is decoded: the depth of the source
/// and, on request, its 16-bit samples.
/// </summary>
internal sealed class OfficeDeepSamples {
    /// <summary>Bits per channel of the source, or zero when the decoder does not tell.</summary>
    internal int SourceBits { get; set; }

    /// <summary>True when the caller can store 16-bit samples.</summary>
    internal bool Keep { get; set; }

    /// <summary>Straight-alpha RGBA in the size of the decoded image, when the decoder kept the samples.</summary>
    internal ushort[]? Rgba { get; set; }

    /// <summary>Allocates the 16-bit samples when they are wanted and fit beside everything else the decoder holds.</summary>
    /// <param name="deep">The request, if any.</param>
    /// <param name="width">Width of the decoded image.</param>
    /// <param name="height">Height of the decoded image.</param>
    /// <param name="retainedBytes">Memory held until the picture is encoded.</param>
    /// <param name="decodingBytes">Memory the decoder frees before the picture is encoded.</param>
    internal static ushort[]? Allocate(OfficeDeepSamples? deep, int width, int height, long retainedBytes, long decodingBytes) {
        if (deep is not { Keep: true, SourceBits: > 8 }) return null;
        long samples = (long)width * height * 4;
        long sampleBytes = samples * sizeof(ushort);
        // The encoded PNG can take as much memory again, twice while it is copied out of its stream, but only after decoding.
        return retainedBytes + sampleBytes + Math.Max(decodingBytes, 2 * sampleBytes) > OfficeRasterGuards.MaxDecodedBytes ? null : new ushort[samples];
    }

    internal static string ReducedMessage(int sourceBits) =>
        "The picture has " + sourceBits.ToString(System.Globalization.CultureInfo.InvariantCulture) + " bits per channel and was reduced to 8.";

    /// <summary>Adds the lost depth to the report of a saved picture. Black and white output, which nobody asks for to keep colors, has no such finding.</summary>
    internal static void ReportReduction(OfficeIMO.Core.Internal.OfficeSaveReport report, int sourceBits, OfficeImageExportFormat format) {
        if (sourceBits > 8 && format != OfficeImageExportFormat.Pbm)
            report.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.ContentApproximated, OfficeDiagnosticSeverity.Warning, ReducedMessage(sourceBits),
                format: "OfficeIMO.Drawing", lossKind: OfficeConversionLossKind.Approximation));
    }

    /// <summary>Rounds a 16-bit sample to eight bits.</summary>
    internal static byte ToByte(int sample) => (byte)((sample + 128) / 257);
}
