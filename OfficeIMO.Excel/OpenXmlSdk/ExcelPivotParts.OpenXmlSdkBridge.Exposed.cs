using System.Globalization;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace OfficeIMO.Excel;

internal static partial class ExcelPivotParts {
    // The SDK DOM is only consulted for callers that explicitly borrow the package.
    internal static string? ReadExposedPivotMarkup(this OpenXmlPart part) {
        if (!ExposedPackages.TryGetValue(part.OpenXmlPackage, out _)) return null;
        long maximum = part.OpenXmlPackage.MaxCharactersInPart;
        if (!part.IsRootElementLoaded) return ReadPartText(part, maximum);

        string edited = ReadDomText(part.RootElement, maximum);
        if (part.PivotCompatibilityNamespaceResolver() is not { } compatibility) return edited;
        string raw = ReadPartText(part, maximum);
        return raw.Contains("AlternateContent", StringComparison.Ordinal) || raw.Contains("Ignorable", StringComparison.Ordinal)
            || raw.Contains("ProcessContent", StringComparison.Ordinal)
            ? PivotXml.Element.MergeExposedCompatibilityMarkup(raw, edited, compatibility, maximum)
            : edited;
    }

    private static string ReadPartText(OpenXmlPart part, long maximum) {
        using Stream source = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = new StreamReader(source, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        if (maximum == 0) return reader.ReadToEnd();

        var buffer = new char[4096];
        var markup = new StringBuilder();
        long remaining = maximum;
        while (remaining > 0) {
            int read = reader.Read(buffer, 0, (int)Math.Min(remaining, buffer.Length));
            if (read == 0) return markup.ToString();
            markup.Append(buffer, 0, read);
            remaining -= read;
        }
        if (reader.Peek() >= 0) throw CharacterLimitExceeded();
        return markup.ToString();
    }

    private static string ReadDomText(OpenXmlPartRootElement root, long maximum) {
        if (maximum == 0) return root.OuterXml;
        using var output = new LimitedMarkupWriter(maximum);
        using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { OmitXmlDeclaration = true })) {
            root.WriteTo(writer);
        }
        return output.ToString();
    }

    private static XmlException CharacterLimitExceeded() => new("The pivot part exceeds the configured character limit.");

    private sealed class LimitedMarkupWriter(long maximum) : StringWriter(CultureInfo.InvariantCulture) {
        public override void Write(char value) {
            CheckLimit(1);
            base.Write(value);
        }

        public override void Write(string? value) {
            CheckLimit(value?.Length ?? 0);
            base.Write(value);
        }

        public override void Write(char[] buffer, int index, int count) {
            CheckLimit(count);
            base.Write(buffer, index, count);
        }

        private void CheckLimit(int count) {
            if (count > maximum - GetStringBuilder().Length) throw CharacterLimitExceeded();
        }
    }
}
