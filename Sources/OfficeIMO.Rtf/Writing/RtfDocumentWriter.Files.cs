namespace OfficeIMO.Rtf.Writing;

internal static partial class RtfDocumentWriter {
    private static void WriteFileTable(StringBuilder builder, RtfDocument document, int unicodeSkipCount) {
        if (document.FileReferences.Count == 0) return;

        builder.Append(@"{\*\filetbl");
        foreach (RtfFileReference file in document.FileReferences.OrderBy(file => file.Id)) {
            builder.Append(@"{\file\fid");
            builder.Append(file.Id.ToString(CultureInfo.InvariantCulture));
            AppendOptionalTwips(builder, @"\frelative", file.RelativePathStart);
            AppendOptionalTwips(builder, @"\fosnum", file.OperatingSystemNumber);
            WriteFileSource(builder, file.Sources);
            builder.Append(' ');
            builder.Append(EscapeText(file.Path, unicodeSkipCount));
            builder.Append('}');
        }

        builder.Append('}');
    }

    private static void WriteFileSource(StringBuilder builder, RtfFileSources sources) {
        if ((sources & RtfFileSources.Mac) == RtfFileSources.Mac) {
            builder.Append(@"\fvalidmac");
        }

        if ((sources & RtfFileSources.Dos) == RtfFileSources.Dos) {
            builder.Append(@"\fvaliddos");
        }

        if ((sources & RtfFileSources.Ntfs) == RtfFileSources.Ntfs) {
            builder.Append(@"\fvalidntfs");
        }

        if ((sources & RtfFileSources.Hpfs) == RtfFileSources.Hpfs) {
            builder.Append(@"\fvalidhpfs");
        }

        if ((sources & RtfFileSources.Network) == RtfFileSources.Network) {
            builder.Append(@"\fnetwork");
        }
    }
}
