using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write;

internal static partial class LegacyXlsWriter {
    /// <summary>The BIFF8 font, format, XF and style records derived once from generated workbook styles.</summary>
    internal sealed class StreamingStyles {
        private StreamingStyles(byte[][] fonts, byte[][] formats, byte[][] cellFormats, byte[][] styles, ushort[] cellStyles) {
            Fonts = fonts; Formats = formats; CellFormats = cellFormats; Styles = styles; CellStyles = cellStyles;
        }

        internal byte[][] Fonts { get; }
        internal byte[][] Formats { get; }
        internal byte[][] CellFormats { get; }
        internal byte[][] Styles { get; }
        /// <summary>BIFF XF indexes for the five generated tabular cell styles.</summary>
        internal ushort[] CellStyles { get; }

        /// <summary>Converts the generated stylesheet through the workbook style tables used by every XLS save.</summary>
        internal static StreamingStyles Create(string stylesXml, OfficeTheme theme) {
            byte[] markup = Encoding.UTF8.GetBytes(stylesXml);
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            var styles = new OfficeXmlNode(tree, tree.Root);
            const int main = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode font = styles.Child(main, "fonts").Child(main, "font");
            LegacyXlsFontTable fonts = LegacyXlsFontTable.CreateStreaming(font, theme, out ushort fontIndex);
            LegacyXlsStyleTable table = LegacyXlsStyleTable.CreateStreaming(styles, fontIndex);
            return new StreamingStyles(fonts.FontRecords.ToArray(), table.FormatRecords.ToArray(), table.CellFormatRecords.ToArray(),
                table.StyleRecords.ToArray(), Enumerable.Range(0, LegacyXlsStyleTable.StreamingStyleCount).Select(index => table.GetBiffStyleIndex((uint)index)).ToArray());
        }
    }

    /// <summary>Stages BIFF records without retaining source rows. Shared strings are used when requested or for text over 255 characters.</summary>
    internal sealed class StreamingWorkbook : IDisposable {
        private readonly ExcelDateSystem _dateSystem;
        private readonly StreamingStyles _styles;
        private readonly bool _inlineText;
        private readonly ExcelStreamingFormulas _formulas;
        private static LegacyXlsDirectSharedStringBuilder? _cachedStrings;
        private LegacyXlsDirectSharedStringBuilder? _leasedStrings;
        private readonly LegacyXlsDirectSharedStringBuilder _strings;
        private readonly List<StreamingSheet> _sheets = new();
        private readonly List<string> _names = new();

        /// <summary>Exclusively leases a cleared shared-string workspace.</summary>
        internal StreamingWorkbook(ExcelDateSystem dateSystem, StreamingStyles styles, bool useSharedStrings, ExcelStreamingFormulas formulas) {
            _formulas = formulas; _dateSystem = dateSystem; _styles = styles; _inlineText = !useSharedStrings;
            _leasedStrings = Interlocked.Exchange(ref _cachedStrings, null) ?? new LegacyXlsDirectSharedStringBuilder();
            _strings = _leasedStrings;
        }

        internal ExcelTabularRowSink AddSheet(string name, int columns, double[]? dateColumnWidths) {
            // The facade has already resolved and registered this exact name.
            if (name.Length > 31) throw new NotSupportedException("Native XLS saving supports worksheet names up to 31 characters.");
            _names.Add(name);
            var sheet = new StreamingSheet(columns, dateColumnWidths, _styles.CellStyles, _strings, _inlineText, _formulas);
            _sheets.Add(sheet);
            return sheet;
        }

        /// <summary>Writes the globals, then publishes them and each sheet's owned buffers straight into the compound file.</summary>
        /// <param name="destination">Stream that receives the workbook.</param>
        /// <param name="checkLength">Rejects the completed size before the destination changes.</param>
        internal void Complete(Stream destination, Action<long> checkLength) {
            // The SST estimate counts string bytes only. CONTINUE headers and split-string option bytes add
            // 5 bytes per 8,224-byte record, and EXTSST up to about 1 KiB; without that room the buffer would
            // double, which on .NET Framework allocates a second full-size array on every save.
            long estimate = _strings.EstimatedSerializedBytes;
            long capacity = 16_384L + estimate + estimate / 1_024L + 8_192L;
            if (capacity > int.MaxValue) throw OfficeBinaryWriteRefusal.Unwritable("The native XLS workbook exceeds 2 GiB.");
            using var globals = new DirectTabularWorkbookStream((int)capacity);
            var boundSheets = new List<long>(_sheets.Count);
            byte[] tabIds = new byte[_names.Count * 2];
            for (int index = 0; index < _names.Count; index++) WriteUInt16(tabIds, index * 2, checked((ushort)(index + 1)));
            WriteWorkbookGlobals(globals, tabIds, _names.Select(name => BuildBoundSheetPayload(0, name, 0)).ToList(),
                _styles.Fonts, _styles.Formats, _styles.CellFormats, _styles.Styles,
                LegacyXlsExternSheetTable.CreateStreaming(_names, _formulas.References), _strings.Build(reuseEntries: true), _dateSystem,
                CancellationToken.None, boundSheets, _formulas.References.FutureFunctions);
            byte[] globalsBuffer = globals.Buffer;
            var segments = new List<ArraySegment<byte>> { new(globalsBuffer, 0, checked((int)globals.Length)) };
            long position = globals.Length;
            for (int index = 0; index < _sheets.Count; index++) {
                if (position + _sheets[index].CellTableLength > OfficeCompoundFileWriter.MaximumVersion3StreamLength) ThrowWorkbookStreamTooLarge();
                WriteUInt32(globalsBuffer, checked((int)boundSheets[index] + 4), checked((uint)position));
                position = _sheets[index].AddSegments(segments, position);
            }
            if (position > OfficeCompoundFileWriter.MaximumVersion3StreamLength) ThrowWorkbookStreamTooLarge();
            var streams = new List<OfficeCompoundStream>(1) { new(GetWorkbookStreamName(null), segments) };
            OfficeCompoundWriterLayout layout = OfficeCompoundWriterLayout.Create(streams);
            long length = OfficeCompoundFileWriter.GetSerializedLength(layout);
            checkLength(length);
            ExcelDocument.PrepareDestinationStreamForWrite(destination);
            Stream target = destination is OfficeLimitedWriteStream limited ? limited.Inner : destination;
            if (target.GetType() == typeof(MemoryStream) && ((MemoryStream)target).Capacity < length) {
                if (length > int.MaxValue) throw OfficeBinaryWriteRefusal.Unwritable("A compound file returned as a byte array cannot exceed 2 GiB.");
                ((MemoryStream)target).Capacity = checked((int)length);
            }
            OfficeCompoundFileWriter.Write(destination, layout, rootClassId: null);
        }

        private static void ThrowWorkbookStreamTooLarge() => throw CreateWorkbookTooLargeException();

        /// <summary>Disposes sheet buffers and releases the shared-string lease once.</summary>
        public void Dispose() {
            try {
                foreach (var sheet in _sheets) sheet.Dispose();
            } finally {
                ReleaseSharedStrings();
            }
        }

        /// <summary>Clears this workbook's text before returning its exclusive shared-string workspace.</summary>
        private void ReleaseSharedStrings() {
            LegacyXlsDirectSharedStringBuilder? strings = Interlocked.Exchange(ref _leasedStrings, null);
            if (strings != null && strings.ClearForReuse()) {
                Interlocked.CompareExchange(ref _cachedStrings, strings, null);
            }
        }
    }
}
