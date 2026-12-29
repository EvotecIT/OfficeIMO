using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Excel.Tests;

/// <summary>Reading several sheets, one after another or in any order, gives what reading each sheet alone gives.</summary>
public sealed class ExcelSheetsInOrderTests {
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const int RowCount = 700;

    [Theory]
    [InlineData("", new[] { 0, 1, 2, 3, 4, 5 })]
    [InlineData("x:", new[] { 0, 1, 2, 3, 4, 5 })]
    [InlineData("", new[] { 0, 1, 5, 2, 3, 4, 3 })]
    [InlineData("", new[] { 1, 2 })]
    public void SheetsKeepTheirOwnCells(string prefix, int[] order) {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(CreateWorkbook(prefix)));
        foreach (int sheet in order) {
            ExcelCellValueInfo[] cells = document.Sheets[sheet].EnumerateCells().ToArray();
            Assert.Equal(RowCount * 3, cells.Length);
            for (int row = 1; row <= RowCount; row++) {
                Assert.Equal($"text {(row + sheet) % 50}", cells[row * 3 - 3].Value);
                Assert.Equal(1000d * sheet + row, cells[row * 3 - 2].Value);
                Assert.Equal(row % 3 == 1
                    ? ExcelDateSystemConverter.FromSerial(40000 + row, ExcelDateSystem.NineteenHundred) : (object)(40000d + row), cells[row * 3 - 1].Value);
            }
        }
    }

    [Fact]
    public void ADamagedSheetFailsOnlyWhenItIsRead() {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(CreateWorkbook("", damagedSheet: 3)));
        for (int sheet = 0; sheet < 6; sheet++) {
            if (sheet == 3) Assert.Throws<InvalidDataException>(() => document.Sheets[3].EnumerateCells().Count());
            else Assert.Equal(RowCount * 3, document.Sheets[sheet].EnumerateCells().Count());
        }
    }

    [Theory]
    [InlineData("<styleSheet><broken></styleSheet>", null)]
    [InlineData(null, "<sst><broken></sst>")]
    [InlineData("<styleSheet><broken></styleSheet>", "<sst><broken></sst>")]
    [InlineData("<styleSheet xmlns=\"" + Main + "\"><cellXfs count=\"1\"><xf numFmtId=\"0\"/></cellXfs></styleSheet>", null)]
    public void DamagedStylesAndTextReadTheSameOnOneThread(string? styles, string? strings) {
        // Padding makes the table large enough to be read beside the other one.
        string padding = new string(' ', 200_000);
        byte[] workbook = CreateWorkbook("", styles: styles?.Replace("</styleSheet>", padding + "</styleSheet>"),
            strings: strings?.Replace("</sst>", padding + "</sst>"));

        Assert.Equal(ReadFirstSheet(ExcelExecutionMode.Sequential), ReadFirstSheet(new ExcelReaderOptions().Execution.Mode));

        string ReadFirstSheet(ExcelExecutionMode mode) {
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook));
            var options = new ExcelReaderOptions();
            options.Execution.Mode = mode;
            try {
                return string.Join("|", document.Sheets[0].EnumerateCells(options).Select(static cell => cell.Value));
            } catch (Exception exception) {
                return exception.GetType() + ": " + exception.Message;
            }
        }
    }

    [Fact]
    public void TheNextSheetIsReadAheadOnlyAfterTwoInOrder() {
        using ExcelReaderPackage package = ExcelReaderPackage.Open(OpenXmlPackagePartBufferReader.TryOpen(CreateWorkbook("", damagedSheet: 5))!);
        var options = new ExcelReaderOptions();

        Read(0);
        Assert.Null(package.ReadAheadPartName);
        Read(1);
        AssertReadsAhead(2);
        Read(2);
        AssertReadsAhead(3);
        // Leaving the order keeps the waiting sheet, and a new run replaces it.
        Read(0);
        AssertReadsAhead(3);
        Read(1);
        AssertReadsAhead(2);

        options.Execution.Mode = ExcelExecutionMode.Sequential;
        Read(3);
        AssertReadsAhead(2);

        void AssertReadsAhead(int sheet) {
            if (ExcelExecutionPolicy.SupportsBackgroundProcessing) Assert.EndsWith($"/sheet{sheet + 1}.xml", package.ReadAheadPartName);
            else Assert.Null(package.ReadAheadPartName);
        }

        void Read(int sheet) {
            string part = package.GetWorksheetRelationships().Single(item => item.RelationshipId == $"r{sheet + 1}").PartName;
            Assert.True(package.TryReadWorksheet(package.Parts, part, int.MaxValue, options, default,
                out byte[]? buffer, out int length, out _));
            Assert.Contains($"<v>{1000 * sheet + RowCount}</v>", Encoding.UTF8.GetString(buffer!, 0, length));
            OpenXmlPartBufferPool.Return(buffer);
        }
    }

    [Fact]
    public void CancelingStopsAPartThatEndsInEmptyBlocks() {
        // Content, then a megabyte of empty deflate blocks that inflate to nothing.
        byte[] content = Encoding.UTF8.GetBytes(new string('a', 1000));
        byte[] payload = new byte[5 + content.Length + 5 * 200_000 + 5];
        WriteStoredBlock(0, content, isLast: false);
        for (int block = 0; block < 200_000; block++) WriteStoredBlock(5 + content.Length + 5 * block, Array.Empty<byte>(), isLast: false);
        WriteStoredBlock(payload.Length - 5, Array.Empty<byte>(), isLast: true);
        byte[] bytes = CreateDeflatedPackage("part.xml", payload, content);
        using var package = new CancelingStream(bytes);
        using OpenXmlPackagePartBufferReader index = OpenXmlPackagePartBufferReader.TryOpen(bytes)!;
        // Reading ahead uses its own reader over the same package.
        using OpenXmlPackagePartBufferReader parts = index.TryOpenIndependent(package)!;

        Assert.True(parts.TryRead("part.xml", int.MaxValue, default, out byte[]? buffer, out int length));
        Assert.Equal(content, buffer!.Take(length));
        OpenXmlPartBufferPool.Return(buffer);
        Assert.False(parts.HasOrdinarySize("part.xml", 0, int.MaxValue));

        // From .NET 11 on, ZipArchive reads the part and finishes the blocks first; the size check above bounds them there.
        if (Environment.Version.Major >= 11) return;
        package.CancelAt = package.BytesRead + 100_000;
        Assert.ThrowsAny<OperationCanceledException>(() => parts.TryRead("part.xml", int.MaxValue, package.Token, out _, out _));
        Assert.InRange(package.BytesRead, package.CancelAt, package.CancelAt + 200_000);

        void WriteStoredBlock(int offset, byte[] bytes, bool isLast) {
            payload[offset] = isLast ? (byte)1 : (byte)0;
            BitConverter.GetBytes((ushort)bytes.Length).CopyTo(payload, offset + 1);
            BitConverter.GetBytes((ushort)~bytes.Length).CopyTo(payload, offset + 3);
            bytes.CopyTo(payload, offset + 5);
        }
    }

    /// <summary>
    /// Writes a package with one deflated part. <see cref="ZipArchive"/> can't store a finished payload: .NET Framework
    /// compresses it again even without compression.
    /// </summary>
    private static byte[] CreateDeflatedPackage(string name, byte[] payload, byte[] content) {
        byte[] path = Encoding.ASCII.GetBytes(name);
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, Encoding.ASCII, leaveOpen: true)) {
            writer.Write(0x04034B50);
            WriteEntryFields();
            writer.Write(path);
            writer.Write(payload);
            int directory = (int)stream.Position;
            writer.Write(0x02014B50);
            writer.Write((ushort)20); // version made by
            WriteEntryFields();
            writer.Write(new byte[14]); // comment length, disk, attributes and the offset of the first entry
            writer.Write(path);
            int directoryLength = (int)stream.Position - directory;
            writer.Write(0x06054B50);
            writer.Write(0); // disk numbers
            writer.Write((ushort)1);
            writer.Write((ushort)1);
            writer.Write(directoryLength);
            writer.Write(directory);
            writer.Write((ushort)0);

            void WriteEntryFields() {
                writer.Write((ushort)20); // version needed
                writer.Write((ushort)0); // flags
                writer.Write((ushort)8); // deflate
                writer.Write(0x00210000); // 1 January 1980
                writer.Write(OfficeIMO.Drawing.OfficeCrc32.Compute(content, 0, content.Length)); // .NET 11 checks it
                writer.Write(payload.Length);
                writer.Write(content.Length);
                writer.Write((ushort)path.Length);
                writer.Write((ushort)0); // extra field length
            }
        }
        return stream.ToArray();
    }

    /// <summary>Cancels its token once this many bytes have been read.</summary>
    private sealed class CancelingStream : MemoryStream {
        private readonly CancellationTokenSource _cancellation = new();

        internal CancelingStream(byte[] bytes) : base(bytes) { }

        internal CancellationToken Token => _cancellation.Token;

        internal long BytesRead { get; private set; }

        internal long CancelAt { get; set; } = long.MaxValue;

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if ((BytesRead += read) >= CancelAt) _cancellation.Cancel();
            return read;
        }
    }

    private static byte[] CreateWorkbook(string prefix, int damagedSheet = -1, string? styles = null, string? strings = null) {
        string declaration = prefix.Length == 0 ? "xmlns" : "xmlns:" + prefix.TrimEnd(':');
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            string sheetTypes = string.Concat(Enumerable.Range(1, 6).Select(static sheet =>
                $"<Override PartName=\"/xl/worksheets/sheet{sheet}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"));
            Write("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                + "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>"
                + "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>"
                + sheetTypes + "</Types>");
            const string relationships = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
            Write("_rels/.rels", relationships + $"<Relationship Id=\"r1\" Type=\"{Office}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            // The relationships are listed backwards: only the workbook's sheet order counts.
            Write("xl/_rels/workbook.xml.rels", relationships + string.Concat(Enumerable.Range(1, 6).Reverse().Select(static sheet =>
                    $"<Relationship Id=\"r{sheet}\" Type=\"{Office}/worksheet\" Target=\"worksheets/sheet{sheet}.xml\"/>"))
                + $"<Relationship Id=\"s\" Type=\"{Office}/styles\" Target=\"styles.xml\"/>"
                + $"<Relationship Id=\"t\" Type=\"{Office}/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>");
            Write("xl/workbook.xml", $"<workbook xmlns=\"{Main}\" xmlns:r=\"{Office}\"><sheets>" + string.Concat(Enumerable.Range(1, 6).Select(static sheet =>
                $"<sheet name=\"Sheet{sheet}\" sheetId=\"{sheet}\" r:id=\"r{sheet}\"/>")) + "</sheets></workbook>");
            // Style 1 is a date and every other one a number; the table is large enough to be read beside the text.
            Write("xl/styles.xml", styles ?? $"<styleSheet xmlns=\"{Main}\"><cellXfs count=\"3000\">" + string.Concat(Enumerable.Range(0, 3000).Select(static style =>
                $"<xf numFmtId=\"{(style == 1 ? 14 : 0)}\" fontId=\"0\"/>")) + "</cellXfs></styleSheet>");
            Write("xl/sharedStrings.xml", strings ?? $"<sst xmlns=\"{Main}\">" + string.Concat(Enumerable.Range(0, 50).Select(static text =>
                $"<si><t>text {text}</t></si>")) + "</sst>");
            for (int sheet = 0; sheet < 6; sheet++) {
                var rows = new StringBuilder();
                for (int row = 1; row <= RowCount; row++) {
                    rows.Append($"<{prefix}row r=\"{row}\"><{prefix}c r=\"A{row}\" s=\"{row * 7 % 3000}\" t=\"s\"><{prefix}v>{(row + sheet) % 50}</{prefix}v></{prefix}c>")
                        .Append($"<{prefix}c r=\"B{row}\" s=\"{row % 2 * 2}\"><{prefix}v>{1000 * sheet + row}</{prefix}v></{prefix}c>")
                        .Append($"<{prefix}c r=\"C{row}\" s=\"{row % 3}\"><{prefix}v>{40000 + row}</{prefix}v></{prefix}c></{prefix}row>");
                }
                string worksheet = $"<{prefix}worksheet {declaration}=\"{Main}\"><{prefix}dimension ref=\"A1:C{RowCount}\"/><{prefix}sheetData>{rows}</{prefix}sheetData></{prefix}worksheet>";
                Write($"xl/worksheets/sheet{sheet + 1}.xml", worksheet);
            }

            void Write(string name, string xml) {
                using Stream entry = archive.CreateEntry(name).Open();
                byte[] bytes = Encoding.UTF8.GetBytes(xml);
                entry.Write(bytes, 0, bytes.Length);
            }
        }
        byte[] package = stream.ToArray();
        if (damagedSheet >= 0) DamageCompressedPart(package, $"xl/worksheets/sheet{damagedSheet + 1}.xml");
        return package;
    }

    /// <summary>Overwrites the start of the part's compressed data with an invalid deflate block.</summary>
    private static void DamageCompressedPart(byte[] package, string name) {
        byte[] path = Encoding.ASCII.GetBytes(name);
        int start = package.AsSpan().IndexOf(path) + path.Length;
        package.AsSpan(start, 64).Fill(0xFF);
    }
}
