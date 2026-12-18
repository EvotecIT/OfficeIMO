using System.Reflection;
using System.Text;
using OfficeIMO.Archives;
using OfficeIMO.Csv;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Data.Parquet;
using OfficeIMO.Excel;
using OfficeIMO.Toml;
using OfficeIMO.Word;
using OfficeIMO.Yaml;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>
/// Readers and writers leave a stream the caller passed in open, as described under "Entry points" in
/// Docs/officeimo.api-design.md; <c>LeaveOpen = false</c> is the only way to hand the stream over.
/// </summary>
public sealed class StreamOwnershipContractTests {
    [Fact]
    public void LeaveOpenDefaultsToTrueOnEveryOptionsType() {
        string[] failures = OptionsContractTests.ShippedTypes()
            .Where(type => type.IsClass && !type.IsAbstract && type.GetConstructor(Type.EmptyTypes) != null)
            .Select(type => (type, property: type.GetProperty("LeaveOpen", BindingFlags.Public | BindingFlags.Instance)))
            .Where(item => item.property?.PropertyType == typeof(bool) && !(bool)item.property.GetValue(Activator.CreateInstance(item.type))!)
            .Select(item => item.type.FullName!)
            .ToArray();
        Assert.True(failures.Length == 0, "LeaveOpen must default to true so caller streams stay open:\n" + string.Join("\n", failures));
    }

    public static TheoryData<string> Factories() => new(Cases.Keys);

    [Theory]
    [MemberData(nameof(Factories))]
    public void ReadersAndWritersLeaveTheCallerStreamOpen(string factory) {
        (Func<byte[]> content, Action<Stream> use) = Cases[factory];
        var stream = new TrackingStream(content());
        use(stream);
        Assert.False(stream.Disposed, factory + " closed the caller's stream.");
    }

    private static readonly Dictionary<string, (Func<byte[]> Content, Action<Stream> Use)> Cases = new() {
        ["CsvDocument.CreateWriter"] = (Empty, stream => { using var writer = CsvDocument.CreateWriter(stream); writer.WriteTextRow(["a"], ["1"]); }),
        ["CsvDocument.OpenReader"] = (() => Utf8("a\n1\n"), stream => { using var reader = CsvDocument.OpenReader(stream); while (reader.Read()) { } }),
        ["TomlWriter"] = (Empty, stream => { using var writer = new TomlWriter(stream); }),
        ["TomlReader"] = (() => Utf8("a = 1\n"), stream => { using var reader = new TomlReader(stream); }),
        ["YamlWriter"] = (Empty, stream => { using var writer = new YamlWriter(stream); }),
        ["YamlReader"] = (() => Utf8("a: 1\n"), stream => { using var reader = new YamlReader(stream); }),
        ["StructuredDataReader.Open"] = (() => Utf8("[{\"a\":1}]"), stream => { using var reader = StructuredDataReader.Open(stream, DataFormat.Json); while (reader.Read()) { } }),
        ["ExcelDocument.CreateWriter"] = (Empty, stream => { using var writer = ExcelDocument.CreateWriter(stream); writer.WriteTable("T", new[] { new { A = 1 } }); }),
        ["ExcelDocument.OpenReader"] = (Workbook, stream => { using var reader = ExcelDocument.OpenReader(stream); }),
        ["WordDocument.CreateWriter"] = (Empty, stream => { using var writer = WordDocument.CreateWriter(stream); }),
        ["ArchiveWriter.Create"] = (Empty, stream => { using var writer = ArchiveWriter.Create(stream, ArchiveFormat.Zip); }),
        ["ArchiveReader.Open"] = (Archive, stream => { using var reader = ArchiveReader.Open(stream); }),
        ["ArchiveCodec.CreateCompressionStream"] = (Empty, stream => { using var gzip = ArchiveCodec.CreateCompressionStream(stream, ArchiveCompression.GZip); }),
        ["ParquetFile.CreateColumns"] = (Empty, stream => { using var writer = ParquetFile.CreateColumns(stream, [ParquetField.Primitive("a", ParquetType.Int32)]); }),
        ["ParquetFile.Open"] = (Parquet, stream => { using var reader = ParquetFile.Open(stream); }),
    };

    private static byte[] Empty() => [];

    private static byte[] Utf8(string text) => Encoding.UTF8.GetBytes(text);

    private static byte[] Workbook() => Written(stream => { using var writer = ExcelDocument.CreateWriter(stream); writer.WriteTable("T", new[] { new { A = 1 } }); });

    private static byte[] Archive() => Written(stream => { using var writer = ArchiveWriter.Create(stream, ArchiveFormat.Zip); writer.Add(ArchiveWriteEntry.File("a.txt", [1])); });

    private static byte[] Parquet() => Written(stream => { using var writer = ParquetFile.CreateColumns(stream, [ParquetField.Primitive("a", ParquetType.Int32)]); });

    private static byte[] Written(Action<Stream> write) {
        using var stream = new MemoryStream();
        write(stream);
        return stream.ToArray();
    }

    private sealed class TrackingStream : MemoryStream {
        public TrackingStream(byte[] content) {
            Write(content, 0, content.Length);
            Position = 0;
        }

        public bool Disposed { get; private set; }

        protected override void Dispose(bool disposing) {
            Disposed = true;
            base.Dispose(disposing);
        }
    }
}
