using System.Globalization;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>
/// Writes the selected instance of a CFF2 font as a standalone OpenType file with a CID-keyed CFF table, where every
/// character identifier is the glyph identifier.
/// </summary>
/// <remarks>
/// Like an instance of a variable TrueType font it starts without outlines, and <see cref="BuildInstanceWithGlyphs"/>
/// adds the ones a document paints.
/// </remarks>
internal sealed partial class OfficeOpenTypeCffFont {
    private const int MaximumInstanceCharStringBytes = ushort.MaxValue;
    private const int CharsetOperator = 15, CharStringsOperator = 17, PrivateOperator = 18, DefaultWidthOperator = 20;
    private const int FontBoxOperator = 5, FontMatrixOperator = 1207, RosOperator = 1230, CidCountOperator = 1234, FdArrayOperator = 1236, FdSelectOperator = 1237;
    private const byte EndCharOperator = 14;
    private static readonly ConditionalWeakTable<byte[], OfficeOpenTypeCffFont> StaticFontSources = new();
    private readonly object _staticDataSync = new();
    private readonly Dictionary<int, InstanceOutline?> _instanceOutlines = new();
    private const int MaximumInstanceOutlineBytes = 32 * 1024 * 1024;
    private int _instanceOutlineBytes;
    private byte[]? _staticData;
    private bool _staticDataUnavailable;

    bool IOfficeGlyphRunFontProgram.TryGetStaticFontData(out byte[] data, OfficeTrueTypeVariations.WorkBudget? work, CancellationToken cancellationToken) {
        if (!IsVariable) {
            data = _data;
            return true;
        }
        lock (_staticDataSync) {
            if (_staticData == null && !_staticDataUnavailable) {
                try {
                    _staticData = BuildInstance(null, cancellationToken);
                    StaticFontSources.Add(_staticData, this);
                } catch (Exception exception) when (IsUnsupportedOutline(exception)) {
                    _staticDataUnavailable = true;
                }
            }
            data = _staticData ?? Array.Empty<byte>();
            return _staticData != null;
        }
    }

    /// <summary>Finds the font that wrote this array as the file of its instance.</summary>
    internal static bool TryGetStaticFontSource(byte[] staticData, out OfficeOpenTypeCffFont? source) =>
        StaticFontSources.TryGetValue(staticData, out source);

    /// <summary>What the glyphs of one document may take. A glyph of a real font takes some hundred operations.</summary>
    internal const int MaximumDocumentOperations = 64 * 1024 * 1024;

    /// <summary>
    /// Tells whether <see cref="BuildInstanceWithGlyphs"/> can write this glyph. Glyphs that were not read before are charged to
    /// the budget, and none of them can be embedded once it is used up.
    /// </summary>
    internal bool CanEmbedGlyph(int glyph, OfficeCffOperationBudget budget, CancellationToken cancellationToken = default) => !IsVariable
        || GetInstanceOutline(0, budget, cancellationToken) != null && GetInstanceOutline(glyph, budget, cancellationToken) != null;

    /// <summary>Writes the same file with the outlines of the requested glyphs.</summary>
    internal byte[] BuildInstanceWithGlyphs(IEnumerable<int> glyphIds) => BuildInstance(new HashSet<int>(glyphIds) { 0 });

    private static bool IsUnsupportedOutline(Exception exception) => exception is InvalidDataException or NotSupportedException
        or OverflowException or ArgumentException or IndexOutOfRangeException or OfficeLimitExceededException;

    private InstanceOutline? GetInstanceOutline(int glyph, OfficeCffOperationBudget budget, CancellationToken cancellationToken) {
        lock (_instanceOutlines) {
            if (_instanceOutlines.TryGetValue(glyph, out InstanceOutline? known)) return known;
            if (budget.RemainingOperations <= 0) return null;
            InstanceOutline? outline = null;
            try {
                var sink = new InstanceOutline();
                new OfficeType2CharStringInterpreter(_cff, glyph, sink, cancellationToken, budget).Render(_cff.GetCharString(glyph));
                outline = sink;
            } catch (Exception exception) when (IsUnsupportedOutline(exception)) {
                // The caller paints this glyph as an outline instead.
            }
            // The glyph itself may be fine, so another document can still read it.
            if (outline == null && budget.RemainingOperations <= 0) return null;
            int size = outline?.Size ?? 0;
            if (_instanceOutlineBytes + size > MaximumInstanceOutlineBytes) {
                _instanceOutlines.Clear();
                _instanceOutlineBytes = 0;
            }
            _instanceOutlines.Add(glyph, outline);
            _instanceOutlineBytes += size;
            return outline;
        }
    }

    private byte[] BuildInstance(HashSet<int>? glyphIds, CancellationToken cancellationToken = default) {
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (string tag in new[] { "OS/2", "cmap", "head", "hhea", "maxp", "name", "post" }) {
            if (!_reader.TryGetTable(tag, out int offset, out int length)) continue;
            var copy = new byte[length];
            Buffer.BlockCopy(_data, offset, copy, 0, length);
            tables[tag] = copy;
        }
        int glyphCount = _cff.GlyphCount;
        var metrics = new byte[glyphCount * 4];
        var programs = new byte[glyphCount][];
        for (int glyph = 0; glyph < glyphCount; glyph++) {
            if ((glyph & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            int advance = Math.Max(0, Math.Min(ushort.MaxValue, AdvanceWidth(glyph)));
            OfficeTrueTypeFont.PutUInt16(metrics, glyph * 4, advance);
            InstanceOutline? outline = null;
            if (glyphIds?.Contains(glyph) == true) {
                outline = GetInstanceOutline(glyph, new OfficeCffOperationBudget(MaximumDocumentOperations), CancellationToken.None) ?? throw new InvalidDataException("A glyph of the CFF2 font cannot be written as a CFF outline.");
                OfficeTrueTypeFont.PutUInt16(metrics, glyph * 4 + 2, outline.Left);
            }
            // The width is an operand of the first path operator, or of endchar.
            using var program = new MemoryStream();
            WriteCharStringInteger(program, Math.Min(advance, short.MaxValue));
            outline?.CopyTo(program);
            program.WriteByte(EndCharOperator);
            programs[glyph] = program.ToArray();
        }
        tables["CFF "] = BuildCff(programs, tables["head"]);
        tables["hmtx"] = metrics;
        byte[] header = tables["hhea"];
        OfficeTrueTypeFont.PutUInt16(header, 4, _ascender);
        OfficeTrueTypeFont.PutUInt16(header, 6, _descender);
        OfficeTrueTypeFont.PutUInt16(header, 8, _lineGap);
        OfficeTrueTypeFont.PutUInt16(header, 34, glyphCount);
        if (tables.TryGetValue("OS/2", out byte[]? os2) && os2.Length >= 6
            && _variations.DesignCoordinates.TryGetValue("wght", out float weight) && weight >= 1F && weight <= 1000F) {
            OfficeTrueTypeFont.PutUInt16(os2, 4, (int)Math.Round(weight));
        }
        // The fingerprint covers the source file and the selected coordinates.
        if (glyphIds == null) tables[OfficeTrueTypeFont.InstanceIdentityTable] = Encoding.ASCII.GetBytes(_fingerprint.PadRight((_fingerprint.Length + 3) & ~3));
        return OfficeTrueTypeFont.WriteFontFile(tables, OpenTypeCffSignature);
    }

    private const int OpenTypeCffSignature = 0x4F54544F;

    private byte[] BuildCff(byte[][] programs, byte[] head) {
        string name = new((DisplayName ?? string.Empty).Where(character => character < 128 && (char.IsLetterOrDigit(character) || character == '-')).Take(63).ToArray());
        byte[] nameIndex = BuildIndex(new[] { Encoding.ASCII.GetBytes(name.Length == 0 ? "Instance" : name) });
        byte[] strings = BuildIndex(new[] { Encoding.ASCII.GetBytes("Adobe"), Encoding.ASCII.GetBytes("Identity") });
        byte[] globalSubroutines = BuildIndex(Array.Empty<byte[]>());
        // One range from glyph 1 on; a font with only the missing glyph has none.
        byte[] charset = programs.Length > 1 ? new byte[] { 2, 0, 1, (byte)((programs.Length - 2) >> 8), (byte)(programs.Length - 2) } : new byte[] { 0 };
        byte[] fdSelect = { 3, 0, 1, 0, 0, 0, (byte)(programs.Length >> 8), (byte)programs.Length };
        byte[] charStrings = BuildIndex(programs);
        byte[] privateDictionary = BuildDictionary(output => AddEntry(output, DefaultWidthOperator, 0));

        byte[] BuildTop(int charsetOffset, int fdSelectOffset, int charStringsOffset, int fdArrayOffset) => BuildIndex(new[] { BuildDictionary(output => {
            const int firstCustomString = 391;
            AddEntry(output, RosOperator, firstCustomString, firstCustomString + 1, 0);
            if (_reader.UnitsPerEm != 1000) {
                string unit = (1D / _reader.UnitsPerEm).ToString("0.##############", CultureInfo.InvariantCulture);
                foreach (string value in new[] { unit, "0", "0", unit, "0", "0" }) AddReal(output, value);
                AddOperator(output, FontMatrixOperator);
            }
            AddEntry(output, FontBoxOperator, ReadInt16(head, 36), ReadInt16(head, 38), ReadInt16(head, 40), ReadInt16(head, 42));
            AddEntry(output, CidCountOperator, programs.Length);
            AddEntry(output, CharsetOperator, charsetOffset);
            AddEntry(output, FdSelectOperator, fdSelectOffset);
            AddEntry(output, CharStringsOperator, charStringsOffset);
            AddEntry(output, FdArrayOperator, fdArrayOffset);
        }) });
        byte[] BuildFdArray(int privateOffset) =>
            BuildIndex(new[] { BuildDictionary(output => AddEntry(output, PrivateOperator, privateDictionary.Length, privateOffset)) });

        // Dictionary integers have a fixed length, so the offsets do not move what they point to.
        byte[] fileHeader = { 1, 0, 4, 4 };
        int charsetStart = fileHeader.Length + nameIndex.Length + BuildTop(0, 0, 0, 0).Length + strings.Length + globalSubroutines.Length;
        int fdSelectStart = charsetStart + charset.Length;
        int charStringsStart = fdSelectStart + fdSelect.Length;
        int fdArrayStart = checked(charStringsStart + charStrings.Length);
        int privateStart = checked(fdArrayStart + BuildFdArray(0).Length);
        return new[] {
            fileHeader, nameIndex, BuildTop(charsetStart, fdSelectStart, charStringsStart, fdArrayStart), strings, globalSubroutines,
            charset, fdSelect, charStrings, BuildFdArray(privateStart), privateDictionary
        }.SelectMany(part => part).ToArray();
    }

    private static int ReadInt16(byte[] data, int offset) => (short)(data[offset] << 8 | data[offset + 1]);

    private static byte[] BuildDictionary(Action<List<byte>> write) {
        var output = new List<byte>();
        write(output);
        return output.ToArray();
    }

    private static void AddEntry(List<byte> output, int dictionaryOperator, params int[] operands) {
        foreach (int value in operands) output.AddRange(new[] { (byte)29, (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value });
        AddOperator(output, dictionaryOperator);
    }

    // Two-byte operators are written as 1200 plus their second byte.
    private static void AddOperator(List<byte> output, int dictionaryOperator) {
        if (dictionaryOperator >= 1200) output.Add(12);
        output.Add((byte)(dictionaryOperator >= 1200 ? dictionaryOperator - 1200 : dictionaryOperator));
    }

    // A real number is a sequence of decimal digits and signs in half bytes, ended by 0xF.
    private static void AddReal(List<byte> output, string value) {
        output.Add(30);
        List<int> digits = value.Select(character => character == '.' ? 0xA : character - '0').ToList();
        digits.Add(0xF);
        if (digits.Count % 2 != 0) digits.Add(0xF);
        for (int index = 0; index < digits.Count; index += 2) output.Add((byte)(digits[index] << 4 | digits[index + 1]));
    }

    private static byte[] BuildIndex(byte[][] objects) {
        if (objects.Length == 0) return new byte[2];
        int length = objects.Sum(value => value.Length);
        int offsetSize = length < 0xFF ? 1 : length < 0xFFFF ? 2 : length < 0xFFFFFF ? 3 : 4;
        var index = new byte[checked(3 + (objects.Length + 1) * offsetSize + length)];
        OfficeTrueTypeFont.PutUInt16(index, 0, objects.Length);
        index[2] = (byte)offsetSize;
        int position = 3, data = 3 + (objects.Length + 1) * offsetSize, offset = 1;
        void PutOffset() {
            for (int shift = (offsetSize - 1) * 8; shift >= 0; shift -= 8) index[position++] = (byte)(offset >> shift);
        }
        PutOffset();
        foreach (byte[] value in objects) {
            Buffer.BlockCopy(value, 0, index, data, value.Length);
            data += value.Length;
            offset += value.Length;
            PutOffset();
        }
        return index;
    }

    private static void WriteCharStringInteger(Stream output, int value) {
        if (value >= -107 && value <= 107) {
            output.WriteByte((byte)(value + 139));
        } else if (value >= 108 && value <= 1131) {
            output.WriteByte((byte)((value - 108 >> 8) + 247));
            output.WriteByte((byte)(value - 108));
        } else if (value >= -1131 && value <= -108) {
            output.WriteByte((byte)((-value - 108 >> 8) + 251));
            output.WriteByte((byte)(-value - 108));
        } else {
            checked { value = (short)value; }
            output.WriteByte(28);
            output.WriteByte((byte)(value >> 8));
            output.WriteByte((byte)value);
        }
    }

    /// <summary>Encodes a path as Type 2 operators with whole font units.</summary>
    private sealed class InstanceOutline : IOfficeCffPathSink {
        private readonly MemoryStream _program = new();
        private int _x, _y;
        private double _left = double.PositiveInfinity;

        internal int Left => double.IsPositiveInfinity(_left) ? 0 : (int)Math.Floor(_left);
        internal int Size => (int)_program.Length;
        internal void CopyTo(Stream output) => _program.WriteTo(output);

        public void MoveTo(double x, double y) => Write(21, x, y);
        public void LineTo(double x, double y) => Write(5, x, y);
        public void CurveTo(double control1X, double control1Y, double control2X, double control2Y, double x, double y) =>
            Write(8, control1X, control1Y, control2X, control2Y, x, y);
        // A new contour or the end of the program closes the previous one.
        public void CloseContour() { }

        private void Write(byte pathOperator, params double[] coordinates) {
            int startX = _x;
            for (int index = 0; index < coordinates.Length; index += 2) {
                int x = checked((int)Math.Round(coordinates[index])), y = checked((int)Math.Round(coordinates[index + 1]));
                WriteCharStringInteger(_program, checked(x - _x));
                WriteCharStringInteger(_program, checked(y - _y));
                _x = x;
                _y = y;
            }
            _left = Math.Min(_left, _x);
            // The control points of a curve can lie left of its ink.
            if (coordinates.Length == 6) _left = Math.Min(_left, CurveLeft(startX, Math.Round(coordinates[0]), Math.Round(coordinates[2]), _x));
            _program.WriteByte(pathOperator);
            if (_program.Length > MaximumInstanceCharStringBytes - 8) throw new InvalidDataException("A CFF2 outline exceeds the size of a CFF charstring.");
        }

        // The smallest coordinate of a cubic curve is at an end or where its derivative is zero.
        private static double CurveLeft(double p0, double p1, double p2, double p3) {
            double left = Math.Min(p0, p3);
            if (p1 >= left && p2 >= left) return left;
            double a = p3 - 3D * p2 + 3D * p1 - p0, b = 2D * (p2 - 2D * p1 + p0), c = p1 - p0;
            void Include(double t) {
                if (!(t > 0D && t < 1D)) return;
                double u = 1D - t;
                left = Math.Min(left, u * u * u * p0 + 3D * u * u * t * p1 + 3D * u * t * t * p2 + t * t * t * p3);
            }
            if (a == 0D) {
                if (b != 0D) Include(-c / b);
                return left;
            }
            double discriminant = b * b - 4D * a * c;
            if (discriminant < 0D) return left;
            double root = Math.Sqrt(discriminant);
            Include((-b + root) / (2D * a));
            Include((-b - root) / (2D * a));
            return left;
        }
    }
}
