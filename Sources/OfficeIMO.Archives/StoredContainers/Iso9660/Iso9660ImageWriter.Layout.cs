using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

internal sealed partial class Iso9660ImageWriter {
    private Layout BuildLayout(bool joliet) {
        var layout = new Layout(_root, joliet);
        int serial = 1;
        for (int i = 0; i < layout.Directories.Count; i++) {
            _token.ThrowIfCancellationRequested();
            View directory = layout.Directories[i];
            var aliases = new Aliases();
            var children = new List<View>();
            foreach (Node child in directory.Node.Children.Values) {
                var identifier = AssignName(child, joliet, aliases);
                var view = new View(child, directory, identifier.Name, identifier.Extension, ++serial, joliet);
                if (directory.PathBytes + view.Identifier.Length > 240)
                    throw new NotSupportedException("The ISO 9660 encoded path exceeds its 240-byte interchange limit: " + child.Entry?.Path);
                children.Add(view);
            }
            children.Sort(CompareRecords);
            foreach (View child in children.Where(child => child.Node.Directory).OrderBy(child => child.FullIdentifier, StringComparer.Ordinal)) {
                if (layout.Directories.Count == ushort.MaxValue) throw new NotSupportedException("ISO 9660 path tables support at most 65,535 directories.");
                child.PathNumber = (ushort)(layout.Directories.Count + 1);
                layout.Directories.Add(child);
                layout.PathBytes += 8 + child.Identifier.Length + (child.Identifier.Length & 1);
            }
            directory.Records.Add(new RecordPlan(directory, new byte[] { 0 }, !_options.RockRidge || joliet ? null : directory, directory.Parent == null));
            View parent = directory.Parent ?? directory;
            directory.Records.Add(new RecordPlan(parent, new byte[] { 1 }, !_options.RockRidge || joliet ? null : parent, false));
            foreach (View child in children)
                directory.Records.Add(new RecordPlan(child, child.Identifier, !_options.RockRidge || joliet ? null : child, false, alternateName: true));
            directory.Length = Measure(directory.Records);
        }
        return layout;
    }

    private static int CompareRecords(View left, View right) {
        int compared = string.CompareOrdinal(left.SortName, right.SortName);
        return compared != 0 ? compared : string.CompareOrdinal(left.Extension, right.Extension);
    }

    private (string Name, string Extension) AssignName(Node node, bool joliet, Aliases aliases) {
        string original = node.Name;
        int dot = node.Directory && !joliet ? -1 : original.LastIndexOf('.');
        string name = dot <= 0 ? original : original.Substring(0, dot);
        string extension = dot <= 0 ? string.Empty : original.Substring(dot + 1);
        int max;
        if (joliet) {
            name = ToJoliet(name);
            extension = ToJoliet(extension);
            max = 64;
            // Extraction refuses names ending in a space or dot, so truncation must not leave one at the end.
            extension = Truncate(extension, 62).TrimEnd(' ', '.');
        } else {
            name = ToPrimary(name);
            extension = ToPrimary(extension);
            bool level1 = _options.Level == Iso9660InterchangeLevel.Level1;
            max = level1 ? (node.Directory ? 8 : 11) : node.Directory ? 31 : 30;
            extension = Truncate(extension, level1 ? 3 : 29);
        }
        int nameLimit = joliet || _options.Level == Iso9660InterchangeLevel.Level2
            ? max - extension.Length - (joliet && extension.Length > 0 ? 1 : 0) : 8;
        name = Truncate(name, nameLimit);
        if (joliet && extension.Length == 0) name = name.TrimEnd(' ', '.');
        if (name.Length == 0) name = "_";
        string trailing = extension.Length == 0 ? string.Empty : "." + extension;
        if (!IsDevice(name) && aliases.TryAdd(name + trailing)) return (name, extension);
        // Members of one collision family probe the same suffix sequence, and every suffix below the last one chosen
        // is already taken, so each family resumes where its previous member stopped.
        string family = name + "\0" + extension + "\0" + nameLimit.ToString(CultureInfo.InvariantCulture);
        if (!aliases.Families.TryGetValue(family, out Suffix? state)) {
            state = new Suffix(extension, nameLimit);
            aliases.Families.Add(family, state);
        }
        for (;; state.Duplicate++) {
            _token.ThrowIfCancellationRequested();
            string suffix = state.Duplicate.ToString("X", CultureInfo.InvariantCulture);
            if (suffix.Length > state.NameLimit) {
                // Very long extensions can leave room for only one or two stem characters.
                if (state.Extension.Length == 0) throw new NotSupportedException("ISO 9660 filename aliases are exhausted.");
                state.Extension = state.Extension.Substring(0, state.Extension.Length - 1).TrimEnd(' ', '.');
                state.NameLimit++;
            }
            string candidate = Truncate(name, state.NameLimit - suffix.Length) + suffix;
            if (!IsDevice(candidate) && aliases.TryAdd(candidate + (state.Extension.Length == 0 ? string.Empty : "." + state.Extension)))
                return (candidate, state.Extension);
        }
    }

    // Truncation and suffixes can turn a valid name into a Windows device name such as CON or COM1, which extraction refuses.
    private static bool IsDevice(string stem) {
        int dot = stem.IndexOf('.');
        return ArchivePaths.IsDevice((dot < 0 ? stem : stem.Substring(0, dot)).TrimEnd(' '));
    }

    // Extraction compares member paths by their NFC form, ignoring case, so aliases are reserved under the same key.
    private sealed class Aliases {
        private readonly HashSet<string> _used = new(StringComparer.OrdinalIgnoreCase);
        internal Dictionary<string, Suffix> Families { get; } = new(StringComparer.OrdinalIgnoreCase);
        internal bool TryAdd(string alias) => _used.Add(alias.Normalize(NormalizationForm.FormC));
    }

    private sealed class Suffix {
        internal Suffix(string extension, int nameLimit) { Extension = extension; NameLimit = nameLimit; }
        internal int Duplicate = 1;
        internal string Extension;
        internal int NameLimit;
    }

    private static string ToPrimary(string value) {
        var chars = value.ToCharArray();
        for (int i = 0; i < chars.Length; i++) {
            char c = chars[i];
            chars[i] = c is >= 'a' and <= 'z' ? (char)(c - 'a' + 'A') :
                c is (>= 'A' and <= 'Z') or (>= '0' and <= '9') ? c : '_';
        }
        return new string(chars);
    }

    private static string ToJoliet(string value) {
        var result = new StringBuilder(value.Length);
        for (int i = 0; i < value.Length; i++) {
            char c = value[i];
            if (char.IsHighSurrogate(c) && i + 1 < value.Length && char.IsLowSurrogate(value[i + 1])) i++;
            result.Append(char.IsSurrogate(c) || c == ';' ? '_' : c);
        }
        return result.ToString();
    }

    private static string Truncate(string value, int length) => value.Length > length ? value.Substring(0, length) : value;

    private static uint Measure(List<RecordPlan> records) {
        long size = 0;
        foreach (RecordPlan plan in records) {
            if (size % Sector + plan.Size > Sector) size = RoundUp(size);
            size += plan.Size;
        }
        return checked((uint)RoundUp(size));
    }

    private static void WriteLayout(Stream output, Layout layout) {
        WritePathTable(output, layout, false);
        WritePathTable(output, layout, true);
        foreach (View view in layout.Directories) {
            long position = 0;
            foreach (RecordPlan plan in view.Records) {
                if (position % Sector + plan.Size > Sector) {
                    WriteZeros(output, RoundUp(position) - position);
                    position = RoundUp(position);
                }
                byte[] record = plan.Encode();
                output.Write(record, 0, record.Length);
                position += record.Length;
            }
            WriteZeros(output, view.Length - position);
        }
        foreach (View view in layout.Directories)
            foreach (RecordPlan plan in view.Records) plan.WriteContinuation(output);
    }

    private static void WritePathTable(Stream output, Layout layout, bool bigEndian) {
        var header = new byte[8];
        foreach (View view in layout.Directories) {
            byte[] identifier = view.Identifier;
            header[0] = (byte)identifier.Length;
            ushort parent = view.Parent?.PathNumber ?? 1;
            if (bigEndian) {
                BinaryPrimitives.WriteUInt32BigEndian(header.AsSpan(2), view.Block);
                BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(6), parent);
            } else {
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(2), view.Block);
                BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(6), parent);
            }
            output.Write(header, 0, header.Length);
            output.Write(identifier, 0, identifier.Length);
            if ((identifier.Length & 1) != 0) output.WriteByte(0);
        }
        WriteZeros(output, RoundUp(layout.PathBytes) - layout.PathBytes);
    }

    private sealed class Layout {
        internal Layout(Node root, bool joliet) {
            Joliet = joliet;
            Directories.Add(new View(root, null, string.Empty, string.Empty, 1, joliet) { PathNumber = 1 });
        }
        internal bool Joliet { get; }
        internal List<View> Directories { get; } = new();
        internal int PathBytes = 10;
        internal uint TypeL;
        internal uint TypeM;

        internal void AssignBlocks(ref long offset) {
            TypeL = BlockAt(offset);
            offset += RoundUp(PathBytes);
            TypeM = BlockAt(offset);
            offset += RoundUp(PathBytes);
            foreach (View view in Directories) {
                view.DirectoryBlock = BlockAt(offset);
                offset += view.Length;
            }
            foreach (View view in Directories)
                foreach (RecordPlan plan in view.Records) plan.AssignContinuation(ref offset);
        }
    }

    private sealed class View {
        internal View(Node node, View? parent, string name, string extension, int serial, bool joliet) {
            Node = node; Parent = parent; Extension = extension; Serial = serial;
            SortName = joliet ? name : name.TrimEnd(' ');
            FullIdentifier = node.Directory ? (extension.Length == 0 ? name : name + "." + extension) : name + "." + extension + ";1";
            Identifier = parent == null ? new byte[] { 0 } :
                (joliet ? Encoding.BigEndianUnicode : Encoding.ASCII).GetBytes(FullIdentifier);
            PathBytes = parent == null ? 0 : parent.PathBytes + Identifier.Length + 1;
        }
        internal Node Node { get; }
        internal View? Parent { get; }
        internal string SortName { get; }
        internal string Extension { get; }
        internal string FullIdentifier { get; }
        internal byte[] Identifier { get; }
        internal int Serial { get; }
        internal int PathBytes { get; }
        internal List<RecordPlan> Records { get; } = new();
        internal ushort PathNumber;
        internal uint DirectoryBlock;
        internal uint Block => Node.Directory ? DirectoryBlock : Node.Block;
        internal uint Length { get => Node.Directory ? _directoryLength : Node.Length; set => _directoryLength = value; }
        private uint _directoryLength;
    }
}
