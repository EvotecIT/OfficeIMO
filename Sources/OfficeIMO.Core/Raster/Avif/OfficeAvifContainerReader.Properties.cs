namespace OfficeIMO.Drawing;

internal sealed partial class OfficeAvifContainerReader {
    private void ReadProperties(Box box) {
        var associations = new List<Box>();
        bool hasContainer = false;
        foreach (Box child in Boxes(box.Start, box.End)) {
            if (child.Type == "ipco") {
                Require(!hasContainer);
                hasContainer = true;
                foreach (Box property in Boxes(child.Start, child.End)) {
                    Require(_properties.Count < MaxItems);
                    _properties.Add(property);
                }
            } else if (child.Type == "ipma") {
                associations.Add(child);
            }
        }
        Require(hasContainer && associations.Count > 0);
        foreach (Box association in associations) ReadAssociations(association);
    }

    private void ReadAssociations(Box box) {
        int p = FullBox(box, 1, out uint flags);
        Require((flags & ~1U) == 0);
        var cursor = new Cursor(this, p, box.End);
        int count = checked((int)cursor.Integer(4));
        Require(count <= MaxItems);
        for (int i = 0; i < count; i++) {
            _options.CancellationToken.ThrowIfCancellationRequested();
            uint id = cursor.Id(_bytes[box.Start] == 1);
            Require(id != 0 && !_associations.ContainsKey(id) && _associations.Count < MaxItems);
            int entries = (int)cursor.Integer(1);
            var values = new List<(int Index, bool Essential)>(entries);
            var seen = new HashSet<int>();
            for (int j = 0; j < entries; j++) {
                int encoded = (int)cursor.Integer(flags == 0 ? 1 : 2);
                int essentialBit = flags == 0 ? 128 : 32768;
                int index = encoded & (essentialBit - 1);
                bool essential = (encoded & essentialBit) != 0;
                Require(index <= _properties.Count);
                if (index == 0) { Require(!essential); continue; }
                Require(seen.Add(index));
                values.Add((index, essential));
            }
            _associations.Add(id, values);
        }
        cursor.End();
    }

    /// <summary>A tile of an alpha grid need not repeat the auxiliary type.</summary>
    private enum ItemRole { Color, Alpha, ColorTile, AlphaTile }

    private OfficeAvifImageItem ResolveItem(uint id, ItemRole role, List<Box>? gridTransforms = null) {
        bool alpha = role is ItemRole.Alpha or ItemRole.AlphaTile, tile = role is ItemRole.ColorTile or ItemRole.AlphaTile;
        Require(_types.TryGetValue(id, out string? type) && (type == "av01" || (type == "grid" && !tile)));
        Require(!_premultipliedItems.Contains(id));
        Require(_locations.TryGetValue(id, out var location));
        Require(_associations.TryGetValue(id, out var properties));
        int width = 0, height = 0, pixelChannels = 0, pixelDepth = 0;
        byte[]? configuration = null;
        OfficeAvifColorDescription? color = null;
        byte[]? iccProfile = null;
        bool hasAuxiliaryType = false;
        List<Box>? transforms = null;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var association in properties!) {
            _options.CancellationToken.ThrowIfCancellationRequested();
            Box property = _properties[association.Index - 1];
            // Never silently omit layer selection, even when incorrectly marked non-essential.
            Require(property.Type is not ("lsel" or "a1op" or "a1lx"));
            switch (property.Type) {
                case "ispe": {
                    Require(seen.Add(property.Type));
                    int p = FullBox(property, 0, out uint flags);
                    Require(flags == 0 && property.End - p == 8);
                    width = checked((int)U32(p)); height = checked((int)U32(p + 4));
                    Require(OfficeRasterGuards.TryEnsurePixelCount(width, height, _options.MaxDecodedPixels, out _));
                    break;
                }
                case "clap": case "irot": case "imir":
                    Require(seen.Add(property.Type));
                    if (tile) {
                        // Some encoders repeat the transforms of the grid on its tiles. They apply once, to the whole picture.
                        Require(gridTransforms != null && gridTransforms.Exists(box => box.Start == property.Start));
                        break;
                    }
                    (transforms ??= new List<Box>()).Add(property);
                    break;
                case "av1C":
                    // The codec configuration may repeat the sequence header and carry metadata; the picture has its own header.
                    Require(seen.Add(property.Type) && type == "av01" && property.Length >= 4 && _bytes[property.Start] == 0x81);
                    configuration = new byte[4];
                    Buffer.BlockCopy(_bytes, property.Start, configuration, 0, 4);
                    // Tier remains zero. The last byte only holds a delay for presenting a video.
                    Require(ProfileAllows(configuration[1] >> 5, configuration[2]) && (configuration[2] & 0x80) == 0 && configuration[3] >> 5 == 0);
                    configuration[3] = 0;
                    bool monochrome = (configuration[2] & 0x10) != 0;
                    Require(!alpha || monochrome);
                    if (monochrome) Require((configuration[2] & 3) == 0);
                    break;
                case "pixi": {
                    Require(seen.Add(property.Type));
                    int p = FullBox(property, 0, out uint flags);
                    Require(flags == 0);
                    var cursor = new Cursor(this, p, property.End);
                    int channels = (int)cursor.Integer(1);
                    Require(channels is 1 or 3);
                    pixelChannels = channels;
                    pixelDepth = (int)cursor.Integer(1);
                    Require(pixelDepth is 8 or 10 or 12);
                    for (int i = 1; i < channels; i++) Require(cursor.Integer(1) == (uint)pixelDepth);
                    cursor.End();
                    break;
                }
                case "colr":
                    // An item can have one description by code points and one by an ICC profile.
                    Require(property.Length >= 4);
                    string kind = new Cursor(this, property.Start, property.End).Type();
                    if (kind is "prof" or "rICC") {
                        Require(seen.Add("colr ICC"));
                        if (!alpha) iccProfile = ReadIccProfile(property);
                    } else if (kind == "nclx") {
                        Require(seen.Add("colr nclx"));
                        if (!alpha) color = ReadColorDescription(property);
                    } else Require(!association.Essential);
                    break;
                case "auxC": {
                    Require(seen.Add(property.Type) && alpha);
                    int p = FullBox(property, 0, out uint flags);
                    Require(flags == 0);
                    var cursor = new Cursor(this, p, property.End);
                    Require(cursor.TerminatedString() == AlphaType);
                    // Remaining aux_subtype bytes are opaque and bounded by this property box.
                    hasAuxiliaryType = true;
                    break;
                }
                default:
                    Require(!association.Essential);
                    break;
            }
        }
        Require(width > 0 && height > 0 && (role != ItemRole.Alpha || hasAuxiliaryType));
        OfficeAvifImageItem[]? tiles = null;
        int columns = 1;
        if (type == "grid") {
            tiles = ResolveGrid(id, location.Offset, location.Length, width, height, alpha, transforms, out columns);
            configuration = tiles[0].Configuration;
        }
        Require(configuration != null);
        // pixi may precede av1C in the association list; validate their agreement after reading both.
        Require(pixelChannels == 0 || pixelChannels == ((configuration![2] & 0x10) != 0 ? 1 : 3));
        Require(pixelDepth == 0 || pixelDepth == ((configuration![2] & 0x40) == 0 ? 8 : (configuration[2] & 0x20) == 0 ? 10 : 12));
        return new OfficeAvifImageItem(id, width, height, location.Offset, location.Length, configuration!, alpha, color,
            ReadPresentation(transforms, width, height), tiles, columns, iccProfile);
    }

    /// <summary>Checks the declared depth and chroma layout against the profile; the sequence header must repeat them.</summary>
    private static bool ProfileAllows(int profile, int format) {
        bool highDepth = (format & 0x40) != 0, twelve = (format & 0x20) != 0, monochrome = (format & 0x10) != 0;
        int layout = format & 0x0C; // Zero is 4:4:4, 8 is 4:2:2 and 12 is 4:2:0 or monochrome.
        if (layout == 4 || (monochrome && layout != 12) || (twelve && (profile != 2 || !highDepth))) return false;
        return profile switch {
            0 => layout == 12,
            1 => layout == 0,
            2 => twelve || monochrome || layout == 8,
            _ => false
        };
    }

    /// <summary>Copies the profile once per property, since hundreds of tiles can share one. Equal profiles also become the same array.</summary>
    private byte[] ReadIccProfile(Box box) {
        if (_iccProfiles.TryGetValue(box.Start, out byte[]? profile)) return profile;
        int length = box.Length - 4;
        if (length > OfficeIccPixelConverter.MaximumProfileBytes) profile = Array.Empty<byte>();
        else if (_firstIccProfile != null && _firstIccProfile.AsSpan().SequenceEqual(_bytes.AsSpan(box.Start + 4, length))) profile = _firstIccProfile;
        else {
            profile = new byte[length];
            Buffer.BlockCopy(_bytes, box.Start + 4, profile, 0, length);
        }
        _firstIccProfile ??= profile;
        _iccProfiles.Add(box.Start, profile);
        return profile;
    }

    private readonly Dictionary<int, byte[]> _iccProfiles = new Dictionary<int, byte[]>();
    private byte[]? _firstIccProfile;

    private OfficeAvifColorDescription ReadColorDescription(Box box) {
        var cursor = new Cursor(this, box.Start, box.End);
        cursor.Type();
        int primaries = (int)cursor.Integer(2), transfer = (int)cursor.Integer(2), matrix = (int)cursor.Integer(2);
        int range = (int)cursor.Integer(1);
        Require((range & 127) == 0);
        cursor.End();
        return new OfficeAvifColorDescription(primaries, transfer, matrix, (range & 128) != 0);
    }
}
