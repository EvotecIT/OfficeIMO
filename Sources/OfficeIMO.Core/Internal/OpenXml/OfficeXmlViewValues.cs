using System.Globalization;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Reads and writes attribute values with XML Schema lexical forms, for the generated element views.</summary>
/// <remarks>Values that don't parse read as null rather than throwing, so a view can still edit a part another
/// producer wrote loosely; the attribute itself is kept as written until it is set.</remarks>
internal static class OfficeXmlViewValues {
    internal static bool? ReadBoolean(OfficeXmlTree tree, int node, int namespaceId, string localName) =>
        tree.TryGetAttribute(node, namespaceId, localName, out string value) ? ParseBoolean(value) : null;

    internal static int? ReadInt32(OfficeXmlTree tree, int node, int namespaceId, string localName) =>
        tree.TryGetAttribute(node, namespaceId, localName, out string value) ? ParseInt32(value) : null;

    internal static uint? ReadUInt32(OfficeXmlTree tree, int node, int namespaceId, string localName) =>
        tree.TryGetAttribute(node, namespaceId, localName, out string value) ? ParseUInt32(value) : null;

    internal static long? ReadInt64(OfficeXmlTree tree, int node, int namespaceId, string localName) =>
        tree.TryGetAttribute(node, namespaceId, localName, out string value) ? ParseInt64(value) : null;

    internal static double? ReadDouble(OfficeXmlTree tree, int node, int namespaceId, string localName) =>
        tree.TryGetAttribute(node, namespaceId, localName, out string value) ? ParseDouble(value) : null;

    /// <summary>An <c>xsd:boolean</c> value, or null when <paramref name="value"/> is missing or not one.</summary>
    internal static bool? ParseBoolean(string? value) => value == null ? null : Trim(value) switch {
        "1" or "true" => true,
        "0" or "false" => false,
        _ => null
    };

    /// <summary>
    /// An <c>ST_OnOff</c> value (<c>true</c>, <c>false</c>, <c>1</c>, <c>0</c>, <c>on</c>, <c>off</c>), or null when
    /// <paramref name="value"/> is missing or not one.
    /// </summary>
    internal static bool? ParseOnOff(string? value) => value == null ? null : Trim(value) switch {
        "1" or "true" or "on" => true,
        "0" or "false" or "off" => false,
        _ => null
    };

    /// <summary>
    /// An <c>ST_OnOff</c> value as <see cref="ParseOnOff"/> reads it, for readers that reject what the schema does:
    /// null when <paramref name="value"/> is missing, a <see cref="FormatException"/> when it is not an on/off value.
    /// </summary>
    internal static bool? ParseOnOffStrict(string? value) => value == null ? null : ParseOnOff(value) ??
        throw new FormatException("The text value is invalid. It can be only 'true', 'false', 'on', 'off', '0', '1'.");

    internal static short? ParseInt16(string? value) =>
        value != null && short.TryParse(Trim(value), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out short parsed) ? parsed : null;

    internal static int? ParseInt32(string? value) =>
        value != null && int.TryParse(Trim(value), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int parsed) ? parsed : null;

    internal static uint? ParseUInt32(string? value) =>
        value != null && uint.TryParse(Trim(value), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out uint parsed) ? parsed : null;

    internal static long? ParseInt64(string? value) =>
        value != null && long.TryParse(Trim(value), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long parsed) ? parsed : null;

    // XML Schema spells the infinities INF and -INF and not-a-number NaN; finite values use the invariant culture.
    internal static double? ParseDouble(string? value) {
        if (value == null) return null;
        string text = Trim(value);
        switch (text) {
            case "INF": case "+INF": return double.PositiveInfinity;
            case "-INF": return double.NegativeInfinity;
            case "NaN": return double.NaN;
        }
        // Spellings XML Schema does not use, such as "Infinity", are not doubles there.
        if (text.IndexOf('I') >= 0 || text.IndexOf('N') >= 0 || text.IndexOf('n') >= 0) return null;
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)
            // A number too large for a double parses as infinity on .NET Core and fails on .NET Framework.
            && !double.IsInfinity(parsed) ? parsed : null;
    }

    internal static string? Format(bool? value) => value.HasValue ? value.Value ? "1" : "0" : null;

    internal static string? Format(int? value) => value?.ToString(CultureInfo.InvariantCulture);

    internal static string? Format(uint? value) => value?.ToString(CultureInfo.InvariantCulture);

    internal static string? Format(long? value) => value?.ToString(CultureInfo.InvariantCulture);

    internal static string? Format(double? value) => value switch {
        null => null,
        double.PositiveInfinity => "INF",
        double.NegativeInfinity => "-INF",
        double number when double.IsNaN(number) => "NaN",
        double number => number.ToString("R", CultureInfo.InvariantCulture)
    };

    internal static void Write(OfficeXmlTree tree, int node, int namespaceId, string localName, string? value) {
        if (value == null) tree.RemoveAttribute(node, namespaceId, localName);
        else tree.SetAttribute(node, namespaceId, localName, value);
    }

    internal static void Write(OfficeXmlTree tree, int node, int namespaceId, string localName, bool? value) =>
        Write(tree, node, namespaceId, localName, Format(value));

    internal static void Write(OfficeXmlTree tree, int node, int namespaceId, string localName, int? value) =>
        Write(tree, node, namespaceId, localName, Format(value));

    internal static void Write(OfficeXmlTree tree, int node, int namespaceId, string localName, uint? value) =>
        Write(tree, node, namespaceId, localName, Format(value));

    internal static void Write(OfficeXmlTree tree, int node, int namespaceId, string localName, long? value) =>
        Write(tree, node, namespaceId, localName, Format(value));

    internal static void Write(OfficeXmlTree tree, int node, int namespaceId, string localName, double? value) =>
        Write(tree, node, namespaceId, localName, Format(value));

    /// <summary>The text of a child element with simple content, or null when there is no such child.</summary>
    internal static string? ReadChildText(OfficeXmlTree tree, int node, int namespaceId, string localName) {
        int child = tree.FindChild(node, namespaceId, localName);
        return child == OfficeXmlTree.NoNode ? null : tree.GetInnerText(child);
    }

    /// <summary>Sets the text of a child element, creating it in sequence order; null removes the child.</summary>
    internal static void WriteChildText(OfficeXmlTree tree, int node, int namespaceId, string localName, string? value, OfficeXmlChildOrder order) {
        int child = tree.FindChild(node, namespaceId, localName);
        if (value == null) {
            if (child != OfficeXmlTree.NoNode) tree.Remove(child);
            return;
        }
        if (child == OfficeXmlTree.NoNode) {
            child = tree.CreateElement(namespaceId, localName);
            tree.InsertOrdered(node, child, order);
        }
        tree.SetInnerText(child, value);
    }

    // XML Schema collapses whitespace in boolean, on/off and numeric values.
    // XML Schema's whitespace collapse removes only space, tab, carriage return and line feed.
    private static readonly char[] XmlWhitespace = { ' ', '\t', '\r', '\n' };

    private static string Trim(string value) => value.Length > 0 && (value[0] <= ' ' || value[value.Length - 1] <= ' ') ? value.Trim(XmlWhitespace) : value;
}

/// <summary>The child elements of one name, enumerated without allocating.</summary>
internal readonly struct OfficeXmlElementList {
    private readonly OfficeXmlTree _tree;
    private readonly int _parent;
    private readonly int _namespaceId;
    private readonly string _localName;

    internal OfficeXmlElementList(OfficeXmlTree tree, int parent, int namespaceId, string localName) {
        _tree = tree;
        _parent = parent;
        _namespaceId = namespaceId;
        _localName = localName;
    }

    public Enumerator GetEnumerator() => new(_tree, _parent, _namespaceId, _localName);

    internal int Count {
        get {
            int count = 0;
            foreach (int _ in this) count++;
            return count;
        }
    }

    internal struct Enumerator {
        private readonly OfficeXmlTree _tree;
        private readonly int _parent;
        private readonly int _namespaceId;
        private readonly string _localName;
        private int _current;
        private bool _started;

        internal Enumerator(OfficeXmlTree tree, int parent, int namespaceId, string localName) {
            _tree = tree;
            _parent = parent;
            _namespaceId = namespaceId;
            _localName = localName;
            _current = OfficeXmlTree.NoNode;
            _started = false;
        }

        public int Current => _current;

        public bool MoveNext() {
            if (_tree == null) return false;
            if (!_started) {
                _started = true;
                _current = _tree.FindChild(_parent, _namespaceId, _localName);
            } else if (_current != OfficeXmlTree.NoNode) {
                _current = _tree.FindNextSibling(_current, _namespaceId, _localName);
            }
            return _current != OfficeXmlTree.NoNode;
        }
    }
}
