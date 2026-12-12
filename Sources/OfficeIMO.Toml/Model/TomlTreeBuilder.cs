namespace OfficeIMO.Toml;

/// <summary>
/// Builds the model from reader tokens and applies the rules the reader cannot check alone: unique keys, and how tables
/// may be defined and extended by headers, dotted keys and inline tables. It is iterative, so deep input cannot
/// overflow the stack.
/// </summary>
internal sealed class TomlTreeBuilder {
    private readonly TomlDocument _document;
    private readonly TomlLoadOptions _options;
    private readonly List<Frame> _frames = new List<Frame>();
    private readonly Frame _top = new Frame();
    private int _nodes;

    public TomlTreeBuilder(TomlDocument document, TomlLoadOptions options) {
        _document = document;
        _options = options;
    }

    // A key is placed before entering its value, so all depths share one pending path.
    // Keep the final segment separate: ordinary keys need no list operations.
    private string? _key;
    private int _keyOffset;
    private readonly List<(string Name, int Offset)> _path = new List<(string, int)>();
    private int _level;

    private sealed class Frame {
        public TomlNode Container = null!;
        public int Depth;
        /// <summary>
        /// Holds the items of the array or inline table being read at this level; on its closing bracket they move to an
        /// array of the exact size, so the model keeps no spare slots and growing leaves no garbage.
        /// </summary>
        public TomlNode[] Buffer = Array.Empty<TomlNode>();
    }

    public void Run(TomlReader reader, ReadOnlySpan<char> input) {
        _top.Container = _document._root;
        Frame frame = _top;
        while (reader.ReadCore(input)) {
            TomlTokenType type = reader.TokenType;
            switch (type) {
                case TomlTokenType.TableHeaderStart:
                case TomlTokenType.ArrayOfTablesHeaderStart:
                    _top.Container = ReadHeader(reader, type == TomlTokenType.ArrayOfTablesHeaderStart, out _top.Depth);
                    break;
                case TomlTokenType.Key:
                    if (_key != null) _path.Add((_key, _keyOffset));
                    _key = ReadKey(reader, frame.Container, input);
                    _keyOffset = reader.TokenStartOffset;
                    if (reader.TryReadAssignment(input)) frame = AddValue(reader, reader.TokenType, frame);
                    break;
                case TomlTokenType.EndArray:
                case TomlTokenType.EndInlineTable:
                    TomlNode closed = frame.Container;
                    closed._end = reader.TokenEndOffset;
                    if (closed is TomlTable inline) {
                        inline._state |= TomlNodeState.Sealed;
                        inline._nodes = Exact(frame, inline._nodes, inline._count);
                    } else {
                        var array = (TomlArray)closed;
                        array._items = Exact(frame, array._items, array._count);
                    }
                    _level--;
                    frame = _level == 0 ? _top : _frames[_level - 1];
                    break;
                case TomlTokenType.Comment:
                    break;
                default:
                    frame = AddValue(reader, type, frame);
                    break;
            }
        }
    }

    // Inline tables often repeat the same keys in order. The reusable buffer
    // still contains the previous row beyond the current table's populated prefix.
    // Reuse only an exact bare-key match. Placement still checks duplicates.
    private static string ReadKey(TomlReader reader, TomlNode container, ReadOnlySpan<char> input) {
        if (reader.StringStyle != TomlStringStyle.Bare) return reader.GetString();
        ReadOnlySpan<char> name = input.Slice(reader.TokenStartOffset, reader.TokenEndOffset - reader.TokenStartOffset);
        if (container is TomlTable table && table._tableKind == TomlTableKind.Inline &&
            table._count < table._nodes.Length && table._nodes[table._count]?._key is string previous &&
            name.SequenceEqual(previous.AsSpan())) {
            return previous;
        }
        return TomlStringCache.Get(name);
    }

    private Frame AddValue(TomlReader reader, TomlTokenType type, Frame frame) {
        TomlNode node = CreateNode(reader, type);
        int depth;
        if (frame.Container is TomlArray array) {
            depth = CheckDepth(frame.Depth, reader.TokenStartOffset);
            array.AddLoaded(node);
        } else {
            depth = Place((TomlTable)frame.Container, frame, node);
        }
        if (node is TomlArray || node is TomlTable) {
            Frame inner = _level < _frames.Count ? _frames[_level] : NewFrame();
            _level++;
            inner.Container = node;
            inner.Depth = depth;
            if (inner.Buffer.Length == 0) inner.Buffer = new TomlNode[8];
            if (node is TomlArray items) items._items = inner.Buffer;
            else ((TomlTable)node)._nodes = inner.Buffer;
            return inner;
        }
        return frame;
    }

    /// <summary>Copies a closed container's items from the frame's buffer to an array of their exact count.</summary>
    private static TomlNode[] Exact(Frame frame, TomlNode[] items, int count) {
        // Adding past the buffer replaced it with a larger array; keep that one for the next container.
        if (items.Length > frame.Buffer.Length) frame.Buffer = items;
        return items.AsSpan(0, count).ToArray();
    }

    private Frame NewFrame() {
        var frame = new Frame();
        _frames.Add(frame);
        return frame;
    }

    private TomlNode CreateNode(TomlReader reader, TomlTokenType type) {
        if (++_nodes > _options.MaxNodes) throw new TomlLimitExceededException(nameof(TomlLoadOptions.MaxNodes), _options.MaxNodes, reader.Start);
        TomlNode node;
        switch (type) {
            case TomlTokenType.StartArray:
                node = new TomlArray(_document);
                break;
            case TomlTokenType.StartInlineTable:
                node = new TomlTable(_document, TomlTableKind.Inline);
                break;
            default:
                var value = new TomlValue(_document, KindOf(type));
                if (type == TomlTokenType.String) {
                    value._style = reader.StringStyle;
                    if (reader.IsUnescapedBasic) value._state |= TomlNodeState.UnescapedBasic;
                } else if (type == TomlTokenType.Integer) {
                    ReadOnlySpan<char> raw = reader.ValueSpan;
                    if (raw.Length > 2 && raw[0] == '0') value._base = raw[1] == 'x' ? TomlIntegerBase.Hexadecimal : raw[1] == 'o' ? TomlIntegerBase.Octal : raw[1] == 'b' ? TomlIntegerBase.Binary : TomlIntegerBase.Decimal;
                }
                node = value;
                break;
        }
        node._start = reader.TokenStartOffset;
        node._end = reader.TokenEndOffset;
        return node;
    }

    private static TomlNodeKind KindOf(TomlTokenType type) => type switch {
        TomlTokenType.String => TomlNodeKind.String,
        TomlTokenType.Integer => TomlNodeKind.Integer,
        TomlTokenType.Float => TomlNodeKind.Float,
        TomlTokenType.Boolean => TomlNodeKind.Boolean,
        _ => TomlNodeKind.DateTime
    };

    /// <summary>
    /// Places a key/value pair in its table, creating the dotted tables of a dotted key, and returns the node's depth.
    /// </summary>
    private int Place(TomlTable owner, Frame frame, TomlNode node) {
        TomlTable table = owner;
        int depth = frame.Depth;
        if (_path.Count == 0) {
            node._keyStart = _keyOffset;
        } else {
            node._keyStart = _path[0].Offset;
            table = ResolveDottedPath(table, ref depth);
            _path.Clear();
        }
        string last = _key!;
        if (!table.TryAddEntry(last, node)) throw Error(TomlErrorCodes.DuplicateKey, "The key '" + last + "' is already defined.", _keyOffset);
        _key = null;
        return CheckDepth(depth, _keyOffset);
    }

    private TomlTable ResolveDottedPath(TomlTable table, ref int depth) {
        for (int i = 0; i < _path.Count; i++) {
            int index = table.IndexOf(_path[i].Name);
            if (index >= 0) {
                if (table._nodes[index] is TomlTable dotted && dotted._tableKind == TomlTableKind.Dotted) {
                    table = dotted;
                    depth++;
                    continue;
                }
                throw Error(TomlErrorCodes.InvalidTable, "The dotted key goes through '" + _path[i].Name + "', which is already defined and cannot be extended here.", _path[i].Offset);
            }
            var created = new TomlTable(_document, TomlTableKind.Dotted) { _state = TomlNodeState.Loaded };
            CountNode(_path[i].Offset);
            depth = CheckDepth(depth, _path[i].Offset);
            table.AddEntry(_path[i].Name, created);
            table = created;
        }
        return table;
    }

    /// <summary>Reads a header's keys and returns the table it opens, with that table's depth.</summary>
    private TomlTable ReadHeader(TomlReader reader, bool arrayOfTables, out int resultDepth) {
        int start = reader.TokenStartOffset;
        while (reader.Read() && reader.TokenType == TomlTokenType.Key) {
            _path.Add((reader.GetString(), reader.TokenStartOffset));
        }
        int end = reader.TokenEndOffset;
        TomlTable table = _document._root;
        int depth = 0;
        for (int i = 0; i < _path.Count - 1; i++) {
            int index = table.IndexOf(_path[i].Name);
            if (index < 0) {
                var created = new TomlTable(_document, TomlTableKind.Implicit) { _state = TomlNodeState.Loaded };
                CountNode(_path[i].Offset);
                depth = CheckDepth(depth, _path[i].Offset);
                table.AddEntry(_path[i].Name, created);
                table = created;
                continue;
            }
            switch (table._nodes[index]) {
                case TomlTable existing when existing._tableKind != TomlTableKind.Inline:
                    table = existing;
                    depth++;
                    break;
                case TomlTableArray tables:
                    table = tables._items[tables._items.Count - 1];
                    depth += 2;
                    break;
                default:
                    throw Error(TomlErrorCodes.InvalidTable, "The header goes through '" + _path[i].Name + "', which is not a table that can be extended.", _path[i].Offset);
            }
        }
        (string last, int lastOffset) = _path[_path.Count - 1];
        int found = table.IndexOf(last);
        TomlTable result;
        if (arrayOfTables) {
            TomlTableArray tables;
            if (found < 0) {
                tables = new TomlTableArray(_document) { _state = TomlNodeState.Loaded };
                CountNode(lastOffset);
                CheckDepth(depth, lastOffset);
                table.AddEntry(last, tables);
            } else if (table._nodes[found] is TomlTableArray existing) {
                tables = existing;
            } else {
                throw Error(TomlErrorCodes.InvalidArrayOfTables, "'" + last + "' is already defined and is not an array of tables.", lastOffset);
            }
            result = new TomlTable(_document, TomlTableKind.ArrayItem);
            CountNode(lastOffset);
            resultDepth = CheckDepth(depth + 1, lastOffset);
            tables.AddLoaded(result);
        } else if (found < 0) {
            result = new TomlTable(_document, TomlTableKind.Header);
            CountNode(lastOffset);
            resultDepth = CheckDepth(depth, lastOffset);
            table.AddEntry(last, result);
        } else if (table._nodes[found] is TomlTable existing && existing._tableKind == TomlTableKind.Implicit) {
            existing._tableKind = TomlTableKind.Header;
            result = existing;
            resultDepth = depth + 1;
        } else {
            throw Error(TomlErrorCodes.InvalidTable, "The table '" + last + "' is already defined.", lastOffset);
        }
        result._start = start;
        result._end = end;
        result._section = _document._headers.Count;
        _document._headers.Add(result);
        _path.Clear();
        return result;
    }

    private void CountNode(int offset) {
        if (++_nodes > _options.MaxNodes) throw new TomlLimitExceededException(nameof(TomlLoadOptions.MaxNodes), _options.MaxNodes, _document.GetPosition(offset));
    }

    /// <summary>Returns the depth of a child of a container at <paramref name="parentDepth"/>, failing past the limit.</summary>
    private int CheckDepth(int parentDepth, int offset) {
        int depth = parentDepth + 1;
        if (depth > _options.MaxDepth) throw new TomlLimitExceededException(nameof(TomlLoadOptions.MaxDepth), _options.MaxDepth, _document.GetPosition(offset));
        return depth;
    }

    private TomlException Error(string code, string message, int offset) => new TomlException(code, message, _document.GetPosition(offset));
}
