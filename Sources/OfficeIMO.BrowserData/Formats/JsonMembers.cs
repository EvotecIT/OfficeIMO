namespace OfficeIMO.BrowserData;

/// <summary>
/// Finds the members of a JSON object as ranges of the text, without reading their values. Browser files keep sync data and
/// account details next to what is needed here; callers parse only the members they ask for.
/// </summary>
internal static class JsonMembers {
    internal readonly struct Member {
        internal Member(string name, string json, int start, int end) => (Name, Json, Start, End) = (name, json, start, end);

        private string Json { get; }
        private int Start { get; }
        private int End { get; }

        internal string Name { get; }
        internal bool IsObject => Json[Start] == '{';
        internal bool IsArray => Json[Start] == '[';
        internal bool IsNull => End - Start == 4 && string.CompareOrdinal(Json, Start, "null", 0, 4) == 0;
        internal string Text => Json.Substring(Start, End - Start);
        internal IEnumerable<Member> Members => Read(Json, Start);

        /// <summary>The items of an array, without names.</summary>
        internal IEnumerable<Member> Items => ReadItems(Json, Start);
    }

    internal static bool Has(string json, string name) => Read(json).Any(member => member.Name == name);

    /// <summary>Parses one value and reports a syntax error as damaged content.</summary>
    internal static JsonData Parse(string json) {
        try {
            return JsonData.Parse(json);
        } catch (FormatException exception) {
            throw new InvalidDataException("The JSON is damaged: " + exception.Message, exception);
        }
    }

    // Bound the tree before JsonData allocates it. Allow metadata and the browser's fixed root folders.
    internal static JsonData ParseBookmarks(string json, BookmarkBuilder building) {
        int depth = 0, items = 0, values = 0;
        var children = new Stack<int>();
        for (int i = 0; i < json.Length; i++) {
            if ((i & 4095) == 0) building.CancellationToken.ThrowIfCancellationRequested();
            switch (json[i]) {
                case '"':
                    int end = AfterString(json, i);
                    int colon = Space(json, end);
                    if (colon < json.Length && json[colon] == ':' && end - i <= 50 &&
                        Parse(json.Substring(i, end - i)).GetString() == "children") {
                        int array = Space(json, colon + 1);
                        if (array < json.Length && json[array] == '[') children.Push(depth + 1);
                    }
                    i = end - 1;
                    break;
                case '{':
                    if (children.Count > 0 && children.Peek() == depth && ++items > 16)
                        building.CheckPendingNodes(items - 16);
                    goto case '[';
                case '[':
                    if (++depth > 2 * building.MaxDepth + 16)
                        throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserBookmarksLoadOptions.MaxDepth), building.MaxDepth);
                    goto case ',';
                case ',':
                    if (++values > building.MaxValues)
                        throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserBookmarksLoadOptions.MaxNodes), building.MaxNodes);
                    break;
                case '}': case ']':
                    if (children.Count > 0 && children.Peek() == depth) children.Pop();
                    depth--;
                    break;
            }
        }
        return Parse(json);
    }

    internal static IEnumerable<Member> Read(string json, int start = 0) {
        int position = Space(json, start);
        if (position >= json.Length || json[position] != '{') throw Damaged();
        position = Space(json, position + 1);
        if (position < json.Length && json[position] == '}') yield break;
        while (true) {
            int nameEnd = AfterString(json, position);
            string name = Parse(json.Substring(position, nameEnd - position)).GetString();
            position = Space(json, nameEnd);
            if (position >= json.Length || json[position] != ':') throw Damaged();
            int value = Space(json, position + 1);
            int end = AfterValue(json, value);
            yield return new Member(name, json, value, end);
            position = Space(json, end);
            if (position >= json.Length) throw Damaged();
            if (json[position] == '}') yield break;
            if (json[position] != ',') throw Damaged();
            position = Space(json, position + 1);
        }
    }

    private static IEnumerable<Member> ReadItems(string json, int start) {
        int position = Space(json, start);
        if (position >= json.Length || json[position] != '[') throw Damaged();
        position = Space(json, position + 1);
        if (position < json.Length && json[position] == ']') yield break;
        while (true) {
            int end = AfterValue(json, position);
            yield return new Member(string.Empty, json, position, end);
            position = Space(json, end);
            if (position >= json.Length) throw Damaged();
            if (json[position] == ']') yield break;
            if (json[position] != ',') throw Damaged();
            position = Space(json, position + 1);
        }
    }

    private static int Space(string json, int position) {
        while (position < json.Length && json[position] is ' ' or '\t' or '\r' or '\n') position++;
        return position;
    }

    private static int AfterString(string json, int position) {
        if (position >= json.Length || json[position] != '"') throw Damaged();
        for (position++; position < json.Length; position++) {
            if (json[position] == '\\') position++;
            else if (json[position] == '"') return position + 1;
        }
        throw Damaged();
    }

    private static int AfterValue(string json, int position) {
        if (position >= json.Length) throw Damaged();
        if (json[position] == '"') return AfterString(json, position);
        int start = position, depth = 0;
        for (; position < json.Length; position++) {
            switch (json[position]) {
                case '"':
                    position = AfterString(json, position) - 1;
                    break;
                case '{' or '[':
                    depth++;
                    break;
                case '}' or ']':
                    if (depth == 0) return End(position);
                    if (--depth == 0) return position + 1;
                    break;
                case ',' or ' ' or '\t' or '\r' or '\n' when depth == 0:
                    return End(position);
            }
        }
        throw Damaged();

        int End(int end) => end > start ? end : throw Damaged();
    }

    private static InvalidDataException Damaged() => new("The JSON is damaged.");
}
