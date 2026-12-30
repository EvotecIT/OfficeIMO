using OfficeIMO.Json;

namespace OfficeIMO.Data.Conversions;

/// <summary>
/// Reads JSON5 as data events. <see cref="Utf8JsonReader"/> cannot read its syntax, so the input is loaded whole into the
/// <see cref="JsonData"/> model and walked without recursion. Numbers keep their source text, written as JSON.
/// </summary>
internal sealed class Json5EventReader : DataEventReader {
    private readonly JsonData _root;
    private readonly int _maxDepth;
    private readonly Stack<Frame> _frames = new();
    private JsonData _location;
    private JsonData? _next;
    private State _state;

    private enum State {
        Start,
        Values,
        End,
        Done
    }

    private sealed class Frame {
        public Frame(JsonData data) => Data = data;

        public JsonData Data { get; }
        public int Index { get; set; }
    }

    public Json5EventReader(JsonData root, DataConversionContext context) : base(context) {
        _root = _location = root;
        // As in System.Text.Json, where 0 stands for 64 levels.
        int depth = context.Options.CreateJsonReader().MaxDepth;
        _maxDepth = depth == 0 ? 64 : depth;
    }

    /// <summary>Loads a UTF-8 JSON5 stream.</summary>
    /// <exception cref="InvalidDataException">The input is not UTF-8 or not JSON5, or an object repeats a name.</exception>
    public static JsonData Load(Stream stream, DataConversionContext context) {
        var utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
        var text = new StringBuilder();
        char[] buffer = ArrayPool<char>.Shared.Rent(32 * 1024);
        try {
            using var reader = new StreamReader(stream, utf8, detectEncodingFromByteOrderMarks: false, bufferSize: 81920, leaveOpen: true);
            int read;
            while ((read = reader.Read(buffer, 0, buffer.Length)) > 0) {
                context.CancellationToken.ThrowIfCancellationRequested();
                text.Append(buffer, 0, read);
            }

            return new JsonDataParser(text.ToString(), rejectDuplicateNames: true, JsonSyntax.Json5) {
                CancellationToken = context.CancellationToken, KeepNumberText = true
            }.ParseDocument();
        } catch (DecoderFallbackException error) {
            throw new InvalidDataException("The JSON5 input is not valid UTF-8.", error);
        } catch (FormatException error) {
            throw new InvalidDataException("The JSON5 input is invalid: " + error.Message, error);
        } finally {
            ArrayPool<char>.Shared.Return(buffer);
        }
    }

    public override string? Location => "line " + _location.Line.ToString(CultureInfo.InvariantCulture) + ", column " + _location.Column.ToString(CultureInfo.InvariantCulture);

    protected override bool ReadCore() {
        switch (_state) {
            case State.Start:
                _state = State.Values;
                _next = _root;
                Set(DataTokenType.StartDocument);
                return true;
            case State.End:
                _state = State.Done;
                Set(DataTokenType.EndDocument);
                return true;
            case State.Done:
                return false;
        }

        if (_next is { } value) {
            _next = null;
            Begin(value);
        } else {
            Continue(_frames.Peek());
        }

        if (_next is null && _frames.Count == 0) _state = State.End;
        return true;
    }

    private void Begin(JsonData value) {
        _location = value;
        switch (value.Kind) {
            case JsonDataKind.Object: Push(value, DataTokenType.StartObject); break;
            case JsonDataKind.Array: Push(value, DataTokenType.StartArray); break;
            case JsonDataKind.String: SetScalar(DataScalarKind.String, value.GetString()); break;
            case JsonDataKind.Boolean: SetScalar(DataScalarKind.Boolean, value.GetBoolean() ? "true" : "false"); break;
            case JsonDataKind.Null: SetScalar(DataScalarKind.Null, string.Empty); break;
            default:
                string number = (string)value.Source!;
                SetScalar(number.IndexOfAny(FloatMarks) < 0 ? DataScalarKind.Integer : DataScalarKind.Float, number);
                break;
        }
    }

    private static readonly char[] FloatMarks = { '.', 'e', 'E' };

    private void Push(JsonData value, DataTokenType start) {
        if (_frames.Count == _maxDepth) {
            throw new InvalidDataException("The JSON5 input is invalid: it nests deeper than " + _maxDepth.ToString(CultureInfo.InvariantCulture) + " levels" + At() + ".");
        }

        _frames.Push(new Frame(value));
        Set(start);
    }

    private void Continue(Frame frame) {
        if (frame.Data.Kind == JsonDataKind.Array) {
            if (frame.Index < frame.Data.Items.Count) {
                Begin(frame.Data.Items[frame.Index++]);
                return;
            }

            _frames.Pop();
            Set(DataTokenType.EndArray);
            return;
        }

        if (frame.Index < frame.Data.Properties.Count) {
            KeyValuePair<string, JsonData> property = frame.Data.Properties[frame.Index++];
            _next = property.Value;
            _location = property.Value;
            SetPropertyName(property.Key.AsSpan());
            return;
        }

        _frames.Pop();
        Set(DataTokenType.EndObject);
    }
}
