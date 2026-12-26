namespace OfficeIMO.Drawing;

/// <summary>The path commands of one executed CFF glyph in font units, with the operations its CharString used.</summary>
internal sealed class OfficeCffGlyphPath {
    private readonly byte[] _commands;
    private readonly double[] _coordinates;

    private OfficeCffGlyphPath(byte[] commands, double[] coordinates, int operations) {
        _commands = commands;
        _coordinates = coordinates;
        Operations = operations;
    }

    internal int Operations { get; }
    internal int Size => _commands.Length + _coordinates.Length;

    internal void Replay(IOfficeCffPathSink sink) {
        double[] values = _coordinates;
        int index = 0;
        foreach (byte command in _commands) {
            switch (command) {
                case 0:
                    sink.MoveTo(values[index], values[index + 1]);
                    index += 2;
                    break;
                case 1:
                    sink.LineTo(values[index], values[index + 1]);
                    index += 2;
                    break;
                case 2:
                    sink.CurveTo(values[index], values[index + 1], values[index + 2], values[index + 3], values[index + 4], values[index + 5]);
                    index += 6;
                    break;
                default:
                    sink.CloseContour();
                    break;
            }
        }
    }

    /// <summary>Passes path commands on to another sink and keeps a copy of them.</summary>
    internal sealed class Recorder : IOfficeCffPathSink {
        private readonly IOfficeCffPathSink _target;
        private readonly List<byte> _commands;
        private readonly List<double> _coordinates;

        internal Recorder(IOfficeCffPathSink target, int programLength) {
            _target = target;
            // Most operands take one or two bytes and each path command has two to six, so ordinary glyphs never grow these.
            int expected = Math.Min(Math.Max(programLength, 16), 1024);
            _commands = new List<byte>(expected / 2);
            _coordinates = new List<double>(expected);
        }

        public void MoveTo(double x, double y) {
            _target.MoveTo(x, y);
            Add(0, x, y);
        }

        public void LineTo(double x, double y) {
            _target.LineTo(x, y);
            Add(1, x, y);
        }

        public void CurveTo(double control1X, double control1Y, double control2X, double control2Y, double x, double y) {
            _target.CurveTo(control1X, control1Y, control2X, control2Y, x, y);
            _commands.Add(2);
            _coordinates.Add(control1X); _coordinates.Add(control1Y);
            _coordinates.Add(control2X); _coordinates.Add(control2Y);
            _coordinates.Add(x); _coordinates.Add(y);
        }

        public void CloseContour() {
            _target.CloseContour();
            _commands.Add(3);
        }

        internal OfficeCffGlyphPath ToPath(int operations) =>
            new OfficeCffGlyphPath(_commands.ToArray(), _coordinates.ToArray(), operations);

        private void Add(byte command, double x, double y) {
            _commands.Add(command);
            _coordinates.Add(x);
            _coordinates.Add(y);
        }
    }
}
