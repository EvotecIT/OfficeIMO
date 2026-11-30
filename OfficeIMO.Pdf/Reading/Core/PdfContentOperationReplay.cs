namespace OfficeIMO.Pdf;

/// <summary>Page-scoped graphics operands captured during a full content read and reused by geometry consumers.</summary>
internal sealed class PdfContentOperationReplay {
    // Retaining the operand stream can cost more than rereading a large page.
    private const int MaximumSourceBytes = 64 * 1024;
    private const int MaximumOperations = 8192;
    private const int MaximumOperands = 16384;
    private readonly int _sourceLength;
    private readonly bool _endsWithLineBreak;
    private Program? _program;
    private int _started;

    private PdfContentOperationReplay(PdfContentSource source) {
        _sourceLength = source.Length;
        _endsWithLineBreak = source.Bytes![source.Length - 1] is (byte)'\r' or (byte)'\n';
    }

    /// <summary>Allows a bounded, decoded page stream to offer its operations for reuse.</summary>
    internal static PdfContentOperationReplay? Create(PdfContentSource source) =>
        source.Bytes is not null && source.Length is > 0 and <= MaximumSourceBytes
            ? new PdfContentOperationReplay(source)
            : null;

    internal readonly record struct Limits(int Operations, int Operands, int NestingDepth, int GraphicsStateDepth);
    internal readonly record struct Entry(string Name, int Offset, int OperandStart, int OperandCount);
    internal sealed record Program(Limits Limits, List<Entry> Entries, PdfContentOperands Operands,
        int SourceLength, int OperationCount, int OperandCount, int PeakGraphicsDepth);

    internal Program? GetProgram(Limits limits, bool wrapped) {
        Program? program = Volatile.Read(ref _program);
        if (program is null || program.Limits != limits) return null;
        // A visual visitor wraps the source in q/cm/Q. Only replay where the wrapper has room
        // under the same limits and its final Q cannot be swallowed by a trailing comment.
        return !wrapped || (_endsWithLineBreak && program.OperationCount <= limits.Operations - 3 &&
            program.OperandCount <= limits.Operands - 6 && program.PeakGraphicsDepth < limits.GraphicsStateDepth)
            ? program
            : null;
    }

    internal Builder? Start(Limits limits) => Interlocked.Exchange(ref _started, 1) == 0
        ? new Builder(this, limits)
        : null;

    internal sealed class Builder {
        private readonly PdfContentOperationReplay _owner;
        private readonly Limits _limits;
        private List<Entry>? _entries = new();
        private PdfContentOperands? _operands = new();
        private int _peakGraphicsDepth;

        internal Builder(PdfContentOperationReplay owner, Limits limits) {
            _owner = owner;
            _limits = limits;
        }

        internal void Reject() {
            _entries = null;
            _operands = null;
        }

        internal void Add(string name, int offset, PdfContentOperands operands, int graphicsDepth) {
            if (_entries is null || _operands is null || IsTextOperator(name)) return;
            int start = _operands.Count;
            if (_entries.Count == MaximumOperations || operands.Count > MaximumOperands - start) {
                Reject();
                return;
            }
            _operands.AppendRange(operands, 0, operands.Count, detachArrays: true);
            _entries.Add(new Entry(name, offset, start, operands.Count));
            _peakGraphicsDepth = Math.Max(_peakGraphicsDepth, graphicsDepth);
        }

        internal void Complete(int operationCount, int operandCount, int graphicsDepth, int trailingOperands, bool invalidOperand) {
            if (_entries is null || _operands is null || graphicsDepth != 0 || trailingOperands != 0 ||
                invalidOperand) return;
            Volatile.Write(ref _owner._program,
                new Program(_limits, _entries, _operands, _owner._sourceLength, operationCount, operandCount, _peakGraphicsDepth));
        }

        // The visual primitive and graphics-effect visitors do not inspect text state or text runs.
        // Keep marked content, clipping, and graphics-state changes even when they appear inside BT/ET.
        private static bool IsTextOperator(string name) => name is
            "BT" or "ET" or "Tc" or "Tw" or "Tz" or "TL" or "Tf" or "Tr" or "Ts" or
            "Td" or "TD" or "Tm" or "T*" or "Tj" or "TJ" or "'" or "\"";
    }
}
