using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Binds the four logical BCJ2 inputs to physical PackInfo entries and optional upstream coders.</summary>
internal sealed class SevenZipBcj2Layout {
    private readonly int _bcjOutput;
    private readonly int _outputCount;
    private readonly LaneRoute[] _routes;

    private SevenZipBcj2Layout(int bcjOutput, int outputCount, LaneRoute[] routes) {
        _bcjOutput = bcjOutput;
        _outputCount = outputCount;
        _routes = routes;
    }

    internal static SevenZipBcj2Layout Read(SevenZipInput input, SevenZipCoder[] coders, int bcj) {
        if (coders.Length > Bcj2Decoder.LaneCount)
            throw new NotSupportedException("The 7z BCJ2 coder graph is unsupported.");
        if (coders[bcj].Inputs != Bcj2Decoder.LaneCount || coders[bcj].Outputs != 1 || coders[bcj].Properties.Length != 0)
            throw new NotSupportedException("The 7z BCJ2 coder needs four inputs, one output, and empty properties.");

        var firstInput = new int[coders.Length];
        int totalInputs = 0;
        for (int i = 0; i < coders.Length; i++) {
            firstInput[i] = totalInputs;
            if (i == bcj) {
                totalInputs += Bcj2Decoder.LaneCount;
            } else {
                if (coders[i].Inputs != 1 || coders[i].Outputs != 1 ||
                    coders[i].Method is not (SevenZipFolder.Copy or SevenZipFolder.Lzma or SevenZipFolder.Lzma2))
                    throw new NotSupportedException("The upstream 7z coder for BCJ2 is unsupported.");
                totalInputs++;
            }
        }

        var inputs = new int[totalInputs];
        for (int i = 0; i < inputs.Length; i++) inputs[i] = -1;
        var boundOutputs = new bool[coders.Length];
        for (int pair = 1; pair < coders.Length; pair++) {
            long target = input.Size();
            long output = input.Size();
            if (target >= totalInputs || output >= coders.Length ||
                inputs[(int)target] != -1 || boundOutputs[(int)output])
                throw SevenZipInput.Invalid("The 7z BCJ2 graph has an invalid or repeated bind index.");
            if (target < firstInput[bcj] || target >= firstInput[bcj] + Bcj2Decoder.LaneCount || output == bcj)
                throw new NotSupportedException("The 7z BCJ2 graph must end at the BCJ2 coder without nested upstream coders.");
            inputs[(int)target] = (int)output;
            boundOutputs[(int)output] = true;
        }

        var physicalByInput = new int[totalInputs];
        for (int i = 0; i < physicalByInput.Length; i++) physicalByInput[i] = -1;
        for (int packed = 0; packed < Bcj2Decoder.LaneCount; packed++) {
            long target = input.Size();
            if (target >= totalInputs || inputs[(int)target] != -1 || physicalByInput[(int)target] != -1)
                throw SevenZipInput.Invalid("The 7z BCJ2 graph has an invalid or repeated packed input index.");
            physicalByInput[(int)target] = packed;
        }

        var routes = new LaneRoute[Bcj2Decoder.LaneCount];
        for (int lane = 0; lane < routes.Length; lane++) {
            int logicalInput = firstInput[bcj] + lane;
            int upstream = inputs[logicalInput];
            bool direct = upstream == -1;
            var coder = direct ? SevenZipCoder.Direct : coders[upstream];
            if (lane == Bcj2Decoder.ServiceLane && !direct &&
                (coders.Length != 2 || coder.Method != SevenZipFolder.Lzma2))
                throw new NotSupportedException("The 7z BCJ2 service lane supports only direct input or a single LZMA2 coder.");
            int physical = physicalByInput[direct ? logicalInput : firstInput[upstream]];
            routes[lane] = new LaneRoute(physical, upstream, coder);
        }
        return new SevenZipBcj2Layout(bcj, coders.Length, routes);
    }

    internal SevenZipBcj2Folder Bind(SevenZipInput input, SevenZipPackedStream[] packed, int firstPacked) {
        // Each supported coder has a single output. Read sizes in global output-index order.
        var sizes = new long[_outputCount];
        for (int i = 0; i < sizes.Length; i++) sizes[i] = input.Size();

        var lanes = new SevenZipBcj2Lane[_routes.Length];
        for (int i = 0; i < lanes.Length; i++) {
            LaneRoute route = _routes[i];
            SevenZipPackedStream stream = packed[firstPacked + route.Packed];
            long size = route.Output < 0 ? stream.Size : sizes[route.Output];
            SevenZipFolder.ValidateCoderLayout(route.Coder.Method, route.Coder.Properties, stream.Size, size);
            lanes[i] = new SevenZipBcj2Lane(stream, route.Coder, size);
        }
        return new SevenZipBcj2Folder(lanes, sizes[_bcjOutput], packed[firstPacked].Offset);
    }

    private readonly record struct LaneRoute(int Packed, int Output, SevenZipCoder Coder);
}

internal readonly record struct SevenZipPackedStream(long Offset, long Size, uint? Crc);

internal readonly record struct SevenZipCoder(int Method, byte[] Properties, long Inputs, long Outputs) {
    internal static readonly SevenZipCoder Direct = new(SevenZipFolder.Copy, Array.Empty<byte>(), 1, 1);
}