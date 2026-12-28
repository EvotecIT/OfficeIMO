namespace OfficeIMO.Email.Store;

/// <summary>AMap payloads updated as allocations are made, kept in a working file.</summary>
internal sealed class PstWriterAllocationMap : IDisposable {
    private const int PageDataLength = 496;
    private const long FirstAmapOffset = 0x4400;
    private const long AmapInterval = 0x3E000;
    private readonly PstWriterWorkingFile _pages;
    private readonly byte[] _page = new byte[PageDataLength];

    internal PstWriterAllocationMap(string path) {
        _pages = new PstWriterWorkingFile(path);
    }

    internal void Mark(long allocationOffset, int allocationLength) {
        if (allocationLength <= 0) return;
        long allocationEnd = checked(allocationOffset + allocationLength);
        long firstIndex = Math.Max(0, (allocationOffset - FirstAmapOffset) / AmapInterval);
        for (long index = firstIndex; ; index++) {
            long coverageStart = FirstAmapOffset + index * AmapInterval;
            if (coverageStart >= allocationEnd) break;
            long coverageEnd = coverageStart + AmapInterval;
            long start = Math.Max(coverageStart, allocationOffset);
            long end = Math.Min(coverageEnd, allocationEnd);
            if (start >= end) continue;

            Read(index, _page);
            int first = checked((int)((start - coverageStart) / 64));
            int last = checked((int)((end - 1 - coverageStart) / 64));
            last = Math.Min(last, PageDataLength * 8 - 1);
            for (int bit = first; bit <= last;) {
                if (bit % 8 == 0 && last - bit >= 7) {
                    _page[bit / 8] = 0xFF;
                    bit += 8;
                } else {
                    _page[bit / 8] |= checked((byte)(1 << (7 - bit % 8)));
                    bit++;
                }
            }
            Write(index, _page);
        }
    }

    /// <summary>Marks everything from <paramref name="offset"/> on as free again. The offset is 64-byte aligned.</summary>
    internal void ClearFrom(long offset) {
        long firstIndex = Math.Max(0, (offset - FirstAmapOffset) / AmapInterval);
        long pageCount = _pages.Length / PageDataLength;
        for (long index = firstIndex; index < pageCount; index++) {
            long coverageStart = FirstAmapOffset + index * AmapInterval;
            int firstBit = offset <= coverageStart ? 0 : checked((int)((offset - coverageStart) / 64));
            if (firstBit >= PageDataLength * 8) continue;
            Read(index, _page);
            for (int bit = firstBit; bit < PageDataLength * 8; bit++) {
                _page[bit / 8] &= unchecked((byte)~(1 << (7 - bit % 8)));
            }
            Write(index, _page);
        }
    }

    internal byte[] Read(long index) {
        var page = new byte[PageDataLength];
        Read(index, page);
        return page;
    }

    /// <summary>Reads one AMap payload into <paramref name="page"/>; a page nothing was allocated in is empty.</summary>
    internal void Read(long index, byte[] page) {
        _pages.Position = checked(index * PageDataLength);
        int read = _pages.Read(page, 0, PageDataLength);
        Array.Clear(page, read, page.Length - read);
    }

    private void Write(long index, byte[] page) {
        _pages.Position = checked(index * PageDataLength);
        _pages.Write(page, 0, page.Length);
    }

    public void Dispose() => _pages.Dispose();
}
