namespace OfficeIMO.Email.Store;

internal sealed partial class PstWriterHeap {
    private const int InMemoryBlockLimit = 64;
    private readonly Func<string>? _createSpillPath;
    private FileStream? _spill;

    private void CompleteBlock(HeapBlock block) {
        if (_createSpillPath == null || block.Index < InMemoryBlockLimit - 1) {
            _completedBlocks.Add(block);
            return;
        }
        if (_spill == null) {
            _spill = new FileStream(_createSpillPath(), FileMode.CreateNew, FileAccess.ReadWrite,
                FileShare.None, 64 * 1024, FileOptions.DeleteOnClose);
            // The table writer patches the TCINFO and row-index header in block zero.
            for (int index = 1; index < _completedBlocks.Count; index++) {
                WriteSpillBlock(_completedBlocks[index].Index,
                    BuildBlock(_completedBlocks[index], padToFullBlock: true, userRoot: 0));
            }
            _completedBlocks.RemoveRange(1, _completedBlocks.Count - 1);
        }
        WriteSpillBlock(block.Index, BuildBlock(block, padToFullBlock: true, userRoot: 0));
    }

    internal ulong Write(PstWriterFile file, uint userRoot) {
        if (_spill == null) return file.WriteDataTreeBlocks(Build(userRoot));

        int lastIndex = _current.Index;
        byte[] lastBlock = BuildBlock(_current, padToFullBlock: false, userRoot);
        byte[] rootBlock = BuildBlock(_completedBlocks[0], padToFullBlock: true, userRoot);
        WriteFillLevels(rootBlock, 8, 0, FirstBitmapBlock, lastIndex, lastBlock.Length);
        WriteSpillBlock(0, rootBlock);
        WriteSpillBlock(lastIndex, lastBlock);

        // Finished heap blocks are serialized on rollover. Fill each bitmap once the
        // final block index and its remaining capacity are known.
        byte[] bitmap = new byte[BitmapBlockInterval / 2];
        for (int index = FirstBitmapBlock; index <= lastIndex; index += BitmapBlockInterval) {
            Array.Clear(bitmap, 0, bitmap.Length);
            WriteFillLevels(bitmap, 0, index, BitmapBlockInterval, lastIndex, lastBlock.Length);
            _spill.Position = (long)index * MaximumBlockPayload + 2;
            _spill.Write(bitmap, 0, bitmap.Length);
        }

        _spill.Position = 0;
        return file.WriteDataTree(_spill, out _);
    }

    private void WriteSpillBlock(int index, byte[] block) {
        _spill!.Position = (long)index * MaximumBlockPayload;
        _spill.Write(block, 0, block.Length);
    }

    public void Dispose() => _spill?.Dispose();
}
