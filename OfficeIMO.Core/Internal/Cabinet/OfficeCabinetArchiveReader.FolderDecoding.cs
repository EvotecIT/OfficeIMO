namespace OfficeIMO.Core.Internal.Cabinet {
    internal static partial class OfficeCabinetArchiveReader {
        private sealed partial class Reader {
            /// <summary>Streams a range into private staging; final folder framing is checked before returning.</summary>
            internal void CopyFolderMember(FolderHeader folderHeader, int reserve, FileHeader file,
                Stream staging, long maxExpandedBytes) {
                FolderData folder = ReadFolderFrames(folderHeader, reserve, maxExpandedBytes);
                CopyFolderMember(folder, file, staging, _cancellationToken);
            }

            internal static void CopyFolderMember(FolderData folder, FileHeader file, Stream staging, CancellationToken token) {
                long end = (long)file.FolderOffset + file.Length;
                if (end > folder.ExpandedBytes) throw Error("CAB_ENTRY_RANGE", "A CAB member extends beyond its decoded folder.");
                long written = 0;
                DecodeFolder(folder, token, (buffer, offset, count, frameOffset) => {
                    token.ThrowIfCancellationRequested();
                    long start = Math.Max(frameOffset, file.FolderOffset);
                    long stop = Math.Min(frameOffset + count, end);
                    if (stop <= start) return;
                    int length = checked((int)(stop - start));
                    staging.Write(buffer, offset + checked((int)(start - frameOffset)), length);
                    written += length;
                });
                token.ThrowIfCancellationRequested();
                if (written != file.Length) throw Error("CAB_ENTRY_SIZE", "Decoded CAB member length differs from its declared size.");
            }

            /// <summary>Verifies the complete folder while retaining only the requested member ranges.</summary>
            internal byte[][] ReadFolderMembers(FolderHeader folder, int dataReserve,
                IReadOnlyList<FileHeader> files, long maxExpandedBytes) =>
                ReadFolderMembers(ReadFolderFrames(folder, dataReserve, maxExpandedBytes), files, _cancellationToken);

            internal static byte[][] ReadFolderMembers(FolderData folder, IReadOnlyList<FileHeader> files, CancellationToken token) {
                int[] order = ValidateFolderRanges(folder, files, token);
                var result = new byte[files.Count][];
                for (int index = 0; index < result.Length; index++) {
                    token.ThrowIfCancellationRequested();
                    result[index] = new byte[(int)files[index].Length];
                }
                ReadFolderRanges(folder, files, order, token, (member, buffer, offset, targetOffset, count) =>
                    Buffer.BlockCopy(buffer, offset, result[member], targetOffset, count));
                return result;
            }

            internal void CopyFolderMembers(FolderHeader folder, int dataReserve, IReadOnlyList<FileHeader> files,
                IReadOnlyList<Stream> staging, long maxExpandedBytes) {
                CopyFolderMembers(ReadFolderFrames(folder, dataReserve, maxExpandedBytes), files, staging, _cancellationToken);
            }

            internal static void CopyFolderMembers(FolderData frames, IReadOnlyList<FileHeader> files,
                IReadOnlyList<Stream> staging, CancellationToken token) {
                ReadFolderRanges(frames, files, ValidateFolderRanges(frames, files, token), token,
                    (member, buffer, offset, _, count) => staging[member].Write(buffer, offset, count));
            }

            private static int[] ValidateFolderRanges(FolderData folder, IReadOnlyList<FileHeader> files, CancellationToken token) {
                var order = new int[files.Count];
                for (int index = 0; index < files.Count; index++) {
                    token.ThrowIfCancellationRequested();
                    FileHeader file = files[index];
                    if ((long)file.FolderOffset + file.Length > folder.ExpandedBytes)
                        throw Error("CAB_ENTRY_RANGE", "A CAB member extends beyond its decoded folder.");
                    order[index] = index;
                }
                Array.Sort(order, (left, right) => files[left].FolderOffset.CompareTo(files[right].FolderOffset));
                return order;
            }

            private static void ReadFolderRanges(FolderData folder, IReadOnlyList<FileHeader> files, int[] order,
                CancellationToken token, Action<int, byte[], int, int, int> receive) {
                var active = new List<int>();
                int next = 0;
                DecodeFolder(folder, token, CopyFrame);
                token.ThrowIfCancellationRequested();

                // Sweep sorted ranges instead of visiting every member for every CFDATA frame.
                // Overlapping authored records and aliases receive independent complete copies.
                void CopyFrame(byte[] buffer, int bufferOffset, int count, long frameOffset) {
                    long frameEnd = frameOffset + count;
                    while (next < order.Length && files[order[next]].FolderOffset < frameEnd) {
                        int index = order[next++];
                        if (files[index].Length != 0) active.Add(index);
                    }
                    int retained = 0;
                    for (int index = 0; index < active.Count; index++) {
                        token.ThrowIfCancellationRequested();
                        int member = active[index];
                        FileHeader file = files[member];
                        long memberEnd = (long)file.FolderOffset + file.Length;
                        long start = Math.Max(frameOffset, file.FolderOffset);
                        long end = Math.Min(frameEnd, memberEnd);
                        if (end > start) receive(member, buffer, bufferOffset + (int)(start - frameOffset),
                            (int)(start - file.FolderOffset), (int)(end - start));
                        if (memberEnd > frameEnd) active[retained++] = member;
                    }
                    if (retained < active.Count) active.RemoveRange(retained, active.Count - retained);
                }
            }

            /// <summary>Consumes every admitted frame, with at most the codec window and reusable frame buffers.
            /// Receivers are private staging buffers; final LZX framing must succeed before results escape.</summary>
            private static void DecodeFolder(FolderData folder, CancellationToken token, Action<byte[], int, int, long> receive) {
                int method = folder.Compression & 15;
                byte[]? msZip = method == 1 && folder.ExpandedBytes != 0 ? new byte[2 * OfficeMsZipDecoder.WindowBytes] : null;
                var lzx = method == 3 && folder.ExpandedBytes != 0
                    ? new global::OfficeIMO.OfficeLzxDecoder(checked((int)folder.ExpandedBytes), (folder.Compression >> 8) & 31, token) : null;
                long expanded = 0;
                try {
                    foreach (FramePayload block in folder.Frames) {
                        token.ThrowIfCancellationRequested();
                        if (method == 0) receive(block.Data, block.Offset, block.ExpandedLength, expanded);
                        else if (method == 1) {
                            int dictionary = (int)Math.Min(expanded, OfficeMsZipDecoder.WindowBytes);
                            OfficeMsZipDecoder.Decompress(block.Data, block.Offset, block.CompressedLength,
                                msZip!, dictionary, block.ExpandedLength, token);
                            receive(msZip!, dictionary, block.ExpandedLength, expanded);
                            int keep = Math.Min(dictionary + block.ExpandedLength, OfficeMsZipDecoder.WindowBytes);
                            Buffer.BlockCopy(msZip!, dictionary + block.ExpandedLength - keep, msZip!, 0, keep);
                        } else {
                            byte[] frame = lzx!.DecodeFrame(block.Data, block.Offset, block.CompressedLength, block.ExpandedLength);
                            receive(frame, 0, block.ExpandedLength, expanded);
                        }
                        expanded += block.ExpandedLength;
                    }
                    lzx?.Complete();
                } catch (global::OfficeIMO.OfficeLzxException exception) {
                    throw new OfficeCabinetException("CAB_" + exception.Code, exception.Message, null, exception);
                }
            }
        }

        private sealed class FolderData(IEnumerable<FramePayload> frames, long expandedBytes, ushort compression) {
            internal IEnumerable<FramePayload> Frames { get; } = frames;
            internal long ExpandedBytes { get; } = expandedBytes;
            internal ushort Compression { get; } = compression;
        }

        private readonly record struct FramePayload(byte[] Data, int Offset, int CompressedLength, int ExpandedLength);
    }
}
