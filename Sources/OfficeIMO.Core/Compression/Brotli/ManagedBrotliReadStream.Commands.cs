using System.Buffers.Binary;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Compression;

internal sealed partial class ManagedBrotliReadStream {
    // Between two checks of the input position, at most this many bytes are loaded.
    private const int InputMargin = 48;
    // Copies move 16 bytes at a time, so they can write up to 15 bytes past their end.
    private const int CopyMargin = 16;

    /// <summary>Decodes whole commands while the buffered input and the output have room to spare, with the bits in locals. A
    /// command that doesn't fit is left where it stopped, in the state from which <see cref="ReadCore"/> continues it.</summary>
    /// <returns>Where the output ends.</returns>
    private int ReadCommands(byte[] output, int start, int offset, int end) {
        ManagedBrotliMetaBlock block = _block!;
        ManagedBrotliBitReader input = _input;
        byte[] history = _history!;
        int blockEnd = offset + _remaining, last = Math.Min(end, blockEnd);
        long origin = _total - offset;
        int first = offset, window = _window, mask = _mask;
        int recent0 = _recent[0], recent1 = _recent[1], recent2 = _recent[2], recent3 = _recent[3];

        ref byte stream = ref input.Buffer[0];
        int inputLimit = input.End - InputMargin;
        int position = input.Start, available = input.Available;
        ulong bits = input.Bits;
        ref byte target = ref output[0];

        // Every tree has a table of the same size, so that its number gives the place of its table.
        ref ushort literalTables = ref block.Tables.Literals[0];
        ref ushort commandTables = ref block.Tables.Commands[0];
        ref ushort distanceTables = ref block.Tables.Distances[0];
        ref ulong commandValues = ref ManagedBrotliData.Commands[0];
        byte[]? distanceMap = block.DistanceMap;
        int literalsLeft = block.LiteralTypes.Left, commandsLeft = block.CommandTypes.Left, distancesLeft = block.DistanceTypes.Left;
        int commandTable = block.CommandTypes.Current * ManagedBrotliPrefixCode.TableSize;
        int literalType = block.LiteralTypes.Current;
        int literalTree = block.UniformLiteralTree(literalType);

        while (offset < last && position <= inputLimit) {
            if (commandsLeft == 0) {
                input.Resume(bits, available, position);
                block.CommandTypes.Switch(input);
                (bits, available, position) = (input.Bits, input.Available, input.Start);
                commandsLeft = block.CommandTypes.Left;
                commandTable = block.CommandTypes.Current * ManagedBrotliPrefixCode.TableSize;
                if (position > inputLimit) break;
            }
            if (++_uncharged >= CommandsPerCharge) {
                CheckCancellation();
                ChargeCommands();
            }

            Refill(ref stream, ref bits, ref available, ref position);
            commandsLeft--;
            int symbol = Unsafe.Add(ref commandTables, commandTable + (int)(bits & ManagedBrotliPrefixCode.TableMask));
            if (symbol == ManagedBrotliPrefixCode.LongCode) symbol = block.CommandCode(commandTable / ManagedBrotliPrefixCode.TableSize).DecodeLong(bits);
            int length = symbol & 15;
            symbol >>= 4;
            bits >>= length;
            available -= length;
            ulong command = Unsafe.Add(ref commandValues, symbol);
            int extra = (byte)(command >> 32);
            int literals = (ushort)command + (int)(bits & ((1UL << extra) - 1));
            bits >>= extra;
            available -= extra;
            extra = (byte)(command >> 40);
            if (available < extra) Refill(ref stream, ref bits, ref available, ref position);
            int copy = (ushort)(command >> 16) + (int)(bits & ((1UL << extra) - 1));
            bits >>= extra;
            available -= extra;

            if (literals != 0) {
                if (literals > blockEnd - offset) {
                    input.Resume(bits, available, position);
                    throw input.Invalid("insert length within the meta-block");
                }
                int left = Math.Min(literals, end - offset);
                literals -= left;
                while (left != 0) {
                    if (literalsLeft == 0) {
                        input.Resume(bits, available, position);
                        block.LiteralTypes.Switch(input);
                        (bits, available, position) = (input.Bits, input.Available, input.Start);
                        literalsLeft = block.LiteralTypes.Left;
                        literalType = block.LiteralTypes.Current;
                        literalTree = block.UniformLiteralTree(literalType);
                    }
                    int run = Math.Min(left, literalsLeft), runEnd = offset + run;
                    if (literalTree >= 0) {
                        ref ushort table = ref Unsafe.Add(ref literalTables, literalTree * ManagedBrotliPrefixCode.TableSize);
                        while (offset < runEnd && position <= inputLimit) {
                            // One load gives at least 56 bits, enough for three codes of up to 15.
                            Refill(ref stream, ref bits, ref available, ref position);
                            int stop = Math.Min(runEnd, offset + 3);
                            do {
                                int entry = Unsafe.Add(ref table, (int)(bits & ManagedBrotliPrefixCode.TableMask));
                                if (entry == ManagedBrotliPrefixCode.LongCode) entry = block.LiteralCode(literalTree).DecodeLong(bits);
                                bits >>= entry & 15;
                                available -= entry & 15;
                                Unsafe.Add(ref target, offset) = (byte)(entry >> 4);
                            } while (++offset < stop);
                        }
                    } else {
                        ref byte map = ref block.LiteralMap![literalType << 6];
                        ref byte lastContext = ref block.LastContexts(literalType)[0];
                        ref byte previousContext = ref block.PreviousContexts(literalType)[0];
                        int latest = offset > first ? Unsafe.Add(ref target, offset - 1) : _last;
                        int previous = offset > first + 1 ? Unsafe.Add(ref target, offset - 2) : offset > first ? _last : _previous;
                        while (offset < runEnd && position <= inputLimit) {
                            Refill(ref stream, ref bits, ref available, ref position);
                            int stop = Math.Min(runEnd, offset + 3);
                            do {
                                int tree = Unsafe.Add(ref map, Unsafe.Add(ref lastContext, latest) | Unsafe.Add(ref previousContext, previous));
                                int entry = Unsafe.Add(ref literalTables, tree * ManagedBrotliPrefixCode.TableSize + (int)(bits & ManagedBrotliPrefixCode.TableMask));
                                if (entry == ManagedBrotliPrefixCode.LongCode) entry = block.LiteralCode(tree).DecodeLong(bits);
                                bits >>= entry & 15;
                                available -= entry & 15;
                                previous = latest;
                                latest = (byte)(entry >> 4);
                                Unsafe.Add(ref target, offset) = (byte)latest;
                            } while (++offset < stop);
                        }
                    }
                    int unread = runEnd - offset;
                    literalsLeft -= run - unread;
                    left -= run - unread;
                    if (position > inputLimit) break;
                }
                literals += left;
                // The input can also run low at the end of the literals; the distance then waits for more of it.
                if (literals != 0 || position > inputLimit) {
                    if (offset == blockEnd) break;
                    _literals = literals;
                    _copyLength = copy;
                    _command = symbol;
                    break;
                }
                if (offset == blockEnd) break;
            }

            int distance = recent0;
            bool push = false;
            if (symbol >= 128) {
                if (distancesLeft == 0) {
                    input.Resume(bits, available, position);
                    block.DistanceTypes.Switch(input);
                    (bits, available, position) = (input.Bits, input.Available, input.Start);
                    distancesLeft = block.DistanceTypes.Left;
                    if (position > inputLimit) {
                        _copyLength = copy;
                        _command = symbol;
                        break;
                    }
                }
                distancesLeft--;
                Refill(ref stream, ref bits, ref available, ref position);
                int tree = distanceMap == null ? 0 : distanceMap[(block.DistanceTypes.Current << 2) | Math.Min(3, copy - 2)];
                int code = Unsafe.Add(ref distanceTables, tree * ManagedBrotliPrefixCode.TableSize + (int)(bits & ManagedBrotliPrefixCode.TableMask));
                if (code == ManagedBrotliPrefixCode.LongCode) code = block.DistanceCode(tree).DecodeLong(bits);
                bits >>= code & 15;
                available -= code & 15;
                code >>= 4;
                push = code != 0;
                if (code >= 16) {
                    distance = block.Distance(code, ref bits, ref available);
                } else if (code >= 4) {
                    distance = ManagedBrotliMetaBlock.NearDistance(code, recent0, recent1);
                } else if (code != 0) {
                    distance = code == 1 ? recent1 : code == 2 ? recent2 : recent3;
                }
                if (distance <= 0) {
                    input.Resume(bits, available, position);
                    throw input.Invalid("a positive backward distance");
                }
            }

            long reach = Math.Min(origin + offset, window);
            if (distance > reach) {
                input.Resume(bits, available, position);
                copy = ManagedBrotliData.TransformWord(input, copy, distance - (int)reach - 1, _word);
                if (copy > blockEnd - offset) throw input.Invalid("copy length within the meta-block");
                int take = Math.Min(copy, end - offset);
                Buffer.BlockCopy(_word, 0, output, offset, take);
                offset += take;
                if (take < copy) {
                    _pending = copy - take;
                    _wordOffset = take;
                    _copyDistance = 0;
                    break;
                }
                continue;
            }
            if (push) {
                recent3 = recent2;
                recent2 = recent1;
                recent1 = recent0;
                recent0 = distance;
            }
            if (copy > blockEnd - offset) {
                input.Resume(bits, available, position);
                throw input.Invalid("copy length within the meta-block");
            }

            if (copy + CopyMargin <= end - offset) {
                ref byte to = ref Unsafe.Add(ref target, offset);
                if (distance <= offset - start) {
                    if (distance >= 16) {
                        Copy(ref Unsafe.Subtract(ref to, distance), ref to, copy);
                        offset += copy;
                        continue;
                    }
                } else if (distance - (offset - start) >= copy) {
                    int source = (int)(origin + offset - distance) & mask;
                    if (source + copy + CopyMargin <= history.Length) {
                        Copy(ref Unsafe.Add(ref history[0], source), ref to, copy);
                        offset += copy;
                        continue;
                    }
                }
            }
            int part = Math.Min(copy, end - offset);
            CopyHistory(output, start, offset, part, distance, origin + offset);
            offset += part;
            if (part < copy) {
                _pending = copy - part;
                _copyDistance = distance;
            }
        }

        input.Resume(bits, available, position);
        block.LiteralTypes.Left = literalsLeft;
        block.CommandTypes.Left = commandsLeft;
        block.DistanceTypes.Left = distancesLeft;
        _recent[0] = recent0;
        _recent[1] = recent1;
        _recent[2] = recent2;
        _recent[3] = recent3;
        if (offset != first) Advance(output, first, offset - first);
        return offset;
    }

    /// <summary>Fills up to 56 to 63 bits. The bits above <paramref name="available"/> are already those of the next byte.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Refill(ref byte stream, ref ulong bits, ref int available, ref int position) {
        ulong word = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref stream, position));
        if (!BitConverter.IsLittleEndian) word = BinaryPrimitives.ReverseEndianness(word);
        bits |= word << available;
        position += (63 - available) >> 3;
        available |= 56;
    }

    /// <summary>Copies 16 bytes at a time from at least 16 bytes away.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Copy(ref byte source, ref byte target, int count) {
        int copied = 0;
        do {
            ulong low = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref source, copied));
            ulong high = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref source, copied + 8));
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref target, copied), low);
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref target, copied + 8), high);
            copied += 16;
        } while (copied < count);
    }
}
