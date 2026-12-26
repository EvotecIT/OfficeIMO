namespace OfficeIMO.Email;

/// <summary>Reads one framed MS-OXCFXICS FastTransfer message from concatenated transfer buffers.</summary>
internal static partial class FastTransferMessageReader {
    /// <summary>
    /// Reads one StartMessage or StartFAIMsg record with all its subobjects. The caller retains ownership of
    /// <paramref name="source"/>. Malformed or unsupported content throws before a message is returned.
    /// </summary>
    internal static FastTransferMessage Read(Stream source, FastTransferLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        options ??= new FastTransferLoadOptions();
        options.Validate();
        using var reader = new BinaryReader(source, Encoding.UTF8, leaveOpen: true);
        try {
            return new Parser(reader, options, cancellationToken).Read();
        } catch (EndOfStreamException exception) {
            throw new InvalidDataException("The FastTransfer message is truncated.", exception);
        } catch (DecoderFallbackException exception) {
            throw new InvalidDataException("The FastTransfer message contains an invalid encoded string.", exception);
        }
    }

    private sealed partial class Parser {
        // MS-OXCFXICS 2.2.4.1.4 and 2.2.4.2.
        private const uint StartMessage = 0x400C0003, StartFai = 0x40100003, EndMessage = 0x400D0003;
        private const uint StartRecipient = 0x40030003, EndRecipient = 0x40040003;
        private const uint StartAttachment = 0x40000003, EndAttachment = 0x400E0003;
        private const uint StartEmbedded = 0x40010003, EndEmbedded = 0x40020003;
        private const uint DeleteSubobjects = 0x40160003, AttachmentNumber = 0x0E210003;
        private const uint RecipientSubobject = 0x0E12000D, AttachmentSubobject = 0x0E13000D;

        private readonly BinaryReader _input;
        private readonly FastTransferLoadOptions _options;
        private readonly CancellationToken _cancellationToken;
        private int _remainingBytes;
        private int _remainingEntries;
        private int _remainingMultiValueElements;
        private uint _tag;

        internal Parser(BinaryReader input, FastTransferLoadOptions options, CancellationToken cancellationToken) {
            _input = input;
            _options = options;
            _cancellationToken = cancellationToken;
            _remainingBytes = options.MaxInputBytes;
            _remainingEntries = options.MaxEntries;
            _remainingMultiValueElements = options.MaxMultiValueElements;
        }

        internal FastTransferMessage Read() {
            NextTag();
            SkipDnPrefix();
            Require(_tag == StartMessage || _tag == StartFai, "Expected a FastTransfer message marker.");
            bool isAssociated = _tag == StartFai;
            NextTag();
            FastTransferMessage message = ReadMessage(EndMessage, isAssociated, 0, _options.String8CodePage);
            _cancellationToken.ThrowIfCancellationRequested();
            Require(_input.BaseStream.ReadByte() == -1, "Unexpected bytes follow the FastTransfer message.");
            return message;
        }

        private FastTransferMessage ReadMessage(uint end, bool associated, int depth, int inheritedCodePage) {
            Require(depth <= _options.MaxNestedMessageDepth, "The FastTransfer embedded-message limit was exceeded.");
            SkipDnPrefix();
            List<MapiProperty> properties = ReadProperties();
            int codePage = properties.GetNullableMapiValue(MapiKnownProperties.PidTag.MessageCodepage) ??
                properties.GetNullableMapiValue(MapiKnownProperties.PidTag.InternetCodepage) ??
                properties.GetNullableMapiValue(MapiKnownProperties.PidTag.CodePageId) ?? inheritedCodePage;
            DecodeString8(properties, _options.String8CodePage);

            ReadDeleteDirective(RecipientSubobject);
            var recipients = new List<IReadOnlyList<MapiProperty>>();
            while (_tag == StartRecipient) {
                TakeEntry();
                NextTag();
                List<MapiProperty> row = ReadProperties();
                Require(_tag == EndRecipient, "Expected the FastTransfer recipient end marker.");
                DecodeString8(row, _options.String8CodePage);
                recipients.Add(row.AsReadOnly());
                NextTag();
            }

            ReadDeleteDirective(AttachmentSubobject);
            var attachments = new List<FastTransferAttachment>();
            while (_tag == StartAttachment) {
                TakeEntry();
                attachments.Add(ReadAttachment(depth, codePage));
            }
            Require(_tag == end, "Expected the FastTransfer message end marker.");
            return new FastTransferMessage(associated, properties, recipients, attachments, codePage);
        }

        private FastTransferAttachment ReadAttachment(int parentDepth, int codePage) {
            NextTag();
            Require(_tag == AttachmentNumber, "Expected PidTagAttachNumber after NewAttach.");
            MapiProperty number = ReadProperty();
            SkipDnPrefix();
            List<MapiProperty> properties = ReadProperties();
            Require(properties.All(p => p.PropertyTag != AttachmentNumber), "Duplicate FastTransfer attachment number.");
            properties.Insert(0, number);
            DecodeString8(properties, _options.String8CodePage);

            FastTransferMessage? embedded = null;
            if (_tag == StartEmbedded) {
                NextTag();
                embedded = ReadMessage(EndEmbedded, false, parentDepth + 1, codePage);
                NextTag();
            }
            Require(_tag == EndAttachment, "Expected the FastTransfer attachment end marker.");
            NextTag();
            return new FastTransferAttachment(properties, embedded);
        }

        private List<MapiProperty> ReadProperties() {
            var properties = new List<MapiProperty>();
            var tags = new HashSet<uint>();
            while (!IsControlTag(_tag)) {
                Require((_tag >> 16) != 0, "A FastTransfer property identifier was missing.");
                MapiProperty property = ReadProperty();
                Require(tags.Add(property.PropertyTag), "Duplicate FastTransfer property tag.");
                properties.Add(property);
            }
            return properties;
        }

        private static bool IsControlTag(uint tag) => tag is
            StartAttachment or StartEmbedded or EndEmbedded or StartRecipient or EndRecipient or
            0x40090003 or 0x400A0003 or 0x400B0003 or StartMessage or EndMessage or EndAttachment or
            0x400F0003 or StartFai or 0x40110102 or 0x40120003 or 0x40130003 or 0x40140003 or
            0x40150003 or DeleteSubobjects or 0x40180003 or 0x402F0003 or 0x403A0003 or 0x403B0003 or
            0x4074000B or 0x4075000B or 0x407A0003 or 0x407B0102 or 0x407C0003 or 0x407D0003 ||
            IsDnPrefix(tag);

        private static bool IsDnPrefix(uint tag) => (tag >> 16) == 0x4008 &&
            ((ushort)tag is 0x001E or 0x001F || (tag & 0x8000) != 0);

        private void SkipDnPrefix() {
            if (!IsDnPrefix(_tag)) return;
            TakeEntry();
            _ = ReadBytes(ReadLength());
            NextTag();
        }

        private void ReadDeleteDirective(uint expectedSubobject) {
            if (_tag != DeleteSubobjects) return;
            uint subobject = ReadUInt32();
            if (expectedSubobject == RecipientSubobject && subobject == AttachmentSubobject) {
                NextTag();
                Require(_tag != StartRecipient && _tag != DeleteSubobjects, "Attachments preceded FastTransfer recipients.");
                return;
            }
            Require(subobject == expectedSubobject, "Unexpected FastTransfer subobject directive.");
            // A standalone copy is written into a new item, so there are no existing children to clear.
            NextTag();
        }

        private void NextTag() {
            _cancellationToken.ThrowIfCancellationRequested();
            _tag = ReadUInt32();
        }

        private uint ReadUInt32() {
            Reserve(sizeof(uint));
            return _input.ReadUInt32();
        }

        private void TakeEntry() => Require(_remainingEntries-- > 0, "The FastTransfer entry limit was exceeded.");

        private void Reserve(int size) {
            Require(size >= 0 && size <= _remainingBytes, "The FastTransfer byte limit was exceeded.");
            _remainingBytes -= size;
        }

        private static void Require(bool condition, string message) {
            if (!condition) throw new InvalidDataException(message);
        }
    }
}
