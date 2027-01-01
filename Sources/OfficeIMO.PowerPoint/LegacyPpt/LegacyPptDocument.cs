using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt {
    /// <summary>
    /// Represents the dependency-free, normalized contents of a PowerPoint 97-2003 binary presentation.
    /// </summary>
    internal sealed partial class LegacyPptDocument {
        private const ushort RecordDocument = 0x03E8;
        private const ushort RecordDocumentTextInfo = 0x03F2;
        private const ushort RecordDocumentAtom = 0x03E9;
        private const ushort RecordSlide = 0x03EE;
        private const ushort RecordSlideAtom = 0x03EF;
        private const ushort RecordSlidePersistAtom = 0x03F3;
        private const ushort RecordMainMaster = 0x03F8;
        private const ushort RecordSlideShowSlideInfoAtom = 0x03F9;
        private const ushort RecordColorSchemeAtom = 0x07F0;
        private const ushort RecordFontCollection = 0x07D5;
        private const ushort RecordSoundCollection = 0x07E4;
        private const ushort RecordSoundCollectionAtom = 0x07E5;
        private const ushort RecordSound = 0x07E6;
        private const ushort RecordSoundDataBlob = 0x07E7;
        private const ushort RecordDrawing = 0x040C;
        private const ushort RecordPlaceholder = 0x0BC3;
        private const ushort RecordTextHeaderAtom = 0x0F9F;
        private const ushort RecordTextChars = 0x0FA0;
        private const ushort RecordStyleTextPropAtom = 0x0FA1;
        private const ushort RecordTextMasterStyleAtom = 0x0FA3;
        private const ushort RecordTextRulerAtom = 0x0FA6;
        private const ushort RecordTextBytes = 0x0FA8;
        private const ushort RecordTextSpecialInfoAtom = 0x0FAA;
        private const ushort RecordFontEntityAtom = 0x0FB7;
        private const ushort RecordFontEmbedDataBlob = 0x0FB8;
        private const ushort RecordSlideListWithText = 0x0FF0;
        private const ushort OfficeArtSpContainer = 0xF004;
        private const ushort OfficeArtSpgrContainer = 0xF003;
        private const ushort OfficeArtSolverContainer = 0xF005;
        private const ushort OfficeArtFConnectorRule = 0xF012;
        private const ushort OfficeArtBStoreContainer = 0xF001;
        private const ushort OfficeArtFbse = 0xF007;
        private const ushort OfficeArtFspgr = 0xF009;
        private const ushort OfficeArtFsp = 0xF00A;
        private const ushort OfficeArtFopt = 0xF00B;
        private const ushort OfficeArtTertiaryFopt = 0xF122;
        private const ushort OfficeArtClientTextbox = 0xF00D;
        private const ushort OfficeArtChildAnchor = 0xF00F;
        private const ushort OfficeArtClientAnchor = 0xF010;

        private readonly List<LegacyPptSlide> _slides = new();
        private readonly List<LegacyPptMaster> _masters = new();
        private readonly HashSet<uint> _readNotesOffsets = new();
        private readonly List<OfficeArtBlipStoreEntry> _blipStoreEntries = new();
        private readonly List<LegacyPptPictureBullet> _pictureBullets = new();
        private readonly Dictionary<ushort, LegacyPptPictureBullet>
            _pictureBulletsByIndex = new();
        private readonly List<LegacyPptFont> _fonts = new();
        private readonly Dictionary<ushort, LegacyPptFont> _fontsByIndex = new();
        private readonly List<LegacyPptSound> _sounds = new();
        private readonly Dictionary<uint, LegacyPptSound> _soundsById = new();
        private readonly List<PptImportDiagnostic> _diagnostics = new();
        private LegacyPptRecordTraversalBudget _recordBudget = null!;
        private LegacyPptDecodedStorageBudget _decodedStorageBudget = null!;
        private int _connectorRuleCount;
        private bool _childAnchorsUseEmus;
        private HashSet<int>? _slidePlaceholderPositions;
        private IReadOnlyList<LegacyPptTextMasterStyle> _currentTextStyles = Array.Empty<LegacyPptTextMasterStyle>();
        private int _commentCount;

        private LegacyPptDocument() { }

        internal LegacyPptPackage Package { get; private set; } = null!;

        /// <summary>Gets the slide width in PowerPoint master units (576 units per inch).</summary>
        public int SlideWidth { get; private set; } = 7200;

        /// <summary>Gets the slide height in PowerPoint master units (576 units per inch).</summary>
        public int SlideHeight { get; private set; } = 5400;

        /// <summary>Gets the complete binary document settings when the DocumentAtom is valid.</summary>
        public LegacyPptDocumentSettings? DocumentSettings { get; private set; }

        /// <summary>Gets the decoded slides in display order.</summary>
        public IReadOnlyList<LegacyPptSlide> Slides => _slides;

        /// <summary>Gets decoded main masters and title masters in document order.</summary>
        public IReadOnlyList<LegacyPptMaster> Masters => _masters;

        /// <summary>Gets the document-level OfficeArt BLIP store in one-based reference order.</summary>
        public IReadOnlyList<OfficeArtBlipStoreEntry> BlipStoreEntries => _blipStoreEntries;

        /// <summary>Gets PPT9 document-level picture bullets by their sparse zero-based indexes.</summary>
        public IReadOnlyList<LegacyPptPictureBullet> PictureBullets =>
            _pictureBullets;

        /// <summary>Gets document fonts by their binary PowerPoint font index.</summary>
        public IReadOnlyList<LegacyPptFont> Fonts => _fonts;

        /// <summary>Gets the document-level sounds referenced by transitions and interactive actions.</summary>
        public IReadOnlyList<LegacyPptSound> Sounds => _sounds;

        /// <summary>
        /// Gets the number of unique bounded delayed-BLIP payload ranges
        /// hashed while importing the picture store.
        /// </summary>
        internal int DelayedBlipPayloadHashRangeCount { get; private set; }

        /// <summary>Gets the sound identifier seed stored by the document, when valid.</summary>
        public uint? SoundIdSeed { get; private set; }

        /// <summary>Gets the complete VBA project storage referenced by the presentation, when present.</summary>
        public LegacyPptVbaProject? VbaProject { get; private set; }

        /// <summary>Gets import diagnostics, including preserve-only content.</summary>
        public IReadOnlyList<PptImportDiagnostic> Diagnostics => _diagnostics;

        /// <summary>Gets whether the source package was password-encrypted with binary RC4 CryptoAPI encryption.</summary>
        public bool WasEncryptedSource => Package.WasEncryptedSource;

        /// <summary>Gets the source RC4 key size in bits, or <see langword="null"/> for an unencrypted source.</summary>
        public int? EncryptionKeySizeBits => Package.EncryptionKeySizeBits;

        /// <summary>
        /// Gets whether the encrypted source protected its document-property streams,
        /// or <see langword="null"/> for an unencrypted source.
        /// </summary>
        public bool? EncryptedDocumentProperties =>
            Package.EncryptedDocumentProperties;

        /// <summary>Loads a PowerPoint 97-2003 binary presentation from a path.</summary>
        public static LegacyPptDocument Load(string path, LegacyPptImportOptions? options = null) {
            ArgumentNullException.ThrowIfNull(path);
            options ??= new LegacyPptImportOptions();
            using var stream = new FileStream(path, FileMode.Open,
                FileAccess.Read, FileShare.Read);
            return Load(OfficeInvalidFile.ReadLimited(OfficeLimitOwners.PowerPoint,
                () => OfficeStreamReader.ReadAllBytes(stream, options.MaxInputBytes)), options);
        }

        /// <summary>Loads a PowerPoint 97-2003 binary presentation from a stream.</summary>
        public static LegacyPptDocument Load(Stream stream, LegacyPptImportOptions? options = null) {
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
            options ??= new LegacyPptImportOptions();
            return Load(OfficeInvalidFile.ReadLimited(OfficeLimitOwners.PowerPoint,
                () => OfficeStreamReader.ReadAllBytes(stream, options.MaxInputBytes)), options);
        }

        /// <summary>Loads a PowerPoint 97-2003 binary presentation from bytes.</summary>
        public static LegacyPptDocument Load(byte[] bytes, LegacyPptImportOptions? options = null) {
            return Load(bytes, options, CancellationToken.None);
        }

        private static LegacyPptDocument LoadCore(byte[] bytes,
            LegacyPptImportOptions? options,
            CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(bytes);
            options ??= new LegacyPptImportOptions();
            options.Validate();
            if (bytes.Length > options.MaxInputBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxInputBytes", options.MaxInputBytes,
                    message: $"The binary PowerPoint input exceeds {options.MaxInputBytes} bytes.");
            }
            cancellationToken.ThrowIfCancellationRequested();
            var recordBudget = new LegacyPptRecordTraversalBudget(
                options.MaxRecordCount);
            var decodedStorageBudget = new LegacyPptDecodedStorageBudget(
                options.MaxDecodedStorageBytes);
            LegacyPptPackage package = LegacyPptPackage.Read(bytes, options,
                recordBudget, decodedStorageBudget, cancellationToken, preserveResourceLimits: true);
            var presentation = new LegacyPptDocument {
                Package = package,
                _recordBudget = recordBudget,
                _decodedStorageBudget = decodedStorageBudget,
                _securityRecordBudget = recordBudget
            };
            if (package.WasEncryptedSource) {
                presentation.AddDiagnostic("ppt-encryption-decrypted",
                    OfficeDiagnosticSeverity.Information,
                    $"The RC4 CryptoAPI encrypted presentation was decrypted with its {package.EncryptionKeySizeBits}-bit key descriptor.",
                    null);
            }
            presentation.AddCompoundFeatureDiagnostics(package.CompoundFile, options);
            presentation.Parse(package, options, cancellationToken);
            recordBudget.ThrowIfExceeded();
            decodedStorageBudget.ThrowIfExceeded();
            return presentation;
        }

        /// <summary>Creates a compact import inventory.</summary>
        public LegacyPptImportReport CreateImportReport() => new LegacyPptImportReport(this);

        private void Parse(LegacyPptPackage package,
            LegacyPptImportOptions options,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            byte[] documentStream = package.DocumentStream;
            IReadOnlyDictionary<uint, uint> persistOffsets = package.PersistObjectOffsets;
            uint documentPersistId = package.DocumentPersistId;
            if (!persistOffsets.TryGetValue(documentPersistId, out uint documentOffset)) {
                throw new InvalidDataException($"The document persist object {documentPersistId} is missing.");
            }

            LegacyPptRecord document = LegacyPptRecordReader.ReadSingle(documentStream,
                ToBoundedOffset(documentOffset, documentStream.Length,
                    "document persist object"), options, _recordBudget);
            if (document.Type != RecordDocument) {
                throw new InvalidDataException($"Persist object {documentPersistId} is record 0x{document.Type:X4}, not DocumentContainer.");
            }

            LegacyPptRecord? documentAtom = document.Children.FirstOrDefault(record => record.Type == RecordDocumentAtom);
            ParseDocumentSettings(documentAtom);
            ParseDocumentHeaderFooterSettings(document, options);

            cancellationToken.ThrowIfCancellationRequested();
            ParseBlipStore(document, package, options, cancellationToken);
            ParsePictureBullets(document, options);
            ParseFontCollection(document, options);
            ParseSoundCollection(document, options);
            ParseNamedShows(document, options);
            ParseHyperlinks(document, options);
            ParseOutlineStyles9(document, options);
            ParseOleObjects(document, package, options);
            ValidateExternalObjectIdSeed(document, options);
            ParseVbaProject(document, package, options);
            CaptureRawContentSecurityEvidence(document);

            cancellationToken.ThrowIfCancellationRequested();
            ParseSpecialMasters(documentAtom, documentStream, persistOffsets, options);
            ParseDefaultTextStyle(document);
            ParseMasters(document, documentStream, persistOffsets, options,
                cancellationToken);

            LegacyPptRecord? slideList = document.Children.FirstOrDefault(record =>
                record.Type == RecordSlideListWithText && record.Instance == 0);
            if (slideList == null) {
                AddDiagnostic("ppt-slides-missing", OfficeDiagnosticSeverity.Warning,
                    "The document has no slide list.", document.Offset);
                ValidateCustomShowSlideReferences();
                ValidateSoundReferences();
                ValidateExternalObjectSlideReferences();
                return;
            }
            IReadOnlyDictionary<uint, LegacyPptNotesDirectoryEntry> notesDirectory =
                ReadNotesDirectory(document, options);

            LegacyPptRecord[] slidePersists = slideList.Children.Where(
                record => record.Type == RecordSlidePersistAtom).ToArray();
            if (slidePersists.Length > options.MaxSlideCount) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxSlideCount", options.MaxSlideCount,
                    message: $"The binary PowerPoint slide count {slidePersists.Length} exceeds {options.MaxSlideCount}.");
            }

            Dictionary<LegacyPptRecord, IReadOnlyList<IReadOnlyList<LegacyPptRecord>>> outlineTexts = ReadOutlineTexts(slideList);
            int slideIndex = 0;
            var readSlides = new HashSet<uint>();
            foreach (LegacyPptRecord slidePersist in slidePersists) {
                cancellationToken.ThrowIfCancellationRequested();
                if (slidePersist.PayloadLength < 16) {
                    AddDiagnostic("ppt-slide-persist-truncated", OfficeDiagnosticSeverity.Warning,
                        "A slide directory entry is truncated and was skipped.", slidePersist.Offset);
                    continue;
                }
                uint persistId = slidePersist.ReadUInt32(0);
                uint slideId = slidePersist.ReadUInt32(12);
                if (!persistOffsets.TryGetValue(persistId, out uint slideOffset)) {
                    AddDiagnostic("ppt-slide-persist-missing", OfficeDiagnosticSeverity.Warning,
                        $"Slide {slideId} references missing persist object {persistId}.", slidePersist.Offset);
                    continue;
                }
                if (!readSlides.Add(slideOffset)) {
                    AddDiagnostic("ppt-slide-persist-repeated", OfficeDiagnosticSeverity.Warning,
                        $"Slide {slideId} repeats the persist object of another slide and was skipped.", slidePersist.Offset);
                    continue;
                }

                LegacyPptRecord slideRecord = LegacyPptRecordReader.ReadSingle(documentStream,
                    ToBoundedOffset(slideOffset, documentStream.Length,
                        "slide persist object"), options, _recordBudget);
                if (slideRecord.Type != RecordSlide) {
                    AddDiagnostic("ppt-slide-type", OfficeDiagnosticSeverity.Warning,
                        $"Slide {slideId} points to record 0x{slideRecord.Type:X4}; the slide was skipped.", slideRecord.Offset);
                    continue;
                }

                var slide = new LegacyPptSlide(slideId, persistId) { Name = $"Slide {++slideIndex}" };
                SelectOutlineTexts(outlineTexts[slidePersist], slideId);
                ParseSlide(slideRecord, slide, options);
                ClearOutlineTexts();
                cancellationToken.ThrowIfCancellationRequested();
                TryReadNotes(slide, documentStream, persistOffsets, notesDirectory, options);
                _slides.Add(slide);
            }
            ValidateCustomShowSlideReferences();
            ValidateSoundReferences();
            ValidateExternalObjectSlideReferences();
        }

        private void ParseSlide(LegacyPptRecord slideRecord, LegacyPptSlide slide, LegacyPptImportOptions options) {
            ParseSlideAtom(slideRecord, slide, options);
            slide.HeaderFooter = ReadHeaderFooterSettings(slideRecord, instance: 0,
                $"slide {slide.SlideId}", allowHeader: false, options);
            slide.RoundTripTheme = ReadRoundTripTheme(slideRecord,
                $"slide {slide.SlideId}", options);
            slide.ColorScheme = ReadColorScheme(slideRecord);
            ParseSlideShowInfo(slideRecord, slide, options);
            ParseComments(slideRecord, slide, options);
            LegacyPptColorScheme? effectiveScheme = slide.FollowsMasterColorScheme
                ? _masters.FirstOrDefault(master => master.MasterId == slide.MasterId)?.ColorScheme
                : slide.ColorScheme;
            slide.Background = ReadBackground(slideRecord,
                effectiveScheme ?? slide.ColorScheme, options);
            LegacyPptMaster? slideMaster = FindMaster(slide.MasterId);
            _currentTextStyles = TextStylesOf(slideMaster?.IsMainMaster == false
                ? FindMaster(slideMaster.ParentMasterId)
                : slideMaster);
            _slidePlaceholderPositions = ReadPlaceholderPositions(slideRecord);
            ParseShapes(slideRecord, slide.AddShape, "slide", options,
                effectiveScheme ?? slide.ColorScheme, slide.AddConnectorRule);
            _slidePlaceholderPositions = null;
            _currentTextStyles = TextStylesOf(null);
        }

        private LegacyPptMaster? FindMaster(uint masterId) =>
            _masters.FirstOrDefault(master => master.MasterId == masterId);

        private static IReadOnlyList<LegacyPptTextMasterStyle> TextStylesOf(LegacyPptMaster? master) =>
            master?.TextMasterStyles ?? Array.Empty<LegacyPptTextMasterStyle>();

        /// <summary>
        /// Gets the style of text outside placeholders from the document. Masters that have no such style of their own
        /// use it.
        /// </summary>
        internal LegacyPptTextMasterStyle? DefaultTextStyle { get; private set; }

        private void ParseDefaultTextStyle(LegacyPptRecord document) {
            LegacyPptRecord? record = document.Children.FirstOrDefault(child => child.Type == RecordDocumentTextInfo)
                ?.Children.FirstOrDefault(child => child.Type == RecordTextMasterStyleAtom
                    && child.Instance == (ushort)LegacyPptTextType.Other);
            LegacyPptTextMasterStyle? style = record == null
                ? null
                : LegacyPptTextMasterStyleReader.Read(record, colorScheme: null, _fontsByIndex);
            DefaultTextStyle = style?.IsTruncated == false && style.Levels.Count != 0 ? style : null;
        }

        private void ParseMasters(LegacyPptRecord document, byte[] documentStream,
            IReadOnlyDictionary<uint, uint> persistOffsets,
            LegacyPptImportOptions options,
            CancellationToken cancellationToken) {
            LegacyPptRecord? masterList = document.Children.FirstOrDefault(record =>
                record.Type == RecordSlideListWithText && record.Instance == 1);
            if (masterList == null) return;

            LegacyPptRecord[] masterPersists = masterList.Children.Where(
                record => record.Type == RecordSlidePersistAtom).ToArray();
            if (masterPersists.Length > options.MaxMasterCount) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxMasterCount", options.MaxMasterCount,
                    message: $"The binary PowerPoint master count {masterPersists.Length} exceeds {options.MaxMasterCount}.");
            }
            var readMasters = new HashSet<uint>();
            foreach (LegacyPptRecord masterPersist in masterPersists) {
                cancellationToken.ThrowIfCancellationRequested();
                if (masterPersist.PayloadLength < 20) {
                    AddDiagnostic("ppt-master-persist-truncated", OfficeDiagnosticSeverity.Warning,
                        "A master directory entry is truncated and was skipped.", masterPersist.Offset);
                    continue;
                }
                uint persistId = masterPersist.ReadUInt32(0);
                uint masterId = masterPersist.ReadUInt32(12);
                if (!persistOffsets.TryGetValue(persistId, out uint masterOffset)) {
                    AddDiagnostic("ppt-master-persist-missing", OfficeDiagnosticSeverity.Warning,
                        $"Master 0x{masterId:X8} references missing persist object {persistId}.", masterPersist.Offset);
                    continue;
                }
                if (!readMasters.Add(masterOffset)) {
                    AddDiagnostic("ppt-master-persist-repeated", OfficeDiagnosticSeverity.Warning,
                        $"Master 0x{masterId:X8} repeats the persist object of another master and was skipped.", masterPersist.Offset);
                    continue;
                }

                LegacyPptRecord masterRecord = LegacyPptRecordReader.ReadSingle(documentStream,
                    ToBoundedOffset(masterOffset, documentStream.Length,
                        "master persist object"), options, _recordBudget);
                bool isMainMaster = masterRecord.Type == RecordMainMaster;
                if (!isMainMaster && masterRecord.Type != RecordSlide) {
                    AddDiagnostic("ppt-master-type", OfficeDiagnosticSeverity.Warning,
                        $"Master 0x{masterId:X8} points to record 0x{masterRecord.Type:X4}; it was skipped.",
                        masterRecord.Offset);
                    continue;
                }

                LegacyPptRecord? slideAtom = masterRecord.Children.FirstOrDefault(record =>
                    record.Type == RecordSlideAtom);
                uint parentMasterId = slideAtom != null && slideAtom.PayloadLength >= 16
                    ? slideAtom.ReadUInt32(12)
                    : 0U;
                var master = new LegacyPptMaster(masterId, persistId, isMainMaster, parentMasterId);
                ParseMasterSlideAtom(masterRecord, master, slideAtom, options);
                master.CompositeLayoutType = ReadCompositeLayoutType(masterRecord);
                master.HeaderFooter = ReadHeaderFooterSettings(masterRecord, instance: 0,
                    $"master 0x{masterId:X8}", allowHeader: false, options);
                master.RoundTripTheme = ReadRoundTripTheme(masterRecord,
                    $"master 0x{masterId:X8}", options);
                master.ColorScheme = ReadColorScheme(masterRecord);
                LegacyPptColorScheme? effectiveScheme = !isMainMaster && master.FollowsMasterColorScheme
                    ? _masters.FirstOrDefault(candidate => candidate.MasterId == master.ParentMasterId)?.ColorScheme
                    : master.ColorScheme;
                master.Background = ReadBackground(masterRecord,
                    effectiveScheme ?? master.ColorScheme, options);
                ParseTextMasterStyles(masterRecord, master, effectiveScheme ?? master.ColorScheme, options);
                // A title master has no text styles of its own and uses those of its main master.
                _currentTextStyles = TextStylesOf(isMainMaster ? master : FindMaster(parentMasterId));
                ParseShapes(masterRecord, master.AddShape, isMainMaster ? "main master" : "title master",
                    options, effectiveScheme ?? master.ColorScheme, master.AddConnectorRule);
                _currentTextStyles = TextStylesOf(null);
                _masters.Add(master);
            }
        }

        private void ParseTextMasterStyles(LegacyPptRecord masterRecord, LegacyPptMaster master,
            LegacyPptColorScheme? colorScheme, LegacyPptImportOptions options) {
            IReadOnlyDictionary<ushort, LegacyPptRecord> style9Records =
                ReadMasterTextStyle9Records(masterRecord, options);
            var consumedStyle9Types = new HashSet<ushort>();
            foreach (LegacyPptRecord record in masterRecord.Children.Where(child =>
                         child.Type == RecordTextMasterStyleAtom)) {
                LegacyPptTextMasterStyle? style = LegacyPptTextMasterStyleReader.Read(record,
                    colorScheme, _fontsByIndex);
                if (style == null) {
                    if (options.ReportUnsupportedContent) {
                        AddDiagnostic("ppt-text-master-style-type",
                            OfficeDiagnosticSeverity.Warning,
                            $"TextMasterStyleAtom instance {record.Instance} is not a defined text type and remains preserve-only.",
                            record.Offset);
                    }
                    continue;
                }
                if (style9Records.TryGetValue(record.Instance,
                        out LegacyPptRecord? style9)) {
                    style = LegacyPptTextMasterStyleReader.ApplyStyle9(
                        style, style9, _pictureBulletsByIndex);
                    consumedStyle9Types.Add(record.Instance);
                }
                master.AddTextMasterStyle(style);
                if (style.IsTruncated) {
                    AddDiagnostic("ppt-text-master-style-truncated",
                        OfficeDiagnosticSeverity.Warning,
                        $"The {style.TextType} TextMasterStyleAtom is malformed or truncated and remains preserve-only.",
                        record.Offset);
                } else if (style.HasUnprojectedFormatting && options.ReportUnsupportedContent) {
                    AddDiagnostic("ppt-text-master-style-partial",
                        OfficeDiagnosticSeverity.Warning,
                        $"The {style.TextType} master text style contains legacy-only formatting that remains preserve-only.",
                        record.Offset);
                }
            }
            foreach (ushort instance in style9Records.Keys.Where(instance =>
                         !consumedStyle9Types.Contains(instance))) {
                AddDiagnostic("ppt-text-master-style9-orphan",
                    OfficeDiagnosticSeverity.Warning,
                    $"TextMasterStyle9Atom instance {instance} has no base TextMasterStyleAtom and remains preserve-only.",
                    style9Records[instance].Offset);
            }
        }

        private void ParseShapes(LegacyPptRecord ownerRecord, Action<LegacyPptShape> addShape,
            string ownerDescription, LegacyPptImportOptions options, LegacyPptColorScheme? colorScheme,
            Action<LegacyPptConnectorRule>? addConnectorRule = null) {
            LegacyPptRecord? drawing = ownerRecord.Children.FirstOrDefault(record => record.Type == RecordDrawing);
            if (drawing == null) return;
            CaptureRawInteractionSecurityEvidence(drawing);

            LegacyPptRecord? primaryShapeGroup = drawing.DescendantsAndSelf()
                .FirstOrDefault(record => record.Type == OfficeArtSpgrContainer);
            if (primaryShapeGroup == null) return;

            foreach (LegacyPptRecord child in primaryShapeGroup.Children) {
                LegacyPptShape? shape = child.Type switch {
                    OfficeArtSpContainer => ParseShapeContainer(child, ownerDescription, options, colorScheme),
                    OfficeArtSpgrContainer => ParseShapeGroup(child, ownerDescription, options, colorScheme),
                    _ => null
                };
                if (shape != null) addShape(shape);
            }
            if (addConnectorRule != null) {
                ParseConnectorRules(drawing, addConnectorRule, options);
            }
        }

        private void ParseConnectorRules(LegacyPptRecord drawing,
            Action<LegacyPptConnectorRule> addConnectorRule, LegacyPptImportOptions options) {
            foreach (LegacyPptRecord solver in drawing.DescendantsAndSelf().Where(record =>
                         record.Type == OfficeArtSolverContainer)) {
                foreach (LegacyPptRecord rule in solver.Children.Where(record =>
                             record.Type == OfficeArtFConnectorRule)) {
                    if (_connectorRuleCount >= options.MaxConnectorRuleCount) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxConnectorRuleCount", options.MaxConnectorRuleCount,
                            message: $"The binary PowerPoint connector-rule count exceeds {options.MaxConnectorRuleCount}.");
                    }
                    _connectorRuleCount++;
                    if (rule.PayloadLength < 24) {
                        if (options.ReportUnsupportedContent) {
                            AddDiagnostic("ppt-connector-rule-truncated",
                                OfficeDiagnosticSeverity.Warning,
                                "An OfficeArt connector rule is truncated and was skipped.", rule.Offset);
                        }
                        continue;
                    }
                    addConnectorRule(new LegacyPptConnectorRule(
                        rule.ReadUInt32(0), rule.ReadUInt32(4), rule.ReadUInt32(8),
                        rule.ReadUInt32(12), rule.ReadUInt32(16), rule.ReadUInt32(20)));
                }
            }
        }

        private LegacyPptShape? ParseShapeContainer(LegacyPptRecord shapeContainer,
            string ownerDescription, LegacyPptImportOptions options, LegacyPptColorScheme? colorScheme) {
            LegacyPptRecord? fsp = shapeContainer.Children.FirstOrDefault(record => record.Type == OfficeArtFsp);
            LegacyPptRecord? anchor = shapeContainer.Children.FirstOrDefault(record =>
                record.Type == OfficeArtClientAnchor || record.Type == OfficeArtChildAnchor);
            if (fsp == null || anchor == null || fsp.PayloadLength < 8) return null;

            ushort shapeType = fsp.Instance;
            uint shapeId = fsp.ReadUInt32(0);
            uint shapeFlags = fsp.ReadUInt32(4);
            if ((shapeFlags & OfficeArtBackgroundShapeFlag) != 0) return null;
            LegacyPptBounds bounds;
            try {
                bounds = ReadBounds(anchor, _childAnchorsUseEmus);
            } catch (InvalidDataException) {
                AddDiagnostic("ppt-shape-anchor", OfficeDiagnosticSeverity.Warning,
                    "A shape has an unsupported or truncated anchor and was skipped.", anchor.Offset);
                return null;
            }

            LegacyPptRecord? textbox = ResolveOutlineText(shapeContainer.Children.FirstOrDefault(record =>
                record.Type == OfficeArtClientTextbox), options, out LegacyPptRecord? outlineStyle9);
            LegacyPptTextData textData = textbox == null
                ? new LegacyPptTextData(string.Empty, 0)
                : ReadText(textbox);
            string text = textData.Text;
            LegacyPptRecord? textStyle = textbox?.DescendantsAndSelf().FirstOrDefault(record =>
                record.Type == RecordStyleTextPropAtom);
            LegacyPptRecord? textHeader = textbox?.DescendantsAndSelf().FirstOrDefault(record =>
                record.Type == RecordTextHeaderAtom);
            LegacyPptTextType? textType = ReadTextType(textHeader);
            if (textHeader != null && !textType.HasValue && options.ReportUnsupportedContent) {
                AddDiagnostic("ppt-text-type-invalid", OfficeDiagnosticSeverity.Warning,
                    "A TextHeaderAtom is truncated or contains an undefined text type; its text remains available without master-style classification.",
                    textHeader.Offset);
            }
            LegacyPptRecord? textRulerRecord = textbox?.DescendantsAndSelf().FirstOrDefault(record =>
                record.Type == RecordTextRulerAtom);
            LegacyPptTextRuler? textRuler = LegacyPptTextRulerReader.Read(textRulerRecord,
                out bool isTextRulerTruncated);
            if (textRuler != null && textType.HasValue) {
                IReadOnlyList<LegacyPptTextMasterStyleLevel> masterLevels =
                    LegacyPptTextStyleCascade.Resolve(_currentTextStyles, textType.Value);
                if (masterLevels.Count == 0 && textType == LegacyPptTextType.Other && DefaultTextStyle != null) {
                    masterLevels = LegacyPptTextStyleCascade.ResolveLevels(DefaultTextStyle);
                }
                textRuler = textRuler.WithMasterMargins(masterLevels);
            }
            LegacyPptTextBody textBody = LegacyPptTextStyleReader.Read(text, textData.RawCharacterCount,
                textStyle, colorScheme, _fontsByIndex, textType, textRuler,
                hasRulerRecord: textRulerRecord != null, isRulerTruncated: isTextRulerTruncated);
            LegacyPptRecord? textStyle9 = ReadShapeStyle9(shapeContainer,
                options, out bool isTextStyle9Malformed) ?? outlineStyle9;
            textBody = LegacyPptTextStyle9Reader.Apply(textBody, textStyle9,
                    _pictureBulletsByIndex, isTextStyle9Malformed,
                    options.MaxTextStyle9EntryCount);
            LegacyPptRecord? textSpecialInfo = textbox?.DescendantsAndSelf()
                .FirstOrDefault(record =>
                    record.Type == RecordTextSpecialInfoAtom);
            bool hasDuplicateTextSpecialInfo = textbox?.DescendantsAndSelf()
                .Count(record => record.Type == RecordTextSpecialInfoAtom) > 1;
            textBody = hasDuplicateTextSpecialInfo
                ? textBody.WithLanguageInformation(
                    Array.Empty<LegacyPptTextLanguageRun>(),
                    hasTextSpecialInfoRecord: true,
                    hasUnprojectedTextSpecialInfo: true,
                    isTextSpecialInfoTruncated: true)
                : LegacyPptTextSpecialInfoCodec.Apply(textBody,
                    textSpecialInfo, textData.RawCharacterCount);
            IReadOnlyList<LegacyPptTextField> fields = ReadTextFields(
                textbox, text, options, out bool hasFieldRecords,
                out bool isFieldDataMalformed);
            textBody = textBody.WithFields(fields, hasFieldRecords,
                    isFieldDataMalformed)
                .WithInteractions(ReadTextInteractions(textbox, text.Length, options));
            if (textBody.IsTextSpecialInfoTruncated
                && options.ReportUnsupportedContent) {
                AddDiagnostic("ppt-text-special-info-truncated",
                    OfficeDiagnosticSeverity.Warning,
                    "A TextSpecialInfoAtom is malformed or does not cover its text exactly; language metadata remains preserve-only.",
                    textSpecialInfo?.Offset ?? shapeContainer.Offset);
            } else if (textBody.HasUnprojectedTextSpecialInfo
                       && options.ReportUnsupportedContent) {
                AddDiagnostic("ppt-text-special-info-partial",
                    OfficeDiagnosticSeverity.Information,
                    "Text language and spelling metadata was projected while grammar, bidirectional analysis, extension, smart-tag, transient language, or mixed explicit no-language fields remain preserve-only.",
                    textSpecialInfo?.Offset ?? shapeContainer.Offset);
            }
            LegacyPptPlaceholder? placeholder = ReadPlaceholder(shapeContainer, options);
            LegacyPptShapeKind kind = ClassifyShape(shapeType, textbox != null || text.Length > 0,
                (shapeFlags & (1U << 8)) != 0);
            LegacyPptRecord? fopt = shapeContainer.Children.FirstOrDefault(record =>
                record.Type == OfficeArtFopt);
            LegacyPptRecord? tertiaryFopt = shapeContainer.Children
                .FirstOrDefault(record =>
                    record.Type == OfficeArtTertiaryFopt);
            OfficeArtShapeStyle style = ReadShapeStyle(fopt, tertiaryFopt);
            OfficeArtPictureProperties pictureProperties =
                OfficeArtPictureProperties.Decode(style.Properties);
            OfficeArtShapeTransform transform = OfficeArtShapeTransform.Decode(shapeFlags,
                style.Properties);
            bounds = bounds.ExchangeSides(OfficeArtShapeTransform.IsQuarterTurn(transform.RotationDegrees ?? 0D));
            int? pictureStoreIndex = ReadPictureStoreIndex(style);
            OfficeArtBlipStoreEntry? picture = ResolvePicture(pictureStoreIndex);
            ReadShapeExternalObject(shapeContainer, options,
                out LegacyPptEmbeddedOleObject? oleObject,
                out LegacyPptLinkedOleObject? linkedOleObject,
                out LegacyPptActiveXControl? activeXControl,
                out LegacyPptMedia? media);
            bool isPictureFrame = shapeType == 75;
            if (oleObject != null) {
                kind = LegacyPptShapeKind.OleObject;
            } else if (media?.HasProjectableAudio == true) {
                kind = LegacyPptShapeKind.Media;
            } else if (isPictureFrame) {
                kind = picture?.HasImportableImage == true
                    ? LegacyPptShapeKind.Picture
                    : LegacyPptShapeKind.Unsupported;
            }
            // A straight horizontal or vertical path has no extent on one axis.
            OfficeArtFreeform? freeform = shapeType == 0
                ? OfficeArtFreeform.TryRead(style.Properties, Math.Max(1, bounds.Width) * 72D / 576D, Math.Max(1, bounds.Height) * 72D / 576D)
                : null;
            if (freeform != null && kind == LegacyPptShapeKind.Unsupported) kind = LegacyPptShapeKind.AutoShape;
            var shape = new LegacyPptShape(kind, shapeType, shapeId, shapeContainer.Offset,
                bounds, text, placeholder, style,
                ResolveShapeColor(style.FillColor, colorScheme),
                ResolveShapeColor(style.LineColor, colorScheme), pictureStoreIndex, picture,
                transform, shadowColor: ResolveShapeColor(style.ShadowColor, colorScheme),
                textBody: textBody, interactions: ReadShapeInteractions(shapeContainer, options),
                animation: ReadShapeAnimation(shapeContainer, options),
                oleObject: oleObject, linkedOleObject: linkedOleObject,
                activeXControl: activeXControl, media: media,
                pictureTransparentColor: ResolveShapeColor(
                    pictureProperties.TransparentColor, colorScheme),
                pictureRecolorColor: ResolveShapeColor(
                    pictureProperties.RecolorColor, colorScheme),
                fillBackColor: ResolveShapeColor(style.FillBackColor, colorScheme),
                fillGradientStops: ResolveShapeGradientStops(style, colorScheme),
                fillPicture: style.FillType is 2U or 3U ? ResolvePicture(style.FillBlipStoreIndex) : null,
                freeform: freeform);

            if (textBody.IsStyleTruncated) {
                AddDiagnostic("ppt-text-style-truncated", OfficeDiagnosticSeverity.Warning,
                    "A StyleTextPropAtom is malformed or truncated; its text remains available as plain text.",
                    textStyle?.Offset ?? textbox?.Offset);
            } else {
                if (textBody.IsStyle9Truncated
                    && !isTextStyle9Malformed) {
                    AddDiagnostic("ppt-text-style9-truncated",
                        OfficeDiagnosticSeverity.Warning,
                        "A StyleTextProp9Atom is malformed or cannot be linked to its base character runs; its extended formatting remains preserve-only.",
                        textStyle9?.Offset ?? shapeContainer.Offset);
                }
                if (textBody.HasUnprojectedParagraphFormatting) {
                    AddDiagnostic("ppt-text-paragraph-partial", OfficeDiagnosticSeverity.Warning,
                        textBody.Ruler?.TabStops.Count > PowerPointParagraph.MaximumTabStops
                            ? "The binary text ruler exceeds DrawingML's 32-tab limit. The first 32 stops are projected; all source stops remain preserved in the binary model."
                            : "A text ruler field, unresolved bullet resource, or unsupported bullet size is preserved but not projected yet.",
                        textStyle?.Offset ?? textbox?.Offset);
                }
                if (textBody.HasUnprojectedCharacterFormatting) {
                    AddDiagnostic("ppt-text-character-partial", OfficeDiagnosticSeverity.Warning,
                        "Typeface references and legacy-only character effects are preserved but not projected yet.",
                        textStyle?.Offset ?? textbox?.Offset);
                }
            }
            if (textBody.IsRulerTruncated) {
                AddDiagnostic("ppt-text-ruler-truncated", OfficeDiagnosticSeverity.Warning,
                    "A TextRulerAtom is malformed or truncated; its ruler formatting remains preserved only.",
                    textRulerRecord?.Offset ?? textbox?.Offset);
            }
            if (fopt != null && fopt.Instance > 0 && style.Properties.Count == 0) {
                AddDiagnostic("ppt-shape-style-truncated", OfficeDiagnosticSeverity.Warning,
                    "The OfficeArt property table is truncated and could not be decoded.", fopt.Offset);
            } else if (!isPictureFrame && style.HasUnprojectedVisualStyle) {
                AddDiagnostic("ppt-shape-style-partial", OfficeDiagnosticSeverity.Warning,
                    "The shape uses visual styling that is only partially projected; exact source properties remain preserved.",
                    shapeContainer.Offset);
            }

            if (kind == LegacyPptShapeKind.Picture && options.ReportUnsupportedContent
                && HasSmartArtPictureFallback(style.Properties)) {
                AddDiagnostic("ppt-smartart-picture-fallback", OfficeDiagnosticSeverity.Warning,
                    "The binary SmartArt diagram was imported as its original fallback picture. The diagram is no longer editable.",
                    shapeContainer.Offset);
            }

            if (isPictureFrame && oleObject == null
                && linkedOleObject == null && activeXControl == null
                && media == null
                && kind == LegacyPptShapeKind.Unsupported
                && options.ReportUnsupportedContent) {
                AddPictureDiagnostic(pictureStoreIndex, picture, shapeContainer.Offset);
            } else if (linkedOleObject != null
                       && options.ReportUnsupportedContent) {
                AddDiagnostic("ppt-ole-link-preserved",
                    OfficeDiagnosticSeverity.Warning,
                    $"Linked OLE identifier {linkedOleObject.Id} and its cache are preserved exactly but are not projected to an editable Open XML object.",
                    shapeContainer.Offset);
            } else if (activeXControl != null
                       && options.ReportUnsupportedContent) {
                AddDiagnostic("ppt-activex-preserved",
                    OfficeDiagnosticSeverity.Warning,
                    $"ActiveX identifier {activeXControl.Id} and its Office Forms storage are preserved exactly but are not projected to an editable Open XML control.",
                    shapeContainer.Offset);
            } else if (media != null && options.ReportUnsupportedContent
                       && (!media.HasProjectableAudio || media.Loop
                           || media.Rewind || media.Narration)) {
                AddDiagnostic("ppt-media-preserved",
                    OfficeDiagnosticSeverity.Warning,
                    media.HasProjectableAudio
                        ? $"Embedded WAV media {media.Id} is editable, while its loop, rewind, or narration playback flag remains preserve-only."
                        : $"{media.Kind} media {media.Id} is retained with its native metadata but is not projected as editable embedded media.",
                    shapeContainer.Offset);
            } else if (kind == LegacyPptShapeKind.Unsupported && options.ReportUnsupportedContent) {
                AddDiagnostic("ppt-shape-unsupported", OfficeDiagnosticSeverity.Warning,
                    $"OfficeArt shape type {shapeType} on a {ownerDescription} is not projected to the editable PowerPoint model.", shapeContainer.Offset);
            } else if (OfficeArtPresetShapes.IsApproximation(shapeType)
                && options.ReportUnsupportedContent) {
                AddDiagnostic("ppt-shape-geometry-approximated", OfficeDiagnosticSeverity.Warning,
                    $"OfficeArt shape type {shapeType} uses the closest DrawingML preset geometry.",
                    shapeContainer.Offset);
            }
            return shape;
        }

        private LegacyPptShape? ParseShapeGroup(LegacyPptRecord groupContainer,
            string ownerDescription, LegacyPptImportOptions options, LegacyPptColorScheme? colorScheme) {
            LegacyPptRecord? descriptor = groupContainer.Children.FirstOrDefault(record =>
                record.Type == OfficeArtSpContainer
                && record.Children.Any(child => child.Type == OfficeArtFspgr));
            LegacyPptRecord? fspgr = descriptor?.Children.FirstOrDefault(record => record.Type == OfficeArtFspgr);
            LegacyPptRecord? fsp = descriptor?.Children.FirstOrDefault(record => record.Type == OfficeArtFsp);
            LegacyPptRecord? fopt = descriptor?.Children.FirstOrDefault(record => record.Type == OfficeArtFopt);
            LegacyPptRecord? tertiaryFopt = descriptor?.Children
                .FirstOrDefault(record =>
                    record.Type == OfficeArtTertiaryFopt);
            LegacyPptRecord? anchor = descriptor?.Children.FirstOrDefault(record =>
                record.Type == OfficeArtClientAnchor || record.Type == OfficeArtChildAnchor);
            if (descriptor == null || fspgr == null || fsp == null || anchor == null
                || fsp.PayloadLength < 8 || fspgr.PayloadLength < 16) {
                if (options.ReportUnsupportedContent) {
                    AddDiagnostic("ppt-group-truncated", OfficeDiagnosticSeverity.Warning,
                        $"A shape group on a {ownerDescription} has incomplete coordinate or anchor records.",
                        groupContainer.Offset);
                }
                return null;
            }

            LegacyPptBounds bounds;
            LegacyPptBounds coordinateBounds;
            bool usesEmus = LegacyPptGroupCoordinates.UsesEmus(fspgr);
            try {
                bounds = ReadBounds(anchor, _childAnchorsUseEmus);
                coordinateBounds = CreateBounds(fspgr.ReadInt32(0), fspgr.ReadInt32(4),
                    fspgr.ReadInt32(8), fspgr.ReadInt32(12), usesEmus);
            } catch (InvalidDataException) {
                AddDiagnostic("ppt-group-anchor", OfficeDiagnosticSeverity.Warning,
                    "A shape group has an unsupported or truncated coordinate system.",
                    groupContainer.Offset);
                return null;
            }

            var children = new List<LegacyPptShape>();
            bool outerAnchorsUseEmus = _childAnchorsUseEmus;
            _childAnchorsUseEmus = usesEmus;
            foreach (LegacyPptRecord child in groupContainer.Children.Where(record =>
                         !ReferenceEquals(record, descriptor))) {
                LegacyPptShape? shape = child.Type switch {
                    OfficeArtSpContainer => ParseShapeContainer(child, ownerDescription, options, colorScheme),
                    OfficeArtSpgrContainer => ParseShapeGroup(child, ownerDescription, options, colorScheme),
                    _ => null
                };
                if (shape != null) children.Add(shape);
            }
            _childAnchorsUseEmus = outerAnchorsUseEmus;
            if (children.Count == 0) return null;
            OfficeArtShapeStyle style = ReadShapeStyle(fopt, tertiaryFopt);
            OfficeArtShapeTransform transform = OfficeArtShapeTransform.Decode(fsp.ReadUInt32(4),
                style.Properties);
            bounds = bounds.ExchangeSides(OfficeArtShapeTransform.IsQuarterTurn(transform.RotationDegrees ?? 0D));
            return new LegacyPptShape(LegacyPptShapeKind.Group, fsp.Instance, fsp.ReadUInt32(0),
                groupContainer.Offset, bounds, string.Empty, placeholder: null,
                style, ResolveShapeColor(style.FillColor, colorScheme),
                ResolveShapeColor(style.LineColor, colorScheme), transform: transform,
                groupCoordinateBounds: coordinateBounds, children: children,
                tableStyleFlags: ReadOfficeImoTableStyleFlags(descriptor,
                    options),
                shadowColor: ResolveShapeColor(style.ShadowColor, colorScheme),
                interactions: ReadShapeInteractions(descriptor, options),
                animation: ReadShapeAnimation(descriptor, options),
                fillBackColor: ResolveShapeColor(style.FillBackColor, colorScheme),
                fillGradientStops: ResolveShapeGradientStops(style, colorScheme));
        }

        private static IReadOnlyList<LegacyPptGradientStop> ResolveShapeGradientStops(
            OfficeArtShapeStyle style, LegacyPptColorScheme? colorScheme) =>
            style.FillGradientStops.Select(stop => new LegacyPptGradientStop(
                ResolveShapeColor(stop.Color, colorScheme), stop.Position)).ToArray();

        private void ParseBlipStore(LegacyPptRecord document, LegacyPptPackage package,
            LegacyPptImportOptions options, CancellationToken cancellationToken) {
            LegacyPptRecord? store = document.DescendantsAndSelf()
                .FirstOrDefault(record => record.Type == OfficeArtBStoreContainer);
            if (store == null) return;
            byte[]? picturesStream = package.PicturesStream;
            // Entries that point at the same picture in the stream share one decoded result.
            var delayedReadCache = new OfficeArtBlipStoreEntryReader.DelayedBlipReadCache(
                picturesStream ?? Array.Empty<byte>());
            foreach (LegacyPptRecord fbse in store.Children.Where(record => record.Type == OfficeArtFbse)) {
                cancellationToken.ThrowIfCancellationRequested();
                byte[] bytes = fbse.CopyRecordBytes();
                int remainingDecodedBytes = _decodedStorageBudget
                    .RemainingAllocationBytes;
                int perImageLimit = Math.Min(options.MaxInputBytes,
                    remainingDecodedBytes);
                if (OfficeArtBlipStoreEntryReader.TryRead(bytes, 8, fbse.PayloadLength, fbse.Instance,
                        picturesStream, out OfficeArtBlipStoreEntry? entry,
                        perImageLimit, delayedReadCache)
                    && entry != null) {
                    if (entry.WasImageRejectedBySizeLimit
                        && remainingDecodedBytes <= options.MaxInputBytes) {
                        _decodedStorageBudget.RejectAllocation();
                    }
                    _decodedStorageBudget.Consume(entry.ImageByteCount);
                    _blipStoreEntries.Add(entry);
                } else if (options.ReportUnsupportedContent) {
                    AddDiagnostic("ppt-picture-fbse-truncated", OfficeDiagnosticSeverity.Warning,
                        "An OfficeArt picture-store entry is truncated and could not be decoded.", fbse.Offset);
                }
            }
            DelayedBlipPayloadHashRangeCount =
                delayedReadCache.PayloadHashes.UniqueRangeCount;
        }

        private static int? ReadPictureStoreIndex(OfficeArtShapeStyle style) {
            OfficeArtProperty? property = style.Properties.FirstOrDefault(candidate =>
                candidate.PropertyId == 0x0104 && candidate.IsBlipId && candidate.Value > 0);
            if (property == null || property.Value > int.MaxValue) return null;
            return unchecked((int)property.Value);
        }

        private OfficeArtBlipStoreEntry? ResolvePicture(int? oneBasedIndex) {
            if (!oneBasedIndex.HasValue) return null;
            int index = oneBasedIndex.Value - 1;
            return (uint)index < (uint)_blipStoreEntries.Count ? _blipStoreEntries[index] : null;
        }

        private void AddPictureDiagnostic(int? storeIndex, OfficeArtBlipStoreEntry? picture,
            long offset) {
            if (picture == null) {
                AddDiagnostic("ppt-picture-blip-missing", OfficeDiagnosticSeverity.Warning,
                    storeIndex.HasValue
                        ? $"The picture frame references missing BLIP store entry {storeIndex.Value}."
                        : "The picture frame has no valid BLIP store reference.", offset);
            } else if (picture.IsPayloadTruncated) {
                AddDiagnostic("ppt-picture-blip-truncated", OfficeDiagnosticSeverity.Warning,
                    $"The {picture.BlipRecordTypeName ?? picture.RecordInstanceBlipTypeName} payload is truncated.",
                    offset);
            } else {
                AddDiagnostic("ppt-picture-format-unsupported", OfficeDiagnosticSeverity.Warning,
                    $"The {picture.BlipRecordTypeName ?? picture.RecordInstanceBlipTypeName} picture cannot be projected to an editable Open XML image part.",
                    offset);
            }
        }

        private static LegacyPptBounds ReadBounds(LegacyPptRecord anchor, bool childAnchorsUseEmus) {
            if (anchor.PayloadLength == 8) {
                int top = anchor.ReadInt16(0);
                int left = anchor.ReadInt16(2);
                int right = anchor.ReadInt16(4);
                int bottom = anchor.ReadInt16(6);
                return CreateBounds(left, top, right, bottom);
            }
            if (anchor.PayloadLength >= 16) {
                bool isChildAnchor = anchor.Type == OfficeArtChildAnchor;
                int left = anchor.ReadInt32(isChildAnchor ? 0 : 4);
                int top = anchor.ReadInt32(isChildAnchor ? 4 : 0);
                int right = anchor.ReadInt32(8);
                int bottom = anchor.ReadInt32(12);
                return CreateBounds(left, top, right, bottom, isChildAnchor && childAnchorsUseEmus);
            }
            throw new InvalidDataException("The OfficeArt anchor is too short.");
        }

        private static OfficeArtShapeStyle ReadShapeStyle(
            params LegacyPptRecord?[] propertyTables) {
            var properties = new List<OfficeArtProperty>();
            foreach (LegacyPptRecord? table in propertyTables) {
                if (table == null || table.PayloadLength == 0
                    || table.Instance == 0) continue;
                byte[] recordBytes = table.CopyRecordBytes();
                properties.AddRange(OfficeArtPropertyTableReader.Read(
                    recordBytes, 8, table.PayloadLength, table.Instance));
            }
            return OfficeArtShapeStyle.Decode(properties);
        }

        private static string? ResolveShapeColor(OfficeArtColorReference? reference,
            LegacyPptColorScheme? colorScheme) {
            if (!reference.HasValue) return null;
            Func<byte, OfficeColor?>? resolver = colorScheme == null
                ? null
                : colorScheme.ResolveOfficeArtColor;
            return reference.Value.TryResolve(resolver, out OfficeColor color)
                ? color.ToRgbHex()
                : null;
        }

        private static LegacyPptColorScheme? ReadColorScheme(LegacyPptRecord ownerRecord) {
            LegacyPptRecord? atom = ownerRecord.Children.LastOrDefault(record =>
                record.Type == RecordColorSchemeAtom && record.Instance == 1 && record.PayloadLength >= 32);
            if (atom == null) return null;
            var colors = new string[8];
            for (int index = 0; index < colors.Length; index++) {
                int offset = index * 4;
                colors[index] = string.Concat(
                    atom.ReadByte(offset).ToString("X2"),
                    atom.ReadByte(offset + 1).ToString("X2"),
                    atom.ReadByte(offset + 2).ToString("X2"));
            }
            return new LegacyPptColorScheme(colors);
        }

        private static LegacyPptBounds CreateBounds(int left, int top, int right, int bottom, bool emus) => emus
            ? CreateBounds(LegacyPptGroupCoordinates.FromEmus(left), LegacyPptGroupCoordinates.FromEmus(top),
                LegacyPptGroupCoordinates.FromEmus(right), LegacyPptGroupCoordinates.FromEmus(bottom))
            : CreateBounds(left, top, right, bottom);

        private static LegacyPptBounds CreateBounds(int left, int top, int right, int bottom) =>
            new LegacyPptBounds(left, top, Math.Max(0, right - left), Math.Max(0, bottom - top));

        private static LegacyPptTextData ReadText(LegacyPptRecord textbox) {
            LegacyPptRecord? textRecord = textbox.DescendantsAndSelf().FirstOrDefault(record =>
                record.Type == RecordTextChars || record.Type == RecordTextBytes);
            if (textRecord == null) return new LegacyPptTextData(string.Empty, 0);
            string text = textRecord.Type == RecordTextChars
                ? textRecord.ReadUtf16Text()
                : textRecord.ReadLowByteUnicodeText();
            string rawText = text.TrimEnd('\0');
            return new LegacyPptTextData(rawText.Replace("\r", "\n"),
                rawText.Length);
        }

        private static LegacyPptTextType? ReadTextType(LegacyPptRecord? header) {
            if (header == null || header.PayloadLength < 4) return null;
            uint value = header.ReadUInt32(0);
            return value == 0 || value == 1 || value == 2 || value == 4
                || value == 5 || value == 6 || value == 7 || value == 8
                ? (LegacyPptTextType)value
                : null;
        }

        private readonly struct LegacyPptTextData {
            internal LegacyPptTextData(string text, int rawCharacterCount) {
                Text = text;
                RawCharacterCount = rawCharacterCount;
            }

            internal string Text { get; }

            internal int RawCharacterCount { get; }
        }

        private static LegacyPptShapeKind ClassifyShape(ushort shapeType, bool hasText,
            bool isConnector = false) {
            if (hasText || shapeType == 202) return LegacyPptShapeKind.TextBox;
            if (shapeType == 75) return LegacyPptShapeKind.Picture;
            if (isConnector) return LegacyPptShapeKind.Connector;
            if (shapeType == 1) return LegacyPptShapeKind.Rectangle;
            if (shapeType == 3) return LegacyPptShapeKind.Ellipse;
            if (shapeType == 20) return LegacyPptShapeKind.Line;
            if (OfficeArtPresetShapes.IsConnector(shapeType)) return LegacyPptShapeKind.Connector;
            if (OfficeArtPresetShapes.TryGetPreset(shapeType, out _)) return LegacyPptShapeKind.AutoShape;
            return LegacyPptShapeKind.Unsupported;
        }

        private void AddCompoundFeatureDiagnostics(OfficeCompoundFile compound, LegacyPptImportOptions options) {
            if (!options.ReportUnsupportedContent) return;
            if (compound.Streams.Keys.Any(name => name.IndexOf("ObjectPool", StringComparison.OrdinalIgnoreCase) >= 0)) {
                AddDiagnostic("ppt-ole-preserve-only", OfficeDiagnosticSeverity.Warning,
                    "The compound file contains embedded OLE objects that are not projected into the editable model.", null);
            }
        }

        private static int ToBoundedOffset(uint offset, int length, string description) {
            if (offset > int.MaxValue || offset > unchecked((uint)Math.Max(0, length - 8))) {
                throw new InvalidDataException($"The {description} offset 0x{offset:X} is outside the PowerPoint Document stream.");
            }
            return unchecked((int)offset);
        }

        private void AddDiagnostic(string code, OfficeDiagnosticSeverity severity, string message, long? offset) {
            _diagnostics.Add(new PptImportDiagnostic(code, message, severity, offset));
        }
    }
}
