using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using System.Runtime.InteropServices;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void RecordReader_RejectsOversizedDeclaredPayloadWithoutAllocation() {
            byte[] record = CreateRecord(version: 0, payload: Array.Empty<byte>());
            WriteUInt32(record, 4, uint.MaxValue);

            InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
                LegacyPptRecordReader.ReadSingle(record, 0,
                    new LegacyPptImportOptions()));

            Assert.Contains("too large", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Theory]
        [InlineData("masters")]
        [InlineData("connectors")]
        [InlineData("comments")]
        [InlineData("ppt9")]
        public void ImportOptions_RejectNonPositiveAggregateLimits(
            string limit) {
            var options = new LegacyPptImportOptions();
            switch (limit) {
                case "masters": options.MaxMasterCount = 0; break;
                case "connectors": options.MaxConnectorRuleCount = 0; break;
                case "comments": options.MaxCommentCount = 0; break;
                case "ppt9": options.MaxTextStyle9EntryCount = 0; break;
            }

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                options.Validate());
        }

        [Fact]
        public void RecordReader_EnforcesNestingDepthBudget() {
            byte[] atom = CreateRecord(version: 0, payload: Array.Empty<byte>());
            byte[] nested = CreateRecord(version: 0x0F,
                payload: CreateRecord(version: 0x0F, payload: atom));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                LegacyPptRecordReader.ReadSingle(nested, 0,
                    new LegacyPptImportOptions { MaxRecordDepth = 1 }));

            Assert.Equal("MaxRecordDepth", exception.LimitName);

            Assert.Contains("nesting depth", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PackageReader_EnforcesFileWideRecordCountBudget() {
            byte[] bytes = CreatePresentationBytes();
            LegacyPptDocument source = LegacyPptDocument.Load(bytes);
            var unrestricted = new LegacyPptImportOptions();
            int maximumSingleTree = source.Package.PersistObjects.Values
                .Select(persistObject => LegacyPptRecordReader.ReadSingle(
                    persistObject.RecordBytes, 0, unrestricted)
                    .DescendantsAndSelf().Count())
                .Max();
            int combinedPersistTreeCount = source.Package.PersistObjects.Values
                .Sum(persistObject => LegacyPptRecordReader.ReadSingle(
                    persistObject.RecordBytes, 0, unrestricted)
                    .DescendantsAndSelf().Count());

            Assert.True(combinedPersistTreeCount > maximumSingleTree);

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                LegacyPptDocument.Load(bytes, new LegacyPptImportOptions {
                    MaxRecordCount = maximumSingleTree
                }));

            Assert.Contains("record count", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PackageReader_ChargesPersistIdsToRecordCountBudget() {
            const string Password = "persist-budget";
            byte[] bytes;
            byte[] encrypted;
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create()) {
                for (int index = 0; index < 32; index++) {
                    presentation.AddSlide().AddTextBox(
                        "Persist budget " + index);
                }
                bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
                encrypted = presentation.ToEncryptedBytes(Password,
                    PowerPointFileFormat.Ppt);
            }
            LegacyPptDocument source = LegacyPptDocument.Load(bytes);
            int persistIdCount = source.Package.UserEdits.Sum(edit =>
                edit.PersistObjectOffsets.Count);
            Assert.True(persistIdCount > 16);

            OfficeIMO.OfficeLimitExceededException plain = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(
                () => LegacyPptPackage.Read(bytes,
                    new LegacyPptImportOptions { MaxRecordCount = 16 }));

            Assert.Contains("record count", plain.Message,
                StringComparison.OrdinalIgnoreCase);

            OfficeIMO.OfficeLimitExceededException encryptedException = Assert.Throws<
                OfficeIMO.OfficeLimitExceededException>(() => LegacyPptDocument.Load(
                encrypted, new LegacyPptImportOptions {
                    Password = Password,
                    MaxRecordCount = 16
                }));
            Assert.Contains("record count", encryptedException.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PackageReader_EnforcesDocumentStreamSizeBudget() {
            byte[] bytes = CreatePresentationBytes();
            LegacyPptDocument source = LegacyPptDocument.Load(bytes);
            int limit = source.Package.DocumentStream.Length - 1;

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                LegacyPptDocument.Load(bytes,
                    new LegacyPptImportOptions { MaxInputBytes = limit }));

            Assert.Equal("MaxInputBytes", exception.LimitName);

            Assert.Contains("exceeds", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PresentationReader_EnforcesSlideCountBeforeProjection() {
            byte[] bytes = CreatePresentationBytes();

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                LegacyPptDocument.Load(bytes,
                    new LegacyPptImportOptions { MaxSlideCount = 1 }));

            Assert.Equal("MaxSlideCount", exception.LimitName);

            Assert.Contains("slide count", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PackageReader_EnforcesInputBudgetBeforeBufferingPathOrStream() {
            byte[] bytes = CreatePresentationBytes();
            int limit = bytes.Length - 1;
            string path = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid().ToString("N") + ".ppt");
            try {
                File.WriteAllBytes(path, bytes);
                var options = new LegacyPptImportOptions {
                    MaxInputBytes = limit
                };

                OfficeIMO.OfficeLimitExceededException pathException = Assert.Throws<
                    OfficeIMO.OfficeLimitExceededException>(() => LegacyPptDocument.Load(
                    path, options));
                using var stream = new ReadGuardStream(bytes.Length);
                OfficeIMO.OfficeLimitExceededException streamException = Assert.Throws<
                    OfficeIMO.OfficeLimitExceededException>(() => LegacyPptDocument.Load(
                    stream, options));

                Assert.Contains("exceeds", pathException.Message,
                    StringComparison.OrdinalIgnoreCase);
                Assert.Contains("exceeds", streamException.Message,
                    StringComparison.OrdinalIgnoreCase);
                Assert.Equal(0, stream.ReadCount);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public async Task PresentationFacade_EnforcesBinaryInputBudget() {
            byte[] bytes = CreatePresentationBytes();
            var loadOptions = new PowerPointLoadOptions {
                LegacyPptImportOptions = new LegacyPptImportOptions {
                    MaxInputBytes = bytes.Length - 1
                }
            };

            using var loadStream = new MemoryStream(bytes, writable: false);
            using var encryptedStream = new MemoryStream(bytes,
                writable: false);
            using var loadAsyncStream = new MemoryStream(bytes,
                writable: false);
            using var encryptedAsyncStream = new MemoryStream(bytes,
                writable: false);

            Assert.Equal("MaxLegacyInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                PowerPointDocument.Load(loadStream, loadOptions)).LimitName);
            Assert.Equal("MaxLegacyInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                PowerPointDocument.LoadEncrypted(encryptedStream,
                    "password", loadOptions)).LimitName);
            Assert.Equal("MaxLegacyInputBytes", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
                PowerPointDocument.LoadAsync(loadAsyncStream,
                    loadOptions))).LimitName);
            Assert.Equal("MaxLegacyInputBytes", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
                PowerPointDocument.LoadEncryptedAsync(
                    encryptedAsyncStream, "password", loadOptions))).LimitName);

            var paddedBytes = new byte[256 * 1024];
            Buffer.BlockCopy(bytes, 0, paddedBytes, 0, bytes.Length);
            using var nonSeekable = new CountingNonSeekableReadStream(
                paddedBytes);
            Assert.Equal("MaxLegacyInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                PowerPointDocument.Load(nonSeekable, loadOptions)).LimitName);
            Assert.Equal(paddedBytes.Length, nonSeekable.BytesRead);
        }

        [Theory]
        [InlineData(".ppt")]
        [InlineData(".pot")]
        [InlineData(".pps")]
        public async Task PresentationFacade_EnforcesLegacyExtensionLimitOnMalformedInput(
            string extension) {
            string path = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid().ToString("N") + extension);
            try {
                File.WriteAllBytes(path, new byte[65]);
                var options = new PowerPointLoadOptions {
                    LegacyPptImportOptions = new LegacyPptImportOptions {
                        MaxInputBytes = 64
                    }
                };

                OfficeLimitExceededException syncException = Assert.Throws<
                    OfficeLimitExceededException>(() => PowerPointDocument.Load(
                    path, options));
                OfficeLimitExceededException asyncException = await Assert
                    .ThrowsAsync<OfficeLimitExceededException>(() =>
                        PowerPointDocument.LoadAsync(path, options));

                Assert.Equal("MaxLegacyInputBytes", syncException.LimitName);
                Assert.Equal("MaxLegacyInputBytes", asyncException.LimitName);

                Assert.Contains("maximum size", syncException.Message,
                    StringComparison.OrdinalIgnoreCase);
                Assert.Contains("maximum size", asyncException.Message,
                    StringComparison.OrdinalIgnoreCase);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void PresentationFacade_EnforcesCompoundTemporaryStorageBudget() {
            byte[] binary = CreatePresentationBytes();
            var padded = new byte[256 * 1024];
            Buffer.BlockCopy(binary, 0, padded, 0, binary.Length);
            var options = new PowerPointLoadOptions {
                PackageSecurity = new OfficePackageSecurityOptions {
                    MaxPackageBytes = 4096
                }
            };
            using var input = new CountingNonSeekableReadStream(padded);

            OfficeLimitExceededException exception = Assert.Throws<
                OfficeLimitExceededException>(() =>
                PowerPointDocument.Load(
                    input, options));

            Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                exception.LimitName);
            Assert.Contains("4096", exception.Message,
                StringComparison.Ordinal);
            Assert.Equal(4097, input.BytesRead);
        }

        [Fact]
        public void PresentationFacade_RejectsOversizedSeekableCompoundBeforeDetection() {
            byte[] binary = CreatePresentationBytes();
            var options = new PowerPointLoadOptions {
                PackageSecurity = new OfficePackageSecurityOptions {
                    MaxPackageBytes = binary.Length - 1L
                }
            };
            using var input = new CountingSeekableReadStream(binary);

            OfficeLimitExceededException exception = Assert.Throws<
                OfficeLimitExceededException>(() =>
                PowerPointDocument.Load(
                    input, options));

            Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                exception.LimitName);
            Assert.Contains((binary.Length - 1L).ToString(),
                exception.Message, StringComparison.Ordinal);
            Assert.Equal(0, input.BytesRead);
        }

#if NET8_0_OR_GREATER
        [Fact]
        public void PresentationFacade_TemporaryStorageIsOwnerOnlyOnUnix() {
            if (OperatingSystem.IsWindows()) return;
            using FileStream temporary = PowerPointDocumentInput
                .CreateTemporaryInputStream(useAsync: false);
            const UnixFileMode accessBits = UnixFileMode.UserRead
                | UnixFileMode.UserWrite
                | UnixFileMode.UserExecute
                | UnixFileMode.GroupRead
                | UnixFileMode.GroupWrite
                | UnixFileMode.GroupExecute
                | UnixFileMode.OtherRead
                | UnixFileMode.OtherWrite
                | UnixFileMode.OtherExecute;

            Assert.False(File.Exists(temporary.Name));
            string descriptorPath = "/dev/fd/"
                + temporary.SafeFileHandle.DangerousGetHandle()
                    .ToInt64();
            Assert.Equal(UnixFileMode.UserRead | UnixFileMode.UserWrite,
                File.GetUnixFileMode(descriptorPath) & accessBits);
            int descriptor = temporary.SafeFileHandle.DangerousGetHandle().ToInt32();
            Assert.NotEqual(0, GetFileDescriptorFlags(descriptor) & 1);
            temporary.WriteByte(0x5A);
            temporary.Position = 0;
            Assert.Equal(0x5A, temporary.ReadByte());
        }

        [DllImport("libc", EntryPoint = "fcntl", SetLastError = true)]
        private static extern int GetFileDescriptorFlags(int descriptor, int command = 1);
#endif

        [Fact]
        public async Task PresentationFacade_EnforcesExplicitPackageInputBudgetForOpenXml() {
            byte[] packageBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide().AddTextBox("Package input budget");
                packageBytes = source.ToBytes();
            }
            long maxBytes = packageBytes.Length - 1L;
            var options = new PowerPointLoadOptions {
                PackageSecurity = new OfficePackageSecurityOptions {
                    MaxPackageBytes = maxBytes
                }
            };

            using var syncInput = new MemoryStream(packageBytes,
                writable: false);
            OfficeLimitExceededException syncException = Assert.Throws<
                OfficeLimitExceededException>(() =>
                PowerPointDocument.Load(syncInput, options));
            Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                syncException.LimitName);

            using var asyncInput = new MemoryStream(packageBytes,
                writable: false);
            OfficeLimitExceededException asyncException = await Assert
                .ThrowsAsync<OfficeLimitExceededException>(() =>
                PowerPointDocument.LoadAsync(asyncInput, options));
            Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                asyncException.LimitName);

            using var nonSeekable = new CountingNonSeekableReadStream(
                packageBytes);
            OfficeLimitExceededException nonSeekableException = Assert
                .Throws<OfficeLimitExceededException>(() =>
                PowerPointDocument.Load(nonSeekable, options));
            Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                nonSeekableException.LimitName);
            Assert.Equal(maxBytes + 1, nonSeekable.BytesRead);

            string path = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");
            try {
                File.WriteAllBytes(path, packageBytes);
                OfficeLimitExceededException pathException = Assert.Throws<
                    OfficeLimitExceededException>(() =>
                    PowerPointDocument.Load(path, options));
                Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                    pathException.LimitName);
                OfficeLimitExceededException asyncPathException = await
                    Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
                        PowerPointDocument.LoadAsync(path, options));
                Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                    asyncPathException.LimitName);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public async Task EncryptedPresentationFacade_EnforcesTypedPackageInputBudget() {
            const string password = "typed-package-limit";
            byte[] encrypted;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide().AddTextBox("Encrypted package budget");
                encrypted = source.ToEncryptedBytes(password);
            }
            var options = new PowerPointLoadOptions {
                PackageSecurity = new OfficePackageSecurityOptions {
                    MaxPackageBytes = encrypted.Length - 1L
                }
            };

            using (var syncInput = new MemoryStream(encrypted,
                       writable: false)) {
                OfficeLimitExceededException exception = Assert.Throws<
                    OfficeLimitExceededException>(() =>
                    PowerPointDocument.LoadEncrypted(syncInput,
                        password, options));
                Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                    exception.LimitName);
            }
            using (var asyncInput = new MemoryStream(encrypted,
                       writable: false)) {
                OfficeLimitExceededException exception = await Assert
                    .ThrowsAsync<OfficeLimitExceededException>(() =>
                        PowerPointDocument.LoadEncryptedAsync(asyncInput,
                            password, options));
                Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                    exception.LimitName);
            }
            using (var nonSeekable = new CountingNonSeekableReadStream(
                       encrypted)) {
                OfficeLimitExceededException exception = Assert.Throws<
                    OfficeLimitExceededException>(() =>
                    PowerPointDocument.LoadEncrypted(nonSeekable,
                        password, options));
                Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                    exception.LimitName);
                Assert.Equal(encrypted.Length, nonSeekable.BytesRead);
            }

            string path = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");
            try {
                File.WriteAllBytes(path, encrypted);
                OfficeLimitExceededException pathException = Assert.Throws<
                    OfficeLimitExceededException>(() =>
                    PowerPointDocument.LoadEncrypted(path, password,
                        options));
                Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                    pathException.LimitName);
                OfficeLimitExceededException asyncPathException = await
                    Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
                        PowerPointDocument.LoadEncryptedAsync(path,
                            password, options));
                Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPackageBytes),
                    asyncPathException.LimitName);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public async Task PresentationFacade_DoesNotApplyBinaryBudgetToOpenXml() {
            const string password = "openxml-budget";
            byte[] packageBytes;
            byte[] encryptedBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide().AddTextBox("Open XML remains unbounded");
                packageBytes = source.ToBytes();
                encryptedBytes = source.ToEncryptedBytes(password);
            }
            var packageOptions = new PowerPointLoadOptions {
                LegacyPptImportOptions = new LegacyPptImportOptions {
                    MaxInputBytes = packageBytes.Length - 1
                }
            };
            var encryptedOptions = new PowerPointLoadOptions {
                LegacyPptImportOptions = new LegacyPptImportOptions {
                    MaxInputBytes = encryptedBytes.Length - 1
                }
            };

            using var packageInput = new MemoryStream(packageBytes,
                writable: false);
            using PowerPointDocument package =
                PowerPointDocument.Load(packageInput, packageOptions);
            Assert.Single(package.Slides);

            using var packageAsyncInput = new MemoryStream(packageBytes,
                writable: false);
            using PowerPointDocument packageAsync =
                await PowerPointDocument.LoadAsync(packageAsyncInput,
                    packageOptions);
            Assert.Single(packageAsync.Slides);

            using var encryptedInput = new MemoryStream(encryptedBytes,
                writable: false);
            using PowerPointDocument encrypted =
                PowerPointDocument.LoadEncrypted(encryptedInput,
                    password, encryptedOptions);
            Assert.Single(encrypted.Slides);

            using var encryptedNonSeekable =
                new CountingNonSeekableReadStream(encryptedBytes);
            using PowerPointDocument encryptedFromNonSeekable =
                PowerPointDocument.LoadEncrypted(encryptedNonSeekable,
                    password, encryptedOptions);
            Assert.Single(encryptedFromNonSeekable.Slides);

            using var encryptedAsyncInput = new MemoryStream(encryptedBytes,
                writable: false);
            using PowerPointDocument encryptedAsync =
                await PowerPointDocument.LoadEncryptedAsync(
                    encryptedAsyncInput, password, encryptedOptions);
            Assert.Single(encryptedAsync.Slides);
        }

        [Fact]
        public async Task PresentationFacade_ClassifiesCompleteLargeEncryptedOpenXmlFromNonSeekableStream() {
            const string password = "large-openxml-budget";
            var randomBytes = new byte[128 * 1024];
            new Random(42).NextBytes(randomBytes);
            string largeText = Convert.ToBase64String(randomBytes);
            byte[] encryptedBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide().AddTextBox(largeText);
                encryptedBytes = source.ToEncryptedBytes(password);
            }

            Assert.True(encryptedBytes.Length > 81920);
            var options = new PowerPointLoadOptions {
                LegacyPptImportOptions = new LegacyPptImportOptions {
                    MaxInputBytes = 4096
                }
            };

            using var syncInput = new CountingNonSeekableReadStream(
                encryptedBytes);
            using PowerPointDocument sync =
                PowerPointDocument.LoadEncrypted(syncInput, password,
                    options);
            Assert.Equal(largeText.Length,
                Assert.Single(sync.Slides[0].TextBoxes).Text.Length);
            Assert.Equal(encryptedBytes.Length, syncInput.BytesRead);

            using var asyncInput = new CountingNonSeekableReadStream(
                encryptedBytes);
            using PowerPointDocument asyncPresentation =
                await PowerPointDocument.LoadEncryptedAsync(asyncInput,
                    password, options);
            Assert.Equal(largeText.Length,
                Assert.Single(asyncPresentation.Slides[0].TextBoxes)
                    .Text.Length);
            Assert.Equal(encryptedBytes.Length, asyncInput.BytesRead);
        }

        [Fact]
        public void PackageReader_EnforcesImportWideDecodedStorageBudget() {
            const string Password = "storage-budget";
            byte[] firstStorage = CreateOleTestStorage("First storage");
            byte[] secondStorage = CreateOleTestStorage("Second storage");
            byte[] bytes;
            byte[] encryptedBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide();
                using var first = new MemoryStream(firstStorage,
                    writable: false);
                using var second = new MemoryStream(secondStorage,
                    writable: false);
                slide.AddEmbeddedObject(first, "Package");
                slide.AddEmbeddedObject(second, "Package");
                bytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
                encryptedBytes = created.ToEncryptedBytes(Password,
                    PowerPointFileFormat.Ppt);
            }

            LegacyPptDocument unrestricted =
                LegacyPptDocument.Load(bytes);
            Assert.Equal(2, unrestricted.OleObjects.Count);
            long decodedBytes = unrestricted.OleObjects.Sum(item =>
                (long)item.Length);

            OfficeLimitExceededException exception = Assert.Throws<
                OfficeLimitExceededException>(() => LegacyPptDocument.Load(bytes,
                new LegacyPptImportOptions {
                    MaxDecodedStorageBytes = decodedBytes - 1
                }));

            Assert.Equal("MaxDecodedStorageBytes", exception.LimitName);
            Assert.Contains("aggregate decoded embedded-storage",
                exception.Message, StringComparison.OrdinalIgnoreCase);

            var loadOptions = new PowerPointLoadOptions {
                LegacyPptImportOptions = new LegacyPptImportOptions {
                    MaxDecodedStorageBytes = decodedBytes - 1
                }
            };
            using var input = new MemoryStream(bytes, writable: false);
            Assert.Equal("MaxDecodedStorageBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                PowerPointDocument.Load(input, loadOptions)).LimitName);

            using var encryptedInput = new MemoryStream(encryptedBytes,
                writable: false);
            Assert.Equal("MaxDecodedStorageBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                PowerPointDocument.LoadEncrypted(encryptedInput,
                    Password, loadOptions)).LimitName);
        }


        [Fact]
        public void PackageReader_ChargesDecodedPicturesToSharedBudget() {
            byte[] firstImage = OfficePngWriter.Encode(new OfficeRasterImage(
                4, 4, OfficeColor.FromRgb(10, 20, 30)));
            byte[] secondImage = OfficePngWriter.Encode(new OfficeRasterImage(
                4, 4, OfficeColor.FromRgb(40, 50, 60)));
            byte[] bytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide();
                using (var first = new MemoryStream(firstImage,
                           writable: false)) {
                    slide.AddImage(first);
                }
                using (var second = new MemoryStream(secondImage,
                           writable: false)) {
                    slide.AddImage(second,
                        left: global::OfficeIMO.OfficeLength.Emus(1000000));
                }
                bytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument unrestricted =
                LegacyPptDocument.Load(bytes);
            Assert.Equal(2, unrestricted.BlipStoreEntries.Count);
            long decodedBytes = unrestricted.BlipStoreEntries.Sum(entry =>
                (long)entry.ImageByteCount);

            OfficeLimitExceededException exception = Assert.Throws<
                OfficeLimitExceededException>(() => LegacyPptDocument.Load(bytes,
                new LegacyPptImportOptions {
                    MaxDecodedStorageBytes = decodedBytes - 1
                }));

            Assert.Equal("MaxDecodedStorageBytes", exception.LimitName);
            Assert.Contains("aggregate decoded embedded-storage",
                exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PackageReader_HashesAliasedDelayedPictureRangeOnce() {
            byte[] firstImage = OfficePngWriter.Encode(
                new OfficeRasterImage(4, 4,
                    OfficeColor.FromRgb(10, 20, 30)));
            byte[] secondImage = OfficePngWriter.Encode(
                new OfficeRasterImage(4, 4,
                    OfficeColor.FromRgb(40, 50, 60)));
            byte[] bytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide();
                using (var first = new MemoryStream(firstImage,
                           writable: false)) {
                    slide.AddImage(first);
                }
                using (var second = new MemoryStream(secondImage,
                           writable: false)) {
                    slide.AddImage(second,
                        left: global::OfficeIMO.OfficeLength.Emus(1000000));
                }
                bytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument source =
                LegacyPptDocument.Load(bytes);
            byte[] document = (byte[])source.Package.DocumentStream.Clone();
            LegacyPptRecord root = LegacyPptRecordReader.ReadSingle(
                document, checked((int)source.Package.PersistObjectOffsets[
                    source.Package.DocumentPersistId]),
                new LegacyPptImportOptions());
            LegacyPptRecord[] entries = root.DescendantsAndSelf()
                .Where(record => record.Type == 0xF007).ToArray();
            Assert.Equal(2, entries.Length);
            WriteUInt32(document, entries[1].PayloadOffset + 20,
                entries[0].ReadUInt32(20));
            WriteUInt32(document, entries[1].PayloadOffset + 28,
                entries[0].ReadUInt32(28));
            byte[] aliasedBytes = source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]> {
                    ["PowerPoint Document"] = document
                });

            LegacyPptDocument aliased =
                LegacyPptDocument.Load(aliasedBytes);

            Assert.Equal(2, aliased.BlipStoreEntries.Count);
            Assert.Equal(aliased.BlipStoreEntries[0].BlipPayloadSha256,
                aliased.BlipStoreEntries[1].BlipPayloadSha256);
            Assert.Equal(1,
                aliased.DelayedBlipPayloadHashRangeCount);
        }

        [Fact]
        public void OleStorageDecoder_ReservesCompressedExpansionBeforeDecode() {
            byte[] decoded = CreateOleTestStorage("Compressed expansion");
            byte[] compressed = CompressVbaZlib(decoded);
            var payload = new byte[checked(4 + compressed.Length)];
            WriteVbaUInt32(payload, 0, checked((uint)decoded.Length));
            Buffer.BlockCopy(compressed, 0, payload, 4,
                compressed.Length);
            byte[] record = BuildVbaRecord(version: 0, instance: 1,
                type: 0x1011, payload);
            var persistObject = new LegacyPptPersistObject(1, 0, 0x1011,
                record);
            var options = new LegacyPptImportOptions {
                MaxDecodedStorageBytes = decoded.Length - 1
            };
            var recordBudget = new LegacyPptRecordTraversalBudget(
                options.MaxRecordCount);
            var decodedBudget = new LegacyPptDecodedStorageBudget(
                options.MaxDecodedStorageBytes);

            Assert.False(LegacyPptOleStorageCodec.TryDecode(persistObject,
                options, recordBudget, decodedBudget,
                out byte[] decodedStorage, out bool wasCompressed,
                out string? reason));

            Assert.Empty(decodedStorage);
            Assert.True(wasCompressed);
            Assert.Equal(0, decodedBudget.DecodedBytes);
            Assert.Contains("aggregate decoded embedded-storage", reason,
                StringComparison.OrdinalIgnoreCase);
            Assert.Equal("MaxDecodedStorageBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                decodedBudget.ThrowIfExceeded()).LimitName);
        }

        [Fact]
        public void EncryptedSummaryStorage_ReservesSharedBudgetBeforeDecode() {
            byte[] storage = CreateOleTestStorage(
                "Encrypted summary storage");
            var replacements = new Dictionary<string, byte[]>(
                StringComparer.OrdinalIgnoreCase);
            var options = new LegacyPptImportOptions {
                MaxDecodedStorageBytes = 1
            };
            var budget = new LegacyPptDecodedStorageBudget(
                options.MaxDecodedStorageBytes);

            OfficeLimitExceededException exception = Assert.Throws<
                OfficeLimitExceededException>(() => LegacyPptEncryptedSummary
                    .AddStorageReplacements(replacements, "Nested", storage,
                        options, budget));

            Assert.Contains("aggregate decoded embedded-storage",
                exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Empty(replacements);
            Assert.Equal(0, budget.DecodedBytes);
            Assert.Equal("MaxDecodedStorageBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                budget.ThrowIfExceeded()).LimitName);
        }

        [Fact]
        public void PackageReader_BoundsAliasedTopLevelCompoundStreams() {
            byte[] expanded = CreatePresentationBytes();
            int documentEntry = FindCompoundDirectoryEntry(expanded,
                "PowerPoint Document");
            uint documentStart = ReadCompoundUInt32(expanded,
                documentEntry + 116);
            ulong documentSize = ReadCompoundUInt64(expanded,
                documentEntry + 120);
            Assert.True(documentSize > 4096);
            foreach (string alias in new[] {
                         "Current User", "\u0005SummaryInformation",
                         "\u0005DocumentSummaryInformation"
                     }) {
                int aliasEntry = FindCompoundDirectoryEntry(expanded,
                    alias);
                WriteUInt32(expanded, aliasEntry + 116, documentStart);
                WriteCompoundUInt64(expanded, aliasEntry + 120,
                    documentSize);
            }
            Assert.True(documentSize * 4UL
                > unchecked((ulong)expanded.Length));

            var importOptions = new LegacyPptImportOptions {
                MaxInputBytes = expanded.Length
            };
            OfficeLimitExceededException exception = Assert.Throws<
                OfficeLimitExceededException>(() => LegacyPptDocument.Load(
                    expanded, importOptions));

            Assert.Equal("powerpoint", exception.Owner);
            Assert.Equal("MaxTotalStreamBytes", exception.LimitName);
            Assert.Equal((long)expanded.Length, exception.Limit);
            using var encryptedRoute = new MemoryStream(expanded,
                writable: false);
            OfficeLimitExceededException routeException = Assert.Throws<
                OfficeLimitExceededException>(() =>
                PowerPointDocument.LoadEncrypted(encryptedRoute,
                    "password", new PowerPointLoadOptions {
                        LegacyPptImportOptions = importOptions
                    }));
            Assert.Equal(exception.Owner, routeException.Owner);
            Assert.Equal(exception.LimitName, routeException.LimitName);
            Assert.Equal(exception.Limit, routeException.Limit);
        }

#if POWERPOINT_PERFORMANCE_EVIDENCE
        [Trait("Category", "Performance")]
#endif
        [Fact]
        public void CompoundWriterLayoutScalesAcrossManySiblingStorages() {
            const int storageCount = 10_000;
            OfficeCompoundStream[] streams = Enumerable.Range(0, storageCount)
                .Select(index => new OfficeCompoundStream(
                    "Storage" + index.ToString("D5") + "/Item",
                    Array.Empty<byte>()))
                .ToArray();

#if POWERPOINT_PERFORMANCE_EVIDENCE
            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
#endif
            OfficeCompoundWriterLayout layout = OfficeCompoundWriterLayout.Create(streams);
#if POWERPOINT_PERFORMANCE_EVIDENCE
            stopwatch.Stop();
#endif
            Assert.Equal(storageCount, layout.Streams.Count);
#if POWERPOINT_PERFORMANCE_EVIDENCE
            Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(5), stopwatch.Elapsed.ToString());
#endif
        }

        [Fact]
        public void PackageReader_RejectsCyclicUserEditChain() {
            byte[] bytes = CreatePresentationBytes();
            LegacyPptDocument source = LegacyPptDocument.Load(bytes);
            byte[] document = (byte[])source.Package.DocumentStream.Clone();
            int previousEditOffset = checked((int)source.Package.CurrentEditOffset + 16);
            WriteUInt32(document, previousEditOffset,
                source.Package.CurrentEditOffset);
            byte[] cyclic = source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase) {
                    ["PowerPoint Document"] = document
                });

            InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
                LegacyPptDocument.Load(cyclic));

            Assert.Contains("cycle", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PackageReader_SharesPersistRecordsAliasedByOffset() {
            byte[] bytes = CreatePresentationBytes();
            LegacyPptDocument source = LegacyPptDocument.Load(bytes);
            byte[] document = (byte[])source.Package.DocumentStream.Clone();
            uint directoryOffset = source.Package.UserEdits[0]
                .PersistDirectoryOffset;
            LegacyPptRecord directory = LegacyPptRecordReader.ReadSingle(
                document, checked((int)directoryOffset),
                new LegacyPptImportOptions());
            var entries = new List<(uint PersistId, int ValueOffset,
                uint StreamOffset)>();
            int position = 0;
            while (position < directory.PayloadLength) {
                uint packed = directory.ReadUInt32(position);
                position += 4;
                uint firstId = packed & 0x000FFFFF;
                int count = unchecked((int)(packed >> 20));
                for (int index = 0; index < count; index++) {
                    entries.Add((checked(firstId + unchecked((uint)index)),
                        checked(directory.PayloadOffset + position),
                        directory.ReadUInt32(position)));
                    position += 4;
                }
            }
            (uint PersistId, int ValueOffset, uint StreamOffset) first =
                entries[0];
            (uint PersistId, int ValueOffset, uint StreamOffset) second =
                entries.First(entry => entry.StreamOffset !=
                    first.StreamOffset);
            WriteUInt32(document, second.ValueOffset, first.StreamOffset);
            byte[] aliased = source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]>(
                    StringComparer.OrdinalIgnoreCase) {
                    ["PowerPoint Document"] = document
                });

            LegacyPptPackage package = LegacyPptPackage.Read(aliased,
                new LegacyPptImportOptions());

            Assert.Same(package.PersistObjects[first.PersistId].RecordBytes,
                package.PersistObjects[second.PersistId].RecordBytes);
        }

        [Fact]
        public void PackageReader_RejectsOverlappingPersistRecordRanges() {
            byte[] bytes = CreatePresentationBytes();
            LegacyPptDocument source = LegacyPptDocument.Load(bytes);
            byte[] document = (byte[])source.Package.DocumentStream.Clone();
            LegacyPptRecord directory = LegacyPptRecordReader.ReadSingle(
                document, checked((int)source.Package.UserEdits[0]
                    .PersistDirectoryOffset), new LegacyPptImportOptions());
            var entries = new List<(uint PersistId, int ValueOffset,
                uint StreamOffset)>();
            int position = 0;
            while (position < directory.PayloadLength) {
                uint packed = directory.ReadUInt32(position);
                position += 4;
                uint firstId = packed & 0x000FFFFF;
                int count = unchecked((int)(packed >> 20));
                for (int index = 0; index < count; index++) {
                    entries.Add((checked(firstId + unchecked((uint)index)),
                        checked(directory.PayloadOffset + position),
                        directory.ReadUInt32(position)));
                    position += 4;
                }
            }
            (uint PersistId, int ValueOffset, uint StreamOffset) owner =
                entries.First(entry => entry.StreamOffset <= int.MaxValue
                    && ReadCompoundUInt32(document,
                        checked((int)entry.StreamOffset + 4)) >= 8);
            (uint PersistId, int ValueOffset, uint StreamOffset) alias =
                entries.First(entry => entry.PersistId != owner.PersistId);
            uint overlappingOffset = checked(owner.StreamOffset + 8U);
            int overlappingHeader = checked((int)overlappingOffset);
            WriteUInt16(document, overlappingHeader, 0);
            WriteUInt16(document, overlappingHeader + 2, 0x1000);
            WriteUInt32(document, overlappingHeader + 4, 0);
            WriteUInt32(document, alias.ValueOffset, overlappingOffset);
            byte[] overlapping = source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]>(
                    StringComparer.OrdinalIgnoreCase) {
                    ["PowerPoint Document"] = document
                });

            InvalidDataException exception = Assert.Throws<
                InvalidDataException>(() => LegacyPptPackage.Read(
                overlapping, new LegacyPptImportOptions()));

            Assert.Contains("overlap", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] CreatePresentationBytes() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Safety fixture");
            presentation.AddSlide().AddTextBox("Second safety slide");
            return presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }

        private static byte[] CreateRecord(byte version, byte[] payload) {
            byte[] record = new byte[checked(8 + payload.Length)];
            WriteUInt16(record, 0, version);
            WriteUInt16(record, 2, 0x1000);
            WriteUInt32(record, 4, checked((uint)payload.Length));
            Buffer.BlockCopy(payload, 0, record, 8, payload.Length);
            return record;
        }

        private static void WriteUInt16(byte[] target, int offset, ushort value) {
            target[offset] = unchecked((byte)value);
            target[offset + 1] = unchecked((byte)(value >> 8));
        }

        private static void WriteUInt32(byte[] target, int offset, uint value) {
            target[offset] = unchecked((byte)value);
            target[offset + 1] = unchecked((byte)(value >> 8));
            target[offset + 2] = unchecked((byte)(value >> 16));
            target[offset + 3] = unchecked((byte)(value >> 24));
        }

        private static int FindCompoundDirectoryEntry(byte[] bytes,
            string name) {
            byte[] encoded = Encoding.Unicode.GetBytes(name + '\0');
            for (int offset = 512; offset <= bytes.Length - encoded.Length;
                 offset += 128) {
                if (bytes.AsSpan(offset, encoded.Length)
                    .SequenceEqual(encoded)) return offset;
            }
            throw new InvalidDataException(
                $"The compound directory entry '{name}' was not found.");
        }

        private static uint ReadCompoundUInt32(byte[] bytes, int offset) =>
            unchecked((uint)(bytes[offset]
                | bytes[offset + 1] << 8
                | bytes[offset + 2] << 16
                | bytes[offset + 3] << 24));

        private static ulong ReadCompoundUInt64(byte[] bytes, int offset) =>
            ReadCompoundUInt32(bytes, offset)
            | unchecked((ulong)ReadCompoundUInt32(bytes, offset + 4) << 32);

        private static void WriteCompoundUInt64(byte[] bytes, int offset,
            ulong value) {
            WriteUInt32(bytes, offset, unchecked((uint)value));
            WriteUInt32(bytes, offset + 4,
                unchecked((uint)(value >> 32)));
        }

        private sealed class ReadGuardStream : Stream {
            private long _position;

            public ReadGuardStream(long length) {
                Length = length;
            }

            public int ReadCount { get; private set; }
            public override bool CanRead => true;
            public override bool CanSeek => true;
            public override bool CanWrite => false;
            public override long Length { get; }
            public override long Position {
                get => _position;
                set => _position = value;
            }

            public override int Read(byte[] buffer, int offset, int count) {
                ReadCount++;
                throw new InvalidOperationException(
                    "The length guard should reject the stream before reading.");
            }

            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) {
                _position = origin switch {
                    SeekOrigin.Begin => offset,
                    SeekOrigin.Current => checked(_position + offset),
                    SeekOrigin.End => checked(Length + offset),
                    _ => throw new ArgumentOutOfRangeException(nameof(origin))
                };
                return _position;
            }
            public override void SetLength(long value) =>
                throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset,
                int count) => throw new NotSupportedException();
        }

        private sealed class CountingNonSeekableReadStream : Stream {
            private readonly MemoryStream _inner;

            public CountingNonSeekableReadStream(byte[] bytes) {
                _inner = new MemoryStream(bytes, writable: false);
            }

            public int BytesRead { get; private set; }
            public override bool CanRead => true;
            public override bool CanSeek => false;
            public override bool CanWrite => false;
            public override long Length => throw new NotSupportedException();
            public override long Position {
                get => throw new NotSupportedException();
                set => throw new NotSupportedException();
            }

            public override int Read(byte[] buffer, int offset, int count) {
                int read = _inner.Read(buffer, offset, count);
                BytesRead += read;
                return read;
            }

            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) =>
                throw new NotSupportedException();
            public override void SetLength(long value) =>
                throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset,
                int count) => throw new NotSupportedException();

            protected override void Dispose(bool disposing) {
                if (disposing) _inner.Dispose();
                base.Dispose(disposing);
            }
        }

        private sealed class CountingSeekableReadStream : MemoryStream {
            internal CountingSeekableReadStream(byte[] bytes)
                : base(bytes, writable: false) { }

            internal int BytesRead { get; private set; }

            public override int Read(byte[] buffer, int offset,
                int count) {
                int read = base.Read(buffer, offset, count);
                BytesRead += read;
                return read;
            }
        }
    }
}
