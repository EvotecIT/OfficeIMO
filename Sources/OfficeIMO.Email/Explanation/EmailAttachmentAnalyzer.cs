using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Compares attachment names, declared types and content, and finds executable and macro-capable files.</summary>
internal static class EmailAttachmentAnalyzer {
    private const EmailExplanationArea Area = EmailExplanationArea.Attachments;
    private const int PrefixBytes = 8192;
    private const int MaxMetadataPartBytes = 4 * 1024 * 1024;
    private const string NotSearched = "Some attachments have a format that was not searched for macros or embedded files.";
    private const string NotOpened = "Some attachments are archives or packages, and the files inside them were not examined.";

    private enum Kind {
        Unknown, Executable, Shortcut, Script, Pdf, Zip, Compound, Rtf, Html, Gzip, Rar, SevenZip, Cabinet,
        Png, Jpeg, Gif, Bmp, Tiff, WebP
    }

    private static readonly HashSet<string> ExecutableExtensions = Set(
        "exe dll scr com pif cpl msi msp mst msix appx bat cmd ps1 psm1 psd1 vbs vbe js jse mjs wsf wsh wsc sct hta lnk scf inf reg jar jnlp " +
        "msc chm gadget application appref-ms settingcontent-ms xll ocx sys sh bash command app apk deb rpm pkg elf run py pyw url website");
    private static readonly HashSet<string> MacroExtensions = Set(
        "doc dot docm dotm xls xlt xla xlsm xltm xlsb xlam ppt pot pps ppa pptm potm ppsm ppam sldm vsd vsdm vssm vstm pub mdb mde accdb accde accda");
    private static readonly HashSet<string> OpenXmlExtensions = Set(
        "docx docm dotx dotm xlsx xlsm xltx xltm xlsb xlam pptx pptm potx potm ppsx ppsm ppam sldx sldm vsdx vsdm vssx vssm vstx vstm");
    private static readonly HashSet<string> DocumentExtensions = Set(
        "pdf doc docx docm xls xlsx xlsm ppt pptx pptm rtf odt ods odp txt csv htm html xml jpg jpeg png gif bmp tif tiff webp zip rar 7z eml msg mp3 mp4 avi mov wav");
    // These endings wrap the file named before them, as in report.pdf.gz or invoice.pdf.p7m.
    private static readonly HashSet<string> WrapperExtensions = Set("gz bz2 xz zst z br p7m p7s p7c sig asc gpg pgp zip 7z rar bak old tmp");
    private static readonly HashSet<string> ExecutableTypes = Set(
        "application/x-msdownload application/x-dosexec application/x-msdos-program application/vnd.microsoft.portable-executable " +
        "application/x-ms-installer application/x-msi application/hta application/x-sh application/x-bat application/java-archive " +
        "application/x-java-archive application/x-ms-shortcut");

    // Text has no signature. Only content recognized as something else contradicts it.
    private static readonly Kind[] TextKinds = { Kind.Unknown, Kind.Script, Kind.Html, Kind.Rtf };

    private static readonly Dictionary<string, Kind[]> ExpectedByExtension = CreateExpectedByExtension();
    private static readonly Dictionary<string, Kind[]> ExpectedByType = CreateExpectedByType();

    internal static async Task<IReadOnlyList<EmailAttachmentSummary>> AnalyzeAsync(EmailDocument document, EmailExplanationOptions options,
        EmailFindingCollector findings, CancellationToken cancellationToken) {
        var summaries = new List<EmailAttachmentSummary>();
        for (int index = 0; index < document.Attachments.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (index >= options.MaxAttachments) {
                findings.Gap(Area, "The message has more attachments than the configured limit.");
                break;
            }
            summaries.Add(await AnalyzeAsync(document.Attachments[index], index, options, findings, cancellationToken).ConfigureAwait(false));
        }
        return summaries;
    }

    private static async Task<EmailAttachmentSummary> AnalyzeAsync(EmailAttachment attachment, int index, EmailExplanationOptions options,
        EmailFindingCollector findings, CancellationToken cancellationToken) {
        string location = "attachments[" + index.ToString(CultureInfo.InvariantCulture) + "]";
        var summary = new EmailAttachmentSummary(index) {
            FileName = attachment.FileName,
            DeclaredContentType = attachment.ContentType,
            Length = attachment.Content?.LongLength ?? attachment.ContentSource?.Length ?? (attachment.Length > 0 ? attachment.Length : null)
        };
        string[] extensions = GetExtensions(attachment.FileName);
        string extension = extensions.Length == 0 ? string.Empty : extensions[extensions.Length - 1];
        string declared = (attachment.ContentType ?? string.Empty).Trim().ToLowerInvariant();
        (string, string?)[] identity = { ("fileName", attachment.FileName), ("declaredType", attachment.ContentType) };

        Kind kind = Kind.Unknown;
        bool encryptedOpenXml = false;
        bool hasContent = false;
        int? macroParts = null;
        bool isWorkbook = false;
        if (attachment.EmbeddedDocument != null) {
            findings.Gap(Area, "Attached messages were not examined.");
            kind = await DetectMessageProgramAsync(attachment, cancellationToken).ConfigureAwait(false);
            summary.DetectedContentType = GetContentType(kind);
        } else {
            if (attachment.Content == null && attachment.ContentSource == null) {
                findings.Gap(Area, "The content of some attachments was not loaded, so only their names and types were checked.");
            } else if (attachment.HasUndecodedContent) {
                findings.Gap(Area, "The content of some attachments could not be decoded, so only their names and types were checked.");
            } else {
                try {
                    byte[] prefix;
                    using (Stream stream = await attachment.OpenContentStreamAsync(cancellationToken).ConfigureAwait(false)) {
                        prefix = EmailBoundedContent.ReadPrefix(stream, PrefixBytes, out _, cancellationToken);
                    }
                    summary.ContentInspected = true;
                    hasContent = prefix.Length > 0;
                    kind = Detect(prefix);
                    summary.DetectedContentType = GetContentType(kind);
                    if (kind is Kind.Gzip or Kind.Rar or Kind.SevenZip or Kind.Cabinet) findings.Gap(Area, NotOpened);
                    // Word also keeps macros in its single-file XML and web page formats, and RTF can hold embedded files.
                    if (kind == Kind.Rtf || kind is Kind.Unknown or Kind.Html && hasContent && (MacroExtensions.Contains(extension) || IsMacroType(declared) ||
                        extension is "mht" or "mhtml" || EmailAuthenticationMessage.ToText(prefix, 0, prefix.Length).IndexOf("mso-application", StringComparison.Ordinal) >= 0)) {
                        findings.Gap(Area, NotSearched);
                    }
                } catch (Exception exception) when (EmailBoundedContent.IsReadFailure(exception)) {
                    findings.Gap(Area, "The content of some attachments could not be read, so only their names and types were checked.");
                }
                if (kind is Kind.Zip or Kind.Compound) (macroParts, encryptedOpenXml, isWorkbook) =
                    await InspectContainerAsync(attachment, summary.Length, options, findings, cancellationToken).ConfigureAwait(false);
            }
        }

        // A script kept as a text file, such as deploy.txt, opens in an editor.
        bool executableContent = kind is Kind.Executable or Kind.Shortcut ||
            kind == Kind.Script && !(extension is "txt" or "md" or "log" && !ExecutableTypes.Contains(declared));
        // ".com" also ends domain names, which end many subjects and file names. A DOS program of that name is machine code,
        // not readable text. After a document extension, as in invoice.pdf.com, it is no domain name.
        bool domainName = extension == "com" && kind == Kind.Unknown &&
            !(extensions.Length >= 2 && DocumentExtensions.Contains(extensions[extensions.Length - 2])) &&
            await ReadsAsTextAsync(attachment, options.MaxAttachmentBytes, cancellationToken).ConfigureAwait(false);
        bool executableName = ExecutableExtensions.Contains(extension) && !domainName;
        if (executableContent || executableName || ExecutableTypes.Contains(declared)) {
            findings.Warning("EMAIL_ATTACHMENT_EXECUTABLE", Area, EmailFindingBasis.MessageContent,
                executableContent
                    ? "The content of an attachment is a program, script or shortcut that can run when it is opened."
                    : "An attachment has a type that can run a program or script when it is opened.",
                location, With(identity, ("detectedType", summary.DetectedContentType)));
        }

        if (extensions.Length >= 2 && DocumentExtensions.Contains(extensions[extensions.Length - 2]) &&
            extension != extensions[extensions.Length - 2] && !WrapperExtensions.Contains(extension)) {
            findings.Add("EMAIL_ATTACHMENT_DOUBLE_EXTENSION", Area,
                executableName ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information, EmailFindingBasis.MessageContent,
                "An attachment name has two file extensions. The last one decides how it opens, and some programs hide it.",
                location, With(identity, ("shownExtension", "." + extensions[extensions.Length - 2]), ("realExtension", "." + extension)));
        }

        if (hasContent) {
            if (!Matches(ExpectedByExtension, extension, kind, encryptedOpenXml && OpenXmlExtensions.Contains(extension))) {
                findings.Add("EMAIL_ATTACHMENT_EXTENSION_MISMATCH", Area, MismatchSeverity(kind, extension, declared: null), EmailFindingBasis.MessageContent,
                    "The content of an attachment does not match its file extension.",
                    location, With(identity, ("extension", "." + extension), ("detectedType", summary.DetectedContentType ?? "not recognized")));
            }
            string typeKey = GetTypeKey(declared);
            if (!Matches(ExpectedByType, typeKey, kind, encryptedOpenXml && typeKey == "openxml")) {
                findings.Add("EMAIL_ATTACHMENT_TYPE_MISMATCH", Area, MismatchSeverity(kind, null, declared), EmailFindingBasis.MessageContent,
                    "The content of an attachment does not match the type the message declares for it.",
                    location, With(identity, ("detectedType", summary.DetectedContentType ?? "not recognized")));
            }
        }

        if (macroParts == 0 && (CanHoldMacroSheets(extension, declared) || isWorkbook && extension is not ("xlsx" or "xltx"))) {
            findings.Gap(Area, "Excel attachments were searched for VBA macros, not for Excel 4.0 macro sheets.");
        }
        if (macroParts > 0) {
            findings.Warning("EMAIL_ATTACHMENT_HAS_MACROS", Area, EmailFindingBasis.MessageContent,
                "An attachment contains macros, which can run code when the file is opened and macros are allowed.",
                location, With(identity, ("macroParts", macroParts.Value.ToString(CultureInfo.InvariantCulture))));
        } else if (MacroExtensions.Contains(extension) || IsMacroType(declared)) {
            findings.Information("EMAIL_ATTACHMENT_MACRO_CAPABLE", Area, EmailFindingBasis.MessageContent,
                macroParts == 0
                    ? "An attachment has a type that can contain macros. No VBA macros were found."
                    : "An attachment has a type that can contain macros. It was not completely searched for them.",
                location, identity);
        }
        return summary;
    }

    private static (string, string?)[] With((string, string?)[] identity, params (string, string?)[] more) => identity.Concat(more).ToArray();

    // The package inspector reads directories and relationship parts only; it never runs or extracts content.
    private static async Task<(int? MacroParts, bool EncryptedOpenXml, bool IsWorkbook)> InspectContainerAsync(EmailAttachment attachment, long? length,
        EmailExplanationOptions options, EmailFindingCollector findings, CancellationToken cancellationToken) {
        const string tooLarge = "Some attachments are larger than the configured limit and were not searched for macros.";
        const string unreadable = "Some attachments could not be read completely and were not searched for macros.";
        if (length > options.MaxAttachmentBytes) {
            findings.Gap(Area, tooLarge);
            return (null, false, false);
        }
        try {
            byte[]? content = attachment.Content;
            if (content == null) {
                using Stream stream = await attachment.OpenContentStreamAsync(cancellationToken).ConfigureAwait(false);
                content = EmailBoundedContent.ReadPrefix(stream, (int)Math.Min(options.MaxAttachmentBytes, int.MaxValue - 64), out bool truncated, cancellationToken);
                if (truncated) {
                    findings.Gap(Area, tooLarge);
                    return (null, false, false);
                }
            }
            OfficePackageSecurityReport report = OfficePackageSecurityInspector.Inspect(content, new OfficePackageSecurityOptions {
                MaxPackageBytes = options.MaxAttachmentBytes,
                MaxXmlCharactersInPart = MaxMetadataPartBytes,
                // Only content types and relationships are read, and the inspector skips those above this size before it
                // allocates memory for them. Other large parts are never read, so they are no obstacle.
                MaxPartUncompressedBytes = MaxMetadataPartBytes,
                MaxTotalUncompressedBytes = 512L * 1024 * 1024,
                MaxCompressionRatio = double.MaxValue
            });
            if (report.Findings.Any(IsIncomplete)) {
                findings.Gap(Area, unreadable);
                return (report.MacroPartCount == 0 ? null : report.MacroPartCount, false, false);
            }
            bool encrypted = report.ContainerKind == OfficePackageContainerKind.CompoundBinary &&
                OfficeCompoundDocumentDetector.Detect(content, out _) == OfficeCompoundDocumentDetector.DocumentKind.EncryptedOpenXmlPackage;
            if (encrypted) findings.Gap(Area, "Some attachments are encrypted, so they were not searched for macros.");
            bool isWorkbook = false;
            bool searched = !encrypted;
            if (report.ContainerKind == OfficePackageContainerKind.CompoundBinary) {
                if (searched && !KeepsMacrosInDirectory(content, out isWorkbook)) {
                    findings.Gap(Area, NotSearched);
                    searched = false;
                }
            } else {
                using var archive = new ZipArchive(new MemoryStream(content, writable: false), ZipArchiveMode.Read);
                isWorkbook = archive.Entries.Any(entry => entry.FullName.StartsWith("xl/", StringComparison.OrdinalIgnoreCase));
                if (!archive.Entries.Any(entry => entry.FullName.Equals("[Content_Types].xml", StringComparison.OrdinalIgnoreCase))) {
                    findings.Gap(Area, NotOpened);
                    searched = false;
                }
            }
            if (report.EmbeddedPayloadPartCount > 0) {
                findings.Gap(Area, "Some attachments contain embedded files that were not searched for macros.");
                searched = false;
            }
            return (searched || report.MacroPartCount > 0 ? report.MacroPartCount : null, encrypted, isWorkbook);
        } catch (Exception exception) when (EmailBoundedContent.IsReadFailure(exception)) {
            findings.Gap(Area, unreadable);
            return (null, false, false);
        }
    }

    /// <summary>
    /// True for Word and Excel files since Office 97, whose macros have a directory of their own. PowerPoint, Publisher, Visio and
    /// older Word and Excel versions keep them inside other streams, so a directory without macros says nothing about them.
    /// </summary>
    private static bool KeepsMacrosInDirectory(byte[] content, out bool isWorkbook) {
        OfficeCompoundDocumentDetector.DocumentKind kind = OfficeCompoundDocumentDetector.Detect(content, out _);
        isWorkbook = kind == OfficeCompoundDocumentDetector.DocumentKind.ExcelWorkbook;
        if (!isWorkbook && kind != OfficeCompoundDocumentDetector.DocumentKind.WordDocument) return false;
        using var stream = new MemoryStream(content, writable: false);
        if (!OfficeCompoundFileReader.TryInspectDirectory(stream, content.LongLength, 65536, out IReadOnlyList<OfficeCompoundFileEntry> entries, out _)) return false;
        return isWorkbook ? !HasStream("Book") : HasStream("0Table") || HasStream("1Table");

        bool HasStream(string name) => entries.Any(entry => entry.IsStream && entry.Path.Equals(name, StringComparison.OrdinalIgnoreCase));
    }

    private static bool IsIncomplete(OfficePackageSecurityFinding finding) {
        if (finding.Severity != OfficeDiagnosticSeverity.Error) return false;
        if (finding.Rule != OfficePackageSecurityRule.PartSize || finding.PartName is not { } name) return true;
        // Part names can be percent-encoded, and the inspector compares the decoded form.
        name = Uri.UnescapeDataString(name);
        return name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || name.EndsWith("[Content_Types].xml", StringComparison.OrdinalIgnoreCase);
    }

    // A mismatch between two picture formats is a common export mistake.
    private static OfficeDiagnosticSeverity MismatchSeverity(Kind kind, string? extension, string? declared) {
        Kind[]? expected = null;
        if (extension != null) ExpectedByExtension.TryGetValue(extension, out expected);
        else if (declared != null) ExpectedByType.TryGetValue(GetTypeKey(declared), out expected);
        return kind >= Kind.Png && expected != null && expected.Length == 1 && expected[0] >= Kind.Png
            ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning;
    }

    private static bool Matches(Dictionary<string, Kind[]> table, string key, Kind kind, bool encryptedOpenXml) =>
        !table.TryGetValue(key, out Kind[]? expected) || encryptedOpenXml || expected.Contains(kind);

    private static Kind Detect(byte[] data) {
        if (Starts(data, 0x4D, 0x5A) && IsPortableExecutable(data)) return Kind.Executable;
        if (Starts(data, 0x7F, 0x45, 0x4C, 0x46) || Starts(data, 0xFE, 0xED, 0xFA, 0xCE) || Starts(data, 0xFE, 0xED, 0xFA, 0xCF) ||
            Starts(data, 0xCE, 0xFA, 0xED, 0xFE) || Starts(data, 0xCF, 0xFA, 0xED, 0xFE) || Starts(data, 0xCA, 0xFE, 0xBA, 0xBE)) return Kind.Executable;
        if (Starts(data, 0x4C, 0x00, 0x00, 0x00, 0x01, 0x14, 0x02, 0x00)) return Kind.Shortcut;
        if (Starts(data, 0x50, 0x4B, 0x03, 0x04) || Starts(data, 0x50, 0x4B, 0x05, 0x06) || Starts(data, 0x50, 0x4B, 0x07, 0x08)) return Kind.Zip;
        if (OfficeCompoundDocumentDetector.HasCompoundSignature(data)) return Kind.Compound;
        if (Starts(data, 0x1F, 0x8B)) return Kind.Gzip;
        if (Starts(data, 0x52, 0x61, 0x72, 0x21, 0x1A, 0x07)) return Kind.Rar;
        if (Starts(data, 0x37, 0x7A, 0xBC, 0xAF, 0x27, 0x1C)) return Kind.SevenZip;
        if (Starts(data, 0x4D, 0x53, 0x43, 0x46, 0x00, 0x00, 0x00, 0x00)) return Kind.Cabinet;
        if (Starts(data, 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A)) return Kind.Png;
        if (Starts(data, 0xFF, 0xD8, 0xFF)) return Kind.Jpeg;
        if (Starts(data, 0x47, 0x49, 0x46, 0x38)) return Kind.Gif;
        if (Starts(data, 0x49, 0x49, 0x2A, 0x00) || Starts(data, 0x4D, 0x4D, 0x00, 0x2A)) return Kind.Tiff;
        if (Starts(data, 0x52, 0x49, 0x46, 0x46) && data.Length >= 12 && data[8] == 'W' && data[9] == 'E' && data[10] == 'B' && data[11] == 'P') return Kind.WebP;
        if (Starts(data, 0x42, 0x4D) && data.Length >= 18 && data[15] == 0 && data[16] == 0 && data[17] == 0 && data[14] is 12 or 40 or 52 or 56 or 64 or 108 or 124) return Kind.Bmp;

        string text = EmailAuthenticationMessage.ToText(data, 0, Math.Min(data.Length, 1024));
        if (text.IndexOf("%PDF-", StringComparison.Ordinal) >= 0) return Kind.Pdf;
        if (text.StartsWith("#!", StringComparison.Ordinal)) return Kind.Script;
        string start = text.TrimStart('\u00EF', '\u00BB', '\u00BF', ' ', '\t', '\r', '\n');
        if (start.StartsWith("{\\rt", StringComparison.Ordinal)) return Kind.Rtf;
        return start.StartsWith("<!doctype html", StringComparison.OrdinalIgnoreCase) || start.StartsWith("<html", StringComparison.OrdinalIgnoreCase)
            ? Kind.Html : Kind.Unknown;
    }

    // The sender chooses the declared type, so a program can be declared as an attached message.
    private static async Task<Kind> DetectMessageProgramAsync(EmailAttachment attachment, CancellationToken cancellationToken) {
        if (attachment.HasUndecodedContent || attachment.Content == null && attachment.ContentSource == null) return Kind.Unknown;
        try {
            using Stream stream = await attachment.OpenContentStreamAsync(cancellationToken).ConfigureAwait(false);
            Kind kind = Detect(EmailBoundedContent.ReadPrefix(stream, PrefixBytes, out _, cancellationToken));
            return kind is Kind.Executable or Kind.Shortcut ? kind : Kind.Unknown;
        } catch (Exception exception) when (EmailBoundedContent.IsReadFailure(exception)) {
            return Kind.Unknown;
        }
    }

    /// <summary>
    /// True when the whole content is UTF-8 or ASCII text without control characters. Other bytes above 0x7F can be
    /// instructions, as in the DOS calls "CD 21". Content that cannot be read to its end is not known to be text.
    /// </summary>
    private static async Task<bool> ReadsAsTextAsync(EmailAttachment attachment, long limit, CancellationToken cancellationToken) {
        // An Outlook message attached to another has no bytes of its own. A message read from EML has, so bytes that were
        // not loaded are unknown.
        if (attachment.Content == null && attachment.ContentSource == null) {
            return attachment.EmbeddedDocument != null && attachment.EmbeddedDocument.Format != EmailFileFormat.Eml;
        }
        if (attachment.HasUndecodedContent) return false;
        try {
            using Stream stream = await attachment.OpenContentStreamAsync(cancellationToken).ConfigureAwait(false);
            Decoder decoder = new UTF8Encoding(false, true).GetDecoder();
            var buffer = new byte[81920];
            var characters = new char[buffer.Length + 4];
            long total = 0;
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                total += read;
                if (total > limit) return false;
                for (int index = 0; index < read; index++) {
                    byte value = buffer[index];
                    if ((value < 0x20 || value == 0x7F) && value is not ((byte)'\t' or (byte)'\r' or (byte)'\n' or (byte)'\f')) return false;
                }
                decoder.GetChars(buffer, 0, read, characters, 0, flush: false);
            }
            decoder.GetChars(buffer, 0, 0, characters, 0, flush: true);
            return true;
        } catch (Exception exception) when (exception is DecoderFallbackException || EmailBoundedContent.IsReadFailure(exception)) {
            return false;
        }
    }

    // Text can start with "MZ" too, so the header it points to must be there, or the first block must be binary.
    private static bool IsPortableExecutable(byte[] data) {
        if (data.Length < 64) return false;
        int header = data[60] | data[61] << 8 | data[62] << 16 | data[63] << 24;
        if (header >= 0 && header <= data.Length - 2) {
            return data[header] is (byte)'P' or (byte)'N' or (byte)'L' && data[header + 1] is (byte)'E' or (byte)'X';
        }
        return Array.IndexOf(data, (byte)0, 0, 64) >= 0;
    }

    private static bool Starts(byte[] data, params byte[] signature) => data.AsSpan().StartsWith(signature);

    private static string? GetContentType(Kind kind) => kind switch {
        Kind.Executable => "application/x-executable",
        Kind.Shortcut => "application/x-ms-shortcut",
        Kind.Script => "text/x-script",
        Kind.Pdf => "application/pdf",
        Kind.Zip => "application/zip",
        Kind.Compound => "application/x-ole-storage",
        Kind.Rtf => "application/rtf",
        Kind.Html => "text/html",
        Kind.Gzip => "application/gzip",
        Kind.Rar => "application/vnd.rar",
        Kind.SevenZip => "application/x-7z-compressed",
        Kind.Cabinet => "application/vnd.ms-cab-compressed",
        Kind.Png => "image/png",
        Kind.Jpeg => "image/jpeg",
        Kind.Gif => "image/gif",
        Kind.Bmp => "image/bmp",
        Kind.Tiff => "image/tiff",
        Kind.WebP => "image/webp",
        _ => null
    };

    /// <summary>Extensions of the last path segment in lowercase. Windows ignores dots and spaces at the end of a name.</summary>
    private static string[] GetExtensions(string? fileName) {
        if (string.IsNullOrWhiteSpace(fileName)) return Array.Empty<string>();
        string name = fileName!.Length <= 1000 ? fileName : fileName.Substring(fileName.Length - 1000);
        name = name.Substring(name.LastIndexOfAny(new[] { '/', '\\' }) + 1).TrimEnd('.', ' ');
        string[] parts = name.Split('.');
        return parts.Length < 2 ? Array.Empty<string>() : parts.Skip(1).Select(part => part.Trim().ToLowerInvariant()).ToArray();
    }

    // Mail programs also declare the old Excel type for .xlsx files, which cannot hold macro sheets.
    private static bool CanHoldMacroSheets(string extension, string declared) =>
        MacroExtensions.Contains(extension) && extension.StartsWith("xl", StringComparison.Ordinal) ||
        declared.IndexOf("excel", StringComparison.Ordinal) >= 0 && (IsMacroType(declared) || !OpenXmlExtensions.Contains(extension));

    private static bool IsMacroType(string declared) => declared.IndexOf("macroenabled", StringComparison.Ordinal) >= 0;

    private static string GetTypeKey(string declared) {
        if (declared.StartsWith("application/vnd.openxmlformats-officedocument.", StringComparison.Ordinal) || IsMacroType(declared)) return "openxml";
        if (declared.StartsWith("application/vnd.oasis.opendocument.", StringComparison.Ordinal)) return "opendocument";
        if (declared.StartsWith("text/", StringComparison.Ordinal) && declared != "text/rtf") return "text";
        return declared;
    }

    private static HashSet<string> Set(string values) => new HashSet<string>(values.Split(' '), StringComparer.Ordinal);

    private static Dictionary<string, Kind[]> CreateExpectedByExtension() {
        var table = new Dictionary<string, Kind[]>(StringComparer.Ordinal);
        Add("pdf", Kind.Pdf);
        Add("zip odt ods odp odg epub jar apk xps oxps nupkg appx msix", Kind.Zip);
        foreach (string extension in OpenXmlExtensions) table[extension] = new[] { Kind.Zip };
        // Word opens RTF with a .doc name, and many programs write it that way.
        Add("doc dot", Kind.Compound, Kind.Rtf);
        Add("xls xlt xla ppt pot pps ppa msg oft msi msp vsd pub mpp", Kind.Compound);
        Add("rtf", Kind.Rtf);
        Add("gz tgz", Kind.Gzip);
        Add("rar", Kind.Rar);
        Add("7z", Kind.SevenZip);
        Add("cab", Kind.Cabinet);
        Add("png", Kind.Png);
        Add("jpg jpeg jpe jfif", Kind.Jpeg);
        Add("gif", Kind.Gif);
        Add("bmp dib", Kind.Bmp);
        Add("tif tiff", Kind.Tiff);
        Add("webp", Kind.WebP);
        Add("txt csv tsv log json xml htm html ics vcf eml md yml yaml ini svg", TextKinds);
        return table;

        void Add(string extensions, params Kind[] kinds) {
            foreach (string extension in extensions.Split(' ')) table[extension] = kinds;
        }
    }

    private static Dictionary<string, Kind[]> CreateExpectedByType() {
        var table = new Dictionary<string, Kind[]>(StringComparer.Ordinal);
        Add("application/pdf application/x-pdf", Kind.Pdf);
        Add("application/zip application/x-zip application/x-zip-compressed application/epub+zip application/java-archive openxml opendocument", Kind.Zip);
        // Browsers and mail programs declare the old Office types for newer files, and the Excel one for CSV files.
        Add("application/msword application/vnd.ms-powerpoint", Kind.Compound, Kind.Zip, Kind.Rtf);
        Add("application/vnd.ms-excel", Kind.Compound, Kind.Zip, Kind.Unknown, Kind.Html);
        Add("application/vnd.ms-outlook", Kind.Compound);
        Add("application/rtf text/rtf", Kind.Rtf);
        Add("application/gzip application/x-gzip", Kind.Gzip);
        Add("application/vnd.rar application/x-rar application/x-rar-compressed", Kind.Rar);
        Add("application/x-7z-compressed", Kind.SevenZip);
        Add("application/vnd.ms-cab-compressed", Kind.Cabinet);
        Add("image/png image/x-png", Kind.Png);
        Add("image/jpeg image/jpg image/pjpeg", Kind.Jpeg);
        Add("image/gif", Kind.Gif);
        Add("image/bmp image/x-ms-bmp", Kind.Bmp);
        Add("image/tiff", Kind.Tiff);
        Add("image/webp", Kind.WebP);
        Add("text application/json application/xml image/svg+xml", TextKinds);
        return table;

        void Add(string types, params Kind[] kinds) {
            foreach (string type in types.Split(' ')) table[type] = kinds;
        }
    }
}
