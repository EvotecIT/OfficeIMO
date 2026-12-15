using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio {
    // Save orchestrator for VisioDocument.
    public partial class VisioDocument {
        /// <summary>Opens the associated document in the operating system's registered application.</summary>
        /// <param name="path">The file to open, or null for the associated file.</param>
        public void OpenInApplication(string? path = null) {
            string target = string.IsNullOrEmpty(path) ? _filePath ?? string.Empty : path!;
            if (string.IsNullOrEmpty(target)) {
                throw new InvalidOperationException("The document has no associated file path.");
            }
            OfficeFileLauncher.Open(target);
        }

        /// <summary>Saves the document back to its associated file or stream.</summary>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public OfficeConversionReport Save(VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            if (FilePath is { } path) return Save(path, options, cancellationToken);
            if (_sourceStream is { } stream) return Save(stream, options, cancellationToken);
            throw new InvalidOperationException("The document has no associated destination. Pass a path or a stream.");
        }

        /// <summary>Saves the document to a file, which becomes the associated file.</summary>
        /// <param name="path">Destination path.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public OfficeConversionReport Save(string path, VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            options = VisioSaveOptions.Snapshot(options);
            VisioPackageType type = _packageType;
            OfficeConversionReport report = OfficeOutputBytes.SaveToPath("Visio", path, options, _pages.Count,
                saved => Render(options, path, saved, out type), cancellationToken);
            _filePath = report.OutputPath;
            _packageType = type;
            return report;
        }

        /// <summary>Saves the document to a stream, which stays open. The associated destination does not change.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public OfficeConversionReport Save(Stream stream, VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            options = VisioSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToStream("Visio", stream, options, _pages.Count,
                saved => Render(options, null, saved, out _), cancellationToken);
        }

        /// <summary>Saves an independent copy. The associated destination does not change.</summary>
        /// <param name="path">Destination path.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public OfficeConversionReport SaveCopy(string path, VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            options = VisioSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToPath("Visio", path, options, _pages.Count,
                saved => Render(options, path, saved, out _), cancellationToken);
        }

        /// <summary>Asynchronously saves the document back to its associated file or stream.</summary>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public Task<OfficeConversionReport> SaveAsync(VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            if (FilePath is { } path) return SaveAsync(path, options, cancellationToken);
            if (_sourceStream is { } stream) return SaveAsync(stream, options, cancellationToken);
            throw new InvalidOperationException("The document has no associated destination. Pass a path or a stream.");
        }

        /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
        /// <param name="path">Destination path.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public async Task<OfficeConversionReport> SaveAsync(string path, VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            options = VisioSaveOptions.Snapshot(options);
            VisioPackageType type = _packageType;
            OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("Visio", path, options, _pages.Count,
                saved => Render(options, path, saved, out type), cancellationToken).ConfigureAwait(false);
            _filePath = report.OutputPath;
            _packageType = type;
            return report;
        }

        /// <summary>Asynchronously saves the document to a stream, which stays open. The associated destination does not change.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public Task<OfficeConversionReport> SaveAsync(Stream stream, VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            options = VisioSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToStreamAsync("Visio", stream, options, _pages.Count,
                saved => Render(options, null, saved, out _), cancellationToken);
        }

        /// <summary>Asynchronously saves an independent copy. The associated destination does not change.</summary>
        /// <param name="path">Destination path.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>The pages written and what the package could not keep.</returns>
        public Task<OfficeConversionReport> SaveCopyAsync(string path, VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            options = VisioSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToPathAsync("Visio", path, options, _pages.Count,
                saved => Render(options, path, saved, out _), cancellationToken);
        }

        /// <summary>Returns the document as encoded package bytes.</summary>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the encoding.</param>
        public byte[] ToBytes(VisioSaveOptions? options = null, CancellationToken cancellationToken = default) {
            if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
            cancellationToken.ThrowIfCancellationRequested();
            options = VisioSaveOptions.Snapshot(options);
            return OfficeOutputBytes.Check(Render(options, null, new OfficeSaveReport("Visio"), out _), options);
        }

        private byte[] Render(VisioSaveOptions options, string? path, OfficeSaveReport saved, out VisioPackageType type) {
            ThrowIfInvalidForSave();
            if (path != null && IsLegacyBinaryPath(path))
                throw new NotSupportedException("Binary VSD, VSS and VST output is not supported. Save as .vsdx, .vssx or .vstx, or as Visio 2003 XML (.vdx, .vsx, .vtx).");
            bool legacyXml;
            VisioPackageType legacyFamily;
            if (path != null) {
                legacyXml = TryGetLegacyXmlFamily(path, out legacyFamily);
            } else {
                legacyXml = options.Format == VisioFileFormat.Vdx;
                legacyFamily = MacroFree(options.PackageType ?? _packageType);
            }
            type = legacyXml ? legacyFamily
                : options.PackageType ?? (path != null && VisioPackageFormat.TryFromPath(path, out VisioPackageType named) ? named : _packageType);
            VisioPackageType previous = _packageType;
            _packageType = type;
            try {
                byte[] bytes;
                if (legacyXml) {
                    bytes = RenderLegacyXml(saved);
                    saved.ThrowIfRefused(options.LossPolicy, "Visio 2003 XML can't carry everything the document holds. "
                        + string.Join(" ", saved.Losses) + " Set VisioSaveOptions.LossPolicy to Report to save without it.");
                } else {
                    using VisioPackage package = CreatePackage();
                    ReportDroppedContent(package, saved);
                    saved.ThrowIfRefused(options.LossPolicy, "The save would leave out some content. "
                        + string.Join(" ", saved.Losses) + " Set VisioSaveOptions.LossPolicy to Report to save without it.");
                    using var output = new MemoryStream();
                    package.Save(output);
                    bytes = output.ToArray();
                }
                return bytes;
            } finally {
                _packageType = previous;
            }
        }

        private static VisioPackageType MacroFree(VisioPackageType type) => type switch {
            VisioPackageType.MacroEnabledDrawing => VisioPackageType.Drawing,
            VisioPackageType.MacroEnabledTemplate => VisioPackageType.Template,
            VisioPackageType.MacroEnabledStencil => VisioPackageType.Stencil,
            _ => type
        };

        private void ReportDroppedContent(VisioPackage package, OfficeSaveReport saved) {
            if (HasVbaProject && !IsMacroEnabled) {
                saved.Add(new OfficeDiagnostic("visio-vba-project-removed", OfficeDiagnosticSeverity.Warning,
                    "The VBA project is not written to a macro-free package.", _vbaProjectPartName, "Visio", OfficeConversionLossKind.Omission));
            }
            if (_loadedSignatureInfo.HasSignatures) {
                saved.Add(new OfficeDiagnostic("visio-signatures-removed", OfficeDiagnosticSeverity.Information,
                    "The saved package does not carry the signatures this save invalidates.", null, "Visio", OfficeConversionLossKind.None));
            }
            if (_unmodelledParts.Count == 0) return;
            var written = new HashSet<string>(package.Parts.Select(part => part.ContentType), StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string, UnmodelledPart> dropped in _unmodelledParts
                .Where(part => !written.Contains(part.ContentType) && !_loadedForeignParts.Contains(part.Name)).GroupBy(part => part.ContentType, StringComparer.OrdinalIgnoreCase)) {
                saved.Add(new OfficeDiagnostic("visio-package-part-omitted", OfficeDiagnosticSeverity.Warning,
                    $"{dropped.Count()} package part(s) of type '{dropped.Key}' are not part of the document model and were not written.",
                    dropped.First().Name, "Visio", OfficeConversionLossKind.Omission));
            }
        }
    }
}
