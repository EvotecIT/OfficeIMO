using OfficeIMO.Core.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a single macro module within a document.
    /// </summary>
    /// <remarks>
    /// Instances are returned by <see cref="WordDocument.Macros"/>, including
    /// host document and designer modules. Standard and class modules can be
    /// removed individually using <see cref="Remove"/>. Use
    /// <see cref="WordDocument.RemoveMacros"/> to remove the entire VBA project.
    /// </remarks>
    public sealed class WordMacro {
        private readonly WordDocument _document;
        /// <summary>
        /// Gets the macro module name.
        /// </summary>
        public string Name { get; }

        internal WordMacro(WordDocument document, string name) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            Name = name ?? throw new ArgumentNullException(nameof(name));
        }

        /// <summary>
        /// Removes this standard or class module from the document.
        /// </summary>
        /// <exception cref="NotSupportedException">The module belongs to the host document or a designer.</exception>
        public void Remove() {
            WordMacro.RemoveMacro(_document, Name);
        }

        /// <summary>
        /// Enumerates all macro modules in the specified document.
        /// </summary>
        /// <param name="document">Document to inspect.</param>
        /// <returns>List of <see cref="WordMacro"/> instances.</returns>
        internal static IReadOnlyList<WordMacro> GetMacros(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            WordPartView? part = document.GetVbaPart(out _);
            if (part == null) return Array.Empty<WordMacro>();

            byte[] bytes = WordDocument.ReadVbaPart(part, OfficeVbaProjectInfo.DefaultMaximumProjectBytes);
            IReadOnlyList<string> names = OfficeVbaProjectInspector.GetModuleNames(bytes);
            var modules = new List<WordMacro>(names.Count);
            foreach (var name in names) {
                modules.Add(new WordMacro(document, name));
            }
            return modules;
        }

        /// <summary>
        /// Adds a VBA project from a file to the specified document.
        /// </summary>
        /// <param name="document">Target document.</param>
        /// <param name="filePath">Path to a <c>vbaProject.bin</c> file.</param>
        internal static WordMacroProject AddMacro(WordDocument document, string filePath) {
            if (string.IsNullOrEmpty(filePath)) throw new ArgumentNullException(nameof(filePath));
            if (!File.Exists(filePath)) throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);

            return AddMacro(document, File.ReadAllBytes(filePath));
        }

        /// <summary>
        /// Adds a VBA project from a byte array to the specified document.
        /// </summary>
        /// <param name="document">Target document.</param>
        /// <param name="data">VBA project data.</param>
        internal static WordMacroProject AddMacro(WordDocument document, byte[] data) {
            ArgumentNullException.ThrowIfNull(document);
            if (data == null || data.Length == 0) throw new ArgumentNullException(nameof(data));

            return document.InstallVbaBinary(data);
        }

        /// <summary>
        /// Returns the raw VBA project from the given document.
        /// </summary>
        /// <param name="document">Document containing macros.</param>
        /// <returns>Byte array with the macros or <c>null</c> when absent.</returns>
        internal static byte[]? ExtractMacros(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            WordPartView? part = document.GetVbaPart(out _);
            return part == null ? null : WordDocument.ReadVbaPart(part);
        }

        /// <summary>
        /// Saves the VBA project from a document to the specified file.
        /// </summary>
        /// <param name="document">Source document.</param>
        /// <param name="filePath">Destination path.</param>
        internal static void SaveMacros(WordDocument document, string filePath) {
            if (string.IsNullOrEmpty(filePath)) throw new ArgumentNullException(nameof(filePath));
            var data = ExtractMacros(document);
            if (data == null) return;
            OfficeFileCommit.WriteAllBytes(filePath, data);
        }

        /// <summary>
        /// Removes a single macro module from a document.
        /// </summary>
        /// <param name="document">Document to modify.</param>
        /// <param name="name">Module name to remove.</param>
        internal static void RemoveMacro(WordDocument document, string name) {
            ArgumentNullException.ThrowIfNull(document);
            if (string.IsNullOrEmpty(name)) throw new ArgumentNullException(nameof(name));
            WordPartView? part = document.GetVbaPart(out _);
            if (part == null) return;

            byte[] data = WordDocument.ReadVbaPart(part, OfficeVbaProjectInfo.DefaultMaximumProjectBytes);
            if (!OfficeCompoundFileReader.TryRead(data, out OfficeCompoundFile? compound, out string? error) || compound == null) {
                throw new InvalidDataException(error ?? "The VBA project is not a valid compound file.");
            }
            byte[] changed;
            int remaining;
            if (OfficeVbaProjectInspector.TryReadDirectory(compound, out _)) {
                OfficeVbaProject project = OfficeVbaProject.Load(data);
                if (!project.Modules.Any(module => module.Name.Equals(name, StringComparison.OrdinalIgnoreCase))) return;
                project.DeleteModule(name);
                changed = project.Write().GetBytes();
                remaining = project.Modules.Count;
            } else {
                // Preserve the established opaque-stream removal contract for incomplete imported blobs.
                string? target = compound.Entries.FirstOrDefault(entry => entry.IsStream
                    && entry.Path.Equals("VBA/" + name, StringComparison.OrdinalIgnoreCase))?.Path;
                if (target == null || !OfficeVbaProjectInspector.GetModuleNames(data).Contains(name, StringComparer.OrdinalIgnoreCase)) return;
                changed = OfficeIMO.Core.Internal.OfficeOutputLimit.ForContent("The VBA project exceeds its byte limit.", () =>
                    OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]>(), new[] { target }, OfficeVbaProjectInfo.DefaultMaximumProjectBytes));
                remaining = OfficeVbaProjectInspector.GetModuleNames(changed).Count;
            }
            document.UpdateVbaBinary(remaining == 0 ? null : changed, new OfficeVbaEditOptions());
        }

        /// <summary>
        /// Removes the entire VBA project from the document.
        /// </summary>
        /// <param name="document">Document to modify.</param>
        internal static void RemoveMacros(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            document.DeleteVbaBinary();
        }
    }
}
