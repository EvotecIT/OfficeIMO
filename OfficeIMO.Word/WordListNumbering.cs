using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides helper methods to manage numbering definitions for
    /// lists within a document. Levels can be added or removed and the
    /// numbering updated to match the Open XML specification.
    /// </summary>
    public class WordListNumbering {
        private const int W = OfficeXmlNamespaces.WordprocessingML;

        /// <summary>
        /// Gets all numbering levels defined in the underlying <c>w:abstractNum</c> element.
        /// </summary>
        public List<WordListLevel> Levels {
            get {
                List<WordListLevel> levels = new List<WordListLevel>();
                // Levels are children of the definition; nothing below them holds a w:lvl.
                foreach (OfficeXmlNode level in Definition.Children(W, "lvl")) {
                    levels.Add(new WordListLevel(level, this));
                }
                return levels;
            }
        }

        /// <summary>
        /// The abstract number, which is the parent of the levels.
        /// </summary>
        private OfficeXmlNode _abstractNum;
        private OfficeXmlNode _numbering;
        private readonly string? _identity;
        private readonly WordDocument _document;

        internal WordPackageModel? Model => _document._ownedModel;

        private OfficeXmlNode Definition {
            get {
                if (_document.IsDisposed && _abstractNum.IsSdk) return _abstractNum;
                OfficeXmlNode numbering = _document.GetNumberingNode(create: false);
                if (numbering == _numbering && _abstractNum.Parent == numbering) return _abstractNum;
                if (_abstractNum.Tree is { } source && _document.FindSdkWordNodeMap(source) != null) {
                    OfficeXmlNode mapped = _document.ReadRetainedNode(_abstractNum);
                    if (!mapped.IsNone && mapped.Parent == numbering) {
                        _abstractNum = mapped;
                        _numbering = numbering;
                        return mapped;
                    }
                    throw new InvalidOperationException("Abstract numbering definition is no longer present.");
                }
                if (!_document.IsDisposed)
                    throw new InvalidOperationException("Abstract numbering definition is no longer present.");
                // The saved copy restored after disposal has the same attached definitions.
                foreach (OfficeXmlNode definition in numbering.Children(W, "abstractNum")) {
                    if (definition.Attribute(W, "abstractNumId") != _identity) continue;
                    _abstractNum = definition;
                    _numbering = numbering;
                    return definition;
                }
                throw new InvalidOperationException("Abstract numbering definition is no longer present.");
            }
        }

        internal OfficeXmlNode ResolveLevel(ref OfficeXmlNode previous, ref OfficeXmlNode previousDefinition, string? index) {
            OfficeXmlNode definition = Definition;
            // An edit in the same tree can remove a level. A retained handle still refers to that detached node.
            if (previousDefinition == definition || previous.Tree == definition.Tree) return previous;
            if (previous.Tree is { } source && _document.FindSdkWordNodeMap(source) != null) {
                OfficeXmlNode mapped = _document.ReadRetainedNode(previous);
                if (mapped.IsNone)
                    throw new InvalidOperationException("Numbering level is no longer present.");
                previousDefinition = definition;
                previous = mapped;
                return mapped;
            }
            foreach (OfficeXmlNode level in definition.Children(W, "lvl")) {
                if (level.Attribute(W, "ilvl") != index) continue;
                previousDefinition = definition;
                previous = level;
                return level;
            }
            throw new InvalidOperationException("Numbering level is no longer present.");
        }

        /// <summary>
        /// Gets the abstract numbering identifier.
        /// </summary>
        public int AbstractNumberId {
            get {
                string? value = _identity;
                if (value == null) {
                    throw new InvalidOperationException("Abstract numbering identifier is missing.");
                }
                return int.Parse(value, NumberStyles.Integer, CultureInfo.InvariantCulture);
            }
        }

        /// <summary>
        /// Gets the index of next level to be able to set it
        /// </summary>
        /// <value>
        /// The index of the get next level.
        /// </value>
        private int GetNextLevelIndex {
            get {
                OfficeXmlNode lastLevel = default;
                foreach (OfficeXmlNode level in Definition.Children(W, "lvl")) lastLevel = level;
                if (lastLevel.IsNone) {
                    return 0;
                }
                int lastIndex = OfficeXmlViewValues.ParseInt32(lastLevel.Attribute(W, "ilvl")) ?? -1;
                return lastIndex + 1;
            }
        }

        /// <summary>
        /// Initializes a new instance based on the provided <c>w:abstractNum</c> definition.
        /// </summary>
        /// <param name="abstractNum">Numbering definition to wrap.</param>
        /// <param name="document">The document containing that definition.</param>
        internal WordListNumbering(OfficeXmlNode abstractNum, WordDocument document) {
            _abstractNum = document.TrackRetainedNode(abstractNum);
            _numbering = abstractNum.Parent;
            _identity = abstractNum.Attribute(W, "abstractNumId");
            _document = document;
        }

        /// <summary>
        /// Creates a new numbering definition within the specified document.
        /// </summary>
        /// <param name="document">The parent document.</param>
        /// <returns>The created <see cref="WordListNumbering"/>.</returns>
        public static WordListNumbering CreateNumberingDefinition(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);

            OfficeXmlNode numbering = document.GetNumberingNode(create: true);
            int newId = -1;
            foreach (OfficeXmlNode existing in numbering.Children(W, "abstractNum")) {
                newId = Math.Max(newId, OfficeXmlViewValues.ParseInt32(existing.Attribute(W, "abstractNumId")) ?? -1);
            }
            newId++;

            OfficeXmlNode abstractNum = numbering.CreateElement(W, "abstractNum");
            abstractNum.SetAttribute(W, "abstractNumId", newId.ToString(CultureInfo.InvariantCulture));
            return new WordListNumbering(WordParagraph.InsertBeforeTerminalExtension(numbering, abstractNum), document);
        }

        /// <summary>
        /// Retrieves a numbering definition from the document by its identifier.
        /// </summary>
        /// <param name="document">The parent document.</param>
        /// <param name="abstractNumberId">The abstract numbering identifier.</param>
        /// <returns>The <see cref="WordListNumbering"/> if found; otherwise, <c>null</c>.</returns>
        public static WordListNumbering? GetNumberingDefinition(WordDocument document, int abstractNumberId) {
            ArgumentNullException.ThrowIfNull(document);

            OfficeXmlNode numbering = document.GetNumberingNode(create: false);
            if (numbering.IsNone) {
                return null;
            }

            foreach (OfficeXmlNode abstractNum in numbering.Children(W, "abstractNum")) {
                if (OfficeXmlViewValues.ParseInt32(abstractNum.Attribute(W, "abstractNumId")) == abstractNumberId) {
                    return new WordListNumbering(abstractNum, document);
                }
            }
            return null;
        }

        /// <summary>
        /// Adds the level using custom simplified list number.
        /// </summary>
        /// <param name="wordListLevel">The word list level.</param>
        public WordListLevel AddLevel(WordListLevel wordListLevel) {
            ArgumentNullException.ThrowIfNull(wordListLevel);
            if (!wordListLevel.Node.Parent.IsNone) throw new InvalidOperationException("The level already belongs to a list.");
            OfficeXmlNode levelText = wordListLevel.Node.Child(W, "lvlText");
            if (levelText.IsNone) throw new InvalidOperationException("Level text element is missing.");

            int levelIndex = GetNextLevelIndex;
            // The placeholder %CurrentLevel in the level text stands for the level's own number.
            levelText.SetAttribute(W, "val", (levelText.Attribute(W, "val") ?? string.Empty)
                .Replace("%CurrentLevel", "%" + (levelIndex + 1).ToString(CultureInfo.InvariantCulture)));
            wordListLevel.Attach(this, Append(wordListLevel.Node, levelIndex));
            return wordListLevel;
        }

        /// <summary>
        /// Adds a level element as the next level and returns it as the definition now holds it.
        /// </summary>
        /// <param name="level">The detached <c>w:lvl</c> element.</param>
        internal OfficeXmlNode AddLevel(OfficeXmlNode level) {
            if (level.IsNone) throw new ArgumentNullException(nameof(level));
            if (!level.Parent.IsNone) throw new InvalidOperationException("The level already belongs to a list.");
            return Append(level, GetNextLevelIndex);
        }

        private OfficeXmlNode Append(OfficeXmlNode level, int levelIndex) {
            level.SetAttribute(W, "ilvl", levelIndex.ToString(CultureInfo.InvariantCulture));
            OfficeXmlNode definition = Definition;
            OfficeXmlNode added = WordParagraph.InsertBeforeTerminalExtension(definition, level);
            NotifyChanged(definition.Parent, Model);
            return added;
        }

        /// <summary>
        /// Removes all levels to reset the numbering and start from scratch.
        /// </summary>
        public void RemoveAllLevels() {
            OfficeXmlNode definition = Definition;
            definition.RemoveChildren(W, "lvl");
            NotifyChanged(definition.Parent, Model);
        }
        internal static void NotifyChanged(OfficeXmlNode numbering, WordPackageModel? model) {
            if (numbering.IsNone) return;
            model?.MarkChanged();
        }
    }
}
