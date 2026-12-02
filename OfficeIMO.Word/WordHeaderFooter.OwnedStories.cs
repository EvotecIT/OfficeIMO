using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordHeaderFooter {
    private const int RunningStoryNamespace = OfficeXmlNamespaces.WordprocessingML;
    private string? _ownedPartName;
    private int _ownedPartGeneration;

    private protected void RememberOwnedStory(string? partName) {
        _ownedPartName = partName;
        if (partName != null) _ownedPartGeneration = _document.GetOwnedStoryGeneration(partName);
    }

    private bool IsCurrentOwnedStory(string partName) => _ownedPartGeneration == _document.GetOwnedStoryGeneration(partName);

    private OfficeXmlTree? ReadOwnedStory(out WordPackageModel? model) {
        model = _document._ownedModel;
        if (_ownedPartName == null || model == null || !IsCurrentOwnedStory(_ownedPartName) || !model.Package.PartExists(_ownedPartName)) return null;
        return model.Package.GetXml(_ownedPartName);
    }

    internal string? StoryPartName => _ownedPartName is { } name && IsCurrentOwnedStory(name)
        ? name : ((OpenXmlPartRootElement?)_headerElement ?? _footerElement)?.OpenXmlPart?.Uri.OriginalString;

    internal OfficeXmlNode StoryRoot {
        get {
            if (ReadOwnedStory(out _) is { } tree) return new OfficeXmlNode(tree, tree.Root);
            return OfficeXmlNode.FromSdk((OpenXmlCompositeElement?)_header ?? _footer);
        }
    }

    internal void TrackOwnedParagraphs(OfficeXmlTree tree) => _document.RegisterRunningStory(_ownedPartName!, tree);

    private WordParagraph? AddOwnedStoryParagraph(bool newRun) {
        OfficeXmlTree? tree = ReadOwnedStory(out WordPackageModel? model);
        if (tree == null) return null;
        const int W = RunningStoryNamespace;
        int paragraph = tree.CreateElement(W, "p");
        tree.Append(paragraph, tree.CreateElement(W, "pPr"));
        int run = OfficeXmlTree.NoNode;
        if (newRun) {
            run = tree.CreateElement(W, "r");
            tree.Append(paragraph, run);
        }
        tree.Append(tree.Root, paragraph);
        model!.MarkChanged();
        _document.RegisterRunningStory(_ownedPartName!, tree);
        WordParagraph result = WordParagraph.CreateOwned(_document, tree, paragraph, run);
        result.Parent = this;
        return result;
    }

    private List<WordParagraph>? ReadOwnedStoryParagraphs() {
        OfficeXmlTree? tree = ReadOwnedStory(out _);
        if (tree == null) return null;
        _document.RegisterRunningStory(_ownedPartName!, tree);
        return WordOwnedParagraphs.CollectStory(_document, tree, tree.Root);
    }

    private List<WordField>? ReadOwnedStoryFields() {
        OfficeXmlTree? tree = ReadOwnedStory(out _);
        if (tree == null) return null;

        var root = new OfficeXmlNode(tree, tree.Root);
        bool hasFields = false;
        foreach (OfficeXmlNode paragraph in root.Children()) {
            if (!paragraph.Is(RunningStoryNamespace, "p") || !HasFlatFieldRuns(paragraph, ref hasFields)) return null;
        }

        var fields = new List<WordField>();
        if (hasFields) {
            TrackOwnedParagraphs(tree);
            foreach (WordParagraph paragraph in WordOwnedParagraphs.ProjectFlatFieldParagraphs(_document, root)) {
                if (paragraph.Field is { } field) fields.Add(field);
            }
        }
        return fields;
    }

    private static bool HasFlatFieldRuns(OfficeXmlNode paragraph, ref bool hasFields) {
        const int W = RunningStoryNamespace;
        string? state = null;
        foreach (OfficeXmlNode node in paragraph.Children()) {
            if (node.Is(W, "pPr")) continue;
            if (node.Is(W, "fldSimple")) {
                if (state != null) return false;
                hasFields = true;
                continue;
            }
            if (!node.Is(W, "r")) return false;

            string? marker = null;
            bool hasText = false;
            foreach (OfficeXmlNode child in node.Children()) {
                if (child.Is(W, "rPr")) continue;
                if (child.Is(W, "t") || WordOwnedText.ReadVisibleRunControl(child) != null) {
                    hasText = true;
                } else if (child.Is(W, "instrText") && marker == null) {
                    hasText = true;
                } else if (marker == null && !hasText && child.Is(W, "fldChar")) {
                    marker = child.Attribute(W, "fldCharType") ?? string.Empty;
                } else {
                    return false;
                }
            }
            if (marker == null) continue;
            if (hasText && marker != "separate") return false;

            if (marker == "begin" && state == null) {
                hasFields = true;
                state = marker;
            } else if (marker == "separate" && state == "begin") {
                state = marker;
            } else if (marker == "end" && state != null) {
                state = null;
            } else {
                return false;
            }
        }
        return state == null;
    }

    internal bool BindSdkStory(WordHeaderFooter loaded) {
        OpenXmlPartRootElement? root = (OpenXmlPartRootElement?)loaded._headerElement ?? loaded._footerElement;
        if (_ownedPartName == null || !IsCurrentOwnedStory(_ownedPartName) ||
            root?.OpenXmlPart?.Uri.OriginalString != _ownedPartName) return false;
        _headerElement = loaded._headerElement;
        _footerElement = loaded._footerElement;
        return true;
    }

    private OpenXmlPartRootElement? ResolveSdkStory() {
        if (_ownedPartName == null || !IsCurrentOwnedStory(_ownedPartName)) return null;
        if (_document.IsDisposed && _document._ownedNodeElements == null) _document.OpenSdkPackageAfterDispose();
        _document.OpenSdkPackage(null);
        return _document.FindSdkRunningStory(_ownedPartName);
    }
}

public partial class WordDocument {
    private sealed class RunningStoryBinding {
        internal RunningStoryBinding(string partName) => PartName = partName;
        internal string PartName { get; }
        internal bool Retired { get; set; }
        internal int[]? OriginalPositions { get; set; }
        internal OfficeXmlTree? CopyTree { get; set; }
        internal int[]? CopyNodes { get; set; }
        internal object?[]? SdkElements { get; set; }
        internal object?[]? CopySdkElements { get; set; }
    }

    private Dictionary<OfficeXmlTree, RunningStoryBinding>? _runningStoryBindings;
    private Dictionary<string, int>? _ownedStoryGenerations;

    internal int GetOwnedStoryGeneration(string partName) =>
        _ownedStoryGenerations != null && _ownedStoryGenerations.TryGetValue(partName, out int generation) ? generation : 0;

    private void RetireOwnedRunningStories(HashSet<string> partNames) {
        if (partNames.Count == 0) return;
        _ownedStoryGenerations ??= new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (string partName in partNames) _ownedStoryGenerations[partName] = GetOwnedStoryGeneration(partName) + 1;
        if (_runningStoryBindings == null) return;
        foreach (RunningStoryBinding binding in _runningStoryBindings.Values) {
            if (partNames.Contains(binding.PartName)) binding.Retired = true;
        }
    }

    internal void RegisterRunningStory(string partName, OfficeXmlTree tree) {
        _runningStoryBindings ??= new Dictionary<OfficeXmlTree, RunningStoryBinding>();
        if (!_runningStoryBindings.ContainsKey(tree)) _runningStoryBindings.Add(tree, new RunningStoryBinding(partName));
    }

    /// <summary>
    /// Whether <paramref name="tree"/> is a live story of the owned package: the main part, a bound running story, or
    /// another part the package parsed, such as a header no section references. A retired running story is not.
    /// </summary>
    internal bool OwnsWordTree(WordPackageModel model, OfficeXmlTree tree) {
        if (ReferenceEquals(tree, model.Document)) return true;
        if (_runningStoryBindings != null && _runningStoryBindings.TryGetValue(tree, out RunningStoryBinding? binding)) return !binding.Retired;
        return ReferenceEquals(tree.Package, model.Package);
    }

    private HashSet<OfficeXmlTree>? _retainedTrees;
    private Dictionary<OfficeXmlTree, object?[]>? _retainedPartNodeMaps;

    internal bool IsRetiredRunningStory(OfficeXmlTree tree) =>
        _runningStoryBindings != null && _runningStoryBindings.TryGetValue(tree, out RunningStoryBinding? story) && story.Retired;

    internal object?[]? FindSdkWordNodeMap(OfficeXmlTree tree) {
        if (ReferenceEquals(tree, _ownedNodeTree)) return _ownedNodeElements;
        if (_retainedPartNodeMaps != null && _retainedPartNodeMaps.TryGetValue(tree, out object?[]? elements)) return elements;
        if (_runningStoryBindings == null) return null;
        if (_runningStoryBindings.TryGetValue(tree, out RunningStoryBinding? binding)) return binding.Retired ? null : binding.SdkElements;
        foreach (RunningStoryBinding story in _runningStoryBindings.Values) {
            if (!story.Retired && ReferenceEquals(tree, story.CopyTree)) return story.CopySdkElements;
        }
        return null;
    }

    internal OpenXmlPartRootElement? FindSdkRunningStory(string partName) {
        MainDocumentPart? main = _wordprocessingDocumentValue?.MainDocumentPart;
        if (main == null) return null;
        foreach (IdPartPair pair in main.Parts) {
            if (pair.OpenXmlPart.Uri.OriginalString != partName) continue;
            if (pair.OpenXmlPart is HeaderPart header) return header.Header;
            if (pair.OpenXmlPart is FooterPart footer) return footer.Footer;
            if (pair.OpenXmlPart is FootnotesPart footnotes) return footnotes.Footnotes;
            if (pair.OpenXmlPart is EndnotesPart endnotes) return endnotes.Endnotes;
            if (pair.OpenXmlPart is NumberingDefinitionsPart numbering) return numbering.Numbering;
            if (pair.OpenXmlPart is StyleDefinitionsPart styles) return styles.Styles;
        }
        return null;
    }

    private void BindOwnedRunningStories(WordPackageModel model) {
        if (_runningStoryBindings == null) return;
        foreach (var pair in _runningStoryBindings) {
            RunningStoryBinding binding = pair.Value;
            if (binding.Retired || FindSdkRunningStory(binding.PartName) is not { } root) continue;
            if (binding.OriginalPositions == null) {
                binding.SdkElements = WordOpenXmlSdkBridge.MapOwnedTree(pair.Key, root);
                WordParagraph.BindPageNumberFormatting(pair.Key, binding.SdkElements);
            } else if (GetDisposedRunningStoryTree(model, pair.Key) is { } copy) {
                object?[] elements = WordOpenXmlSdkBridge.MapOwnedTree(copy, root);
                binding.CopySdkElements = elements;
                int[] positions = binding.OriginalPositions;
                int[] copyNodes = binding.CopyNodes!;
                var mapped = new object?[positions.Length];
                for (int index = 0; index < positions.Length; index++) {
                    int position = positions[index];
                    if (position >= 0 && position < copyNodes.Length) mapped[index] = elements[copyNodes[position]];
                }
                binding.SdkElements = mapped;
                WordParagraph.BindPageNumberFormatting(pair.Key, mapped);
                WordParagraph.BindPageNumberFormatting(copy, elements);
            }
        }
    }

    private void BindRetainedPartNodes(WordPackageModel model) {
        if (_retainedTrees is not { } trees || _wordprocessingDocumentValue is not { } document) return;
        _retainedTrees = null;
        if (trees.All(tree => FindSdkWordNodeMap(tree) != null || IsRetiredRunningStory(tree))) return;

        // The main and registered running stories already have maps. Other retained nodes may belong
        // to charts, comments, numbering or running stories read through the package directly.
        var byName = new Dictionary<string, OfficeXmlTree>(StringComparer.OrdinalIgnoreCase);
        foreach (string partName in model.Package.PartNames) {
            if (model.Package.GetParsedXml(partName) is not { } tree || !trees.Contains(tree) ||
                FindSdkWordNodeMap(tree) != null || IsRetiredRunningStory(tree)) continue;
            byName[OfficeOpcPackage.GetPartIdentity(partName)] = tree;
        }
        if (byName.Count == 0) return;
        _retainedPartNodeMaps = new Dictionary<OfficeXmlTree, object?[]>();
        foreach (OpenXmlPart part in WordPackageParts.Enumerate(document, int.MaxValue)) {
            if (byName.TryGetValue(OfficeOpcPackage.GetPartIdentity(part.Uri.OriginalString), out OfficeXmlTree? tree) &&
                part.RootElement is { } root) {
                _retainedPartNodeMaps.Add(tree, WordOpenXmlSdkBridge.MapOwnedTree(tree, root));
            }
        }
        foreach (OfficeXmlTree tree in byName.Values) {
            if (!_retainedPartNodeMaps.ContainsKey(tree)) _retainedPartNodeMaps.Add(tree, Array.Empty<object?>());
        }
    }

    private void CaptureRunningStoryPositions() {
        if (_runningStoryBindings == null) return;
        foreach (var pair in _runningStoryBindings) {
            if (!pair.Value.Retired) pair.Value.OriginalPositions = WordPackageModel.ElementPositions(pair.Key);
        }
    }

    internal OfficeXmlTree? GetDisposedWordTree(WordPackageModel model, OfficeXmlTree source) {
        if (_runningStoryBindings != null) {
            if (_runningStoryBindings.ContainsKey(source)) return GetDisposedRunningStoryTree(model, source);
            foreach (RunningStoryBinding story in _runningStoryBindings.Values) {
                if (ReferenceEquals(story.CopyTree, source)) return source;
            }
        }
        return model.Document;
    }

    private OfficeXmlTree? GetDisposedRunningStoryTree(WordPackageModel model, OfficeXmlTree original) {
        RunningStoryBinding binding = _runningStoryBindings![original];
        if (binding.Retired) return null;
        if (binding.CopyTree != null) return binding.CopyTree;
        if (!model.Package.PartExists(binding.PartName)) return null;
        OfficeXmlTree tree = model.Package.GetXml(binding.PartName);
        binding.CopyTree = tree;
        binding.CopyNodes = WordPackageModel.ElementsByPosition(tree);
        return tree;
    }

    internal int DisposedCopyNode(OfficeXmlTree tree, int node) {
        if (_runningStoryBindings == null || !_runningStoryBindings.TryGetValue(tree, out RunningStoryBinding? binding))
            return DisposedCopyNode(node);
        if (binding.OriginalPositions is not { } positions || binding.CopyNodes is not { } nodes || node < 0 || node >= positions.Length)
            return OfficeXmlTree.NoNode;
        int position = positions[node];
        return position >= 0 && position < nodes.Length ? nodes[position] : OfficeXmlTree.NoNode;
    }
}
