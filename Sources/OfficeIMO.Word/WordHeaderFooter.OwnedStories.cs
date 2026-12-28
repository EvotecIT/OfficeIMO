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
        ? name : null;

    internal OfficeXmlNode StoryRoot {
        get {
            return ReadOwnedStory(out _) is { } tree ? new OfficeXmlNode(tree, tree.Root) : default;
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
        WordRevisionRecorder.RecordInsertedParagraph(_document, new OfficeXmlNode(tree, paragraph));
        model!.MarkChanged();
        _document.RegisterRunningStory(_ownedPartName!, tree);
        WordParagraph result = WordParagraph.CreateOwned(_document, tree, paragraph, run);
        result._wrapsParagraph = newRun;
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

}

public partial class WordDocument {
    private sealed class RunningStoryBinding {
        internal RunningStoryBinding(string partName) => PartName = partName;
        internal string PartName { get; }
        internal bool Retired { get; set; }
        internal int[]? OriginalPositions { get; set; }
        internal OfficeXmlTree? CopyTree { get; set; }
        internal int[]? CopyNodes { get; set; }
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


    internal bool IsRetiredRunningStory(OfficeXmlTree tree) =>
        _runningStoryBindings != null && _runningStoryBindings.TryGetValue(tree, out RunningStoryBinding? story) && story.Retired;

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
