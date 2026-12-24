namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    [Flags]
    internal enum FormContents {
        None = 0,
        /// <summary>Shown text, or marked content that can carry replacement text.</summary>
        Text = 1,
        /// <summary>Image XObjects and inline images.</summary>
        Images = 2,
        All = Text | Images
    }

    /// <summary>
    /// Whether a form was already read on this page and has none of the wanted contents, directly or through the forms
    /// it draws. Reading it again cannot find any, whatever state it is drawn in. Without this, a few forms that each
    /// draw the next one ten times cost a power of ten in time.
    /// </summary>
    private bool IsRepeatedFormWithout(FormContents wanted, PdfStream form, PdfDictionary? resources, PageContentBudget budget) =>
        !budget.VisitedForms.Add((form, resources)) && (GetFormContents(form, resources, budget) & wanted) == 0;

    private FormContents GetFormContents(PdfStream form, PdfDictionary? resources, PageContentBudget budget) {
        Dictionary<(PdfStream Form, PdfDictionary? Resources), FormContents> known = budget.KnownFormContents;
        if (known.TryGetValue((form, resources), out FormContents contents)) return contents;

        var reached = new HashSet<(PdfStream Form, PdfDictionary? Resources)> { (form, resources) };
        var pending = new Stack<(PdfStream Form, PdfDictionary? Resources)>(reached);
        while (pending.Count > 0 && contents != FormContents.All) {
            (PdfStream current, PdfDictionary? names) = pending.Pop();
            // A form no pass has decoded, such as one in a hidden layer, may hold anything.
            if (!budget.TryGetDecoded(current, out byte[] content)) {
                contents = FormContents.All;
                break;
            }

            PdfContentStreamInterpreter.Interpret(PdfContentSource.FromBytes(content), _limits.MaxContentOperations, operation => {
                budget.CancellationToken.ThrowIfCancellationRequested();
                switch (operation.Name) {
                    case "Tj": case "TJ": case "'": case "\"": case "BDC":
                        contents |= FormContents.Text;
                        break;
                    case "BI":
                        contents |= FormContents.Images;
                        break;
                    case "Do":
                        if (operation.Operands.Count == 0 || operation.Operands[operation.Operands.Count - 1] is not string name ||
                            !TryGetFormStream(names, name, out PdfStream nested)) {
                            contents |= FormContents.Images;
                            break;
                        }
                        var key = (nested, ResolveFormResources(nested, names));
                        if (known.TryGetValue(key, out FormContents nestedContents)) contents |= nestedContents;
                        else if (reached.Add(key)) pending.Push(key);
                        break;
                }
            },
            inlineImageComponentCount: name => GetDeclaredColorSpaceComponentCount(names, name),
            maxNestingDepth: _limits.MaxContentNestingDepth,
            maxOperands: _limits.MaxContentOperands,
            inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array),
            maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth);
        }

        if (contents == FormContents.None) {
            foreach (var key in reached) known[key] = contents;
        } else {
            known[(form, resources)] = contents;
        }
        return contents;
    }

    /// <summary>
    /// Refuses a page whose visible forms, each counted as often as it is drawn, expand past the content limit. Every
    /// form is read once, so the drawing passes do not have to walk and keep all of it before they reach the same limit.
    /// </summary>
    private void EnsureDrawnFormsFitContentLimit(CancellationToken cancellationToken) {
        const long Saturated = long.MaxValue / 2L;
        var budget = new PageContentBudget(this, cancellationToken);
        var known = new Dictionary<PdfStream, (PdfDictionary? Resources, long Bytes)>();
        var active = new HashSet<PdfStream>();
        // A form that draws itself, or that takes its resources from different callers, expands to a different size
        // depending on where it is drawn. The drawing passes measure such a page themselves.
        bool dependsOnCaller = false;
        long total = Count(GetContentStreamContent(budget), ResolveDictionary(GetInheritedValue("Resources")), 0);
        if (!dependsOnCaller && total > _limits.MaxPageContentBytes) {
            throw PdfReadLimit.Exceeded(nameof(_limits.MaxPageContentBytes), _limits.MaxPageContentBytes, total);
        }

        long Count(PdfContentSource content, PdfDictionary? resources, int depth) {
            long bytes = 0L;
            int hiddenLayers = 0;
            var markedContent = new Stack<bool>();
            var drawn = new List<PdfStream>();
            PdfPageOptionalContentVisibility? visibility = GetOptionalContentVisibility(resources);
            PdfContentStreamInterpreter.Interpret(content, _limits.MaxContentOperations, operation => {
                cancellationToken.ThrowIfCancellationRequested();
                switch (operation.Name) {
                    case "BDC":
                    case "BMC":
                        bool hidden = operation.HasInvalidOperands || operation.Name == "BDC" && operation.Operands.Count > 1 &&
                            operation.Operands[operation.Operands.Count - 2] is "OC" && IsHiddenMarkedContent(operation, visibility);
                        markedContent.Push(hidden);
                        if (hidden) hiddenLayers++;
                        break;
                    case "EMC":
                        if (markedContent.Count > 0 && markedContent.Pop()) hiddenLayers--;
                        break;
                    case "Do" when !dependsOnCaller && hiddenLayers == 0 && operation.Operands.Count > 0 &&
                        operation.Operands[operation.Operands.Count - 1] is string name &&
                        TryGetFormStream(resources, name, out PdfStream form) &&
                        !(form.Dictionary.Items.TryGetValue("OC", out PdfObject? layer) && visibility?.IsHidden(layer) == true):
                        drawn.Add(form);
                        break;
                }
            },
            inlineImageComponentCount: name => GetDeclaredColorSpaceComponentCount(resources, name),
            maxNestingDepth: _limits.MaxContentNestingDepth,
            maxOperands: _limits.MaxContentOperands,
            inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array),
            maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth);
            // Counted afterwards, because a form read inside the visitor would start with the saved states of this content.
            foreach (PdfStream form in drawn) {
                if (dependsOnCaller) break;
                // Both terms are at most half the range, so the sum cannot overflow.
                bytes = Math.Min(Saturated, bytes + CountForm(form, ResolveFormResources(form, resources), depth + 1));
            }
            return bytes;
        }

        long CountForm(PdfStream form, PdfDictionary? resources, int depth) {
            if (known.TryGetValue(form, out (PdfDictionary? Resources, long Bytes) counted)) {
                if (ReferenceEquals(counted.Resources, resources)) return counted.Bytes;
                dependsOnCaller = true;
                return 0L;
            }
            if (depth > _limits.MaxContentNestingDepth || !HasSufficientExecutionStack()) return 0L;
            if (!active.Add(form)) {
                dependsOnCaller = true;
                return 0L;
            }
            byte[] content = budget.Decode(form);
            long bytes = Math.Min(Saturated, content.LongLength + Count(PdfContentSource.FromBytes(content), resources, depth));
            active.Remove(form);
            known[form] = (resources, bytes);
            return bytes;
        }
    }

    private PdfDictionary? ResolveFormResources(PdfStream form, PdfDictionary? callerResources) =>
        ResolveDictionary(form.Dictionary.Items.TryGetValue("Resources", out PdfObject? own) ? own : null) ?? callerResources;

    internal sealed partial class PageContentBudget {
        private HashSet<(PdfStream Form, PdfDictionary? Resources)>? _visitedForms;
        private Dictionary<(PdfStream Form, PdfDictionary? Resources), FormContents>? _knownFormContents;

        /// <summary>How often a pass left a stream out because it was already reading it.</summary>
        internal int StreamsSkippedInsideThemselves { get; set; }

        internal HashSet<(PdfStream Form, PdfDictionary? Resources)> VisitedForms => _visitedForms ??= new();
        internal Dictionary<(PdfStream Form, PdfDictionary? Resources), FormContents> KnownFormContents => _knownFormContents ??= new();

        /// <summary>How many repeated reads a page that is drawn may make before its expanded size is worked out.</summary>
        private const int RepeatedReadsBeforeSizeCheck = 4096;
        private int _repeatedReads;

        /// <summary>Whether the pass reads every form as often as it is drawn.</summary>
        internal bool DrawsEveryForm { get; set; }

        private void CountRepeatedRead() {
            if (DrawsEveryForm && ++_repeatedReads == RepeatedReadsBeforeSizeCheck) {
                _page.EnsureDrawnFormsFitContentLimit(CancellationToken);
            }
        }

        /// <summary>The bytes of a stream this budget already decoded and charged.</summary>
        internal bool TryGetDecoded(PdfStream stream, out byte[] content) {
            content = null!;
            return _decodedStreams is not null && _decodedStreams.TryGetValue(stream, out content!);
        }
    }
}
