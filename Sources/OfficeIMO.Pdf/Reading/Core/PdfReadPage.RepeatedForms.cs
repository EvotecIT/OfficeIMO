namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    [Flags]
    internal enum FormContents {
        None = 0,
        /// <summary>Shown text, or marked content that can carry replacement text.</summary>
        Text = 1,
        /// <summary>Image XObjects and inline images.</summary>
        Images = 2,
        /// <summary>Painted paths and shadings.</summary>
        Paint = 4,
        /// <summary>Operators that change the blend mode, soft mask or rendering intent.</summary>
        Effects = 8,
        /// <summary>A transparency group, which is drawn as an object of its own even when it paints nothing.</summary>
        Group = 16,
        /// <summary>Shadings and paint selected by a pattern, whose geometry belongs to the place it is drawn at.</summary>
        Patterns = 32,
        /// <summary>Other forms.</summary>
        Forms = 64,
        All = Text | Images | Paint | Effects | Group | Patterns | Forms
    }

    /// <summary>
    /// Whether a form was already read on this page and has none of the wanted contents, directly or through the forms
    /// it draws. Reading it again cannot find any, whatever state it is drawn in. Without this, a few forms that each
    /// draw the next one ten times cost a power of ten in time.
    /// </summary>
    private bool IsRepeatedFormWithout(FormContents wanted, PdfStream form, PdfDictionary? resources, PageContentBudget budget) =>
        !budget.VisitedForms.Add((form, resources)) && (GetFormContents(form, resources, budget) & wanted) == 0;

    /// <summary>
    /// Whether a form was already read on this page and adds nothing to its painted paths: it has none, or the page is
    /// drawn and the form lies outside it. Text is always read, because its glyphs can be drawings too, and so are groups.
    /// </summary>
    private bool IsRepeatedFormWithoutVisiblePaint(PdfStream form, PdfDictionary? resources, Matrix2D transform,
        double pageWidth, double pageHeight, PageContentBudget budget) {
        if (budget.VisitedForms.Add((form, resources))) return false;
        FormContents contents = GetFormContents(form, resources, budget);
        if ((contents & (FormContents.Text | FormContents.Group)) != 0) return false;
        if ((contents & FormContents.Paint) == 0) return true;
        if (!budget.DrawsEveryForm || !TryReadBox(form.Dictionary.Items.TryGetValue("BBox", out PdfObject? value) ? value : null, out (double X1, double Y1, double X2, double Y2) box) ||
            box.X2 <= box.X1 || box.Y2 <= box.Y1) return false;
        (double X, double Y) a = transform.Transform(box.X1, box.Y1), b = transform.Transform(box.X2, box.Y1),
            c = transform.Transform(box.X1, box.Y2), d = transform.Transform(box.X2, box.Y2);
        // Comparisons with NaN are false, so a transform without a finite result never counts as outside.
        return Math.Max(Math.Max(a.X, b.X), Math.Max(c.X, d.X)) < -1D || Math.Min(Math.Min(a.X, b.X), Math.Min(c.X, d.X)) > pageWidth + 1D ||
            Math.Max(Math.Max(a.Y, b.Y), Math.Max(c.Y, d.Y)) < -1D || Math.Min(Math.Min(a.Y, b.Y), Math.Min(c.Y, d.Y)) > pageHeight + 1D;
    }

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

            if (current.Dictionary.Items.ContainsKey("Group")) contents |= FormContents.Group;
            PdfContentStreamInterpreter.Interpret(PdfContentSource.FromBytes(content), _limits.MaxContentOperations, operation => {
                budget.CancellationToken.ThrowIfCancellationRequested();
                switch (operation.Name) {
                    case "Tj": case "TJ": case "'": case "\"": case "BDC":
                        contents |= FormContents.Text;
                        break;
                    case "BI":
                        contents |= FormContents.Images;
                        break;
                    case "f": case "F": case "f*": case "B": case "B*": case "b": case "b*": case "S": case "s":
                        contents |= FormContents.Paint;
                        break;
                    case "sh":
                        contents |= FormContents.Paint | FormContents.Patterns;
                        break;
                    case "scn": case "SCN":
                        if (operation.Operands.Count > 0 && operation.Operands[operation.Operands.Count - 1] is string) contents |= FormContents.Patterns;
                        break;
                    case "gs": case "ri":
                        contents |= FormContents.Effects;
                        break;
                    case "Do":
                        if (operation.Operands.Count == 0 || operation.Operands[operation.Operands.Count - 1] is not string name ||
                            !TryGetFormStream(names, name, out PdfStream nested)) {
                            contents |= FormContents.Images;
                            break;
                        }
                        contents |= FormContents.Forms;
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
        long total = PdfContentStreamInterpreter.StartFromPage(() => Count(GetContentStreamContent(budget), ResolveDictionary(GetInheritedValue("Resources")), 0));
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

    /// <summary>
    /// Follows a search through the streams a page draws, reading each stream once with the same resources. A stream is
    /// not drawn again inside itself, whichever resources its names would be looked up in.
    /// </summary>
    private sealed class StreamScan {
        /// <summary>How many streams skipped under other resources are followed up before the rest is left unread.</summary>
        private const int MaximumFollowedSkips = 1000;
        private readonly Dictionary<PdfStream, PdfDictionary?> _active = new();
        private readonly Stack<(PdfStream Stream, int Skips, int Read)> _open = new();
        private readonly HashSet<(PdfStream Stream, PdfDictionary? Resources)> _read = new();
        private readonly List<(PdfStream Stream, PdfDictionary? Resources)> _readOrder = new();
        private int _skips;

        /// <summary>Whether streams that depend on where they are drawn were too many to follow, so nothing found proves nothing.</summary>
        internal bool IsIncomplete => _skips > MaximumFollowedSkips;

        /// <summary>Refuses to report that nothing was found when <see cref="IsIncomplete"/> is set.</summary>
        internal void EnsureComplete() {
            if (IsIncomplete) {
                throw PdfReadLimit.Exceeded("FormsReadUnderOtherResources", MaximumFollowedSkips, _skips,
                    "The page has too many forms that draw each other with different resources to inspect all of them.");
            }
        }

        internal bool TryEnter(PdfStream stream, PdfDictionary? resources) {
            if (_active.TryGetValue(stream, out PdfDictionary? activeResources)) {
                // With the same resources, the read in progress already covers it.
                if (!ReferenceEquals(activeResources, resources)) _skips++;
                return false;
            }
            if (!_read.Add((stream, resources))) return false;
            _active.Add(stream, resources);
            _open.Push((stream, _skips, _readOrder.Count));
            _readOrder.Add((stream, resources));
            return true;
        }

        internal void Leave() {
            (PdfStream stream, int skips, int read) = _open.Pop();
            _active.Remove(stream);
            if (skips == _skips || IsIncomplete) return;
            // What was skipped can still be drawn where the outer stream is not active, so everything read here is read again there.
            for (int index = read; index < _readOrder.Count; index++) _read.Remove(_readOrder[index]);
            _readOrder.RemoveRange(read, _readOrder.Count - read);
        }
    }

    internal sealed partial class PageContentBudget {
        private HashSet<(PdfStream Form, PdfDictionary? Resources)>? _visitedForms;
        private Dictionary<(PdfStream Form, PdfDictionary? Resources), FormContents>? _knownFormContents;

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

        // Forms that draw other forms multiply, so a few of them can stand for millions of draws of a few bytes each.
        // Ordinary pages repeat such draws a few hundred times at most.
        private const int NestedRepeatsChargedByLength = 4096;
        private const long MinimumNestedRepeatCharge = 4096L;
        private int _nestedRepeats;

        private long GetRepeatedNestedCharge(long length) {
            if (_nestedRepeats == NestedRepeatsChargedByLength) return Math.Max(length, MinimumNestedRepeatCharge);
            _nestedRepeats++;
            return length;
        }

        // A page can draw a symbol a hundred thousand times, so what every draw of a small form needs is prepared once.
        private const int MaximumSharedFormBytes = 64 * 1024;
        private Dictionary<PdfStream, PdfContentSource>? _formSources;
        private Dictionary<(PdfStream Form, PdfDictionary? Resources), PdfPageInvokedResourceNames>? _formResourceNames;

        /// <summary>Charges a draw of a form and returns its content inside the clip of its bounding box.</summary>
        internal PdfContentSource ReadForm(PdfStream form, int drawnAtDepth) {
            byte[] decoded = DecodeForm(form, drawnAtDepth);
            _formSources ??= new();
            if (_formSources.TryGetValue(form, out PdfContentSource known)) return known;
            PdfContentSource content = _page.WrapFormBytes(decoded, form.Dictionary);
            if (decoded.Length <= MaximumSharedFormBytes) _formSources.Add(form, content);
            return content;
        }

        /// <summary>The names a form invokes, which depend on its content and resources but not on where it is drawn.</summary>
        internal PdfPageInvokedResourceNames GetFormResourceNames(PdfStream form, PdfDictionary? resources, PdfContentSource content) {
            _formResourceNames ??= new();
            if (!_formResourceNames.TryGetValue((form, resources), out PdfPageInvokedResourceNames? names)) {
                names = _page.GetInvokedResourceNames(content, resources, CancellationToken.ThrowIfCancellationRequested);
                _formResourceNames.Add((form, resources), names);
            }
            return names;
        }

        /// <summary>The bytes of a stream this budget already decoded and charged.</summary>
        internal bool TryGetDecoded(PdfStream stream, out byte[] content) {
            content = null!;
            return _decodedStreams is not null && _decodedStreams.TryGetValue(stream, out content!);
        }
    }
}
