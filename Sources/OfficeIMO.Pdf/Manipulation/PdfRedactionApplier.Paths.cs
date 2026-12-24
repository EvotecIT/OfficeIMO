using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal static partial class PdfRedactionApplier {
    private static bool RemoveIntersectingPathObjects(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page, PdfRedactionArea[] areas, PdfReadLimits limits, HashSet<PdfStream> sourceStreamIdentities, ref int nextObjectNumber) {
        if (areas.Length == 0 || !page.Items.TryGetValue("Contents", out PdfObject? contentsObject)) return false;
        PdfDictionary? resources = GetInheritedDictionary(objects, page, "Resources");
        Dictionary<string, double> graphicsStateLineWidths = GetPathGraphicsStateLineWidths(objects, resources);
        Dictionary<int, int> referenceCounts = CountIndirectReferenceUsage(objects); PdfObject currentContents = contentsObject;
        PdfReference[] references = EnumerateContentReferences(objects, contentsObject).ToArray();
        string?[] segments = ReadPageContentSegments(objects, references, stream => GetMutationDecodeLimit(stream, limits, sourceStreamIdentities));
        TextObjectRewrite[] rewrites = FindIntersectingPathRewrites(JoinPageContent(segments), areas, graphicsStateLineWidths, ReadPropertyAlternateText(objects, resources), limits, Matrix2D.Identity);
        bool changed = ApplyPageContentRewrites(objects, page, ref currentContents, references, segments, rewrites, referenceCounts, ref nextObjectNumber);
        return RemoveIntersectingPathsInForms(objects, page, areas, limits, sourceStreamIdentities, ref nextObjectNumber) || changed;
    }

    private static TextObjectRewrite[] FindIntersectingPathRewrites(string content, PdfRedactionArea[] areas, Dictionary<string, double> graphicsStateLineWidths, PropertyAlternateText propertyText, PdfReadLimits limits, Matrix2D transform,
        double initialLineWidth = 1D, Dictionary<int, double>? invocationLineWidths = null) {
        var ranges = new List<RemovalRange>(); var args = new List<ImageContentOperand>(8); var stack = new Stack<(Matrix2D Transform, double LineWidth)>(); Matrix2D ctm = transform; double lineWidth = initialLineWidth;
        int pathStart = -1; double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue; int index = 0;
        while (index < content.Length) {
            SkipWhiteSpace(content, ref index); if (index >= content.Length) break; char current = content[index];
            if (current == '%') { SkipComment(content, ref index); continue; }
            if (current == '/') { args.Add(ReadNameOperand(content, ref index)); continue; }
            if (current == '(') { SkipLiteralString(content, ref index); continue; }
            if (current == '<') { if (index + 1 < content.Length && content[index + 1] == '<') SkipDictionary(content, ref index); else SkipHexString(content, ref index); continue; }
            if (current == '[') { SkipArray(content, ref index); continue; }
            if (IsNumberStart(current)) { args.Add(ReadNumberOperand(content, ref index)); continue; }
            string op = ReadOperator(content, ref index); int opEnd = index; if (op.Length == 0) { index++; continue; }
            if (op == "BI") { SkipInlineImage(content, ref index); args.Clear(); continue; }
            if (op == "q") { if (stack.Count >= limits.MaxGraphicsStateDepth) throw PdfReadLimit.Exceeded(nameof(limits.MaxGraphicsStateDepth), limits.MaxGraphicsStateDepth, stack.Count + 1L); stack.Push((ctm, lineWidth)); } else if (op == "Q") { if (stack.Count > 0) (ctm, lineWidth) = stack.Pop(); } else if (op == "cm" && args.Count >= 6) { int start = args.Count - 6; ctm = Matrix2D.Multiply(ctm, new Matrix2D(args[start].Number, args[start + 1].Number, args[start + 2].Number, args[start + 3].Number, args[start + 4].Number, args[start + 5].Number)); }
            else if (op == "Do" && args.Count > 0 && invocationLineWidths is not null) invocationLineWidths[args[args.Count - 1].Start] = lineWidth;
            else if (op == "w" && args.Count > 0) lineWidth = Math.Max(0D, args[args.Count - 1].Number);
            else if (op == "gs" && args.Count > 0 && args[args.Count - 1].Name is string graphicsStateName && graphicsStateLineWidths.TryGetValue(graphicsStateName, out double graphicsStateLineWidth)) lineWidth = graphicsStateLineWidth;
            else if (op == "m" || op == "l") { StartPath(args, ref pathStart); if (args.Count >= 2) AddPoint(ctm, args[args.Count - 2].Number, args[args.Count - 1].Number, ref minX, ref minY, ref maxX, ref maxY); }
            else if (op == "c") { StartPath(args, ref pathStart); for (int i = Math.Max(0, args.Count - 6); i + 1 < args.Count; i += 2) AddPoint(ctm, args[i].Number, args[i + 1].Number, ref minX, ref minY, ref maxX, ref maxY); }
            else if (op == "v" || op == "y") { StartPath(args, ref pathStart); for (int i = Math.Max(0, args.Count - 4); i + 1 < args.Count; i += 2) AddPoint(ctm, args[i].Number, args[i + 1].Number, ref minX, ref minY, ref maxX, ref maxY); }
            else if (op == "re" && args.Count >= 4) { StartPath(args, ref pathStart); int start = args.Count - 4; double x = args[start].Number, y = args[start + 1].Number, width = args[start + 2].Number, height = args[start + 3].Number; AddPoint(ctm, x, y, ref minX, ref minY, ref maxX, ref maxY); AddPoint(ctm, x + width, y, ref minX, ref minY, ref maxX, ref maxY); AddPoint(ctm, x, y + height, ref minX, ref minY, ref maxX, ref maxY); AddPoint(ctm, x + width, y + height, ref minX, ref minY, ref maxX, ref maxY); }
            else if (op == "n") { pathStart = -1; minX = minY = double.MaxValue; maxX = maxY = double.MinValue; }
            else if (IsPathPaintOperator(op)) {
                double strokePadding = IsPathStrokePaintOperator(op) ? GetRenderedStrokeWidth(lineWidth, ctm) / 2D : 0D;
                double pathX = minX - strokePadding;
                double pathY = minY - strokePadding;
                double pathWidth = maxX - minX + strokePadding * 2D;
                double pathHeight = maxY - minY + strokePadding * 2D;
                if (pathStart >= 0 && maxX >= minX && maxY >= minY) {
                    PdfRedactionArea[] intersections = areas.Where(area => area.IntersectsUnderlay(pathX, pathY, pathWidth, pathHeight)).ToArray();
                    if (intersections.Any(area => area.ExactGeometry is not null && !area.ContainsRectangle(pathX, pathY, pathWidth, pathHeight))) {
                        throw new NotSupportedException("An exact non-rectangular redaction intersects only part of a vector path. The engine refuses to remove content outside the reviewed geometry.");
                    }
                    if (intersections.Length > 0) ranges.Add(new RemovalRange(pathStart, opEnd));
                }
                pathStart = -1; minX = minY = double.MaxValue; maxX = maxY = double.MinValue;
            }
            args.Clear();
        }
        return BuildRemovalRewrites(content, ranges, propertyText, limits);
    }

    private static bool RemoveIntersectingPathsInForms(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page, PdfRedactionArea[] areas, PdfReadLimits limits, HashSet<PdfStream> sourceStreamIdentities, ref int nextObjectNumber) {
        if (GetInheritedDictionary(objects, page, "Resources") is not PdfDictionary inherited || !inherited.Items.ContainsKey("XObject") || !page.Items.TryGetValue("Contents", out PdfObject? contents)) return false;
        PdfDictionary xObjects = PdfPageResourceHelper.EnsurePageXObjects(objects, page, "redaction path removal");
        PdfDictionary resources = GetInheritedDictionary(objects, page, "Resources") ?? inherited;
        PdfReference[] references = EnumerateContentReferences(objects, contents).ToArray();
        string?[] segments = ReadPageContentSegments(objects, references, stream => GetMutationDecodeLimit(stream, limits, sourceStreamIdentities));
        string joined = JoinPageContent(segments);
        string rewritten = RemovePathsFromInvokedForms(objects, resources, xObjects, joined, Matrix2D.Identity, areas, 1D, new HashSet<int>(), limits, sourceStreamIdentities, ref nextObjectNumber, out bool changed);
        if (string.Equals(joined, rewritten, StringComparison.Ordinal)) return changed;
        Dictionary<int, int> referenceCounts = CountIndirectReferenceUsage(objects);
        bool first = true;
        for (int index = 0; index < references.Length; index++) {
            if (segments[index] is not string segment) continue;
            ReplacePageContentStreamIfChanged(objects, page, ref contents, references[index], index, segment, first ? rewritten : string.Empty, referenceCounts, ref nextObjectNumber);
            first = false;
        }
        return true;
    }

    /// <summary>Removes covered paths from the forms this content paints. A form also painted elsewhere is copied first, so only this placement changes.</summary>
    private static string RemovePathsFromInvokedForms(Dictionary<int, PdfIndirectObject> objects, PdfDictionary resources, PdfDictionary xObjects, string content, Matrix2D transform, PdfRedactionArea[] areas,
        double lineWidth, HashSet<int> activeForms, PdfReadLimits limits, HashSet<PdfStream> sourceStreamIdentities, ref int nextObjectNumber, out bool changed) {
        changed = false;
        ImageResourceInvocation[] invocations = ExtractImageResourceInvocations(content, new ImageContentGraphicsState(Matrix2D.Identity), limits.MaxGraphicsStateDepth);
        // A form starts with the line width in effect where it is painted.
        var lineWidths = new Dictionary<int, double>();
        _ = FindIntersectingPathRewrites(content, Array.Empty<PdfRedactionArea>(), GetPathGraphicsStateLineWidths(objects, resources), ReadPropertyAlternateText(objects, resources), limits, transform, lineWidth, lineWidths);
        var changedInvocations = new HashSet<string>(StringComparer.Ordinal);
        var replaced = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int index = invocations.Length - 1; index >= 0; index--) {
            ImageResourceInvocation invocation = invocations[index];
            if (!TryGetFormXObject(objects, xObjects, invocation.Name, out PdfReference source, out PdfStream form) || form.DecodingFailed || !activeForms.Add(source.ObjectNumber)) continue;
            try {
                int uses = invocations.Count(candidate => string.Equals(candidate.Name, invocation.Name, StringComparison.Ordinal));
                Dictionary<int, int> referenceCounts = CountIndirectReferenceUsage(objects);
                bool copied = uses != 1 || IsSharedReference(referenceCounts, source) || SharesFormResources(objects, form, referenceCounts);
                PdfReference target = source;
                if (copied && PdfObjectLookup.TryGet(objects, source, out PdfIndirectObject? original)) {
                    target = CloneIndirectObject(objects, source, original, ref nextObjectNumber);
                    form = (PdfStream)objects[target.ObjectNumber].Value;
                }
                PdfDictionary formResources = ResolveTextFormResources(objects, resources, form, copied);
                PdfDictionary formXObjects = copied ? EnsureResourceXObjects(objects, formResources)
                    : ResolveDictionary(objects, formResources.Items.TryGetValue("XObject", out PdfObject? value) ? value : null) ?? new PdfDictionary();
                double formLineWidth = lineWidths.TryGetValue(invocation.NameStart, out double currentWidth) ? currentWidth : lineWidth;
                Matrix2D formTransform = ApplyFormMatrix(Matrix2D.Multiply(transform, invocation.Transform), form.Dictionary);
                string formContent = PdfEncoding.Latin1GetString(StreamDecoder.DecodeRequired(form, objects, GetMutationDecodeLimit(form, limits, sourceStreamIdentities)));
                string rewritten = RewriteTextObjectSpans(formContent, 0, FindIntersectingPathRewrites(formContent, areas, GetPathGraphicsStateLineWidths(objects, formResources), ReadPropertyAlternateText(objects, formResources), limits, formTransform, formLineWidth));
                rewritten = RemovePathsFromInvokedForms(objects, formResources, formXObjects, rewritten, formTransform, areas, formLineWidth, activeForms, limits, sourceStreamIdentities, ref nextObjectNumber, out bool nestedChanged);
                bool contentChanged = !string.Equals(formContent, rewritten, StringComparison.Ordinal);
                if (!contentChanged && !nestedChanged) {
                    if (copied) objects.Remove(target.ObjectNumber);
                    continue;
                }
                if (contentChanged) objects[target.ObjectNumber] = new PdfIndirectObject(target.ObjectNumber, target.Generation, new PdfStream(CleanStreamDictionary(form.Dictionary), PdfEncoding.Latin1GetBytes(rewritten)));
                string name = invocation.Name;
                if (uses != 1) {
                    name = CreateUniqueResourceName(xObjects, name);
                    content = ReplaceInvocationResourceName(content, invocation, name);
                    replaced.TryGetValue(invocation.Name, out int count);
                    replaced[invocation.Name] = count + 1;
                    if (count + 1 == uses) xObjects.Items.Remove(invocation.Name);
                }
                if (copied) xObjects.Items[name] = target;
                changedInvocations.Add(name);
                changed = true;
            } finally {
                activeForms.Remove(source.ObjectNumber);
            }
        }
        return ClearAlternateTextAroundInvocations(content, changedInvocations, ReadPropertyAlternateText(objects, resources), limits);
    }

    /// <summary>Whether another form lists its resources in the same objects, so the forms in them are painted there too.</summary>
    private static bool SharesFormResources(Dictionary<int, PdfIndirectObject> objects, PdfStream form, Dictionary<int, int> referenceCounts) {
        if (!form.Dictionary.Items.TryGetValue("Resources", out PdfObject? value)) return false;
        if (value is PdfReference reference && IsSharedReference(referenceCounts, reference)) return true;
        return ResolveDictionary(objects, value) is PdfDictionary resources && resources.Items.TryGetValue("XObject", out PdfObject? xObjects) &&
            xObjects is PdfReference listed && IsSharedReference(referenceCounts, listed);
    }

    private static void StartPath(List<ImageContentOperand> args, ref int pathStart) { if (pathStart < 0 && args.Count > 0) pathStart = args[0].Start; }
    private static void AddPoint(Matrix2D transform, double x, double y, ref double minX, ref double minY, ref double maxX, ref double maxY) { var point = transform.Transform(x, y); minX = Math.Min(minX, point.X); minY = Math.Min(minY, point.Y); maxX = Math.Max(maxX, point.X); maxY = Math.Max(maxY, point.Y); }
    private static bool IsPathPaintOperator(string value) => value == "S" || value == "s" || value == "f" || value == "F" || value == "f*" || value == "B" || value == "B*" || value == "b" || value == "b*";

    private static bool IsPathStrokePaintOperator(string value) => value == "S" || value == "s" || value == "B" || value == "B*" || value == "b" || value == "b*";

    private static Dictionary<string, double> GetPathGraphicsStateLineWidths(Dictionary<int, PdfIndirectObject> objects, PdfDictionary? resources) {
        var lineWidths = new Dictionary<string, double>(StringComparer.Ordinal);
        if (resources is null ||
            ResolveDictionary(objects, resources.Items.TryGetValue("ExtGState", out PdfObject? value) ? value : null) is not PdfDictionary graphicsStates) {
            return lineWidths;
        }
        foreach (KeyValuePair<string, PdfObject> entry in graphicsStates.Items) {
            if (ResolveDictionary(objects, entry.Value) is PdfDictionary graphicsState &&
                PdfObjectLookup.Resolve(objects, graphicsState.Items.TryGetValue("LW", out PdfObject? width) ? width : null) is PdfNumber number &&
                !double.IsNaN(number.Value) &&
                !double.IsInfinity(number.Value) &&
                number.Value >= 0D) {
                lineWidths[entry.Key] = number.Value;
            }
        }
        return lineWidths;
    }

    private static double GetRenderedStrokeWidth(double lineWidth, Matrix2D transform) =>
        lineWidth == 0D ? 0.25D : lineWidth * GetMaximumScale(transform);

    private static double GetMaximumScale(Matrix2D transform) {
        double first = transform.A * transform.A + transform.B * transform.B;
        double second = transform.C * transform.C + transform.D * transform.D;
        double cross = transform.A * transform.C + transform.B * transform.D;
        double discriminant = Math.Sqrt(Math.Max(0D, (first - second) * (first - second) + 4D * cross * cross));
        return Math.Sqrt(Math.Max(0D, (first + second + discriminant) / 2D));
    }
}
