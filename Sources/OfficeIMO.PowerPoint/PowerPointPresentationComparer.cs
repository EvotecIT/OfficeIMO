using System.Threading;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using Kind = OfficeIMO.PowerPoint.PowerPointComparisonChangeKind;
using Scope = OfficeIMO.PowerPoint.PowerPointComparisonScope;

namespace OfficeIMO.PowerPoint {
    /// <summary>Lists the differences between two versions of a presentation, matched the way a merge matches them.</summary>
    internal sealed class PowerPointPresentationComparer {
        private static readonly XNamespace P = PowerPointMergeFormat.P;
        private readonly PowerPointMergeFormat _format = new();
        private readonly List<PowerPointComparisonFinding> _findings = new();
        private readonly OfficeMergeVersion _source;
        private readonly OfficeMergeVersion _target;

        private PowerPointPresentationComparer(OfficePackageMerge versions) {
            _source = versions.Ancestor;
            _target = versions.Incoming;
        }

        internal static PowerPointComparisonResult Compare(byte[] source, byte[] target, CancellationToken cancellationToken) {
            using OfficePackageMerge versions = OfficePackageMerge.Open(new PowerPointMergeFormat(), source, source, target, cancellationToken);
            var comparer = new PowerPointPresentationComparer(versions);
            comparer.CompareSlides(cancellationToken);
            return new PowerPointComparisonResult(comparer._findings.AsReadOnly());
        }

        private void CompareSlides(CancellationToken cancellationToken) {
            List<XElement> before = Slides(_source), after = Slides(_target);
            int[] map = OfficeMergeMatching.Match(before, after, _format.IdentityOf, element => _source.Hash(_source.MainPart, element), element => _target.Hash(_target.MainPart, element));
            var origin = new Dictionary<int, int>();
            for (int index = 0; index < map.Length; index++) if (map[index] >= 0) origin[map[index]] = index;
            HashSet<int> moved = Moved(Enumerable.Range(0, after.Count).Where(origin.ContainsKey).Select(index => origin[index]).ToList());

            for (int index = 0; index < after.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                string? newer = PowerPointMergeFormat.PartOf(_target, _target.MainPart, after[index]);
                if (!origin.TryGetValue(index, out int old)) {
                    Add(Scope.Slide, Kind.Inserted, null, index + 1, null, null, TextOf(_target, newer), $"Slide {index + 1} was added.");
                    continue;
                }
                if (moved.Contains(old)) Add(Scope.Slide, Kind.Moved, old + 1, index + 1, null, null, null, $"Slide {old + 1} moved to position {index + 1}.");
                if (PowerPointMergeFormat.PartOf(_source, _source.MainPart, before[old]) is { } older && newer != null) CompareSlide(older, newer, old + 1, index + 1);
            }
            for (int index = 0; index < map.Length; index++) {
                if (map[index] < 0) Add(Scope.Slide, Kind.Deleted, index + 1, null, null, TextOf(_source, PowerPointMergeFormat.PartOf(_source, _source.MainPart, before[index])), null, $"Slide {index + 1} was removed.");
            }
        }

        private void CompareSlide(string older, string newer, int source, int target) {
            XElement before = _source.Root(older)!, after = _target.Root(newer)!;
            if (_source.Hash(older, before) != _target.Hash(newer, after)) {
                CompareShapes(older, newer, before.Element(P + "cSld")!.Element(P + "spTree")!, after.Element(P + "cSld")!.Element(P + "spTree")!, source, target);
            }
            if (Rest(_source, older, before) != Rest(_target, newer, after)) {
                Add(Scope.Slide, Kind.Modified, source, target, null, null, null, $"The layout, background, transition, animation or settings of slide {target} changed.");
            }
            string? notesBefore = TextOf(_source, _source.Single(older, "notesSlide")), notesAfter = TextOf(_target, _target.Single(newer, "notesSlide"));
            if (notesBefore == notesAfter) return;
            Kind kind = notesBefore == null ? Kind.Inserted : notesAfter == null ? Kind.Deleted : Kind.Modified;
            Add(Scope.Notes, kind, source, target, null, notesBefore, notesAfter, $"The notes of slide {target} {(kind == Kind.Inserted ? "were added" : kind == Kind.Deleted ? "were removed" : "changed")}.");
        }

        private void CompareShapes(string older, string newer, XElement before, XElement after, int source, int target) {
            List<XElement> left = before.Elements().Where(PowerPointMergeFormat.IsShape).ToList(), right = after.Elements().Where(PowerPointMergeFormat.IsShape).ToList();
            int[] map = OfficeMergeMatching.Match(left, right, _format.IdentityOf, element => _source.Hash(older, element), element => _target.Hash(newer, element));
            var origin = new Dictionary<int, int>();
            for (int index = 0; index < map.Length; index++) if (map[index] >= 0) origin[map[index]] = index;
            for (int index = 0; index < right.Count; index++) {
                XElement shape = right[index];
                string name = PowerPointMergeFormat.NameOf(shape);
                if (!origin.TryGetValue(index, out int old)) {
                    Add(Scope.Shape, Kind.Inserted, source, target, name, null, PowerPointMergeFormat.Text(shape), $"Shape \"{name}\" was added to slide {target}.");
                } else if (_source.Hash(older, left[old]) != _target.Hash(newer, shape)) {
                    if (shape.Name.LocalName == "grpSp") {
                        int count = _findings.Count;
                        CompareShapes(older, newer, left[old], shape, source, target);
                        if (_findings.Count > count) continue;
                    }
                    string? textBefore = PowerPointMergeFormat.Text(left[old]), textAfter = PowerPointMergeFormat.Text(shape);
                    Add(Scope.Shape, Kind.Modified, source, target, name, textBefore, textAfter,
                        $"The {(textBefore == textAfter ? "position, size or formatting" : "text")} of shape \"{name}\" on slide {target} changed.");
                }
            }
            for (int index = 0; index < map.Length; index++) {
                if (map[index] >= 0) continue;
                string name = PowerPointMergeFormat.NameOf(left[index]);
                Add(Scope.Shape, Kind.Deleted, source, target, name, PowerPointMergeFormat.Text(left[index]), null, $"Shape \"{name}\" was removed from slide {target}.");
            }
        }

        private void Add(Scope scope, Kind kind, int? source, int? target, string? shape, string? before, string? after, string message) =>
            _findings.Add(new PowerPointComparisonFinding(scope, kind, source, target, shape, before, after, message));

        private static List<XElement> Slides(OfficeMergeVersion version) =>
            version.Root(version.MainPart)!.Elements(P + "sldIdLst").Elements(P + "sldId").ToList();

        /// <summary>The text a reader sees on a slide or in its notes, without slide numbers and dates.</summary>
        private static string? TextOf(OfficeMergeVersion version, string? part) {
            if (part == null || version.Root(part) is not { } root) return null;
            string text = string.Join("\n", PowerPointMergeFormat.ShapesOf(root)
                .Where(static shape => shape.Name == P + "sp" && (string?)shape.Descendants(P + "ph").FirstOrDefault()?.Attribute("type") is not ("sldNum" or "dt" or "ftr" or "hdr"))
                .Select(PowerPointMergeFormat.Text).Where(static text => text != null));
            return text.Length == 0 ? null : text;
        }

        /// <summary>What a slide says outside its shapes.</summary>
        private OfficeMergeHash Rest(OfficeMergeVersion version, string part, XElement root) {
            OfficeMergeHash hash = OfficeMergeHash.Start;
            XElement common = root.Element(P + "cSld")!;
            foreach (XElement element in root.Elements().Where(element => element != common).Concat(common.Elements().Where(static element => element.Name != P + "spTree"))) {
                if (!_format.IsIgnored(element)) hash = hash.Add(version.Hash(part, element));
            }
            foreach (XAttribute attribute in root.Attributes().Where(version.IsMeaningful).OrderBy(static attribute => attribute.Name.LocalName, StringComparer.Ordinal)) {
                hash = hash.Add(attribute.Name.LocalName).Add(attribute.Value);
            }
            return hash.Add(version.Single(part, "slideLayout") is { } layout ? version.Token(part, version.Relationships(part).Values.First(relationship => OfficeMergeVersion.TypeOf(relationship) == "slideLayout" && version.Target(relationship, part) == layout)) : string.Empty);
        }

        /// <summary>The slides outside the longest run that kept its order.</summary>
        private static HashSet<int> Moved(List<int> order) {
            var length = new int[order.Count];
            var previous = new int[order.Count];
            int best = -1;
            for (int index = 0; index < order.Count; index++) {
                length[index] = 1;
                previous[index] = -1;
                for (int earlier = 0; earlier < index; earlier++) {
                    if (order[earlier] >= order[index] || length[earlier] < length[index]) continue;
                    length[index] = length[earlier] + 1;
                    previous[index] = earlier;
                }
                if (best < 0 || length[index] > length[best]) best = index;
            }
            var moved = new HashSet<int>(order);
            for (; best >= 0; best = previous[best]) moved.Remove(order[best]);
            return moved;
        }
    }
}
