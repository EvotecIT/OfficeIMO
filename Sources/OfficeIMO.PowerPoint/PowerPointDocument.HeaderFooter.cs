using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string HandoutMasterContentType = "application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml";
        private const string HandoutMasterRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "handoutMaster";

        /// <summary>
        ///     Applies header and footer settings to every slide, as PowerPoint's Apply to All does, and to the slide masters,
        ///     so slides added later show the same placeholders.
        /// </summary>
        /// <param name="settings">The footer, date and slide-number settings. Slides have no header.</param>
        /// <param name="skipTitleSlides">Leaves the footer, date and number off slides that use a title slide layout.</param>
        public void ApplyHeaderFooter(PowerPointHeaderFooter settings, bool skipTitleSlides = false) {
            ArgumentNullException.ThrowIfNull(settings);
            RequireEditablePackage();
            var hidden = new PowerPointHeaderFooter();
            IReadOnlyList<PowerPointSlide> slides = Slides;
            for (int index = 0; index < slides.Count; index++) {
                PowerPointSlide slide = slides[index];
                bool title = skipTitleSlides && slide.Layout?.LayoutType == PowerPointSlideLayoutType.Title;
                slide.SetHeaderFooter(title ? hidden : settings, index + 1);
            }
            // The masters and layouts keep the settings and text too, so slides added later get the same footer: every
            // layout gets the placeholders the settings show, used by a slide yet or not.
            IReadOnlyList<PowerPointSlideMaster> masters = SlideMasters;
            for (int masterIndex = 0; masterIndex < masters.Count; masterIndex++) {
                IReadOnlyList<PowerPointSlideLayout> layouts = masters[masterIndex].Layouts;
                for (int layoutIndex = 0; layoutIndex < layouts.Count; layoutIndex++) {
                    if (skipTitleSlides && layouts[layoutIndex].LayoutType == PowerPointSlideLayoutType.Title) continue;
                    EnsureHeaderFooterPlaceholders(layouts[layoutIndex], settings);
                }
            }
            foreach (PowerPointPartRef master in MasterPartRefs()) {
                PowerPointHeaderFooterXml.SetFlags(master.Root, settings, header: false);
                PowerPointHeaderFooterXml.SetInheritedText(master.Root, settings);
                master.MarkEdited();
                foreach (PowerPointPartRef layout in master.RelatedParts(PowerPointPartRef.SlideLayoutRelationshipType)) {
                    OfficeXmlNode root = layout.Root;
                    bool titleLayout = skipTitleSlides && root.Attribute("type") == "title";
                    PowerPointHeaderFooterXml.SetFlags(root, titleLayout ? hidden : settings, header: false);
                    PowerPointHeaderFooterXml.SetInheritedText(root, settings);
                    layout.MarkEdited();
                }
            }
        }

        // A new slide shows the footer, date and number its layout declares, as PowerPoint adds them, with the layout's
        // text. A master's settings alone add nothing: PowerPoint's own masters show the slide number by default, yet its
        // new slides have none.
        private bool _projectingSlides;

        /// <summary>The footer, date and number settings a new slide takes from its layout; null when it shows none.</summary>
        private static PowerPointHeaderFooter? InheritedHeaderFooter(PowerPointSlide slide) {
            PowerPointSlideLayout? layout = slide.Layout;
            if (layout == null) return null;
            PowerPointHeaderFooter? settings = PowerPointHeaderFooterXml.ReadInherited(layout.PartRef.Root);
            return settings is { ShowFooter: false, ShowDate: false, ShowSlideNumber: false } ? null : settings;
        }

        /// <summary>
        ///     Gets or sets the header and footer settings of the notes pages: the notes master and every existing notes page.
        ///     Setting them adds a notes master when the presentation has none.
        /// </summary>
        public PowerPointHeaderFooter NotesHeaderFooter {
            get {
                ThrowIfDisposed();
                PowerPointPartRef master = PresentationPartRef.RelatedPart(NotesMasterRelationshipType);
                return master.IsNone ? new PowerPointHeaderFooter() : PowerPointHeaderFooterXml.ReadMaster(master.Root);
            }
            set {
                ArgumentNullException.ThrowIfNull(value);
                RequireEditablePackage();
                PowerPointPartRef master = EnsureNotesMasterPart();
                PowerPointHeaderFooterXml.ApplyMaster(master.Root, value, NotesPageSize());
                master.MarkEdited();
                IReadOnlyList<PowerPointSlide> slides = Slides;
                for (int index = 0; index < slides.Count; index++) {
                    PowerPointPartRef notes = slides[index].PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
                    if (notes.IsNone) continue;
                    PowerPointHeaderFooterXml.ApplyToPage(notes.Root, value, master.Root, index + 1, header: true);
                    notes.MarkEdited();
                }
            }
        }

        /// <summary>
        ///     Gets or sets the header and footer settings of the printed handouts. Setting them adds a handout master when the
        ///     presentation has none.
        /// </summary>
        public PowerPointHeaderFooter HandoutHeaderFooter {
            get {
                ThrowIfDisposed();
                PowerPointPartRef master = PresentationPartRef.RelatedPart(HandoutMasterRelationshipType);
                return master.IsNone ? new PowerPointHeaderFooter() : PowerPointHeaderFooterXml.ReadMaster(master.Root);
            }
            set {
                ArgumentNullException.ThrowIfNull(value);
                RequireEditablePackage();
                PowerPointPartRef master = EnsureHandoutMasterPart();
                PowerPointHeaderFooterXml.ApplyMaster(master.Root, value, NotesPageSize());
                master.MarkEdited();
            }
        }

        // Notes pages and handouts are printed on the notes page size.
        private (long Width, long Height) NotesPageSize() {
            OfficeXmlNode size = PresentationPartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "notesSz");
            long width = size.Int64Attribute("cx") ?? 6858000L, height = size.Int64Attribute("cy") ?? 9144000L;
            return (width > 0 ? width : 6858000L, height > 0 ? height : 9144000L);
        }

        private PowerPointPartRef EnsureNotesMasterPart() {
            PowerPointPartRef master = PresentationPartRef.RelatedPart(NotesMasterRelationshipType);
            if (!master.IsNone) return master;
            OfficeOpcEditablePackage package = RequireEditablePackage();
            PackageSlideList slides = PackageSlideList.ReadPresentation(package) ?? throw new InvalidDataException("The presentation part can't be read.");
            using (OfficeOpcEditablePackage.Edit edit = package.BeginEdit()) {
                package.GetXml(slides.Main);
                if (!TryAddPackageNotesMaster(package, slides, out _, out _, out _)) throw new InvalidDataException("A notes master could not be added.");
                edit.Commit();
            }
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return PresentationPartRef.RelatedPart(NotesMasterRelationshipType);
        }

        private PowerPointPartRef EnsureHandoutMasterPart() {
            PowerPointPartRef existing = PresentationPartRef.RelatedPart(HandoutMasterRelationshipType);
            if (!existing.IsNone) return existing;
            OfficeOpcEditablePackage package = RequireEditablePackage();
            PackageSlideList slides = PackageSlideList.ReadPresentation(package) ?? throw new InvalidDataException("The presentation part can't be read.");
            byte[]? theme = ReadNotesMasterTheme(package, slides.Main, out bool addPresentationTheme);
            if (theme == null) throw new InvalidDataException("The presentation theme can't be read.");
            using (OfficeOpcEditablePackage.Edit edit = package.BeginEdit()) {
                package.GetXml(slides.Main);
                string master = NextPartName(package, HandoutMasterContentType, "/ppt/handoutMasters/handoutMaster", ".xml");
                (long width, long height) = NotesPageSize();
                package.CreateBinaryPart(master, HandoutMasterContentType, CreateDefaultHandoutMaster(width, height));
                string relationship = package.AddRelationship(slides.Main, HandoutMasterRelationshipType,
                    OfficeOpcPartNames.GetRelativeTarget(slides.Main, master), id: OfficeOpcEditablePackage.RandomRelationshipId());
                AddNotesMasterTheme(package, master, theme, rootedTargets: false, defaultThemeOwner: addPresentationTheme ? slides.Main : null);
                var root = new OfficeXmlNode(slides.Presentation, slides.Presentation.Root);
                OfficeXmlNode list = root.GetOrAddChild(OfficeXmlNamespaces.PresentationML, "handoutMasterIdLst", PPresentationView.Order);
                list.Append(list.CreateElement(OfficeXmlNamespaces.PresentationML, "handoutMasterId"))
                    .SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationship);
                edit.Commit();
            }
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return PresentationPartRef.RelatedPart(HandoutMasterRelationshipType);
        }

        // A handout master as PowerPoint writes one: header, date, footer and page number in the page corners.
        private static byte[] CreateDefaultHandoutMaster(long width, long height) {
            long boxWidth = width * 433 / 1000, boxHeight = height / 20;
            string Placeholder(int id, string name, string type, int index, long x, long y, string align) =>
                "<p:sp><p:nvSpPr><p:cNvPr id=\"" + id + "\" name=\"" + name + "\" /><p:cNvSpPr><a:spLocks noGrp=\"1\" /></p:cNvSpPr>"
                + "<p:nvPr><p:ph type=\"" + type + "\" sz=\"quarter\" idx=\"" + index + "\" /></p:nvPr></p:nvSpPr>"
                + "<p:spPr><a:xfrm><a:off x=\"" + x + "\" y=\"" + y + "\" /><a:ext cx=\"" + boxWidth + "\" cy=\"" + boxHeight + "\" /></a:xfrm>"
                + "<a:prstGeom prst=\"rect\"><a:avLst /></a:prstGeom></p:spPr>"
                + "<p:txBody><a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\" /><a:lstStyle><a:lvl1pPr algn=\"" + align + "\"><a:defRPr sz=\"1200\" /></a:lvl1pPr></a:lstStyle>"
                + "<a:p><a:endParaRPr lang=\"en-US\" /></a:p></p:txBody></p:sp>";
            long right = width - boxWidth, bottom = height - boxHeight;
            return Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<p:handoutMaster xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">"
                + "<p:cSld><p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\" /></p:bgRef></p:bg><p:spTree>"
                + "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\" /><p:cNvGrpSpPr /><p:nvPr /></p:nvGrpSpPr>"
                + "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\" /><a:ext cx=\"0\" cy=\"0\" /><a:chOff x=\"0\" y=\"0\" /><a:chExt cx=\"0\" cy=\"0\" /></a:xfrm></p:grpSpPr>"
                + Placeholder(2, "Header Placeholder 1", "hdr", 0, 0, 0, "l")
                + Placeholder(3, "Date Placeholder 2", "dt", 1, right, 0, "r")
                + Placeholder(4, "Footer Placeholder 3", "ftr", 2, 0, bottom, "l")
                + Placeholder(5, "Slide Number Placeholder 4", "sldNum", 3, right, bottom, "r")
                + "</p:spTree></p:cSld>"
                + "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\" />"
                + "</p:handoutMaster>");
        }
    }

    public partial class PowerPointSlide {
        /// <summary>
        ///     Gets or sets which of the footer, date and slide number this slide shows, and their text. Setting adds or
        ///     removes the slide's footer, date and slide-number placeholders; the layout gets them when it has none.
        /// </summary>
        public PowerPointHeaderFooter HeaderFooter {
            get => PowerPointHeaderFooterXml.ReadPage(PartRef.Root);
            set => SetHeaderFooter(value, number: null);
        }

        // Bulk edits pass the slide's number, which only a shown slide number needs; otherwise it's looked up.
        internal void SetHeaderFooter(PowerPointHeaderFooter value, int? number) {
            ArgumentNullException.ThrowIfNull(value);
            OwnerDocument.RequireEditablePackage();
            PowerPointSlideLayout? layout = Layout;
            if (layout != null) OwnerDocument.EnsureHeaderFooterPlaceholders(layout, value);
            int slideNumber = number ?? (value.ShowSlideNumber ? SlideNumber() : 1);
            PowerPointHeaderFooterXml.ApplyToPage(PartRef.Root, value, layout?.PartRef.Root ?? default, Math.Max(1, slideNumber), header: false, layout?.Master.PartRef.Root ?? default);
            PartRef.MarkEdited();
            ShapeTreeEdited();
        }

        private int SlideNumber() {
            IReadOnlyList<PowerPointSlide> slides = OwnerDocument.Slides;
            for (int index = 0; index < slides.Count; index++) {
                if (ReferenceEquals(slides[index], this)) return index + 1;
            }
            return 1;
        }
    }

    public sealed partial class PowerPointDocument {
        // The layout placeholders a slide takes the place of its footer, date and number from. Their visibility on
        // slides added later stays with the layout's settings.
        internal void EnsureHeaderFooterPlaceholders(PowerPointSlideLayout layout, PowerPointHeaderFooter settings) {
            OfficeXmlNode root = layout.PartRef.Root;
            int masterIndex = layout.Master.Index, layoutIndex = layout.Index;
            if (settings.ShowFooter && PowerPointHeaderFooterXml.FindPlaceholder(root, "ftr").IsNone) {
                EnsureLayoutHeaderFooterPlaceholder(masterIndex, layoutIndex, "ftr");
            }
            if (settings.ShowDate && PowerPointHeaderFooterXml.FindPlaceholder(root, "dt").IsNone) {
                EnsureLayoutHeaderFooterPlaceholder(masterIndex, layoutIndex, "dt");
            }
            if (settings.ShowSlideNumber && PowerPointHeaderFooterXml.FindPlaceholder(root, "sldNum").IsNone) {
                EnsureLayoutHeaderFooterPlaceholder(masterIndex, layoutIndex, "sldNum");
            }
        }
    }

    /// <summary>Header and footer placeholders and settings (<c>p:hf</c>) in slides, notes pages and their masters.</summary>
    internal static class PowerPointHeaderFooterXml {
        private const int P = OfficeXmlNamespaces.PresentationML;
        private const int D = OfficeXmlNamespaces.DrawingML;

        internal static OfficeXmlNode ShapeTree(OfficeXmlNode root) => root.Child(P, "cSld").Child(P, "spTree");

        internal static OfficeXmlNode FindPlaceholder(OfficeXmlNode root, string type) {
            if (root.IsNone) return default;
            foreach (OfficeXmlNode shape in ShapeTree(root).Children(P, "sp")) {
                if (PlaceholderOf(shape).Attribute("type") == type) return shape;
            }
            return default;
        }

        private static OfficeXmlNode PlaceholderOf(OfficeXmlNode shape) => shape.Child(P, "nvSpPr").Child(P, "nvPr").Child(P, "ph");

        internal static PowerPointHeaderFooter ReadPage(OfficeXmlNode root) {
            OfficeXmlNode footer = FindPlaceholder(root, "ftr"), date = FindPlaceholder(root, "dt"), header = FindPlaceholder(root, "hdr");
            return new PowerPointHeaderFooter {
                ShowFooter = !footer.IsNone,
                FooterText = footer.IsNone ? null : TextOf(footer),
                ShowDate = !date.IsNone,
                DateText = date.IsNone || IsAutomaticDate(date) ? null : TextOf(date),
                ShowSlideNumber = !FindPlaceholder(root, "sldNum").IsNone,
                ShowHeader = !header.IsNone,
                HeaderText = header.IsNone ? null : TextOf(header)
            };
        }

        internal static PowerPointHeaderFooter ReadMaster(OfficeXmlNode root) {
            OfficeXmlNode flags = root.Child(P, "hf");
            OfficeXmlNode footer = FindPlaceholder(root, "ftr"), date = FindPlaceholder(root, "dt"), header = FindPlaceholder(root, "hdr");
            // Each setting defaults to shown, as the schema has it, when the master has the placeholder.
            bool Shown(string attribute, OfficeXmlNode placeholder) => !placeholder.IsNone && flags.BooleanAttribute(attribute) != false;
            return new PowerPointHeaderFooter {
                ShowFooter = Shown("ftr", footer),
                FooterText = footer.IsNone ? null : NullIfEmpty(TextOf(footer)),
                ShowDate = Shown("dt", date),
                DateText = date.IsNone || IsAutomaticDate(date) ? null : NullIfEmpty(TextOf(date)),
                ShowSlideNumber = Shown("sldNum", FindPlaceholder(root, "sldNum")),
                ShowHeader = Shown("hdr", header),
                HeaderText = header.IsNone ? null : NullIfEmpty(TextOf(header))
            };
        }

        /// <summary>The settings a new slide inherits, or null when the layout declares none.</summary>
        internal static PowerPointHeaderFooter? ReadInherited(OfficeXmlNode layoutRoot) {
            OfficeXmlNode flags = layoutRoot.Child(P, "hf");
            if (flags.IsNone) return null;
            OfficeXmlNode footer = FindPlaceholder(layoutRoot, "ftr"), date = FindPlaceholder(layoutRoot, "dt");
            bool Shown(string attribute, OfficeXmlNode placeholder) => !placeholder.IsNone && flags.BooleanAttribute(attribute) != false;
            return new PowerPointHeaderFooter {
                ShowFooter = Shown("ftr", footer),
                FooterText = footer.IsNone ? null : NullIfEmpty(TextOf(footer)),
                ShowDate = Shown("dt", date),
                DateText = date.IsNone || IsAutomaticDate(date) ? null : NullIfEmpty(TextOf(date)),
                ShowSlideNumber = Shown("sldNum", FindPlaceholder(layoutRoot, "sldNum"))
            };
        }

        /// <summary>Puts the footer and fixed date text in a master's or layout's placeholders, for slides that inherit them.</summary>
        internal static void SetInheritedText(OfficeXmlNode root, PowerPointHeaderFooter settings) {
            if (settings.FooterText != null) SetText(FindPlaceholder(root, "ftr"), settings.FooterText);
            OfficeXmlNode date = FindPlaceholder(root, "dt");
            if (settings.DateText != null) SetText(date, settings.DateText);
            else if (settings.ShowDate && !date.IsNone) SetField(date, "datetime1", CurrentDate());
        }

        /// <summary>Writes the settings to a notes or handout master: its <c>p:hf</c> flags and the placeholder text.</summary>
        internal static void ApplyMaster(OfficeXmlNode root, PowerPointHeaderFooter settings, (long Width, long Height) page) {
            SetFlags(root, settings, header: true);
            Ensure(root, "hdr", "Header Placeholder", settings.ShowHeader, page, (0, 0), "l");
            Ensure(root, "dt", "Date Placeholder", settings.ShowDate, page, (1, 0), "r");
            Ensure(root, "ftr", "Footer Placeholder", settings.ShowFooter, page, (0, 1), "l");
            Ensure(root, "sldNum", "Slide Number Placeholder", settings.ShowSlideNumber, page, (1, 1), "r");
            if (settings.HeaderText != null) SetText(FindPlaceholder(root, "hdr"), settings.HeaderText);
            if (settings.FooterText != null) SetText(FindPlaceholder(root, "ftr"), settings.FooterText);
            OfficeXmlNode date = FindPlaceholder(root, "dt");
            if (settings.DateText != null) SetText(date, settings.DateText);
            else if (!date.IsNone) SetField(date, "datetime1", CurrentDate());
            OfficeXmlNode number = FindPlaceholder(root, "sldNum");
            if (!number.IsNone) SetField(number, "slidenum", "‹#›");
        }

        /// <summary>Adds or removes the placeholders of one slide or notes page, inheriting their place from <paramref name="parentRoot"/>.</summary>
        internal static void ApplyToPage(OfficeXmlNode root, PowerPointHeaderFooter settings, OfficeXmlNode parentRoot, int number, bool header, OfficeXmlNode masterRoot = default) {
            string numberText = number.ToString(CultureInfo.InvariantCulture);
            if (header) Apply(root, parentRoot, "hdr", "Header Placeholder", settings.ShowHeader, settings.HeaderText, null, header, masterRoot);
            Apply(root, parentRoot, "dt", "Date Placeholder", settings.ShowDate, settings.DateText, settings.DateText == null ? "datetime1" : null, header, masterRoot);
            Apply(root, parentRoot, "ftr", "Footer Placeholder", settings.ShowFooter, settings.FooterText, null, header, masterRoot);
            Apply(root, parentRoot, "sldNum", "Slide Number Placeholder", settings.ShowSlideNumber, numberText, "slidenum", header, masterRoot);
        }

        private static void Apply(OfficeXmlNode root, OfficeXmlNode parentRoot, string type, string name, bool show, string? text, string? field, bool header, OfficeXmlNode masterRoot) {
            OfficeXmlNode existing = FindPlaceholder(root, type);
            if (!show) {
                if (!existing.IsNone) existing.Remove();
                return;
            }
            OfficeXmlNode shape = existing.IsNone ? AddPlaceholder(root, type, name, PlaceholderOf(FindPlaceholder(parentRoot, type)).UInt32Attribute("idx"), default) : existing;
            if (existing.IsNone && !header) UseFooterAlignment(shape, type, parentRoot, masterRoot);
            if (field != null) SetField(shape, field, field == "datetime1" ? CurrentDate() : text ?? string.Empty);
            else if (text != null || existing.IsNone) SetText(shape, text ?? string.Empty);
        }

        private static void Ensure(OfficeXmlNode root, string type, string name, bool show, (long Width, long Height) page,
            (int Column, int Row) corner, string align) {
            if (!show || !FindPlaceholder(root, type).IsNone) return;
            long width = page.Width * 433 / 1000, height = page.Height / 20;
            long x = corner.Column == 0 ? 0 : page.Width - width, y = corner.Row == 0 ? 0 : page.Height - height;
            OfficeXmlNode shape = AddPlaceholder(root, type, name, null, (x, y, width, height));
            OfficeXmlNode level = shape.Child(P, "txBody").Child(D, "lstStyle").Append(shape.CreateElement(D, "lvl1pPr"));
            level.SetAttribute("algn", align);
        }

        internal static IEnumerable<OfficeXmlNode> AllBranchDescendants(OfficeXmlNode node, string localName) {
            foreach (OfficeXmlNode child in node.Children()) {
                if (child.LocalName == "extLst") continue;
                if (child.Is(P, localName)) yield return child;
                foreach (OfficeXmlNode descendant in AllBranchDescendants(child, localName)) yield return descendant;
            }
        }

        private static OfficeXmlNode AddPlaceholder(OfficeXmlNode root, string type, string name, uint? index, (long X, long Y, long Width, long Height)? bounds) {
            OfficeXmlNode tree = ShapeTree(root);
            if (tree.IsNone) throw new InvalidDataException("The part has no shape tree.");
            // Compatibility branches are saved too, so their drawing ids count.
            uint maximum = 1;
            foreach (OfficeXmlNode drawing in AllBranchDescendants(tree, "cNvPr")) maximum = Math.Max(maximum, drawing.UInt32Attribute("id") ?? 0U);
            if (maximum == uint.MaxValue) throw new InvalidOperationException("The part has no free drawing id for the placeholder.");
            uint id = maximum + 1U;
            OfficeXmlNode shape = tree.CreateElement(P, "sp");
            OfficeXmlNode nonVisual = shape.Append(shape.CreateElement(P, "nvSpPr"));
            OfficeXmlNode drawingProperties = nonVisual.Append(shape.CreateElement(P, "cNvPr"));
            drawingProperties.SetUInt32Attribute("id", id);
            drawingProperties.SetAttribute("name", name + " " + id.ToString(CultureInfo.InvariantCulture));
            nonVisual.Append(shape.CreateElement(P, "cNvSpPr")).Append(shape.CreateElement(D, "spLocks")).SetAttribute("noGrp", "1");
            OfficeXmlNode placeholder = nonVisual.Append(shape.CreateElement(P, "nvPr")).Append(shape.CreateElement(P, "ph"));
            placeholder.SetAttribute("type", type);
            if (type != "hdr" || index != null) placeholder.SetAttribute("sz", "quarter");
            if (index != null) placeholder.SetUInt32Attribute("idx", index.Value);
            OfficeXmlNode properties = shape.Append(shape.CreateElement(P, "spPr"));
            if (bounds is { } box) {
                OfficeXmlNode transform = properties.Append(shape.CreateElement(D, "xfrm"));
                OfficeXmlNode offset = transform.Append(shape.CreateElement(D, "off"));
                offset.SetInt64Attribute("x", box.X);
                offset.SetInt64Attribute("y", box.Y);
                OfficeXmlNode extent = transform.Append(shape.CreateElement(D, "ext"));
                extent.SetInt64Attribute("cx", box.Width);
                extent.SetInt64Attribute("cy", box.Height);
                properties.Append(shape.CreateElement(D, "prstGeom")).SetAttribute("prst", "rect");
                properties.Child(D, "prstGeom").Append(shape.CreateElement(D, "avLst"));
            }
            OfficeXmlNode body = shape.Append(shape.CreateElement(P, "txBody"));
            body.Append(shape.CreateElement(D, "bodyPr"));
            body.Append(shape.CreateElement(D, "lstStyle"));
            body.Append(shape.CreateElement(D, "p")).Append(shape.CreateElement(D, "endParaRPr")).SetAttribute("lang", "en-US");
            tree.InsertBefore(shape, tree.Child(P, "extLst"));
            return shape;
        }

        /// <summary>Gives a new layout placeholder the text margins and anchor of the master's footer, so all parts stand on one line.</summary>
        internal static void UseFooterTextBox(OfficeXmlNode shape, OfficeXmlNode masterRoot) {
            OfficeXmlNode body = shape.Child(P, "txBody").Child(D, "bodyPr");
            if (!FindPlaceholder(masterRoot, PlaceholderOf(shape).Attribute("type") ?? "").IsNone || body.IsNone) return;
            OfficeXmlNode footer = FindPlaceholder(masterRoot, "ftr").Child(P, "txBody").Child(D, "bodyPr");
            foreach (string name in new[] { "lIns", "tIns", "rIns", "bIns", "anchor" }) body.SetAttribute(name, footer.IsNone ? name == "anchor" ? "ctr" : "0" : footer.Attribute(name));
        }

        // The date stands left, the footer in the middle and the number right, in 12 points, where neither layout nor master says how.
        private static void UseFooterAlignment(OfficeXmlNode shape, string type, OfficeXmlNode layoutRoot, OfficeXmlNode masterRoot) {
            if (HasLevel(layoutRoot) || HasLevel(masterRoot)) return;
            OfficeXmlNode paragraph = shape.Child(P, "txBody").Child(D, "p");
            if (type != "dt") paragraph.GetOrPrependChild(D, "pPr").SetAttribute("algn", type == "ftr" ? "ctr" : "r");
            OfficeXmlNode end = paragraph.Child(D, "endParaRPr");
            if (end.IsNone) end = paragraph.Append(shape.CreateElement(D, "endParaRPr"));
            end.SetAttribute("sz", "1200");

            bool HasLevel(OfficeXmlNode root) => FindPlaceholder(root, type).Child(P, "txBody").Child(D, "lstStyle").Child(D, "lvl1pPr").Exists;
        }

        internal static void SetFlags(OfficeXmlNode root, PowerPointHeaderFooter settings, bool header) {
            OfficeXmlNode flags = root.Child(P, "hf");
            if (flags.IsNone) {
                flags = root.CreateElement(P, "hf");
                string[] successors = root.LocalName switch {
                    "sldMaster" => new[] { "txStyles", "extLst" },
                    "sldLayout" => new[] { "extLst" },
                    "notesMaster" => new[] { "notesStyle", "extLst" },
                    _ => new[] { "extLst" }
                };
                OfficeXmlNode successor = default;
                foreach (string name in successors) {
                    successor = root.Child(P, name);
                    if (!successor.IsNone) break;
                }
                root.InsertBefore(flags, successor);
            }
            flags.SetAttribute("sldNum", settings.ShowSlideNumber ? null : "0");
            flags.SetAttribute("hdr", header && settings.ShowHeader ? null : "0");
            flags.SetAttribute("ftr", settings.ShowFooter ? null : "0");
            flags.SetAttribute("dt", settings.ShowDate ? null : "0");
        }

        private static bool IsAutomaticDate(OfficeXmlNode shape) {
            foreach (OfficeXmlNode field in shape.ContentDescendants(D, "fld")) {
                if (field.Attribute("type")?.StartsWith("datetime", StringComparison.Ordinal) == true) return true;
            }
            return false;
        }

        private static string TextOf(OfficeXmlNode shape) {
            var builder = new StringBuilder();
            bool first = true;
            foreach (OfficeXmlNode paragraph in shape.Child(P, "txBody").Children(D, "p")) {
                if (!first) builder.Append('\n');
                first = false;
                foreach (OfficeXmlNode text in paragraph.ContentDescendants(D, "t")) builder.Append(text.InnerText);
            }
            return builder.ToString();
        }

        private static string? NullIfEmpty(string text) => text.Length == 0 ? null : text;

        private static string CurrentDate() => DateTime.Now.ToString("M/d/yyyy", CultureInfo.InvariantCulture);

        private static OfficeXmlNode ResetParagraph(OfficeXmlNode shape) {
            OfficeXmlNode body = shape.Child(P, "txBody");
            if (body.IsNone) {
                body = shape.Append(shape.CreateElement(P, "txBody"));
                body.Append(shape.CreateElement(D, "bodyPr"));
                body.Append(shape.CreateElement(D, "lstStyle"));
            }
            OfficeXmlNode first = body.Child(D, "p");
            OfficeXmlNode paragraphProperties = first.Child(D, "pPr");
            // Detached first, so the kept properties can move to the new paragraph.
            if (!paragraphProperties.IsNone) paragraphProperties.Remove();
            body.RemoveChildren(D, "p");
            OfficeXmlNode paragraph = body.InsertBefore(shape.CreateElement(D, "p"), body.Child(D, "extLst"));
            if (!paragraphProperties.IsNone) paragraph.Append(paragraphProperties);
            return paragraph;
        }

        private static void SetText(OfficeXmlNode shape, string text) {
            if (shape.IsNone) return;
            string? size = shape.Child(P, "txBody").Child(D, "p").Child(D, "endParaRPr").Attribute("sz");
            OfficeXmlNode paragraph = ResetParagraph(shape);
            if (text.Length != 0) {
                OfficeXmlNode run = paragraph.Append(shape.CreateElement(D, "r"));
                AddProperties(run, "rPr", size);
                run.Append(shape.CreateElement(D, "t")).SetInnerText(text);
            }
            AddProperties(paragraph, "endParaRPr", size);
        }

        private static void SetField(OfficeXmlNode shape, string type, string cached) {
            string? size = shape.Child(P, "txBody").Child(D, "p").Child(D, "endParaRPr").Attribute("sz");
            OfficeXmlNode paragraph = ResetParagraph(shape);
            OfficeXmlNode field = paragraph.Append(shape.CreateElement(D, "fld"));
            field.SetAttribute("id", "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}");
            field.SetAttribute("type", type);
            AddProperties(field, "rPr", size);
            field.Append(shape.CreateElement(D, "t")).SetInnerText(cached);
            AddProperties(paragraph, "endParaRPr", size);
        }

        private static void AddProperties(OfficeXmlNode parent, string name, string? size) {
            OfficeXmlNode properties = parent.Append(parent.CreateElement(D, name));
            properties.SetAttribute("lang", "en-US");
            if (size != null) properties.SetAttribute("sz", size);
        }
    }
}
