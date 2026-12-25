using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>Retains the reference run and its note body across edits to the document.</summary>
internal sealed class WordNoteReference {
    private readonly WordDocument _document;
    private readonly OfficeXmlNode _paragraph;
    private readonly OfficeXmlNode _run;
    private readonly OfficeXmlNode _reference;
    private readonly string _name;

    internal WordNoteReference(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run, string name, OfficeXmlNode reference) {
        _document = document;
        _paragraph = paragraph;
        _run = run;
        _name = name;
        _reference = reference.Exists ? reference : run.ModelChildren(name + "Reference").FirstOrDefault();
    }

    internal static WordNoteReference Add(WordDocument document, WordParagraph host, string name, WordParagraph noteContent) {
        if (document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
        if (document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document cannot add notes.");
        OfficeXmlNode paragraph = host.ParagraphNode;
        OfficeXmlNode source = noteContent.ParagraphNode;
        if (source.Parent.Exists || !ReferenceEquals(document, noteContent._document)) {
            throw new InvalidOperationException("Note content must be a detached paragraph from the same document.");
        }
        bool footnote = name == "footnote";
        if (footnote && (paragraph.Ancestor(W, "hdr").Exists || paragraph.Ancestor(W, "ftr").Exists)) {
            throw new InvalidOperationException("Footnotes cannot be added to header or footer paragraphs.");
        }

        string referenceStyle = footnote ? "FootnoteReference" : "EndnoteReference";
        string textStyle = footnote ? "FootnoteText" : "EndnoteText";
        WordInlineStyles.Ensure(document, referenceStyle);
        WordPartView main = WordPackageView.For(document).Main ?? throw new InvalidOperationException("Main document part is missing.");
        string relationship = WordNoteResolver.Relationship(name);
        string notesName = name + "s";
        WordPartView? part = main.FirstPart(relationship);
        OfficeXmlNode story = part?.RootNamed(W, notesName) ?? default;
        long highest = story.IsNone ? 0 : WordHighestId.Read(story, name) ?? 1;
        string id = checked(Math.Max(0, highest) + 1).ToString(CultureInfo.InvariantCulture);
        part ??= main.AddNotesPart(notesName, relationship);
        story = part.RootNamed(W, notesName);
        if (story.IsNone) throw new InvalidDataException($"The {notesName} part has no root.");

        if (document._ownedModel is { } model) {
            if (story.Tree is { } tree) document.RegisterRunningStory(part.PartName, tree);
            WordOwnedEdits.PrepareBodyEdit(model);
            model.MarkChanged();
        }

        OfficeXmlNode note = story.Append(story.CreateElement(W, name));
        note.SetAttribute(W, "id", id);
        OfficeXmlNode noteParagraph = AttachContent(note, source, noteContent);
        OfficeXmlNode properties = noteParagraph.GetOrPrependChild(W, "pPr");
        if (properties.WChild("pStyle").IsNone) {
            properties.GetOrAddChild(W, "pStyle", WPPrView.Order).SetAttribute(W, "val", textStyle);
        }
        OfficeXmlNode mark = InsertStyledRun(noteParagraph, referenceStyle, properties.NextSibling);
        mark.Append(mark.CreateElement(W, name + "Ref"));
        document.EnsureContentStyleDefinitions(noteParagraph);

        OfficeXmlNode run = InsertStyledRun(paragraph, referenceStyle, default);
        OfficeXmlNode reference = run.Append(run.CreateElement(W, name + "Reference"));
        reference.SetAttribute(W, "id", id);
        return new WordNoteReference(document, paragraph, run, name, reference);
    }

    private static OfficeXmlNode AttachContent(OfficeXmlNode note, OfficeXmlNode source, WordParagraph content) {
        if (ReferenceEquals(note.Tree, source.Tree)) {
            note.Append(source);
            content.RefreshParent();
            return source;
        }

        OfficeXmlNode sourceRun = content.InlineRunNode;
        byte[] markup = source.OuterXmlPreservingMarkup();
        OfficeXmlTree fragment = OfficeXmlTree.Parse(markup, markup.Length, note.Tree?.Namespaces ?? new OfficeXmlNamespaces.Table());
        OfficeXmlNode attached = note.InsertFragment(fragment, default, default);
        OfficeXmlNode run = default;
        if (sourceRun.Exists) {
            int position = source.DescendantElements().TakeWhile(node => node != sourceRun).Count();
            run = attached.DescendantElements().Skip(position).FirstOrDefault();
        }
        content.RebindNoteContent(attached, run);
        return attached;
    }

    private static OfficeXmlNode InsertStyledRun(OfficeXmlNode paragraph, string style, OfficeXmlNode before) {
        OfficeXmlNode run = paragraph.InsertBefore(paragraph.CreateElement(W, "r"), before);
        OfficeXmlNode properties = run.Append(run.CreateElement(W, "rPr"));
        properties.Append(properties.CreateElement(W, "rStyle")).SetAttribute(W, "val", style);
        return run;
    }

    internal WordParagraph Paragraph => WordParagraph.Wrap(_document, _document.ReadRetainedNode(_paragraph), _document.ReadRetainedNode(_run));
    internal long? Id => WordNoteResolver.ReferenceId(_document.ReadRetainedNode(_reference));

    internal WordParagraph? ParentParagraph {
        get {
            for (OfficeXmlNode prior = _document.ReadRetainedNode(_run).PreviousSibling; prior.Exists; prior = prior.PreviousSibling) {
                if (prior.Is(W, "r") && prior.IsModelElement()) return WordParagraph.Wrap(_document, _document.ReadRetainedNode(_paragraph), prior);
            }
            return null;
        }
    }

    internal List<WordParagraph>? Paragraphs {
        get {
            OfficeXmlNode note = WordNoteResolver.Find(_document, _name, Id);
            return note.IsNone ? null : note.ModelChildren("p").SelectMany(paragraph => _document.ConvertParagraphNodeToWordParagraphs(paragraph)).ToList();
        }
    }

    /// <summary>Every paragraph with text of the note, including the ones in its content controls and tables.</summary>
    internal List<WordParagraph>? ContentParagraphs {
        get {
            OfficeXmlNode note = WordNoteResolver.Find(_document, _name, Id);
            return note.IsNone ? null : WordInlineCollections.TextParagraphs(note).SelectMany(paragraph => _document.ConvertParagraphNodeToWordParagraphs(paragraph)).ToList();
        }
    }

    internal IReadOnlyList<string>? TextParagraphs {
        get {
            OfficeXmlNode note = WordNoteResolver.Find(_document, _name, Id);
            return note.IsNone ? null : note.ModelChildren("p").Select(paragraph =>
                string.Concat(WordParagraph.Wrap(_document, paragraph).GetRuns().Select(run => run.Text))).ToArray();
        }
    }

    internal void Remove() {
        if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
        OfficeXmlNode note = WordNoteResolver.Find(_document, _name, Id);
        OfficeXmlNode reference = _document.ReadRetainedNode(_reference);
        OfficeXmlNode run = _document.ReadRetainedNode(_run);
        if (_document._ownedModel is { } model) {
            WordOwnedEdits.PrepareBodyEdit(model);
            model.MarkChanged();
        }
        if (note.Exists) note.RemoveKeepingLeadingMarkup();
        if (reference.Exists && reference.Parent == run) {
            reference.RemoveKeepingLeadingMarkup();
            if (run.Parent.Exists && run.Elements().All(child => child.Is(W, "rPr"))) run.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
        }
    }
}
