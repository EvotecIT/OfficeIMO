namespace OfficeIMO.Project;

/// <summary>Document properties of a Microsoft Project document. Get them from <see cref="ProjectDocument.Properties"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ProjectDocumentProperties {
    private readonly ProjectDocument _document;
    private string? _title, _author, _subject, _company, _manager;

    internal ProjectDocumentProperties(ProjectDocument document) {
        _document = document;
    }

    /// <summary>Document title.</summary>
    public string? Title { get => _title; set => _document.SetMetadata(ref _title, value); }

    /// <summary>Document author. No machine identity is supplied automatically.</summary>
    public string? Author { get => _author; set => _document.SetMetadata(ref _author, value); }

    /// <summary>Document subject.</summary>
    public string? Subject { get => _subject; set => _document.SetMetadata(ref _subject, value); }

    /// <summary>Organization the project belongs to.</summary>
    public string? Company { get => _company; set => _document.SetMetadata(ref _company, value); }

    /// <summary>Project manager.</summary>
    public string? Manager { get => _manager; set => _document.SetMetadata(ref _manager, value); }
}
