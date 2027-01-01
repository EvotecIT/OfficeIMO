namespace OfficeIMO.Pdf;

/// <summary>Imported document policy for paragraphs that keep with the next one and do not all fit in a frame.</summary>
internal enum PdfKeepWithNextSplit {
    /// <summary>The paragraphs move on as one group.</summary>
    None,
    /// <summary>A paragraph that the end of the frame divides holds the group; one that fits moves on with the rest.</summary>
    WhereLinesEnd,
    /// <summary>As <see cref="WhereLinesEnd"/>, and a paragraph that fits gives only its last lines to the next frame.</summary>
    LastLines
}
