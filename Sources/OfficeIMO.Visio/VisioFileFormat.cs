namespace OfficeIMO.Visio;

/// <summary>The file format a Visio save writes, independent of the drawing, stencil or template family.</summary>
public enum VisioFileFormat {
    /// <summary>Open XML package: <c>.vsdx</c>, <c>.vssx</c>, <c>.vstx</c> and their macro-enabled forms.</summary>
    Vsdx,

    /// <summary>Visio 2003 XML: <c>.vdx</c> drawings, <c>.vsx</c> stencils and <c>.vtx</c> templates.</summary>
    Vdx
}
