namespace OfficeIMO.Pdf;

/// <summary>How far PDF optimization may reduce the images in a document to make the file smaller.</summary>
public enum PdfImageQuality {
    /// <summary>Images keep their exact pixels. Optimization stays lossless.</summary>
    Original = 0,
    /// <summary>For printing and close reading: up to 220 pixels per inch and JPEG quality 85.</summary>
    High = 1,
    /// <summary>For everyday reading on screen and office printing: up to 150 pixels per inch and JPEG quality 72.</summary>
    Medium = 2,
    /// <summary>For the smallest file that keeps normal text readable: up to 110 pixels per inch and JPEG quality 50.</summary>
    Low = 3
}
