using System.Security;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Services.Word;

public static partial class WordDocumentService {
    /// <summary>Rejects implicit file writes when a lifecycle command saves or disposes a live document.</summary>
    internal static void EnsureExplicitPersistence(WordDocument document) {
        if (document.PersistenceMode != OfficeIMO.OfficeDocumentPersistenceMode.Explicit)
            throw new InvalidOperationException("Use OfficeDocumentPersistenceMode.Explicit before saving or closing a Word document through PSWriteOffice.");
    }

    /// <summary>
    /// Copies the caller's save options and applies explicit switches over them. Loss is refused unless AllowLoss or the
    /// options accept it; loaded encryption is retained when Password was omitted.
    /// </summary>
    internal static WordSaveOptions NativeSaveOptions(WordSaveOptions? source, bool? allowLoss, SecureString? password, bool passwordBound) {
        var options = source?.Clone() ?? new WordSaveOptions { LossPolicy = OfficeLossPolicy.Fail };
        if (allowLoss.HasValue) options.LossPolicy = allowLoss.Value ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        if (passwordBound) options.Password = password.ToPlainText();
        return options;
    }
}
