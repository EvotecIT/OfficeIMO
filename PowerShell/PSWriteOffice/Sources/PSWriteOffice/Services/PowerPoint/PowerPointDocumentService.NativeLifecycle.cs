using System.Management.Automation;
using System.Security;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Services.PowerPoint;

public static partial class PowerPointDocumentService {
    /// <summary>
    /// Copies the caller's save options and applies explicit switches over them. Loss is refused unless AllowLoss or the
    /// options accept it; loaded encryption is retained when Password was omitted.
    /// </summary>
    internal static PowerPointSaveOptions NativeSaveOptions(PowerPointSaveOptions? source, bool? allowLoss, SecureString? password, bool passwordBound) {
        var options = source?.Clone() ?? new PowerPointSaveOptions { LossPolicy = OfficeLossPolicy.Fail };
        if (allowLoss.HasValue) options.LossPolicy = allowLoss.Value ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        if (passwordBound) options.Password = password.ToPlainText();
        return options;
    }

    /// <summary>Runs authoring on the pipeline thread inside the presentation's content scope.</summary>
    internal static void InvokeContent(PowerPointDocument document, ScriptBlock content) {
        using (PSWriteOffice.Foundation.OfficeDocumentContext.Push(document)) content.Invoke();
    }
}
