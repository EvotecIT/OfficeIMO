namespace OfficeIMO.Email.Store;

/// <summary>Turns a message body into the text that a store search matches, without a dependency on an HTML engine.</summary>
public interface IEmailStoreBodyTextProjector {
    /// <summary>Stable identity of the projection policy and version. Checkpoints are bound to this identity.</summary>
    string Identity { get; }
    /// <summary>Projects one requested body field without modifying the message or opening attachments.
    /// The store enforces the returned-character bound; implementations must bound parsing and observe cancellation.</summary>
    string Project(EmailDocument document, EmailStoreTextFields bodyField, int maxCharacters, CancellationToken cancellationToken);
}
