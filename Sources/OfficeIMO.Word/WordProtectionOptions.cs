namespace OfficeIMO.Word {
    /// <summary>Settings for <see cref="WordSettings.Protect(WordProtectionOptions?)"/>.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordProtectionOptions {
        /// <summary>Gets or sets the editing restriction. Defaults to <see cref="WordDocumentProtectionType.ReadOnly"/>.</summary>
        public WordDocumentProtectionType Type { get; set; } = WordDocumentProtectionType.ReadOnly;

        /// <summary>Gets or sets the password that lifts the restriction in Word, <see langword="null"/> to keep the current password, or an empty string to remove it.</summary>
        public string? Password { get; set; }
    }
}
