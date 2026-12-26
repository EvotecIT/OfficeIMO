namespace OfficeIMO.Email;

/// <summary>How the terms of a mailbox or address book search are combined.</summary>
public enum EmailSearchMatchMode {
    /// <summary>At least one term must occur in a searched field.</summary>
    AnyTerm,
    /// <summary>Every term must occur, possibly in different fields.</summary>
    AllTerms
}
