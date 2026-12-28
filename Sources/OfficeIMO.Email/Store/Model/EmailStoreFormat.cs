namespace OfficeIMO.Email.Store;

/// <summary>Identifies an email-store or store-item format.</summary>
public enum EmailStoreFormat {
    /// <summary>The source format could not be determined.</summary>
    Unknown = 0,
    /// <summary>Outlook Personal Storage Table.</summary>
    Pst = 1,
    /// <summary>Outlook Offline Storage Table.</summary>
    Ost = 2,
    /// <summary>Outlook for Mac archive.</summary>
    Olm = 3,
    /// <summary>Apple Mail EMLX item.</summary>
    Emlx = 4,
    /// <summary>Directory tree of EML, MSG and OFT files, Apple Mail or Maildir messages.</summary>
    MailboxDirectory = 5,
    /// <summary>Unix mbox mailbox archive.</summary>
    Mbox = 6,
    /// <summary>Outlook Express DBX mail folder or local folder catalog.</summary>
    Dbx = 7,
    /// <summary>Zimbra mailbox export: a TGZ or TAR archive of items with their descriptions.</summary>
    ZimbraTgz = 8,
    /// <summary>HCL Notes or Domino mail file or address book.</summary>
    Nsf = 9
}
