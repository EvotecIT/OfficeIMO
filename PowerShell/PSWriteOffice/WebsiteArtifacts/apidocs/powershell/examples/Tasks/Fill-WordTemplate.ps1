New-OfficeWord -Path .\Offer.docx {
    WordParagraph {
        WordText 'Offer for '
        WordField -Type MergeField -Parameters '"Customer"'
    }
    WordParagraph {
        WordText 'Valid until '
        WordField -Type MergeField -Parameters '"ValidUntil"'
    }

    Invoke-OfficeWordMailMerge -InputObject @{ Customer = 'Northwind Traders'; ValidUntil = '31 January' }
}
