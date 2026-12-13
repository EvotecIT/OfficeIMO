---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficePrintJob
## SYNOPSIS
Reports the state of a print job submitted with Send-OfficePrintJob, optionally waiting until it finishes. Requires PowerShell 7.6 or newer.

## SYNTAX
### Default (Default)
```powershell
Get-OfficePrintJob [-PrinterName] <string> [-JobId] <string> [-Wait] [-TimeoutSeconds <int>] [-Credential <pscredential>] [-AllowUnencryptedCredentials] [-RequireEncryption] [-TrustedCertificateFingerprint <string[]>] [<CommonParameters>]
```

## DESCRIPTION
States are the same for every transport: Pending, Held, Processing, Stopped, Canceled, Aborted, Completed and Removed. Removed means the queue no longer reports the job: it finished and was purged, was deleted, or never existed.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $receipt = Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer'
$receipt | Get-OfficePrintJob -Wait -TimeoutSeconds 120
```


### EXAMPLE 2
```powershell
PS> Get-OfficePrintJob -PrinterName 'Office printer' -JobId 'Office_printer-42'
```


## PARAMETERS

### -AllowUnencryptedCredentials
Send the credentials to a printer reached over unencrypted ipp:// as well. Basic authentication then exposes the password on the network.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Credential
User name and password for printers that ask for HTTP Basic or Digest authentication. They are sent only over ipps:// or to the CUPS scheduler on this computer, unless AllowUnencryptedCredentials is set.

```yaml
Type: PSCredential
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -JobId
The job identifier from the receipt.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -PrinterName
The printer queue name or IPP URI from the receipt.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -RequireEncryption
Refuse every connection this command makes to a printer that is not encrypted. Installed Windows and CUPS queues stay available: the operating system controls the connection from a queue to its device, and the CUPS scheduler on this computer is always allowed.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TimeoutSeconds
Longest wait in seconds when Wait is set.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TrustedCertificateFingerprint
SHA-256 fingerprints of self-signed ipps:// printer certificates to trust, as shown in the error for an untrusted certificate.

```yaml
Type: String[]
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Wait
Wait until the job is canceled, aborted, completed or removed.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String`

## OUTPUTS

- `OfficeIMO.Printing.PrintJobStatus`

## RELATED LINKS

- None
