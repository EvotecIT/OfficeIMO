---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeOpenDocumentCell
## SYNOPSIS
Sets a typed cell value in an OpenDocument spreadsheet. Rows and columns count from 1.

## SYNTAX
### Default (Default)
```powershell
Set-OfficeOpenDocumentCell [-Value] <Object> -Row <long> -Column <long> [-Sheet <OdsSheet>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Sets a typed zero-based cell value in an OpenDocument spreadsheet.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value 'Healthy'
            Set-OfficeOpenDocumentCell -Row 1 -Column 2 -Value $true
```


### EXAMPLE 2
```powershell
PS> $disks = Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType = 3'
New-OfficeOpenDocument -Path .\Reports\Disks.ods {
    OpenDocumentSheet 'Disks' {
        Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value 'Drive'
        Set-OfficeOpenDocumentCell -Row 1 -Column 2 -Value 'Free GB'
        Set-OfficeOpenDocumentCell -Row 1 -Column 3 -Value 'Checked'
        $row = 2
        foreach ($disk in $disks) {
            Set-OfficeOpenDocumentCell -Row $row -Column 1 -Value $disk.DeviceID
            Set-OfficeOpenDocumentCell -Row $row -Column 2 -Value ([math]::Round($disk.FreeSpace / 1GB, 1))
            Set-OfficeOpenDocumentCell -Row $row -Column 3 -Value (Get-Date)
            $row++
        }
    }
}
```

Writes typed numbers and dates so the spreadsheet can sum and sort them.

## PARAMETERS

### -Column
Column number, starting at 1.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the updated cell.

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

### -Row
Row number, starting at 1.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sheet
Worksheet target. Omit inside Add-OfficeOpenDocumentSheet -Content.

```yaml
Type: OdsSheet
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Value
String, number, decimal, boolean, date, date-time offset, or time span value.

```yaml
Type: Object
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.OpenDocument.OdsSheet`

## OUTPUTS

- `OfficeIMO.OpenDocument.OdsCell`

## RELATED LINKS

- None
