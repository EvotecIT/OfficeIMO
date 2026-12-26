---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Restore-OfficeBrowserBookmark
## SYNOPSIS
Puts bookmarks into a browser profile, or makes a file the browser imports.

## SYNTAX
### Restore (Default)
```powershell
Restore-OfficeBrowserBookmark [-Profile] <BrowserProfile> -Document <BrowserBookmarks> [-Mode <BrowserRestoreMode>] [-ImportFilePath <string>] [-NoClobber] [-FailOnLoss] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Plan
```powershell
Restore-OfficeBrowserBookmark [-Profile] <BrowserProfile> -Document <BrowserBookmarks> -PlanOnly [-Mode <BrowserRestoreMode>] [-ImportFilePath <string>] [-NoClobber] [-FailOnLoss] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Chrome, Edge, Brave, Opera, Vivaldi and other Chromium profiles are written directly. The browser must be closed, and its
previous file stays in the profile under a new name. Firefox and Safari profiles are never changed: the command writes
-ImportFilePath and NextStep in the result says how to import it. The same happens for a
Chromium profile whose local bookmarks have an encrypted copy that is more than five minutes newer than the plain file, or that
exist only as an encrypted copy. An encrypted copy of only the signed-in account's bookmarks doesn't count.

Importing an .html file only ever adds. A file made with -Mode Merge may hold only the bookmarks the browser is missing, so keep
the ones it has. To replace them, make the file with -Mode Replace, export the browser's bookmarks as a backup, and only then
delete them and import the file.

The command asks for confirmation. -WhatIf shows how many items would be added and removed, and -PlanOnly returns them.
Neither needs -ImportFilePath.
Browser sync can undo a restore or copy it to other devices, so pause sync before -Mode Replace. Only bookmarks are restored.
History, passwords, cookies and other data are not.

## EXAMPLES

### EXAMPLE 1
```powershell
$target = Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault
Get-OfficeBrowserBookmark -Path ./bookmarks.html | Restore-OfficeBrowserBookmark -Profile $target
```


### EXAMPLE 2
```powershell
$saved = Get-OfficeBrowserProfile -Path ./old-pc.zip | Where-Object Name -eq 'Work' | Get-OfficeBrowserBookmark
$target = Get-OfficeBrowserProfile -Browser Chrome | Where-Object IsDefault
($saved | Restore-OfficeBrowserBookmark -Profile $target -Mode Replace -PlanOnly).Changes.Removed
$saved | Restore-OfficeBrowserBookmark -Profile $target -Mode Replace -Confirm:$false
```


### EXAMPLE 3
```powershell
$target = Get-OfficeBrowserProfile -Browser Firefox | Where-Object IsDefault
$result = Get-OfficeBrowserBookmark -Path ./bookmarks.html |
    Restore-OfficeBrowserBookmark -Profile $target -ImportFilePath ./firefox-import.html
$result.NextStep
```


## PARAMETERS

### -Document
Bookmarks from Get-OfficeBrowserBookmark, from any browser, file or backup. Combine several sets with Merge-OfficeBrowserBookmark.

```yaml
Type: BrowserBookmarks
Parameter Sets: Restore, Plan
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -FailOnLoss
Refuse the restore when the browser can't hold everything, before anything is written.

```yaml
Type: SwitchParameter
Parameter Sets: Restore, Plan
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImportFilePath
Where to write the file for the browser's own import, when the profile isn't written directly: .html, or .jsonlz4 or .json to replace Firefox bookmarks.

```yaml
Type: String
Parameter Sets: Restore, Plan
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Mode
Merge adds what the profile doesn't have. Replace also removes the other bookmarks of a Chromium profile, except those
the browser keeps for a signed-in account. For Firefox it makes a .jsonlz4 or .json file whose restore
deletes the bookmarks Firefox has. An .html import file only ever adds: keep the browser's bookmarks after Merge, because the
file may not have them. Delete them only for a file made with Replace, and after exporting a backup.

```yaml
Type: BrowserRestoreMode
Parameter Sets: Restore, Plan
Aliases: None
Possible values: Merge, Replace

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing import file.

```yaml
Type: SwitchParameter
Parameter Sets: Restore, Plan
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PlanOnly
Return the plan and write nothing. Its Changes list what would be added and removed.

```yaml
Type: SwitchParameter
Parameter Sets: Plan
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Profile
The profile the bookmarks go to, from Get-OfficeBrowserProfile.

```yaml
Type: BrowserProfile
Parameter Sets: Restore, Plan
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

- `OfficeIMO.BrowserData.BrowserBookmarks`

## OUTPUTS

- `OfficeIMO.BrowserData.BrowserRestoreReport`
- `OfficeIMO.BrowserData.BrowserRestorePlan`

## RELATED LINKS

- None
