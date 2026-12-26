# Every profile here is made up and lives in $TestDrive. No test may use -Browser with a browser that has a
# default folder on the machine, because that would read the profile of the person who runs the tests.
BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop

    function New-ChromiumProfile([string] $Path, [Collections.IDictionary] $Bookmarks, [switch] $History) {
        $folder = New-Item -ItemType Directory -Force -Path $Path
        [IO.File]::WriteAllText((Join-Path $folder.Parent.FullName 'Local State'),
            '{"profile":{"info_cache":{"Default":{"name":"Home","user_name":"someone@example.com"},"Profile 1":{"name":"Work"}},"last_used":"Default"}}')
        $items = @(foreach ($title in $Bookmarks.Keys) { @{ type = 'url'; name = $title; url = $Bookmarks[$title] } })
        $roots = @{
            bookmark_bar = @{ type = 'folder'; name = 'Bookmarks bar'; children = $items }
            other = @{ type = 'folder'; name = 'Other bookmarks'; children = @() }
            synced = @{ type = 'folder'; name = 'Mobile bookmarks'; children = @() }
        }
        [IO.File]::WriteAllText((Join-Path $folder.FullName 'Bookmarks'), (@{ version = 1; roots = $roots } | ConvertTo-Json -Depth 8))
        if ($History) {
            [IO.File]::WriteAllBytes((Join-Path $folder.FullName 'History'),
                [Convert]::FromBase64String([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Assets/SyntheticBrowserHistory.db.b64'))))
        }
    }

    $oldPc = Join-Path $TestDrive 'OldPC/Google/Chrome/User Data'
    New-ChromiumProfile (Join-Path $oldPc 'Default') ([ordered]@{ Intranet = 'https://intranet.example.com/'; Travel = 'https://travel.example.org/' }) -History
    New-ChromiumProfile (Join-Path $oldPc 'Profile 1') ([ordered]@{ Invoices = 'https://invoices.example.net/'; Intranet = 'https://INTRANET.example.com' })
}

Describe 'Browser profiles' {
    It 'lists the profiles of a wildcard, a literal folder and a piped folder without the account' {
        $profiles = @(Get-OfficeBrowserProfile -Path (Join-Path $TestDrive '*/Google/Chrome/User Data') -ErrorAction Stop)
        $profiles.Name -join ',' | Should -Be 'Home,Work'
        $profiles.Browser | Select-Object -Unique | Should -Be 'Chrome'
        ($profiles | Where-Object IsDefault).Name | Should -Be 'Home'
        ($profiles | Format-List * | Out-String) | Should -Not -Match 'someone@'
        (Get-Item -LiteralPath (Join-Path $oldPc 'Profile 1') | Get-OfficeBrowserProfile).Name | Should -Be 'Work'
    }

    It 'warns about a folder without a profile and goes on after a missing one' {
        $empty = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'empty')
        $found = Get-OfficeBrowserProfile -LiteralPath $empty.FullName, (Join-Path $TestDrive 'missing'), (Join-Path $oldPc 'Default') -WarningVariable warnings -WarningAction SilentlyContinue -ErrorVariable failures -ErrorAction SilentlyContinue
        $found.Name | Should -Be 'Home'
        "$warnings" | Should -Match 'no known browser profile'
        $failures.Count | Should -Be 1
    }

    It 'says when a browser has no folder on this system' -Skip:($IsMacOS -eq $true) {
        # Safari has a folder only on macOS, so this reads nothing.
        { Get-OfficeBrowserProfile -Browser Safari -ErrorAction Stop } | Should -Throw '*Safari has no known folder*'
    }
}

Describe 'Browser bookmarks' {
    It 'reads, edits, merges and exports without changing the source' {
        $before = [IO.File]::ReadAllText((Join-Path $oldPc 'Default/Bookmarks'))
        $sets = @(Get-OfficeBrowserProfile -LiteralPath $oldPc | Get-OfficeBrowserBookmark)
        $sets.Count | Should -Be 2
        $merged = $sets | Merge-OfficeBrowserBookmark
        [object]::ReferenceEquals($merged, $sets[0]) | Should -BeTrue
        $merged.GetBookmarks().Title -join ',' | Should -Be 'Intranet,Travel,Invoices'

        $null = $merged.Toolbar.AddFolder('Work').AddBookmark('Wiki', 'https://wiki.example.com/')
        $merged.GetBookmarks() | Where-Object Title -eq 'Travel' | ForEach-Object { $null = $_.Parent.Remove($_) }
        $html = Join-Path $TestDrive 'out.html'
        $merged | Export-OfficeBrowserBookmark -Path $html -WarningAction SilentlyContinue | Should -BeNullOrEmpty
        $read = Get-Item -LiteralPath $html | Get-OfficeBrowserBookmark
        ($read.GetBookmarks() | ForEach-Object { $_.FolderPath + '|' + $_.Title }) -join ',' | Should -Match 'Intranet,.*Invoices,.*/Work\|Wiki$'
        [IO.File]::ReadAllText((Join-Path $oldPc 'Default/Bookmarks')) | Should -Be $before
    }

    It 'follows the PowerShell location, -WhatIf, -NoClobber, -PassThru and -Format' {
        $bookmarks = Get-OfficeBrowserProfile -LiteralPath (Join-Path $oldPc 'Default') | Get-OfficeBrowserBookmark
        $folder = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'location')
        Push-Location -LiteralPath $folder.FullName
        try {
            $bookmarks | Export-OfficeBrowserBookmark -Path './a.html' -WhatIf
            'a.html' | Should -Not -Exist
            ($bookmarks | Export-OfficeBrowserBookmark -Path './a.json' -Format FirefoxJson -PassThru -WarningAction SilentlyContinue).FullName | Should -Be (Join-Path $folder.FullName 'a.json')
            (Get-OfficeBrowserBookmark -Path './*.json').SourceFormat | Should -Be 'FirefoxJson'
            { $bookmarks | Export-OfficeBrowserBookmark -Path './a.json' -NoClobber -ErrorAction Stop } | Should -Throw '*already exists*'
        } finally { Pop-Location }
    }

    It 'names what a format cannot hold and refuses it with -FailOnLoss' {
        $path = Join-Path $TestDrive 'tagged.json'
        $bookmarks = Get-OfficeBrowserProfile -LiteralPath (Join-Path $oldPc 'Default') | Get-OfficeBrowserBookmark
        $bookmarks.GetBookmarks()[0].Tags.Add('daily')
        $bookmarks | Export-OfficeBrowserBookmark -Path $path -Format ChromiumJson -ReportVariable report -WarningVariable warnings -WarningAction SilentlyContinue
        $report.HasLoss | Should -BeTrue
        "$warnings" | Should -Match 'without some content'
        $refused = Join-Path $TestDrive 'refused.json'
        { $bookmarks | Export-OfficeBrowserBookmark -Path $refused -Format ChromiumJson -FailOnLoss -ErrorAction Stop } | Should -Throw '*lose content*'
        $refused | Should -Not -Exist
    }

    It 'shows findings of a file as warnings and leaves the caller''s options as they were' {
        $path = Join-Path $TestDrive 'encoding.html'
        [IO.File]::WriteAllText($path, "<!DOCTYPE NETSCAPE-Bookmark-file-1><META HTTP-EQUIV=`"Content-Type`" CONTENT=`"text/html; charset=windows-1252`"><DL><p><DT><A HREF=`"https://example.com/`">Za$([char]0x017C)</A></DL>", [Text.UTF8Encoding]::new($false))
        $options = [OfficeIMO.BrowserData.BrowserBookmarksLoadOptions]::new()
        $read = Get-OfficeBrowserBookmark -LiteralPath $path -LoadOptions $options -WarningVariable warnings -WarningAction SilentlyContinue
        $read.GetBookmarks()[0].Title | Should -Be "Za$([char]0x017C)"
        "$warnings" | Should -Match 'UTF-8'
        $options.OnReport | Should -BeNullOrEmpty
        { Get-OfficeBrowserBookmark -LiteralPath $path -LoadOptions @{ MaxInputBytes = 10 } -ErrorAction Stop } | Should -Throw
    }

    It 'asks for a merge instead of keeping only one of several sets' {
        $sets = @(Get-OfficeBrowserProfile -LiteralPath $oldPc | Get-OfficeBrowserBookmark)
        $path = Join-Path $TestDrive 'several.html'
        { $sets | Export-OfficeBrowserBookmark -Path $path } | Should -Throw '*Merge-OfficeBrowserBookmark*'
        $path | Should -Not -Exist
        $target = Get-OfficeBrowserProfile -LiteralPath (Join-Path $oldPc 'Default')
        { $sets | Restore-OfficeBrowserBookmark -Profile $target -Confirm:$false } | Should -Throw '*Merge-OfficeBrowserBookmark*'
    }
}

Describe 'Browser backup and restore' {
    It 'moves the bookmarks of an old PC into a new profile' {
        $zip = Join-Path $TestDrive 'old-pc.zip'
        Get-OfficeBrowserProfile -LiteralPath $oldPc | Backup-OfficeBrowserProfile -Path $zip -WhatIf
        $zip | Should -Not -Exist
        $backup = Get-OfficeBrowserProfile -LiteralPath $oldPc | Backup-OfficeBrowserProfile -Path $zip
        $backup.FilePath | Should -Be $zip
        { Get-OfficeBrowserProfile -LiteralPath $oldPc | Backup-OfficeBrowserProfile -Path $zip -NoClobber -ErrorAction Stop } | Should -Throw
        $saved = @(Get-OfficeBrowserProfile -Path $zip)
        ($saved | ForEach-Object { '{0}:{1}:{2}' -f $_.Name, $_.BookmarkCount, $_.HasHistory }) -join ',' | Should -Be 'Home:2:False,Work:2:False'

        $newPc = Join-Path $TestDrive 'NewPC/Microsoft/Edge/User Data/Default'
        New-ChromiumProfile $newPc ([ordered]@{ Intranet = 'https://intranet.example.com/'; Local = 'https://local.example.com/' })
        $target = Get-OfficeBrowserProfile -LiteralPath $newPc
        $bookmarks = $saved | Get-OfficeBrowserBookmark | Merge-OfficeBrowserBookmark
        $original = [IO.File]::ReadAllText((Join-Path $newPc 'Bookmarks'))

        $bookmarks | Restore-OfficeBrowserBookmark -Profile $target -Mode Replace -WhatIf -WarningAction SilentlyContinue | Should -BeNullOrEmpty
        $plan = $bookmarks | Restore-OfficeBrowserBookmark -Profile $target -Mode Replace -PlanOnly -WarningAction SilentlyContinue
        $plan.Changes.Removed.Title | Should -Contain 'Local'
        [IO.File]::ReadAllText((Join-Path $newPc 'Bookmarks')) | Should -Be $original

        $result = $bookmarks | Restore-OfficeBrowserBookmark -Profile $target -Confirm:$false -WarningAction SilentlyContinue
        $result.Method | Should -Be 'WriteProfile'
        ($target | Get-OfficeBrowserBookmark).GetBookmarks().Title | Sort-Object | Should -Be @('Intranet', 'Invoices', 'Local', 'Travel')
        $result.KeptFiles.Count | Should -Be 1
        [IO.File]::ReadAllText($result.KeptFiles[0]) | Should -Match 'local.example.com'
    }

    It 'makes an import file for Firefox and never changes its profile' {
        $firefox = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'Firefox/abc.main')
        [IO.File]::WriteAllText((Join-Path $firefox.FullName 'prefs.js'), '')
        $target = Get-OfficeBrowserProfile -LiteralPath $firefox.FullName
        $bookmarks = Get-OfficeBrowserProfile -LiteralPath (Join-Path $oldPc 'Default') | Get-OfficeBrowserBookmark
        { $bookmarks | Restore-OfficeBrowserBookmark -Profile $target -Confirm:$false -WarningAction SilentlyContinue -ErrorAction Stop } | Should -Throw '*-ImportFilePath*'
        # A preview needs no path, however it was asked for.
        $preview = @{ Profile = $target; WarningAction = 'SilentlyContinue'; ErrorAction = 'Stop' }
        $bookmarks | Restore-OfficeBrowserBookmark @preview -WhatIf | Should -BeNullOrEmpty
        & { $WhatIfPreference = $true; $bookmarks | Restore-OfficeBrowserBookmark @preview } | Should -BeNullOrEmpty
        ($bookmarks | Restore-OfficeBrowserBookmark @preview -PlanOnly).Changes.Added.Count | Should -BeGreaterThan 0
        $import = Join-Path $TestDrive 'import.html'
        $result = $bookmarks | Restore-OfficeBrowserBookmark -Profile $target -ImportFilePath $import -Confirm:$false -WarningVariable warnings -WarningAction SilentlyContinue
        $result.NextStep | Should -Not -BeNullOrEmpty
        (Get-OfficeBrowserBookmark -Path $import).GetBookmarks().Count | Should -Be 2
        (Get-ChildItem -LiteralPath $firefox.FullName -Force).Name | Should -Be 'prefs.js'
        { $bookmarks | Restore-OfficeBrowserBookmark -Profile $target -ImportFilePath $import -NoClobber -Confirm:$false -WarningAction SilentlyContinue -ErrorAction Stop } | Should -Throw
    }

    It 'asks before it changes a profile' {
        $attribute = (Get-Command Restore-OfficeBrowserBookmark).ImplementingType.GetCustomAttributes([Management.Automation.CmdletAttribute], $false)[0]
        $attribute.ConfirmImpact | Should -Be 'High'
    }
}

Describe 'Browser history' {
    It 'reads visits, downloads, sites and days with the same filters, and says what is missing' {
        $source = Get-OfficeBrowserProfile -LiteralPath (Join-Path $oldPc 'Default')
        $visits = @($source | Get-OfficeBrowserHistory -WarningVariable warnings -WarningAction SilentlyContinue)
        $visits.Title -join ',' | Should -Be 'Start,News,Start'
        $visits.IsTyped -join ',' | Should -Be 'True,False,False'
        $visits[0].SourceUrl | Should -BeExactly ''
        "$warnings" | Should -Match 'no longer knows'
        $quiet = @{ WarningAction = 'SilentlyContinue' }
        ($source | Get-OfficeBrowserHistory -View Downloads @quiet).FileName | Should -Be 'report.pdf'
        ($source | Get-OfficeBrowserHistory -View Sites @quiet | ForEach-Object { "$($_.Host)=$($_.VisitCount)" }) -join ',' | Should -Be 'example.com=2,www.example.org=1'
        ($source | Get-OfficeBrowserHistory -View Days @quiet | Measure-Object VisitCount -Sum).Sum | Should -Be 3
        $filtered = @($source | Get-OfficeBrowserHistory -HostName example.com -Since '2026-02-04T00:00:00Z' -Before '2026-02-06T00:00:00Z' -RemoveQueryStrings @quiet)
        $filtered.Url | Should -Be 'https://example.com/a'
    }

    It 'exports history of a profile and of a backup that was asked to hold it' {
        $source = Get-OfficeBrowserProfile -LiteralPath (Join-Path $oldPc 'Default')
        $csv = Join-Path $TestDrive 'visits.csv'
        $source | Export-OfficeBrowserHistory -Path $csv -RemoveQueryStrings -ReportVariable report -WarningAction SilentlyContinue
        @(Import-Csv -LiteralPath $csv).Count | Should -Be 3
        [IO.File]::ReadAllText($csv) | Should -Not -Match 'secret'
        $report.HasLoss | Should -BeTrue
        $strict = Join-Path $TestDrive 'strict.csv'
        { $source | Export-OfficeBrowserHistory -Path $strict -FailOnLoss -ErrorAction Stop } | Should -Throw '*lose content*'
        $strict | Should -Not -Exist

        $zip = Join-Path $TestDrive 'history.zip'
        $null = $source | Backup-OfficeBrowserProfile -Path $zip -IncludeHistory -RemoveQueryStrings -WarningAction SilentlyContinue
        $saved = Get-OfficeBrowserProfile -Path $zip -WarningAction SilentlyContinue
        $saved.HasHistory | Should -BeTrue
        $json = Join-Path $TestDrive 'downloads.json'
        ($saved | Export-OfficeBrowserHistory -Path $json -Downloads -PassThru -WarningAction SilentlyContinue).Name | Should -Be 'downloads.json'
        $downloads = @((Get-Content -LiteralPath $json -Raw | ConvertFrom-Json).downloads)
        $downloads.Count | Should -Be 1
        $downloads[0].url | Should -Be 'https://files.example.com/report.pdf'
        ($saved | Get-OfficeBrowserHistory -WarningAction SilentlyContinue).Count | Should -Be 3
    }
}

Describe 'Browser extensions and settings' {
    BeforeAll {
        $id = 'a' * 32
        $other = 'b' * 32
        $chrome = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'Lists/Google/Chrome/User Data/Default')
        [IO.File]::WriteAllText((Join-Path $chrome 'Preferences'), (@{
            homepage = 'https://home.example/?token=secret'; safebrowsing = @{ enabled = $false }; session = @{ restore_on_startup = 77 }
            account_info = @(@{ email = 'someone@example.com' })
            extensions = @{ settings = @{
                $id = @{ location = 1; path = "$id/1.0_0"; from_webstore = $true; disable_reasons = @(1)
                    manifest = @{ name = 'Reader'; version = '1.0'; manifest_version = 3; host_permissions = @('<all_urls>') } }
                $other = 'damaged'
            } }
        } | ConvertTo-Json -Depth 8))
        $safari = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'Lists/Safari')
        [IO.File]::WriteAllText((Join-Path $safari 'Bookmarks.plist'), '')
        $lists = @($safari.FullName, $chrome.FullName | ForEach-Object { Get-OfficeBrowserProfile -LiteralPath $_ })
    }

    It 'lists extensions, warns about a damaged one and goes on after a browser without a list' {
        $extensions = @($lists | Get-OfficeBrowserExtension -WarningVariable warnings -WarningAction SilentlyContinue -ErrorVariable failures -ErrorAction SilentlyContinue)
        $extensions.Name | Should -Be 'Reader'
        $extensions[0].Source | Should -Be 'Store'
        $extensions[0].IsEnabled | Should -BeFalse
        $extensions[0].CanAccessAllSites | Should -BeTrue
        $warnings.Count | Should -Be 1
        $failures.Count | Should -Be 1
        $failures[0].FullyQualifiedErrorId | Should -Match 'browser-extensions-unreadable'
    }

    It 'reads settings without the query string and the account' {
        $settings = $lists | Get-OfficeBrowserSetting -RemoveQueryStrings -WarningVariable warnings -WarningAction SilentlyContinue -ErrorVariable failures -ErrorAction SilentlyContinue
        $settings.HomePages | Should -Be 'https://home.example/'
        $settings.IsSafeBrowsingOn | Should -BeFalse
        $settings.SavesPasswords | Should -BeNullOrEmpty
        $warnings.Count | Should -Be 1
        $failures[0].FullyQualifiedErrorId | Should -Match 'browser-settings-unreadable'
        ($settings | Format-List * | Out-String) | Should -Not -Match 'someone|secret'
    }
}

Describe 'Move browser bookmarks recipe' {
    It 'runs with its own made-up profiles' {
        # The module under test is loaded already; the recipe would import an installed one by name.
        Mock Import-Module {} -ParameterFilter { $Name -eq 'PSWriteOffice' }
        $result = & (Join-Path $PSScriptRoot '../Examples/Workflows/Recipe-MoveBrowserBookmarks.ps1') -OutputDirectory $TestDrive 3>$null
        $result.Title | Sort-Object | Should -Be @('Intranet', 'Invoices', 'Travel')
        Join-Path $TestDrive 'MoveBrowserBookmarks/bookmarks.html' | Should -Exist
    }
}
