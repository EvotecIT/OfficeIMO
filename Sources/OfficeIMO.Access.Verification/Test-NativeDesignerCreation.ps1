param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory,
    [switch] $NewApplication
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Independent designer verification needs Windows Access and DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic designer evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
function Test-ApplicationData([string] $File) {
    $engine = New-Object -ComObject DAO.DBEngine.120
    try {
        $database = Open-AccessFixture $engine $File
        try {
            $relation = $database.Relations.Item('GroupBatches')
            if ($relation.Table -cne 'Groups' -or $relation.ForeignTable -cne 'Batches' -or
                $relation.Fields.Item(0).Name -cne 'Id' -or $relation.Fields.Item(0).ForeignName -cne 'GroupId') {
                throw 'The relationship no longer points to the authored fields.'
            }
            $query = $database.QueryDefs.Item('StockByBatch')
            try {
                if ($query.Parameters.Count -ne 1 -or $query.Parameters.Item(0).Name -cne 'MatchId' -or
                    $query.Parameters.Item(0).Type -ne 4 -or !$query.SQL.Contains('[Batches].[BatchId] = [MatchId]')) {
                    throw 'The saved parameter query changed.'
                }
            } finally { $query.Close() }
            foreach ($name in 'CombinedItems','UniqueItems') {
                $query = $database.QueryDefs.Item($name)
                try {
                    $operator = if ($name -eq 'CombinedItems') { 'UNION ALL' } else { 'UNION' }
                    $expected = "SELECT [Batches].[Item], [Batches].[BatchId] FROM [Batches] $operator SELECT [Archive].[Description], [Archive].[ArchiveId] FROM [Archive];"
                    if (($query.SQL -replace '\s+', ' ').Trim() -cne $expected) { throw "Unexpected UNION definition $($query.SQL)" }
                } finally { $query.Close() }
            }
            $rows = $database.OpenRecordset('Batches',1)
            try {
                if ($rows.RecordCount -ne 1 -or $rows.Fields.Item('BatchId').Value -ne 11 -or
                    $rows.Fields.Item('InStock').Value -ne $true -or
                    $rows.Fields.Item('Cost').Value -ne [decimal]1.1234 -or
                    $rows.Fields.Item('ReceivedOn').Value -ne [DateTime]::new(2024,1,31) -or
                    $rows.Fields.Item('Item').Value -cne 'Pear' -or $rows.Fields.Item('Units').Value -ne 12) {
                    throw 'Authored table data changed.'
                }
            } finally { $rows.Close() }
        } finally { $database.Close() }
    } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }
}
foreach ($extension in 'mdb','accdb') {
    $inputPath = Join-Path $PSScriptRoot "../OfficeIMO.Access.Tests/Fixtures/DesktopOracle/Batches.$extension"
    $path = Join-Path $root "bound.$extension"
    if ($NewApplication) {
        dotnet $probe --new-application $extension $path
    } else {
        dotnet $probe --create-designers $inputPath $path
    }
    if ($LASTEXITCODE) { throw 'Designer creation failed.' }
    if ($NewApplication) { Test-ApplicationData $path }
    $hash = (Get-FileHash -LiteralPath $path).Hash
    $app = $null
    try {
        $app = New-Object -ComObject Access.Application
        $app.AutomationSecurity = 3
        if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not disable active content.' }
        foreach ($phase in 'initial','edited','reopened') {
            $app.OpenCurrentDatabase($path, $true)
            try {
                $macro = Join-Path $root "$extension-$phase-macro.txt"
                $app.SaveAsText(4,'StopReview',$macro)
                if ((Get-Content -LiteralPath $macro -Raw) -notmatch 'Action ="StopMacro"') { throw 'Macro definition changed.' }
                if ($NewApplication) {
                    foreach ($kind in 2,3) {
                        $name = if ($kind -eq 2) { 'CombinedForm' } else { 'UniqueReport' }
                        $source = if ($kind -eq 2) { 'CombinedItems' } else { 'UniqueItems' }
                        $sourceFile = Join-Path $root "$extension-$phase-$name.txt"
                        $app.SaveAsText($kind, $name, $sourceFile)
                        $sourceText = Get-Content -LiteralPath $sourceFile -Raw
                        $receiver = if ($kind -eq 2) { 'Form' } else { 'Report' }
                        $stubs = @("$($receiver)_Open(Cancel As Integer)", "$($receiver)_Load()", "$($receiver)_Current()", "$($receiver)_Close()")
                        if ($kind -eq 2) {
                            $stubs += 'Form_BeforeUpdate(Cancel As Integer)','Form_AfterUpdate()',
                                'ItemName_BeforeUpdate(Cancel As Integer)','ItemName_AfterUpdate()',
                                'ItemName_Change()','ItemName_DblClick(Cancel As Integer)'
                        }
                        foreach ($stub in $stubs) {
                            if (!$sourceText.Contains("Private Sub $stub")) { throw "Missing $stub on $name in $phase." }
                        }
                        $hostObject = $null
                        if ($kind -eq 2) { $app.DoCmd.OpenForm($name,1) } else { $app.DoCmd.OpenReport($name,1) }
                        try {
                            if ($kind -eq 2) { $hostObject = $app.Forms.Item($name) } else { $hostObject = $app.Reports.Item($name) }
                            foreach ($property in 'OnOpen','OnLoad','OnCurrent','OnClose') {
                                if ($hostObject.Properties.Item($property).Value -cne '[Event Procedure]') { throw "Missing $property on $name." }
                            }
                            if ($kind -eq 2) {
                                if ($hostObject.BeforeUpdate -cne '[Event Procedure]' -or $hostObject.AfterUpdate -cne '[Event Procedure]') {
                                    throw "Missing form update procedures in $phase."
                                }
                                foreach ($property in 'BeforeUpdate','AfterUpdate','OnChange','OnDblClick') {
                                    if ($hostObject.Controls.Item('ItemName').Properties.Item($property).Value -cne '[Event Procedure]') {
                                        throw "Missing $property on ItemName in $phase."
                                    }
                                }
                            }
                            if ($hostObject.Controls.Item('StatusNote').Caption -cne 'Archive') { throw "Missing layout edit in $phase." }
                            if ($hostObject.RecordSource -cne $source -or $hostObject.Controls.Item('ItemName').ControlSource -cne 'Item') {
                                throw "Unexpected UNION binding on $name in $phase."
                            }
                            if ($kind -eq 3 -and ($hostObject.GroupLevel(0).ControlSource -cne 'BatchId' -or
                                $hostObject.Controls.Item('BatchNumber').ControlSource -cne 'BatchId')) {
                                throw "Unexpected UNION report ordering in $phase."
                            }
                            if ($phase -ne 'reopened') { $app.DoCmd.Save($kind,$name) }
                        } finally {
                            $app.DoCmd.Close($kind,$name,2)
                            if ($null -ne $hostObject) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($hostObject) }
                        }
                    }
                    $plain = Join-Path $root "$extension-$phase-PlainReport.txt"
                    $app.SaveAsText(3, 'PlainReport', $plain)
                    $definition = Get-Content -LiteralPath $plain -Raw
                    if ($definition -match 'DropPage|DropGroup|Begin (GroupLevel|GroupHeader|GroupFooter|PageHeader|PageFooter)' -or
                        $definition -notmatch 'Name ="KeptItem"') { throw "Unexpected sections on PlainReport in $phase." }
                    $app.DoCmd.OpenReport('PlainReport', 1)
                    try {
                        if ($app.Reports.Item('PlainReport').RecordSource -cne 'ItemList' -or
                            $app.Reports.Item('PlainReport').Controls.Item('Available').ControlType -ne 106 -or
                            $app.Reports.Item('PlainReport').Controls.Item('Available').ControlSource -cne 'InStock' -or
                            $app.Reports.Item('PlainReport').Controls.Item('DueDate').ControlSource -cne '=Format(DateAdd("m",1,[ReceivedOn]),"yyyy-mm-dd")' -or
                            $app.Reports.Item('PlainReport').Controls.Item('KeptItem').ControlSource -cne 'Item') {
                            throw "PlainReport field changed in $phase."
                        }
                        if ($phase -ne 'reopened') { $app.DoCmd.Save(3,'PlainReport') }
                    } finally { $app.DoCmd.Close(3,'PlainReport',2) }
                }
                foreach ($kind in 2,3) {
                    $name = if ($kind -eq 2) { 'DirectoryForm' } else { 'DirectoryReport' }
                    $export = Join-Path $root "$extension-$phase-$name.txt"
                    $app.SaveAsText($kind, $name, $export)
                    if ($NewApplication -and (Get-Content -LiteralPath $export -Raw) -match 'TemporaryLabel|TemporaryButton|DropHeader') {
                        throw "Removed controls survived on $name in $phase."
                    }
                    if ($kind -eq 2) {
                        $text = Get-Content -LiteralPath $export -Raw
                        if (!$text.Contains('Private Sub Title_Click()') -or !$text.Contains('Inert fixture')) { throw 'Code-behind was lost.' }
                    }
                    if ($kind -eq 2) {
                        $app.DoCmd.OpenForm($name,1)
                        $obj = $app.Forms.Item($name)
                    } else {
                        $app.DoCmd.OpenReport($name,1)
                        $obj = $app.Reports.Item($name)
                    }
                    try {
                        if ($NewApplication) {
                            if ($kind -eq 3 -and ($obj.Controls.Item('ReportNote').Caption -cne 'Inventory detail' -or
                                $obj.Section(1).Controls.Item('ReportTitle').Caption -cne 'Listing' -or
                                $obj.Section(2).Controls.Item('ReportEnd').Caption -cne 'End' -or
                                $obj.Controls.Item('Heading').OnClick -cne '[Event Procedure]' -or
                                (Get-Content -LiteralPath $export -Raw) -notmatch 'Private Sub Heading_Click\(\)')) {
                                throw "Report class or added control was lost in $phase."
                            }
                            $inputEvents = @('OnKeyDown','OnKeyUp','OnKeyPress','OnMouseDown','OnMouseUp','OnMouseMove')
                            $events = $inputEvents + @('OnLoad','OnClose','OnCurrent','OnActivate','OnDeactivate','OnResize','OnError')
                            if ($kind -eq 2) { $events += 'BeforeInsert','OnDelete' }
                            if ($extension -eq 'accdb') {
                                $events += 'OnUnload','OnFilter','OnApplyFilter'
                                if ($kind -eq 2) {
                                    $events += 'AfterInsert','OnDirty','OnUndo'
                                    foreach ($eventName in 'OnDirty','OnUndo') {
                                        if ($obj.Controls.Item('ItemText').Properties.Item($eventName).Value -cne 'StopReview') { throw "Missing $eventName on ItemText." }
                                    }
                                } else { $events += 'OnNoData','OnPage' }
                            }
                            foreach ($eventName in $events) {
                                if ($obj.Properties.Item($eventName).Value -cne 'StopReview') { throw "Unexpected $eventName on $name in $phase." }
                            }
                            if ($kind -eq 2) {
                                if ($obj.Controls.Item('Received').ControlSource -cne 'ReceivedOn' -or
                                    $obj.Controls.Item('CostText').ControlSource -cne 'Cost') { throw "Incorrect field bindings in $phase." }
                                if ($obj.Controls.Item('ClassNote').Caption -cne 'Inventory record') { throw "Missing code-behind layout change in $phase." }
                                if ($obj.BeforeUpdate -cne 'StopReview' -or $obj.AfterUpdate -cne 'StopReview' -or
                                    $obj.Controls.Item('Title').OnDblClick -cne 'StopReview' -or
                                    $obj.Controls.Item('Available').BeforeUpdate -cne 'StopReview' -or
                                    $obj.Controls.Item('ItemText').BeforeUpdate -cne 'StopReview' -or
                                    $obj.Controls.Item('ItemText').OnChange -cne 'StopReview') {
                                    throw "Unexpected update, change or double-click binding in $phase."
                                }
                                foreach ($eventName in 'OnMouseDown','OnMouseUp','OnMouseMove') {
                                    if ($obj.Controls.Item('Title').Properties.Item($eventName).Value -cne 'StopReview') { throw "Missing $eventName on Title." }
                                }
                                foreach ($control in 'Done','Available','ItemText') {
                                    foreach ($eventName in ($inputEvents + @('OnEnter','OnExit','OnGotFocus','OnLostFocus','OnDblClick'))) {
                                        if ($obj.Controls.Item($control).Properties.Item($eventName).Value -cne 'StopReview') {
                                            throw "Unexpected $eventName on $control in $phase."
                                        }
                                    }
                                }
                            }
                        }
                        if ($obj.Name -cne $name -or $obj.RecordSource -cne 'Batches') { throw "Unexpected source on $name." }
                        if ($kind -eq 2) {
                            if ($NewApplication) {
                                if ($obj.Section(1).Height -ne 600 -or $obj.Section(2).Height -ne 630 -or
                                    $obj.Section(1).Controls.Item('FormTitle').Caption -cne 'Inventory' -or
                                    $obj.Section(1).Controls.Item('FormTitle').Left -ne 180 -or
                                    $obj.Section(1).Controls.Item('CurrentItem').ControlSource -cne 'Item' -or
                                    $obj.Section(2).Controls.Item('FormTotal').ControlSource -cne '=Sum([Units])' -or
                                    $obj.Section(2).Controls.Item('FormDone').Caption -cne 'Close' -or
                                    $obj.Section(2).Controls.Item('FormDone').OnClick -cne 'StopReview') {
                                    throw "Unexpected form sections in $phase."
                                }
                                if ($obj.DefaultView -ne 0) { throw "Expected a single form in $phase." }
                                $box = $obj.Controls.Item('Available')
                                try {
                                    if ($box.ControlType -ne 106 -or $box.ControlSource -cne 'InStock' -or
                                        $box.Left -ne 4800 -or $box.Top -ne 660 -or $box.Width -ne 315 -or $box.Height -ne 315 -or
                                        $box.OnClick -cne 'StopReview' -or $box.AfterUpdate -cne 'StopReview') {
                                        throw "Unexpected check box in $phase."
                                    }
                                } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($box) }
                            }
                            if ($NewApplication -and $obj.Controls.Item('UnitPair').ControlSource -cne '=[Units]*2') { throw "Unexpected calculation in $phase." }
                            if ($obj.Caption -cne 'Customer directory' -or $obj.Width -ne 6900 -or $obj.Section(0).Height -ne 1320 -or
                                $obj.Controls.Item('Title').Caption -cne 'Item name' -or $obj.Controls.Item('ItemText').ControlSource -cne 'Item' -or
                                $obj.Controls.Item('ItemText').Left -ne 1500 -or $obj.Controls.Item('ItemText').Top -ne 170 -or
                                $obj.Controls.Item('ItemText').Width -ne 2600 -or $obj.Controls.Item('ItemText').Height -ne 380 -or
                                $obj.Controls.Item('Done').Caption -cne 'Complete' -or
                                $obj.Controls.Item('Done').OnClick -cne 'StopReview' -or
                                $obj.Controls.Item('Title').OnClick -cne '[Event Procedure]' -or
                                $obj.Controls.Item('ItemText').AfterUpdate -cne 'StopReview' -or
                                $obj.Controls.Item('Done').ControlType -ne 104) { throw "Unexpected form in $phase." }
                        } else {
                            if ($NewApplication -and ($obj.GroupLevel(0).ControlSource -cne 'GroupId' -or
                                $obj.Section(3).Height -ne 540 -or $obj.Section(4).Height -ne 420 -or
                                $obj.Section(3).Controls.Item('PageTitle').Caption -cne 'Batch summary' -or
                                $obj.Section(4).Controls.Item('PageNote').Caption -cne 'Internal' -or
                                $obj.Section(4).Controls.Item('PageNote').Left -ne 170 -or
                                !$obj.GroupLevel(0).GroupFooter -or $obj.Section(6).Height -ne 450 -or
                                $obj.Section(6).Controls.Item('GroupTotal').ControlSource -cne '=Sum([Units])' -or
                                $obj.Section(6).Controls.Item('Weighted').ControlSource -cne '=Sum([Units]*[GroupId])' -or
                                $obj.Section(6).Controls.Item('GroupEnd').Caption -cne 'End of batch' -or
                                $obj.Section(6).Controls.Item('GroupEnd').Top -ne 30 -or
                                !$obj.GroupLevel(0).GroupHeader -or $obj.Section(5).Height -ne 600 -or
                                $obj.Section(5).Controls.Item('GroupNumber').Top -ne 30 -or
                                $obj.Section(5).Controls.Item('GroupNumber').ControlSource -cne 'GroupId' )) {
                                throw "Unexpected grouping in $phase."
                            }
                            if ($obj.Caption -cne 'Directory summary' -or $obj.OnOpen -cne 'StopReview' -or $obj.Width -ne 7800 -or $obj.Section(0).Height -ne 1650 -or
                                $obj.Controls.Item('Heading').Caption -cne 'Item' -or $obj.Controls.Item('ReportItem').ControlSource -cne 'Units' -or
                                $obj.Controls.Item('ReportItem').Left -ne 1700 -or $obj.Controls.Item('ReportItem').Top -ne 250 -or
                                $obj.Controls.Item('ReportItem').Width -ne 3200 -or $obj.Controls.Item('ReportItem').Height -ne 420) { throw "Unexpected report in $phase." }
                        }
                        if ($phase -eq 'edited') {
                            $obj.Controls.Item(0).Tag = 'NativeEdit'
                        } elseif ($phase -eq 'reopened' -and $obj.Controls.Item(0).Tag -cne 'NativeEdit') {
                            throw "The second native edit on $name did not survive."
                        }
                        if ($phase -ne 'reopened') { $app.DoCmd.Save($kind,$name) }
                    } finally {
                        $app.DoCmd.Close($kind,$name,2)
                        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
                    }
                }
            } finally { $app.CloseCurrentDatabase() }
        }
        if ($NewApplication) { Test-ApplicationData $path }
        if ($NewApplication) { dotnet $probe --verify-new-application $path }
        else { dotnet $probe --verify-created-designers $path }
        if ($LASTEXITCODE) { throw 'Reading Access-resaved definitions failed.' }
        [ordered]@{
            accessVersion = $app.Version
            newApplication = [bool]$NewApplication
            macroAutomationSecurity = $app.AutomationSecurity
            writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
            nativeSha256 = $hash
            resavedSha256 = (Get-FileHash -LiteralPath $path).Hash
        } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root "created-$extension.json") -Encoding utf8
    } finally {
        if ($app) {
            $app.Quit(2)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        }
    }
}
