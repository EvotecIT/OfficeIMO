# Use only the synthetic two-query database created by Test-NativeQueries.ps1.
function Test-QueryNavigation($Application, $Dao, $Probe, $Added, $Root) {
    $extension = [IO.Path]::GetExtension($Added)
    $source = Join-Path $Root "custom$extension"
    $output = Join-Path $Root "navigation$extension"
    Copy-Item -LiteralPath $Added -Destination $source
    $Application.OpenCurrentDatabase($source, $true)
    try {
        $Application.ExportNavigationPane("$source.xml")
        [xml]$xml = Get-Content -LiteralPath "$source.xml" -Raw
        $data = $xml.root.dataroot
        $custom = $data.SelectSingleNode("MSysNavPaneGroupCategories[Type=4]/MSysNavPaneGroups[Flags=0]")
        $default = $data.SelectSingleNode("MSysNavPaneGroupCategories[Type=0]/MSysNavPaneGroups[Object_x0020_Type_x0020_Group=1]")
        $objects = $data.SelectNodes('MSysNavPaneObjectIDs[Type=5]')
        if (!$custom -or !$default -or $objects.Count -ne 2) { throw 'Unexpected source navigation pane.' }
        $i = 0
        foreach ($name in 'LookupItem','AddedLookup') {
            $id = $data.SelectSingleNode("MSysNavPaneObjectIDs[Name='$name']").Id
            $link = $data.SelectSingleNode("MSysNavPaneGroupToObjects[GroupID=$($default.Id) and ObjectID=$id]").CloneNode($true)
            $link.Id = [string](20 + $i)
            $link.GroupID = $custom.Id
            $link.Position = [string]$i
            if ($name -eq 'AddedLookup') {
                $alias = $xml.CreateElement('Name')
                $alias.InnerText = 'Customer shortcut'
                [void]$link.InsertBefore($alias, $link.SelectSingleNode('ObjectID'))
            }
            [void]$data.InsertBefore($link, $data.SelectSingleNode('MSysNavPaneObjectIDs'))
            $i++
        }
        $xml.Save("$source.input.xml")
        $Application.ImportNavigationPane("$source.input.xml", $false)
        $Application.ExportNavigationPane("$source.imported.xml")
    } finally { $Application.CloseCurrentDatabase() }

    [xml]$before = Get-Content -LiteralPath "$source.imported.xml" -Raw
    $pane = $before.root.dataroot
    $retained = $pane.SelectSingleNode("MSysNavPaneObjectIDs[Name='AddedLookup']").Id
    $deleted = $pane.SelectSingleNode("MSysNavPaneObjectIDs[Name='LookupItem']").Id
    $shortcut = $pane.SelectSingleNode("MSysNavPaneGroupToObjects[Name='Customer shortcut']")
    if (!$shortcut -or $shortcut.ObjectID -ne $retained -or
        $pane.SelectNodes("MSysNavPaneGroupToObjects[ObjectID=$deleted]").Count -ne 2) {
        throw 'Access did not import both query shortcuts.'
    }
    dotnet $Probe --edit-navigation $source $output
    if ($LASTEXITCODE) { throw 'Editing a custom navigation pane failed.' }
    Save-AccessQueryDesign $Application $output @('RenamedLookup','CustomerIds')
    $Application.OpenCurrentDatabase($output, $true)
    try { $Application.ExportNavigationPane("$output.xml") } finally { $Application.CloseCurrentDatabase() }
    [xml]$after = Get-Content -LiteralPath "$output.xml" -Raw
    $pane = $after.root.dataroot
    $default = $pane.SelectSingleNode("MSysNavPaneGroupCategories[Type=0]/MSysNavPaneGroups[Object_x0020_Type_x0020_Group=1]")
    $newId = $pane.SelectSingleNode("MSysNavPaneObjectIDs[Name='CustomerIds']").Id
    if ($pane.SelectSingleNode("MSysNavPaneObjectIDs[Name='RenamedLookup']").Id -ne $retained -or
        $pane.SelectNodes("MSysNavPaneObjectIDs[Id=$deleted]").Count -ne 0 -or
        $pane.SelectNodes("MSysNavPaneGroupToObjects[ObjectID=$deleted]").Count -ne 0 -or
        $pane.SelectNodes("MSysNavPaneGroupToObjects[GroupID=$($default.Id) and ObjectID=$newId]").Count -ne 1 -or
        $pane.SelectNodes("MSysNavPaneGroupToObjects[GroupID=$($default.Id) and ObjectID=$retained]").Count -ne 1 -or
        $pane.SelectSingleNode("MSysNavPaneGroupToObjects[Name='Customer shortcut']").OuterXml -cne $shortcut.OuterXml) {
        throw 'Access navigation membership or alias changed unexpectedly.'
    }
    $db = $Dao.OpenDatabase($output, $false, $true)
    try {
        if ($db.QueryDefs.Count -ne 2 -or $db.QueryDefs.Item('RenamedLookup').Parameters.Item(0).Name -cne 'CustomerKey' -or
            ($db.QueryDefs.Item('CustomerIds').SQL -replace '\s+', ' ').Trim() -cne 'SELECT [Customers].[CustomerId] FROM Customers;') {
            throw 'Unexpected saved query definitions after navigation edits.'
        }
    } finally { $db.Close() }
    [ordered]@{
        source = (Get-FileHash -LiteralPath $source).Hash
        output = (Get-FileHash -LiteralPath $output).Hash
        pane = (Get-FileHash -LiteralPath "$output.xml").Hash
    }
}
