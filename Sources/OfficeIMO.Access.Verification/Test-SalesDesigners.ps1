# Only the explicit supervised run uses Access. Open existing, named objects
# in Design view, never forms in Form view or reports in Print Preview.
function Test-SalesDesignState($Designer, $Name, [bool]$Edited) {
    $event = '[Event Procedure]'
    $tabs = @{
        CustomerEditor = 'CompanyText','CityText'
        OrderEditor = 'CustomerKey','EmployeeKey','StatusText','Review'
        LineEditor = 'ProductKey','Quantity','PriceText'
    }
    if ($tabs.ContainsKey($Name)) {
        $view = if ($Name -eq 'LineEditor') { 1 } else { 0 }
        if ($Designer.DefaultView -ne $view) { throw "Changed default view on $Name." }
        $names = $tabs[$Name]
        for ($i = 0; $i -lt $names.Count; $i++) {
            if ($Designer.Controls.Item($names[$i]).TabIndex -ne $i) { throw "Changed tab order on $Name." }
        }
    }
    switch ($Name) {
        'CustomerEditor' {
            if ($Designer.OnOpen -cne $event -or $Designer.Controls.Item('CompanyText').BeforeUpdate -cne $event -or
                $Designer.Controls.Item('CityText').AfterUpdate -cne $event) { throw 'CustomerEditor lost a procedure binding.' }
        }
        'OrderEditor' {
            $button = $Designer.Controls.Item('Review')
            $click = if ($Edited) { '' } else { 'ReviewOrder' }
            $double = if ($Edited) { 'ReviewOrder' } else { '' }
            if ([string]$button.OnClick -cne $click -or [string]$button.OnDblClick -cne $double) {
                throw 'OrderEditor lost the ReviewOrder binding.'
            }
        }
        'LineEditor' {
            if ($Designer.Controls.Item('ProductKey').ControlSource -cne 'ProductId') { throw 'Changed product lookup binding.' }
        }
        'Invoice' {
            if ($Designer.GroupLevel(0).ControlSource -cne 'OrderId') { throw 'Invoice grouping changed.' }
        }
        'MonthlySales' {
            if ($Designer.GroupLevel(0).ControlSource -cne 'SalesMonth') { throw 'MonthlySales grouping changed.' }
        }
        'CustomerDirectory' {
            if ($Designer.GroupLevel(0).ControlSource -cne 'Company' -or
                $Designer.Controls.Item('ActiveCustomer').ControlType -ne 106 -or
                $Designer.Controls.Item('ActiveCustomer').ControlSource -cne 'Active') {
                throw 'CustomerDirectory order or check box changed.'
            }
        }
        'SalesCover' {
            $count = if ($Edited) { 'PricedCount' } else { 'OrderCount' }
            if ($Designer.OnOpen -cne $event -or $Designer.GroupLevel(0).ControlSource -cne 'PricedCount' -or
                $Designer.GroupLevel(1).ControlSource -cne 'Revenue' -or
                $Designer.Controls.Item('OrderTally').ControlSource -cne $count) { throw 'SalesCover bindings changed.' }
        }
        default { throw "Unexpected Sales designer $Name." }
    }
}

function Test-SalesDesignerResave($Application, $Directory, $Output, $Files, $Probe) {
    $ErrorActionPreference = 'Stop'
    if ($Output -notmatch '^[A-Za-z]:[\\/]' -or (Test-Path -LiteralPath $Output)) {
        throw 'Use a fresh local designer output directory.'
    }
    $folder = (New-Item -ItemType Directory -Path $Output).FullName
    $sources = [ordered]@{
        CustomerEditor = 'Customers'; OrderEditor = 'Orders'; LineEditor = 'OrderLines'
        Invoice = 'InvoiceLines'; MonthlySales = 'Orders'; CustomerDirectory = 'Customers'; SalesCover = 'MonthlyRevenue'
    }
    $records = foreach ($file in 'Sales.mdb','Sales.accdb','EditedSales.mdb','EditedSales.accdb') {
        $entry = @($Files | Where-Object File -CEQ $file)
        $path = Join-Path $Directory $file
        if ($entry.Count -ne 1 -or $entry[0].Sha256 -cne (Get-FileHash -LiteralPath $path).Hash) {
            throw "Missing or changed Sales source $file."
        }
        $copy = Join-Path $folder $file
        [IO.File]::Copy($path, $copy)
        $exports = foreach ($phase in 'original','reopened') {
            if ([int]$Application.AutomationSecurity -ne 3 -or ![IO.File]::Exists($copy) -or
                ($phase -eq 'original' -and (Get-FileHash -LiteralPath $copy).Hash -cne $entry[0].Sha256)) {
                throw "Cannot verify isolated designer copy $file."
            }
            $Application.OpenCurrentDatabase($copy, $true)
            try {
                if ($Application.CurrentProject.FullName -ine $copy) { throw "Unexpected active database for $file." }
                foreach ($name in $sources.Keys) {
                    $kind = if ($name.EndsWith('Editor')) { 2 } else { 3 }
                    $export = Join-Path $folder "$file-$phase-$name.txt"
                    $Application.SaveAsText($kind, $name, $export)
                    if ((Get-Item -LiteralPath $export).Length -lt 10) { throw "Missing export for $name." }
                    $designer = $null
                    # acDesign = 1 for both forms and reports. The object already has a name.
                    if ($kind -eq 2) { $Application.DoCmd.OpenForm($name, 1) }
                    else { $Application.DoCmd.OpenReport($name, 1) }
                    try {
                        if ($kind -eq 2) { $designer = $Application.Forms.Item($name) }
                        else { $designer = $Application.Reports.Item($name) }
                        if ($designer.Name -cne $name -or $designer.RecordSource -cne $sources[$name]) {
                            throw "Unexpected $name record source in $file."
                        }
                        Test-SalesDesignState $designer $name ($file.StartsWith('Edited'))
                        $caption = "Verified $name"
                        if ($phase -eq 'original') {
                            $designer.Caption = $caption
                            $Application.DoCmd.Save($kind, $name)
                        } elseif ($designer.Caption -cne $caption) { throw "Missing caption edit on $name in $file." }
                        [pscustomobject]@{
                            Phase = $phase; Designer = $name; Source = $designer.RecordSource
                            ExportSha256 = (Get-FileHash -LiteralPath $export).Hash
                        }
                    } finally {
                        $Application.DoCmd.Close($kind, $name, 2)
                        if ($null -ne $designer -and [Runtime.InteropServices.Marshal]::IsComObject($designer)) {
                            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($designer)
                        }
                    }
                }
            } finally { $Application.CloseCurrentDatabase() }
        }
        if ($exports.Count -ne 14 -or (Get-FileHash -LiteralPath $path).Hash -cne $entry[0].Sha256) {
            throw "Incomplete designer verification or changed source $file."
        }
        dotnet $Probe --verify-sales-resave $path $copy | Out-Host
        if ($LASTEXITCODE) { throw "OfficeIMO failed to verify the resaved $file." }
        [pscustomobject]@{
            File = $file; SourceSha256 = $entry[0].Sha256; SavedSha256 = (Get-FileHash -LiteralPath $copy).Hash
            Exports = $exports
        }
    }
    [pscustomobject]@{
        AccessVersion = $Application.Version; AutomationSecurity = $Application.AutomationSecurity; Files = $records
    } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $folder 'designers.json') -Encoding UTF8
}
