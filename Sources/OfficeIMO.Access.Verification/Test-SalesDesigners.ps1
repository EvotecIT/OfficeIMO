# Only the explicit supervised run uses Access. Open existing, named objects
# in Design view, never forms in Form view or reports in Print Preview.
function Get-SalesModuleBodies([bool]$Edited) {
    $version = if ($Edited) { 2 } else { 1 }
    $modifier = if ($Edited) { 'ByRef ' } else { '' }
    $expected = @{
        SalesConstants = "Public Const VersionNumber As Long = $version`r`n"
        SalesItem = "Option Explicit`r`n"
        Report_SalesCover = "Private Sub Report_Open($($modifier)Cancel As Integer)`r`nEnd Sub`r`n"
        Form_CustomerEditor = "Option Explicit`r`nPrivate Sub Form_Open(ByRef Cancel As Integer)`r`nEnd Sub`r`n" +
            "Private Sub CompanyText_BeforeUpdate(ByRef Cancel As Integer)`r`nEnd Sub`r`n" +
            "Private Sub CityText_AfterUpdate()`r`nEnd Sub`r`n"
    }
    if ($Edited) { $expected.SalesItem += "Private ItemNumber As Long`r`n" }
    return $expected
}

function Get-SalesClassHeader {
    @('Attribute VB_GlobalNameSpace = False','Attribute VB_Creatable = False',
        'Attribute VB_PredeclaredId = False','Attribute VB_Exposed = False','') -join "`r`n"
}

function Test-SalesSourceExport($Path, $Name, [bool]$Edited) {
    if ((Get-Item -LiteralPath $Path).Length -lt 10) { throw "Missing export for $Name." }
    $text = [IO.File]::ReadAllText($Path) -replace '\r?\n',"`r`n"
    if ($Name -eq 'ReviewOrder') {
        $message = if ($Edited) { 'Confirm the order details.' } else { 'Check the order details.' }
        $lines = @('Version =196611','ColumnsShown =0','Begin','Action ="MsgBox"',('Argument ="' + $message + '"'),
            'Argument ="-1"','Argument ="0"','End','Begin','Action ="StopMacro"','End')
        $actual = $text.Trim() -split "`r`n" | ForEach-Object { $_.Trim() }
        # Access adds its publication setting on ACCDB text import.
        if ($actual[1] -ceq 'PublishOption =1') { $lines = @($lines[0], 'PublishOption =1') + $lines[1..($lines.Length - 1)] }
        if (($actual -join "`n") -cne ($lines -join "`n")) { throw "Changed ReviewOrder actions in $Path." }
        return
    }

    $modules = Get-SalesModuleBodies $Edited
    $module = switch ($Name) {
        'CustomerEditor' { 'Form_CustomerEditor' }
        'SalesCover' { 'Report_SalesCover' }
        'SalesConstants' { 'SalesConstants' }
        'SalesItem' { 'SalesItem' }
        default { $null }
    }
    $parts = $text -csplit '(?m)^CodeBehindForm\r\n'
    if (!$module) {
        if ($parts.Count -ne 1) { throw "Unexpected code-behind in $Path." }
        return
    }
    if ($Name -eq 'SalesItem') {
        $header = Get-SalesClassHeader
        if (!$text.StartsWith($header, [StringComparison]::Ordinal)) { throw "Invalid class header in $Path." }
        $text = $text.Substring($header.Length)
    }
    if ($module -cne $Name) {
        if ($parts.Count -ne 2) { throw "Missing or duplicate code-behind in $Path." }
        $text = $parts[1] -creplace '\A(?:Attribute VB_[^\r\n]+\r\n)+',''
    }
    if ($text.TrimEnd("`r","`n") -cne $modules[$module].TrimEnd("`r","`n")) {
        throw "Changed inert source for $module in $Path."
    }
}

function Test-SalesDesignState($Designer, $Name, [bool]$Edited) {
    $event = '[Event Procedure]'
    $expectedWidth = switch ($Name) {
        'CustomerEditor' { 8640 }
        'OrderEditor' { 8640 }
        'SalesCover' { 7800 }
        default { 7200 }
    }
    if ($Designer.Width -ne $expectedWidth) { throw "Changed $Name width." }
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
            if ($button.Height -ne 360) { throw 'Changed Review button height.' }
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
                    Test-SalesSourceExport $export $name ($file.StartsWith('Edited'))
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
                            Phase = $phase; Designer = $name; ObjectName = $name; ObjectType = $kind; Source = $designer.RecordSource
                            ExportSha256 = (Get-FileHash -LiteralPath $export).Hash
                        }
                    } finally {
                        try { $Application.DoCmd.Close($kind, $name, 2) }
                        finally {
                            if ($null -ne $designer -and [Runtime.InteropServices.Marshal]::IsComObject($designer)) {
                                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($designer)
                            }
                        }
                    }
                }
                foreach ($name in 'SalesConstants','SalesItem','ReviewOrder') {
                    $kind = if ($name -eq 'ReviewOrder') { 4 } else { 5 }
                    $export = Join-Path $folder "$file-$phase-$name.txt"
                    $Application.SaveAsText($kind, $name, $export)
                    Test-SalesSourceExport $export $name ($file.StartsWith('Edited'))
                    [pscustomobject]@{
                        Phase = $phase; ObjectName = $name; ObjectType = $kind
                        ExportSha256 = (Get-FileHash -LiteralPath $export).Hash
                    }
                }
            } finally { $Application.CloseCurrentDatabase() }
        }
        if ($exports.Count -ne 20 -or (Get-FileHash -LiteralPath $path).Hash -cne $entry[0].Sha256) {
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
