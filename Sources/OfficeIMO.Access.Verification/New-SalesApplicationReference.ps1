# The independent application uses a different directory and database from the
# event-free print route. These inputs are never opened or imported by default.
function Get-SalesFormDefinitions([bool]$Ace) {
    function New-FormControl($Kind, $Name, $Field, $X, $Y, $Width, $Tab, $Extra) {
        "                Begin $Kind"
        "                    Left =$X"
        "                    Top =$Y"
        "                    Width =$Width"
        '                    Height =360'
        "                    TabIndex =$Tab"
        '                    Name ="' + $Name + '"'
        if ($Field) { '                    ControlSource ="' + $Field + '"' }
        foreach ($property in $Extra) { '                    ' + $property }
        '                End'
    }
    function New-FormLookup($Name, $Table, $Key, $Display, $X, $Width, $Tab) {
        New-FormControl ComboBox $Name $Key $X 100 $Width $Tab @(
            'ColumnCount =2'
            'ColumnWidths ="0"'
            'RowSourceType ="Table/Query"'
            ('RowSource ="SELECT [' + $Key + '], [' + $Display + '] FROM [' + $Table + ']; "')
        )
    }
    function New-ReferenceForm($Caption, $Source, $Width, $Height, $View, [scriptblock]$Controls) {
        $logo = $Ace -and $Source -eq 'OrderLines'
        $lines = @(
            if ($Ace) { 'Version =21'; 'VersionRequired =20' } else { 'Version =19'; 'VersionRequired =19' }
            'Begin Form'
            "    DefaultView =$View"
            "    Width =$Width"
            '    RecordSource ="' + $Source + '"'
            '    Caption ="' + $Caption + '"'
            if ($Source -eq 'Customers') { '    OnOpen ="[Event Procedure]"' }
            '    Begin'
            if ($logo) {
                '        Begin FormHeader'
                '            Height =780'
                '            Name ="FormHeader"'
                '            Begin'
                '                Begin Image'
                '                    Left =100'
                '                    Top =30'
                '                    Width =720'
                '                    Height =720'
                '                    Name ="LineLogo"'
                '                    PictureData = Begin'
                Get-SalesReferencePicture $false -FormLogo
                '                    End'
                '                End'
                '            End'
                '        End'
            }
            '        Begin Section'
            "            Height =$Height"
            '            Name ="Detail"'
            '            Begin'
            & $Controls
            '            End'
            '        End'
            if ($logo) {
                '        Begin FormFooter'
                '            Height =60'
                '            Name ="FormFooter"'
                '        End'
            }
            '    End'
            'End'
        )
        ($lines -join "`r`n") + "`r`n"
    }
    $customer = New-ReferenceForm Customer Customers 8640 2880 0 {
        New-FormControl TextBox CompanyText Company 100 100 3000 0 'BeforeUpdate ="[Event Procedure]"'
        New-FormControl TextBox CityText City 100 560 3000 1 'AfterUpdate ="[Event Procedure]"'
    }
    $order = New-ReferenceForm Order Orders 8640 2880 0 {
        New-FormLookup CustomerKey Customers CustomerId Company 100 2400 0
        New-FormLookup EmployeeKey Employees EmployeeId FullName 2700 2400 1
        New-FormControl TextBox StatusText OrderStatus 100 560 2000 2
        New-FormControl CommandButton Review $null 100 1020 1800 3 @('Caption ="Review"', 'OnClick ="ReviewOrder"')
    }
    $line = New-ReferenceForm 'Order lines' OrderLines 7200 600 1 {
        New-FormLookup ProductKey Products ProductId Sku 100 1400 0
        New-FormControl TextBox Quantity Units 1600 100 1400 1
        New-FormControl TextBox PriceText UnitPrice 3100 100 1400 2
    }
    [ordered]@{ CustomerEditor = $customer; OrderEditor = $order; LineEditor = $line }
}

function New-SalesApplicationInputs($Root) {
    $folder = (New-Item -ItemType Directory -Path (Join-Path $Root 'application-reference')).FullName
    $bases = Get-Content -LiteralPath (Join-Path $Root 'desktop-base.json') -Raw | ConvertFrom-Json
    $modules = Get-SalesModuleBodies $false
    $header = @('CodeBehindForm','Attribute VB_GlobalNameSpace = False','Attribute VB_Creatable = True',
        'Attribute VB_PredeclaredId = True','Attribute VB_Exposed = False','') -join "`r`n"
    $records = foreach ($extension in 'mdb','accdb') {
        $file = "Sales.$extension"
        $entry = @($bases | Where-Object File -CEQ $file)
        $base = Join-Path $folder "Base.$extension"
        [IO.File]::Copy((Join-Path $Root "applications/desktop-base/Original.$extension"), $base)
        if ($entry.Count -ne 1 -or (Get-FileHash -LiteralPath $base).Hash -cne $entry[0].SourceSha256) {
            throw "Changed application reference base $file."
        }
        $ace = $extension -eq 'accdb'
        $forms = Get-SalesFormDefinitions $ace
        $reports = Get-SalesReportDefinitions $ace $false
        $forms.CustomerEditor += $header + $modules.Form_CustomerEditor
        $reports.SalesCover = $reports.SalesCover.Replace('Begin Report', "Begin Report`r`n    OnOpen =`"[Event Procedure]`"") + $header + $modules.Report_SalesCover
        $objects = [ordered]@{
            SalesConstants = $modules.SalesConstants
            SalesItem = $modules.SalesItem
            ReviewOrder = @('Version =196611','ColumnsShown =0','Begin','    Action ="MsgBox"',
                '    Argument ="Check the order details."','    Argument ="-1"','    Argument ="0"',
                'End','Begin','    Action ="StopMacro"','End','') -join "`r`n"
        }
        foreach ($name in $forms.Keys) { $objects[$name] = $forms[$name] }
        foreach ($name in $reports.Keys) { $objects[$name] = $reports[$name] }
        $entries = foreach ($name in $objects.Keys) {
            $kind = if ($forms.Contains($name)) { 'Form' } elseif ($reports.Contains($name)) { 'Report' }
                elseif ($name -eq 'ReviewOrder') { 'Macro' } elseif ($name -eq 'SalesItem') { 'Class' } else { 'Module' }
            $encoding = if ($kind -in 'Module','Class') { [Text.Encoding]::ASCII } else { [Text.Encoding]::Unicode }
            $path = Join-Path $folder "$file-$name.txt"
            [IO.File]::WriteAllText($path, $objects[$name], $encoding)
            Test-SalesSourceExport $path $name $false
            [pscustomobject]@{ Name = $name; Kind = $kind; Sha256 = (Get-FileHash -LiteralPath $path).Hash }
        }
        [pscustomobject]@{ File = $file; BaseSha256 = $entry[0].SourceSha256; Objects = $entries }
    }
    $records | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $folder 'inputs.json') -Encoding UTF8
}
