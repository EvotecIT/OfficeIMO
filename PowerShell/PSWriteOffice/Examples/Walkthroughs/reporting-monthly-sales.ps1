$sales = @'
Region,Product,Units,Revenue
North,Docking station,42,6258
North,Monitor 27 inch,31,8339
North,Headset,96,5664
South,Docking station,28,4172
South,Monitor 27 inch,45,12105
South,Headset,61,3599
West,Docking station,17,2533
West,Monitor 27 inch,22,5918
West,Headset,54,3186
'@ | ConvertFrom-Csv | ForEach-Object {
    [pscustomobject]@{
        Region  = $_.Region
        Product = $_.Product
        Units   = [int] $_.Units
        Revenue = [int] $_.Revenue
    }
}

# The report definition stays as it is. The rows and the month come from the script.
$report = @{
    Path      = Join-Path $PSScriptRoot 'monthly-sales.rdl'
    Data      = $sales
    Parameter = @{ Month = 'October 2026' }
}
Export-OfficeReport @report -OutputPath .\monthly-sales.pdf
Export-OfficeReport @report -OutputPath .\monthly-sales.xlsx
