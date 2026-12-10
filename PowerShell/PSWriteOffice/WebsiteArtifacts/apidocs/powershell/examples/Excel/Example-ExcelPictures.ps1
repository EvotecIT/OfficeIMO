Import-Module PSWriteOffice -ErrorAction Stop

$documents = Join-Path $PSScriptRoot '..\Documents'
$null = New-Item -Path $documents -ItemType Directory -Force
$path = Join-Path $documents 'Excel-Pictures.xlsx'
$imagePath = Join-Path $PSScriptRoot '..\Word\Example-WordTableCells.fixture.png'

New-OfficeExcel -Path $path {
    ExcelSheet 'Pictures' {
        Set-OfficeExcelCell -Address 'A1' -Value 'Range anchored image'
        Set-OfficeExcelCell -Address 'E1' -Value 'Scaled image'
        Set-OfficeExcelCell -Address 'E8' -Value 'Rotated image'

        ExcelImage -Path $imagePath -Address 'A2:C12' -Name 'HeaderLogo' -AltText 'Company logo pinned to A2 through C12' -Placement MoveAndSize
        ExcelImage -Path $imagePath -Address 'E2' -Scale 20 -Name 'ScaledLogo' -AltText 'Logo scaled to 20 percent'
        ExcelImage -Path $imagePath -Address 'E9' -Width 120px -Height 48px -Rotation 12 -Name 'RotatedLogo' -AltText 'Logo rotated by 12 degrees'

        Set-OfficeExcelColumn -Column A -Width 18
        Set-OfficeExcelColumn -Column B -Width 18
        Set-OfficeExcelColumn -Column C -Width 18
        Set-OfficeExcelColumn -Column E -Width 24
    }
}

Write-Host "Workbook saved to $path"
