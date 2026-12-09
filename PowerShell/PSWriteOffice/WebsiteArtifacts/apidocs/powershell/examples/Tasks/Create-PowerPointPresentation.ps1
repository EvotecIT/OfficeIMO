$regions = @(
    [pscustomobject]@{ Region = 'North'; Revenue = 5.7 }
    [pscustomobject]@{ Region = 'South'; Revenue = 4.1 }
    [pscustomobject]@{ Region = 'West'; Revenue = 2.9 }
)

New-OfficePowerPoint -Path .\Regions.pptx {
    Add-OfficePowerPointSlide -Title 'Revenue by region' {
        Add-OfficePowerPointTable -InputObject $regions
    }
    Add-OfficePowerPointSlide -Title 'Revenue chart' {
        Add-OfficePowerPointChart -InputObject $regions -Category Region -Value Revenue -Title 'Revenue by region'
    }
}
