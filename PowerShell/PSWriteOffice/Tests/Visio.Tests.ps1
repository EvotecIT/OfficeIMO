BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop

    . (Join-Path $PSScriptRoot 'TestHelpers.ps1')
}

Describe 'Visio cmdlets' {
    It 'creates, loads, and inspects a Visio document' {
        $path = Join-Path $TestDrive 'diagram.vsdx'

        $document = New-OfficeVisio -Path $path -Title 'Visio smoke' -Author 'PSWriteOffice'
        Add-OfficeVisioShape -Page $document.Pages[0] -Left 1in -Top 9.193in -Width 2in -Height 1in -Text 'Visio smoke' | Out-Null
        $document | Save-OfficeVisio -Path $path | Out-Null

        Test-Path $path | Should -BeTrue

        $loaded = Open-OfficeVisio -Path $path
        $loaded.Pages.Count | Should -Be 1

        $info = (Get-OfficeDocumentInfo -Detailed -Path $path).Details
        $info.Title | Should -Be 'Visio smoke'
        $info.ShapeCount | Should -Be 1

        $text = (Get-OfficeDocumentInfo -Detailed -Path $path).Details.ToText()
        $text | Should -Match 'document.shapeCount=1'
        $text | Should -Match 'Visio smoke'
    }

    It 'exports Visio documents to SVG and PNG' {
        $path = Join-Path $TestDrive 'export.vsdx'
        $svgPath = Join-Path $TestDrive 'export.svg'
        $pngPath = Join-Path $TestDrive 'export.png'

        $document = New-OfficeVisio -Path $path
        Add-OfficeVisioShape -Page $document.Pages[0] -Left 1in -Top 9.193in -Width 2in -Height 1in -Text 'SVG smoke' | Out-Null
        $document | Save-OfficeVisio -Path $path | Out-Null

        Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgPath |
            ForEach-Object { $_.GetType().FullName | Should -Be 'OfficeIMO.OfficeImageExportResult' }
        $svg = Get-Content -Path $svgPath -Raw
        $svg | Should -Match '<svg'
        $svg | Should -Match 'SVG smoke'

        Export-OfficeDocumentImage -Path $path -Page 1 -Format Png -OutputPath $pngPath -Options (New-OfficeVisioImageExportOptions -Content ConnectorLabels, StencilArtwork) |
            ForEach-Object { $_.GetType().FullName | Should -Be 'OfficeIMO.OfficeImageExportResult' }
        $bytes = [System.IO.File]::ReadAllBytes($pngPath)
        $bytes.Length | Should -BeGreaterThan 8
        $bytes[0] | Should -Be 137
        $bytes[1] | Should -Be 80
        $bytes[2] | Should -Be 78
        $bytes[3] | Should -Be 71
    }

    It 'normalizes extensionless Visio image paths before confirmation and output' {
        $path = Join-Path $TestDrive 'extensionless.vsdx'
        New-OfficeVisio -Path $path {
            VisioShape -Text 'Extensionless' -Left 1in -Top 9.193in -Width 2in -Height 1in
        } | Out-Null

        $svgBasePath = Join-Path $TestDrive 'extensionless-svg'
        $pngBasePath = Join-Path $TestDrive 'extensionless-png'
        (Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgBasePath).OutputPath |
            Should -Be ($svgBasePath + '.svg')
        (Export-OfficeDocumentImage -Path $path -Page 1 -Format Png -OutputPath $pngBasePath).OutputPath |
            Should -Be ($pngBasePath + '.png')
    }

    It 'does not load or render path-based Visio image output under WhatIf' {
        $inputPath = Join-Path $TestDrive 'invalid-but-existing.vsdx'
        Set-Content -LiteralPath $inputPath -Value 'WhatIf must not invoke the Visio package parser.'

        { Export-OfficeDocumentImage -Path $inputPath -Format Svg -OutputPath (Join-Path $TestDrive 'whatif-svg') -WhatIf } |
            Should -Not -Throw
        { Export-OfficeDocumentImage -Path $inputPath -Format Png -OutputPath (Join-Path $TestDrive 'whatif-png') -WhatIf } |
            Should -Not -Throw
    }

    It 'saves to the associated path without closing the Visio document' {
        $path = Join-Path $TestDrive 'associated-save.vsdx'
        $document = New-OfficeVisio -Path $path
        Add-OfficeVisioShape -Page $document.Pages[0] -Left 1in -Top 9.193in -Width 2in -Height 1in -Text 'First save' | Out-Null

        $savedOutput = @($document | Save-OfficeVisio)
        $savedOutput | Should -HaveCount 0
        Test-Path -LiteralPath $path | Should -BeTrue

        Add-OfficeVisioShape -Page $document.Pages[0] -Left 4in -Top 9.193in -Width 2in -Height 1in -Text 'Second save' | Out-Null
        $returned = $document | Save-OfficeVisio -PassThru
        $returned.FullName | Should -Be $path
        $document.Pages[0].Shapes.Count | Should -Be 2
    }

    It 'exports multiple Visio pages through the format-neutral image command' {
        $path = Join-Path $TestDrive 'generic-export.vsdx'
        $output = Join-Path $TestDrive 'generic-images'
        New-OfficeVisio -Path $path {
            VisioShape -Text 'Page one' -Left 1in -Top 9.193in -Width 2in -Height 1in
            VisioPage 'Second' {
                VisioShape -Text 'Page two' -Left 1in -Top 9.193in -Width 2in -Height 1in
            }
        } | Out-Null

        $results = @(Export-OfficeDocumentImage -Path $path -OutputDirectory $output -Format Svg)
        $results | Should -HaveCount 2
        $results | ForEach-Object {
            $_.GetType().FullName | Should -Be 'OfficeIMO.OfficeImageExportResult'
            Test-Path -LiteralPath $_.OutputPath | Should -BeTrue
        }

        $movedPath = Join-Path $TestDrive 'generic-export-moved.vsdx'
        Move-Item -LiteralPath $path -Destination $movedPath
        Test-Path -LiteralPath $movedPath | Should -BeTrue
    }

    It 'creates a diagram through the Visio DSL' {
        $path = Join-Path $TestDrive 'dsl.vsdx'
        $svgPath = Join-Path $TestDrive 'dsl.svg'

        New-OfficeVisio -Path $path -Title 'DSL diagram' -RequestRecalcOnOpen {
            VisioShape -Key web -Text 'Web' -Left 0.75in -Top 7.293in -Width 1.5in -Height 0.8in -FillColor LightBlue -StrokeColor SteelBlue
            VisioShape -Type Diamond -Key decision -Text 'Ready?' -Left 3.4in -Top 7.193in -Width 1.2in -Height 1in -FillColor '#FFF2CC' -StrokeColor '#B45309'
            VisioShape -Key api -Text 'API' -Left 5.45in -Top 7.293in -Width 1.5in -Height 0.8in -FillColor LightGreen -StrokeColor SeaGreen
            VisioConnector -From web -To decision -Kind Elbow -EndArrow Triangle -Label 'check'
            VisioConnector -From decision -To api -Kind Elbow -EndArrow Triangle -Label 'ship'
            VisioPage 'Operations' {
                VisioTextBox 'Generated with PSWriteOffice Visio DSL' -Left 0in -Top 9.443in -Width 4in -Height 0.5in
                VisioShape -Type Ellipse -Key ops -Text 'Ops' -Left 3.3in -Top 7.293in -Width 1.4in -Height 0.8in -FillColor WhiteSmoke -StrokeColor Gray
            }
        } | Out-Null

        $info = (Get-OfficeDocumentInfo -Detailed -Path $path).Details
        $info.Pages.Count | Should -Be 2
        $info.ShapeCount | Should -Be 5
        $info.ConnectorCount | Should -Be 2

        Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgPath | Out-Null
        $svg = Get-Content -Path $svgPath -Raw
        $svg | Should -Match 'Web'
        $svg | Should -Match 'Ready'
        $svg | Should -Match 'API'
    }

    It 'targets nested Visio page scopes and generates unique unkeyed stencil ids' {
        $path = Join-Path $TestDrive 'nested-stencils.vsdx'

        New-OfficeVisio -Path $path -Title 'Nested stencil diagram' {
            Import-OfficeVisioStencilCatalog -BuiltIn Flowchart -Name Flow -Default
            VisioPage 'Nested' {
                VisioStencilShape -Stencil process -Text 'First process' -Left 0.8in -Top 8.193in
                VisioStencilShape -Stencil process -Text 'Second process' -Left 3.8in -Top 8.193in
            }
        } | Out-Null

        $document = Open-OfficeVisio -Path $path
        @($document.Pages).Count | Should -Be 2
        @($document.Pages[0].Shapes).Count | Should -Be 0

        $nestedShapes = @($document.Pages[1].Shapes)
        $nestedShapes.Count | Should -Be 2
        @($nestedShapes | Select-Object -ExpandProperty Id -Unique).Count | Should -Be 2
        @($nestedShapes | Select-Object -ExpandProperty Text) | Should -Contain 'First process'
        @($nestedShapes | Select-Object -ExpandProperty Text) | Should -Contain 'Second process'
    }

    It 'keeps DSL connector key resolution scoped to the active page' {
        $path = Join-Path $TestDrive 'cross-page-connector.vsdx'

        {
            New-OfficeVisio -Path $path -Title 'Cross-page connector' {
                VisioShape -Key web -Text 'Web' -Left 0.75in -Top 7.293in -Width 1.5in -Height 0.8in
                VisioPage 'Operations' {
                    VisioShape -Type Ellipse -Key ops -Text 'Ops' -Left 3.3in -Top 7.293in -Width 1.4in -Height 0.8in
                    VisioConnector -From web -To ops
                }
            } | Out-Null
        } | Should -Throw "*Visio shape 'web' was not found on the active Visio page*"
    }

    It 'searches built-in stencil catalogs and creates a stencil-based DSL diagram' {
        $path = Join-Path $TestDrive 'stencil-dsl.vsdx'
        $svgPath = Join-Path $TestDrive 'stencil-dsl.svg'

        $flow = Import-OfficeVisioStencilCatalog -BuiltIn Flowchart
        $flow.Name | Should -Be 'Flowchart'
        (Find-OfficeVisioStencil -Catalog $flow -Query process -First 1).Id | Should -Be 'flow.process'

        New-OfficeVisio -Path $path -Title 'Stencil DSL diagram' -UseMastersByDefault -RequestRecalcOnOpen {
            Import-OfficeVisioStencilCatalog -BuiltIn Flowchart -Name Flow -Default
            VisioStencilShape -Catalog Flow -Stencil process -Key intake -Text 'Intake' -Left 0.3in -Top 7.193in -FillColor '#E0F2FE' -StrokeColor '#0369A1'
            VisioStencilShape -Catalog Flow -Stencil decision -Key review -Text 'Review?' -Left 3.2in -Top 7.143in -Width 1.6in -Height 1.1in -FillColor '#FEF3C7' -StrokeColor '#B45309'
            VisioStencilShape -Catalog Flow -Stencil data -Key archive -Text 'Archive' -Left 5.3in -Top 7.193in -FillColor '#DCFCE7' -StrokeColor '#15803D'
            VisioConnector -From intake -To review -Kind Elbow -EndArrow Triangle -Label 'submit'
            VisioConnector -From review -To archive -Kind Elbow -EndArrow Triangle -Label 'store'
        } | Out-Null

        $info = (Get-OfficeDocumentInfo -Detailed -Path $path).Details
        $info.ShapeCount | Should -Be 3
        $info.ConnectorCount | Should -Be 2

        Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgPath | Out-Null
        $svg = Get-Content -Path $svgPath -Raw
        $svg | Should -Match 'Intake'
        $svg | Should -Match 'Review'
        $svg | Should -Match 'Archive'
    }

    It 'loads a package-backed stencil catalog and uses it in the DSL' {
        $repoRoot = if ($env:EVOTEC_GITHUB_ROOT) {
            $env:EVOTEC_GITHUB_ROOT
        } elseif ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT) {
            'C:\Support\GitHub'
        } else {
            Join-Path $HOME 'Support/GitHub'
        }

        $templatePath = Join-Path $repoRoot 'OfficeIMO\Assets\VisioTemplates\DrawingWithShapes.vsdx'
        if (-not (Test-Path -LiteralPath $templatePath)) {
            Set-ItResult -Skipped -Because "OfficeIMO Visio template fixture was not found at $templatePath."
            return
        }

        $path = Join-Path $TestDrive 'package-stencil.vsdx'
        $catalog = Import-OfficeVisioStencilCatalog -Path $templatePath -CatalogName 'OfficeIMO Template' -IncludeUnsupportedMasters
        if ($catalog.Shapes.Count -eq 0) {
            Set-ItResult -Skipped -Because "OfficeIMO Visio template fixture did not expose package masters."
            return
        }

        $stencil = Find-OfficeVisioStencil -Catalog $catalog -First 1
        New-OfficeVisio -Path $path -Title 'Package stencil DSL' -UseMastersByDefault {
            Import-OfficeVisioStencilCatalog -Catalog $catalog -Name Template -Default
            VisioStencilShape -Stencil $stencil.Id -Key imported -Text 'Imported stencil' -Left 1.713in -Top 8.102in
        } | Out-Null

        $info = (Get-OfficeDocumentInfo -Detailed -Path $path).Details
        $info.ShapeCount | Should -Be 1
        $info.Title | Should -Be 'Package stencil DSL'
    }

    It 'generates OfficeIMO Visio gallery documents' {
        $outputDirectory = Join-Path $TestDrive 'visio-gallery'

        $results = @(New-OfficeVisioGallery -OutputDirectory $outputDirectory -NoPackageValidation -NoVisualQualityAnalysis)

        $results.Count | Should -BeGreaterThan 5
        ($results | Where-Object { -not (Test-Path -LiteralPath $_.FilePath) }).Count | Should -Be 0
        ($results | Where-Object Name -EQ 'Swimlane Process').Count | Should -Be 1
    }

    It 'exports a package-backed stencil preview gallery when a fixture is available' {
        $repoRoot = if ($env:EVOTEC_GITHUB_ROOT) {
            $env:EVOTEC_GITHUB_ROOT
        } elseif ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT) {
            'C:\Support\GitHub'
        } else {
            Join-Path $HOME 'Support/GitHub'
        }

        $templatePath = Join-Path $repoRoot 'OfficeIMO\Assets\VisioTemplates\DrawingWithShapes.vsdx'
        if (-not (Test-Path -LiteralPath $templatePath)) {
            Set-ItResult -Skipped -Because "OfficeIMO Visio template fixture was not found at $templatePath."
            return
        }

        $whatIfDirectory = Join-Path $TestDrive 'stencil-preview-gallery-whatif'
        $whatIfOutput = @(Export-OfficeVisioStencilPreviewGallery -Path $templatePath -OutputDirectory $whatIfDirectory -IncludeUnsupportedMasters -WhatIf -PassThru)
        $whatIfOutput | Should -HaveCount 0
        Test-Path -LiteralPath $whatIfDirectory | Should -BeFalse

        $quietDirectory = Join-Path $TestDrive 'stencil-preview-gallery-quiet'
        $quietOutput = @(Export-OfficeVisioStencilPreviewGallery -Path $templatePath -OutputDirectory $quietDirectory -IncludeUnsupportedMasters)
        $quietOutput | Should -HaveCount 0
        Test-Path -LiteralPath (Join-Path $quietDirectory 'index.html') | Should -BeTrue

        $outputDirectory = Join-Path $TestDrive 'stencil-preview-gallery'
        $gallery = Export-OfficeVisioStencilPreviewGallery -Path $templatePath -OutputDirectory $outputDirectory -IncludeUnsupportedMasters -Title 'Template stencil previews' -PassThru

        Test-Path -LiteralPath $gallery.OutputDirectory | Should -BeTrue
        Test-Path -LiteralPath $gallery.PreviewDirectory | Should -BeTrue
        Test-Path -LiteralPath $gallery.IndexPath | Should -BeTrue
    }

    It 'preserves stencil default units when one dimension is omitted' {
        $path = Join-Path $TestDrive 'metric-stencil.vsdx'
        $visioAssembly = Get-TestPSWriteOfficeAssembly -Name 'OfficeIMO.Visio' -CommandName 'New-OfficeVisio'
        $stencilType = $visioAssembly.GetType('OfficeIMO.Visio.Stencils.VisioStencilShape', $true)
        $catalogType = $visioAssembly.GetType('OfficeIMO.Visio.Stencils.VisioStencilCatalog', $true)
        $measurementUnitType = $visioAssembly.GetType('OfficeIMO.Visio.VisioMeasurementUnit', $true)

        $stencil = $stencilType::new(
            'metric.process',
            'Metric Process',
            'MetricProcess',
            'Test',
            [OfficeIMO.OfficeLength]::Centimeters(4.0),
            [OfficeIMO.OfficeLength]::Centimeters(2.0),
            $null,
            $null,
            $null,
            $null,
            [Enum]::Parse($measurementUnitType, 'Centimeters'))
        $stencils = [Array]::CreateInstance($stencilType, 1)
        $stencils.SetValue($stencil, 0)
        $catalog = [Activator]::CreateInstance($catalogType, [object[]]@('Metric', $stencils))

        New-OfficeVisio -Path $path -Title 'Metric stencil defaults' {
            Import-OfficeVisioStencilCatalog -Catalog $catalog -Name Metric -Default | Out-Null
            VisioPage 'Metric Page' -Width 210mm -Height 297mm -DisplayUnit Millimeters {
                VisioStencilShape -Catalog Metric -Stencil 'metric.process' -Key process -Text 'Metric' -Left 35mm -Top 237mm -Width 30mm
            }
        } | Out-Null

        $document = Open-OfficeVisio -Path $path
        $shape = $document.Pages[1].Shapes[0]
        [Math]::Round($shape.Width.ToInches(), 3) | Should -Be ([Math]::Round(30 / 25.4, 3))
        [Math]::Round($shape.Height.ToInches(), 3) | Should -Be ([Math]::Round(20 / 25.4, 3))
    }

    It 'resolves relative PNG font paths from the PowerShell location' {
        $fontSource = @(
            'C:\Windows\Fonts\arial.ttf',
            '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
            '/System/Library/Fonts/Supplemental/Arial.ttf',
            '/System/Library/Fonts/Supplemental/Arial Unicode.ttf'
        ) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1

        if (-not $fontSource) {
            Set-ItResult -Skipped -Because 'No TrueType font fixture was found on this runner.'
            return
        }

        $path = Join-Path $TestDrive 'font-path.vsdx'
        $pngPath = Join-Path $TestDrive 'font-path.png'
        $fontFolder = Join-Path $TestDrive 'Fonts'
        New-Item -Path $fontFolder -ItemType Directory | Out-Null
        Copy-Item -LiteralPath $fontSource -Destination (Join-Path $fontFolder 'test-font.ttf')

        New-OfficeVisio -Path $path -Title 'Font path' {
            VisioShape -Key text -Text 'Font Path' -Left 1in -Top 9.193in -Width 2in -Height 1in
        } | Out-Null

        Push-Location $TestDrive
        try {
            $options = New-OfficeVisioImageExportOptions -FontPath '.\Fonts\test-font.ttf' -AllowLoss
            $options.Fonts.FallbackFamilies | Should -Contain 'test-font'
            $image = Export-OfficeDocumentImage -Path $path -Page 1 -Format Png -OutputPath $pngPath -Options $options
            @($image.Diagnostics | Where-Object {
                $_.LossKind -ne 'None' -and ($_.LossKind -ne 'Approximation' -or $_.Code -ne [OfficeIMO.OfficeDiagnosticCodes]::FontFamilySubstitution)
            }) | Should -HaveCount 0
        } finally {
            Pop-Location
        }

        Test-Path -LiteralPath $pngPath | Should -BeTrue
    }

    It 'arranges Visio shapes with OfficeIMO selection layout and layers' {
        $path = Join-Path $TestDrive 'visio-layout.vsdx'

        $document = New-OfficeVisio -Path $path
        $page = $document.Pages[0]
        $shape1 = Add-OfficeVisioShape -Page $page -Left 0.5in -Top 7.443in -Width 1in -Height 0.5in -Text 'One' -PassThru
        $shape2 = Add-OfficeVisioShape -Page $page -Left 2.5in -Top 8.443in -Width 1in -Height 0.5in -Text 'Two' -PassThru
        $shape3 = Add-OfficeVisioShape -Page $page -Left 4.5in -Top 9.443in -Width 1in -Height 0.5in -Text 'Three' -PassThru

        @($shape1, $shape2, $shape3) |
            Set-OfficeVisioShapeLayout -Page $page -VerticalAlignment Top -Layer 'Milestones' -PassThru |
            Should -HaveCount 3

        $shape1.PinY | Should -Be $shape2.PinY
        $shape2.PinY | Should -Be $shape3.PinY
        $page.Layers.Name | Should -Contain 'Milestones'
        $shape1.LayerNames | Should -Contain 'Milestones'

        Set-OfficeVisioShapeLayout -Page $page -ShapeId $shape1.Id, $shape2.Id, $shape3.Id -Grid -Columns 3 -HorizontalSpacing 0.25in -NoRouteInternalConnectors
        $ordered = @($page.Shapes | Sort-Object { $_.PinX.ToInches() })
        $ordered[0].Text | Should -Be 'One'
        $ordered[1].PinX.ToInches() | Should -BeGreaterThan $ordered[0].PinX.ToInches()
        $ordered[2].PinX.ToInches() | Should -BeGreaterThan $ordered[1].PinX.ToInches()

        $shape1, $shape2, $shape3 | Set-OfficeVisioShapeLayout -Page $page -HorizontalAlignment Center
        $shape1.PinX | Should -Be $shape2.PinX
        $shape2.PinX | Should -Be $shape3.PinX

        $container = Add-OfficeVisioContainer -Page $page -ShapeId $shape1.Id, $shape2.Id, $shape3.Id -Key 'milestone-container' -Text 'Milestones' -Margin 0.2in -HeadingHeight 0.3in -FillColor '#E0F2FE' -StrokeColor '#0369A1' -PassThru
        $container.IsContainer | Should -BeTrue
        $container.ContainerMemberIds | Should -Contain $shape1.Id
        $shape1.ContainerOwnerIds | Should -Contain 'milestone-container'

        $document | Save-OfficeVisio -Path $path | Out-Null
        $loaded = Open-OfficeVisio -Path $path
        $loaded.Pages[0].Layers.Name | Should -Contain 'Milestones'
        @($loaded.Pages[0].Shapes | Where-Object { $_.LayerNames -contains 'Milestones' }).Count | Should -Be 3
        $loadedContainer = $loaded.Pages[0].Shapes | Where-Object Id -EQ 'milestone-container' | Select-Object -First 1
        $loadedContainer.IsContainer | Should -BeTrue
        $loadedContainer.ContainerMemberIds | Should -Contain $shape1.Id
    }
}
