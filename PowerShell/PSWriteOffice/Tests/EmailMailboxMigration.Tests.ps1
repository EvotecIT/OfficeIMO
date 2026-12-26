BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop
    . (Join-Path $PSScriptRoot 'TestHelpers.ps1')
}

Describe 'Outlook mailbox migration commands' {
    It 'plans a literal path, honors WhatIf and returns typed migration and verification reports' {
        $source = Join-Path $TestDrive 'Archive[2026].pst'
        $destination = Join-Path $TestDrive 'Migrated archive'
        $emailAssembly = @{
            AssemblyName = 'OfficeIMO.Email'
            CommandName = 'Convert-OfficeEmailStore'
        }
        $pstWriterType = Get-TestPSWriteOfficeType @emailAssembly -TypeName 'OfficeIMO.Email.Store.EmailStorePstWriter'
        $messageType = Get-TestPSWriteOfficeType @emailAssembly -TypeName 'OfficeIMO.Email.EmailDocument'
        $writer = $pstWriterType::Create($source)
        try {
            $folder = $writer.AddFolder('Example')
            $message = $messageType::Create()
            $message.Subject = 'Mailbox cmdlet proof'
            $message.Body.Text = 'One message for the migration command.'
            $null = $writer.AddItem($folder, $message)
            $null = $writer.Complete()
        } finally {
            $writer.Dispose()
        }

        $migrationInput = @{
            LiteralPath = $source
            OutputDirectory = $destination
            AllowLoss = $true
        }
        $plan = Get-OfficeEmailMigrationPlan @migrationInput
        $plan.GetType().FullName | Should -Be 'OfficeIMO.Email.Store.EmailStoreThunderbirdMigrationPlan'
        $plan.CanMigrate | Should -BeTrue
        Test-Path -LiteralPath $destination | Should -BeFalse
        Test-Path -LiteralPath $plan.CheckpointDirectory | Should -BeFalse

        @(Convert-OfficeEmailStore @migrationInput -WhatIf) | Should -HaveCount 0
        Test-Path -LiteralPath $destination | Should -BeFalse
        Test-Path -LiteralPath $plan.CheckpointDirectory | Should -BeFalse

        $migration = Convert-OfficeEmailStore @migrationInput
        $migration.GetType().FullName | Should -Be 'OfficeIMO.Email.Store.EmailStoreThunderbirdMigrationReport'
        $migration.IsCommitted | Should -BeTrue
        $verification = Test-OfficeEmailMigration -LiteralPath $destination
        $verification.GetType().FullName | Should -Be 'OfficeIMO.Email.Store.EmailStoreThunderbirdMigrationVerification'
        $verification.IsSuccessful | Should -BeTrue
        $verification.ItemCount | Should -Be 1
    }
}
