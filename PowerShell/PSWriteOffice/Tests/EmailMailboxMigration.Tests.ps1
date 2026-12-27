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

    It 'migrates received mail with a DKIM signature, unless the caller chose to refuse loss' {
        $source = Join-Path $TestDrive 'Received.pst'
        $message = Join-Path $TestDrive 'received.eml'
        $lines = 'DKIM-Signature: v=1; a=rsa-sha256; d=example.com; s=s; h=from:subject; bh=AAAA; b=AAAA', 'From: ada@example.com',
            'To: bob@example.net', 'Subject: Received', 'Date: Mon, 02 Mar 2026 10:00:00 +0000', 'Message-ID: <1@example.com>', '', 'Text', ''
        [IO.File]::WriteAllText($message, $lines -join "`r`n")
        $pstWriterType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Email' -CommandName 'Convert-OfficeEmailStore' -TypeName 'OfficeIMO.Email.Store.EmailStorePstWriter'
        $writer = $pstWriterType::Create($source)
        try {
            $null = $writer.AddItem($writer.AddFolder('Example'), (Open-OfficeEmail -Path $message))
            $null = $writer.Complete()
        } finally {
            $writer.Dispose()
        }

        $migration = Convert-OfficeEmailStore -Path $source -OutputDirectory (Join-Path $TestDrive 'Received')
        $migration.IsCommitted | Should -BeTrue
        $migration.HasLoss | Should -BeTrue
        $migration.Diagnostics.Code | Should -Contain 'EMAIL_TRANSPORT_SIGNATURE_INVALIDATED'

        $refused = Convert-OfficeEmailStore -Path $source -OutputDirectory (Join-Path $TestDrive 'Refused') -AllowLoss:$false -ErrorAction SilentlyContinue
        $refused.IsCommitted | Should -BeFalse
    }
}
