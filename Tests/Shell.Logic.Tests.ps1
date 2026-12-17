#Requires -Modules Pester
# Logic of start-collectionmanager.ps1. The script cannot be dot-sourced (it opens
# the window), so each function is cut out of its syntax tree and defined here,
# with plain objects in place of the window controls.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Import-AppModule
    $script:ShellPath = Join-Path $script:AppRoot 'start-collectionmanager.ps1'
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ShellPath, [ref]$null, [ref]$null)
    $wanted = 'Get-CmPreferences', 'Save-CmPreferences', 'Get-CollectionTypeGlyph', 'Get-CollectionFilterValue', 'Test-CollectionFilterMatch',
        'Update-Filter', 'Set-StatusText', 'Update-StatusBarSummary', 'Get-ActiveExportInfo'
    foreach ($n in $wanted) {
        $def = $script:Ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
        if (-not $def) { throw "function $n not found in the script" }
        . ([scriptblock]::Create($def.Extent.Text))
    }
}

Describe 'Get-CollectionTypeGlyph' {
    It 'marks a built-in collection and leaves a custom one blank' {
        [int](Get-CollectionTypeGlyph -Collection ([PSCustomObject]@{ IsBuiltIn = $true })) | Should -Be 0x22EF
        Get-CollectionTypeGlyph -Collection ([PSCustomObject]@{ IsBuiltIn = $false }) | Should -Be ''
        Get-CollectionTypeGlyph -Collection ([PSCustomObject]@{ IsBuiltIn = $null }) | Should -Be ''
    }
}

Describe 'Test-CollectionFilterMatch' {
    It 'filter "<Filter>" on <Case> gives <Expected>' -ForEach @(
        @{ Filter = 'All';                  Case = 'a custom empty row';     Row = @{ IsBuiltIn = $false; MemberCount = 0; DirectCount = 0; QueryCount = 0 }; Expected = $true }
        @{ Filter = 'Built-in Only';        Case = 'a built-in row';         Row = @{ IsBuiltIn = $true;  MemberCount = 5; DirectCount = 0; QueryCount = 0 }; Expected = $true }
        @{ Filter = 'Built-in Only';        Case = 'a custom row';           Row = @{ IsBuiltIn = $false; MemberCount = 5; DirectCount = 0; QueryCount = 0 }; Expected = $false }
        @{ Filter = 'Custom Only';          Case = 'a custom row';           Row = @{ IsBuiltIn = $false; MemberCount = 5; DirectCount = 0; QueryCount = 0 }; Expected = $true }
        @{ Filter = 'Custom Only';          Case = 'a built-in row';         Row = @{ IsBuiltIn = $true;  MemberCount = 5; DirectCount = 0; QueryCount = 0 }; Expected = $false }
        @{ Filter = 'Empty (Zero Members)'; Case = 'zero members';           Row = @{ IsBuiltIn = $false; MemberCount = 0; DirectCount = 0; QueryCount = 0 }; Expected = $true }
        @{ Filter = 'Empty (Zero Members)'; Case = 'one member';             Row = @{ IsBuiltIn = $false; MemberCount = 1; DirectCount = 0; QueryCount = 0 }; Expected = $false }
        @{ Filter = 'Has Direct Members';   Case = 'a direct rule';          Row = @{ IsBuiltIn = $false; MemberCount = 1; DirectCount = 2; QueryCount = 0 }; Expected = $true }
        @{ Filter = 'Has Direct Members';   Case = 'no direct rule';         Row = @{ IsBuiltIn = $false; MemberCount = 1; DirectCount = 0; QueryCount = 3 }; Expected = $false }
        @{ Filter = 'Has Query Rules';      Case = 'a query rule';           Row = @{ IsBuiltIn = $false; MemberCount = 1; DirectCount = 0; QueryCount = 3 }; Expected = $true }
        @{ Filter = 'Has Query Rules';      Case = 'no query rule';          Row = @{ IsBuiltIn = $false; MemberCount = 1; DirectCount = 2; QueryCount = 0 }; Expected = $false }
        @{ Filter = 'Something else';       Case = 'any row';                Row = @{ IsBuiltIn = $false; MemberCount = 1; DirectCount = 0; QueryCount = 0 }; Expected = $true }
        @{ Filter = '';                     Case = 'any row';                Row = @{ IsBuiltIn = $true;  MemberCount = 0; DirectCount = 0; QueryCount = 0 }; Expected = $true }
    ) {
        Test-CollectionFilterMatch -Row ([PSCustomObject]$Row) -Filter $Filter | Should -Be $Expected
    }

    It 'still accepts the old sentence case label <Old> and gives the rows of <New>' -ForEach @(
        @{ Old = 'Built-in only';        New = 'Built-in Only' }
        @{ Old = 'Custom only';          New = 'Custom Only' }
        @{ Old = 'Empty (zero members)'; New = 'Empty (Zero Members)' }
        @{ Old = 'Has direct members';   New = 'Has Direct Members' }
        @{ Old = 'Has query rules';      New = 'Has Query Rules' }
    ) {
        # The filter is not saved. A label in the old case (an old script, a test) still selects the same rows: the switch ignores case.
        $rows = @(
            [PSCustomObject]@{ IsBuiltIn = $true;  MemberCount = 0; DirectCount = 0; QueryCount = 0 }
            [PSCustomObject]@{ IsBuiltIn = $false; MemberCount = 4; DirectCount = 2; QueryCount = 0 }
            [PSCustomObject]@{ IsBuiltIn = $false; MemberCount = 1; DirectCount = 0; QueryCount = 3 }
        )
        $matched = 0
        foreach ($r in $rows) {
            $oldResult = Test-CollectionFilterMatch -Row $r -Filter $Old
            $oldResult | Should -Be (Test-CollectionFilterMatch -Row $r -Filter $New)
            if ($oldResult) { $matched++ }
        }
        $matched | Should -BeIn 1, 2   # a real filter, not the default that shows every row
    }

    It 'treats null counts as zero' {
        Test-CollectionFilterMatch -Row ([PSCustomObject]@{ IsBuiltIn = $null; MemberCount = $null; DirectCount = $null; QueryCount = $null }) -Filter 'Empty (Zero Members)' | Should -BeTrue
    }
}

Describe 'Get-CollectionFilterValue' {
    It 'returns All when nothing is selected, the item content for a combo box item, and a string as it is' {
        Add-Type -AssemblyName PresentationFramework
        $cboCollectionFilter = [PSCustomObject]@{ SelectedItem = $null }
        Get-CollectionFilterValue | Should -Be 'All'
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = 'Custom Only'
        $cboCollectionFilter = [PSCustomObject]@{ SelectedItem = $item }
        Get-CollectionFilterValue | Should -Be 'Custom Only'
        $cboCollectionFilter = [PSCustomObject]@{ SelectedItem = 'Has Query Rules' }
        Get-CollectionFilterValue | Should -Be 'Has Query Rules'
    }
}

Describe 'Update-Filter' {
    BeforeEach {
        $script:ActiveView = 'Collections'
        $txtFilter = [PSCustomObject]@{ Text = '' }
        $cboCollectionFilter = [PSCustomObject]@{ SelectedItem = 'All' }
        $gridCollections = [PSCustomObject]@{ ItemsSource = $null }
        $gridOperationalTemplates = [PSCustomObject]@{ ItemsSource = $null }
        $gridParameterizedTemplates = [PSCustomObject]@{ ItemsSource = $null }
        $script:Collections = @(
            [PSCustomObject]@{ Name = 'All Servers'; CollectionID = 'MCM00001'; Comment = 'prod'; IsBuiltIn = $false; MemberCount = 4; DirectCount = 1; QueryCount = 0 },
            [PSCustomObject]@{ Name = 'All Systems'; CollectionID = 'SMS00001'; Comment = $null;  IsBuiltIn = $true;  MemberCount = 9; DirectCount = 0; QueryCount = 0 },
            [PSCustomObject]@{ Name = $null;         CollectionID = 'MCM00003'; Comment = 'Empty one'; IsBuiltIn = $false; MemberCount = 0; DirectCount = 0; QueryCount = 2 })
        $script:OperationalTemplates = @([PSCustomObject]@{ Name = 'Clients | All'; Category = 'Clients' }, [PSCustomObject]@{ Name = 'Disk low'; Category = 'Hardware' })
        $script:ParameterizedTemplates = @([PSCustomObject]@{ Name = 'Software by name'; Category = 'Software' })
    }

    It 'Collections view: text "<Text>" and filter "<Filter>" show <Expected>' -ForEach @(
        @{ Text = '';          Filter = 'All';                  Expected = 'MCM00001,SMS00001,MCM00003' }
        @{ Text = 'SERVERS';   Filter = 'All';                  Expected = 'MCM00001' }
        @{ Text = 'sms0';      Filter = 'All';                  Expected = 'SMS00001' }
        @{ Text = 'prod';      Filter = 'All';                  Expected = 'MCM00001' }
        @{ Text = '  empty ';  Filter = 'All';                  Expected = 'MCM00003' }
        @{ Text = 'zzz';       Filter = 'All';                  Expected = '' }
        @{ Text = '';          Filter = 'Built-in Only';        Expected = 'SMS00001' }
        @{ Text = '';          Filter = 'Custom Only';          Expected = 'MCM00001,MCM00003' }
        @{ Text = '';          Filter = 'Empty (Zero Members)'; Expected = 'MCM00003' }
        @{ Text = 'all';       Filter = 'Custom Only';          Expected = 'MCM00001' }
    ) {
        $txtFilter.Text = $Text
        $cboCollectionFilter.SelectedItem = $Filter
        Update-Filter
        (@($gridCollections.ItemsSource) | ForEach-Object CollectionID) -join ',' | Should -Be $Expected
    }

    It 'treats the filter text <Text> as plain text' -ForEach @(@{ Text = '.*' }, @{ Text = '[' }, @{ Text = '(' }, @{ Text = '%' }, @{ Text = "'" }) {
        $txtFilter.Text = $Text
        { Update-Filter } | Should -Not -Throw
        @($gridCollections.ItemsSource).Count | Should -Be 0
    }

    It 'Templates view: text "<Text>" shows <Op> operational and <Pa> parameterized templates' -ForEach @(
        @{ Text = '';         Op = 2; Pa = 1 }
        @{ Text = 'clients';  Op = 1; Pa = 0 }
        @{ Text = 'SOFTWARE'; Op = 0; Pa = 1 }
        @{ Text = 'disk';     Op = 1; Pa = 0 }
        @{ Text = 'nothing';  Op = 0; Pa = 0 }
    ) {
        $script:ActiveView = 'Templates'
        $txtFilter.Text = $Text
        Update-Filter
        @($gridOperationalTemplates.ItemsSource).Count | Should -Be $Op
        @($gridParameterizedTemplates.ItemsSource).Count | Should -Be $Pa
    }

    It 'WQL Editor view: leaves the grids alone' {
        $script:ActiveView = 'WQL Editor'
        $gridCollections.ItemsSource = 'unchanged'
        Update-Filter
        $gridCollections.ItemsSource | Should -Be 'unchanged'
    }
}

Describe 'Update-StatusBarSummary' {
    BeforeEach {
        function Set-StatusText { param([string]$Text) $script:StatusText = $Text }
        $global:Prefs = @{ SiteCode = 'MCM'; SMSProvider = 'cm01' }
        $script:IsConnected = $false
        $script:CollectionInventoryLoaded = $false
        $script:RawCollections = @(); $script:Collections = @(); $script:OperationalTemplates = @(); $script:ParameterizedTemplates = @()
        $script:LastRefreshTime = $null
        $script:StatusText = $null
    }

    AfterAll { Remove-Variable -Name Prefs -Scope Global -ErrorAction SilentlyContinue }

    It 'says what to do when <Case>' -ForEach @(
        @{ Case = 'the site code is missing'; Site = ''; Provider = 'cm01'; Expected = 'Open Options to configure site code and SMS provider' }
        @{ Case = 'the provider is missing'; Site = 'MCM'; Provider = ''; Expected = 'Open Options to configure site code and SMS provider' }
        @{ Case = 'both are set'; Site = 'MCM'; Provider = 'cm01'; Expected = 'Connect to the site, or refresh to load the collection inventory.' }
    ) {
        $global:Prefs = @{ SiteCode = $Site; SMSProvider = $Provider }
        Update-StatusBarSummary
        $script:StatusText | Should -Be $Expected
    }

    It 'names the site when connected' {
        $script:IsConnected = $true
        Update-StatusBarSummary
        $script:StatusText | Should -Be 'Connected to MCM'
    }

    It 'shows the inventory, the templates and the refresh time' {
        $script:IsConnected = $true
        $script:CollectionInventoryLoaded = $true
        $script:RawCollections = @(1, 2, 3)
        $script:OperationalTemplates = @(1, 2); $script:ParameterizedTemplates = @(1)
        $script:LastRefreshTime = [datetime]'2026-11-06T09:08:07'
        Update-StatusBarSummary
        $script:StatusText | Should -Be 'Connected to MCM   |   3 collections   |   2 operational templates   |   1 parameterized templates   |   last refresh 09:08:07'
    }

    It 'counts the targeted collections when the inventory is not loaded' {
        $script:Collections = @(1, 2)
        Update-StatusBarSummary
        $script:StatusText | Should -Match '2 targeted collection\(s\)'
    }
}

Describe 'Get-ActiveExportInfo' {
    It 'exports the grid on the Collections view with its columns, and nothing elsewhere' {
        $gridCollections = [PSCustomObject]@{ ItemsSource = 'rows' }
        $script:ActiveView = 'Collections'
        $i = Get-ActiveExportInfo
        $i.Name | Should -Be 'Collections'
        $i.Rows | Should -Be 'rows'
        $i.Columns | Should -Be @('Name', 'CollectionID', 'MemberCount', 'LimitingCollection', 'RefreshType', 'Comment')
        $script:ActiveView = 'Templates'
        Get-ActiveExportInfo | Should -BeNullOrEmpty
    }
}

Describe 'Preferences file' {
    BeforeEach { $global:PrefsPath = Join-Path $TestDrive ('prefs-{0}.json' -f [guid]::NewGuid().ToString('N')) }
    AfterAll { Remove-Variable -Name PrefsPath -Scope Global -ErrorAction SilentlyContinue }

    It 'gives the defaults on first run' {
        $p = Get-CmPreferences
        $p.DarkMode | Should -BeTrue
        $p.SiteCode | Should -Be ''
        $p.SMSProvider | Should -Be ''
    }

    It 'gives the defaults for a <Case> file' -ForEach @(
        @{ Case = 'corrupt'; Content = '{ not json' }
        @{ Case = 'empty'; Content = '' }
        @{ Case = 'array'; Content = '[1,2,3]' }
    ) {
        Set-Content -LiteralPath $global:PrefsPath -Value $Content
        (Get-CmPreferences).SiteCode | Should -Be ''
    }

    It 'reads a preferences file that an older build wrote' {
        # The file holds the site code, the provider, the theme and the load timeout. No label of the window is saved in it.
        Set-Content -LiteralPath $global:PrefsPath -Value '{ "DarkMode": false, "SiteCode": "MCM", "SMSProvider": "cm01.contoso.com", "LoadTimeoutSeconds": 240 }'
        $p = Get-CmPreferences
        $p.DarkMode | Should -BeFalse
        $p.SiteCode | Should -Be 'MCM'
        $p.SMSProvider | Should -Be 'cm01.contoso.com'
        $p.LoadTimeoutSeconds | Should -Be 240
    }

    It 'ignores a key it does not know' {
        Set-Content -LiteralPath $global:PrefsPath -Value '{ "SiteCode": "MCM", "Evil": "x" }'
        $p = Get-CmPreferences
        $p.SiteCode | Should -Be 'MCM'
        $p.ContainsKey('Evil') | Should -BeFalse
    }

    It 'round-trips the value <Value>' -ForEach @(@{ Value = 'MCM' }, @{ Value = ('' + [char]0x00DC + 'n' + [char]0x00EF + '-' + [char]0x65E5 + [char]0x672C) }, @{ Value = 'a "q" \ b' }, @{ Value = ('x' * 5000) }) {
        Save-CmPreferences -Prefs @{ DarkMode = $false; SiteCode = $Value; SMSProvider = 'cm01' }
        $p = Get-CmPreferences
        $p.SiteCode | Should -Be $Value
        $p.DarkMode | Should -BeFalse
    }

    It 'does not throw when the file cannot be written' {
        $global:PrefsPath = Join-Path $TestDrive 'dir-in-the-way'
        New-Item -ItemType Directory -Path $global:PrefsPath | Out-Null
        { Save-CmPreferences -Prefs @{ DarkMode = $true; SiteCode = 'X'; SMSProvider = '' } } | Should -Not -Throw
    }

    It 'writes a warning to the log when the settings are not saved' {
        Mock Write-Log { }
        $global:PrefsPath = Join-Path $TestDrive 'warn-save'
        New-Item -ItemType Directory -Path $global:PrefsPath | Out-Null
        Save-CmPreferences -Prefs @{ DarkMode = $true; SiteCode = 'X'; SMSProvider = '' }
        Should -Invoke Write-Log -Times 1 -Exactly -ParameterFilter { $Level -eq 'WARN' }
    }

    It 'writes no warning when the settings are saved' {
        Mock Write-Log { }
        $global:PrefsPath = Join-Path $TestDrive 'warn-save-ok\prefs.json'
        Save-CmPreferences -Prefs @{ DarkMode = $true; SiteCode = 'X'; SMSProvider = '' }
        Should -Invoke Write-Log -Times 0 -Exactly
    }
}

Describe 'Script contract' {
    It 'calls only commands that exist' {
        $own = @($script:Ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object Name)
        $called = @($script:Ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] }, $true) |
                ForEach-Object { $_.GetCommandName() } | Where-Object { $_ } | Sort-Object -Unique)
        Import-Module (Join-Path $script:AppRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking -ErrorAction SilentlyContinue
        $missing = @($called | Where-Object { $_ -notin $own -and -not (Get-Command $_ -ErrorAction SilentlyContinue) })
        $missing | Where-Object { $_ -notmatch '^(Get|Set|New|Remove|Start|Invoke|Add|Copy)-CM' } | Should -BeNullOrEmpty
    }
}
