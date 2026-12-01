#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Guard tests for control tooltips. They parse the XAML and the XAML here-strings of the script.
# They create no WPF control and open no window, so they run on Windows PowerShell 5.1 and on
# PowerShell 7.
#
# Rule: every control in the audited list has a ToolTip that is not empty, is ASCII, ends in a
# period and is not longer than 200 characters.
#
# A control that is not in the list needs no tooltip: OK, Cancel, Close and the other dialog buttons
# whose label says it all, read-only detail and log boxes, grid columns, and the other controls of
# the audit. To audit a new control, add a row to $script:Audited.

BeforeDiscovery {
    # File: path under the repository root. Name: the x:Name of the control, or Tab:<header text>
    # for a TabItem that has no name.
    $script:Audited = @(
        @{ File = 'MainWindow.xaml'; Name = 'txtFilter' }
        @{ File = 'MainWindow.xaml'; Name = 'Tab:Collections' }
        @{ File = 'MainWindow.xaml'; Name = 'txtWqlCollectionId' }
        @{ File = 'MainWindow.xaml'; Name = 'txtWqlTreeFilter' }
        @{ File = 'MainWindow.xaml'; Name = 'tabSiteQueries' }
        @{ File = 'MainWindow.xaml'; Name = 'txtSavedQueryFilter' }
        @{ File = 'MainWindow.xaml'; Name = 'txtSavedQueryName' }
        @{ File = 'MainWindow.xaml'; Name = 'txtSavedQueryComment' }
        @{ File = 'MainWindow.xaml'; Name = 'lstWqlRules' }
        @{ File = 'MainWindow.xaml'; Name = 'txtRuleName' }
        @{ File = 'MainWindow.xaml'; Name = 'txtWqlEditor' }
        @{ File = 'MainWindow.xaml'; Name = 'Tab:Operational' }
        @{ File = 'MainWindow.xaml'; Name = 'Tab:Parameterized' }
        @{ File = 'MainWindow.xaml'; Name = 'btnCancelWork' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'txtName' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'txtComment' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'cboRefresh' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'txtNewName' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'txtAddDevice' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'btnAddDevice' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'btnRemoveSel' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'btnReloadMembers' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'txtRuleName' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'btnCatConnection' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'btnCatAbout' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'txtSiteCode' }
        @{ File = 'start-collectionmanager.ps1'; Name = 'txtSmsProvider' }
    )
}

BeforeAll {
    $script:Root = Split-Path -Path $PSScriptRoot -Parent
    $script:XamlNs = 'http://schemas.microsoft.com/winfx/2006/xaml'

    # The XAML documents of one file: the file itself for a .xaml file, each XAML here-string for a script.
    function Get-XamlDocument {
        param([string]$File)
        $path = Join-Path $script:Root $File
        $text = [IO.File]::ReadAllText($path)
        $chunks = New-Object System.Collections.Generic.List[string]
        if ($File -like '*.xaml') { $chunks.Add($text) }
        else {
            foreach ($m in [regex]::Matches($text, "(?ms)@(?:'|`")[ \t]*\r?\n(\s*<.*?)\r?\n(?:'|`")@")) { $chunks.Add($m.Groups[1].Value) }
        }
        $docs = New-Object System.Collections.Generic.List[object]
        foreach ($c in $chunks) {
            $x = New-Object System.Xml.XmlDocument
            $err = ''
            try { $x.LoadXml($c) }
            catch {
                $wrapped = '<Wrap xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" xmlns:Controls="http://metro.mahapps.com/winfx/xaml/controls">' + ($c -replace '^\s*<\?xml[^>]*\?>', '') + '</Wrap>'
                try { $x.LoadXml($wrapped) } catch { $err = $_.Exception.Message }
            }
            $docs.Add([pscustomobject]@{ Xml = $x; ParseError = $err })
        }
        $docs.ToArray()
    }

    # The elements of a file that carry the name. Tab:<text> finds the TabItem whose header text is <text>.
    function Get-NamedElement {
        param([string]$File, [string]$Name)
        $found = New-Object System.Collections.Generic.List[object]
        foreach ($doc in @(Get-XamlDocument -File $File)) {
            if ($doc.ParseError) { continue }
            if ($Name -like 'Tab:*') {
                $header = $Name.Substring(4)
                foreach ($tab in @($doc.Xml.SelectNodes('//*[local-name()="TabItem"]'))) {
                    if (@($tab.SelectNodes('./*[local-name()="TabItem.Header"]/*[local-name()="TextBlock"][@Text="' + $header + '"]')).Count -gt 0) { $found.Add($tab) }
                }
            }
            else {
                foreach ($el in @($doc.Xml.SelectNodes('//*[@*[local-name()="Name"]="' + $Name + '"]'))) {
                    if ($el.GetAttribute('Name', $script:XamlNs) -eq $Name) { $found.Add($el) }
                }
            }
        }
        $found.ToArray()
    }
}

Describe 'Tooltips' {
    It 'parses the XAML of every audited file' {
        foreach ($file in @('MainWindow.xaml', 'start-collectionmanager.ps1')) {
            $docs = @(Get-XamlDocument -File $file)
            $docs.Count | Should -BeGreaterThan 0 -Because ('{0} holds XAML' -f $file)
            foreach ($d in $docs) { $d.ParseError | Should -BeNullOrEmpty -Because ('the XAML of {0} parses' -f $file) }
        }
    }

    It 'has a tooltip on <Name> in <File>' -ForEach $script:Audited {
        $elements = @(Get-NamedElement -File $File -Name $Name)
        $elements.Count | Should -BeGreaterThan 0 -Because ('{0} exists in {1}' -f $Name, $File)
        foreach ($el in $elements) {
            $tip = $el.GetAttribute('ToolTip')
            $tip | Should -Not -BeNullOrEmpty -Because ('{0} needs a tooltip' -f $Name)
            $tip | Should -Match '^[\x20-\x7E]+$' -Because ('the tooltip of {0} is ASCII' -f $Name)
            $tip | Should -Match '\.$' -Because ('the tooltip of {0} ends in a period' -f $Name)
            $tip.Length | Should -BeLessOrEqual 200 -Because ('the tooltip of {0} is short' -f $Name)
        }
    }
}

Describe 'Tooltips of the controls that the script builds in code and of the dialog XAML' {
    BeforeAll {
        $script:CtRoot = Split-Path -Parent $PSScriptRoot
        $path = (Get-ChildItem -LiteralPath $script:CtRoot -Filter 'start-*.ps1' | Select-Object -First 1).FullName
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $types = 'Button|TextBox|PasswordBox|CheckBox|RadioButton|ComboBox|ListBox|MenuItem|DatePicker|Slider|ToggleButton|ToggleSwitch|NumericUpDown|DateTimePicker'
        # A control with one of these labels needs no tooltip.
        $exempt = 'Close', 'Cancel', 'OK', 'Continue'
        # Navigation and data lists, and boxes that only show a message.
        $exemptNames = 'lstNav', 'lstGroups', 'txtMsg'
        $assignments = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true))
        $script:CtCode = @(foreach ($a in $assignments) {
                if ($a.Right.Extent.Text.Trim() -notmatch "^(New-Object\s+(System\.Windows\.Controls|MahApps\.Metro\.Controls)\.($types)\b|\[(System\.)?Windows\.Controls\.($types)\]::new\()") { continue }
                $var = $a.Left.Extent.Text
                $scope = $a.Parent
                while ($scope.Parent -and $scope -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $scope = $scope.Parent }
                $inScope = @($scope.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true))
                $tips = @($inScope | Where-Object { $_.Left.Extent.Text -eq "$var.ToolTip" } | ForEach-Object { $_.Right.Extent.Text.Trim() })
                $labels = @($inScope | Where-Object { $_.Left.Extent.Text -in "$var.Content", "$var.Header" } | ForEach-Object { $_.Right.Extent.Text.Trim().Trim("'") })
                [pscustomobject]@{ Name = $var; Line = $a.Extent.StartLineNumber; Tips = $tips; Exempt = [bool](@($labels | Where-Object { $_ -in $exempt }).Count) }
            })
        $script:CtDocuments = 0
        $script:CtXaml = @(foreach ($n in $ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.StringConstantExpressionAst] -or $x -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true)) {
                if ($n.Value -notmatch '^\s*<[^>]*xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"') { continue }
                [xml]$x = $n.Value.Replace('<!--SHARED_STYLES-->', '')
                $script:CtDocuments++
                foreach ($el in @($x.SelectNodes('//*'))) {
                    if ($el.LocalName -notmatch "^($types)$") { continue }
                    $inTemplate = $false
                    for ($p = $el.ParentNode; $p; $p = $p.ParentNode) { if ($p.LocalName -in 'ControlTemplate', 'Style') { $inTemplate = $true } }
                    $label = $el.GetAttribute('Content')
                    $name = $el.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
                    if ($inTemplate -or $label -in $exempt -or $name -in $exemptNames) { continue }
                    [pscustomobject]@{ Element = $el.LocalName; Name = $name; Label = $label; Line = $n.Extent.StartLineNumber; ToolTip = $el.GetAttribute('ToolTip') }
                }
            })
    }

    It 'gives every control that the script builds in code a tooltip' {
        @($script:CtCode | Where-Object { -not $_.Exempt -and $_.Tips.Count -eq 0 } | ForEach-Object { '{0} (line {1})' -f $_.Name, $_.Line }) | Should -BeNullOrEmpty
    }

    It 'gives every control of the dialog XAML a tooltip' {
        $script:CtDocuments | Should -BeGreaterThan 0 -Because 'the scan must find the dialog XAML'
        @($script:CtXaml | Where-Object { -not $_.ToolTip } | ForEach-Object { '{0} {1} {2} (here-string at line {3})' -f $_.Element, $_.Name, $_.Label, $_.Line }) | Should -BeNullOrEmpty
    }

    It 'writes ConfigMgr in tooltips, never MECM or MCM, in ASCII' {
        $all = @($script:CtCode | ForEach-Object { $_.Tips }) + @($script:CtXaml | ForEach-Object { $_.ToolTip })
        @($all | Where-Object { $_ -cmatch '\b(MECM|MCM)\b' -or $_ -match '[^\x09\x0A\x0D\x20-\x7E]' }) | Should -BeNullOrEmpty
    }
}
