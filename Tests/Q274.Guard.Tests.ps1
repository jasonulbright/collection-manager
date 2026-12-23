# Source guards for the Q-274 hardening of the shell script. The handlers need a window, so the
# tests read the script text and check the calls that matter.

BeforeAll {
    $script:Shell = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot '..') -Filter 'start-*.ps1' | Select-Object -First 1
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Shell.FullName, [ref]$null, [ref]$null)
    $script:Source = Get-Content -LiteralPath $script:Shell.FullName -Raw
}

Describe 'Template query expansion' {
    It 'expands the placeholders in one pass through the module function' {
        $fn = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Update-TemplateExpandedQuery' }, $true)
        $fn.Extent.Text | Should -Match 'Expand-TemplateParameters'
        $fn.Extent.Text | Should -Not -Match '\.Replace\('
    }
}

Describe 'Connection change in Options' {
    BeforeAll {
        $script:Branch = [regex]::Match($script:Source, '(?s)if \(\$connectionChanged\) \{.*?Apply-WqlCollectionSelection').Value
    }

    It 'stops the rules load before it closes the background work' {
        $script:Branch | Should -Not -BeNullOrEmpty
        $script:Branch.IndexOf('Stop-RulesLoad') | Should -BeGreaterOrEqual 0
        $script:Branch.IndexOf('Stop-RulesLoad') | Should -BeLessThan $script:Branch.IndexOf('Dispose-BgWork')
    }

    It 'resets the rules index to a synchronized table' {
        $script:Branch | Should -Match '\$script:CollectionRulesIndex\s*=\s*\[hashtable\]::Synchronized\(@\{\}\)'
        $script:Branch | Should -Not -Match '\$script:CollectionRulesIndex\s*=\s*@\{\}'
    }
}
