BeforeAll {
    $script:BatchShell = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot '..') -Filter 'start-*.ps1' | Select-Object -First 1
    $script:BatchAst = [System.Management.Automation.Language.Parser]::ParseFile($script:BatchShell.FullName, [ref]$null, [ref]$null)
    $script:BatchDialog = $script:BatchAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Show-AddDirectMembersDialog' }, $true) | Select-Object -First 1
    $script:BatchSource = $script:BatchDialog.Extent.Text
}

Describe 'Add direct members dialog guard' {
    It 'passes evaluated worker arguments in one expression array' {
        $calls = @($script:BatchDialog.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-SuiteBgWork' }, $true))
        $calls.Count | Should -Be 2
        foreach ($call in $calls) {
            $elements = @($call.CommandElements)
            $argIndex = -1
            for ($i = 0; $i -lt $elements.Count; $i++) { if ($elements[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $elements[$i].ParameterName -eq 'ArgumentList') { $argIndex = $i + 1; break } }
            $argIndex | Should -BeGreaterThan 0
            $elements[$argIndex] | Should -BeOfType ([System.Management.Automation.Language.ParenExpressionAst])
            $elements[$argIndex].Pipeline.PipelineElements[0].Expression.GetType().Name | Should -Be 'ArrayExpressionAst'
        }
    }

    It 'keeps Cancel enabled while the write runs' {
        $writeStart = [regex]::Match($script:BatchSource, '(?s)\$state\.Write = Start-SuiteBgWork.*?-ScriptBlock').Value
        $writeStart | Should -Match '\$btnBatchCancel\.Content = ''Cancel Remaining'''
        $script:BatchSource | Should -Not -Match 'foreach \(\$button in @\(\$btnBatchPreview, \$btnBatchAdd, \$btnBatchCancel\)\) \{ \$button\.IsEnabled = \$false \}'
        $script:BatchSource | Should -Match '\$state\.Write\.State\[''Cancel''\] = \$true'
    }

    It 'uses a bounded confirmation after the full device plan is displayed' {
        $script:BatchSource | Should -Match '\$message = "Add \$\(\$devices\.Count\) resolved devices'
        $script:BatchSource | Should -Match 'Show-ConfirmDialog -Title ''Add Direct Members'' -Message \$message'
        $script:BatchSource | Should -Not -Match '\$names = @\(\$devices'
    }

    It 'retains prior successes so closing after a retry refreshes the parent list' {
        $script:BatchSource | Should -Match '\$state\.Added = \$state\.Added -or \(\$added\.Count -gt 0\)'
    }
}
