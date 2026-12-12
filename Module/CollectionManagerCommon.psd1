@{
    RootModule        = 'CollectionManagerCommon.psm1'
    ModuleVersion     = '2026.12.12.0042'
    GUID              = '3f8e6a52-9d14-4c7b-b0e9-6a1d2c8f5b73'
    Author            = 'Jason Ulbright'
    Description       = 'Collection management and a local WQL editor for Configuration Manager device collections. Query validation runs the query on the site.'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        # Logging and ConfigMgr connection come from the vendored SuiteCommon
        # module (Lib\SuiteCommon), imported globally by the root module.

        # Collection Queries
        'Get-AllDeviceCollections'
        'Get-CollectionRuleSet'
        'Get-CollectionDetail'
        'Get-CollectionQueryRules'
        'Get-SiteSavedQueries'
        'New-SiteSavedQuery'
        'Set-SiteSavedQuery'
        'Remove-SiteSavedQuery'
        'Get-CollectionMembers'

        # Folder hierarchy
        'Get-CMCollectionFolderTree'
        'Get-CMCollectionFolderMap'

        # Collection CRUD
        'New-ManagedCollection'
        'Copy-ManagedCollection'
        'Remove-ManagedCollection'
        'Set-CollectionProperties'

        # Membership Management
        'Add-DirectMember'
        'ConvertTo-DirectMemberNameList'
        'Get-DirectMemberBatchPlan'
        'Add-DirectMemberBatch'
        'Remove-DirectMember'
        'Add-QueryRule'
        'Remove-QueryRule'
        'Update-QueryRule'
        'Add-IncludeRule'
        'Add-ExcludeRule'
        'Invoke-CollectionEvaluation'

        # WQL
        'Test-WqlQuery'
        'Invoke-WqlPreview'
        'ConvertTo-WqlPreviewRows'

        # Templates
        'Get-OperationalTemplates'
        'Get-ParameterizedTemplates'
        'Expand-TemplateParameters'

        # Site data
        'Resolve-CmReportsPath'

        # Export
        'Export-CollectionCsv'
        'Export-CollectionHtml'
    )

    CmdletsToExport   = @()
    VariablesToExport  = @()
    AliasesToExport    = @()
}
