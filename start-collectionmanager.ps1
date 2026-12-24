<#
.SYNOPSIS
    Main window of Collection Manager, a tool that manages Configuration Manager device collections. The WQL editor is local. Validation runs the query on the site.

.DESCRIPTION
    Sidebar navigation across three views (Collections, WQL Editor, Templates),
    inline action bar (Refresh, filter, status filter, exports), modal dialogs
    for Options and per-collection actions, log drawer, and status bar. Status
    shown by a glyph at ThemeForeground (no row-color coloring). Site code
    and SMS Provider configured from the Options sidebar button.

    Requirements:
      - PowerShell 5.1
      - .NET Framework 4.7.2+
      - MahApps.Metro DLLs in .\Lib\
      - CollectionManagerCommon module under .\Module\
      - ConfigurationManager console (provides Get-CMDeviceCollection family)

.NOTES
    ScriptName : start-collectionmanager.ps1
    Version    : 2026.12.24.0046
    Updated    : 2026-11-07
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification='Per feedback_ps_wpf_handler_rules.md and PS51-WPF-001..003: flat-.ps1 GetNewClosure strips $script: scope. $global: survives closure scope-strip and keeps shared mutable state reachable from closure-captured handlers.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification='WPF event handler scriptblocks bind positional sender/args ($s, $e). The sender is required to fulfill the signature even when the handler body does not read it.')]
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

# =============================================================================
# Startup transcript (best-effort).
# =============================================================================
$__txDir = Join-Path $PSScriptRoot 'Logs'
try {
    if (-not (Test-Path -LiteralPath $__txDir)) { New-Item -ItemType Directory -Path $__txDir -Force | Out-Null }
    $__tx = Join-Path $__txDir ('CollectionManager-startup-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Start-Transcript -LiteralPath $__tx -Force | Out-Null
} catch { $null = $_ }

# =============================================================================
# STA guard. WPF requires STA. PS51-WPF-009.
# =============================================================================
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $psExe = (Get-Process -Id $PID).Path
    # This guard runs before the module imports, so SuiteCommon can be missing here.
    if (-not (Get-Command -Name Get-SuiteStaRelaunchArgument -ErrorAction SilentlyContinue)) {
        Import-Module (Join-Path $PSScriptRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
    }
    $fwd   = Get-SuiteStaRelaunchArgument -ScriptPath $PSCommandPath -BoundParameter $PSBoundParameters -Prefix @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA')
    Start-Process -FilePath $psExe -ArgumentList $fwd | Out-Null
    try { Stop-Transcript | Out-Null } catch { $null = $_ }
    exit 0
}

# =============================================================================
# Assemblies.
# =============================================================================
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

$libDir = Join-Path $PSScriptRoot 'Lib'
if (-not (Test-Path -LiteralPath $libDir)) {
    throw "Lib/ directory not found at: $libDir. Re-extract the release zip."
}

Get-ChildItem -LiteralPath $libDir -File -ErrorAction SilentlyContinue |
    Unblock-File -ErrorAction SilentlyContinue

[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'Microsoft.Xaml.Behaviors.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'ControlzEx.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'MahApps.Metro.dll'))

# =============================================================================
# Module import.
# =============================================================================
$__modulePath = Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1'
if (-not (Test-Path -LiteralPath $__modulePath)) {
    throw "Shared module not found at: $__modulePath"
}
Import-Module -Name $__modulePath -Force -DisableNameChecking
if (-not (Get-Command Initialize-Logging -ErrorAction SilentlyContinue)) {
    throw "CollectionManagerCommon imported but Initialize-Logging is not exported."
}

# =============================================================================
# Preferences (CollectionManager.prefs.json next to the script).
# Closure-safe via $global:.
# =============================================================================
$global:PrefsPath = Join-Path $PSScriptRoot 'CollectionManager.prefs.json'

# The site is chosen in the suite launcher. With a site, the first start copies the old site data into
# sites\<SITE>\tools\collection-manager (old files stay). With no site the tool keeps its old paths.
$script:Site = Resolve-SuiteToolSite -Tool 'collection-manager' -ToolRoot $PSScriptRoot -LegacyPrefsPath $global:PrefsPath

function Get-CmPreferences {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Returns the full preferences hashtable by design.')]
    param()
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    # With a site, SiteCode and SMSProvider come from the prefs of the site. The other keys stay in the old file.
    return Read-SuiteToolPrefs -Path $global:PrefsPath -Site $site -SiteKeys @('SiteCode', 'SMSProvider') -Defaults @{
        DarkMode    = $true
        SiteCode    = ''
        SMSProvider = ''
        # Seconds to wait for the collection list before the load stops with a message.
        LoadTimeoutSeconds = 180
    }
}

function Save-CmPreferences {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Writes the full preferences hashtable by design.')]
    param([Parameter(Mandatory)][hashtable]$Prefs)
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    if (-not (Save-SuiteToolPrefs -Path $global:PrefsPath -Settings $Prefs -Site $site -SiteKeys @('SiteCode', 'SMSProvider'))) { try { Write-Log 'The settings were not saved completely. The next save tries again.' -Level WARN -Quiet } catch { $null = $_ } }
}

$global:Prefs = Get-CmPreferences

# The suite launcher hands its site code and provider to each tool it starts. With a site, the site decides and
# these two variables are ignored here. With no site, a value saved in this tool wins and the variable fills an empty one.
if (-not $script:Site.Active) {
    if (-not $global:Prefs.SiteCode    -and $env:SUITE_CM_SITECODE) { $global:Prefs.SiteCode    = [string]$env:SUITE_CM_SITECODE }
    if (-not $global:Prefs.SMSProvider -and $env:SUITE_CM_PROVIDER) { $global:Prefs.SMSProvider = [string]$env:SUITE_CM_PROVIDER }
}

# =============================================================================
# Tool log.
# =============================================================================
$script:ToolLogPath = Join-Path $__txDir ('CollectionManager-{0}.log' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
Initialize-Logging -LogPath $script:ToolLogPath
if ($script:Site.Active) { Write-Log ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder) }
elseif ($script:Site.Reason) { Write-Log ('No site data folder: {0}' -f $script:Site.Reason) }

# =============================================================================
# Load XAML and resolve named elements.
# =============================================================================
$xamlPath = Join-Path $PSScriptRoot 'MainWindow.xaml'
if (-not (Test-Path -LiteralPath $xamlPath)) {
    throw "MainWindow.xaml not found at: $xamlPath"
}
[xml]$xaml = Get-Content -LiteralPath $xamlPath -Raw
$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [System.Windows.Markup.XamlReader]::Load($reader)

$txtAppTitle        = $window.FindName('txtAppTitle')
$txtVersion         = $window.FindName('txtVersion')
# Installed version: the script header is the single source of truth for the
# sidebar label and the About panel.
$script:AppVersion = '0.0.0'
foreach ($headerLine in (Get-Content -LiteralPath $PSCommandPath -TotalCount 80)) {
    if ($headerLine -match '^\s*Version\s*:\s*([0-9][0-9\.]*[0-9])\s*$') { $script:AppVersion = $Matches[1]; break }
}
if ($txtVersion) { $txtVersion.Text = 'v' + $script:AppVersion }
$txtThemeLabel      = $window.FindName('txtThemeLabel')
$toggleTheme        = $window.FindName('toggleTheme')

$btnViewCollections = $window.FindName('btnViewCollections')
$btnViewWqlEditor   = $window.FindName('btnViewWqlEditor')
$btnViewTemplates   = $window.FindName('btnViewTemplates')
$btnOptions         = $window.FindName('btnOptions')

$txtModuleTitle    = $window.FindName('txtModuleTitle')
$txtModuleSubtitle = $window.FindName('txtModuleSubtitle')

$btnConnect           = $window.FindName('btnConnect')
$btnRefresh           = $window.FindName('btnRefresh')
$txtFilter            = $window.FindName('txtFilter')
$cboCollectionFilter  = $window.FindName('cboCollectionFilter')
$btnExportCsv         = $window.FindName('btnExportCsv')
$btnExportHtml        = $window.FindName('btnExportHtml')

$viewCollections = $window.FindName('viewCollections')
$viewWqlEditor   = $window.FindName('viewWqlEditor')
$viewTemplates   = $window.FindName('viewTemplates')

$gridCollections     = $window.FindName('gridCollections')
$tabCollDetail       = $window.FindName('tabCollDetail')
$txtCollProperties   = $window.FindName('txtCollProperties')
$gridDirectMembers   = $window.FindName('gridDirectMembers')
$gridQueryRules      = $window.FindName('gridQueryRules')
$gridIncludeRules    = $window.FindName('gridIncludeRules')
$gridExcludeRules    = $window.FindName('gridExcludeRules')

$btnNewCollection  = $window.FindName('btnNewCollection')
$btnCopyCollection = $window.FindName('btnCopyCollection')
$btnEditMembership = $window.FindName('btnEditMembership')
$btnEvaluateColl   = $window.FindName('btnEvaluateColl')
$btnRemoveColl     = $window.FindName('btnRemoveColl')

$txtWqlTreeFilter      = $window.FindName('txtWqlTreeFilter')
$txtWqlCollectionId    = $window.FindName('txtWqlCollectionId')
$btnOpenWqlCollection  = $window.FindName('btnOpenWqlCollection')
$tabSiteQueries        = $window.FindName('tabSiteQueries')
$tabWqlSource          = $window.FindName('tabWqlSource')
$txtSavedQueryFilter   = $window.FindName('txtSavedQueryFilter')
$gridSavedQueries      = $window.FindName('gridSavedQueries')
$txtSavedQueryName     = $window.FindName('txtSavedQueryName')
$txtSavedQueryComment  = $window.FindName('txtSavedQueryComment')
$txtSavedQueryTargetClass = $window.FindName('txtSavedQueryTargetClass')
$txtSavedQueryLimitId  = $window.FindName('txtSavedQueryLimitId')
$btnRefreshSavedQueries = $window.FindName('btnRefreshSavedQueries')
$btnLoadSavedQuery     = $window.FindName('btnLoadSavedQuery')
$btnSaveSiteQuery      = $window.FindName('btnSaveSiteQuery')
$btnUpdateSiteQuery    = $window.FindName('btnUpdateSiteQuery')
$btnDeleteSiteQuery    = $window.FindName('btnDeleteSiteQuery')
$treeWqlCollections    = $window.FindName('treeWqlCollections')
$txtSelectedColl       = $window.FindName('txtSelectedColl')
$lstWqlRules           = $window.FindName('lstWqlRules')
$btnAddRule        = $window.FindName('btnAddRule')
$btnUpdateRule     = $window.FindName('btnUpdateRule')
$btnRemoveRule     = $window.FindName('btnRemoveRule')
$txtRuleName       = $window.FindName('txtRuleName')
$txtWqlEditor      = $window.FindName('txtWqlEditor')
$btnValidateWql    = $window.FindName('btnValidateWql')
$btnPreviewWql     = $window.FindName('btnPreviewWql')
$txtWqlValidation  = $window.FindName('txtWqlValidation')

$tabTemplateKind             = $window.FindName('tabTemplateKind')
$gridOperationalTemplates    = $window.FindName('gridOperationalTemplates')
$gridParameterizedTemplates  = $window.FindName('gridParameterizedTemplates')
$txtTemplateDescription      = $window.FindName('txtTemplateDescription')
$txtTemplateLimiting         = $window.FindName('txtTemplateLimiting')
$txtTemplateParamsHeader     = $window.FindName('txtTemplateParamsHeader')
$itemsTemplateParams         = $window.FindName('itemsTemplateParams')
$txtTemplateExpandedQuery    = $window.FindName('txtTemplateExpandedQuery')
$btnCopyToWqlEditor          = $window.FindName('btnCopyToWqlEditor')
$btnApplyTemplate            = $window.FindName('btnApplyTemplate')

$progressOverlay  = $window.FindName('progressOverlay')
$btnCancelWork     = $window.FindName('btnCancelWork')
$btnCancelRules    = $window.FindName('btnCancelRules')
$txtProgressTitle = $window.FindName('txtProgressTitle')
$txtProgressStep  = $window.FindName('txtProgressStep')

$lblLogOutput = $window.FindName('lblLogOutput')
$txtLog       = $window.FindName('txtLog')
$txtStatus    = $window.FindName('txtStatus')

$null = $txtAppTitle, $txtVersion, $tabTemplateKind

# =============================================================================
# Log drawer + status bar helpers.
# =============================================================================
function Add-LogLine {
    param([Parameter(Mandatory)][string]$Message)
    $ts = (Get-Date).ToString('HH:mm:ss')
    $line = '{0}  {1}' -f $ts, $Message
    if ([string]::IsNullOrWhiteSpace($txtLog.Text)) {
        $txtLog.Text = $line
    } else {
        $txtLog.AppendText([Environment]::NewLine + $line)
    }
    $txtLog.ScrollToEnd()
}

function Set-StatusText {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only; no external state.')]
    param([Parameter(Mandatory)][string]$Text)
    $txtStatus.Text = $Text
}

function Sync-FooterSite {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only; no external state.')]
    param()
    try { Update-SuiteFooter -Window $window -SiteCode ([string]$global:Prefs.SiteCode) -SiteServer ([string]$global:Prefs.SMSProvider) }
    catch { Write-Log ('Footer: {0}' -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine 'The footer failed. The log file has the details.' }
}

# =============================================================================
# Title-bar drag fallback. PS51-WPF-033. SuiteCommon owns the hook.
# =============================================================================
Install-TitleBarDragFallback -Window $window

# =============================================================================
# Theme setup and toggle. Palette, sidebar, title bar, dialogs: SuiteCommon.
# =============================================================================
[void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel')

$script:ViewButtons = @(
    @{ Name = 'Collections'; Button = $btnViewCollections },
    @{ Name = 'WQL Editor';  Button = $btnViewWqlEditor   },
    @{ Name = 'Templates';   Button = $btnViewTemplates   }
)
$script:ActiveView = 'Collections'

Initialize-SuiteTheme -Window $window `
    -IsDarkGetter { [bool]$global:Prefs['DarkMode'] } `
    -ActiveViewGetter { $script:ActiveView } `
    -ViewButtons $script:ViewButtons `
    -OptionsButton $btnOptions `
    -LogLabel $lblLogOutput

$__startIsDark = [bool]$global:Prefs['DarkMode']
$toggleTheme.IsOn = $__startIsDark
$txtThemeLabel.Text = if ($__startIsDark) { 'Dark Theme' } else { 'Light Theme' }
Update-SidebarButtonTheme
# NOTE: ChangeTheme to a non-default theme + WindowTitleBrush mutation are
# DEFERRED to $window.Add_Loaded. Calling them at script-top breaks the
# title bar's NCHITTEST routing.

$toggleTheme.Add_Toggled({
    $isDark = [bool]$toggleTheme.IsOn
    if ($isDark) {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel')
        $txtThemeLabel.Text = 'Dark Theme'
    } else {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Light.Blue')
        $txtThemeLabel.Text = 'Light Theme'
    }
    $global:Prefs['DarkMode'] = $isDark
    Save-CmPreferences -Prefs $global:Prefs
    Update-SidebarButtonTheme
    Update-TitleBarBrushes
    Add-LogLine ('Theme: {0}' -f $(if ($isDark) { 'dark' } else { 'light' }))
})

# =============================================================================
# View switching.
# =============================================================================
$script:ViewMeta = @{
    'Collections' = @{ Title = 'Collections'; Subtitle = 'Connect for query and collection work. Refresh loads the full collection inventory.' }
    'WQL Editor'  = @{ Title = 'WQL Editor';  Subtitle = 'Open one collection by ID, load saved site queries, or refresh the full inventory. Connect to validate and edit WQL.' }
    'Templates'   = @{ Title = 'Templates';   Subtitle = '238 ready-made operational queries plus 20 parameterized templates. Apply to a collection or copy into the WQL Editor.' }
}

function Set-ActiveView {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates in-window Visibility + header text only.')]
    param([Parameter(Mandatory)][ValidateSet('Collections','WQL Editor','Templates')][string]$View)

    $script:ActiveView = $View

    $viewCollections.Visibility = if ($View -eq 'Collections') { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $viewWqlEditor.Visibility   = if ($View -eq 'WQL Editor')  { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $viewTemplates.Visibility   = if ($View -eq 'Templates')   { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }

    $meta = $script:ViewMeta[$View]
    if ($meta) {
        $txtModuleTitle.Text    = $meta.Title
        $txtModuleSubtitle.Text = $meta.Subtitle
    }

    Update-SidebarButtonTheme
    Update-ActionBarVisibility
    if ($View -eq 'WQL Editor') { Update-WqlTreeFromState -Needle ([string]$txtWqlTreeFilter.Text) }
    Update-Filter
    Update-StatusBarSummary
}

$btnViewCollections.Add_Click({ Set-ActiveView -View 'Collections' })
$btnViewWqlEditor.Add_Click({   Set-ActiveView -View 'WQL Editor'   })
$btnViewTemplates.Add_Click({   Set-ActiveView -View 'Templates'    })

# =============================================================================
# Crash handlers (PS51-WPF-010, PS51-WPF-011, PS51-WPF-025).
# =============================================================================
$global:__crashLog = Join-Path $__txDir ('CollectionManager-crash-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))

$global:__writeCrash = {
    param($Source, $Exception)
    try {
        $lines = @()
        $lines += ('=== ' + $Source + ' @ ' + (Get-Date -Format 'o') + ' ===')
        $lines += ('Type   : ' + $Exception.GetType().FullName)
        $lines += ('Message: ' + $Exception.Message)
        $lines += ('Stack  :')
        $lines += ([string]$Exception.StackTrace).Split([Environment]::NewLine)
        $inner = $Exception.InnerException
        $depth = 1
        while ($inner) {
            $lines += ('--- InnerException depth ' + $depth + ' ---')
            $lines += ('Type   : ' + $inner.GetType().FullName)
            $lines += ('Message: ' + $inner.Message)
            $lines += ('Stack  :')
            $lines += ([string]$inner.StackTrace).Split([Environment]::NewLine)
            $inner = $inner.InnerException
            $depth++
        }
        [System.IO.File]::AppendAllText($global:__crashLog, (($lines -join [Environment]::NewLine) + [Environment]::NewLine))
    } catch { $null = $_ }
}

$window.Dispatcher.Add_UnhandledException({
    param($s, $e)
    & $global:__writeCrash 'DispatcherUnhandledException' $e.Exception
    $e.Handled = $false
})

[AppDomain]::CurrentDomain.Add_UnhandledException({
    param($s, $e)
    & $global:__writeCrash 'AppDomainUnhandledException' ([Exception]$e.ExceptionObject)
})

# =============================================================================
# Glyph mapping per brand: U+2713/U+2717/U+22EF/U+26A0 at ThemeForeground (no colored fills).
# =============================================================================
function Get-CollectionTypeGlyph {
    param($Collection)
    if ($Collection.IsBuiltIn) { return [char]0x22EF }   # U+22EF system-managed, read-only
    return ''
}

# =============================================================================
# State for the collections / templates / WQL editor views.
# =============================================================================
$script:Collections          = @()         # decorated for grid (with TypeGlyph)
$script:RawCollections       = @()         # raw module output
$script:CollectionRulesIndex = @{}         # CollectionID -> @{ Direct=[]; Query=[]; Include=[]; Exclude=[] }
$script:Folders              = @()
$script:FolderById           = @{}
$script:LastRefreshTime      = $null
$script:IsConnected          = $false
$script:CollectionInventoryLoaded = $false
$script:SiteSavedQueries = @()
$script:SiteSavedQueriesLoaded = $false
$script:SelectedSiteSavedQueryId = ''
$script:LoadedSiteSavedQueryId = ''

$script:OperationalTemplates    = @()
$script:ParameterizedTemplates  = @()

$script:CurrentTemplate    = $null         # selected template (operational or parameterized)
$script:CurrentTemplateRow = $null         # bound parameter rows for ItemsControl
$script:CurrentTemplateExpanded = ''       # most recent expanded query

# =============================================================================
# Action bar visibility and status bar summary.
# =============================================================================
function Update-ActionBarVisibility {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Toggles in-window Visibility only.')]
    param()

    switch ($script:ActiveView) {
        'Collections' {
            $cboCollectionFilter.Visibility = [System.Windows.Visibility]::Visible
            $btnExportCsv.Visibility        = [System.Windows.Visibility]::Visible
            $btnExportHtml.Visibility       = [System.Windows.Visibility]::Visible
            $txtFilter.Visibility           = [System.Windows.Visibility]::Visible
            $btnRefresh.Content             = 'Refresh'
            $txtFilter.Tag                  = 'Filter by name, ID, or comment...'
        }
        'WQL Editor' {
            # Hide every action-bar control except connection and Refresh: the in-view tree's
            # own filter textbox handles collection filtering on this view, so
            # the wide global filter would just steal real estate at the top.
            $cboCollectionFilter.Visibility = [System.Windows.Visibility]::Collapsed
            $btnExportCsv.Visibility        = [System.Windows.Visibility]::Collapsed
            $btnExportHtml.Visibility       = [System.Windows.Visibility]::Collapsed
            $txtFilter.Visibility           = [System.Windows.Visibility]::Collapsed
            $btnRefresh.Content             = 'Refresh'
        }
        'Templates' {
            $cboCollectionFilter.Visibility = [System.Windows.Visibility]::Collapsed
            $btnExportCsv.Visibility        = [System.Windows.Visibility]::Collapsed
            $btnExportHtml.Visibility       = [System.Windows.Visibility]::Collapsed
            $txtFilter.Visibility           = [System.Windows.Visibility]::Visible
            $btnRefresh.Content             = 'Reload Templates'
            $txtFilter.Tag                  = 'Filter by category or name...'
        }
    }
    if ($txtFilter.Visibility -eq [System.Windows.Visibility]::Visible) {
        [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtFilter, [string]$txtFilter.Tag)
    }
}

function Update-StatusBarSummary {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only.')]
    param()

    $parts = @()
    if ($script:IsConnected -and $global:Prefs.SiteCode) {
        $parts += "Connected to $($global:Prefs.SiteCode)"
    } elseif (-not $global:Prefs.SiteCode -or -not $global:Prefs.SMSProvider) {
        $parts += 'Open Options to configure site code and SMS Provider'
    } else {
        $parts += 'Connect to the site, or refresh to load the collection inventory.'
    }
    if ($script:CollectionInventoryLoaded) {
        $parts += ('{0} collections' -f @($script:RawCollections).Count)
    } elseif ($script:Collections -and @($script:Collections).Count -gt 0) {
        $parts += ('{0} targeted collection(s)' -f @($script:Collections).Count)
    }
    if ($script:OperationalTemplates -and @($script:OperationalTemplates).Count -gt 0) {
        $parts += ('{0} operational templates' -f @($script:OperationalTemplates).Count)
    }
    if ($script:ParameterizedTemplates -and @($script:ParameterizedTemplates).Count -gt 0) {
        $parts += ('{0} parameterized templates' -f @($script:ParameterizedTemplates).Count)
    }
    if ($script:LastRefreshTime) {
        $parts += ('last refresh {0}' -f $script:LastRefreshTime.ToString('HH:mm:ss'))
    }
    Set-StatusText ($parts -join '   |   ')
}

# =============================================================================
# Filter and detail panels.
# =============================================================================
function Get-CollectionFilterValue {
    if (-not $cboCollectionFilter.SelectedItem) { return 'All' }
    $item = $cboCollectionFilter.SelectedItem
    if ($item -is [System.Windows.Controls.ComboBoxItem]) { return [string]$item.Content }
    return [string]$item
}

function Test-CollectionFilterMatch {
    param($Row, [string]$Filter)
    switch ($Filter) {
        'All'                  { return $true }
        'Built-in Only'        { return [bool]$Row.IsBuiltIn }
        'Custom Only'          { return -not [bool]$Row.IsBuiltIn }
        'Empty (Zero Members)' { return ([int]$Row.MemberCount -eq 0) }
        'Has Direct Members'   { return ([int]$Row.DirectCount -gt 0) }
        'Has Query Rules'      { return ([int]$Row.QueryCount -gt 0) }
        default                { return $true }
    }
}

function Update-Filter {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Recomputes ItemsSource on the active grid only.')]
    param()

    $needle = ([string]$txtFilter.Text).Trim().ToLowerInvariant()

    switch ($script:ActiveView) {
        'Collections' {
            $rows = $script:Collections
            if ($needle) {
                $rows = @($rows | Where-Object {
                    ([string]$_.Name).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.CollectionID).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.Comment).ToLowerInvariant().Contains($needle)
                })
            }
            $filterValue = Get-CollectionFilterValue
            if ($filterValue -ne 'All') {
                $rows = @($rows | Where-Object { Test-CollectionFilterMatch -Row $_ -Filter $filterValue })
            }
            $gridCollections.ItemsSource = $rows
        }
        'WQL Editor' {
            # No-op: the inline tree's own filter (txtWqlTreeFilter) drives
            # filtering on this view. The global filter textbox is hidden.
        }
        'Templates' {
            $opRows = $script:OperationalTemplates
            $paRows = $script:ParameterizedTemplates
            if ($needle) {
                $opRows = @($opRows | Where-Object {
                    ([string]$_.Name).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.Category).ToLowerInvariant().Contains($needle)
                })
                $paRows = @($paRows | Where-Object {
                    ([string]$_.Name).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.Category).ToLowerInvariant().Contains($needle)
                })
            }
            $gridOperationalTemplates.ItemsSource    = $opRows
            $gridParameterizedTemplates.ItemsSource  = $paRows
        }
    }
}

$txtFilter.Add_TextChanged({ Update-Filter })
$cboCollectionFilter.Add_SelectionChanged({ Update-Filter })

# Collection grid -> detail panel
$gridCollections.Add_SelectionChanged({
    $row = $gridCollections.SelectedItem
    if (-not $row) {
        $txtCollProperties.Text = 'Select a collection to see its properties.'
        $gridDirectMembers.ItemsSource = $null
        $gridQueryRules.ItemsSource    = $null
        $gridIncludeRules.ItemsSource  = $null
        $gridExcludeRules.ItemsSource  = $null
        return
    }

    $lines = @(
        ('Name: {0}' -f $row.Name),
        ('Collection ID: {0}' -f $row.CollectionID),
        ('Member Count: {0}' -f $row.MemberCount),
        ('Limiting Collection: {0}' -f $row.LimitingCollection),
        ('Refresh Type: {0}' -f $row.RefreshType),
        ('Built-in: {0}' -f $row.IsBuiltIn),
        '',
        'Comment:',
        $row.Comment
    )
    $txtCollProperties.Text = $lines -join [Environment]::NewLine

    $idx = $script:CollectionRulesIndex[$row.CollectionID]
    if ($idx) {
        $gridQueryRules.ItemsSource    = $idx.Query
        $gridIncludeRules.ItemsSource  = $idx.Include
        $gridExcludeRules.ItemsSource  = $idx.Exclude
    } else {
        $gridQueryRules.ItemsSource    = $null
        $gridIncludeRules.ItemsSource  = $null
        $gridExcludeRules.ItemsSource  = $null
    }

    # Direct members are loaded lazily to keep refresh times bounded for
    # large environments. Triggered when the user picks the Direct Members tab.
    $gridDirectMembers.ItemsSource = $null
    $gridDirectMembers.Tag = $row.CollectionID
})

$tabCollDetail.Add_SelectionChanged({
    if ($tabCollDetail.SelectedIndex -ne 1) { return }   # Direct Members tab
    $collId = [string]$gridDirectMembers.Tag
    if (-not $collId) { return }
    if ($gridDirectMembers.ItemsSource) { return }       # already loaded

    Invoke-LoadDirectMembers -CollectionID $collId
})

# WQL Editor: inline TreeView (left pane) drives rule list + editor on the right.
$script:WqlSelectedCollection = $null

function Apply-WqlCollectionSelection {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates in-window TextBlock + ListBox only.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '', Justification='Apply reads naturally as the action verb here.')]
    param($Collection)
    $script:WqlSelectedCollection = $Collection
    if (-not $Collection) {
        $txtSelectedColl.Text = 'Pick a collection from the tree on the left.'
        $lstWqlRules.ItemsSource = @()
        $lstWqlRules.Tag = @()
        return
    }
    $txtSelectedColl.Text = ('Editing rules in: {0}  ({1}, {2} members)' -f $Collection.Name, $Collection.CollectionID, $Collection.MemberCount)
    $idx = $script:CollectionRulesIndex[$Collection.CollectionID]
    if ($idx) {
        $names = @($idx.Query | ForEach-Object { $_.RuleName })
        $lstWqlRules.Tag = $names
        $lstWqlRules.ItemsSource = $names
    } else {
        $lstWqlRules.Tag = @()
        $lstWqlRules.ItemsSource = @()
    }
    $txtRuleName.Text = ''
    $txtWqlEditor.Text = ''
    $txtWqlValidation.Text = ''
}

function Update-WqlTreeFromState {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Rebuilds the in-window WQL TreeView only.')]
    param([string]$Needle = '')
    if (-not $treeWqlCollections -or $script:ActiveView -ne 'WQL Editor') { return }
    if (-not $script:Collections -or @($script:Collections).Count -eq 0) {
        $treeWqlCollections.Items.Clear()
        return
    }

    $needleLower = ([string]$Needle).Trim().ToLowerInvariant()
    $hasFilter = -not [string]::IsNullOrWhiteSpace($needleLower)
    if (-not $hasFilter -and @($script:Collections).Count -gt 1000) {
        $treeWqlCollections.Items.Clear()
        $hint = New-Object System.Windows.Controls.TreeViewItem
        $hint.Header = ('{0} collections loaded. Filter above or open one by ID.' -f @($script:Collections).Count)
        $hint.IsHitTestVisible = $false
        [void]$treeWqlCollections.Items.Add($hint)
        return 0
    }

    # Build the hierarchy only while the WQL view is visible. Use lists for
    # buckets so a site with thousands of root collections does not repeatedly
    # copy an ever-growing PowerShell array during a refresh.
    $foldersByParent = @{}
    foreach ($folder in @($script:Folders)) {
        $parentId = [int]$folder.ParentID
        if (-not $foldersByParent.ContainsKey($parentId)) {
            $foldersByParent[$parentId] = New-Object 'System.Collections.Generic.List[object]'
        }
        $foldersByParent[$parentId].Add($folder)
    }

    $collectionsByFolder = @{}
    foreach ($collection in @($script:Collections)) {
        $folderId = [int]$collection.FolderID
        if (-not $collectionsByFolder.ContainsKey($folderId)) {
            $collectionsByFolder[$folderId] = New-Object 'System.Collections.Generic.List[object]'
        }
        $collectionsByFolder[$folderId].Add($collection)
    }

    $treeWqlCollections.Items.Clear()
    $script:WqlTreeLeafCount = 0

    $populate = {
        param($ParentNode, [int]$FolderId)
        $any = $false
        $childFolders = if ($foldersByParent.ContainsKey($FolderId)) {
            @($foldersByParent[$FolderId].ToArray() | Sort-Object Name)
        } else { @() }
        foreach ($folder in $childFolders) {
            $folderNode = New-Object System.Windows.Controls.TreeViewItem
            $folderNode.Header = ('[+] {0}' -f $folder.Name)
            $folderNode.Tag = @{ Type = 'Folder'; Object = $folder }
            $folderNode.FontWeight = [System.Windows.FontWeights]::SemiBold
            if ($hasFilter) { $folderNode.IsExpanded = $true }
            $hadAny = & $populate $folderNode ([int]$folder.FolderID)
            if ($hadAny -or -not $hasFilter) {
                [void]$ParentNode.Items.Add($folderNode)
                $any = $true
            }
        }

        $childCollections = if ($collectionsByFolder.ContainsKey($FolderId)) {
            @($collectionsByFolder[$FolderId].ToArray() | Sort-Object Name)
        } else { @() }
        foreach ($collection in $childCollections) {
            if ($hasFilter) {
                $name = ([string]$collection.Name).ToLowerInvariant()
                $id = ([string]$collection.CollectionID).ToLowerInvariant()
                if (-not $name.Contains($needleLower) -and -not $id.Contains($needleLower)) { continue }
            }
            $node = New-Object System.Windows.Controls.TreeViewItem
            $node.Header = ('{0}  ({1}, {2} members)' -f $collection.Name, $collection.CollectionID, $collection.MemberCount)
            $node.Tag = @{ Type = 'Collection'; Object = $collection }
            [void]$ParentNode.Items.Add($node)
            $script:WqlTreeLeafCount++
            $any = $true
        }
        return $any
    }
    $null = & $populate $treeWqlCollections 0
    return $script:WqlTreeLeafCount
}

function Add-CollectionToWqlTree {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Adds one targeted collection node to the visible WQL tree.')]
    param([Parameter(Mandatory)]$Collection)

    if (-not $treeWqlCollections -or $script:ActiveView -ne 'WQL Editor') { return }
    $needle = ([string]$txtWqlTreeFilter.Text).Trim().ToLowerInvariant()
    if ($needle) {
        $name = ([string]$Collection.Name).ToLowerInvariant()
        $id = ([string]$Collection.CollectionID).ToLowerInvariant()
        if (-not $name.Contains($needle) -and -not $id.Contains($needle)) { return }
    }
    foreach ($node in $treeWqlCollections.Items) {
        if ($node.Tag -and $node.Tag.Type -eq 'Collection' -and [string]$node.Tag.Object.CollectionID -eq [string]$Collection.CollectionID) { return }
    }
    $node = New-Object System.Windows.Controls.TreeViewItem
    $node.Header = ('{0}  ({1}, {2} members)' -f $Collection.Name, $Collection.CollectionID, $Collection.MemberCount)
    $node.Tag = @{ Type = 'Collection'; Object = $Collection }
    [void]$treeWqlCollections.Items.Add($node)
}

function Update-SiteSavedQueryList {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Filters the in-window saved-query list only.')]
    param([string]$SelectQueryId = $script:SelectedSiteSavedQueryId)

    if (-not $gridSavedQueries) { return }
    $needle = ([string]$txtSavedQueryFilter.Text).Trim()
    # @() around the whole expression: one match must stay an array, because ItemsSource takes no single object.
    $rows = @(if ($needle) {
        @($script:SiteSavedQueries | Where-Object {
            ([string]$_.Name).IndexOf($needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -or
            ([string]$_.QueryID).IndexOf($needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -or
            ([string]$_.Comment).IndexOf($needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
        })
    } else {
        @($script:SiteSavedQueries)
    })

    $gridSavedQueries.ItemsSource = $rows
    if ($SelectQueryId) {
        $selected = $rows | Where-Object { [string]$_.QueryID -eq $SelectQueryId } | Select-Object -First 1
        if ($selected) {
            $gridSavedQueries.SelectedItem = $selected
            $gridSavedQueries.ScrollIntoView($selected)
            return
        }
    }
    $gridSavedQueries.SelectedItem = $null
    $script:SelectedSiteSavedQueryId = ''
}

# =============================================================================
# Site changes off the UI thread (Q-143)
# =============================================================================
# A change to the site runs in a runspace of its own behind the work dialog of SuiteCommon (Invoke-SuiteUiWork). The
# dialog has Cancel. A call that changes the site is never stopped in the middle: when Cancel comes after the call
# started, the call is not stopped. This function does not know the outcome: the caller reports what changed from the
# real result. -ReadOnly work is dropped at once on Cancel.
$script:SiteActionRunspace = $null

function Invoke-SiteAction {
    # Runs one site call in the background and returns what the script block put in State['Result']. A failure and a
    # cancel that stopped the call before it started are thrown, so the caller reports them as before.
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Message,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [object[]]$ArgumentList = @(),
        [switch]$ReadOnly,
        $Owner = $window
    )
    if (-not $script:SiteActionRunspace -or $script:SiteActionRunspace.RunspaceStateInfo.State -ne 'Opened') {
        $script:SiteActionRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
    }
    $work = Invoke-SuiteUiWork -Owner $Owner -Runspace $script:SiteActionRunspace -Title $Title -Message $Message `
        -ScriptBlock $ScriptBlock -ArgumentList $ArgumentList -ReadOnly:$ReadOnly `
        -SiteCode ([string]$global:Prefs.SiteCode) -SMSProvider ([string]$global:Prefs.SMSProvider)
    if ($work.Abandoned -or $work.State['Cancelled']) {
        # Dropped read-only work, and a Cancel while the connection was made, had not reached the site. A write that was
        # dropped because the window closed can have changed the site, so the text does not say that nothing changed.
        $cancelText = if ($work.Abandoned -and ($ReadOnly -or $work.NoSiteChange)) { 'Cancelled. Nothing was changed.' }
        elseif ($work.Abandoned) { 'The window closed before the call ended. The result is not known. Check the site before you try again.' }
        else { 'Cancelled before the call to the site. Nothing was changed.' }
        Add-LogLine ('{0}: {1}' -f $Title, $cancelText)
        throw $cancelText
    }
    if ($work.Error) { throw $work.Error }
    if ($work.CancelRequested -and -not $ReadOnly) {
        Add-LogLine ('{0}: Cancel was selected after the call to the site started. The call was not stopped.' -f $Title)
    }
    return $work.Result
}

function Sync-SiteSavedQueryCache {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Refreshes the saved-query list from the connected site.')]
    param([string]$SelectQueryId = $script:SelectedSiteSavedQueryId)

    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site before loading saved queries.'
        return $false
    }
    try {
        $script:SiteSavedQueries = @(Invoke-SiteAction -ReadOnly -Title 'Saved Queries' -Message 'Reading the saved queries of the site...' -ScriptBlock {
                param($State)
                $State['Result'] = @(Get-SiteSavedQueries)
            })
        $script:SiteSavedQueriesLoaded = $true
        Update-SiteSavedQueryList -SelectQueryId $SelectQueryId
        $txtWqlValidation.Text = ('Loaded {0} saved site queries.' -f $script:SiteSavedQueries.Count)
        Add-LogLine $txtWqlValidation.Text
        return $true
    } catch {
        $script:SiteSavedQueriesLoaded = $false
        $txtWqlValidation.Text = ('Could not load saved site queries: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
        return $false
    }
}

function Show-SelectedSiteSavedQuery {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Loads one saved query into the in-window WQL editor.')]
    param()

    $query = $gridSavedQueries.SelectedItem
    if (-not $query) {
        $txtWqlValidation.Text = 'Select a saved site query first.'
        return $false
    }
    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site before loading saved queries.'
        return $false
    }

    $txtSavedQueryName.Text = [string]$query.Name
    $txtSavedQueryComment.Text = [string]$query.Comment
    $txtSavedQueryTargetClass.Text = [string]$query.TargetClassName
    $txtSavedQueryLimitId.Text = [string]$query.LimitToCollectionID
    $txtWqlEditor.Text = [string]$query.Expression
    if ([string]::IsNullOrWhiteSpace([string]$txtRuleName.Text)) { $txtRuleName.Text = [string]$query.Name }
    $script:LoadedSiteSavedQueryId = [string]$query.QueryID
    $txtWqlValidation.Text = ('Loaded site query "{0}". Add Rule applies its WQL to the selected collection.' -f $query.Name)
    Add-LogLine $txtWqlValidation.Text
    return $true
}

function Save-NewSiteSavedQuery {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Creates a saved WQL query on the connected Configuration Manager site.')]
    param()

    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site before saving a site query.'
        return $false
    }
    $name = ([string]$txtSavedQueryName.Text).Trim()
    $expression = ([string]$txtWqlEditor.Text).Trim()
    if (-not $name -or -not $expression) {
        $txtWqlValidation.Text = 'Enter a saved query name and WQL before saving.'
        return $false
    }

    try {
        $values = @{
            Name = $name; Expression = $expression; Comment = ([string]$txtSavedQueryComment.Text)
            TargetClassName = ([string]$txtSavedQueryTargetClass.Text).Trim(); LimitToCollectionId = ([string]$txtSavedQueryLimitId.Text).Trim()
        }
        $query = Invoke-SiteAction -Title 'Save Site Query' -Message 'Saving the query to the site...' -ArgumentList $values -ScriptBlock {
            param($State, $Values)
            $State['Result'] = New-SiteSavedQuery @Values
        }
        $script:LoadedSiteSavedQueryId = [string]$query.QueryID
        $script:SelectedSiteSavedQueryId = [string]$query.QueryID
        Add-LogLine ('Saved "{0}" to the site.' -f $query.Name)
        if (Sync-SiteSavedQueryCache -SelectQueryId ([string]$query.QueryID)) {
            $txtWqlValidation.Text = ('Saved "{0}" to the site. Load it later or use Add Rule for a collection.' -f $query.Name)
        }
        return $true
    } catch {
        $txtWqlValidation.Text = ('Save site query failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
        return $false
    }
}

function Update-SelectedSiteSavedQuery {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates a selected saved WQL query on the connected site.')]
    param()

    $selected = $gridSavedQueries.SelectedItem
    if (-not $selected) {
        $txtWqlValidation.Text = 'Select a saved site query to update.'
        return $false
    }
    if ([string]$selected.QueryID -ne $script:LoadedSiteSavedQueryId) {
        $txtWqlValidation.Text = 'Load the selected site query to the editor before updating it.'
        return $false
    }
    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site before updating a site query.'
        return $false
    }

    $name = ([string]$txtSavedQueryName.Text).Trim()
    $expression = ([string]$txtWqlEditor.Text).Trim()
    if (-not $name -or -not $expression) {
        $txtWqlValidation.Text = 'Enter a saved query name and WQL before updating.'
        return $false
    }

    try {
        $values = @{
            QueryId = ([string]$selected.QueryID); Name = $name; Expression = $expression; Comment = ([string]$txtSavedQueryComment.Text)
            TargetClassName = ([string]$txtSavedQueryTargetClass.Text).Trim(); LimitToCollectionId = ([string]$txtSavedQueryLimitId.Text).Trim()
        }
        $query = Invoke-SiteAction -Title 'Update Site Query' -Message 'Updating the query on the site...' -ArgumentList $values -ScriptBlock {
            param($State, $Values)
            $State['Result'] = Set-SiteSavedQuery @Values
        }
        $script:LoadedSiteSavedQueryId = [string]$query.QueryID
        $script:SelectedSiteSavedQueryId = [string]$query.QueryID
        Add-LogLine ('Updated saved site query "{0}".' -f $query.Name)
        if (Sync-SiteSavedQueryCache -SelectQueryId ([string]$query.QueryID)) {
            $txtWqlValidation.Text = ('Updated saved site query "{0}".' -f $query.Name)
        }
        return $true
    } catch {
        $txtWqlValidation.Text = ('Update site query failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
        return $false
    }
}

function Remove-SelectedSiteSavedQuery {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Deletes a selected saved WQL query after an explicit confirmation.')]
    param()

    $query = $gridSavedQueries.SelectedItem
    if (-not $query) {
        $txtWqlValidation.Text = 'Select a saved site query to delete.'
        return $false
    }
    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site before deleting a site query.'
        return $false
    }
    if (-not (Show-ConfirmDialog -Title 'Delete Saved Query' -Message ("Delete the saved query '$($query.Name)' ($($query.QueryID)) from the site?") -Owner $window)) {
        return $false
    }

    try {
        [void](Invoke-SiteAction -Title 'Delete Saved Query' -Message 'Deleting the query from the site...' -ArgumentList ([string]$query.QueryID) -ScriptBlock {
                param($State, $QueryId)
                Remove-SiteSavedQuery -QueryId $QueryId | Out-Null
            })
        if ($script:LoadedSiteSavedQueryId -eq [string]$query.QueryID) { $script:LoadedSiteSavedQueryId = '' }
        $script:SelectedSiteSavedQueryId = ''
        $txtSavedQueryName.Clear()
        $txtSavedQueryComment.Clear()
        $txtSavedQueryTargetClass.Clear()
        $txtSavedQueryLimitId.Clear()
        Add-LogLine ('Deleted saved site query "{0}".' -f $query.Name)
        if (Sync-SiteSavedQueryCache -SelectQueryId '') {
            $txtWqlValidation.Text = ('Deleted saved site query "{0}".' -f $query.Name)
        }
        return $true
    } catch {
        $txtWqlValidation.Text = ('Delete site query failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
        return $false
    }
}

$txtWqlTreeFilter.Add_TextChanged({
    Update-WqlTreeFromState -Needle ([string]$txtWqlTreeFilter.Text)
})

$txtSavedQueryFilter.Add_TextChanged({ Update-SiteSavedQueryList })
$gridSavedQueries.Add_SelectionChanged({
    $query = $gridSavedQueries.SelectedItem
    if (-not $query) {
        $script:SelectedSiteSavedQueryId = ''
        return
    }
    $script:SelectedSiteSavedQueryId = [string]$query.QueryID
    $txtSavedQueryName.Text = [string]$query.Name
    $txtSavedQueryComment.Text = [string]$query.Comment
    $txtSavedQueryTargetClass.Text = [string]$query.TargetClassName
    $txtSavedQueryLimitId.Text = [string]$query.LimitToCollectionID
})
$btnRefreshSavedQueries.Add_Click({ [void](Sync-SiteSavedQueryCache -SelectQueryId '') })
$btnLoadSavedQuery.Add_Click({ [void](Show-SelectedSiteSavedQuery) })
$btnSaveSiteQuery.Add_Click({ [void](Save-NewSiteSavedQuery) })
$btnUpdateSiteQuery.Add_Click({ [void](Update-SelectedSiteSavedQuery) })
$btnDeleteSiteQuery.Add_Click({ [void](Remove-SelectedSiteSavedQuery) })
$tabWqlSource.Add_SelectionChanged({
    param($s, $e)
    if ($e.OriginalSource -ne $tabWqlSource -or $tabWqlSource.SelectedItem -ne $tabSiteQueries) { return }
    if ($script:IsConnected -and -not $script:SiteSavedQueriesLoaded) {
        [void](Sync-SiteSavedQueryCache -SelectQueryId '')
    }
})

$treeWqlCollections.Add_SelectedItemChanged({
    $node = $treeWqlCollections.SelectedItem
    if (-not $node -or -not $node.Tag) { return }
    if ($node.Tag.Type -eq 'Collection') {
        Apply-WqlCollectionSelection -Collection $node.Tag.Object
    }
})

$lstWqlRules.Add_SelectionChanged({
    $name = [string]$lstWqlRules.SelectedItem
    if (-not $name) { return }
    $coll = $script:WqlSelectedCollection
    if (-not $coll) { return }
    $idx = $script:CollectionRulesIndex[$coll.CollectionID]
    if (-not $idx) { return }
    $rule = $idx.Query | Where-Object { $_.RuleName -eq $name } | Select-Object -First 1
    if ($rule) {
        $txtRuleName.Text  = $rule.RuleName
        $txtWqlEditor.Text = $rule.QueryExpression
        $txtWqlValidation.Text = ''
    }
})

# Templates: selection -> populate detail + parameter form
$gridOperationalTemplates.Add_SelectionChanged({
    $row = $gridOperationalTemplates.SelectedItem
    if (-not $row) { return }
    Show-TemplateDetail -Template $row -IsParameterized $false
})

$gridParameterizedTemplates.Add_SelectionChanged({
    $row = $gridParameterizedTemplates.SelectedItem
    if (-not $row) { return }
    Show-TemplateDetail -Template $row -IsParameterized $true
})

function Show-TemplateDetail {
    param([Parameter(Mandatory)]$Template, [bool]$IsParameterized)

    $script:CurrentTemplate = $Template
    $txtTemplateDescription.Text = [string]$Template.Description
    $txtTemplateLimiting.Text    = [string]$Template.LimitingCollection

    if ($IsParameterized -and $Template.Parameters -and @($Template.Parameters).Count -gt 0) {
        $rows = New-Object System.Collections.ObjectModel.ObservableCollection[psobject]
        foreach ($p in @($Template.Parameters)) {
            $obj = [PSCustomObject]@{
                Placeholder = [string]$p.Placeholder
                Label       = [string]$p.Label
                HelpText    = [string]$p.HelpText
                Value       = [string]$p.DefaultValue
            }
            $rows.Add($obj)
        }
        $script:CurrentTemplateRow = $rows
        $itemsTemplateParams.ItemsSource = $rows
        $txtTemplateParamsHeader.Visibility = [System.Windows.Visibility]::Visible

        # Live re-expand when any value changes. ItemsControl bind is two-way;
        # use a CollectionChanged + property-change loop on each row to refresh.
        foreach ($r in $rows) {
            $r | Add-Member -MemberType NoteProperty -Name '__pcb' -Value $null -Force -ErrorAction SilentlyContinue
        }

        Update-TemplateExpandedQuery
    } else {
        $script:CurrentTemplateRow = $null
        $itemsTemplateParams.ItemsSource = $null
        $txtTemplateParamsHeader.Visibility = [System.Windows.Visibility]::Collapsed
        $script:CurrentTemplateExpanded = [string]$Template.Query
        $txtTemplateExpandedQuery.Text = $script:CurrentTemplateExpanded
    }
}

function Update-TemplateExpandedQuery {
    if (-not $script:CurrentTemplate) { return }
    $tpl = $script:CurrentTemplate
    if (-not $script:CurrentTemplateRow) {
        $script:CurrentTemplateExpanded = [string]$tpl.Query
    } else {
        $values = @{}
        foreach ($r in $script:CurrentTemplateRow) {
            $values[[string]$r.Placeholder] = [string]$r.Value
        }
        # One pass: a value that holds another placeholder is not expanded again.
        $expanded = Expand-TemplateParameters -QueryTemplate ([string]$tpl.Query) -ParameterValues $values
        $script:CurrentTemplateExpanded = $expanded
    }
    $txtTemplateExpandedQuery.Text = $script:CurrentTemplateExpanded
}

# Re-expand on textbox edits inside the parameter ItemsControl. The
# ItemsControl binds Value Mode=TwoWay UpdateSourceTrigger=PropertyChanged,
# so each keystroke pushes the new value into the row. We just need to
# trigger Update-TemplateExpandedQuery on any descendant TextBox change.
$itemsTemplateParams.AddHandler(
    [System.Windows.Controls.TextBox]::TextChangedEvent,
    [System.Windows.RoutedEventHandler]{ Update-TemplateExpandedQuery }
)

# =============================================================================
# Background runspace for refresh and lazy member fetch.
# =============================================================================
$script:BgRunspace     = $null
$script:BgPowerShell   = $null
$script:BgInvokeHandle = $null
$script:BgState        = $null
$script:BgTimer        = $null
$script:BgGraveyard    = @()

function Initialize-BgRunspace {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Lazy-init of the background runspace; idempotent.')]
    param()
    if ($script:BgRunspace -and $script:BgRunspace.RunspaceStateInfo.State -eq 'Opened') { return }
    $script:BgRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
}

function Dispose-BgWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '', Justification='Dispose semantics intentional and reads as a single action.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Tears down ephemeral runspace plumbing only.')]
    param()
    $script:BgGraveyard = @(Stop-SuiteBgWork -PowerShell $script:BgPowerShell -Timer $script:BgTimer -Graveyard $script:BgGraveyard)
    $script:BgTimer = $null
    $script:BgPowerShell = $null
    $script:BgInvokeHandle = $null
}

# Cancel stops the running load. The cancel flag lets a worker that reads it stop at its next step; the pipeline is stopped
# without blocking the window, and the background runspace is dropped, so that the next load never queues behind a call
# that is stuck on an unresponsive provider.
function Invoke-CancelWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Stops ephemeral background work only.')]
    param()
    if (-not $script:BgPowerShell) { return }
    if ($script:BgState) { $script:BgState['Cancel'] = $true }
    Dispose-BgWork
    Close-SuiteBgRunspace -Runspace $script:BgRunspace
    $script:BgRunspace = $null
    $script:BgState = $null
    $script:IsConnected = $false
    $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
    $btnConnect.IsEnabled = $true
    $btnRefresh.IsEnabled = $true
    Add-LogLine 'Cancelled. Nothing was changed.'
    Set-StatusText 'Cancelled.'
}$btnCancelWork.Add_Click({ Invoke-CancelWork })

function Invoke-ConnectSite {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Starts a background Configuration Manager connection check only.')]
    param()

    if (-not $global:Prefs.SiteCode -or -not $global:Prefs.SMSProvider) {
        Add-LogLine 'Connect: site code and SMS Provider must be set in Options first.'
        Set-StatusText 'Open Options to configure site code and SMS Provider, then connect.'
        return
    }

    Initialize-BgRunspace
    Dispose-BgWork
    $script:BgState = [hashtable]::Synchronized(@{
        Step     = 'Connecting...'
        Done     = $false
        Result   = $false
        ErrorMsg = $null
    })

    $btnConnect.IsEnabled = $false
    $btnRefresh.IsEnabled = $false
    $txtProgressTitle.Text = 'Connecting to Site'
    $txtProgressStep.Text  = 'Connecting...'
    $progressOverlay.Visibility = [System.Windows.Visibility]::Visible
    Add-LogLine ('Connect: site={0} provider={1}' -f $global:Prefs.SiteCode, $global:Prefs.SMSProvider)
    Set-StatusText 'Connecting to Configuration Manager...'

    $siteCode    = [string]$global:Prefs.SiteCode
    $smsProvider = [string]$global:Prefs.SMSProvider
    $script:BgPowerShell = [powershell]::Create()
    $script:BgPowerShell.Runspace = $script:BgRunspace
    [void]$script:BgPowerShell.AddScript({
        param($SiteCode, $SMSProvider, $State)
        try {
            $State.Step = "Verifying site $SiteCode..."
            $State.Result = [bool](Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider)
            if (-not $State.Result) { $State.ErrorMsg = "Failed to connect to site $SiteCode (provider $SMSProvider)." }
        } catch {
            $State.ErrorMsg = $_.Exception.Message
        } finally {
            $State.Done = $true
        }
    }).AddArgument($siteCode).AddArgument($smsProvider).AddArgument($script:BgState)

    $script:BgInvokeHandle = $script:BgPowerShell.BeginInvoke()
    $script:BgTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:BgTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:BgTimer.Add_Tick({
        if ($script:BgState) {
            $current = [string]$script:BgState.Step
            if ($txtProgressStep.Text -ne $current) { $txtProgressStep.Text = $current }
        }
        if ($script:BgState -and $script:BgState.Done) {
            $script:BgTimer.Stop()
            try { [void]$script:BgPowerShell.EndInvoke($script:BgInvokeHandle) } catch { $null = $_ }
            try { $script:BgPowerShell.Dispose() } catch { $null = $_ }
            $script:BgPowerShell   = $null
            $script:BgInvokeHandle = $null

            $connected = [bool]$script:BgState.Result -and -not $script:BgState.ErrorMsg
            $script:IsConnected = $connected
            $btnConnect.Content = if ($connected) { 'Test Connection' } else { 'Connect Site' }
            $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
            $btnConnect.IsEnabled = $true
            $btnRefresh.IsEnabled = $true
            if ($connected) {
                Add-LogLine ('Connected to site {0}; collection inventory was not loaded.' -f $global:Prefs.SiteCode)
                Set-StatusText ('Connected to {0}. Refresh loads the collection inventory.' -f $global:Prefs.SiteCode)
            } else {
                Add-LogLine ('Connect failed: {0}' -f $script:BgState.ErrorMsg)
                Set-StatusText 'Connection failed.'
            }
            Update-StatusBarSummary
            Sync-FooterSite
        }
    })
    $script:BgTimer.Start()
}

function Invoke-Refresh {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Posts work to the background runspace and arms a DispatcherTimer.')]
    param()

    if ($script:ActiveView -eq 'Templates') {
        # Templates load locally from disk; no ConfigMgr dependency.
        Invoke-LoadTemplates
        return
    }

    if (-not $global:Prefs.SiteCode -or -not $global:Prefs.SMSProvider) {
        Add-LogLine 'Refresh: site code and SMS Provider must be set in Options first.'
        Set-StatusText 'Open Options to configure site code and SMS Provider, then refresh.'
        return
    }

    Initialize-BgRunspace
    Dispose-BgWork

    $script:BgState = [hashtable]::Synchronized(@{
        Step      = 'Connecting...'
        Done      = $false
        Result    = $null
        Connected = $false
        ErrorMsg  = $null
    })
    $script:LoadStarted = Get-Date
    Stop-RulesLoad

    $btnConnect.IsEnabled = $false
    $btnRefresh.IsEnabled = $false
    $txtProgressTitle.Text = 'Loading Collections'
    $txtProgressStep.Text  = 'Connecting...'
    $progressOverlay.Visibility = [System.Windows.Visibility]::Visible
    Add-LogLine ('Refresh: site={0} provider={1}' -f $global:Prefs.SiteCode, $global:Prefs.SMSProvider)
    Set-StatusText 'Refreshing...'

    $siteCode    = [string]$global:Prefs.SiteCode
    $smsProvider = [string]$global:Prefs.SMSProvider

    $script:BgPowerShell = [powershell]::Create()
    $script:BgPowerShell.Runspace = $script:BgRunspace
    [void]$script:BgPowerShell.AddScript({
        param($SiteCode, $SMSProvider, $State)
        try {
            $State.Step = "Verifying site $SiteCode..."
            $ok = Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider
            if (-not $ok) {
                $State.ErrorMsg = "Failed to connect to site $SiteCode (provider $SMSProvider)."
                return
            }
            $State.Connected = $true

            $State.Step = 'Loading folder hierarchy...'
            $folders   = @()
            $folderMap = @{}
            try {
                $folders   = @(Invoke-SuiteCMRead -Description 'Folder hierarchy' -ScriptBlock { Get-CMCollectionFolderTree -SMSProvider $SMSProvider -SiteCode $SiteCode })
                $folderMap = Invoke-SuiteCMRead -Description 'Folder map' -ScriptBlock { Get-CMCollectionFolderMap -SMSProvider $SMSProvider -SiteCode $SiteCode }
            } catch {
                # Non-fatal: if CIM is blocked, picker degrades to a flat root list.
                $folders = @()
                $folderMap = @{}
            }

            $State.Step = 'Loading device collections...'
            $collections = @(Invoke-SuiteCMRead -Description 'Device collections' -ScriptBlock { Get-AllDeviceCollections })

            # Annotate each collection with its FolderID (0 = tree root).
            $collections = @($collections | ForEach-Object {
                $fid = if ($folderMap.ContainsKey([string]$_.CollectionID)) { [int]$folderMap[[string]$_.CollectionID] } else { 0 }
                $_ | Add-Member -MemberType NoteProperty -Name FolderID -Value $fid -Force -PassThru
            })

            # One bulk query returned the list. The rules of each collection are read afterwards in their own runspace
            # (Start-RulesLoad), so that the window shows the list now and the shared runspace is free again.
            $State.Result = [PSCustomObject]@{
                Collections = $collections
                Folders     = $folders
            }
        }
        catch {
            $State.ErrorMsg = $_.Exception.Message
            try { Write-LogErrorRecord -ErrorRecord $_ -Context 'Collection inventory refresh' } catch { $null = $_ }
        }
        finally {
            $State.Done = $true
        }
    }).AddArgument($siteCode).AddArgument($smsProvider).AddArgument($script:BgState)

    $script:BgInvokeHandle = $script:BgPowerShell.BeginInvoke()

    $script:BgTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:BgTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:BgTimer.Add_Tick({
        if ($script:BgState -and -not $script:BgState.Done -and $script:LoadStarted -and ((Get-Date) - $script:LoadStarted).TotalSeconds -gt (Get-LoadTimeoutSeconds)) {
            # The list has a time limit. A provider that does not answer ends the load with a message that says what happened.
            Invoke-CancelWork
            $message = ('Loading the collection list took longer than {0} seconds, so it was stopped. Check the connection to the SMS Provider {1}, then refresh again.' -f (Get-LoadTimeoutSeconds), $global:Prefs.SMSProvider)
            Add-LogLine $message
            Set-StatusText $message
            return
        }
        if ($script:BgState) {
            $current = [string]$script:BgState.Step
            if ($txtProgressStep.Text -ne $current) { $txtProgressStep.Text = $current }
        }
        if ($script:BgState -and $script:BgState.Done) {
            $script:BgTimer.Stop()
            try { [void]$script:BgPowerShell.EndInvoke($script:BgInvokeHandle) } catch { $null = $_ }
            try { $script:BgPowerShell.Dispose() } catch { $null = $_ }
            $script:BgPowerShell   = $null
            $script:BgInvokeHandle = $null

            if ($script:BgState.ErrorMsg) {
                $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
                $btnConnect.IsEnabled = $true
                $btnRefresh.IsEnabled = $true
                $script:IsConnected = [bool]$script:BgState.Connected
                $btnConnect.Content = if ($script:IsConnected) { 'Test Connection' } else { 'Connect Site' }
                Add-LogLine ('Refresh failed: {0}' -f $script:BgState.ErrorMsg)
                Set-StatusText $(if ($script:IsConnected) { 'Connected, but the collection inventory could not be loaded.' } else { 'Refresh failed.' })
                Update-StatusBarSummary
                return
            }

            $script:IsConnected = $true
            $btnConnect.Content = 'Test Connection'
            $r = $script:BgState.Result
            $script:RawCollections       = @($r.Collections)
            $script:CollectionRulesIndex = [hashtable]::Synchronized(@{})
            $script:Folders              = @($r.Folders)
            $script:FolderById           = @{}
            foreach ($f in $script:Folders) { $script:FolderById[[int]$f.FolderID] = $f }
            $script:LastRefreshTime      = Get-Date
            $script:CollectionInventoryLoaded = $true

            $script:Collections = @($script:RawCollections | ForEach-Object {
                $idx = $script:CollectionRulesIndex[$_.CollectionID]
                $directCount = if ($idx) { @($idx.Direct).Count }  else { $null }
                $queryCount  = if ($idx) { @($idx.Query).Count }   else { $null }
                [PSCustomObject]@{
                    TypeGlyph          = Get-CollectionTypeGlyph -Collection $_
                    Name               = $_.Name
                    CollectionID       = $_.CollectionID
                    MemberCount        = $_.MemberCount
                    LimitingCollection = $_.LimitToCollectionName
                    RefreshType        = $_.RefreshType
                    Comment            = $_.Comment
                    IsBuiltIn          = $_.IsBuiltIn
                    DirectCount        = $directCount
                    QueryCount         = $queryCount
                    FolderID           = [int]$_.FolderID
                }
            })

            $gridCollections.ItemsSource = $script:Collections

            # Repaint the inline WQL Editor tree from the freshly-loaded state.
            Update-WqlTreeFromState -Needle ([string]$txtWqlTreeFilter.Text)
            # Re-apply the previously-selected collection's rule list, if any.
            if ($script:WqlSelectedCollection) {
                $reselected = $script:Collections | Where-Object { $_.CollectionID -eq $script:WqlSelectedCollection.CollectionID } | Select-Object -First 1
                if ($reselected) { Apply-WqlCollectionSelection -Collection $reselected }
                else { Apply-WqlCollectionSelection -Collection $null }
            }

            Update-Filter
            Update-StatusBarSummary

            $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
            $btnConnect.IsEnabled = $true
            $btnRefresh.IsEnabled = $true

            Add-LogLine ('Loaded {0} collections. Loading the rules of each collection in the background.' -f @($script:RawCollections).Count)
            Start-RulesLoad
        }
    })
    $script:BgTimer.Start()
}

# The time limit for the collection list. The preferences file holds LoadTimeoutSeconds (1 or more); the default is 180 seconds.
function Get-LoadTimeoutSeconds {
    $value = 0
    try { $value = [int]$global:Prefs['LoadTimeoutSeconds'] } catch { $value = 0 }
    if ($value -lt 1) { $value = 180 }
    return $value
}

# The rules of each collection (direct, query, include, exclude) cost one provider round trip per collection. They are read after the
# list is on screen, one collection at a time, in a runspace of their own: the window stays free, the shared runspace is not
# held, and the counts fill in as they arrive. A new refresh, or closing the window, stops the pass.
function Start-RulesLoad {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Starts a read-only background pass.')]
    param()
    Stop-RulesLoad
    $ids = @($script:RawCollections | ForEach-Object { [string]$_.CollectionID })
    if ($ids.Count -eq 0) { return }
    # Four workers read the rules in parallel, each in a runspace of its own and each every fourth collection. The provider answers
    # the reads side by side, so the pass takes about a quarter of the time.
    $workers = 4
    $script:RulesState = [hashtable]::Synchronized(@{ Total = $ids.Count; DoneN = [int[]]::new($workers); FailedN = [int[]]::new($workers); FinishedN = [int[]]::new($workers); FirstError = ''; Workers = $workers; Cancel = $false; Index = $script:CollectionRulesIndex })
    $script:RulesRunspaces = @()
    $script:RulesPowerShells = @()
    # Each worker writes only its own slot of the counter arrays, so that no update is lost.
    $worker = {
        param($SiteCode, $SMSProvider, $State, $Ids, $W)
        try {
            [void](Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider)
            foreach ($id in $Ids) {
                if ($State['Cancel']) { break }
                # Invoke-SuiteCMRead tries a transient fault again (2 s and 6 s later) and logs each attempt.
                try { $State.Index[$id] = Invoke-SuiteCMRead -Description ('Rules of ' + $id) -ScriptBlock { Get-CollectionRuleSet -CollectionId $id }.GetNewClosure() }
                catch {
                    $State.FailedN[$W] = [int]$State.FailedN[$W] + 1
                    if (-not $State.FirstError) { $State.FirstError = ('{0}: {1}' -f $id, $_.Exception.Message) }
                    if ([int]$State.FailedN[$W] -le 3) { try { Write-Log ('Rules of {0}: {1}' -f $id, $_.Exception.Message) } catch { $null = $_ } }
                }
                $State.DoneN[$W] = [int]$State.DoneN[$W] + 1
            }
        }
        catch { $State.FailedN[$W] = [int]$State.FailedN[$W] + @($Ids).Count; $State.DoneN[$W] = [int]$State.DoneN[$W] + @($Ids).Count; try { Write-Log ('Rules load failed: {0}' -f $_.Exception.Message) } catch { $null = $_ } }
        finally { $State.FinishedN[$W] = 1 }
    }
    for ($w = 0; $w -lt $workers; $w++) {
        $mine = @(for ($i = $w; $i -lt $ids.Count; $i += $workers) { $ids[$i] })
        $rs = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript($worker).AddArgument([string]$global:Prefs.SiteCode).AddArgument([string]$global:Prefs.SMSProvider).AddArgument($script:RulesState).AddArgument($mine).AddArgument($w)
        [void]$ps.BeginInvoke()
        $script:RulesRunspaces += $rs
        $script:RulesPowerShells += $ps
    }

    $btnCancelRules.Visibility = [System.Windows.Visibility]::Visible
    $script:RulesTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:RulesTimer.Interval = [TimeSpan]::FromSeconds(1)
    $script:RulesTimer.Add_Tick({
        $rs = $script:RulesState
        if (-not $rs) { return }
        $allFinished = (@($rs.FinishedN | Where-Object { $_ -eq 1 }).Count -ge [int]$rs.Workers)
        $doneNow = [int](($rs.DoneN | Measure-Object -Sum).Sum)
        # The grid is refreshed every 5 seconds at most: a refresh of 2,000 rows costs the window time.
        if ($allFinished -or -not $script:LastCountApply -or ((Get-Date) - $script:LastCountApply).TotalSeconds -ge 5) {
            $script:LastCountApply = Get-Date
            Update-RuleCountsFromIndex
        }
        if ($allFinished) {
            $failed = [int](($rs.FailedN | Measure-Object -Sum).Sum)
            $total = [int]$rs.Total
            $done = $doneNow
            $firstError = [string]$rs.FirstError
            Stop-RulesLoad
            Update-RuleCountsFromIndex -Final
            if ($failed -gt 0) { Add-LogLine ('Rules loaded for {0} of {1} collections; {2} could not be read. First error: {3}' -f ($done - $failed), $total, $failed, $firstError) }
            else { Add-LogLine ('Rules loaded for {0} of {1} collections.' -f $done, $total) }
            Update-StatusBarSummary
        }
        else {
            Set-StatusText ('Loaded {0} collections. Loading rules: {1} of {2}.' -f $rs.Total, $doneNow, $rs.Total)
        }
    })
    $script:RulesTimer.Start()
}

function Stop-RulesLoad {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Stops ephemeral background work only.')]
    param()
    if ($script:RulesTimer) { try { $script:RulesTimer.Stop() } catch { $null = $_ }; $script:RulesTimer = $null }
    if ($script:RulesState) { $script:RulesState['Cancel'] = $true }
    foreach ($ps in @($script:RulesPowerShells)) { try { [void]$ps.BeginStop($null, $null) } catch { $null = $_ } }
    foreach ($rs in @($script:RulesRunspaces)) { try { Close-SuiteBgRunspace -Runspace $rs } catch { $null = $_ } }
    $script:RulesPowerShells = @()
    $script:RulesRunspaces = @()
    $script:RulesState = $null
    $btnCancelRules.Visibility = [System.Windows.Visibility]::Collapsed
}

# The Cancel button next to Refresh stops the rules pass. The list and the rules read so far stay.
function Invoke-CancelRules {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Stops ephemeral background work only.')]
    param()
    $rs = $script:RulesState
    if (-not $rs) { $btnCancelRules.Visibility = [System.Windows.Visibility]::Collapsed; return }
    $done = [int](($rs.DoneN | Measure-Object -Sum).Sum)
    $total = [int]$rs.Total
    Stop-RulesLoad
    Update-RuleCountsFromIndex -Final
    Add-LogLine ('Cancelled: rules read for {0} of {1} collections. The list stays; select Refresh to read the rest.' -f $done, $total)
    Set-StatusText ('Cancelled. Rules read for {0} of {1} collections.' -f $done, $total)
}
$btnCancelRules.Add_Click({ Invoke-CancelRules })

# Copies the rule counts that the rules pass has read so far into the grid rows, and shows the rules of the selected collection when they arrive.
function Update-RuleCountsFromIndex {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates in-window row values only.')]
    param([switch]$Final)

    $changed = $false
    foreach ($row in @($script:Collections)) {
        if ($null -ne $row.DirectCount) { continue }
        $idx = $script:CollectionRulesIndex[[string]$row.CollectionID]
        if (-not $idx) { continue }
        $row.DirectCount = @($idx.Direct).Count
        $row.QueryCount  = @($idx.Query).Count
        $changed = $true
    }
    if (-not $changed) { return }
    try { $gridCollections.Items.Refresh() } catch { $null = $_ }
    $selected = $gridCollections.SelectedItem
    if ($selected -and -not $gridQueryRules.ItemsSource) {
        $idx = $script:CollectionRulesIndex[[string]$selected.CollectionID]
        if ($idx) {
            $gridQueryRules.ItemsSource   = $idx.Query
            $gridIncludeRules.ItemsSource = $idx.Include
            $gridExcludeRules.ItemsSource = $idx.Exclude
        }
    }
    if ($script:WqlSelectedCollection -and @($lstWqlRules.ItemsSource).Count -eq 0) { Apply-WqlCollectionSelection -Collection $script:WqlSelectedCollection }
    if ($Final) { Update-Filter }
}

function Invoke-LoadTemplates {
    Add-LogLine 'Loading templates from disk...'
    try {
        $opPath = Join-Path $PSScriptRoot 'Templates\operational-collections.json'
        $paPath = Join-Path $PSScriptRoot 'Templates\parameterized-templates.json'
        $script:OperationalTemplates = @(Get-OperationalTemplates -TemplatesPath $opPath)
        $script:ParameterizedTemplates = @(Get-ParameterizedTemplates -TemplatesPath $paPath | ForEach-Object {
            $_ | Add-Member -MemberType NoteProperty -Name 'ParameterCount' -Value (@($_.Parameters).Count) -Force -PassThru
        })
        Add-LogLine ('Loaded {0} operational + {1} parameterized templates.' -f @($script:OperationalTemplates).Count, @($script:ParameterizedTemplates).Count)
        $gridOperationalTemplates.ItemsSource    = $script:OperationalTemplates
        $gridParameterizedTemplates.ItemsSource  = $script:ParameterizedTemplates
        Update-StatusBarSummary
    } catch {
        Add-LogLine ('Template load failed: {0}' -f $_.Exception.Message)
    }
}

# The member loads run in their own background runspace, so that a refresh and a member load never wait for each other.
function Get-MemberRunspace {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Lazy-init of the member-load runspace; idempotent.')]
    param()
    if (-not $script:MemberRunspace -or $script:MemberRunspace.RunspaceStateInfo.State -ne 'Opened') {
        $script:MemberRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
    }
    return $script:MemberRunspace
}
function Invoke-LoadDirectMembers {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Posts a one-shot member fetch to the bg runspace.')]
    param([Parameter(Mandatory)][string]$CollectionID)

    if (-not $script:IsConnected) {
        Add-LogLine 'Direct members: connect to the site first.'
        return
    }

    # A new load discards the one that is still running. The load reads the members in ResourceID ranges in the
    # background runspace (retry of transient faults, partial data and a note for a range that fails for good) and the
    # grid fills from a timer, so the window stays usable on a collection of 50,000 members.
    if ($script:MemberLoad) { $script:BgGraveyard = @(Stop-SuiteBgWork -Handle $script:MemberLoad -Discard -Graveyard $script:BgGraveyard); $script:MemberLoad = $null }
    $rows = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
    $gridDirectMembers.ItemsSource = $rows
    $collId = $CollectionID
    $script:MemberLoad = Start-SuiteBgWork -Runspace (Get-MemberRunspace) `
        -ArgumentList $CollectionID, $global:Prefs.SMSProvider, ('root\sms\site_' + $global:Prefs.SiteCode) `
        -ScriptBlock { param($State, $Id, $Provider, $Namespace) Read-SuiteCollectionMember -State $State -CollectionId $Id -ComputerName $Provider -Namespace $Namespace } `
        -OnItem {
            param($chunk, $state)
            if ([string]$gridDirectMembers.Tag -ne [string]$state['CollectionId']) { return }
            foreach ($m in $chunk) { $state['Rows'].Add($m) }
            Set-StatusText ([string]$state['Progress'])
        } `
        -OnDone {
            param($state)
            foreach ($note in @($state['Notes'])) { Add-LogLine ('Direct members: {0}' -f $note) }
            if ($state['Error']) { Add-LogLine ('Direct members load failed: {0}' -f $state['Error']); return }
            if ($state['Cancelled']) { return }
            if ([string]$gridDirectMembers.Tag -eq [string]$state['CollectionId']) {
                Add-LogLine ('Loaded {0} direct members for {1}.' -f $state['Rows'].Count, $state['CollectionId'])
            }
        }
    # The callbacks read their context from the state of the work (they run on the UI thread, in this script's scope).
    $script:MemberLoad.State['Rows'] = $rows
    $script:MemberLoad.State['CollectionId'] = $collId
}
$btnConnect.Add_Click({ Invoke-ConnectSite })
$btnRefresh.Add_Click({ Invoke-Refresh })

# =============================================================================
# WQL editor wiring (validate / preview / add / update / remove).
# =============================================================================
$btnValidateWql.Add_Click({
    $wql = ([string]$txtWqlEditor.Text).Trim()
    if (-not $wql) {
        $txtWqlValidation.Text = 'Enter a WQL query first.'
        return
    }
    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site first.'
        return
    }
    try {
        $result = Invoke-SiteAction -ReadOnly -Title 'Validate Query' -Message 'Checking the query on the site...' -ArgumentList $wql -ScriptBlock {
            param($State, $Wql)
            $State['Result'] = Test-WqlQuery -QueryExpression $Wql
        }
    }
    catch {
        $txtWqlValidation.Text = ('Validate failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
        return
    }
    if ($result.IsValid) {
        $txtWqlValidation.Text = ('OK: query parses ({0} {1} returned).' -f $result.ResultCount, $(if ($result.ResultCount -eq 1) { 'row' } else { 'rows' }))
    } else {
        $txtWqlValidation.Text = ('Invalid: {0}' -f $result.ErrorMessage)
    }
    Add-LogLine ('WQL validate: {0}' -f $txtWqlValidation.Text)
})

# The preview of a query opens a window with the returned rows in a grid, read only. The query runs in a runspace of its own, so
# Cancel can end a long query without dropping the connection of the main background runspace. The window shows at most 200 rows
# and says how many the query returned.
function Show-WqlPreviewDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show; reads as a single action.')]
    param([Parameter(Mandatory)][string]$Wql)

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Preview Results"
    Width="900" Height="520" MinWidth="560" MinHeight="320"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1"
    ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="20,16,20,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock x:Name="txtSummary" Grid.Row="0" FontSize="13" TextWrapping="Wrap" Text="Running the query on the site..."/>
        <ProgressBar x:Name="barRunning" Grid.Row="1" Height="4" Margin="0,8,0,0" IsIndeterminate="True"/>
        <DataGrid x:Name="gridPreview" Grid.Row="2" Margin="0,12,0,0" IsReadOnly="True" AutoGenerateColumns="True"
                  CanUserAddRows="False" CanUserDeleteRows="False" SelectionMode="Single" SelectionUnit="FullRow"
                  HeadersVisibility="Column" GridLinesVisibility="Horizontal" RowHeaderWidth="0" FontSize="11"
                  Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                  Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}"
                  BorderBrush="{DynamicResource MahApps.Brushes.Gray8}" BorderThickness="1"
                  HorizontalGridLinesBrush="{DynamicResource MahApps.Brushes.Gray8}"
                  ToolTip="The rows that the query returns, at most 200 rows."/>
        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnCancel" Content="Cancel" Style="{StaticResource DialogButton}" ToolTip="Stop the running query, or close the dialog when the query has ended."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $txtSummary  = $dlg.FindName('txtSummary')
    $barRunning  = $dlg.FindName('barRunning')
    $gridPreview = $dlg.FindName('gridPreview')
    $btnCancel   = $dlg.FindName('btnCancel')

    $wqlStatus   = $txtWqlValidation
    $siteCode    = [string]$global:Prefs.SiteCode
    $smsProvider = [string]$global:Prefs.SMSProvider
    $limit       = 200
    $state = [hashtable]::Synchronized(@{ Done = $false; Result = $null; ErrorMsg = $null; Cancelled = $false })
    $rs = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript({
        param($Wql, $SiteCode, $SMSProvider, $Limit, $State)
        try {
            if (-not (Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider)) { $State.ErrorMsg = "Failed to connect to site $SiteCode (provider $SMSProvider)."; return }
            $State.Result = Invoke-WqlPreview -QueryExpression $Wql -MaxResults $Limit
        }
        catch { $State.ErrorMsg = $_.Exception.Message }
        finally { $State.Done = $true }
    }).AddArgument($Wql).AddArgument($siteCode).AddArgument($smsProvider).AddArgument($limit).AddArgument($state)
    $handle = $ps.BeginInvoke()

    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(120)
    $finish = {
        $barRunning.Visibility = [System.Windows.Visibility]::Collapsed
        $btnCancel.Content = 'Close'
    }.GetNewClosure()
    $timer.Add_Tick({
        if (-not $state.Done) { return }
        $timer.Stop()
        try { [void]$ps.EndInvoke($handle) } catch { $null = $_ }
        try { $ps.Dispose() } catch { $null = $_ }
        Close-SuiteBgRunspace -Runspace $rs
        & $finish
        $r = $state.Result
        if ($state.ErrorMsg -or ($r -and $r.ErrorMessage)) {
            $msg = if ($state.ErrorMsg) { $state.ErrorMsg } else { $r.ErrorMessage }
            $txtSummary.Text = ('The query failed: {0}' -f $msg)
            Add-LogLine ('WQL preview failed: {0}' -f $msg)
            return
        }
        $total = [int]$r.TotalCount
        $rows = @($r.Rows)
        $table = New-Object System.Data.DataTable
        foreach ($c in @($r.Columns)) { [void]$table.Columns.Add([string]$c, [string]) }
        foreach ($row in $rows) {
            $dr = $table.NewRow()
            foreach ($c in @($r.Columns)) { $dr[[string]$c] = [string]$row.$c }
            [void]$table.Rows.Add($dr)
        }
        $gridPreview.ItemsSource = $table.DefaultView
        $word = if ($total -eq 1) { 'row' } else { 'rows' }
        $txtSummary.Text = if ($total -eq 0) { 'The query returned no rows.' } elseif ($rows.Count -lt $total) { ('Showing {0} of {1} {2}.' -f $rows.Count, $total, $word) } else { ('Showing {0} of {0} {1}.' -f $total, $word) }
        Add-LogLine ('WQL preview: {0}' -f $txtSummary.Text)
        $wqlStatus.Text = ('Preview: {0} {1} returned.' -f $total, $word)
    }.GetNewClosure())
    $btnCancel.Add_Click({
        if (-not $state.Done -and -not $state.Cancelled) {
            $state.Cancelled = $true
            $timer.Stop()
            try { [void]$ps.BeginStop($null, $null) } catch { $null = $_ }
            Close-SuiteBgRunspace -Runspace $rs
            & $finish
            $txtSummary.Text = 'The preview was cancelled.'
            Add-LogLine 'WQL preview cancelled.'
            return
        }
        $dlg.Close()
    }.GetNewClosure())
    $dlg.Add_Closing({
        if (-not $state.Done -and -not $state.Cancelled) {
            $state.Cancelled = $true
            $timer.Stop()
            try { [void]$ps.BeginStop($null, $null) } catch { $null = $_ }
            Close-SuiteBgRunspace -Runspace $rs
        }
    }.GetNewClosure())
    # Escape does what the button does: it cancels a running query, and it closes the window when the query has ended.
    $dlg.Add_PreviewKeyDown({
        if ($_.Key -eq [System.Windows.Input.Key]::Escape) { $_.Handled = $true; $btnCancel.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
    }.GetNewClosure())
    $timer.Start()
    [void]$dlg.ShowDialog()
}

$btnPreviewWql.Add_Click({
    $wql = ([string]$txtWqlEditor.Text).Trim()
    if (-not $wql) {
        $txtWqlValidation.Text = 'Enter a WQL query first.'
        return
    }
    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site first.'
        return
    }
    Show-WqlPreviewDialog -Wql $wql
})

$btnOpenWqlCollection.Add_Click({
    if (-not $script:IsConnected) {
        $txtWqlValidation.Text = 'Connect to the site first.'
        Add-LogLine 'Open Collection: connect to the site first.'
        return
    }

    $collectionId = ([string]$txtWqlCollectionId.Text).Trim()
    if (-not $collectionId) {
        $txtWqlValidation.Text = 'Enter a collection ID.'
        return
    }

    try {
        $detail = Invoke-SiteAction -ReadOnly -Title 'Open Collection' -Message 'Reading the collection...' -ArgumentList $collectionId -ScriptBlock {
            param($State, $CollectionId)
            $State['Result'] = Get-CollectionDetail -CollectionId $CollectionId
        }
        if (-not $detail) {
            $txtWqlValidation.Text = ('Collection {0} was not found.' -f $collectionId)
            return
        }

        $row = $script:Collections | Where-Object { [string]$_.CollectionID -eq $collectionId } | Select-Object -First 1
        $wasInState = [bool]$row
        if (-not $row) {
            $refreshType = switch ([int]$detail.RefreshType) {
                1 { 'Manual' }
                2 { 'Periodic' }
                4 { 'Continuous' }
                6 { 'Both' }
                default { "Unknown ($($detail.RefreshType))" }
            }
            $row = [PSCustomObject]@{
                TypeGlyph          = Get-CollectionTypeGlyph -Collection $detail
                Name               = [string]$detail.Name
                CollectionID       = [string]$detail.CollectionID
                MemberCount        = [int]$detail.MemberCount
                LimitingCollection = [string]$detail.LimitToCollectionName
                RefreshType        = $refreshType
                Comment            = [string]$detail.Comment
                IsBuiltIn          = [bool]$detail.IsBuiltIn
                DirectCount        = [int]$detail.DirectRuleCount
                QueryCount         = [int]$detail.QueryRuleCount
                FolderID           = 0
            }
            $script:Collections = @($script:Collections) + @($row)
        } else {
            $row.DirectCount = [int]$detail.DirectRuleCount
            $row.QueryCount = [int]$detail.QueryRuleCount
        }

        $oldIndex = $script:CollectionRulesIndex[$collectionId]
        if (-not $oldIndex) {
            $oldIndex = @{ Direct = @(); Query = @(); Include = @(); Exclude = @() }
        }
        $oldIndex.Query = @($detail.QueryRules | ForEach-Object {
            [PSCustomObject]@{ RuleName = [string]$_.RuleName; QueryExpression = [string]$_.QueryExpression }
        })
        $script:CollectionRulesIndex[$collectionId] = $oldIndex

        $gridCollections.ItemsSource = $script:Collections
        Update-Filter
        if ($script:CollectionInventoryLoaded -and @($script:Collections).Count -gt 1000) {
            $txtWqlTreeFilter.Text = $collectionId
        }
        if (-not $wasInState) { Add-CollectionToWqlTree -Collection $row }
        Apply-WqlCollectionSelection -Collection $row
        $txtWqlValidation.Text = ('Opened {0} ({1}) without scanning the site.' -f $row.Name, $row.CollectionID)
        Add-LogLine $txtWqlValidation.Text
    } catch {
        $txtWqlValidation.Text = ('Open Collection failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
    }
})

$btnAddRule.Add_Click({
    $coll = $script:WqlSelectedCollection
    $name = ([string]$txtRuleName.Text).Trim()
    $wql  = ([string]$txtWqlEditor.Text).Trim()
    if (-not $coll -or -not $name -or -not $wql) {
        $txtWqlValidation.Text = 'Select a collection and enter rule name + WQL.'
        return
    }
    try {
        [void](Invoke-SiteAction -Title 'Add Rule' -Message 'Adding the query rule...' -ArgumentList ([string]$coll.CollectionID), $name, $wql -ScriptBlock {
                param($State, $CollectionId, $Name, $Wql)
                Add-QueryRule -CollectionId $CollectionId -RuleName $Name -QueryExpression $Wql
            })
        Add-LogLine ('Added rule "{0}" to collection {1}.' -f $name, $coll.Name)
        [void](Update-WqlCollectionRuleState -Collection $coll)
    } catch {
        $txtWqlValidation.Text = ('Add rule failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
    }
})

$btnUpdateRule.Add_Click({
    $coll = $script:WqlSelectedCollection
    $name = ([string]$txtRuleName.Text).Trim()
    $wql  = ([string]$txtWqlEditor.Text).Trim()
    if (-not $coll -or -not $name -or -not $wql) {
        $txtWqlValidation.Text = 'Select a collection and a rule, and enter updated WQL.'
        return
    }
    $oldName = [string]$lstWqlRules.SelectedItem
    if (-not $oldName) { $oldName = $name }
    try {
        [void](Invoke-SiteAction -Title 'Update Rule' -Message 'Replacing the query rule...' -ArgumentList ([string]$coll.CollectionID), $oldName, $name, $wql -ScriptBlock {
                param($State, $CollectionId, $OldName, $NewName, $Wql)
                Update-QueryRule -CollectionId $CollectionId -OldRuleName $OldName -NewRuleName $NewName -NewQueryExpression $Wql
            })
        Add-LogLine ('Updated rule "{0}" -> "{1}" on collection {2}.' -f $oldName, $name, $coll.Name)
        [void](Update-WqlCollectionRuleState -Collection $coll)
    } catch {
        $txtWqlValidation.Text = ('Update rule failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
    }
})

$btnRemoveRule.Add_Click({
    $coll = $script:WqlSelectedCollection
    $name = [string]$lstWqlRules.SelectedItem
    if (-not $coll -or -not $name) {
        $txtWqlValidation.Text = 'Select a collection and a rule to remove.'
        return
    }
    if (-not (Show-ConfirmDialog -Title 'Remove Rule' -Message ("Remove query rule '$name' from '$($coll.Name)'?") -Owner $window)) {
        return
    }
    try {
        [void](Invoke-SiteAction -Title 'Remove Rule' -Message 'Removing the query rule...' -ArgumentList ([string]$coll.CollectionID), $name -ScriptBlock {
                param($State, $CollectionId, $Name)
                Remove-QueryRule -CollectionId $CollectionId -RuleName $Name
            })
        Add-LogLine ('Removed rule "{0}" from collection {1}.' -f $name, $coll.Name)
        [void](Update-WqlCollectionRuleState -Collection $coll)
    } catch {
        $txtWqlValidation.Text = ('Remove rule failed: {0}' -f $_.Exception.Message)
        Add-LogLine $txtWqlValidation.Text
    }
})

# =============================================================================
# Templates wiring (Copy to WQL Editor / Apply to Collection).
# =============================================================================
$btnCopyToWqlEditor.Add_Click({
    if (-not $script:CurrentTemplate -or -not $script:CurrentTemplateExpanded) {
        Add-LogLine 'Copy to WQL Editor: select a template first.'
        return
    }
    Set-ActiveView -View 'WQL Editor'
    $txtRuleName.Text  = [string]$script:CurrentTemplate.Name
    $txtWqlEditor.Text = [string]$script:CurrentTemplateExpanded
    $txtWqlValidation.Text = 'Template loaded into editor. Pick target collection and Validate / Add Rule.'
    Add-LogLine ('Loaded template "{0}" into the WQL Editor.' -f $script:CurrentTemplate.Name)
})

$btnApplyTemplate.Add_Click({
    if (Show-ApplyTemplateDialog) {
        if ($script:ApplyTarget) { [void](Update-WqlCollectionRuleState -Collection $script:ApplyTarget) }
    }
})

# =============================================================================
# Per-action modal dialogs (theme-honoring, drag-fallback installed).
# =============================================================================
function Show-NewCollectionDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param()

    if (-not $script:IsConnected) {
        Add-LogLine 'New Collection: connect to the site first.'
        return $false
    }

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="New Collection"
    Width="540" SizeToContent="Height"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1"
    ResizeMode="NoResize"
    ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square.Accent}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="20,16,20,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0">
            <TextBlock Text="Name" FontSize="11" FontWeight="Bold" Margin="0,0,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtName" FontSize="12" Padding="6,4,6,4" ToolTip="Enter the name of the new device collection."
                     Controls:TextBoxHelper.Watermark="For example, Workstations - Pilot Ring"/>

            <TextBlock Text="Limiting Collection" FontSize="11" FontWeight="Bold" Margin="0,12,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <Border Grid.Column="0" BorderThickness="1"
                        BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                        Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                        Padding="8,5,8,5" Margin="0,0,8,0">
                    <TextBlock x:Name="txtLimiting" FontSize="12" Text="(none)"
                               Foreground="{DynamicResource MahApps.Brushes.Gray1}"
                               VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                </Border>
                <Button x:Name="btnPickLimiting" Grid.Column="1" Content="Browse..."
                        Style="{StaticResource DialogButton}" MinWidth="90" Margin="0"
                        ToolTip="Open the folder tree to pick the limiting collection."/>
            </Grid>

            <TextBlock Text="Comment" FontSize="11" FontWeight="Bold" Margin="0,12,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtComment" FontSize="12" Padding="6,4,6,4" ToolTip="Enter an optional comment for the new collection."
                     Controls:TextBoxHelper.Watermark="Optional"/>

            <TextBlock Text="Refresh Type" FontSize="11" FontWeight="Bold" Margin="0,12,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <ComboBox x:Name="cboRefresh" FontSize="12" ToolTip="Select how ConfigMgr updates the membership: Manual, Periodic, Continuous or Both.">
                <ComboBoxItem Content="Manual"/>
                <ComboBoxItem Content="Periodic"/>
                <ComboBoxItem Content="Continuous"/>
                <ComboBoxItem Content="Both" IsSelected="True"/>
            </ComboBox>
        </StackPanel>
        <StackPanel Grid.Row="1" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
            <Button x:Name="btnOk"     Content="Create" ToolTip="Create the device collection on the site." Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
            <Button x:Name="btnCancel" Content="Cancel" Style="{StaticResource DialogButton}" Margin="0" IsCancel="True" ToolTip="Close the dialog and do not create a collection."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $txtName        = $dlg.FindName('txtName')
    $txtLimiting    = $dlg.FindName('txtLimiting')
    $btnPickLimiting= $dlg.FindName('btnPickLimiting')
    $txtComment     = $dlg.FindName('txtComment')
    $cboRefresh     = $dlg.FindName('cboRefresh')
    $btnOk          = $dlg.FindName('btnOk')
    $btnCancel      = $dlg.FindName('btnCancel')

    $script:NewLimiting = [PSCustomObject]@{ Name = 'All Systems'; CollectionID = 'SMS00001' }
    $loadedDefaultLimit = $script:Collections | Where-Object { $_.Name -eq 'All Systems' } | Select-Object -First 1
    if ($loadedDefaultLimit) { $script:NewLimiting = $loadedDefaultLimit }
    $btnPickLimiting.IsEnabled = [bool]($script:CollectionInventoryLoaded -or (@($script:Collections).Count -gt 0))
    if ($script:CollectionInventoryLoaded) {
        $btnPickLimiting.ToolTip = 'Browse the loaded collection inventory to select a limiting collection.'
    } else {
        $btnPickLimiting.ToolTip = 'Browse the collections that you opened before, or refresh the full inventory to browse all.'
    }
    if ($script:NewLimiting) {
        $txtLimiting.Text = ('{0}  ({1})' -f $script:NewLimiting.Name, $script:NewLimiting.CollectionID)
    }
    $btnPickLimiting.Add_Click({
        if (-not $script:CollectionInventoryLoaded -and @($script:Collections).Count -eq 0) {
            Add-LogLine 'Browse limiting collection: open a collection by ID or refresh the full inventory first. All Systems remains the default.'
            return
        }
        $picked = Show-CollectionPickerDialog -Owner $window -Collections $script:Collections -Folders $script:Folders -Title 'Pick Limiting Collection'
        if ($picked) {
            $script:NewLimiting = $picked
            $txtLimiting.Text = ('{0}  ({1})' -f $picked.Name, $picked.CollectionID)
        }
    })

    $script:NewCollResult = $false
    $script:NewCollCreated = $null
    $btnOk.Add_Click({
        $name = ([string]$txtName.Text).Trim()
        $lim  = $script:NewLimiting
        if (-not $name -or -not $lim) {
            Add-LogLine 'New Collection: name and limiting collection are required.'
            return
        }
        $rt = if ($cboRefresh.SelectedItem) { [string]$cboRefresh.SelectedItem.Content } else { 'Both' }
        try {
            $params = @{
                Name                   = $name
                LimitingCollectionName = $lim.Name
                RefreshType            = $rt
            }
            if ($txtComment.Text) { $params['Comment'] = ([string]$txtComment.Text) }
            $created = Invoke-SiteAction -Owner $dlg -Title 'New Collection' -Message ('Creating collection {0}...' -f $name) -ArgumentList $params -ScriptBlock {
                param($State, $Values)
                $State['Result'] = New-ManagedCollection @Values
            }
            Add-LogLine ('Created collection "{0}" (limiting: {1}, refresh: {2}).' -f $name, $lim.Name, $rt)
            $script:NewCollCreated = [PSCustomObject]@{
                Result               = $created
                Name                 = $name
                LimitingCollection   = [string]$lim.Name
                Comment              = [string]$txtComment.Text
                RefreshType          = $rt
            }
            $script:NewCollResult = $true
            $dlg.DialogResult = $true
            $dlg.Close()
        } catch {
            Add-LogLine ('New Collection failed: {0}' -f $_.Exception.Message)
        }
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $script:NewCollResult
}

function Show-CopyCollectionDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param([Parameter(Mandatory)]$Source)

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Copy Collection"
    Width="520" SizeToContent="Height"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1"
    ResizeMode="NoResize"
    ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square.Accent}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="20,16,20,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0">
            <TextBlock Text="Source" FontSize="11" FontWeight="Bold" Margin="0,0,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBlock x:Name="txtSource" FontSize="13" FontWeight="SemiBold"/>
        </StackPanel>
        <StackPanel Grid.Row="1" Margin="0,16,0,0">
            <TextBlock Text="New Name" FontSize="11" FontWeight="Bold" Margin="0,0,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtNewName" FontSize="12" Padding="6,4,6,4" ToolTip="Enter the name of the copy."
                     Controls:TextBoxHelper.Watermark="Name of the new collection"/>
        </StackPanel>
        <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
            <Button x:Name="btnOk"     Content="Copy" ToolTip="Create a copy of the source collection with the new name."   Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
            <Button x:Name="btnCancel" Content="Cancel" Style="{StaticResource DialogButton}" Margin="0" IsCancel="True" ToolTip="Close the dialog and do not copy the collection."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $txtSource  = $dlg.FindName('txtSource')
    $txtNewName = $dlg.FindName('txtNewName')
    $btnOk      = $dlg.FindName('btnOk')
    $btnCancel  = $dlg.FindName('btnCancel')

    $txtSource.Text  = ('{0} ({1})' -f $Source.Name, $Source.CollectionID)
    $txtNewName.Text = ('Copy of ' + $Source.Name)

    $script:CopyCollResult = $false
    $btnOk.Add_Click({
        $newName = ([string]$txtNewName.Text).Trim()
        if (-not $newName) { Add-LogLine 'Copy: new name is required.'; return }
        try {
            [void](Invoke-SiteAction -Owner $dlg -Title 'Copy Collection' -Message ('Copying to {0}...' -f $newName) -ArgumentList ([string]$Source.CollectionID), $newName -ScriptBlock {
                    param($State, $SourceId, $NewName)
                    Copy-ManagedCollection -SourceCollectionId $SourceId -NewName $NewName | Out-Null
                })
            Add-LogLine ('Copied "{0}" -> "{1}".' -f $Source.Name, $newName)
            $script:CopyCollResult = $true
            $dlg.DialogResult = $true
            $dlg.Close()
        } catch {
            Add-LogLine ('Copy failed: {0}' -f $_.Exception.Message)
        }
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $script:CopyCollResult
}

# Add and remove of direct members run in the background too: a runspace of its own for the dialog, one write at a time, the
# dialog buttons off while it runs. The window never waits for a Configuration Manager call. Kind is 'Add' or 'Remove'.
function Start-DirectMemberWrite {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Starts ephemeral background work that the user asked for with a button.')]
    param(
        [Parameter(Mandatory)][hashtable]$DlgState,
        [Parameter(Mandatory)][ValidateSet('Add', 'Remove')][string]$Kind,
        [Parameter(Mandatory)][string]$CollectionId,
        [Parameter(Mandatory)][object[]]$Argument,
        [Parameter(Mandatory)]$Button,
        [Parameter(Mandatory)][scriptblock]$OnDone,
        [hashtable]$Context = @{}
    )
    if ($DlgState.Write) { return }
    if (-not $DlgState.WriteRunspace -or $DlgState.WriteRunspace.RunspaceStateInfo.State -ne 'Opened') {
        $DlgState.WriteRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
    }
    $work = if ($Kind -eq 'Add') {
        {
            param($State, $Provider, $Site, $CollectionId, $Name)
            if (-not (Test-CMConnection)) { if (-not (Connect-CMSite -SiteCode $Site -SMSProvider $Provider)) { throw 'The background session could not connect to the site.' } }
            $State['Result'] = [bool](Add-DirectMember -CollectionId $CollectionId -DeviceName $Name)
        }
    } else {
        {
            param($State, $Provider, $Site, $CollectionId, $Ids)
            if (-not (Test-CMConnection)) { if (-not (Connect-CMSite -SiteCode $Site -SMSProvider $Provider)) { throw 'The background session could not connect to the site.' } }
            $done = New-Object System.Collections.ArrayList
            foreach ($id in $Ids) {
                if ($State['Cancel']) { break }
                try { Remove-DirectMember -CollectionId $CollectionId -ResourceId ([int]$id); [void]$done.Add([int]$id) }
                catch { [void]$State['Notes'].Add(('{0}|{1}' -f $id, $_.Exception.Message)) }
            }
            $State['Result'] = @($done)
        }
    }
    foreach ($b in @($Button)) { $b.IsEnabled = $false }
    $DlgState.Write = Start-SuiteBgWork -Runspace $DlgState.WriteRunspace -ScriptBlock $work -OnDone $OnDone `
        -ArgumentList (@([string]$global:Prefs.SMSProvider, [string]$global:Prefs.SiteCode, $CollectionId) + $Argument)
    $DlgState.Write.State['Context'] = $Context
    $DlgState.Write.State['Button'] = @($Button)
}

function Show-AddDirectMembersDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show and dispose; reads as a single action.')]
    param([Parameter(Mandatory)]$Collection, [Parameter(Mandatory)]$Owner)

    $xaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Add Direct Members" Width="760" Height="620" MinWidth="680" MinHeight="520"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}" NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
        <Setter Property="BorderThickness" Value="1"/>
        <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
        <Setter Property="MinWidth" Value="96"/>
        <Setter Property="Height" Value="30"/>
        <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/><RowDefinition Height="120"/><RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/><RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0" Margin="0,0,0,8">
            <TextBlock x:Name="txtBatchCollection" FontSize="14" FontWeight="SemiBold"/>
            <TextBlock Text="Paste one device name per line. Blank lines and duplicate names are ignored; up to 200 names are allowed." TextWrapping="Wrap" Margin="0,4,0,0"/>
        </StackPanel>
        <TextBox x:Name="txtBatchNames" Grid.Row="1" AcceptsReturn="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
                 FontFamily="Consolas" FontSize="12" Padding="6" ToolTip="Paste one exact device name per line."
                 AutomationProperties.Name="Device names"/>
        <DockPanel Grid.Row="2" Margin="0,8,0,6">
            <Button x:Name="btnBatchPreview" Content="Look Up and Preview" Style="{StaticResource DialogButton}" DockPanel.Dock="Left"
                    ToolTip="Look up each exact device name and show which direct membership rules will be added."/>
            <TextBlock x:Name="txtBatchStatus" VerticalAlignment="Center" TextWrapping="Wrap"/>
        </DockPanel>
        <DataGrid x:Name="gridBatchPlan" Grid.Row="3" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" IsReadOnly="True"
                  SelectionMode="Single" RowHeaderWidth="0" FontSize="11" BorderThickness="0"
                  Background="{DynamicResource MahApps.Brushes.ThemeBackground}" Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}">
            <DataGrid.Columns>
                <DataGridTextColumn Header="Input" Width="*" Binding="{Binding RequestedName}"/>
                <DataGridTextColumn Header="Device" Width="*" Binding="{Binding Name}"/>
                <DataGridTextColumn Header="Resource ID" Width="110" Binding="{Binding ResourceID}"/>
                <DataGridTextColumn Header="Plan" Width="180" Binding="{Binding Status}"/>
            </DataGrid.Columns>
        </DataGrid>
        <StackPanel Grid.Row="4" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnBatchAdd" Content="Add Direct Members" Style="{StaticResource DialogButton}" IsEnabled="False"
                    ToolTip="Add the devices marked Ready to add after confirming the displayed plan."/>
            <Button x:Name="btnBatchCancel" Content="Cancel" Style="{StaticResource DialogButton}" Margin="0" IsCancel="True"/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$doc = $xaml
    $reader = New-Object System.Xml.XmlNodeReader $doc
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader)
    $dlg.Owner = $Owner
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $txtBatchCollection = $dlg.FindName('txtBatchCollection')
    $txtBatchNames = $dlg.FindName('txtBatchNames')
    $txtBatchStatus = $dlg.FindName('txtBatchStatus')
    $gridBatchPlan = $dlg.FindName('gridBatchPlan')
    $btnBatchPreview = $dlg.FindName('btnBatchPreview')
    $btnBatchAdd = $dlg.FindName('btnBatchAdd')
    $btnBatchCancel = $dlg.FindName('btnBatchCancel')
    $txtBatchCollection.Text = ('Add direct members to {0} ({1})' -f $Collection.Name, $Collection.CollectionID)

    $state = @{ Preview = $null; PreviewRunspace = $null; Write = $null; WriteRunspace = $null; Plan = @(); CloseRequested = $false; Added = $false }
    $dlg.Add_Closing({
        param($source, $e)
        $null = $source
        if (-not $state.Write) { return }
        $e.Cancel = $true
        if (-not $state.CloseRequested) {
            $state.CloseRequested = $true
            $state.Write.State['Cancel'] = $true
            $txtBatchStatus.Text = 'Finishing the current membership change; remaining devices will not be added.'
        }
    })
    $dlg.Add_Closed({
        if ($state.Preview) { $null = Stop-SuiteBgWork -Handle $state.Preview -Discard }
        Close-SuiteBgRunspace -Runspace $state.PreviewRunspace
        Close-SuiteBgRunspace -Runspace $state.WriteRunspace
    })
    $txtBatchNames.Add_TextChanged({
        if (-not $state.Preview -and -not $state.Write) {
            $state.Plan = @()
            $gridBatchPlan.ItemsSource = $null
            $btnBatchAdd.IsEnabled = $false
            $txtBatchStatus.Text = 'Look up and preview the names before adding them.'
        }
    })
    $btnBatchPreview.Add_Click({
        if ($state.Preview -or $state.Write) { return }
        try { $null = ConvertTo-DirectMemberNameList -Text ([string]$txtBatchNames.Text) }
        catch { $txtBatchStatus.Text = $_.Exception.Message; return }
        try {
            if (-not $state.PreviewRunspace -or $state.PreviewRunspace.RunspaceStateInfo.State -ne 'Opened') {
                $state.PreviewRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
            }
            $btnBatchPreview.IsEnabled = $false
            $btnBatchAdd.IsEnabled = $false
            $txtBatchNames.IsEnabled = $false
            $txtBatchStatus.Text = 'Looking up the device names in Configuration Manager...'
            $state.Preview = Start-SuiteBgWork -Runspace $state.PreviewRunspace `
                -ArgumentList (@([string]$global:Prefs.SMSProvider, [string]$global:Prefs.SiteCode, [string]$Collection.CollectionID, [string]$txtBatchNames.Text)) `
                -ScriptBlock {
                    param($workState, $provider, $site, $id, $text)
                    if (-not (Test-CMConnection) -and -not (Connect-CMSite -SiteCode $site -SMSProvider $provider)) { throw 'The background session could not connect to the site.' }
                    $workState['Result'] = @(Get-DirectMemberBatchPlan -CollectionId $id -Text $text)
                } `
                -OnDone {
                    param($workState)
                    $state.Preview = $null
                    $txtBatchNames.IsEnabled = $true
                    $btnBatchPreview.IsEnabled = $true
                    if ($workState['Error']) {
                        $state.Plan = @()
                        $gridBatchPlan.ItemsSource = $null
                        $txtBatchStatus.Text = ('Device lookup failed: {0}' -f $workState['Error'])
                        Add-LogLine ('Add direct members: lookup failed: {0}' -f $workState['Error'])
                        return
                    }
                    $state.Plan = @($workState['Result'])
                    $gridBatchPlan.ItemsSource = $state.Plan
                    $ready = @($state.Plan | Where-Object Status -eq 'Ready to add').Count
                    $skipped = $state.Plan.Count - $ready
                    $txtBatchStatus.Text = ('{0} ready to add; {1} skipped. Review every row before adding.' -f $ready, $skipped)
                    $btnBatchAdd.Content = if ($ready -eq 1) { 'Add 1 Direct Member' } else { "Add $ready Direct Members" }
                    $btnBatchAdd.IsEnabled = $ready -gt 0
                }
        } catch {
            $state.Preview = $null
            $btnBatchPreview.IsEnabled = $true
            $txtBatchNames.IsEnabled = $true
            $txtBatchStatus.Text = ('Could not start the device lookup: {0}' -f $_.Exception.Message)
        }
    })
    $btnBatchAdd.Add_Click({
        if ($state.Preview -or $state.Write) { return }
        $devices = @($state.Plan | Where-Object Status -eq 'Ready to add' | ForEach-Object {
            [PSCustomObject]@{ Name = $_.Name; ResourceID = [int]$_.ResourceID }
        })
        if ($devices.Count -eq 0) { return }
        $message = "Add $($devices.Count) resolved devices to '$($Collection.Name)'?`n`nThe displayed plan shows the exact names and Resource IDs that will be added."
        if (-not (Show-ConfirmDialog -Title 'Add Direct Members' -Message $message -Owner $dlg)) { return }
        try {
            if (-not $state.WriteRunspace -or $state.WriteRunspace.RunspaceStateInfo.State -ne 'Opened') {
                $state.WriteRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
            }
            foreach ($button in @($btnBatchPreview, $btnBatchAdd)) { $button.IsEnabled = $false }
            $btnBatchCancel.Content = 'Cancel Remaining'
            $btnBatchCancel.ToolTip = 'Stop after the current membership change finishes.'
            $txtBatchNames.IsEnabled = $false
            $txtBatchStatus.Text = ('Adding {0} direct membership rules...' -f $devices.Count)
            $state.Write = Start-SuiteBgWork -Runspace $state.WriteRunspace `
                -ArgumentList (@([string]$global:Prefs.SMSProvider, [string]$global:Prefs.SiteCode, [string]$Collection.CollectionID, $devices)) `
                -ScriptBlock {
                    param($workState, $provider, $site, $id, $items)
                    if (-not (Test-CMConnection) -and -not (Connect-CMSite -SiteCode $site -SMSProvider $provider)) { throw 'The background session could not connect to the site.' }
                    $workState['Result'] = @(Add-DirectMemberBatch -CollectionId $id -Devices $items -State $workState -Confirm:$false)
                } `
                -OnDone {
                    param($workState)
                    $state.Write = $null
                    foreach ($button in @($btnBatchPreview, $btnBatchAdd)) { $button.IsEnabled = $true }
                    $btnBatchCancel.IsEnabled = $true
                    $btnBatchCancel.Content = 'Cancel'
                    $btnBatchCancel.ToolTip = $null
                    $txtBatchNames.IsEnabled = $true
                    $added = @($workState['Result'] | Where-Object Succeeded)
                    $failed = @($workState['Result'] | Where-Object { -not $_.Succeeded })
                    foreach ($item in $added) { Add-LogLine ('Added "{0}" (Resource ID {1}) to {2}.' -f $item.Name, $item.ResourceID, $Collection.Name) }
                    foreach ($item in $failed) { Add-LogLine ('Add direct member failed for "{0}" (Resource ID {1}): {2}' -f $item.Name, $item.ResourceID, $item.Error) }
                    if ($workState['Error']) { Add-LogLine ('Add direct members stopped: {0}' -f $workState['Error']) }
                    $state.Added = $state.Added -or ($added.Count -gt 0)
                    $doneIds = @{}
                    foreach ($item in $added) { $doneIds[[string]$item.ResourceID] = 'Added' }
                    foreach ($item in $failed) { $doneIds[[string]$item.ResourceID] = ('Failed: {0}' -f $item.Error) }
                    foreach ($row in $state.Plan) {
                        if ($doneIds.ContainsKey([string]$row.ResourceID)) { $row.Status = $doneIds[[string]$row.ResourceID] }
                    }
                    $gridBatchPlan.ItemsSource = $null
                    $gridBatchPlan.ItemsSource = $state.Plan
                    if ($workState['Error']) {
                        $state.Plan = @()
                        $gridBatchPlan.ItemsSource = $null
                        $btnBatchAdd.IsEnabled = $false
                        $txtBatchStatus.Text = ('Membership changes failed: {0}' -f $workState['Error'])
                    } else {
                        $txtBatchStatus.Text = ('Added {0}; failed {1}.{2}' -f $added.Count, $failed.Count, $(if ($workState['Cancel']) { ' Remaining devices were not added.' } else { '' }))
                    }
                    if ($state.CloseRequested) { $dlg.Close(); return }
                    if ($state.Added -and $failed.Count -eq 0 -and -not $workState['Cancel']) { $dlg.DialogResult = $true; $dlg.Close(); return }
                    $btnBatchAdd.IsEnabled = $false
                }
        } catch {
            $state.Write = $null
            foreach ($button in @($btnBatchPreview, $btnBatchAdd, $btnBatchCancel)) { $button.IsEnabled = $true }
            $btnBatchCancel.Content = 'Cancel'
            $btnBatchCancel.ToolTip = $null
            $txtBatchNames.IsEnabled = $true
            $txtBatchStatus.Text = ('Could not start the membership changes: {0}' -f $_.Exception.Message)
        }
    })

    [void]$dlg.ShowDialog()
    return [bool]$state.Added
}

function Show-EditMembershipDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param([Parameter(Mandatory)]$Collection)

    if (-not $script:IsConnected) {
        Add-LogLine 'Edit Membership: connect to the site first.'
        return $false
    }

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Edit Membership"
    Width="720" Height="540"
    MinWidth="640" MinHeight="480"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1"
    ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="28"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="MemberRowStyle" TargetType="DataGridRow" BasedOn="{StaticResource MahApps.Styles.DataGridRow}">
                <Style.Triggers>
                    <Trigger Property="IsSelected" Value="True">
                        <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.Accent}"/>
                        <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                    </Trigger>
                </Style.Triggers>
            </Style>
            <Style x:Key="MemberCellStyle" TargetType="DataGridCell" BasedOn="{StaticResource MahApps.Styles.DataGridCell}">
                <Style.Triggers>
                    <Trigger Property="IsSelected" Value="True">
                        <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                    </Trigger>
                </Style.Triggers>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock x:Name="txtCollName" FontSize="14" FontWeight="SemiBold" Margin="0,0,0,12"/>

        <DataGrid x:Name="gridMembers" Grid.Row="1" AutoGenerateColumns="False"
                  CanUserAddRows="False" CanUserDeleteRows="False" IsReadOnly="True"
                  SelectionMode="Extended" SelectionUnit="FullRow"
                  Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                  Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}"
                  RowStyle="{StaticResource MemberRowStyle}" CellStyle="{StaticResource MemberCellStyle}"
                  RowHeaderWidth="0" BorderThickness="0" FontSize="11"
                  ToolTip="The devices that are members of this collection, including members added by query or include rules.">
            <DataGrid.Columns>
                <DataGridTextColumn Header="Name"        Width="2*" Binding="{Binding Name}"/>
                <DataGridTextColumn Header="Resource ID"  Width="120" Binding="{Binding ResourceID}"><DataGridTextColumn.HeaderStyle><Style TargetType="DataGridColumnHeader" BasedOn="{StaticResource MahApps.Styles.DataGridColumnHeader}"><Setter Property="ToolTip" Value="The ID that ConfigMgr gives to the device resource."/></Style></DataGridTextColumn.HeaderStyle></DataGridTextColumn>
                <DataGridTextColumn Header="Domain"      Width="*"  Binding="{Binding Domain}"/>
            </DataGrid.Columns>
        </DataGrid>

        <WrapPanel Grid.Row="2" Margin="0,12,0,0">
            <TextBox x:Name="txtAddDevice" Width="240" FontSize="12" Padding="6,4,6,4" ToolTip="Enter the exact name of one device to add as a direct member."
                     Controls:TextBoxHelper.Watermark="Device name"/>
            <Button x:Name="btnAddDevice"    Content="Add Direct Member"  Style="{StaticResource DialogButton}" Margin="8,0,0,0" MinWidth="160" ToolTip="Add the device named in the box to this collection as a direct member."/>
            <Button x:Name="btnAddDeviceList" Content="Add a List..." Style="{StaticResource DialogButton}" Margin="0,0,8,0" MinWidth="112" ToolTip="Paste multiple device names, look them up, review the plan and add the resolved devices."/>
            <Button x:Name="btnRemoveSel"    Content="Remove Selected"    Style="{StaticResource DialogButton}" Margin="8,0,0,0" MinWidth="140" ToolTip="Remove the selected rows from the direct members of this collection. Asks you to confirm first."/>
            <Button x:Name="btnReloadMembers" Content="Reload"            Style="{StaticResource DialogButton}" Margin="8,0,0,0" MinWidth="100" ToolTip="Read the members of this collection from the site again."/>
        </WrapPanel>

        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
            <Button x:Name="btnClose" Content="Close" Style="{StaticResource DialogButton}" Margin="0" IsCancel="True" ToolTip="Close the dialog."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $txtCollName     = $dlg.FindName('txtCollName')
    $gridMembers     = $dlg.FindName('gridMembers')
    $txtAddDevice    = $dlg.FindName('txtAddDevice')
    $btnAddDevice    = $dlg.FindName('btnAddDevice')
    $btnAddDeviceList = $dlg.FindName('btnAddDeviceList')
    $btnRemoveSel    = $dlg.FindName('btnRemoveSel')
    $btnReloadMembers = $dlg.FindName('btnReloadMembers')
    $btnClose        = $dlg.FindName('btnClose')

    $txtCollName.Text = ('Direct members: {0} ({1})' -f $Collection.Name, $Collection.CollectionID)

    # The member list loads in the background (own runspace, ResourceID ranges, retry, cancel on close). The window never
    # waits for a Configuration Manager call. The state lives in a hashtable so that the handlers can change it.
    $dlgState = @{ Load = $null; Runspace = $null; Write = $null; WriteRunspace = $null; CloseRequested = $false }
    $reload = {
        try {
            if ($dlgState.Load) { $null = Stop-SuiteBgWork -Handle $dlgState.Load -Discard }
            if (-not $dlgState.Runspace -or $dlgState.Runspace.RunspaceStateInfo.State -ne 'Opened') {
                $dlgState.Runspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\CollectionManagerCommon.psd1') -LogPath $script:ToolLogPath
            }
            $rows = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
            $gridMembers.ItemsSource = $rows
            $btnReloadMembers.IsEnabled = $false
            $dlgState.Load = Start-SuiteBgWork -Runspace $dlgState.Runspace `
                -ArgumentList $Collection.CollectionID, $global:Prefs.SMSProvider, ('root\sms\site_' + $global:Prefs.SiteCode) `
                -ScriptBlock { param($State, $Id, $Provider, $Namespace) Read-SuiteCollectionMember -State $State -CollectionId $Id -ComputerName $Provider -Namespace $Namespace } `
                -OnItem { param($chunk, $state) foreach ($m in $chunk) { $state['Rows'].Add($m) } } `
                -OnDone {
                    param($state)
                    $state['Button'].IsEnabled = $true
                    foreach ($note in @($state['Notes'])) { Add-LogLine ('Edit Membership: {0}' -f $note) }
                    if ($state['Error']) { Add-LogLine ('Edit Membership: load failed: {0}' -f $state['Error']) }
                }
            $dlgState.Load.State['Rows'] = $rows
            $dlgState.Load.State['Button'] = $btnReloadMembers
        } catch {
            $btnReloadMembers.IsEnabled = $true
            Add-LogLine ('Edit Membership: load failed: {0}' -f $_.Exception.Message)
        }
    }
    & $reload
    # A member write in progress is never stopped in the middle. Close asks the write to stop after the call that runs
    # now, and the dialog closes when the write has reported what it changed.
    $dlg.Add_Closing({
        param($s, $e)
        $null = $s
        if (-not $dlgState.Write) { return }
        $e.Cancel = $true
        if ($dlgState.CloseRequested) { return }
        $dlgState.CloseRequested = $true
        $dlgState.Write.State['Cancel'] = $true
        Add-LogLine 'Edit Membership: the dialog closes when the member change ends. The call that runs now finishes; no further member is changed.'
    })
    $dlg.Add_Closed({
        if ($dlgState.Load) { $null = Stop-SuiteBgWork -Handle $dlgState.Load -Discard }
        Close-SuiteBgRunspace -Runspace $dlgState.Runspace
        Close-SuiteBgRunspace -Runspace $dlgState.WriteRunspace
    })

    $btnAddDevice.Add_Click({
        $name = ([string]$txtAddDevice.Text).Trim()
        if (-not $name) { return }
        Start-DirectMemberWrite -DlgState $dlgState -Kind 'Add' -CollectionId $Collection.CollectionID -Argument @($name) -Button @($btnAddDevice, $btnAddDeviceList, $btnRemoveSel, $btnReloadMembers) -Context @{ Name = $name; CollectionName = $Collection.Name; Reload = $reload; DlgState = $dlgState; Input = $txtAddDevice; Dialog = $dlg } -OnDone {
            param($state)
            $ctx = $state['Context']
            foreach ($b in $state['Button']) { $b.IsEnabled = $true }
            $ctx.DlgState.Write = $null
            if ($state['Error']) { Add-LogLine ('Add direct member failed: {0}' -f $state['Error']); if ($ctx.DlgState.CloseRequested) { $ctx.Dialog.Close() }; return }
            if ($state['Result']) {
                Add-LogLine ('Added "{0}" to {1}.' -f $ctx.Name, $ctx.CollectionName)
                $ctx.Input.Text = ''
                & $ctx.Reload
            } else {
                Add-LogLine ('Add direct member: no device was added for "{0}". The name must match one device exactly. See the log for the reason.' -f $ctx.Name)
            }
            if ($ctx.DlgState.CloseRequested) { $ctx.Dialog.Close() }
        }
    })

    $btnAddDeviceList.Add_Click({
        if (Show-AddDirectMembersDialog -Collection $Collection -Owner $dlg) { & $reload }
    })

    $btnRemoveSel.Add_Click({
        $rows = @($gridMembers.SelectedItems)
        if (@($rows).Count -eq 0) { return }
        if (-not (Show-ConfirmDialog -Title 'Remove Members' -Message ("Remove $(@($rows).Count) selected member(s) from $($Collection.Name)?") -Owner $window)) {
            return
        }
        $names = @{}
        foreach ($r in $rows) { $names[[string][int]$r.ResourceID] = [string]$r.Name }
        Start-DirectMemberWrite -DlgState $dlgState -Kind 'Remove' -CollectionId $Collection.CollectionID -Argument @(,@($rows | ForEach-Object { [int]$_.ResourceID })) -Button @($btnAddDevice, $btnAddDeviceList, $btnRemoveSel, $btnReloadMembers) -Context @{ Names = $names; CollectionName = $Collection.Name; Reload = $reload; DlgState = $dlgState; Dialog = $dlg } -OnDone {
            param($state)
            $ctx = $state['Context']
            foreach ($b in $state['Button']) { $b.IsEnabled = $true }
            $ctx.DlgState.Write = $null
            if ($state['Error']) { Add-LogLine ('Remove failed: {0}' -f $state['Error']); if ($ctx.DlgState.CloseRequested) { $ctx.Dialog.Close() } else { & $ctx.Reload }; return }
            foreach ($id in @($state['Result'])) { Add-LogLine ('Removed "{0}" (ResourceID {1}) from {2}.' -f $ctx.Names[[string]$id], $id, $ctx.CollectionName) }
            foreach ($note in @($state['Notes'])) { $p = ([string]$note) -split '\|', 2; Add-LogLine ('Remove failed for ResourceID {0}: {1}' -f $p[0], $p[1]) }
            if ($state['Cancel']) {
                $failedIds = @(@($state['Notes']) | ForEach-Object { (([string]$_) -split '\|', 2)[0] })
                $left = @($ctx.Names.Keys | Where-Object { @($state['Result'] | ForEach-Object { [string]$_ }) -notcontains $_ -and $failedIds -notcontains $_ })
                if ($left.Count) { Add-LogLine ('Remove cancelled: {0} member(s) were not removed: {1}' -f $left.Count, (@($left | ForEach-Object { $ctx.Names[$_] }) -join ', ')) }
            }
            if ($ctx.DlgState.CloseRequested) { $ctx.Dialog.Close() } else { & $ctx.Reload }
        }
    })
    $btnReloadMembers.Add_Click({ & $reload })
    $btnClose.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $true
}

function Show-ApplyTemplateDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param()

    if (-not $script:CurrentTemplate -or -not $script:CurrentTemplateExpanded) {
        Add-LogLine 'Apply Template: select a template first.'
        return $false
    }
    if (-not $script:IsConnected) {
        Add-LogLine 'Apply Template: connect to the site first.'
        return $false
    }

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Apply Template to Collection"
    Width="640" Height="500"
    MinWidth="540" MinHeight="440"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1"
    ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square.Accent}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="20,16,20,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0">
            <TextBlock Text="Template" FontSize="11" FontWeight="Bold" Margin="0,0,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBlock x:Name="txtTemplateName" FontSize="13" FontWeight="SemiBold"/>
        </StackPanel>
        <StackPanel Grid.Row="1" Margin="0,12,0,0">
            <TextBlock Text="Target Collection" FontSize="11" FontWeight="Bold" Margin="0,0,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <Border Grid.Column="0" BorderThickness="1"
                        BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                        Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                        Padding="8,5,8,5" Margin="0,0,8,0">
                    <TextBlock x:Name="txtTarget" FontSize="12" Text="(no target selected)"
                               Foreground="{DynamicResource MahApps.Brushes.Gray1}"
                               VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                </Border>
                <Button x:Name="btnPickTarget" Grid.Column="1" Content="Browse..."
                        Style="{StaticResource DialogButton}" MinWidth="90" Margin="0"
                        ToolTip="Open the folder tree to pick the target collection."/>
            </Grid>
        </StackPanel>
        <StackPanel Grid.Row="2" Margin="0,12,0,0">
            <TextBlock Text="Rule Name" FontSize="11" FontWeight="Bold" Margin="0,0,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtRuleName" FontSize="12" Padding="6,4,6,4" ToolTip="Enter the name of the query rule that is added to the target collection."/>
        </StackPanel>
        <TextBlock Grid.Row="3" Text="Expanded WQL" FontSize="11" FontWeight="Bold" Margin="0,12,0,4" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
        <TextBox x:Name="txtExpanded" Grid.Row="4" IsReadOnly="True" ToolTip="The query of the template with its values filled in, read only."
                 AcceptsReturn="True" TextWrapping="NoWrap"
                 VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
                 FontFamily="Cascadia Code, Consolas, Courier New" FontSize="12" Padding="8"
                 Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                 Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}"
                 BorderThickness="1"
                 BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"/>
        <StackPanel Grid.Row="5" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnOk"     Content="Apply" ToolTip="Add the expanded query as a query rule to the target collection."  Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
            <Button x:Name="btnCancel" Content="Cancel" Style="{StaticResource DialogButton}" Margin="0" IsCancel="True" ToolTip="Close the dialog and do not add the rule."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $txtTemplateName = $dlg.FindName('txtTemplateName')
    $txtTarget       = $dlg.FindName('txtTarget')
    $btnPickTarget   = $dlg.FindName('btnPickTarget')
    $txtRuleName2    = $dlg.FindName('txtRuleName')
    $txtExpanded     = $dlg.FindName('txtExpanded')
    $btnOk           = $dlg.FindName('btnOk')
    $btnCancel       = $dlg.FindName('btnCancel')

    $script:ApplyTarget = $null
    $btnPickTarget.Add_Click({
        # Built-ins (SMS prefix) can't host new query rules; filter them out.
        $picked = Show-CollectionPickerDialog -Owner $window -Collections $script:Collections -Folders $script:Folders -Title 'Pick Target Collection' -IncludeBuiltIn $false
        if ($picked) {
            $script:ApplyTarget = $picked
            $txtTarget.Text = ('{0}  ({1})' -f $picked.Name, $picked.CollectionID)
        }
    })

    $txtTemplateName.Text = [string]$script:CurrentTemplate.Name
    $txtRuleName2.Text    = [string]$script:CurrentTemplate.Name
    $txtExpanded.Text     = [string]$script:CurrentTemplateExpanded

    $script:ApplyTplResult = $false
    $btnOk.Add_Click({
        $target = $script:ApplyTarget
        $ruleName = ([string]$txtRuleName2.Text).Trim()
        if (-not $target -or -not $ruleName) {
            Add-LogLine 'Apply Template: pick a target collection and rule name.'
            return
        }
        try {
            [void](Invoke-SiteAction -Owner $dlg -Title 'Apply Template' -Message ('Adding the rule to {0}...' -f $target.Name) -ArgumentList ([string]$target.CollectionID), $ruleName, ([string]$txtExpanded.Text) -ScriptBlock {
                    param($State, $CollectionId, $Name, $Wql)
                    Add-QueryRule -CollectionId $CollectionId -RuleName $Name -QueryExpression $Wql
                })
            Add-LogLine ('Applied template "{0}" as rule "{1}" on {2}.' -f $script:CurrentTemplate.Name, $ruleName, $target.Name)
            $script:ApplyTplResult = $true
            $dlg.DialogResult = $true
            $dlg.Close()
        } catch {
            Add-LogLine ('Apply Template failed: {0}' -f $_.Exception.Message)
        }
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $script:ApplyTplResult
}

function Update-WqlCollectionRuleState {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Refreshes the local view of one collection after a rule change.')]
    param([Parameter(Mandatory)]$Collection)

    $collectionId = [string]$Collection.CollectionID
    try {
        $rules = @(Invoke-SiteAction -ReadOnly -Title 'Query Rules' -Message 'Reading the query rules of the collection...' -ArgumentList $collectionId -ScriptBlock {
                param($State, $CollectionId)
                $State['Result'] = @(Get-CollectionQueryRules -CollectionId $CollectionId)
            })
        $index = $script:CollectionRulesIndex[$collectionId]
        if (-not $index) { $index = @{ Direct = @(); Query = @(); Include = @(); Exclude = @() } }
        $index.Query = $rules
        $script:CollectionRulesIndex[$collectionId] = $index

        $row = $script:Collections | Where-Object { [string]$_.CollectionID -eq $collectionId } | Select-Object -First 1
        if ($row) { $row.QueryCount = $rules.Count }
        if ($script:WqlSelectedCollection -and [string]$script:WqlSelectedCollection.CollectionID -eq $collectionId) {
            if ($row) { $script:WqlSelectedCollection = $row }
            $names = @($rules | ForEach-Object { [string]$_.RuleName })
            $lstWqlRules.Tag = $names
            $lstWqlRules.ItemsSource = $names
        }
        if ($gridCollections.SelectedItem -and [string]$gridCollections.SelectedItem.CollectionID -eq $collectionId) {
            $gridQueryRules.ItemsSource = $rules
        }
        $gridCollections.Items.Refresh()
        Update-Filter
        return $true
    } catch {
        Add-LogLine ('Could not reload query rules for {0}: {1}' -f $collectionId, $_.Exception.Message)
        return $false
    }
}

function Add-NewCollectionToState {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Adds the new collection to the local view without scanning the site.')]
    param([Parameter(Mandatory)]$CreatedInfo)

    $created = $CreatedInfo.Result
    $collectionId = [string]$created.CollectionID
    if (-not $collectionId) {
        Add-LogLine 'The collection was created, but the provider returned no Collection ID. Refresh the inventory to locate it.'
        return
    }

    $row = $script:Collections | Where-Object { [string]$_.CollectionID -eq $collectionId } | Select-Object -First 1
    if (-not $row) {
        $row = [PSCustomObject]@{
            TypeGlyph          = ''
            Name               = [string]$CreatedInfo.Name
            CollectionID       = $collectionId
            MemberCount        = [int]$created.MemberCount
            LimitingCollection = [string]$CreatedInfo.LimitingCollection
            RefreshType        = [string]$CreatedInfo.RefreshType
            Comment            = [string]$CreatedInfo.Comment
            IsBuiltIn          = $false
            DirectCount        = 0
            QueryCount         = 0
            FolderID           = 0
        }
        $script:Collections = @($script:Collections) + @($row)
    }
    if ($script:CollectionInventoryLoaded) {
        $raw = [PSCustomObject]@{
            CollectionID          = $collectionId
            Name                  = [string]$CreatedInfo.Name
            MemberCount           = [int]$created.MemberCount
            LimitToCollectionName = [string]$CreatedInfo.LimitingCollection
            LimitToCollectionID   = [string]$created.LimitToCollectionID
            Comment               = [string]$CreatedInfo.Comment
            RefreshType           = [string]$CreatedInfo.RefreshType
            CollectionRules       = @()
            IsBuiltIn             = $false
            FolderID              = 0
        }
        $script:RawCollections = @($script:RawCollections) + @($raw)
    }
    $script:CollectionRulesIndex[$collectionId] = @{ Direct = @(); Query = @(); Include = @(); Exclude = @() }
    $gridCollections.ItemsSource = $script:Collections
    Update-Filter
    Add-CollectionToWqlTree -Collection $row
    Apply-WqlCollectionSelection -Collection $row
    $txtWqlCollectionId.Text = $collectionId
    Add-LogLine ('Collection {0} is ready for query rule work. The site inventory was not scanned.' -f $collectionId)
    Update-StatusBarSummary
}

# =============================================================================
# Wired action button handlers.
# =============================================================================
$btnNewCollection.Add_Click({
    if (Show-NewCollectionDialog) { Add-NewCollectionToState -CreatedInfo $script:NewCollCreated }
})
$btnCopyCollection.Add_Click({
    $row = $gridCollections.SelectedItem
    if (-not $row) { Add-LogLine 'Copy: pick a source collection first.'; return }
    if (Show-CopyCollectionDialog -Source $row) { Invoke-Refresh }
})
$btnEditMembership.Add_Click({
    $row = $gridCollections.SelectedItem
    if (-not $row) { Add-LogLine 'Edit Membership: pick a collection first.'; return }
    if ($row.IsBuiltIn) {
        Add-LogLine 'Edit Membership: built-in collections are read-only.'
        return
    }
    [void](Show-EditMembershipDialog -Collection $row)
    Invoke-Refresh
})
$btnEvaluateColl.Add_Click({
    $row = $gridCollections.SelectedItem
    if (-not $row) {
        Add-LogLine 'Evaluate: pick a collection first.'
        return
    }
    if (-not $script:IsConnected) {
        Add-LogLine 'Evaluate: connect to the site first.'
        return
    }
    try {
        [void](Invoke-SiteAction -Title 'Evaluate Membership' -Message ('Requesting an evaluation of {0}...' -f $row.Name) -ArgumentList ([string]$row.CollectionID) -ScriptBlock {
                param($State, $CollectionId)
                Invoke-CollectionEvaluation -CollectionId $CollectionId
            })
        Add-LogLine ('Triggered membership evaluation for {0}.' -f $row.Name)
    } catch {
        Add-LogLine ('Evaluate failed: {0}' -f $_.Exception.Message)
    }
})
$btnRemoveColl.Add_Click({
    $row = $gridCollections.SelectedItem
    if (-not $row) { Add-LogLine 'Remove: pick a collection first.'; return }
    if ($row.IsBuiltIn) {
        Add-LogLine ('Remove: built-in collection {0} cannot be deleted.' -f $row.CollectionID)
        return
    }
    if (-not (Show-ConfirmDialog -Title 'Remove Collection' -Message ("Permanently delete collection '$($row.Name)' ($($row.CollectionID))?") -Owner $window)) {
        return
    }
    try {
        $ok = Invoke-SiteAction -Title 'Remove Collection' -Message ('Deleting collection {0}...' -f $row.Name) -ArgumentList ([string]$row.CollectionID) -ScriptBlock {
            param($State, $CollectionId)
            $State['Result'] = [bool](Remove-ManagedCollection -CollectionId $CollectionId)
        }
        if ($ok) {
            Add-LogLine ('Removed collection "{0}" ({1}).' -f $row.Name, $row.CollectionID)
            Invoke-Refresh
        }
        else { Add-LogLine ('Collection "{0}" ({1}) was not deleted. The log file has the details.' -f $row.Name, $row.CollectionID) }
    } catch {
        Add-LogLine ('Remove failed: {0}' -f $_.Exception.Message)
    }
})

# =============================================================================
# Export buttons.
# =============================================================================
function Get-ActiveExportInfo {
    switch ($script:ActiveView) {
        'Collections' {
            return @{
                Name    = 'Collections'
                Columns = @('Name','CollectionID','MemberCount','LimitingCollection','RefreshType','Comment')
                Rows    = $gridCollections.ItemsSource
            }
        }
        default { return $null }
    }
}

$btnExportCsv.Add_Click({
    $info = Get-ActiveExportInfo
    if (-not $info -or -not $info.Rows -or @($info.Rows).Count -eq 0) {
        Add-LogLine 'Export CSV: nothing to export.'
        return
    }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Filter = 'CSV Files (*.csv)|*.csv'
    $sfd.FileName = ('CollectionManager-{0}-{1}.csv' -f $info.Name, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $sfd.InitialDirectory = Resolve-CmReportsPath -ToolRoot $PSScriptRoot -Site $script:Site -Create
    if ($sfd.ShowDialog() -eq $true) {
        Export-CollectionCsv -Collections @($info.Rows) -Columns $info.Columns -OutputPath $sfd.FileName
        Add-LogLine ('Exported CSV: {0}' -f $sfd.FileName)
    }
})

$btnExportHtml.Add_Click({
    $info = Get-ActiveExportInfo
    if (-not $info -or -not $info.Rows -or @($info.Rows).Count -eq 0) {
        Add-LogLine 'Export HTML: nothing to export.'
        return
    }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Filter = 'HTML Files (*.html)|*.html'
    $sfd.FileName = ('CollectionManager-{0}-{1}.html' -f $info.Name, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $sfd.InitialDirectory = Resolve-CmReportsPath -ToolRoot $PSScriptRoot -Site $script:Site -Create
    if ($sfd.ShowDialog() -eq $true) {
        Export-CollectionHtml -Collections @($info.Rows) -Columns $info.Columns -OutputPath $sfd.FileName
        Add-LogLine ('Exported HTML: {0}' -f $sfd.FileName)
    }
})

# =============================================================================
# Options dialog -- Connection / About. Phase 6.
# =============================================================================
function Show-OptionsDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param()

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Options"
    Width="640" Height="380"
    MinWidth="560" MinHeight="380"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1"
    ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="CategoryRowStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="Height" Value="36"/>
                <Setter Property="HorizontalContentAlignment" Value="Left"/>
                <Setter Property="Padding" Value="14,0,14,0"/>
                <Setter Property="FontSize" Value="13"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
                <Setter Property="Margin" Value="0"/>
            </Style>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/>
                <Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square.Accent}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="MinWidth" Value="90"/>
                <Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="180"/>
            <ColumnDefinition Width="1"/>
            <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <Border Grid.Column="0" Grid.Row="0" Padding="6,12,0,12">
            <StackPanel>
                <Button x:Name="btnCatConnection" Content="Connection" Style="{StaticResource CategoryRowStyle}" ToolTip="Show the site code and SMS Provider settings."/>
                <Button x:Name="btnCatAbout"      Content="About"      Style="{StaticResource CategoryRowStyle}" ToolTip="Show the version and license of Collection Manager."/>
            </StackPanel>
        </Border>

        <Border Grid.Column="1" Grid.Row="0" Background="{DynamicResource MahApps.Brushes.Gray8}"/>

        <Grid Grid.Column="2" Grid.Row="0" Margin="20,16,20,16">
            <StackPanel x:Name="paneConnection" Visibility="Visible">
                <TextBlock Text="Configuration Manager Connection" FontSize="13" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <TextBlock x:Name="lblSiteCode" Text="Site Code" FontSize="14" FontWeight="Bold" Margin="0,4,0,2"
                           Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtSiteCode" FontSize="12" Padding="6,4,6,4" ToolTip="Enter the three-character site code of the ConfigMgr site."
                         Controls:TextBoxHelper.Watermark="For example, P01" Width="120" HorizontalAlignment="Left"/>
                <TextBlock x:Name="lblSmsProvider" Text="SMS Provider FQDN" FontSize="14" FontWeight="Bold" Margin="0,12,0,2"
                           Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtSmsProvider" FontSize="12" Padding="6,4,6,4" ToolTip="Enter the FQDN of the SMS Provider computer."
                         Controls:TextBoxHelper.Watermark="For example, cm01.contoso.com"/>
                <TextBlock Text="Used as the root of the site drive. Collection Manager reads (Get-CMDeviceCollection) and writes (New, Set, Remove). The account that runs this app needs the matching ConfigMgr permissions."
                           FontSize="11" TextWrapping="Wrap" Margin="0,16,0,0"
                           Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            </StackPanel>

            <StackPanel x:Name="paneAbout" Visibility="Collapsed">
                <TextBlock Text="About" FontSize="13" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <TextBlock x:Name="txtAboutVersion" Text="Collection Manager v1.2.1"
                           FontSize="13" FontWeight="SemiBold"/>
                <TextBlock Text="Browse, create, copy, and remove Configuration Manager device collections. Edit query rules in a local WQL editor. Validation runs the query on the site. Preview Results shows the returned rows. Apply ready-made operational queries or fill out parameterized templates and add the resulting rule to a target collection."
                           FontSize="12" TextWrapping="Wrap" Margin="0,8,0,0"/>
                <TextBlock Text="238 ready-made operational queries plus 20 parameterized templates ship with the app."
                           FontSize="12" TextWrapping="Wrap" Margin="0,12,0,0"/>
                <TextBlock Text="Author: Jason Ulbright. License: MIT."
                           FontSize="11" Margin="0,16,0,0"
                           Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            </StackPanel>
        </Grid>

        <Border Grid.Row="1" Grid.ColumnSpan="3" Padding="16,12,16,12">
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="btnOk"     Content="OK"     Style="{StaticResource DialogAccentButton}" IsDefault="True" ToolTip="Save the site code and the SMS Provider, then close the dialog."/>
                <Button x:Name="btnCancel" Content="Cancel" Style="{StaticResource DialogButton}" Margin="0" IsCancel="True" ToolTip="Close the dialog and discard the changes."/>
            </StackPanel>
        </Border>
    </Grid>
</Controls:MetroWindow>
'@

    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg

    Set-DialogTheme -Dialog $dlg

    $btnCatConnection = $dlg.FindName('btnCatConnection')
    $btnCatAbout      = $dlg.FindName('btnCatAbout')
    $paneConnection   = $dlg.FindName('paneConnection')
    $paneAbout        = $dlg.FindName('paneAbout')
    $txtAboutVersion  = $dlg.FindName('txtAboutVersion')
    if ($txtAboutVersion) { $txtAboutVersion.Text = ($txtAboutVersion.Text -replace 'v[0-9][0-9\.]*[0-9]\s*$', ('v' + $script:AppVersion)) }
    $txtSiteCode      = $dlg.FindName('txtSiteCode')
    $txtSmsProvider   = $dlg.FindName('txtSmsProvider')
    $btnOk            = $dlg.FindName('btnOk')
    $btnCancel        = $dlg.FindName('btnCancel')

    $txtSiteCode.Text    = [string]$global:Prefs.SiteCode
    if ($script:Site.Active) {
        # The launcher chooses the site. A tool that is open keeps its site until it restarts.
        $txtSiteCode.IsReadOnly = $true
        $txtSiteCode.ToolTip = 'Change the site in the AppPackager Suite launcher, then restart this tool.'
    }
    $txtSmsProvider.Text = [string]$global:Prefs.SMSProvider

    $btnCatConnection.Add_Click({
        $paneConnection.Visibility = [System.Windows.Visibility]::Visible
        $paneAbout.Visibility      = [System.Windows.Visibility]::Collapsed
    })
    $btnCatAbout.Add_Click({
        $paneConnection.Visibility = [System.Windows.Visibility]::Collapsed
        $paneAbout.Visibility      = [System.Windows.Visibility]::Visible
    })

    $btnOk.Add_Click({
        $newSite     = ([string]$txtSiteCode.Text).Trim()
        if ($script:Site.Active) { $newSite = [string]$global:Prefs.SiteCode }
        $newProvider = ([string]$txtSmsProvider.Text).Trim()
        $connectionChanged = ($newSite -ne [string]$global:Prefs.SiteCode) -or
                             ($newProvider -ne [string]$global:Prefs.SMSProvider)

        $global:Prefs.SiteCode    = $newSite
        $global:Prefs.SMSProvider = $newProvider
        Save-CmPreferences -Prefs $global:Prefs
        Sync-FooterSite

        if ($connectionChanged) {
            Stop-RulesLoad
            Dispose-BgWork
            Close-SuiteBgRunspace -Runspace $script:BgRunspace
    Close-SuiteBgRunspace -Runspace $script:MemberRunspace
            $script:BgRunspace = $null
            $script:BgState           = $null
            $script:IsConnected = $false
            $btnConnect.Content       = 'Connect Site'
            $btnConnect.IsEnabled     = $true
            $script:CollectionInventoryLoaded = $false
            $script:Collections       = @()
            $script:RawCollections    = @()
            $script:CollectionRulesIndex = [hashtable]::Synchronized(@{})
            $script:Folders           = @()
            $script:FolderById        = @{}
            $script:LastRefreshTime   = $null
            $script:WqlSelectedCollection = $null
            $script:SiteSavedQueries = @()
            $script:SiteSavedQueriesLoaded = $false
            $script:SelectedSiteSavedQueryId = ''
            $script:LoadedSiteSavedQueryId = ''
            $gridSavedQueries.ItemsSource = @()
            $txtSavedQueryName.Clear()
            $txtSavedQueryComment.Clear()
            $txtSavedQueryTargetClass.Clear()
            $txtSavedQueryLimitId.Clear()
            $gridCollections.ItemsSource = @()
            Apply-WqlCollectionSelection -Collection $null
            Update-WqlTreeFromState
            $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
            $btnRefresh.IsEnabled       = $true
        }

        $dlg.DialogResult = $true
        $dlg.Close()
    })
    $btnCancel.Add_Click({
        $dlg.DialogResult = $false
        $dlg.Close()
    })

    [void]$dlg.ShowDialog()
    Update-StatusBarSummary
}

$btnOptions.Add_Click({ Show-OptionsDialog })

# =============================================================================
# Window state persistence (WinForms->WPF schema bridge, geometry: SuiteCommon).
# =============================================================================
$global:WindowStatePath = Join-Path $PSScriptRoot 'CollectionManager.windowstate.json'

$window.Add_Closing({
    param($s, $e)
    $null = $s
    # A site change in progress is not cut off: the window stays until the change has reported.
    if (Test-SuiteUiWorkActive) { $e.Cancel = $true; return }
    Close-SuiteBgRunspace -Runspace $script:SiteActionRunspace
    Save-WindowState -Window $window -Path $global:WindowStatePath -ExtraState @{ ActiveView = $script:ActiveView }
    Stop-RulesLoad
    Dispose-BgWork
    Close-SuiteBgRunspace -Runspace $script:BgRunspace
    Close-SuiteBgRunspace -Runspace $script:MemberRunspace
})

$window.Add_Loaded({
    # The first start, with no saved window state, opens maximized: the design size is a 1080p work area.
    if (-not (Test-Path -LiteralPath $global:WindowStatePath)) { $window.WindowState = [System.Windows.WindowState]::Maximized }
    Restore-WindowState -Window $window -Path $global:WindowStatePath -OnStateLoaded {
        param($s)
        if ($s.ActiveView -in @('Collections','WQL Editor','Templates')) {
            Set-ActiveView -View ([string]$s.ActiveView)
        }
    }

    # Apply user theme prefs AFTER the chrome has fully attached.
    $isDark = [bool]$global:Prefs['DarkMode']
    if (-not $isDark) {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Light.Blue')
    }
    Update-TitleBarBrushes

    Update-ActionBarVisibility
    Update-StatusBarSummary
    try { [void](Initialize-SuiteFooter -Window $window -StatusName 'txtStatus' -OnOpenOptions { Show-OptionsDialog }) }
    catch { Write-Log ('Footer: {0}' -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine 'The footer failed. The log file has the details.' }
    Sync-FooterSite
    $null = Start-SuiteSiteWatch -Window $window -Site $script:Site
    if ($script:Site.Active) { Add-LogLine ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder) }
    Add-LogLine 'Collection Manager ready. Connect to the site for query work, or refresh to load all collections.'

    # Auto-load templates so the Templates view is populated on first switch
    # without requiring a ConfigMgr connection.
    Invoke-LoadTemplates
})

# =============================================================================
# Run.
# =============================================================================
# Suite update notice: one shared daily lookup across the suite tools; the launcher installs.
$null = Start-SuiteUpdateNotice -Path $PSScriptRoot -OnResult { param($u) if ($u.Available) { Add-LogLine ('Suite update available: v{0}. Update from the AppPackager Suite Launcher.' -f $u.Latest) } }
[void]$window.ShowDialog()
try { Stop-Transcript | Out-Null } catch { $null = $_ }
