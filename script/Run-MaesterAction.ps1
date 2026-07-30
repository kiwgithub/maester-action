param (
    [Parameter(Mandatory = $true, HelpMessage = 'The Entra Tenant Id')]
    [string]$TenantId,

    [Parameter(Mandatory = $true, HelpMessage = 'The Client Id of the Service Principal')]
    [string]$ClientId,

    [Parameter(Mandatory = $true, HelpMessage = 'The path for the files and pester tests')]
    [string]$Path,

    [Parameter(Mandatory = $false, HelpMessage = 'If true, auto-update tests in public-tests to the version in the current module')]
    [bool]$IncludePublicTests = $true,

    [Parameter(Mandatory = $false, HelpMessage = 'The Pester verbosity level')]
    [ValidateSet('None', 'Normal', 'Detailed', 'Diagnostic')]
    [string]$PesterVerbosity = 'None',

    [Parameter(Mandatory = $false, HelpMessage = 'The mail user id')]
    [string]$MailUser = '',

    [Parameter(Mandatory = $false, HelpMessage = 'The mail recipients separated by comma')]
    [string]$MailRecipients = '',

    [Parameter(Mandatory = $false, HelpMessage = 'The test result uri')]
    [string]$TestResultURI = '',

    [Parameter(Mandatory = $false, HelpMessage = 'The tags to include in the tests')]
    [string]$IncludeTags = '',

    [Parameter(Mandatory = $false, HelpMessage = 'The tags to exclude in the tests')]
    [string]$ExcludeTags = '',

    [Parameter(Mandatory = $false, HelpMessage = 'Include Exchange Online tests')]
    [bool]$IncludeExchange = $true,

    [Parameter(Mandatory = $false, HelpMessage = 'ExchangeOnlineManagement module version to install (Install-Module -RequiredVersion). Empty installs the latest from the PowerShell Gallery.')]
    [string]$ExchangeModuleVersion = '',

    [Parameter(Mandatory = $false, HelpMessage = 'Include Teams tests')]
    [bool]$IncludeTeams = $true,

    [Parameter(Mandatory = $false, HelpMessage = 'Include long running tests')]
    [bool]$IncludeLongRunning = $false,

    [Parameter(Mandatory = $false, HelpMessage = 'Include preview tests')]
    [bool]$IncludePreview = $false,

    [Parameter(Mandatory = $false, HelpMessage = 'Maester version to install, options: latest, preview, or specific version')]
    [string]$MaesterVersion = '',

    [Parameter(Mandatory = $false, HelpMessage = 'Pester module version to install and import before Maester (Install-Module -RequiredVersion). Empty uses the latest.')]
    [string]$PesterVersion = '',

    [Parameter(Mandatory = $false, HelpMessage = 'Disable telemetry')]
    [bool]$DisableTelemetry = $false,

    [Parameter(Mandatory = $false, HelpMessage = 'Debug run')]
    [bool]$IsDebug = $false,

    [Parameter(Mandatory = $false, HelpMessage = 'Add test results to GitHub step summary. Options: Full, Summary, Table, false. Legacy true is treated as Full.')]
    [string]$GitHubStepSummary = 'false',

    [Parameter(Mandatory = $false, HelpMessage = 'Teams Webhook Uri to send test results to, see: https://maester.dev/docs/monitoring/teams')]
    [string]$TeamsWebhookUri = $null,

    [Parameter(Mandatory = $false, HelpMessage = 'Teams notification channel ID')]
    [string]$TeamsChannelId = $null,

    [Parameter(Mandatory = $false, HelpMessage = 'Teams notification teams ID')]
    [string]$TeamsTeamId = $null
)

BEGIN {
    Write-Host "🔥 Maester Github Action 🔥 requested module: $MaesterVersion"

    # Emit module/assembly diagnostics so a future MSAL clash is identifiable from the
    # log alone: installed module versions, the MSAL DLL each module packages, and the
    # MSAL assembly actually loaded into this session.
    function Write-MsalDiagnostic {
        Write-Host '🔎 Module and MSAL assembly diagnostics'
        foreach ($moduleName in 'Maester', 'Microsoft.Graph.Authentication', 'ExchangeOnlineManagement', 'Pester') {
            # Prefer the imported module (what the run actually binds to) over the
            # newest on disk; multiple versions can be installed side by side.
            $module = Get-Module -Name $moduleName | Sort-Object -Property Version -Descending | Select-Object -First 1
            $importState = 'imported'
            if ($null -eq $module) {
                $module = Get-Module -Name $moduleName -ListAvailable | Sort-Object -Property Version -Descending | Select-Object -First 1
                $importState = 'installed, not imported'
            }
            if ($null -eq $module) {
                Write-Host "   $($moduleName): not installed"
                continue
            }
            Write-Host "   $($moduleName): $($module.Version) ($importState)"
            Get-ChildItem -Path $module.ModuleBase -Filter 'Microsoft.Identity.Client.dll' -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
                $dllVersion = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($_.FullName).FileVersion
                Write-Host "     packaged Microsoft.Identity.Client.dll: $dllVersion ($($_.FullName))"
            }
        }
        $loadedMsal = [System.AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'Microsoft.Identity.Client' }
        if ($loadedMsal) {
            foreach ($assembly in $loadedMsal) {
                Write-Host "   loaded Microsoft.Identity.Client assembly: $($assembly.GetName().Version) ($($assembly.Location))"
            }
        } else {
            Write-Host '   loaded Microsoft.Identity.Client assembly: none loaded yet'
        }
    }

    # Exchange Online is installed, imported AND connected before Maester (and
    # therefore Microsoft.Graph.Authentication, a Maester required module) enters the
    # session. .NET's first-loaded-wins assembly binding makes Graph-before-Exchange
    # the documented failing direction: EXO cmdlets break with "Could not load file or
    # assembly 'Microsoft.Identity.Client'", Maester's ORCA collection silently
    # degrades, and all ORCA tests fail with blank results. Connecting here, before
    # any Graph assembly loads, guarantees EXO's own assembly set wins.
    # (A DLLPickle preload was tried first and reverted: its bundled
    # System.IdentityModel.Tokens.Jwt conflicted with the copy ExchangeOnlineManagement
    # 3.10.1 loads during Connect-ExchangeOnline.)
    if ($IncludeExchange) {
        # Dot-source the token helper early; it is normally loaded further down in BEGIN.
        $scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
        if (-not (Get-Command Get-MtAccessTokenUsingCli -ErrorAction SilentlyContinue)) {
            $accessTokenScript = Join-Path -Path $scriptPath -ChildPath 'Get-MtAccessTokenUsingCli.ps1'
            if (Test-Path $accessTokenScript) {
                . $accessTokenScript
            } else {
                Write-Error "❌ Access token script not found: $accessTokenScript"
                exit 1
            }
        }

        if ([string]::IsNullOrWhiteSpace($ExchangeModuleVersion)) {
            Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force
            Import-Module ExchangeOnlineManagement
        } else {
            try {
                Install-Module ExchangeOnlineManagement -Scope CurrentUser -RequiredVersion $ExchangeModuleVersion -Force -ErrorAction Stop
                Import-Module ExchangeOnlineManagement -RequiredVersion $ExchangeModuleVersion -ErrorAction Stop
            } catch {
                Write-Error "❌ Failed to install ExchangeOnlineManagement version $ExchangeModuleVersion. Please check the version number."
                Write-Host "::error title=EXO-MODULE-INSTALL-FAILED::Failed to install ExchangeOnlineManagement version $ExchangeModuleVersion. $($_.Exception.Message)"
                exit 1
            }
        }

        # Named session checks. Each failure mode gets a distinct error title so the
        # workflow log names the actual fault instead of surfacing it later as dozens
        # of blank ORCA test failures.

        # 1. Connect-ExchangeOnline is where EXO's bundled assemblies actually load;
        #    an assembly load failure here is a packaging/version conflict, not a
        #    tenant or credential problem.
        try {
            $outlookToken = Get-MtAccessTokenUsingCli -ResourceUrl 'https://outlook.office365.com'
            Connect-ExchangeOnline -AccessToken $outlookToken -AppId $ClientId -Organization $TenantId -ShowBanner:$false -ErrorAction Stop
            Write-Host "✔️ Exchange Online connected."
        } catch {
            if ($_.Exception.Message -match 'Could not load file or assembly') {
                Write-Host "::error title=EXO-CONNECT-ASSEMBLY-CLASH::Connect-ExchangeOnline failed loading an assembly. This is a module/assembly version conflict, not a control gap or credential problem. $($_.Exception.Message)"
            } else {
                Write-Host "::error title=EXO-CONNECT-FAILED::Connect-ExchangeOnline failed. $($_.Exception.Message)"
            }
            Write-MsalDiagnostic
            exit 1
        }

        # Remaining checks all run before any exit so a single run reports the full
        # picture instead of one fault per run. Each failure is classified: assembly
        # clash (module packaging), unauthorized (service principal permissions or
        # directory role, a tenant-side fix), or other.
        $exoCheckFailures = 0

        # 2. Get-EXOMailbox exercises the recipient REST endpoint. An assembly load
        #    failure is the MSAL clash; an HTTP 401/403 is app-only RBAC (the session
        #    can be valid for policy cmdlets while recipient cmdlets are refused).
        try {
            $null = Get-EXOMailbox -ResultSize 1 -ErrorAction Stop
            Write-Host '✔️ EXO recipient check passed (Get-EXOMailbox).'
        } catch {
            $exoCheckFailures++
            # Strip non-printable characters; some EXO REST errors embed binary garbage.
            $checkError = ($_.Exception.Message -replace '[^\x20-\x7e]', '').Trim()
            if ($checkError.Length -gt 300) { $checkError = $checkError.Substring(0, 300) + '...' }
            if ($checkError -match 'Could not load file or assembly') {
                Write-Host "::error title=EXO-MSAL-ASSEMBLY-CLASH::Get-EXOMailbox failed loading an assembly. This is a module/assembly version conflict, not a control gap. $checkError"
            } elseif ($checkError -match 'HttpStatusCode=40[13]|not allowed to call|Unauthorized') {
                Write-Host "::error title=EXO-MAILBOX-UNAUTHORIZED::Get-EXOMailbox was refused by the Exchange REST service. The app-only session lacks rights for recipient cmdlets - check the service principal's Exchange Online app permissions and its directory role assignment. This is a tenant-side fix, not a module or pipeline problem. $checkError"
            } else {
                Write-Host "::error title=EXO-SESSION-CHECK-FAILED::Get-EXOMailbox failed after Connect-ExchangeOnline. $checkError"
            }
        }

        # 3. Get-AtpPolicyForO365 not resolving means the MDO cmdlets never entered the
        #    session (app permissions or directory role assignment on the service
        #    principal, not a module problem). Maester's ORCA collection gates six
        #    policy collections behind exactly this Get-Command check and degrades
        #    silently, which then fails all ORCA tests with blank results.
        if (-not (Get-Command Get-AtpPolicyForO365 -ErrorAction SilentlyContinue)) {
            $exoCheckFailures++
            Write-Host '::error title=EXO-MDO-CMDLETS-MISSING::Get-AtpPolicyForO365 did not resolve in this session. The ORCA/MDO policy collection would silently degrade and every ORCA test would fail with a blank result. Check the service principal''s Exchange Online app permissions and directory role assignment.'
        } else {
            # 4. Resolving but returning nothing is unusual but not necessarily fatal.
            try {
                $atpPolicy = Get-AtpPolicyForO365 -ErrorAction Stop
                if ($null -eq $atpPolicy) {
                    Write-Host '::warning title=EXO-ATP-POLICY-EMPTY::Get-AtpPolicyForO365 resolved but returned no policy. MDO-dependent tests may report incomplete data.'
                } else {
                    Write-Host '✔️ MDO session check passed (Get-AtpPolicyForO365 returned data).'
                }
            } catch {
                Write-Host "::warning title=EXO-ATP-POLICY-ERROR::Get-AtpPolicyForO365 resolved but threw: $($_.Exception.Message)"
            }
        }

        if ($exoCheckFailures -gt 0) {
            Write-MsalDiagnostic
            Write-Host "❌ $exoCheckFailures EXO session check(s) failed; not running tests against a degraded session."
            exit 1
        }
    }

    # Install Maester
    if ($MaesterVersion -eq "latest" -or $MaesterVersion -eq "") {
        Install-Module Maester -Scope CurrentUser -Force
    } elseif ($MaesterVersion -eq "preview") {
        Install-Module Maester -Scope CurrentUser -AllowPrerelease -Force
    } else { # it is not empty and not latest or preview
        try {
            Install-Module Maester -Scope CurrentUser -RequiredVersion $MaesterVersion -AllowPrerelease -Force
        } catch {
            Write-Error "❌ Failed to install Maester version $MaesterVersion. Please check the version number."
            Write-Error $_.Exception.Message
            Write-Host "::error ::Failed to install Maester version $MaesterVersion. Please check the version number."
            exit 1
        }
    }

    # If requested, pin Pester and import it before Maester so the test run binds to
    # this version instead of the newest installed (Install-Module Maester pulls the
    # latest Pester in as a dependency). Pester 6.0 broke Maester's ORCA checks:
    # PowerShell class types like [PolicyInfo] fail to resolve under its new script
    # scoping, which fails every ORCA test with a blank result. Maester's manifest
    # accepts any Pester version (0.0.0), so an already-imported pin satisfies it.
    if (-not [string]::IsNullOrWhiteSpace($PesterVersion)) {
        try {
            Install-Module Pester -Scope CurrentUser -RequiredVersion $PesterVersion -Force -ErrorAction Stop
            Import-Module Pester -RequiredVersion $PesterVersion -ErrorAction Stop
            Write-Host "📃 Pester pinned to $PesterVersion"
        } catch {
            Write-Host "::error title=PESTER-PIN-FAILED::Failed to install or import Pester $PesterVersion. $($_.Exception.Message)"
            exit 1
        }
    }

    # Embed the ORCA classes into the root module before importing. Maester 2.2.0
    # defines them in OrcaClasses.ps1 loaded via the manifest's ScriptsToProcess; once
    # Connect-ExchangeOnline's implicit-remoting session module is imported, name-based
    # lookup of those classes fails from every session state (module, script, global)
    # and all 67 ORCA tests fail blank with "Cannot find type [PolicyInfo]". Classes
    # compiled into the same file as the functions that reference them resolve through
    # the compile-time type table instead, which is immune to that fault.
    $preImportModule = Get-Module -Name 'Maester' -ListAvailable | Sort-Object -Property Version -Descending | Select-Object -First 1
    $orcaClassesFile = Join-Path $preImportModule.ModuleBase 'OrcaClasses.ps1'
    if (Test-Path $orcaClassesFile) {
        $rootPsm1 = Join-Path $preImportModule.ModuleBase 'Maester.psm1'
        if (-not (Select-String -Path $rootPsm1 -Pattern 'ORCA classes embedded by maester-action' -Quiet)) {
            # Strip the analyzer attributes and the bare param() so the appended block
            # stays valid mid-file; class definitions are position-independent.
            $orcaClassLines = Get-Content $orcaClassesFile | Where-Object {
                $_ -notmatch '^\[Diagnostics\.CodeAnalysis' -and $_.Trim() -ne 'param()'
            }
            Add-Content -Path $rootPsm1 -Value ("`n# ORCA classes embedded by maester-action (ScriptsToProcess classes are not resolvable after Connect-ExchangeOnline)`n" + ($orcaClassLines -join "`n"))
            $parseErrors = $null
            [System.Management.Automation.Language.Parser]::ParseFile($rootPsm1, [ref]$null, [ref]$parseErrors) | Out-Null
            Write-Host "📃 Embedded OrcaClasses.ps1 into Maester.psm1 (parse errors: $($parseErrors.Count))"
        }
    }

    # Get installed version of Maester
    Import-Module Maester -Force -ErrorAction SilentlyContinue
    $installedModule = Get-Module -Name 'Maester' -ListAvailable | Sort-Object -Property Version -Descending | Select-Object -First 1
    $installedVersion = $installedModule | Select-Object -ExpandProperty Version
    Write-Host "📃 Installed Maester version: $installedVersion"

    # Preflight: Maester's ORCA checks construct PowerShell classes (PolicyInfo etc.)
    # defined in OrcaClasses.ps1, loaded via the manifest's ScriptsToProcess. If those
    # types don't resolve from module scope, every ORCA test fails with a blank result
    # ("Cannot find type [PolicyInfo]") deep inside the test run. Verify now, attempt
    # to self-heal by re-sourcing the class file, and fail fast with a named error
    # otherwise. Skipped when the module layout has no OrcaClasses.ps1 (older/newer
    # Maester builds embed the classes elsewhere and don't exhibit the fault).
    $orcaClassesFile = Join-Path $installedModule.ModuleBase 'OrcaClasses.ps1'
    if (Test-Path $orcaClassesFile) {
        $orcaTypeResolves = & (Get-Module Maester) {
            try { $null = New-Object -TypeName PolicyInfo -Property @{}; $true } catch { $false }
        }
        if ($orcaTypeResolves) {
            Write-Host '✔️ ORCA class preflight passed (PolicyInfo resolves from module scope).'
        } else {
            # Session-state heals (script-scope, module-scope, global-scope class
            # definition) were all tried in v1.2.0-kiwanis.5/6 and do not work once the
            # EXO implicit-remoting module is loaded; embedding before import is the
            # only known fix. If this still fires, that embed failed - investigate.
            Write-Host "::error title=ORCA-CLASSES-UNRESOLVED::PowerShell class types (PolicyInfo) do not resolve from Maester module scope even with OrcaClasses.ps1 embedded into Maester.psm1. Every ORCA test would fail with a blank result. PSVersion=$($PSVersionTable.PSVersion) Maester=$($installedVersion)"
            exit 1
        }
    }

    # If specified, install/update public-tests to the version in the current module
    if ($IncludePublicTests -eq $true) {
        $publicTestsPath = Join-Path -Path $Path -ChildPath 'public-tests'
        Install-MaesterTests -Path $publicTestsPath
    }

    # if command Get-MtAccessTokenUsingCli is not found, import the file with dot-sourcing
    $scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
    if (-not (Get-Command Get-MtAccessTokenUsingCli -ErrorAction SilentlyContinue)) {
        $accessTokenScript = Join-Path -Path $scriptPath -ChildPath 'Get-MtAccessTokenUsingCli.ps1'
        if (Test-Path $accessTokenScript) {
            Write-Debug "Importing script: $accessTokenScript"
            . $accessTokenScript
        } else {
            Write-Error "❌ Access token script not found: $accessTokenScript"
            exit 1
            return
        }
    }

    # Load new MarkdownWriter
    $markdownReportScript = Join-Path -Path $scriptPath -ChildPath 'Get-MtMarkdownReportAction.ps1'
    # Normalise the step summary input once: legacy 'true' → 'Full', 'false' / empty / anything else → disabled
    $summaryMode = switch ($GitHubStepSummary.ToLower()) {
        'true'    { 'Full' }
        'full'    { 'Full' }
        'summary' { 'Summary' }
        'table'   { 'Table' }
        default   { 'Disabled' }
    }
    # Test if we even need this script since it is included in version 1.0.79 or higher
    if (($summaryMode -ne 'Disabled') -and ($installedVersion -lt [version]'1.0.79')) {
        if (Test-Path $markdownReportScript) {
            Write-Debug "Importing script: $markdownReportScript"
            . $markdownReportScript
        } else {
            Write-Host "❔ Better markdown report not loaded: $markdownReportScript"
        }
    }

    # Check if $Path is set and if it is a valid path
    # if not replace it with the current directory
    if (-not [string]::IsNullOrWhiteSpace($Path)) {
        if (-not (Test-Path $Path)) {
            Write-Host "The provided path does not exist: $Path. Using current directory."
            $Path = (Get-Location).Path
        } else {
            Write-Host "📃 Using provided path: $Path"
        }
    } else {
        $Path = (Get-Location).Path
        Write-Host "❔ No path provided. Using current directory $Path."
    }
}
PROCESS {
    # Exchange Online was installed, imported and connected in BEGIN, before Maester
    # (and therefore Graph.Authentication) loaded any assemblies. See the comment there.
    if (-not $IncludeExchange) {
        Write-Host '📃 Exchange Online tests will be skipped.'
    }

    $graphToken = Get-MtAccessTokenUsingCli -ResourceUrl 'https://graph.microsoft.com' -AsSecureString

    # Connect to Microsoft Graph with the token as secure string
    Connect-MgGraph -AccessToken $graphToken -NoWelcome
    Write-Host "✔️ Graph connected"

    # Check if we need to connect to Teams
    if ($IncludeTeams) {
        Install-Module MicrosoftTeams -Scope CurrentUser -Force
        Import-Module MicrosoftTeams

        $teamsToken = Get-MtAccessTokenUsingCli -ResourceUrl '48ac35b8-9aa8-4d74-927d-1f4a14a0b239'

        $regularGraphToken = ConvertFrom-SecureString -SecureString $graphToken -AsPlainText
        $tokens = @($regularGraphToken, $teamsToken)
        Connect-MicrosoftTeams -AccessTokens $tokens -Verbose
        Write-Host "✔️ Microsoft Teams connected."
    } else {
        Write-Host '📃 Teams tests will be skipped.'
    }

    # Configure test results
    $PesterConfiguration = New-PesterConfiguration
    $PesterConfiguration.Output.Verbosity = $PesterVerbosity
    Write-Host "📃 Pester verbosity level set to: $($PesterConfiguration.Output.Verbosity.Value)"

    $MaesterParameters = @{
        Path                 = $Path
        PesterConfiguration  = $PesterConfiguration
        OutputFolder         = 'test-results'
        OutputFolderFileName = 'test-results'
        PassThru             = $true
        NonInteractive       = $true
    }

    # Check if test tags are provided
    if ( [string]::IsNullOrWhiteSpace($IncludeTags) -eq $false ) {
        $TestTags = $IncludeTags -split ','
        $MaesterParameters.Add( 'Tag', $TestTags )
        Write-Host "📃 Including tests with tags: $TestTags"
    }

    # Check if exclude test tags are provided
    if ( [string]::IsNullOrWhiteSpace($ExcludeTags) -eq $false ) {
        $ExcludeTestTags = $ExcludeTags -split ','
        $MaesterParameters.Add( 'ExcludeTag', $ExcludeTestTags )
        Write-Host "📃 Excluding tests with tags: $ExcludeTestTags"
    }

    # Check if long running tests are enabled
    if ($IncludeLongRunning) {
         $MaesterParameters.Add('IncludeLongRunning', $true)
         Write-Host "📃 Including long running tests."
    }

    # Check if preview tests are enabled
    if ($IncludePreview) {
         $MaesterParameters.Add('IncludePreview', $true)
         Write-Host "📃 Including preview tests."
    }

    # Check if mail recipients and mail userid are provided
    if ( [string]::IsNullOrWhiteSpace($MailUser) -eq $false ) {
        if ( [string]::IsNullOrWhiteSpace( $MailRecipients ) -eq $false ) {
            # Add mail parameters
            $MaesterParameters.Add( 'MailUserId', $MailUser )
            $Recipients = $MailRecipients -split ','
            $MaesterParameters.Add( 'MailRecipient', $Recipients )
            $MaesterParameters.Add( 'MailTestResultsUri', $TestResultURI )
            Write-Host "📃 Mail notification configured"
        } else {
            Write-Warning 'Mail recipients are not provided. Skipping mail notification.'
        }
    }

    if ([string]::IsNullOrWhiteSpace($TeamsChannelId) -eq $false -and [string]::IsNullOrWhiteSpace($TeamsTeamId) -eq $false) {
        $MaesterParameters.Add( 'TeamChannelId', $TeamsChannelId )
        $MaesterParameters.Add( 'TeamId', $TeamsTeamId )
        Write-Host "📃 Teams notifications configured on Team ID"
    }

    # Check if disable telemetry is provided
    if ($DisableTelemetry ) {
        $MaesterParameters.Add( 'DisableTelemetry', $true )
        Write-Host "📃 Telemetry disabled 🛑."
    }

    # Check if Teams Webhook Uri is provided
    if ($TeamsWebhookUri) {
        $MaesterParameters.Add( 'TeamChannelWebhookUri', $TeamsWebhookUri )
        Write-Host "::add-mask::$TeamsWebhookUri"
        Write-Host "📃 Teams Webhook Uri configured."
    }

    if ($IsDebug) {
        Write-Debug "Debug mode is enabled. Parameters: $($MaesterParameters | Out-String)"
    }


    # Check all parameters against the installed Maester version and remove the ones that are not supported
    # A warning to show which parameters are not supported seems better then not executing any tests at all
    $maesterCommand = Get-Command -Name Invoke-Maester
    $missingParameters = $MaesterParameters.Keys | Where-Object { $_ -notin  $maesterCommand.Parameters.Keys }
    foreach ($parameter in $missingParameters) {
        Write-Host "❌ Maester version: $($maesterCommand.Version) does not support parameter '-$parameter'. Please check version compatibility."
        $MaesterParameters.Remove($parameter)
    }

    # Always emit module/MSAL diagnostics before the test run so every log records
    # which module and assembly versions were in play.
    Write-MsalDiagnostic

    # Clear any cached EXO/ORCA collection left in this session. Maester's ORCA cache
    # ($__MtSession.OrcaCache) is only emptied by Clear-MtExoCache; Invoke-Maester has
    # no cache handling, so a poisoned collection would survive into the test run.
    if (Get-Command Clear-MtExoCache -ErrorAction SilentlyContinue) {
        Clear-MtExoCache
        Write-Host '📃 Cleared Maester EXO/ORCA session cache.'
    }

    try {
        # Run Maester tests
        Write-Host "🕑 Start test execution $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
        $results = Invoke-Maester @MaesterParameters
        Write-Host "🕑 Maester tests executed $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    } catch {
        Write-Error "Failed to run Maester tests. Please check the parameters. $($_.Exception.Message) at $($_.InvocationInfo.ScriptLineNumber) in $($_.InvocationInfo.ScriptName)"
        Write-Host "::error file=$($_.InvocationInfo.ScriptName),line=$($_.InvocationInfo.ScriptLineNumber),title=Maester exception::Failed to run Maester tests. Please check the parameters."
        exit $LASTEXITCODE
        return
    }

    if ($null -eq $results) {
        Write-Host "❌No test results found. Please check the parameters."
        Write-Host "::error title=No test results::No test results found. Please check the parameters."
        exit 1
    }

    # Write output variable
    $testResultsFile = "test-results/test-results.json"
    $fullTestResultsFile = Resolve-Path -Path $testResultsFile -ErrorAction SilentlyContinue
    if (Test-Path $fullTestResultsFile) {
        try {
            Write-Host "📝 Setting output variables"
            Add-Content -Path $env:GITHUB_OUTPUT -Value "results_json=$fullTestResultsFile"
            Add-Content -Path $env:GITHUB_OUTPUT -Value "tests_total=$($results.TotalCount)"
            Add-Content -Path $env:GITHUB_OUTPUT -Value "tests_failed=$($results.FailedCount)"
            Add-Content -Path $env:GITHUB_OUTPUT -Value "tests_passed=$($results.PassedCount)"
            Add-Content -Path $env:GITHUB_OUTPUT -Value "tests_skipped=$($results.SkippedCount)"
            Add-Content -Path $env:GITHUB_OUTPUT -Value "result=$($results.Result)"

        } catch {
            Write-Host "❌ Failed to write to output variable. $($_.Exception.Message) at $($_.InvocationInfo.Line) in $($_.InvocationInfo.ScriptName)"
            Write-Host "::error file=$($_.InvocationInfo.ScriptName),line=$($_.InvocationInfo.Line),title=Maester exception::Failed to write test result location to output variable."
        }
    }


    # Replace test results markdown file with the new one
    # Check if the 'Get-MtMarkdownReportAction' function is available, this is an improved version to fix all reports under version 1.0.79-preview
    if (Get-Command Get-MtMarkdownReportAction -ErrorAction SilentlyContinue) {
        $testResultsFile = "test-results/test-results.md"
        Move-Item -Path $testResultsFile -Destination "test-results/test-results-orig.md" -Force -ErrorAction SilentlyContinue
        $scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
        $templateFile = Join-Path -Path $scriptPath -ChildPath 'ReportTemplate.md'
        $markdownReport = Get-MtMarkdownReportAction $results $templateFile
        $markdownReport | Out-File -FilePath $testResultsFile -Encoding UTF8 -Force
        Write-Host "🧪 Alternative markdown report generated: $testResultsFile"
    }

    # Write the markdown report to the Github step summary file
    # ($summaryMode was normalised from the step summary input earlier)
    if ($summaryMode -ne 'Disabled') {
        Write-Host "📝 Adding test results to GitHub step summary (mode: $summaryMode)"

        # Build the markdown content for the selected mode into a single string,
        # so the size check/truncation only has to run once before writing.
        $summaryContent = $null

        if ($summaryMode -eq 'Full') {
            # Full mode: use the complete markdown report file (original behaviour)
            $filePath = 'test-results/test-results.md'
            if (Test-Path $filePath) {
                $summaryContent = Get-Content $filePath -Raw
            } else {
                Write-Host "❌ Markdown report not found: $filePath"
            }
        } else {
            # Table and Summary modes: generate compact markdown directly from $results
            $summaryContent = @"
# <img src="https://maester.dev/img/logo.svg" alt="Maester logo" height="40" width="40" /> Maester Test Results

**Tenant:** $($results.TenantName)

**Date:** $($results.ExecutedAt)

| 🔥 <br/> Total Tests | ✅ <br/> Passed | ❌ <br/> Failed | ❔ <br/> Not Run |
|:-:|:-:|:-:|:-:|
| **$($results.TotalCount)** | **$($results.PassedCount)** | **$($results.FailedCount)** | **$($results.NotRunCount)** |
"@

            if ($summaryMode -eq 'Summary') {
                # Summary mode: also append the per-test pass/fail table
                $StatusIcon = @{
                    Passed  = '✅'
                    Failed  = '❌'
                    NotRun  = '❔'
                    Skipped = '🚫'
                }
                $sb = [System.Text.StringBuilder]::new()
                [void]$sb.Append("`n## Test Summary`n`n| Test | Status |`n|-|:-:|`n")
                foreach ($test in $results.Tests) {
                    $icon = if ($StatusIcon.ContainsKey($test.Result)) { $StatusIcon[$test.Result] } else { '❔' }
                    [void]$sb.Append("| $($test.Name) | $icon |`n")
                }
                $summaryContent += $sb.ToString()
            }
        }

        # Single size check for all modes: GitHub's step summary limit is 1024 KB.
        if (-not [string]::IsNullOrEmpty($summaryContent)) {
            $maxSize = 1000KB # GitHub's limit is 1024 KB, but we leave some room for the truncation message and encoding overhead
            $truncationMsg = "`n`n**⚠ TRUNCATED: Output exceeded GitHub's 1024 KB limit.**"

            $summaryBytes = [System.Text.Encoding]::UTF8.GetBytes($summaryContent)
            if ($summaryBytes.Length -gt $maxSize) {
                Write-Host "❌ Truncating output to prevent failure."
                $msgBytes = [System.Text.Encoding]::UTF8.GetBytes($truncationMsg)
                $maxContentBytes = $maxSize - $msgBytes.Length - 4KB
                if ($maxContentBytes -lt 0) { $maxContentBytes = 0 }
                $summaryContent = ([System.Text.Encoding]::UTF8.GetString($summaryBytes, 0, [int]$maxContentBytes)) + $truncationMsg
            }

            Add-Content -Path $env:GITHUB_STEP_SUMMARY -Value $summaryContent
        }
    }

}
END {
    Write-Host '🏁 Maester tests completed!'
    exit 0
    return
}
