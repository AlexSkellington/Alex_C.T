# ==============================================================================
#  Ping_Test.ps1
# ------------------------------------------------------------------------------
#  Runs the REAL Test-Hosts_Parallel (loaded from the built script by AST) the way
#  the window runs it: on a thread whose SynchronizationContext is the WinForms
#  one. Until v2.8.0 every ping then timed out (the reply was posted to the
#  blocked message loop) and every node read "not reachable".
#    - 127.0.0.1 and localhost must answer OK, also with the WinForms context
#    - an address nobody answers (TEST-NET 192.0.2.1) must be FAIL
#    - the caller's SynchronizationContext is unchanged afterwards
# ==============================================================================
param ([string]$ScriptPath = '')

$ErrorActionPreference = 'Stop'
if (-not $ScriptPath) { $ScriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\TBS_Maintenance_Script.ps1' }
if (-not (Test-Path -LiteralPath $ScriptPath)) { Write-Host "Built script not found: $ScriptPath (run Build.ps1)" -ForegroundColor Red; exit 2 }

$pass = 0; $fail = 0
function Check([string]$Name, $Cond, [string]$Note = '')
{
	if ([bool]$Cond) { $script:pass++; Write-Host "  PASS  $Name" -ForegroundColor Green }
	else { $script:fail++; Write-Host ("  FAIL  $Name" + $(if ($Note) { "  -- $Note" })) -ForegroundColor Red }
}

$tokens = $null; $errs = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$tokens, [ref]$errs)
$fn = $ast.Find({ param ($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Test-Hosts_Parallel' }, $true)
if (-not $fn) { Write-Host 'Test-Hosts_Parallel not found in the built script' -ForegroundColor Red; exit 2 }
. ([scriptblock]::Create($fn.Extent.Text))

$plain = Test-Hosts_Parallel -Targets @('127.0.0.1')
Check 'console: 127.0.0.1 answers' ($plain['127.0.0.1'] -eq 'OK') ("got " + $plain['127.0.0.1'])

# Same thread as the window: WinForms SynchronizationContext installed
Add-Type -AssemblyName System.Windows.Forms
$winCtx = New-Object System.Windows.Forms.WindowsFormsSynchronizationContext
[System.Threading.SynchronizationContext]::SetSynchronizationContext($winCtx)
try
{
	$sw = [System.Diagnostics.Stopwatch]::StartNew()
	$gui = Test-Hosts_Parallel -Targets @('127.0.0.1', 'localhost', '192.0.2.1')
	$sw.Stop()
	Check 'window thread: 127.0.0.1 answers (was "not reachable")' ($gui['127.0.0.1'] -eq 'OK') ("got " + $gui['127.0.0.1'])
	Check 'window thread: localhost answers' ($gui['localhost'] -eq 'OK') ("got " + $gui['localhost'])
	Check 'window thread: a dead address is FAIL' ($gui['192.0.2.1'] -eq 'FAIL' -or $gui['192.0.2.1'] -eq 'ERROR') ("got " + $gui['192.0.2.1'])
	Check 'all three probed in parallel (under 4 s)' ($sw.Elapsed.TotalSeconds -lt 4) ("{0:N1} s" -f $sw.Elapsed.TotalSeconds)
	Check 'caller context restored' ([object]::ReferenceEquals([System.Threading.SynchronizationContext]::Current, $winCtx))
}
finally { [System.Threading.SynchronizationContext]::SetSynchronizationContext($null) }

# Exercise the full menu action twice for every node type in the same process.
# Use loopback targets and the real logger/RichTextBox, not a mocked logger.
foreach ($name in @('Write_Log', 'Ping_All_Nodes'))
{
	$definition = $ast.Find({ param ($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
	if (-not $definition) { throw "Missing function: $name" }
	. ([scriptblock]::Create($definition.Extent.Text))
}
Add-Type -AssemblyName System.Drawing
$script:LogBox = New-Object System.Windows.Forms.RichTextBox
$script:ScriptsLog = Join-Path $env:TEMP ('TBS_Ping_' + [guid]::NewGuid().ToString('N'))
$null = New-Item -Path $script:ScriptsLog -ItemType Directory
$script:FunctionResults = @{
	LaneNumToMachineName = @{ '001' = '127.0.0.1' }
	ScaleCodeToIPInfo = @{ '801' = [pscustomobject]@{ FullIP = '127.0.0.1'; ScaleName = 'Test scale' } }
	BackofficeNumToMachineName = @{ '902' = '127.0.0.1' }
}
[System.Threading.SynchronizationContext]::SetSynchronizationContext($winCtx)
try
{
	foreach ($type in @('Lane', 'Scale', 'Backoffice'))
	{
		Ping_All_Nodes -NodeType $type -StoreNumber '001'
		Ping_All_Nodes -NodeType $type -StoreNumber '001'
		$marker = [regex]::Escape("Ping_All_Nodes ($type) Function Completed")
		Check ($type + ': both invocations visible in GUI log') ([regex]::Matches($script:LogBox.Text, $marker).Count -eq 2)
		$summary = switch ($type) { 'Lane' { 'Lanes' } 'Scale' { 'Scales' } 'Backoffice' { 'Backoffices' } }
		Check ($type + ': both invocations report successful ping') ([regex]::Matches($script:LogBox.Text, [regex]::Escape("Ping Summary for $summary (Store Number: 001) - Success: 1, Failed: 0.")).Count -eq 2)
	}
	$logFile = Join-Path $script:ScriptsLog ('TBS_Maintenance_' + (Get-Date -Format 'yyyy-MM-dd') + '.log')
	$fileText = [System.IO.File]::ReadAllText($logFile)
	Check 'all six ping runs recorded in file log' ([regex]::Matches($fileText, 'Ping_All_Nodes \((?:Lane|Scale|Backoffice)\) Function Completed').Count -eq 6)
}
finally
{
	[System.Threading.SynchronizationContext]::SetSynchronizationContext($null)
	$script:LogBox.Dispose()
	Remove-Item -LiteralPath $script:ScriptsLog -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ("Result: {0} passed, {1} failed" -f $pass, $fail) -ForegroundColor $(if ($fail) { 'Red' } else { 'Green' })
if ($fail -gt 0) { exit 1 }
exit 0
