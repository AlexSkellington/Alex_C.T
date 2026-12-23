# ==============================================================================
#  Lane_Task_Test.ps1
# ------------------------------------------------------------------------------
#  Scheduling on old and new Windows: the errors a Server 2012 store reported
#  (v2.8.3) and the code that replaced them. Functions are taken verbatim from
#  the built script.
#    A) no ScheduledTasks cmdlets; one place creates tasks on lanes
#    B) New_Lane_System_Task against a pretend schtasks.exe that answers like a
#       lane older than Vista ("Unable to establish existence of the account
#       specified" without /V1), like a current lane and like a dead one
#    C) a task that never ran is not reported as "ran (result 1)"
#    D) the 4:15 worker runs on PowerShell 2.0 and leaves its result file
#       (needs the PowerShell 2.0 engine; SKIP without it)
#    E) the tax deployment task registers for real, repeats without an end and
#       starts (needs admin and -AllowChanges)
#
#  -AllowChanges: D and E create a scheduled task, a firewall rule and a dummy
#  registry key, and remove them again. Meant for CI runners, not for a PC in use.
#
#  Usage: powershell -NoProfile -ExecutionPolicy Bypass -File .\TBS_Maintenance\tests\Lane_Task_Test.ps1 [-AllowChanges]
#  Exit codes: 0 = passed (skips allowed), 1 = failed, 2 = setup error
# ==============================================================================
param ([string]$ScriptPath = '', [switch]$AllowChanges)

$ErrorActionPreference = 'Stop'
if (-not $ScriptPath) { $ScriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\TBS_Maintenance_Script.ps1' }
if (-not (Test-Path -LiteralPath $ScriptPath)) { Write-Host "Built script not found: $ScriptPath (run Build.ps1)" -ForegroundColor Red; exit 2 }

$pass = 0; $fail = 0; $skip = 0
function Check([string]$Name, $Cond, [string]$Note = '')
{
	if ([bool]$Cond) { $script:pass++; Write-Host "  PASS  $Name" -ForegroundColor Green }
	else { $script:fail++; Write-Host ("  FAIL  $Name" + $(if ($Note) { "  -- $Note" })) -ForegroundColor Red }
}
function Skip([string]$Name, [string]$Note) { $script:skip++; Write-Host "  SKIP  $Name  -- $Note" -ForegroundColor DarkGray }

$tokens = $null; $parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Resolve-Path -LiteralPath $ScriptPath).Path, [ref]$tokens, [ref]$parseErrors)
$functions = @{ }
foreach ($f in $ast.EndBlock.Statements) { if ($f -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $functions[$f.Name] = $f } }
foreach ($n in @('Get_Lane_Windows_Info', 'Get_Lane_Temp_Folder', 'New_Lane_System_Task', 'Ensure_SQL_Enable_Scheduled_Task_For_File_Lane', 'Invoke_SQL_Login_Rename', 'Get_Windows_Task'))
{
	if (-not $functions.ContainsKey($n)) { Write-Host "$n not found in the built script" -ForegroundColor Red; exit 2 }
	. ([scriptblock]::Create($functions[$n].Extent.Text))
}

# --------------------------------------------------------------------------
Write-Host 'A) What the script uses'
# --------------------------------------------------------------------------
$commandNames = @($ast.FindAll({ param ($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
$moduleCmds = @($commandNames | Where-Object { $_ -match '^(New|Get|Set|Start|Stop|Enable|Disable|Export|Register|Unregister)-ScheduledTask|^New-JobTrigger|^Register-ScheduledJob' } | Select-Object -Unique)
Check 'A: no ScheduledTasks cmdlets (Server 2012 has other parameter rules)' ($moduleCmds.Count -eq 0) ($moduleCmds -join ', ')
$code = ($ast.EndBlock.Extent.Text -split "`n" | Where-Object { $_.Trim() -notmatch '^#' })
$remoteCreates = @($code | Where-Object { $_ -match "(?i)'/create'\s*,\s*'/s'" })
Check 'A: only New_Lane_System_Task creates tasks on lanes' ($remoteCreates.Count -eq 1) ("$($remoteCreates.Count) places")

# The scripts written to lanes: PowerShell 2.0 has none of these
$laneScripts = @{ }
foreach ($n in @('Ensure_SQL_Enable_Scheduled_Task_For_File_Lane', 'Invoke_SQL_Login_Rename'))
{
	$here = @($functions[$n].FindAll({ param ($x) $x -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $x.StringConstantType -eq 'SingleQuotedHereString' }, $true) | Sort-Object { $_.Value.Length } -Descending)
	$laneScripts[$n] = $here[0].Value
	$text = (@($here[0].Value -split "`n" | Where-Object { $_.Trim() -notmatch '^#' } | ForEach-Object { $_ -replace '\s#\s.*$' -replace '\t#\s.*$' }) -join "`n")
	$bad = @([regex]::Matches($text, '\$PSCommandPath|\$PSScriptRoot|IsNullOrWhiteSpace|\s-(not)?in\s|::new\(|\[ordered\]|Get-CimInstance|ConvertTo-Json|\.Where\(|\$PSItem') | ForEach-Object { $_.Value } | Select-Object -Unique)
	Check "A: lane script of $n has nothing newer than PowerShell 2.0" ($bad.Count -eq 0) ($bad -join ', ')
}

# --------------------------------------------------------------------------
Write-Host 'B) Creating a task on a lane'
# --------------------------------------------------------------------------
$script:calls = @()
$script:laneKind = ''
# A function wins over the program of the same name
function schtasks.exe
{
	$line = $args -join ' '
	$script:calls += $line
	$global:LASTEXITCODE = 0
	if ($args[0] -eq '/Query')
	{
		$global:LASTEXITCODE = $script:queryExit
		if ($script:queryExit -eq 0) { $script:queryLine }
		return
	}
	if ($args[0] -ne '/Create') { return 'SUCCESS' }
	if ($script:laneKind -eq 'dead' -or ($script:laneKind -eq 'old' -and $args -notcontains '/V1'))
	{
		$global:LASTEXITCODE = 1
		$text = if ($script:laneKind -eq 'dead') { 'ERROR: The RPC server is unavailable.' } else { 'ERROR: Unable to establish existence of the account specified.' }
		Write-Error $text -ErrorAction Continue
		return
	}
	'SUCCESS: The scheduled task has successfully been created.'
}
$daily = @{ MachineName = 'POS002'; TaskName = 'T'; TaskRun = 'powershell.exe'; Schedule = @('/SC', 'DAILY', '/ST', '04:15') }

$script:laneKind = 'old'; $script:calls = @()
$r = New_Lane_System_Task @daily -OldWindows $true
Check 'B: old lane, known: created' ($r.Ok -and $r.OldFormat) $r.Message
Check 'B: old lane, known: first try already uses /V1, without /RL' ($script:calls.Count -eq 1 -and $script:calls[0] -match '/V1' -and $script:calls[0] -notmatch '/RL') ($script:calls -join ' | ')
$script:calls = @()
$r = New_Lane_System_Task @daily
Check 'B: old lane, not recognised: still created (the reported error is handled)' ($r.Ok -and $r.OldFormat) $r.Message

$script:laneKind = 'new'; $script:calls = @()
$r = New_Lane_System_Task @daily
Check 'B: current lane: normal task, one call' ($r.Ok -and -not $r.OldFormat -and $script:calls.Count -eq 1 -and $script:calls[0] -match '/RU SYSTEM /RL HIGHEST') ($script:calls -join ' | ')

$script:laneKind = 'dead'
$r = New_Lane_System_Task @daily
Check 'B: failure: plain text of the first error' (-not $r.Ok -and $r.Message -eq 'ERROR: The RPC server is unavailable.') $r.Message

# --------------------------------------------------------------------------
Write-Host 'C) Reading the state of an existing task'
# --------------------------------------------------------------------------
$laneRoot = Join-Path $env:TEMP ('tbs-lane-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$null = New-Item -ItemType Directory -Path $laneRoot
try
{
	function Get_Lane_Temp_Folder { param ($MachineName) [pscustomobject]@{ Share = $laneRoot; Local = 'C:\Storeman\Temp'; Note = '' } }
	function Get_Lane_Windows_Info { param ($MachineName) [pscustomobject]@{ Reachable = $true; NtMajor = 5; OldWindows = $true; PowerShell = $script:lanePs } }
	$script:lanePs = '2.0'
	$script:laneKind = 'old'
	$row = '"POS002","\Enable_SQL_Protocols_Lane_002","12/24/2026 4:15:00 AM","Ready","Interactive/Background","{0}","{1}","X","powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\Storeman\Temp\Enable_SQL_Protocols_Lane_002.ps1 -TcpPort 1433","N/A"'
	$script:queryExit = 1; $script:queryLine = ''
	$r = Ensure_SQL_Enable_Scheduled_Task_For_File_Lane -LaneNumber '002' -MachineName 'POS002'
	Check 'C: old lane: 4:15 task scheduled' ($r.Status -eq 'Scheduled') $r.Message
	$laneScript = Join-Path $laneRoot 'Enable_SQL_Protocols_Lane_002.ps1'
	Check 'C: worker written to the lane' (Test-Path -LiteralPath $laneScript) ''

	$script:queryExit = 0
	foreach ($case in @(@('N/A', '1'), @('Never', '0'), @('11/30/1999 12:00:00 AM', '267011')))
	{
		$script:queryLine = $row -f $case[0], $case[1]
		$r = Ensure_SQL_Enable_Scheduled_Task_For_File_Lane -LaneNumber '002' -MachineName 'POS002'
		Check "C: last run '$($case[0])', result $($case[1]): waiting, not reported as run" ($r.Status -eq 'AlreadyScheduled' -and -not $r.LastRun) "$($r.Status) / $($r.LastRun)"
	}
	(Get-Item -LiteralPath $laneScript).LastWriteTime = (Get-Date).AddDays(-3)
	$script:queryLine = $row -f 'N/A', '1'
	$r = Ensure_SQL_Enable_Scheduled_Task_For_File_Lane -LaneNumber '002' -MachineName 'POS002'
	Check 'C: a task that missed its runs is made again and says so' ($r.Status -eq 'Scheduled' -and $r.LastRun -like '*has not run*') "$($r.Status) / $($r.LastRun)"
	$script:queryLine = $row -f '12/23/2026 4:15:00 AM', '1'
	$r = Ensure_SQL_Enable_Scheduled_Task_For_File_Lane -LaneNumber '002' -MachineName 'POS002'
	Check 'C: a run that failed is still reported' ($r.Status -eq 'Scheduled' -and $r.LastRun -like '*ran (result 1)*') "$($r.Status) / $($r.LastRun)"
	$script:lanePs = 'None'
	$r = Ensure_SQL_Enable_Scheduled_Task_For_File_Lane -LaneNumber '002' -MachineName 'POS002'
	Check 'C: old lane without PowerShell: says what to do instead' ($r.Status -eq 'Failed' -and $r.Message -like '*Enable SQL Protocols*') $r.Message
}
finally { Remove-Item -LiteralPath $laneRoot -Recurse -Force -ErrorAction SilentlyContinue }
Remove-Item function:\schtasks.exe

# --------------------------------------------------------------------------
Write-Host 'D) The 4:15 worker on PowerShell 2.0'
# --------------------------------------------------------------------------
$psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$ErrorActionPreference = 'Continue'
$ps2 = [string](& $psExe -Version 2 -NoProfile -Command '$PSVersionTable.PSVersion.Major' 2>$null | Select-Object -Last 1)
$ErrorActionPreference = 'Stop'
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $AllowChanges -or -not $isAdmin) { Skip 'D: worker run' 'needs -AllowChanges and an elevated session' }
else
{
	$versions = @('5.1')
	if ($ps2.Trim() -eq '2') { $versions = @('2', '5.1') } else { Skip 'D: worker on PowerShell 2.0' 'the 2.0 engine is not installed here' }
	# A dummy SQL instance in the registry (no such service exists)
	$sqlKey = 'SOFTWARE\Microsoft\Microsoft SQL Server'
	$hklm = [Microsoft.Win32.Registry]::LocalMachine
	foreach ($v in $versions)
	{
		$dir = Join-Path $env:TEMP ('tbs-worker-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
		$null = New-Item -ItemType Directory -Path $dir
		$file = Join-Path $dir 'Enable_SQL_Protocols_Lane_902.ps1'
		$port = '14399'
		try
		{
			$k = $hklm.CreateSubKey("$sqlKey\Instance Names\SQL"); $k.SetValue('TBSSELFTEST', 'MSSQL10.TBSSELFTEST'); $k.Close()
			foreach ($sub in @('MSSQLServer', 'MSSQLServer\SuperSocketNetLib\Tcp', 'MSSQLServer\SuperSocketNetLib\Tcp\IPAll', 'MSSQLServer\SuperSocketNetLib\Np', 'MSSQLServer\SuperSocketNetLib\Sm')) { $hklm.CreateSubKey("$sqlKey\MSSQL10.TBSSELFTEST\$sub").Close() }
			[System.IO.File]::WriteAllText($file, $laneScripts['Ensure_SQL_Enable_Scheduled_Task_For_File_Lane'], [System.Text.Encoding]::ASCII)
			$ErrorActionPreference = 'Continue'
			$null = & $psExe -Version $v -NoProfile -ExecutionPolicy Bypass -File $file -TcpPort $port 2>&1
			$ErrorActionPreference = 'Stop'
			$out = [System.IO.Path]::ChangeExtension($file, '.result.txt')
			$text = if (Test-Path -LiteralPath $out) { [System.IO.File]::ReadAllText($out) } else { '' }
			Check "D: PowerShell ${v}: result file written" ($text -match '(?m)^Time=\d{4}-') $text
			Check "D: PowerShell ${v}: settings changed" ($text -match '(?m)^Changed=True') $text
			$k = $hklm.OpenSubKey("$sqlKey\MSSQL10.TBSSELFTEST\MSSQLServer\SuperSocketNetLib\Tcp\IPAll")
			Check "D: PowerShell ${v}: TCP port set in the registry" ([string]$k.GetValue('TcpPort') -eq $port) ''
			$k.Close()
			Check "D: PowerShell ${v}: restart was tried, no script error" ($text -match '(?m)^Error=MSSQL\$TBSSELFTEST did not report RUNNING[^;]*$') $text
			Check "D: PowerShell ${v}: firewall rule added" ($text -match '(?m)^Firewall=Added') $text
			Check "D: PowerShell ${v}: worker removed itself" (-not (Test-Path -LiteralPath $file)) ''
		}
		finally
		{
			$ErrorActionPreference = 'Stop'
			$k = $hklm.OpenSubKey("$sqlKey\Instance Names\SQL", $true)
			if ($k) { $k.DeleteValue('TBSSELFTEST', $false); $k.Close() }
			$hklm.DeleteSubKeyTree("$sqlKey\MSSQL10.TBSSELFTEST", $false)
			$null = & netsh.exe advfirewall firewall delete rule "name=TBS_SQL_TCP_$port"
			Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
		}
	}
}

# --------------------------------------------------------------------------
Write-Host 'E) Tax deployment task'
# --------------------------------------------------------------------------
if (-not $AllowChanges -or -not $isAdmin) { Skip 'E: tax task registration' 'needs -AllowChanges and an elevated session' }
else
{
	foreach ($f in $functions.Values) { if ($f.Name -match 'Tax_|^Write_Sms_File$') { . ([scriptblock]::Create($f.Extent.Text)) } }
	$taxRoot = Join-Path $env:TEMP ("tbs tax & co " + [guid]::NewGuid().ToString('N').Substring(0, 6))	# a space and an & must survive
	$null = New-Item -ItemType Directory -Path (Join-Path $taxRoot 'Jobs') -Force
	$taxTask = 'TBS Tax Deployment Manager'
	try
	{
		Register_Tax_Deployment_Worker -Root $taxRoot -Targets @()
		$x = [xml](Get_Windows_Task -Name $taxTask).Xml
		Check 'E: registered' $true ''
		$rep = $x.Task.Triggers.TimeTrigger.Repetition
		Check 'E: repeats every minute, without an end' ($rep.Interval -eq 'PT1M' -and -not $rep.Duration) $rep.OuterXml
		Check 'E: also starts at logon, elevated, as this user' ($x.Task.Triggers.LogonTrigger -and $x.Task.Principals.Principal.RunLevel -eq 'HighestAvailable' -and $x.Task.Principals.Principal.LogonType -eq 'InteractiveToken') ''
		Register_Tax_Deployment_Worker -Root $taxRoot -Targets @()
		Check 'E: registering again replaces it' $true ''
		$null = (Get_Windows_Task -Name $taxTask).Run($null)
		$t = $null
		for ($i = 0; $i -lt 60; $i++)
		{
			Start-Sleep -Milliseconds 500
			$t = Get_Windows_Task -Name $taxTask
			if ([int]$t.State -eq 3 -and $t.LastRunTime -gt (Get-Date).AddMinutes(-5)) { break }
		}
		Check 'E: started, the hidden worker ended with 0' ([int]$t.LastTaskResult -eq 0 -and $t.LastRunTime -gt (Get-Date).AddMinutes(-5)) ("result $($t.LastTaskResult), last run $($t.LastRunTime)")
	}
	catch { Check 'E: tax task' $false $_.Exception.Message }
	finally
	{
		$ErrorActionPreference = 'Continue'
		$null = & schtasks.exe /Delete /TN $taxTask /F 2>&1
		Remove-Item -LiteralPath $taxRoot -Recurse -Force -ErrorAction SilentlyContinue
	}
}

Write-Host ''
Write-Host "Passed: $pass  Failed: $fail  Skipped: $skip" -ForegroundColor $(if ($fail) { 'Red' } else { 'Green' })
if ($fail) { exit 1 }
exit 0
