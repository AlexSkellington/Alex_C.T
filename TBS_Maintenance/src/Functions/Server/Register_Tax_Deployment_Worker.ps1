# ===================================================================================================
# FUNCTION: Register_Tax_Deployment_Worker
# Install the current worker for saved schedules. Caller holds queue.lock.
# Use the same account policy for new and retried deployments.
# ===================================================================================================

function Register_Tax_Deployment_Worker
{
	param ([string]$Root, [object[]]$Targets)
	$ErrorActionPreference = 'Stop'
	$workerPath = Join-Path $Root 'Tax_Deployment_Worker.ps1'
	$workerText = 'param([string]$Root = $PSScriptRoot)' + [Environment]::NewLine
	foreach ($name in @('Get_Tax_Deployment_Data', 'ConvertTo_Tax_Det_Load', 'Save_Tax_Deployment_State', 'Test_Tax_Deployment_Followup', 'Get_Tax_Deployment_Phase', 'Get_Tax_Probe_Decision', 'Get_Tax_Probe_Pending_Targets', 'New_Tax_Store_Payload', 'Write_Sms_File', 'Publish_Tax_Sms_File', 'Get_Tax_Legacy_Lanes', 'Get_Tax_Legacy_Field', 'Edit_Tax_Legacy_Ini', 'Invoke_Tax_Legacy_Lane', 'Invoke_Tax_Deployment_Job'))
	{
		$workerText += "function $name {" + (Get-Command $name -CommandType Function).Definition + "}" + [Environment]::NewLine
	}
	$workerText += 'Invoke_Tax_Deployment_Job -Root $Root'
	# Validate the assembled worker, then atomically replace it on the same volume.
	$tokens = $null
	$errors = $null
	$null = [System.Management.Automation.Language.Parser]::ParseInput($workerText, [ref]$tokens, [ref]$errors)
	if ($errors.Count) { throw 'Scheduled worker source did not parse.' }
	$stage = $workerPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
	$swap = $stage + '.bak'
	try
	{
		[System.IO.File]::WriteAllText($stage, $workerText, [System.Text.Encoding]::ASCII)
		if ([System.IO.File]::Exists($workerPath)) { [System.IO.File]::Replace($stage, $workerPath, $swap) }
		else { [System.IO.File]::Move($stage, $workerPath) }
	}
	finally
	{
		foreach ($file in @($stage,$swap)) { if ([System.IO.File]::Exists($file)) { [System.IO.File]::Delete($file) } }
	}
	# A GUI-subsystem launcher creates PowerShell with window style 0 from the
	# outset. -WindowStyle Hidden alone can briefly flash an interactive console.
	# Keep the scheduled task visible in Task Scheduler for administration.
	$launcherPath = New_Tax_Hidden_Launcher -Root $Root
	$wscript = Join-Path $env:SystemRoot 'System32\wscript.exe'
	$powershell = Join-Path $PSHOME 'powershell.exe'
	if (-not [System.IO.File]::Exists($wscript) -or -not [System.IO.File]::Exists($powershell)) { throw 'The hidden Windows Script Host launcher or PowerShell is unavailable.' }
	$action = New-ScheduledTaskAction -Execute $wscript -Argument ('//B //Nologo "' + $launcherPath + '" "' + $powershell + '" "' + $workerPath + '"')
	$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 1)
	$boot = New-ScheduledTaskTrigger -AtStartup
	$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 10)
	$taskName = 'TBS Tax Deployment Manager'
	# Legacy UNC access uses the interactive administrator, matching the BAT's /IT behavior.
	if (@($Targets | Where-Object { $_.PSObject.Properties['IniPath'] -and $_.IniPath }).Count)
	{
		$user = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
		$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Highest
		$logon = New-ScheduledTaskTrigger -AtLogOn -User $user
		$null = Register-ScheduledTask -TaskName $taskName -Action $action -Trigger @($trigger, $logon) -Settings $settings -Principal $principal -Force
	}
	else
	{
		# The SQL worker runs as the Tecnica service account (Windows auth -> SQL
		# login). SYSTEM is not used: store SQL servers have no login for it. If
		# those credentials cannot run a task on this machine, fall back to the
		# logged-on account (interactive Windows auth), same policy as legacy UNC.
		$primaryUser = 'Tecnica'
		$primaryPassword = 'TB$upp0rT'
		$validateName = 'TBS Tax Worker Credential Check'
		$credentialOk = $false
		try
		{
			$validateAction = New-ScheduledTaskAction -Execute (Join-Path $env:SystemRoot 'System32\cmd.exe') -Argument '/c exit 0'
			$validateTrigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1)
			$null = Register-ScheduledTask -TaskName $validateName -Action $validateAction -Trigger $validateTrigger -Settings $settings -User $primaryUser -Password $primaryPassword -RunLevel Highest -Force
			$startCheck = Get-Date
			$null = Start-ScheduledTask -TaskName $validateName
			$deadline = (Get-Date).AddSeconds(15)
			do
			{
				Start-Sleep -Milliseconds 500
				$info = Get-ScheduledTaskInfo -TaskName $validateName
			} while (($info.LastRunTime -eq [datetime]::MinValue -or $info.LastTaskResult -eq 267009) -and (Get-Date) -lt $deadline)
			$credentialOk = ($info.LastTaskResult -eq 0 -and $info.LastRunTime -ge $startCheck.AddSeconds(-5))
		}
		catch { $credentialOk = $false }
		try { Unregister-ScheduledTask -TaskName $validateName -Confirm:$false -ErrorAction SilentlyContinue } catch { }
		if ($credentialOk)
		{
			$null = Register-ScheduledTask -TaskName $taskName -Action $action -Trigger @($trigger, $boot) -Settings $settings -User $primaryUser -Password $primaryPassword -RunLevel Highest -Force
		}
		else
		{
			$user = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
			$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Highest
			$logon = New-ScheduledTaskTrigger -AtLogOn -User $user
			$null = Register-ScheduledTask -TaskName $taskName -Action $action -Trigger @($trigger, $logon) -Settings $settings -Principal $principal -Force
		}
	}
}
