# ===================================================================================================
# FUNCTION: Register_Tax_Deployment_Worker
# Install the current worker for saved schedules. Caller holds queue.lock.
# Use the same account policy for new and retried deployments.
# Targets is not used any more (every deployment runs as the logged-on user); callers still pass it.
# ===================================================================================================

function Register_Tax_Deployment_Worker
{
	param ([string]$Root, [object[]]$Targets)
	$ErrorActionPreference = 'Stop'
	$workerPath = Join-Path $Root 'Tax_Deployment_Worker.ps1'
	$workerText = 'param([string]$Root = $PSScriptRoot)' + [Environment]::NewLine
	foreach ($name in @('Get_Tax_Deployment_Data', 'ConvertTo_Tax_Det_Load', 'Save_Tax_Deployment_State', 'Test_Tax_Deployment_Followup', 'Get_Tax_Deployment_Phase', 'Get_Tax_Probe_Decision', 'Get_Tax_Probe_Pending_Targets', 'New_Tax_Store_Payload', 'Write_Sms_File', 'Publish_Tax_Sms_File', 'Get_Tax_Legacy_Lanes', 'Get_Tax_Legacy_Field', 'Edit_Tax_Legacy_Ini', 'Invoke_Tax_Legacy_Lane', 'New_Tax_Store_Price_Batch', 'Invoke_Tax_Deployment_Job'))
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
	# Tecnica/TB$upp0rT is a SQL login, not a Windows account: the worker authenticates to SQL with
	# Windows auth and falls back to that login, and legacy UNC access needs the interactive
	# administrator. So the task hosts as the logged-on user. SYSTEM is not used: store SQL servers
	# have no login for it and the Windows fallback would need one.
	$user = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
	# The task is registered from its XML (schema 1.2: Vista / Server 2008 and newer), not with the
	# ScheduledTasks cmdlets. A repetition without an end is "no Duration" in the XML on every Windows;
	# New-ScheduledTaskTrigger needs a duration on Server 2012 and rejects the endless one on 2016+.
	$xmlText = { param ([string]$Text) [System.Security.SecurityElement]::Escape($Text) }
	$arguments = '//B //Nologo "' + $launcherPath + '" "' + $powershell + '" "' + $workerPath + '"'
	$firstRun = (Get-Date).AddMinutes(1).ToString('yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
	$taskXml = @"
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <Triggers>
    <TimeTrigger>
      <Repetition>
        <Interval>PT1M</Interval>
        <StopAtDurationEnd>false</StopAtDurationEnd>
      </Repetition>
      <StartBoundary>$firstRun</StartBoundary>
      <Enabled>true</Enabled>
    </TimeTrigger>
    <LogonTrigger>
      <Enabled>true</Enabled>
      <UserId>$(& $xmlText $user)</UserId>
    </LogonTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>$(& $xmlText $user)</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>HighestAvailable</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <StartWhenAvailable>true</StartWhenAvailable>
    <ExecutionTimeLimit>PT10M</ExecutionTimeLimit>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>$(& $xmlText $wscript)</Command>
      <Arguments>$(& $xmlText $arguments)</Arguments>
    </Exec>
  </Actions>
</Task>
"@
	$service = New-Object -ComObject 'Schedule.Service'
	$service.Connect()
	# 6 = create or update, 3 = run with the logged-on user's token (no password)
	$null = $service.GetFolder('\').RegisterTask('TBS Tax Deployment Manager', $taskXml, 6, $null, $null, 3)
}
