# ===================================================================================================
#                                FUNCTION: Invoke_SQL_Login_Rename
# ---------------------------------------------------------------------------------------------------
# Description:
#   Makes the SQL Windows logins, database users and stored SQL server name of ONE machine match its
#   machine name (the rules are in Resources\Workers\Sql_Login_Rename.ps1). Two ways in, in order:
#     1. SQL directly: this server's own SQL, or the lane's SQL over TCP / Named Pipes.
#     2. Lanes only, when SQL does not answer or refuses this account (SQL File protocol): a one-time
#        SYSTEM task on the lane runs the same code locally and its result file is read back. It
#        does not restart SQL or any program.
#   A lane that is switched off, or that neither way reaches, is left unchanged and says why.
#   No logging here: the caller (Rename_SQL_Users_To_Machine_Name) runs it in runspaces.
#
# Parameters:
#   - MachineName       [string]: the machine whose SQL is handled (required)
#   - ConnectionStrings [string[]]: SQL connection strings to try, in order (database master)
#   - LaneNumber        [string]: lane number; empty for this server
#   - Preview           [bool]: only report what would change
#   - TimeoutSeconds    [int]: how long to wait for the lane's result file (default 90)
#
# Returns:
#   [pscustomobject] Lane, Machine, Status ('Done' | 'Offline' | 'NotReached' |
#                    'WrongMachine'), Route ('SQL' | 'Lane task' | ''), Changes, Notes, Errors (string arrays)
#
# Writes:
#   - TBS_SQL_Login_Rename_<lane>.ps1 / .result.txt in the lane's Storeman\Temp and a task of the same
#     name; all three are removed afterwards
# ===================================================================================================

function Invoke_SQL_Login_Rename
{
	param (
		[Parameter(Mandatory = $true)]
		[string]$MachineName,
		[string[]]$ConnectionStrings = @(),
		[string]$LaneNumber = '',
		[bool]$Preview = $true,
		[int]$TimeoutSeconds = 90
	)

	$ErrorActionPreference = 'Continue'
	$result = [pscustomobject]@{ Lane = $LaneNumber; Machine = $MachineName; Status = 'NotReached'; Route = ''; Changes = @(); Notes = @(); Errors = @() }
#TBS:EMBED Resources/Workers/Sql_Login_Rename.ps1

	$laneWindows = $null
	if ($LaneNumber)
	{
		$laneWindows = Get_Lane_Windows_Info -MachineName $MachineName
		if (-not $laneWindows.Reachable) { $result.Status = 'Offline'; return $result }
	}

	# ---- 1) SQL directly -------------------------------------------------------------------------
	$direct = & $RenameSqlWindowsLogins $ConnectionStrings $MachineName $Preview
	# Reached the wrong machine, or did the work: another route would not change the outcome
	if ($direct.Allowed -or ($direct.Machine -and $direct.Machine -ine $MachineName) -or -not $LaneNumber)
	{
		if ($direct.Allowed) { $result.Status = 'Done' }
		elseif ($direct.Machine -and $direct.Machine -ine $MachineName) { $result.Status = 'WrongMachine' }
		$result.Route = 'SQL'
		$result.Changes = @($direct.Changes)
		$result.Notes = @($direct.Notes)
		$result.Errors = @($direct.Errors)
		return $result
	}

	# ---- 2) On the lane itself, through a one-time task ------------------------------------------
	$fromServer = 'from the server: ' + (@($direct.Errors) -join '; ')
	if ($laneWindows.OldWindows -and $laneWindows.PowerShell -in @('None', '1.0'))
	{
		$result.Errors = @($fromServer, 'on the lane: its old Windows has no PowerShell 2.0, so nothing can run there')
		return $result
	}
	$temp = Get_Lane_Temp_Folder -MachineName $MachineName
	if (-not $temp) { $result.Errors = @($fromServer, 'on the lane: no writable Storeman\Temp share'); return $result }

	$taskName = "TBS_SQL_Login_Rename_$LaneNumber"
	$scriptShare = Join-Path $temp.Share "$taskName.ps1"
	$resultShare = Join-Path $temp.Share "$taskName.result.txt"
	$workerScript = @'
param([switch]$Apply)
#TBS:EMBED Resources/Workers/Sql_Login_Rename.ps1
#TBS:EMBED Resources/Workers/Sql_Login_Rename_Lane_Worker.ps1
'@
	$created = $false
	try
	{
		if (Test-Path -LiteralPath $resultShare) { Remove-Item -LiteralPath $resultShare -Force -ErrorAction Stop }
		Set-Content -LiteralPath $scriptShare -Value $workerScript -Encoding ASCII -Force -ErrorAction Stop

		# 00:00 today is always past, so the task never starts by itself: /Run starts it once
		$taskRun = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File \`"$($temp.Local)\$taskName.ps1\`""
		if (-not $Preview) { $taskRun += ' -Apply' }
		$task = New_Lane_System_Task -MachineName $MachineName -TaskName $taskName -TaskRun $taskRun -Schedule @('/SC', 'ONCE', '/ST', '00:00') -OldWindows $laneWindows.OldWindows
		if (-not $task.Ok) { throw "could not create the task: $($task.Message)" }
		$created = $true
		$runOutput = & schtasks.exe /Run /S $MachineName /TN $taskName 2>&1
		if ($LASTEXITCODE -ne 0) { throw ('could not start the task: ' + (@($runOutput | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) -join ' ')) }

		$answer = @()
		$until = (Get-Date).AddSeconds($TimeoutSeconds)
		while ((Get-Date) -lt $until)
		{
			Start-Sleep -Milliseconds 500
			try { $answer = @(Get-Content -LiteralPath $resultShare -ErrorAction Stop) }
			catch { $answer = @() }
			if ($answer.Count -gt 0 -and $answer[$answer.Count - 1] -eq 'END') { break }
		}
		if ($answer.Count -eq 0 -or $answer[$answer.Count - 1] -ne 'END')
		{
			$unsure = if ($Preview) { '' } else { ' - run the tool again to see whether it finished' }
			throw "the lane gave no answer within $TimeoutSeconds seconds$unsure"
		}

		$result.Route = 'Lane task'
		$result.Changes = @($answer | Where-Object { $_ -like 'C|*' } | ForEach-Object { $_.Substring(2) })
		$result.Notes = @($answer | Where-Object { $_ -like 'N|*' } | ForEach-Object { $_.Substring(2) })
		$result.Errors = @($answer | Where-Object { $_ -like 'E|*' } | ForEach-Object { 'on the lane: ' + $_.Substring(2) })
		$result.Status = 'Done'
		if ($result.Errors.Count -gt 0 -and $result.Changes.Count -eq 0 -and $result.Notes.Count -eq 0)
		{
			# The lane's SYSTEM account got no further than this server did
			$result.Status = 'NotReached'
			$result.Errors = @($fromServer) + $result.Errors
		}
	}
	catch { $result.Errors = @($fromServer, ('on the lane: ' + $_.Exception.Message)) }
	finally
	{
		if ($created) { $null = & schtasks.exe /Delete /S $MachineName /TN $taskName /F 2>&1 }
		foreach ($f in @($scriptShare, $resultShare))
		{
			try { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force -ErrorAction Stop } }
			catch { }
		}
	}
	return $result
}
