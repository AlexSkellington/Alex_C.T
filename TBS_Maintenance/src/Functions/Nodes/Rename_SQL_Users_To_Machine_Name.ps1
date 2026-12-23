# ===================================================================================================
#                            FUNCTION: Rename_SQL_Users_To_Machine_Name
# ---------------------------------------------------------------------------------------------------
# Description:
#   The MiniGhost login rename for this server and, from here, for the lanes: SQL Windows logins and
#   database users still named after an old machine (POS001\Administrator on POS005) get the name of
#   the machine they are on, and the stored SQL server name is corrected.
#     1. Checks every chosen machine (changes nothing) and lists what it found.
#     2. Shows the list and asks; only a Yes changes anything.
#     3. Applies it on the machines that need it and logs every change.
#   The work per machine is Invoke_SQL_Login_Rename, up to 6 machines at once in runspaces.
#
# Parameters:
#   - Target      [string]: 'Server' (this computer) or 'Lanes' (node picker) (required)
#   - StoreNumber [string]: store to process (needed for Lanes)
#
# Variables:
#   - $script:FunctionResults: ConnectionString, DBSERVER, LaneNumToMachineName (input)
#   - $script:LaneProtocols: tells which connection to try first
# ===================================================================================================

function Rename_SQL_Users_To_Machine_Name
{
	param (
		[Parameter(Mandatory = $true)]
		[ValidateSet('Server', 'Lanes')]
		[string]$Target,
		[string]$StoreNumber
	)

	$title = 'Match SQL Users to Machine Name'
	Write_Log "`r`n==================== Starting $title ($Target) ====================`r`n" "blue"
	$endBanner = { Write_Log "`r`n==================== $title Completed ====================" "blue" }
	$toMaster = {
		param ([string]$ConnectionString)
		if ([string]::IsNullOrWhiteSpace($ConnectionString)) { return $null }
		try
		{
			$csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder $ConnectionString
			$csb.PSBase.InitialCatalog = 'master'
			$csb.PSBase.ConnectTimeout = 5
			$csb.PSBase.ApplicationName = 'TBS_Maintenance_Script'
			return $csb.PSBase.ConnectionString
		}
		catch { return $null }
	}

	# ---- 1) Machines -------------------------------------------------------------------------------
	$work = @()
	if ($Target -eq 'Server')
	{
		$list = @(& $toMaster ([string]$script:FunctionResults['ConnectionString']))
		$dbServer = [string]$script:FunctionResults['DBSERVER']
		if ([string]::IsNullOrWhiteSpace($dbServer) -or $dbServer -eq 'N/A') { $dbServer = '.' }
		$list += "Server=$dbServer;Database=master;Integrated Security=True;TrustServerCertificate=True;Connect Timeout=5"
		$work += [pscustomobject]@{ Lane = ''; Machine = $env:COMPUTERNAME; Label = "Server ($env:COMPUTERNAME)"; ConnectionStrings = @($list | Where-Object { $_ }) }
	}
	else
	{
		$laneMap = $script:FunctionResults['LaneNumToMachineName']
		if (-not $laneMap -or $laneMap.Count -eq 0)
		{
			Write_Log "No lanes available. Please retrieve nodes first." "red"
			& $endBanner
			return
		}
		$selection = Show_Node_Selection_Form -StoreNumber $StoreNumber -NodeTypes 'Lane' -Title $title
		if (-not $selection -or -not $selection.Lanes -or @($selection.Lanes).Count -eq 0)
		{
			Write_Log "No lanes selected." "yellow"
			& $endBanner
			return
		}
		$lanes = @($selection.Lanes | ForEach-Object { if ($_ -is [pscustomobject] -and $_.LaneNumber) { $_.LaneNumber } else { $_ } } |
			ForEach-Object { $_.ToString().PadLeft(3, '0') } | Sort-Object -Unique)
		foreach ($lane in $lanes)
		{
			$machine = [string]$laneMap[$lane]
			if (-not $machine) { Write_Log "Lane ${lane}: no machine name found - skipped." "yellow"; continue }

			# The lane's own connection strings when they are known, else the default instance
			$laneInfo = $null
			try { $laneInfo = Get_All_Lanes_Database_Info -LaneNumber $lane }
			catch { }
			$tcp = "Server=$machine;Database=master;Integrated Security=True;TrustServerCertificate=True"
			$pipes = "Server=np:\\$machine\pipe\sql\query;Database=master;Integrated Security=True;TrustServerCertificate=True"
			if ($laneInfo -and $laneInfo.TcpConnStr) { $tcp = [string]$laneInfo.TcpConnStr }
			if ($laneInfo -and $laneInfo.NamedPipesConnStr) { $pipes = [string]$laneInfo.NamedPipesConnStr }
			$list = @($tcp, $pipes)
			if ($script:LaneProtocols -and $script:LaneProtocols[$lane] -eq 'Named Pipes') { $list = @($pipes, $tcp) }
			$work += [pscustomobject]@{ Lane = $lane; Machine = $machine; Label = "Lane $lane ($machine)"; ConnectionStrings = @($list | ForEach-Object { & $toMaster $_ } | Where-Object { $_ }) }
		}
	}
	if ($work.Count -eq 0) { & $endBanner; return }

	# ---- Runs Invoke_SQL_Login_Rename for the given machines; returns machine name -> result --------
	# The runspaces start empty: they get the function and the ones it calls as text
	$parts = @()
	foreach ($fn in @('Get_Lane_Windows_Info', 'Get_Lane_Temp_Folder', 'New_Lane_System_Task', 'Invoke_SQL_Login_Rename'))
	{
		$parts += "function $fn`r`n{" + (Get-Command -Name $fn -CommandType Function).ScriptBlock.ToString() + "`r`n}"
	}
	$workerText = "param (`$MachineName, `$ConnectionStrings, `$LaneNumber, `$Preview)`r`n" + ($parts -join "`r`n") +
	"`r`nInvoke_SQL_Login_Rename -MachineName `$MachineName -ConnectionStrings `$ConnectionStrings -LaneNumber `$LaneNumber -Preview `$Preview"

	$runAll = {
		param ([object[]]$Items, [bool]$Preview)
		$answers = @{ }
		$pool = [RunspaceFactory]::CreateRunspacePool(1, 6)
		$pool.Open()
		try
		{
			$jobs = @()
			foreach ($item in $Items)
			{
				$ps = [PowerShell]::Create()
				$ps.RunspacePool = $pool
				$null = $ps.AddScript($workerText).AddArgument($item.Machine).AddArgument([string[]]$item.ConnectionStrings).AddArgument($item.Lane).AddArgument($Preview)
				$jobs += [pscustomobject]@{ Item = $item; PS = $ps; Handle = $ps.BeginInvoke() }
			}
			foreach ($job in $jobs)
			{
				while (-not $job.Handle.IsCompleted) { Wait_UI -Milliseconds 150 }
				$answer = $null
				$failure = 'no answer'
				try { $answer = @($job.PS.EndInvoke($job.Handle))[-1] }
				catch { $failure = $_.Exception.Message }
				$job.PS.Dispose()
				if (-not $answer) { $answer = [pscustomobject]@{ Lane = $job.Item.Lane; Machine = $job.Item.Machine; Status = 'NotReached'; Route = ''; Changes = @(); Notes = @(); Errors = @($failure) } }
				$answers[$job.Item.Machine] = $answer
			}
		}
		finally
		{
			$pool.Close()
			$pool.Dispose()
		}
		$answers
	}
	$logProblems = {
		param ($Item, $Answer)
		if ($Answer.Status -eq 'Offline') { Write_Log "$($Item.Label): not reachable (switched off or off the network) - nothing changed. Run this again when it is on." "yellow"; return }
		foreach ($t in @($Answer.Notes)) { Write_Log "$($Item.Label): $t" "gray" }
		foreach ($t in @($Answer.Errors)) { Write_Log "$($Item.Label): $t" "red" }
		if ($Answer.Status -eq 'NotReached') { Write_Log "$($Item.Label): SQL could not be reached with enough rights - nothing changed. $(if ($Item.Lane) { 'Try again once the lane is on TCP (Enable SQL Protocols or the 4:15 task), or run MiniGhost on the lane.' } else { 'Run this as a SQL administrator.' })" "yellow" }
	}

	# ---- 2) Check only, then ask ---------------------------------------------------------------------
	Write_Log "Checking $($work.Count) machine(s) - nothing is changed yet..." "gray"
	$found = & $runAll $work $true
	$toChange = @()
	$planned = @()
	foreach ($item in $work)
	{
		$answer = $found[$item.Machine]
		& $logProblems $item $answer
		if (@($answer.Changes).Count -gt 0)
		{
			$toChange += $item
			$how = if ($answer.Route -eq 'Lane task') { ' [through a task on the lane]' } else { '' }
			$planned += "$($item.Label)$how"
			foreach ($t in @($answer.Changes))
			{
				$planned += "    $t"
				Write_Log "$($item.Label) needs: $t" "cyan"
			}
		}
		elseif ($answer.Status -eq 'Done' -and @($answer.Errors).Count -eq 0) { Write_Log "$($item.Label): SQL users already match the machine name." "green" }
	}
	if ($toChange.Count -eq 0)
	{
		Write_Log "Nothing to rename." "green"
		& $endBanner
		return
	}
	$shown = @($planned | Select-Object -First 25)
	if ($planned.Count -gt $shown.Count) { $shown += "... and $($planned.Count - $shown.Count) more line(s), all in the activity log" }
	$question = "Change this in SQL Server on $($toChange.Count) machine(s)?`r`n`r`n" + ($shown -join "`r`n") + "`r`n`r`nNothing is restarted. Programs keep running."
	if ([System.Windows.Forms.MessageBox]::Show($question, $title, [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question) -ne [System.Windows.Forms.DialogResult]::Yes)
	{
		Write_Log "Cancelled - nothing was changed." "yellow"
		& $endBanner
		return
	}

	# ---- 3) Apply --------------------------------------------------------------------------------------
	$applied = & $runAll $toChange $false
	foreach ($item in $toChange)
	{
		$answer = $applied[$item.Machine]
		foreach ($t in @($answer.Changes)) { Write_Log "$($item.Label): $t" "green" }
		& $logProblems $item $answer
	}
	& $endBanner
}
