# ===================================================================================================
# FUNCTION: Invoke_Tax_Legacy_Lane
# Apply mapped TAX/RECTAX fields in System.ini with a durable snapshot, backup and conflict detection.
# Use a byte-preserving single-byte encoding so unrelated ANSI/UTF-8 bytes stay intact.
# ===================================================================================================

function Invoke_Tax_Legacy_Lane
{
	param ($Plan, $Target, [string]$Phase, [string]$JobPath, [string]$Root)
	$ErrorActionPreference = 'Stop'
	$changes = @($Plan.Changes)
	if (-not $changes.Count) { throw 'Legacy deployment has no changes.' }
	# Local legacy sources have no TER lane mapping. Validate the saved local path.
	if ($Target.PSObject.Properties['LocalIni'] -and $Target.LocalIni)
	{
		if (-not $Target.IsSource -or $Target.Lane -ne '901' -or (Join-Path $Target.OfficePath 'System.ini') -ine $Target.IniPath) { throw 'Invalid legacy local source path.' }
	}
	else
	{
		# Recheck the TER route at execution, including follow-up. Never guess a machine.
		if ($Target.PSObject.Properties['LegacyRouteSource'] -and $Target.LegacyRouteSource -eq 'Tab')
		{
			# Reuse the store connection saved at schedule time (the worker runs standalone,
			# with no FunctionResults), and cache the TER_TAB lookup per store so several
			# legacy lanes of one store query TER_TAB only once.
			$tabCs = $null
			if ($Target.PSObject.Properties['StoreConn']) { $tabCs = [string]$Target.StoreConn }
			if (-not $tabCs -and $script:FunctionResults -and $script:FunctionResults.ContainsKey('ConnectionString')) { $tabCs = [string]$script:FunctionResults['ConnectionString'] }
			if (-not $tabCs) { throw 'Legacy lane TER_TAB recheck unavailable: no store connection saved for this deployment.' }
			if (-not $script:LegacyTabRoutes) { $script:LegacyTabRoutes = @{ } }
			$routesAll = $null
			if ($script:LegacyTabRoutes.ContainsKey($Target.Store)) { $routesAll = $script:LegacyTabRoutes[$Target.Store] }
			else
			{
				$tabConn = New-Object System.Data.SqlClient.SqlConnection $tabCs
				try
				{
					$tabConn.Open()
					$routesAll = @(Get_Tax_Legacy_Lanes_FromTab -Connection $tabConn -StoreNumber $Target.Store)
				}
				finally { $tabConn.Dispose() }
				$script:LegacyTabRoutes[$Target.Store] = $routesAll
			}
			$routes = @($routesAll | Where-Object { $_.Lane -eq $Target.Lane })
			if ($routes.Count -ne 1 -or $routes[0].IniPath -ine $Target.IniPath) { throw 'Legacy lane TER_TAB mapping changed; refusing deployment.' }
		}
		else
		{
			$ter = [System.IO.File]::ReadAllText($Target.TerPath, [System.Text.Encoding]::Default)
			$routes = @(Get_Tax_Legacy_Lanes -Text $ter -StoreNumber $Target.Store | Where-Object { $_.Lane -eq $Target.Lane })
			if ($routes.Count -ne 1 -or $routes[0].IniPath -ine $Target.IniPath) { throw 'Legacy lane TER mapping changed; refusing deployment.' }
		}
	}
	$path = $Target.IniPath
	$encoding = [System.Text.Encoding]::GetEncoding(28591)
	$bytes = [System.IO.File]::ReadAllBytes($path)
	$text = $encoding.GetString($bytes)
	# Capture all original values from this lane before any mutation.
	if ($Target.State -eq 'Pending')
	{
		$snapshot = @()
		$seen = @{}
		foreach ($change in $changes)
		{
			$mapped = Get_Tax_Legacy_Field -Id $change.Id -Field $change.Field
			$key = $mapped.Section + '/' + $mapped.Key
			if ($seen.ContainsKey($key)) { throw "Duplicate legacy field: $key" }
			$seen[$key] = $true
			$read = Edit_Tax_Legacy_Ini -Text $text -Section $mapped.Section -Key $mapped.Key
			# Prevent a stale local preview from overwriting a newer manual edit.
			if ($Target.IsSource -and [string]$read.Value -cne [string]$change.Expected)
			{
				$Target.State = 'Conflict'
				throw "Legacy source [$($mapped.Section)] $($mapped.Key) changed since preview."
			}
			$snapshot += [pscustomobject]@{ Id = [string]$change.Id; Field = [string]$change.Field; Section = $mapped.Section; Key = $mapped.Key; Before = $read.Value; After = [string]$change.Value; Later = [string]$change.Later }
		}
		$Target.Original = $snapshot
		$Target.State = 'Captured'
		Save_Tax_Deployment_State -Path $JobPath -State $Plan
	}
	# Validate every saved field before generating a replacement file. A conflict
	# in one setting prevents a partial update of the other settings on that lane.
	$editedText = $text
	foreach ($entry in $Target.Original)
	{
		$mapped = Get_Tax_Legacy_Field -Id $entry.Id -Field $entry.Field
		if ($mapped.Section -ne $entry.Section -or $mapped.Key -ne $entry.Key) { throw 'Saved legacy mapping is invalid.' }
		$read = Edit_Tax_Legacy_Ini -Text $text -Section $entry.Section -Key $entry.Key
		$before = $read.Value
		$desired = if ($Phase -eq 'Activate') { $entry.After } elseif ($Phase -eq 'Original') { $entry.Before } else { $entry.Later }
		$expected = if ($Target.State -eq 'Activated') { $entry.After } else { $entry.Before }
		$valid = [object]::Equals($before, $expected) -or [object]::Equals($before, $desired)
		if ($Target.State -eq 'Captured' -and $Phase -ne 'Activate') { $valid = $valid -or [object]::Equals($before, $entry.After) }
		if (-not $valid)
		{
			$Target.State = 'Conflict'
			throw "Legacy [$($entry.Section)] $($entry.Key) changed outside this deployment; refusing overwrite."
		}
		if (-not [object]::Equals($before, $desired))
		{
			$editedText = (Edit_Tax_Legacy_Ini -Text $editedText -Section $entry.Section -Key $entry.Key -Set -Value $desired).Text
		}
	}
	if ((Get_Tax_Deployment_Phase -Plan $Plan) -ne $Phase) { throw 'Effective phase changed; retry next pass.' }
	if ($editedText -cne $text)
	{
		$backupDir = Join-Path (Join-Path (Join-Path $Root 'Backups') $Plan.Id) ('Legacy_' + $Target.Lane)
		$null = New-Item -Path $backupDir -ItemType Directory -Force
		$backup = Join-Path $backupDir ('System_' + [guid]::NewGuid().ToString('N') + '.ini')
		[System.IO.File]::WriteAllBytes($backup, $bytes)
		$stage = $path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
		$swap = $stage + '.bak'
		$attributes = [System.IO.File]::GetAttributes($path)
		try
		{
			[System.IO.File]::WriteAllBytes($stage, $encoding.GetBytes($editedText))
			# Refuse concurrent unrelated file edits; retry with a fresh read.
			if ([Convert]::ToBase64String([System.IO.File]::ReadAllBytes($path)) -cne [Convert]::ToBase64String($bytes)) { throw 'System.ini changed during preparation; retry.' }
			if ((Get_Tax_Deployment_Phase -Plan $Plan) -ne $Phase) { throw 'Effective phase changed before INI write; retry.' }
			if ($attributes -band [System.IO.FileAttributes]::ReadOnly)
			{
				$writable = [int]$attributes -band (-bnot [int][System.IO.FileAttributes]::ReadOnly)
				if ($writable -eq 0) { $writable = [int][System.IO.FileAttributes]::Normal }
				[System.IO.File]::SetAttributes($path, [System.IO.FileAttributes]$writable)
			}
			[System.IO.File]::Replace($stage, $path, $swap)
		}
		finally
		{
			# Restore the original INI attributes; SMS archive handling is only for XF files.
			if ([System.IO.File]::Exists($path)) { [System.IO.File]::SetAttributes($path, $attributes) }
			if ([System.IO.File]::Exists($stage)) { [System.IO.File]::Delete($stage) }
			if ([System.IO.File]::Exists($swap)) { [System.IO.File]::Delete($swap) }
		}
	}
	# Verify every field from the actual destination file, including restored missing keys.
	$verifiedText = $encoding.GetString([System.IO.File]::ReadAllBytes($path))
	foreach ($entry in $Target.Original)
	{
		$desired = if ($Phase -eq 'Activate') { $entry.After } elseif ($Phase -eq 'Original') { $entry.Before } else { $entry.Later }
		$verified = Edit_Tax_Legacy_Ini -Text $verifiedText -Section $entry.Section -Key $entry.Key
		if (-not [object]::Equals($verified.Value, $desired)) { throw "Legacy [$($entry.Section)] $($entry.Key) read-back failed." }
	}
	$Target.State = if ($Phase -eq 'Activate' -and (Test_Tax_Deployment_Followup -Plan $Plan)) { 'Activated' } else { 'Done' }
	$Target.LastError = ''
	Save_Tax_Deployment_State -Path $JobPath -State $Plan
}
