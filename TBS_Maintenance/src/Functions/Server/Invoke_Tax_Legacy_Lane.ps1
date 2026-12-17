# ===================================================================================================
# FUNCTION: Invoke_Tax_Legacy_Lane
# Apply TAX1 Rate in System.ini with a durable snapshot, backup and conflict detection.
# Use a byte-preserving single-byte encoding so unrelated ANSI/UTF-8 bytes stay intact.
# ===================================================================================================

function Invoke_Tax_Legacy_Lane
{
	param ($Plan, $Target, [string]$Phase, [string]$JobPath, [string]$Root)
	$ErrorActionPreference = 'Stop'
	$change = @($Plan.Changes)
	if ($change.Count -ne 1 -or [string]$change[0].Id -ne '1' -or $change[0].Field -ne 'F3062') { throw 'Legacy method supports only Tax 1 Rate.' }
	# Recheck the TER route at execution, including follow-up. Never guess a machine.
	$ter = [System.IO.File]::ReadAllText($Target.TerPath, [System.Text.Encoding]::Default)
	$routes = @(Get_Tax_Legacy_Lanes -Text $ter -StoreNumber $Target.Store | Where-Object { $_.Lane -eq $Target.Lane })
	if ($routes.Count -ne 1 -or $routes[0].IniPath -ine $Target.IniPath) { throw 'Legacy lane TER mapping changed; refusing deployment.' }
	$path = $Target.IniPath
	$encoding = [System.Text.Encoding]::GetEncoding(28591)
	$bytes = [System.IO.File]::ReadAllBytes($path)
	$text = $encoding.GetString($bytes)
	$read = Edit_Tax_Legacy_Ini -Text $text
	$before = $read.Rate
	if ($Target.State -eq 'Pending')
	{
		# Capture each lane's actual prior value, not the server SQL value.
		$Target.Original = @([pscustomobject]@{ Before = $before; After = [string]$change[0].Value; Later = [string]$change[0].Later })
		$Target.State = 'Captured'
		Save_Tax_Deployment_State -Path $JobPath -State $Plan
	}
	$entry = $Target.Original[0]
	$desired = if ($Phase -eq 'Activate') { $entry.After } elseif ($Phase -eq 'Original') { $entry.Before } else { $entry.Later }
	$expected = if ($Target.State -eq 'Activated') { $entry.After } else { $entry.Before }
	$valid = [object]::Equals($before, $expected) -or [object]::Equals($before, $desired)
	if ($Target.State -eq 'Captured' -and $Phase -ne 'Activate') { $valid = $valid -or [object]::Equals($before, $entry.After) }
	if (-not $valid)
	{
		$Target.State = 'Conflict'
		throw 'Legacy TAX1 Rate changed outside this deployment; refusing overwrite.'
	}
	if ((Get_Tax_Deployment_Phase -Plan $Plan) -ne $Phase) { throw 'Effective phase changed; retry next pass.' }
	if (-not [object]::Equals($before, $desired))
	{
		$edited = Edit_Tax_Legacy_Ini -Text $text -Set -Rate $desired
		$backupDir = Join-Path (Join-Path (Join-Path $Root 'Backups') $Plan.Id) ('Legacy_' + $Target.Lane)
		$null = New-Item -Path $backupDir -ItemType Directory -Force
		$backup = Join-Path $backupDir ('System_' + [guid]::NewGuid().ToString('N') + '.ini')
		[System.IO.File]::WriteAllBytes($backup, $bytes)
		$stage = $path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
		$swap = $stage + '.bak'
		$attributes = [System.IO.File]::GetAttributes($path)
		try
		{
			[System.IO.File]::WriteAllBytes($stage, $encoding.GetBytes($edited.Text))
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
	$verified = Edit_Tax_Legacy_Ini -Text ($encoding.GetString([System.IO.File]::ReadAllBytes($path)))
	if (-not [object]::Equals($verified.Rate, $desired)) { throw 'Legacy TAX1 Rate read-back failed.' }
	$Target.State = if ($Phase -eq 'Activate' -and $Plan.EndUtc) { 'Activated' } else { 'Done' }
	$Target.LastError = ''
	Save_Tax_Deployment_State -Path $JobPath -State $Plan
}
