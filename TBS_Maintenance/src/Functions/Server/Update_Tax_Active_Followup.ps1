# ===================================================================================================
# FUNCTION: Update_Tax_Active_Followup
# Modify only the unexecuted follow-up. Original and activation snapshots remain intact.
# ===================================================================================================

function Update_Tax_Active_Followup
{
	param ($Plan, [ValidateSet('None','Original','Custom')][string]$Mode, [datetime]$EndUtc, [hashtable]$Values, $Types)
	if ((Get_Tax_Deployment_Edit_Mode -Plan $Plan) -ne 'FollowUp') { throw 'Activation is incomplete or follow-up has already started.' }
	if ($Mode -ne 'None' -and ($EndUtc -le [datetime]::UtcNow -or $EndUtc -le ([datetime]$Plan.StartUtc).ToUniversalTime())) { throw 'Choose a future follow-up time.' }
	if ($Mode -eq 'Custom')
	{
		$convert = {
			param ($Entry, [bool]$Ini)
			$key = [string]$Entry.Id + '/' + [string]$Entry.Field
			if (-not $Values.ContainsKey($key)) { throw "Missing follow-up value: $key" }
			$value = [string]$Values[$key]
			if ($Entry.Field -in @('F3065','F3066') -and $value -notin @('','0','1')) { throw 'ByLine and VAT accept blank, 0 or 1.' }
			if ($Entry.Field -ne 'F3061' -and $value -and $value -notmatch '^[+-]?\d+(?:\.\d+)?$') { throw "Invalid numeric value: $key" }
			if ($Ini) { return $value }
			if ($value -eq '') { return $null }
			$type = $null
			foreach ($candidate in @($Entry.After,$Entry.Before,$Entry.Later)) { if ($null -ne $candidate) { $type = $candidate.GetType(); break } }
			if (-not $type -and $Types) { $type = $Types[[string]$Entry.Field] }
			if ($type -eq [bool]) { return ($value -eq '1') }
			if ($type -notin @([string],[decimal],[double],[single],[byte],[int16],[int32],[int64])) { throw "Unverified follow-up value type: $key" }
			return [Convert]::ChangeType($value, $type, [System.Globalization.CultureInfo]::InvariantCulture)
		}
		foreach ($target in $Plan.Targets)
		{
			foreach ($entry in $target.Original) { $entry.Later = & $convert $entry ([bool]$target.IniPath) }
		}
		if ($Plan.PSObject.Properties['IndependentSms'] -and $Plan.IndependentSms)
		{
			foreach ($entry in $Plan.IndependentSms.Entries) { $entry.Later = & $convert $entry $false }
			$null = New_Tax_Store_Payload -Snapshot $Plan.IndependentSms -Phase Custom
		}
		foreach ($change in $Plan.Changes)
		{
			$key = [string]$change.Id + '/' + [string]$change.Field
			if (-not $Values.ContainsKey($key)) { throw "Missing follow-up value: $key" }
			$change.Later = [string]$Values[$key]
		}
	}
	$Plan.RestoreMode = $Mode
	if ($Mode -eq 'None')
	{
		# Explicitly keep the already activated configuration permanently.
		$Plan.EndUtc = $null
		foreach ($target in $Plan.Targets) { $target.State = if ($target.State -eq 'ActivationQueued') { 'Queued' } else { 'Done' } }
		$Plan.Status = if (@($Plan.Targets | Where-Object { $_.State -eq 'Queued' }).Count) { 'QueuedUnverified' } else { 'Completed' }
	}
	else { $Plan.EndUtc = $EndUtc }
	return $Plan
}
