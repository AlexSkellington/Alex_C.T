# ===================================================================================================
# FUNCTION: New_Tax_Store_Payload
# Build a complete ADDRPL load for one independent store job, from its frozen baseline.
# Fresh timestamps are applied at the effective phase, never at schedule creation.
# ===================================================================================================

function New_Tax_Store_Payload
{
	param ($Snapshot, [ValidateSet('Activate','Original','Custom')][string]$Phase, [datetime]$Now = (Get-Date))
	$fields = @('F3060','F253','F3061','F3062','F3063','F3064','F3065','F3066','F3067','F3068','F3069','F3070')
	$rows = @()
	$index = @{}
	foreach ($original in $Snapshot.Rows)
	{
		# Copy the row so the activation cannot mutate the original restoration baseline.
		$values = [ordered]@{}
		foreach ($field in $fields) { $values[$field] = $original.$field }
		$row = [pscustomobject]$values
		$rows += $row
		$index[[string]$row.F3060] = $row
	}
	foreach ($entry in $Snapshot.Entries)
	{
		if ($entry.Field -notin $fields[2..11] -or -not $index.ContainsKey([string]$entry.Id)) { throw 'Invalid independent payload snapshot.' }
		$row = $index[[string]$entry.Id]
		$row.($entry.Field) = if ($Phase -eq 'Activate') { $entry.After } elseif ($Phase -eq 'Original') { $entry.Before } else { $entry.Later }
		$row.F253 = $Now
	}
	$content = ConvertTo_Tax_Det_Load -Rows $rows -Template $Snapshot.Template
	return ($content -replace '(?i)(@UPDATE_BATCH\s*\(\s*JOB\s*=\s*)ADD(?=\s*,)', '$1ADDRPL')
}
