# ===================================================================================================
# FUNCTION: New_Tax_Store_Snapshot
# Capture an independent native Host payload baseline and typed edits at review time.
# No SQL or master file is changed. The full Host table is the template for this job.
# ===================================================================================================

function New_Tax_Store_Snapshot
{
	param ($Data, [object[]]$Changes, [string]$Template, [string]$RestoreMode)
	$fields = @('F3061','F3062','F3063','F3064','F3065','F3066','F3067','F3068','F3069','F3070')
	$null = ConvertTo_Tax_Det_Load -Rows $Data.Rows -Template $Template
	$index = @{}
	foreach ($row in $Data.Rows) { $index[[string]$row.F3060] = $row }
	$convert = {
		param ($Value, [type]$Type)
		if ($null -eq $Value -or ([string]$Value).Length -eq 0) { return $null }
		if ($Type -eq [bool])
		{
			if ([string]$Value -eq '1') { return $true }
			if ([string]$Value -eq '0') { return $false }
			throw 'Boolean fields accept 0, 1 or blank only.'
		}
		if ($Type -notin @([string], [decimal], [double], [single], [byte], [int16], [int32], [int64])) { throw 'Unsupported editable SQL column type.' }
		return [Convert]::ChangeType([string]$Value, $Type, [System.Globalization.CultureInfo]::InvariantCulture)
	}
	$entries = @()
	$seen = @{}
	foreach ($change in $Changes)
	{
		$id = [string]$change.Id
		$field = [string]$change.Field
		if ($field -notin $fields -or -not $index.ContainsKey($id)) { throw 'Invalid independent store tax field or ID.' }
		$key = "$id/$field"
		if ($seen.ContainsKey($key)) { throw "Duplicate independent tax edit: $key" }
		$seen[$key] = $true
		$before = $index[$id].$field
		$after = & $convert $change.Value $Data.Types[$field]
		$later = if ($RestoreMode -eq 'Custom') { & $convert $change.Later $Data.Types[$field] } else { $before }
		$entries += [pscustomobject]@{ Id=$id; Field=$field; Before=$before; After=$after; Later=$later }
	}
	if (-not $entries.Count) { throw 'No independent tax edits.' }
	[pscustomobject]@{ Rows=@($Data.Rows); Entries=$entries; Template=$Template }
}
