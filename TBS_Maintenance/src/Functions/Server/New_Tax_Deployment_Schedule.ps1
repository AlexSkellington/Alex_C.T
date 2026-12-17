# ===================================================================================================
# FUNCTION: New_Tax_Deployment_Schedule
# Canonical schedule for the four GUI modes. Ignore disabled date controls.
# ===================================================================================================

function New_Tax_Deployment_Schedule
{
	param (
		[ValidateRange(0,3)][int]$Mode,
		[datetime]$Start,
		[datetime]$End,
		[ValidateRange(0,1)][int]$FollowupMode,
		[datetime]$NowUtc = [datetime]::UtcNow
	)
	$startUtc = if ($Mode -in @(1,3)) { $Start.ToUniversalTime() } else { $NowUtc }
	if ($Mode -in @(1,3) -and $startUtc -le $NowUtc) { throw 'Select a future activation time.' }
	$endUtc = $null
	$restoreMode = 'None'
	if ($Mode -in @(2,3))
	{
		$endUtc = $End.ToUniversalTime()
		if ($endUtc -le $startUtc) { throw 'Follow-up must be later than activation.' }
		$restoreMode = if ($FollowupMode -eq 0) { 'Original' } else { 'Custom' }
	}
	[pscustomobject]@{ StartUtc=$startUtc; EndUtc=$endUtc; RestoreMode=$restoreMode }
}
