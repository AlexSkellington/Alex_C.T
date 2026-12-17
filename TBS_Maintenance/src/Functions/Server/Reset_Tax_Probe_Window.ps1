# ===================================================================================================
# FUNCTION: Reset_Tax_Probe_Window
# Explicit manual retry opens a fresh window only for unresolved due work.
# Conflict states and restoration snapshots are never changed.
# ===================================================================================================

function Reset_Tax_Probe_Window
{
	param ($Plan)
	if ($Plan.Status -notin @('Pending','Attention')) { throw 'Deployment no longer has pending work.' }
	$phase = Get_Tax_Deployment_Phase -Plan $Plan
	if ($phase -eq 'Wait') { return $false }
	if (-not @(Get_Tax_Probe_Pending_Targets -Plan $Plan -Phase $phase).Count) { return $false }
	if ($Plan.PSObject.Properties['ProbeEnabled'])
	{
		$Plan | Add-Member -NotePropertyName ProbePhase -NotePropertyValue '' -Force
		$Plan | Add-Member -NotePropertyName ProbeFirstUtc -NotePropertyValue $null -Force
		$Plan | Add-Member -NotePropertyName ProbeNextUtc -NotePropertyValue $null -Force
		$Plan | Add-Member -NotePropertyName ProbeDeadlineUtc -NotePropertyValue $null -Force
		$Plan | Add-Member -NotePropertyName ProbeExhausted -NotePropertyValue $false -Force
		$Plan | Add-Member -NotePropertyName ProbeAttempts -NotePropertyValue 0 -Force
	}
	$Plan.Status = 'Pending'
	return $true
}
