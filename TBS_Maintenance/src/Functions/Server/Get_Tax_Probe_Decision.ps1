# ===================================================================================================
# FUNCTION: Get_Tax_Probe_Decision
# Per-job, per-phase retry cadence. A new phase always receives its own initial attempt.
# Older journals without a probe policy retain their previous minute-by-minute retry behavior.
# Caller persists the updated journal BEFORE any destination write.
# ===================================================================================================

function Get_Tax_Probe_Decision
{
	param ($Plan, [ValidateSet('Activate','Original','Custom')][string]$Phase, [datetime]$NowUtc = [datetime]::UtcNow)
	if (-not $Plan.PSObject.Properties['ProbeEnabled']) { return 'Run' }
	$interval = [int]$Plan.ProbeIntervalMinutes
	$duration = [int]$Plan.ProbeDurationMinutes
	if ($interval -lt 1 -or $interval -gt 1440 -or $duration -lt 15 -or $duration -gt 10080 -or ($Plan.ProbeEnabled -and $interval -gt $duration)) { throw 'Invalid saved probe policy.' }

	# Start the retry window at the first actual attempt of each effective phase.
	if ($Plan.ProbePhase -ne $Phase -or -not $Plan.ProbeFirstUtc)
	{
		$Plan | Add-Member -NotePropertyName ProbePhase -NotePropertyValue $Phase -Force
		$Plan | Add-Member -NotePropertyName ProbeFirstUtc -NotePropertyValue $NowUtc -Force
		$Plan | Add-Member -NotePropertyName ProbeDeadlineUtc -NotePropertyValue ($NowUtc.AddMinutes($duration)) -Force
		$Plan | Add-Member -NotePropertyName ProbeNextUtc -NotePropertyValue ($NowUtc.AddMinutes($interval)) -Force
		$Plan | Add-Member -NotePropertyName ProbeExhausted -NotePropertyValue $false -Force
		$Plan | Add-Member -NotePropertyName ProbeAttempts -NotePropertyValue 1 -Force
		return 'Run'
	}
	if ($Plan.ProbeExhausted -or -not $Plan.ProbeEnabled -or $NowUtc -gt ([datetime]$Plan.ProbeDeadlineUtc).ToUniversalTime()) { return 'Expired' }
	if ($NowUtc -lt ([datetime]$Plan.ProbeNextUtc).ToUniversalTime()) { return 'Wait' }
	# Do not replay missed intervals in a burst following a restart.
	$Plan.ProbeNextUtc = $NowUtc.AddMinutes($interval)
	$Plan.ProbeAttempts = [int]$Plan.ProbeAttempts + 1
	return 'Run'
}
