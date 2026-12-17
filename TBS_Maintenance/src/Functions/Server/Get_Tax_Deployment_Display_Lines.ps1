# ===================================================================================================
# FUNCTION: Get_Tax_Deployment_Display_Lines
# Active view matches Manage deployments. Historical views never imply that a closed
# schedule will execute again. Preserve the original journal and recovery snapshots.
# ===================================================================================================

function Get_Tax_Deployment_Display_Lines
{
	param ($Plan, [switch]$IncludeHistory)
	$active = ($Plan.Status -in @('Pending','Attention'))
	if (-not $active -and -not $IncludeHistory) { return }
	$lines = @("$($Plan.Id) | $($Plan.Status)")
	if ($active)
	{
		$lines[0] += " | Activation: $(([datetime]$Plan.StartUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'))"
		if (Test_Tax_Deployment_Followup -Plan $Plan) { $lines += "  Follow-up: $(([datetime]$Plan.EndUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')) ($($Plan.RestoreMode))" }
		if ($Plan.PSObject.Properties['ProbeEnabled'])
		{
			$probeText = if ($Plan.ProbeEnabled) { "every $($Plan.ProbeIntervalMinutes) min, for $($Plan.ProbeDurationMinutes / 60) h per phase" } else { 'disabled' }
			$lines += "  Probes: $probeText"
			if ($Plan.ProbeExhausted) { $lines += '  Probe window ended with unresolved destinations.' }
		}
	}
	else
	{
		$lines[0] += ' | History only - no further execution'
		if ($Plan.StartUtc) { $lines += "  Originally scheduled: $(([datetime]$Plan.StartUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'))" }
		if ($Plan.Status -in @('Cancelled','Stopped') -and $Plan.StoppedUtc) { $lines += "  Closed: $(([datetime]$Plan.StoppedUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'))" }
		if ($Plan.Status -eq 'Stopped') { $lines += '  Previously applied changes are not undone.' }
		if ($Plan.Status -eq 'QueuedUnverified') { $lines += '  SMS publication finished; remote application is unverified.' }
	}
	foreach ($target in $Plan.Targets)
	{
		$state = [string]$target.State
		if ($Plan.Status -eq 'Cancelled') { $state = 'Cancelled - not executed' }
		elseif ($Plan.Status -eq 'Stopped')
		{
			switch ($state)
			{
				'Pending' { $state = 'Stopped - no further attempts' }
				'Captured' { $state = 'Stopped after capture - verify destination' }
				default { $state += ' (recorded before stop)' }
			}
		}
		$lines += "  $($target.Name): $state"
		if ($target.LastError) { $lines += "    Last recorded detail: $($target.LastError)" }
	}
	return $lines
}
