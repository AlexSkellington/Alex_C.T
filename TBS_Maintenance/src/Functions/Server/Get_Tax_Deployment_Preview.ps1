# ===================================================================================================
# FUNCTION: Get_Tax_Deployment_Preview
# Display only selected phases. Original restoration is per-target, not a fabricated custom value.
# ===================================================================================================

function Get_Tax_Deployment_Preview
{
	param ($Schedule, [object[]]$Targets, [object[]]$Changes, $Fields)
	$lines = @("Targets: $($Targets.Name -join ', ')", "Activation: $(([datetime]$Schedule.StartUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'))")
	if (Test_Tax_Deployment_Followup -Plan $Schedule)
	{
		$label = if ($Schedule.RestoreMode -eq 'Original') { 'Restore original values' } else { 'Apply custom values' }
		$lines += "Follow-up: $label at $(([datetime]$Schedule.EndUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'))"
	}
	else { $lines += 'One-time deployment: no follow-up scheduled.' }
	$lines += '', 'Changes:'
	foreach ($c in $Changes)
	{
		$line = "Tax $($c.Id) $($Fields[$c.Field]): [$($c.Expected)] -> [$($c.Value)]"
		if (Test_Tax_Deployment_Followup -Plan $Schedule)
		{
			if ($Schedule.RestoreMode -eq 'Custom') { $line += " (follow-up: [$($c.Later)])" }
			else { $line += ' (restore original)' }
		}
		$lines += $line
	}
	return $lines
}
