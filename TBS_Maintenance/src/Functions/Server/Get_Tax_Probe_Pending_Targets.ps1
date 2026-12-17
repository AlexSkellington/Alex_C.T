# ===================================================================================================
# FUNCTION: Get_Tax_Probe_Pending_Targets
# Only unresolved destinations are retried. Activated targets wait for the follow-up.
# A queued native file is not evidence of remote application; never re-arm its archive bit blindly.
# ===================================================================================================

function Get_Tax_Probe_Pending_Targets
{
	param ($Plan, [string]$Phase)
	foreach ($target in $Plan.Targets)
	{
		if ($target.State -in @('Done','Skipped','Conflict','Queued')) { continue }
		if ($Phase -eq 'Activate' -and $target.State -in @('Activated','ActivationQueued')) { continue }
		$target
	}
}
