# ===================================================================================================
# FUNCTION: Get_Tax_Deployment_Conflict
# A Host may queue jobs for distinct stores. Protect each complete store configuration
# and the shared Host itself, not merely individual fields or nominal dates.
# Store Server jobs retain the single-plan guard because legacy and SQL accounts differ.
# ===================================================================================================

function Get_Tax_Deployment_Conflict
{
	param ([object[]]$Targets, $Existing, [string]$Role)
	if ($Existing.Status -notin @('Pending','Attention')) { return }
	if ($Role -ne 'Host') { return "Deployment $($Existing.Id) is $($Existing.Status) on this Store Server. Open Manage deployments to see failed destinations, retry due work, edit, or safely cancel/stop the existing plan. No new deployment was created." }
	foreach ($target in $Targets)
	{
		foreach ($old in $Existing.Targets)
		{
			if ([string]$old.Store -eq [string]$target.Store -or ($old.IsSource -and $target.IsSource))
			{
				if ($target.IsSource)
				{
					return "Host SQL and master load are reserved by deployment $($Existing.Id) ($($Existing.Status)). For another store, leave Update Host SQL and master load unchecked and select only unreserved stores. The existing deployment has not been changed."
				}
				return "Store $($target.Store) is reserved by deployment $($Existing.Id) ($($Existing.Status)). Select another store or wait until the existing deployment is resolved. The existing deployment has not been changed."
			}
		}
	}
}
