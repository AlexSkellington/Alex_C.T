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
	if ($Role -ne 'Host') { return "Existing deployment $($Existing.Id) is pending or needs attention on this Store Server." }
	foreach ($target in $Targets)
	{
		foreach ($old in $Existing.Targets)
		{
			if ([string]$old.Store -eq [string]$target.Store -or ($old.IsSource -and $target.IsSource))
			{
				return "Store $($target.Store) or the shared Host is reserved by deployment $($Existing.Id) ($($Existing.Status))."
			}
		}
	}
}
