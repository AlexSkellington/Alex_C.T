# ===================================================================================================
#                              FUNCTION: Get_Tax_Deployment_Phase
# ---------------------------------------------------------------------------------------------------
# Description:
#   Determines the effective phase in UTC. A missed activation is never replayed after the end date.
# ===================================================================================================

function Get_Tax_Deployment_Phase
{
	param (
		[Parameter(Mandatory = $true)]
		$Plan,
		[datetime]$NowUtc = [datetime]::UtcNow
	)
	# None is authoritative even if an older journal contains a stray end date.
	if ($Plan.RestoreMode -notin @('None','Original','Custom')) { throw 'Invalid deployment mode.' }
	if ($Plan.RestoreMode -ne 'None' -and -not (Test_Tax_Deployment_Followup -Plan $Plan)) { throw 'Missing follow-up date.' }
	if ((Test_Tax_Deployment_Followup -Plan $Plan) -and $NowUtc -ge ([datetime]$Plan.EndUtc).ToUniversalTime())
	{
		if ($Plan.RestoreMode -eq 'Original') { return 'Original' }
		if ($Plan.RestoreMode -eq 'Custom') { return 'Custom' }
		throw 'Invalid follow-up mode.'
	}
	if ($NowUtc -lt ([datetime]$Plan.StartUtc).ToUniversalTime()) { return 'Wait' }
	return 'Activate'
}
