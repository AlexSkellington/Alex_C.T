# ===================================================================================================
# FUNCTION: Test_Tax_Deployment_Followup
# Follow-up exists only when explicitly selected and a date was saved.
# ===================================================================================================

function Test_Tax_Deployment_Followup
{
	param ($Plan)
	return ($Plan.RestoreMode -in @('Original', 'Custom') -and $null -ne $Plan.EndUtc)
}
