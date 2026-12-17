# ===================================================================================================
# FUNCTION: Get_Tax_Deployment_Stop_Mode
# Cancel untouched plans, or explicitly close one-time plans after manual verification.
# Never abandon an active temporary deployment and its outstanding restoration.
# ===================================================================================================

function Get_Tax_Deployment_Stop_Mode
{
	param ($Plan)
	if ($Plan.Status -notin @('Pending','Attention')) { return 'Blocked' }
	if ((Get_Tax_Deployment_Edit_Mode -Plan $Plan) -eq 'Full') { return 'Cancel' }
	if ($Plan.RestoreMode -eq 'None') { return 'Stop' }
	return 'Blocked'
}
