# ===================================================================================================
# FUNCTION: Get_Tax_Deployment_Edit_Mode
# Untouched jobs can be replaced; fully activated jobs can edit the remaining follow-up.
# ===================================================================================================

function Get_Tax_Deployment_Edit_Mode
{
	param ($Plan)
	if ($Plan.Status -ne 'Pending' -or -not @($Plan.Targets).Count) { return 'ReadOnly' }
	if (-not @($Plan.Targets | Where-Object { $_.State -ne 'Pending' -or @($_.Original | Where-Object { $null -ne $_ }).Count }).Count -and -not $Plan.SmsPayload -and -not $Plan.SmsActivationPayload) { return 'Full' }
	if ((Test_Tax_Deployment_Followup -Plan $Plan) -and (Get_Tax_Deployment_Phase -Plan $Plan) -eq 'Activate' -and -not @($Plan.Targets | Where-Object { $_.State -notin @('Activated','ActivationQueued') }).Count -and $Plan.SmsPayloadPhase -notin @('Original','Custom')) { return 'FollowUp' }
	return 'ReadOnly'
}
