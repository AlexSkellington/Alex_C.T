# ===================================================================================================
#                              FUNCTION: Get_Tax_Server_Role
# ---------------------------------------------------------------------------------------------------
# Description:
#   Recognizes HOSTSQL and legacy store 999 installations using STORESQL. Lane and unknown
#   database identities are rejected; the tax manager runs only on server terminal 901.
# ===================================================================================================

function Get_Tax_Server_Role
{
	param ([string]$StoreNumber, [string]$Terminal, [string]$Database)
	$Database = $Database.Trim().ToUpperInvariant()
	if ($Terminal -notmatch '^0*901$' -or $StoreNumber -notmatch '^\d{1,4}$') { return 'Unsupported' }
	if ($Database -eq 'HOSTSQL' -or ($Database -eq 'STORESQL' -and [int]$StoreNumber -eq 999)) { return 'Host' }
	if ($Database -eq 'STORESQL') { return 'Store' }
	return 'Unsupported'
}
