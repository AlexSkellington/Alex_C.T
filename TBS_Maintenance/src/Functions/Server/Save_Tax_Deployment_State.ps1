# ===================================================================================================
#                              FUNCTION: Save_Tax_Deployment_State
# ---------------------------------------------------------------------------------------------------
# Description:
#   Atomically persists the typed job journal (including SQL nulls, decimals and dates).
#   The caller must hold the deployment directory lock. No credentials are serialized.
# ===================================================================================================

function Save_Tax_Deployment_State
{
	param (
		[Parameter(Mandatory = $true)]
		[string]$Path,
		[Parameter(Mandatory = $true)]
		$State
	)
	$temp = $Path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
	$previous = $temp + '.bak'
	try
	{
		Export-Clixml -InputObject $State -LiteralPath $temp -Depth 10 -Force -ErrorAction Stop
		if ([System.IO.File]::Exists($Path))
		{
			[System.IO.File]::Replace($temp, $Path, $previous)
		}
		else { [System.IO.File]::Move($temp, $Path) }
	}
	finally
	{
		foreach ($item in @($temp, $previous))
		{
			if ([System.IO.File]::Exists($item)) { try { [System.IO.File]::Delete($item) } catch { } }
		}
	}
}
