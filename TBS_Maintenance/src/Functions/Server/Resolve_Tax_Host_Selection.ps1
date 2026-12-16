# ===================================================================================================
# FUNCTION: Resolve_Tax_Host_Selection
# Converts checklist output to selected store records. Cancel returns no records.
# Explicit null output must never be used as a hashtable index in PowerShell 5.1.
# ===================================================================================================

function Resolve_Tax_Host_Selection
{
	param (
		[AllowNull()][object[]]$Selection,
		[Parameter(Mandatory = $true)][hashtable]$Choices
	)

	# Show_CheckList_Form returns $null when Cancel or the close button is used.
	# @($null) contains one null item, so a Count check alone is insufficient.
	foreach ($item in $Selection)
	{
		if ($null -eq $item -or [string]::IsNullOrWhiteSpace([string]$item)) { continue }
		$key = [string]$item
		if (-not $Choices.ContainsKey($key)) { throw 'Unknown store selection.' }
		$Choices[$key]
	}
}
