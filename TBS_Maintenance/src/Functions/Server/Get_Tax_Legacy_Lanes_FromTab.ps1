# ===================================================================================================
#                              FUNCTION: Get_Tax_Legacy_Lanes_FromTab
# ---------------------------------------------------------------------------------------------------
# Description:
#   Same strict legacy lane mapping as Get_Tax_Legacy_Lanes, sourced from TER_TAB instead of
#   Ter_Load.sql. Every StoreSQL carries TER_TAB with all lanes, so stores whose Ter_Load.sql has
#   no usable mappings (old SMS builds) still get their lane -> System.ini mapping. Applies the
#   same exact XF<store><lane> route requirement and the same ambiguity guards.
#   Reuse first: when the lane maps Retrieve_Nodes already cached in FunctionResults are passed
#   (-LaneNumToMachineName / -LaneMachinePath) no SQL is run at all; the TER_TAB query is the
#   fallback for callers without those maps.
#
# Parameters:
#   -Connection [SqlConnection]: open connection to the store SQL (used only without maps)
#   -StoreNumber [string]: store number
#   -LaneNumToMachineName [hashtable]: cached lane -> machine map (FunctionResults)
#   -LaneMachinePath [hashtable]: cached machine -> TER_TAB path map (FunctionResults)
#
# Returns: [pscustomobject]@{ Lane; Machine; IniPath } per lane, in row order.
# ===================================================================================================

function Get_Tax_Legacy_Lanes_FromTab
{
	param (
		[System.Data.SqlClient.SqlConnection]$Connection,
		[Parameter(Mandatory = $true)]
		[string]$StoreNumber,
		[hashtable]$LaneNumToMachineName,
		[hashtable]$LaneMachinePath
	)
	if ($StoreNumber -notmatch '^\d{1,4}$') { throw 'Invalid legacy store number.' }
	$store = ([int]$StoreNumber).ToString('000')

	# One list of (terminal, path) pairs, from the cached maps or from TER_TAB
	$rows = New-Object System.Collections.ArrayList
	if ($LaneNumToMachineName -and $LaneMachinePath -and $LaneNumToMachineName.Count -and $LaneMachinePath.Count)
	{
		foreach ($lane in @($LaneNumToMachineName.Keys))
		{
			$machine = [string]$LaneNumToMachineName[$lane]
			$path = ''
			if ($machine -and $LaneMachinePath.ContainsKey($machine)) { $path = [string]$LaneMachinePath[$machine] }
			[void]$rows.Add(@{ Terminal = [string]$lane; Path = $path })
		}
	}
	else
	{
		if (-not $Connection) { throw 'Get_Tax_Legacy_Lanes_FromTab needs either the cached lane maps or an open connection.' }
		$cmd = $Connection.CreateCommand()
		$reader = $null
		try
		{
			$cmd.CommandTimeout = 30
			$cmd.CommandText = "SELECT F1057, F1058, F1125, F1169 FROM TER_TAB WHERE F1056 = '$store'"
			$reader = $cmd.ExecuteReader()
			while ($reader.Read())
			{
				[void]$rows.Add(@{ Terminal = [string]$reader.GetValue(0); Path = [string]$reader.GetValue(2) })
			}
		}
		finally
		{
			if ($reader) { $reader.Dispose() }
			$cmd.Dispose()
		}
	}

	$seen = @{ }
	$paths = @{ }
	foreach ($row in $rows)
	{
		$terminal = [string]$row.Terminal
		$path = [string]$row.Path
		if ($terminal -notmatch '^0\d\d$' -or $terminal -eq '000') { continue }
		$lane = $terminal
		$trimmed = $path.Trim().TrimEnd('\')
		$m = [regex]::Match($trimmed, '^\\\\(?<machine>[A-Za-z0-9][A-Za-z0-9.-]*)\\storeman\\office\\XF' + $store + $lane + '$', 'IgnoreCase')
		if (-not $m.Success) { continue }
		$ini = $trimmed.Substring(0, $trimmed.LastIndexOf('\') + 1) + 'System.ini'
		if ($seen.ContainsKey($lane) -or $paths.ContainsKey($ini)) { throw "Ambiguous legacy lane mapping: $lane" }
		$seen[$lane] = $true
		$paths[$ini] = $true
		[pscustomobject]@{ Lane = $lane; Machine = $m.Groups['machine'].Value; IniPath = $ini }
	}
}