# ===================================================================================================
#                              FUNCTION: Get_Tax_Legacy_Lanes_FromTab
# ---------------------------------------------------------------------------------------------------
# Description:
#   Same strict legacy lane mapping as Get_Tax_Legacy_Lanes, sourced from TER_TAB instead of
#   Ter_Load.sql. Every StoreSQL carries TER_TAB with all lanes, so stores whose Ter_Load.sql has
#   no usable mappings (old SMS builds) still get their lane -> System.ini mapping. Applies the
#   same exact XF<store><lane> route requirement and the same ambiguity guards.
#
# Parameters:
#   -Connection [SqlConnection]: open connection to the store SQL
#   -StoreNumber [string]: store number
#
# Returns: [pscustomobject]@{ Lane; Machine; IniPath } per lane, in row order.
# ===================================================================================================

function Get_Tax_Legacy_Lanes_FromTab
{
	param (
		[Parameter(Mandatory = $true)]
		[System.Data.SqlClient.SqlConnection]$Connection,
		[Parameter(Mandatory = $true)]
		[string]$StoreNumber
	)
	if ($StoreNumber -notmatch '^\d{1,4}$') { throw 'Invalid legacy store number.' }
	$store = ([int]$StoreNumber).ToString('000')
	$cmd = $Connection.CreateCommand()
	$reader = $null
	$seen = @{ }
	$paths = @{ }
	try
	{
		$cmd.CommandTimeout = 30
		$cmd.CommandText = "SELECT F1057, F1058, F1125, F1169 FROM TER_TAB WHERE F1056 = '$store'"
		$reader = $cmd.ExecuteReader()
		while ($reader.Read())
		{
			$terminal = [string]$reader.GetValue(0)
			$path = [string]$reader.GetValue(2)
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
	finally
	{
		if ($reader) { $reader.Dispose() }
		$cmd.Dispose()
	}
}