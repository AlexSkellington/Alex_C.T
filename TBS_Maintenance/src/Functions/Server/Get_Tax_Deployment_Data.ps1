# ===================================================================================================
#                              FUNCTION: Get_Tax_Deployment_Data
# ---------------------------------------------------------------------------------------------------
# Description:
#   Reads the exact TAX_DET load columns and their CLR types. With a transaction the rows are locked
#   until the caller commits or rolls back, so a concurrent editor cannot invalidate the snapshot.
# ===================================================================================================

function Get_Tax_Deployment_Data
{
	param (
		[Parameter(Mandatory = $true)]
		[System.Data.SqlClient.SqlConnection]$Connection,
		[System.Data.SqlClient.SqlTransaction]$Transaction
	)

	$fields = @('F3060', 'F253', 'F3061', 'F3062', 'F3063', 'F3064', 'F3065', 'F3066', 'F3067', 'F3068', 'F3069', 'F3070')
	$cmd = $Connection.CreateCommand()
	$reader = $null
	try
	{
		$cmd.CommandTimeout = 30
		$hint = ''
		if ($Transaction)
		{
			$cmd.Transaction = $Transaction
			$hint = ' WITH (UPDLOCK,HOLDLOCK)'
		}
		$cmd.CommandText = 'SELECT ' + ($fields -join ',') + ' FROM dbo.TAX_DET' + $hint + ' ORDER BY F3060'
		$reader = $cmd.ExecuteReader()
		$types = @{}
		for ($i = 0; $i -lt $fields.Count; $i++) { $types[$fields[$i]] = $reader.GetFieldType($i) }
		if ($types['F253'] -ne [datetime]) { throw 'Unrecognized F253 SQL type; expected a SQL date/time column.' }
		$rows = New-Object 'System.Collections.Generic.List[object]'
		$keys = @{}
		while ($reader.Read())
		{
			$row = [ordered]@{}
			for ($i = 0; $i -lt $fields.Count; $i++)
			{
				$row[$fields[$i]] = if ($reader.IsDBNull($i)) { $null } else { $reader.GetValue($i) }
			}
			$key = [string]$row['F3060']
			if (-not $key -or $keys.ContainsKey($key)) { throw 'TAX_DET has a null or duplicate F3060 key.' }
			$keys[$key] = $true
			$rows.Add([pscustomobject]$row)
		}
		if ($rows.Count -eq 0) { throw 'TAX_DET is empty; no deployment is safe.' }
		return [pscustomobject]@{ Rows = $rows.ToArray(); Types = $types }
	}
	finally
	{
		if ($reader) { $reader.Dispose() }
		$cmd.Dispose()
	}
}
