# ===================================================================================================
#                              FUNCTION: ConvertTo_Tax_Det_Load
# ---------------------------------------------------------------------------------------------------
# Description:
#   Replaces only the VALUES section of a recognized native TAX_DET master load template.
#   Preserves ADD/ADDRPL, the original CREATE/DROP syntax and column order; SQL NULL is a blank
#   token, not zero. Refuses unknown templates and values that cannot safely be represented in SMS.
# ===================================================================================================

function ConvertTo_Tax_Det_Load
{
	param (
		[Parameter(Mandatory = $true)]
		[object[]]$Rows,
		[Parameter(Mandatory = $true)]
		[string]$Template
	)

	$fields = @('F3060', 'F253', 'F3061', 'F3062', 'F3063', 'F3064', 'F3065', 'F3066', 'F3067', 'F3068', 'F3069', 'F3070')
	$columns = $fields -join '\s*,\s*'
	$pattern = '(?is)\A(?<head>\s*@CREATE\s*\(\s*TAX_DET\s*,\s*TAXDET\s*\)\s*;\s*CREATE\s+VIEW\s+Tax_Det_Load\s+AS\s+SELECT\s+' + $columns + '\s+FROM\s+TAX_DET\s*;\s*INSERT\s+INTO\s+Tax_Det_Load\s+VALUES\s*)(?<body>.+?)(?<tail>;\s*@UPDATE_BATCH\s*\(\s*JOB\s*=\s*(?:ADD|ADDRPL)\s*,\s*TAR\s*=\s*TAX_DET\s*,\s*KEY\s*=\s*F3060\s*=\s*:F3060\s*,\s*SRC\s*=\s*SELECT\s+\*\s+FROM\s+Tax_Det_Load\s*\)\s*;\s*DROP\s+(?:TABLE|VIEW)\s+Tax_Det_Load\s*;\s*)\z'
	$match = [regex]::Match($Template, $pattern)
	if (-not $match.Success) { throw 'Tax_Det_Load.sql does not match the supported native template; no file was changed.' }
	if ($Rows.Count -eq 0) { throw 'Refusing to generate an empty TAX_DET load file.' }

	$culture = [System.Globalization.CultureInfo]::InvariantCulture
	$ansi = [System.Text.Encoding]::GetEncoding(1252, [System.Text.EncoderFallback]::ExceptionFallback, [System.Text.DecoderFallback]::ExceptionFallback)
	$records = New-Object 'System.Collections.Generic.List[string]'
	foreach ($row in $Rows)
	{
		$values = New-Object 'System.Collections.Generic.List[string]'
		foreach ($field in $fields)
		{
			if (-not $row.PSObject.Properties[$field]) { throw "Missing load column $field." }
			$value = $row.$field
			if ($null -eq $value -or $value -is [DBNull]) { $values.Add(''); continue }
			if ($value -is [datetime])
			{
				$values.Add(("'" + $value.Year.ToString('0000', $culture) + $value.DayOfYear.ToString('000', $culture) + ' ' + $value.ToString('HH:mm:ss', $culture) + "'"))
			}
			elseif ($value -is [bool])
			{
				$values.Add($(if ($value) { '1' } else { '0' }))
			}
			elseif ($value -is [string])
			{
				# The SMS preprocessor can interpret macro markers before SQL parsing.
				if ($value -match '[\x00-\x1F@]' -or $value.Contains([string][char]0x00AE)) { throw "Unsafe SMS string in $field." }
				$null = $ansi.GetBytes($value)
				$values.Add("'" + $value.Replace("'", "''") + "'")
			}
			elseif ($value -is [System.IFormattable])
			{
				$text = $value.ToString($null, $culture)
				if ($text -notmatch '^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$') { throw "Invalid numeric load value in $field." }
				$values.Add($text)
			}
			else { throw "Unsupported SMS load type in $field." }
		}
		$records.Add('(' + ($values -join ',') + ')')
	}
	$result = $match.Groups['head'].Value + ($records.ToArray() -join (',' + [Environment]::NewLine)) + $match.Groups['tail'].Value
	$null = $ansi.GetBytes($result)
	return $result
}
