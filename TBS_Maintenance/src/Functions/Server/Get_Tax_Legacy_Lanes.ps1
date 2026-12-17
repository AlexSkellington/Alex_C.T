# ===================================================================================================
# FUNCTION: Get_Tax_Legacy_Lanes
# Resolve lane System.ini paths from the native Ter_Load.sql, as in the legacy BAT.
# Only verified local-store 0xx terminal rows with matching XF suffixes are accepted.
# ===================================================================================================

function Get_Tax_Legacy_Lanes
{
	param ([string]$Text, [string]$StoreNumber)
	if ($StoreNumber -notmatch '^\d{1,4}$') { throw 'Invalid legacy store number.' }
	$store = ([int]$StoreNumber).ToString('000')
	$insert = [regex]::Match($Text, '(?is)INSERT\s+INTO\s+Ter_Load\s+VALUES\s*(.*?\))\s*;')
	if (-not $insert.Success) { throw 'Unsupported Ter_Load.sql format.' }
	$seen = @{}
	$paths = @{}
	foreach ($row in [regex]::Matches($insert.Groups[1].Value, "\((?<r>(?:'(?:[^']|'')*'|[^'()])*)\)"))
	{
		# Use the same quoted-field layout as Retrieve_Nodes.
		$fields = @([regex]::Matches($row.Groups['r'].Value, "'((?:[^']|'')*)'") | ForEach-Object { $_.Groups[1].Value.Replace("''", "'") })
		if ($fields.Count -lt 4 -or $fields[1] -notmatch '^0\d\d$' -or $fields[1] -eq '000' -or $fields[2] -notmatch '^Terminal 0') { continue }
		if ($fields[0] -ne '@STORE' -and ($fields[0] -notmatch '^\d{1,4}$' -or ([int]$fields[0]).ToString('000') -ne $store)) { continue }
		$lane = $fields[1]
		$path = $fields[3].Trim().TrimEnd('\')
		# Require the exact lane XF route, never arbitrary UNC destinations.
		$m = [regex]::Match($path, '^\\\\(?<machine>[A-Za-z0-9][A-Za-z0-9.-]*)\\storeman\\office\\XF' + $store + $lane + '$', 'IgnoreCase')
		if (-not $m.Success) { continue }
		$ini = $path.Substring(0, $path.LastIndexOf('\') + 1) + 'System.ini'
		if ($seen.ContainsKey($lane) -or $paths.ContainsKey($ini)) { throw "Ambiguous legacy lane mapping: $lane" }
		$seen[$lane] = $true
		$paths[$ini] = $true
		[pscustomobject]@{ Lane = $lane; Machine = $m.Groups['machine'].Value; IniPath = $ini }
	}
}
