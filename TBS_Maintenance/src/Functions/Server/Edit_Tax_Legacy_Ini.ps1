# ===================================================================================================
# FUNCTION: Edit_Tax_Legacy_Ini
# Read or replace one verified key in a unique TAX/RECTAX section. Preserve all other text.
# A missing original key is null; an existing empty value is an empty string.
# ===================================================================================================

function Edit_Tax_Legacy_Ini
{
	param (
		[AllowEmptyString()][string]$Text,
		[ValidatePattern('^(?:TAX[1-7]|RECTAX[1-6])$')][string]$Section = 'TAX1',
		[ValidateSet('Rate', 'Start', 'Round', 'VAT', 'AddOn', 'TlzTxb', 'TlzTax')][string]$Key = 'Rate',
		[switch]$Set,
		[AllowNull()][object]$Value
	)
	if ($Text.Contains([string][char]0)) { throw 'Unsupported binary or UTF-16 System.ini.' }
	$sections = [regex]::Matches($Text, '(?im)^[ \t]*\[' + [regex]::Escape($Section) + '\][ \t]*(?:\r?\n|$)')
	if ($sections.Count -ne 1) { throw "System.ini must contain exactly one [$Section] section." }
	$header = $sections[0]
	$offset = $header.Index + $header.Length
	$body = $Text.Substring($offset)
	$next = [regex]::Match($body, '(?m)^[ \t]*\[')
	if ($next.Success) { $body = $body.Substring(0, $next.Index) }
	$rates = [regex]::Matches($body, '(?im)^(?<prefix>[ \t]*' + [regex]::Escape($Key) + '[ \t]*=)(?<value>[^\r\n]*)(?<eol>\r?\n|$)')
	if ($rates.Count -gt 1) { throw "Duplicate $Key entries in [$Section]." }
	$current = if ($rates.Count) { $rates[0].Groups['value'].Value } else { $null }
	$result = $Text
	if ($Set)
	{
		if ($null -ne $Value -and ([string]$Value -match '[\r\n\x00]')) { throw 'Invalid legacy INI value.' }
		if ($rates.Count)
		{
			$r = $rates[0]
			$replacement = if ($null -eq $Value) { '' } else { $r.Groups['prefix'].Value + [string]$Value + $r.Groups['eol'].Value }
			$result = $Text.Remove($offset + $r.Index, $r.Length).Insert($offset + $r.Index, $replacement)
		}
		elseif ($null -ne $Value)
		{
			$eol = if ($Text.Contains("`r`n")) { "`r`n" } elseif ($Text.Contains("`n")) { "`n" } else { [Environment]::NewLine }
			$prefix = if ($header.Value.EndsWith("`n")) { '' } else { $eol }
			$result = $Text.Insert($offset, ($prefix + $Key + '=' + [string]$Value + $eol))
		}
	}
	[pscustomobject]@{ Value = $current; Text = $result }
}
