# ===================================================================================================
# FUNCTION: Edit_Tax_Legacy_Ini
# Read or replace only Rate in a unique TAX1 section. Preserve all other text.
# A missing original Rate is represented by null and can be removed on restoration.
# ===================================================================================================

function Edit_Tax_Legacy_Ini
{
	param ([AllowEmptyString()][string]$Text, [switch]$Set, [AllowNull()][object]$Rate)
	if ($Text.Contains([string][char]0)) { throw 'Unsupported binary or UTF-16 System.ini.' }
	$sections = [regex]::Matches($Text, '(?im)^[ \t]*\[TAX1\][ \t]*(?:\r?\n|$)')
	if ($sections.Count -ne 1) { throw 'System.ini must contain exactly one [TAX1] section.' }
	$header = $sections[0]
	$offset = $header.Index + $header.Length
	$body = $Text.Substring($offset)
	$next = [regex]::Match($body, '(?m)^[ \t]*\[')
	if ($next.Success) { $body = $body.Substring(0, $next.Index) }
	$rates = [regex]::Matches($body, '(?im)^(?<prefix>[ \t]*Rate[ \t]*=[ \t]*)(?<value>[^\r\n]*)(?<eol>\r?\n|$)')
	if ($rates.Count -gt 1) { throw 'Duplicate Rate entries in [TAX1].' }
	$current = if ($rates.Count) { $rates[0].Groups['value'].Value } else { $null }
	$result = $Text
	if ($Set)
	{
		if ($null -ne $Rate -and ([string]$Rate -match '[\r\n\x00]')) { throw 'Invalid legacy Rate value.' }
		if ($rates.Count)
		{
			$r = $rates[0]
			$replacement = if ($null -eq $Rate) { '' } else { $r.Groups['prefix'].Value + [string]$Rate + $r.Groups['eol'].Value }
			$result = $Text.Remove($offset + $r.Index, $r.Length).Insert($offset + $r.Index, $replacement)
		}
		elseif ($null -ne $Rate)
		{
			$eol = if ($Text.Contains("`r`n")) { "`r`n" } elseif ($Text.Contains("`n")) { "`n" } else { [Environment]::NewLine }
			$prefix = if ($header.Value.EndsWith("`n")) { '' } else { $eol }
			$result = $Text.Insert($offset, ($prefix + 'Rate=' + [string]$Rate + $eol))
		}
	}
	[pscustomobject]@{ Rate = $current; Text = $result }
}
