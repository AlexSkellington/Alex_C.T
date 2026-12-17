# ===================================================================================================
# FUNCTION: Get_Tax_Legacy_Data
# Build the legacy editor's rows directly from existing TAX/RECTAX System.ini sections.
# Never require TAX_DET or invent missing sections on an older SMS installation.
# ===================================================================================================

function Get_Tax_Legacy_Data
{
	param ([string]$Text)
	$fields = @('F3062', 'F3063', 'F3064', 'F3066', 'F3067', 'F3068', 'F3069')
	$rows = @()
	foreach ($id in @(1,2,3,4,5,6,7,11,12,13,14,15,16))
	{
		$section = (Get_Tax_Legacy_Field -Id ([string]$id) -Field 'F3062').Section
		if (-not [regex]::IsMatch($Text, '(?im)^[ \t]*\[' + $section + '\][ \t]*(?:\r?\n|$)')) { continue }
		$row = [ordered]@{ F3060 = $id; F3061 = $section }
		foreach ($field in $fields)
		{
			$key = (Get_Tax_Legacy_Field -Id ([string]$id) -Field $field).Key
			$row[$field] = (Edit_Tax_Legacy_Ini -Text $Text -Section $section -Key $key).Value
		}
		$rows += [pscustomobject]$row
	}
	if (-not $rows.Count) { throw 'No supported TAX/RECTAX sections found in local System.ini.' }
	[pscustomobject]@{ Rows = $rows }
}
