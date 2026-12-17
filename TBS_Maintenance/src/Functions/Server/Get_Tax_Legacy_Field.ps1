# ===================================================================================================
# FUNCTION: Get_Tax_Legacy_Field
# Explicit SQL-to-INI mapping from the supplied System.ini and Tax_Det_Load samples.
# Receiving tax IDs 11..16 correspond to RECTAX1..6. Do not invent unverified keys.
# ===================================================================================================

function Get_Tax_Legacy_Field
{
	param ([string]$Id, [string]$Field)
	if ($Id -notmatch '^(?:[1-7]|1[1-6])$') { throw "Tax ID $Id has no verified legacy System.ini section." }
	$number = [int]$Id
	$section = if ($number -le 7) { 'TAX' + $number } else { 'RECTAX' + ($number - 10) }
	$keys = @{
		F3062 = 'Rate'
		F3063 = 'Start'
		F3064 = 'Round'
		F3066 = 'VAT'
		F3067 = 'AddOn'
		F3068 = 'TlzTxb'
		F3069 = 'TlzTax'
	}
	if (-not $Field -or -not $keys.ContainsKey($Field)) { throw "Tax $Id / $Field has no verified legacy INI key. Use direct SQL for this field." }
	[pscustomobject]@{ Section = $section; Key = $keys[$Field] }
}
