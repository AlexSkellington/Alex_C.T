# ===================================================================================================
# Resolve an existing SMS Host outbound folder. Never create or guess a route.
# ===================================================================================================
function Get_Tax_Sms_Queue_Path
{
	param ([string]$OfficePath, [string]$StoreNumber)
	if ($StoreNumber -notmatch '^\d{1,4}$') { throw 'Invalid destination store number.' }
	$id = ([int]$StoreNumber).ToString('000')
	if ([int]$id -in @(0, 999)) { throw 'Invalid outbound store destination.' }
	$folder = Join-Path $OfficePath ('XF' + $id + '901')
	if (-not [System.IO.Directory]::Exists($folder)) { throw "SMS outbound directory missing: $folder" }
	return (Join-Path $folder 'Tax_Det_Load.sql')
}
