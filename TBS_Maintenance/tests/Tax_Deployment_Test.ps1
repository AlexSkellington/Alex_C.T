# Pure-function smoke tests; no SQL connection, scheduled task or store path is used.
$ErrorActionPreference = 'Stop'
$src = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\Functions\Server'
. (Join-Path $src 'Get_Tax_Deployment_Phase.ps1')
. (Join-Path $src 'ConvertTo_Tax_Det_Load.ps1')
. (Join-Path $src 'Save_Tax_Deployment_State.ps1')
. (Join-Path $src 'Get_Tax_Server_Role.ps1')
if ((Get_Tax_Server_Role '999' '901' 'STORESQL') -ne 'Host') { throw 'Legacy Host role failed' }
if ((Get_Tax_Server_Role '001' '901' 'HOSTSQL') -ne 'Host') { throw 'HOSTSQL role failed' }
if ((Get_Tax_Server_Role '001' '901' 'STORESQL') -ne 'Store') { throw 'Store role failed' }
if ((Get_Tax_Server_Role '999' '001' 'LANESQL') -ne 'Unsupported') { throw 'Lane role guard failed' }
if ((Get_Tax_Server_Role '999' '901' 'LANESQL') -ne 'Unsupported') { throw 'Invalid database guard failed' }
# Regression: the store picker explicitly returns null on Cancel.
. (Join-Path $src 'Resolve_Tax_Host_Selection.ps1')
$testChoices = @{ '014 | Test | XF014901' = [pscustomobject]@{ Store = '014' }; '025 | Test | XF025901' = [pscustomobject]@{ Store = '025' } }
if (@(Resolve_Tax_Host_Selection -Selection $null -Choices $testChoices).Count -ne 0) { throw 'Cancelled store picker produced a target' }
if (@(Resolve_Tax_Host_Selection -Selection @($null) -Choices $testChoices).Count -ne 0) { throw 'Null array item produced a target' }
if (@(Resolve_Tax_Host_Selection -Selection @() -Choices $testChoices).Count -ne 0) { throw 'Empty selection produced a target' }
$selectedNodes = @(Resolve_Tax_Host_Selection -Selection @($null, '014 | Test | XF014901', '025 | Test | XF025901') -Choices $testChoices)
if ($selectedNodes.Count -ne 2 -or $selectedNodes[0].Store -ne '014' -or $selectedNodes[1].Store -ne '025') { throw 'Valid store selection failed' }
$rejected = $false
try { $null = Resolve_Tax_Host_Selection -Selection 'unknown' -Choices $testChoices } catch { $rejected = $true }
if (-not $rejected) { throw 'Unknown store selection was accepted' }
$now = [datetime]::UtcNow
$p = [pscustomobject]@{ StartUtc = $now.AddHours(1); EndUtc = $now.AddHours(2); RestoreMode = 'Original' }
if ((Get_Tax_Deployment_Phase $p $now) -ne 'Wait') { throw 'Future plan must wait' }
if ((Get_Tax_Deployment_Phase $p $now.AddHours(1)) -ne 'Activate') { throw 'Activation boundary failed' }
if ((Get_Tax_Deployment_Phase $p $now.AddHours(2)) -ne 'Original') { throw 'Restoration boundary failed' }
$p.RestoreMode = 'Custom'
if ((Get_Tax_Deployment_Phase $p $now.AddHours(3)) -ne 'Custom') { throw 'Missed activation must not replay' }
$template = @'
@CREATE(TAX_DET,TAXDET);
CREATE VIEW Tax_Det_Load AS SELECT F3060,F253,F3061,F3062,F3063,F3064,F3065,F3066,F3067,F3068,F3069,F3070 FROM TAX_DET;
INSERT INTO Tax_Det_Load VALUES
(1,'2026342 04:12:00','Tax 1',17,0.1,0.005,,1,0,21,22,23);
@UPDATE_BATCH(JOB=ADD,TAR=TAX_DET,
KEY=F3060=:F3060,
SRC=SELECT * FROM Tax_Det_Load);
DROP TABLE Tax_Det_Load;
'@
$row = [pscustomobject]@{ F3060=1; F253=[datetime]'2026-12-08T04:12:00'; F3061="Tax O'Brien"; F3062=[decimal]18; F3063=[decimal]0.1; F3064=[decimal]0.005; F3065=$null; F3066=$true; F3067=0; F3068=21; F3069=22; F3070=23 }
$result = ConvertTo_Tax_Det_Load -Rows @($row) -Template $template
if (-not $result.Contains("(1,'2026342 04:12:00','Tax O''Brien',18,0.1,0.005,,1,0,21,22,23)")) { throw 'Native load serialization failed' }
if (-not $result.Contains('JOB=ADD')) { throw 'Master template changed' }
$rejected = $false
try { $null = ConvertTo_Tax_Det_Load -Rows @($row) -Template 'unknown' } catch { $rejected = $true }
if (-not $rejected) { throw 'Unknown native template accepted' }
$temp = Join-Path $env:TEMP ('tbs-tax-' + [guid]::NewGuid().ToString('N') + '.xml')
try
{
	Save_Tax_Deployment_State -Path $temp -State $row
	$row.F3062 = [decimal]19
	Save_Tax_Deployment_State -Path $temp -State $row
	$restored = Import-Clixml -LiteralPath $temp
	if ($restored.F3062 -ne 19 -or $null -ne $restored.F3065 -or $restored.F253 -isnot [datetime]) { throw 'Journal round trip failed' }
}
finally { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue }
# Verify XF routing and archive handling without touching Storeman.
. (Join-Path $src 'Get_Tax_Sms_Queue_Path.ps1')
. (Join-Path $src 'Publish_Tax_Sms_File.ps1')
. (Join-Path (Split-Path -Parent $src) 'Core\Write_Sms_File.ps1')
$testOffice = Join-Path $env:TEMP ('tbs-tax-xf-' + [guid]::NewGuid().ToString('N'))
try
{
	$folder = Join-Path $testOffice 'XF014901'
	$null = New-Item -Path $folder -ItemType Directory -Force
	$queue = Get_Tax_Sms_Queue_Path -OfficePath $testOffice -StoreNumber '14'
	if ($queue -ne (Join-Path $folder 'Tax_Det_Load.sql')) { throw 'XF store padding failed' }
	$backups = Join-Path $testOffice 'Backups'
	if ((Publish_Tax_Sms_File -Path $queue -Content $result -BackupDirectory $backups) -ne 'Published') { throw 'SMS publish failed' }
	if ([System.IO.File]::GetAttributes($queue) -band [System.IO.FileAttributes]::Archive) { throw 'SMS archive bit was not cleared' }
	$rejected = $false
	try { $null = Publish_Tax_Sms_File -Path $queue -Content ($result + 'different') -BackupDirectory $backups } catch { $rejected = $true }
	if (-not $rejected) { throw 'Different pending file was overwritten' }
	[System.IO.File]::SetAttributes($queue, [System.IO.FileAttributes]::Archive)
	if ((Publish_Tax_Sms_File -Path $queue -Content $result -BackupDirectory $backups) -ne 'AlreadyPublished') { throw 'Idempotent SMS publish failed' }
	if (-not ([System.IO.File]::GetAttributes($queue) -band [System.IO.FileAttributes]::Archive)) { throw 'Processed payload was rearmed on retry' }
	if ((Publish_Tax_Sms_File -Path $queue -Content ($result + 'different') -BackupDirectory $backups) -ne 'Published') { throw 'Archived payload replacement failed' }
	if ([System.IO.File]::GetAttributes($queue) -band [System.IO.FileAttributes]::Archive) { throw 'Replacement archive bit was not cleared' }
	if (@(Get-ChildItem -LiteralPath $backups -Filter '*.sql').Count -ne 1) { throw 'Old queue payload not backed up' }
	# A due follow-up may supersede only its own still-pending activation payload.
	$activation = $result + 'different'
	$followup = $result + 'follow-up'
	$rejected = $false
	try { $null = Publish_Tax_Sms_File -Path $queue -Content $followup -BackupDirectory $backups -PreviousContent 'unrelated' } catch { $rejected = $true }
	if (-not $rejected) { throw 'Follow-up overwrote an unrelated pending payload' }
	if ((Publish_Tax_Sms_File -Path $queue -Content $followup -BackupDirectory $backups -PreviousContent $activation) -ne 'Published') { throw 'Follow-up did not supersede own pending activation' }
	if ([System.IO.File]::GetAttributes($queue) -band [System.IO.FileAttributes]::Archive) { throw 'Follow-up archive bit was not cleared' }
	if (-not ([System.IO.File]::ReadAllText($queue).Contains('follow-up'))) { throw 'Follow-up content not published' }
}
finally { Remove-Item -LiteralPath $testOffice -Recurse -Force -ErrorAction SilentlyContinue }
Write-Host 'Tax deployment pure-function tests passed'
