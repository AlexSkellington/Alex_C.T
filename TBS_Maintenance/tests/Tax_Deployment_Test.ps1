# Pure-function smoke tests; no SQL connection, scheduled task or store path is used.
$ErrorActionPreference = 'Stop'
$src = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\Functions\Server'
. (Join-Path $src 'Test_Tax_Deployment_Followup.ps1')
. (Join-Path $src 'Get_Tax_Deployment_Phase.ps1')
. (Join-Path $src 'New_Tax_Deployment_Schedule.ps1')
. (Join-Path $src 'Get_Tax_Deployment_Preview.ps1')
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
# Legacy parser and editor: preserve unrelated tax sections, support missing Rate restoration.
. (Join-Path $src 'Get_Tax_Legacy_Lanes.ps1')
. (Join-Path $src 'Edit_Tax_Legacy_Ini.ps1')
$ter = @'
INSERT INTO Ter_Load VALUES
('@STORE','001','Terminal 001','\\POS001\storeman\Office\XF014001\','@HOST'),
('014','002','Terminal 002','\\POS002\storeman\Office\XF014002\','@HOST'),
('025','003','Terminal 003','\\POS003\storeman\Office\XF025003\','@HOST'),
('014','004','Terminal 004','\\POS004\storeman\Office\XF014005\','@HOST'),
('014','901','Server','@HOST','@HOST');
'@
$legacy = @(Get_Tax_Legacy_Lanes -Text $ter -StoreNumber '014')
if ($legacy.Count -ne 2 -or $legacy[0].IniPath -ne '\\POS001\storeman\Office\System.ini') { throw 'Legacy TER mapping failed' }
$ini = "[TAX1]`r`nRate=6.5`r`nByLine=1`r`n[TAX2]`r`nRate=9`r`n"
$updated = Edit_Tax_Legacy_Ini -Text $ini -Set -Value '7'
if ($updated.Value -ne '6.5' -or $updated.Text -cne $ini.Replace('Rate=6.5', 'Rate=7')) { throw 'Legacy TAX1 edit changed unrelated data' }
$restored = Edit_Tax_Legacy_Ini -Text $updated.Text -Set -Value $updated.Value
if ($restored.Text -cne $ini) { throw 'Legacy TAX1 restoration failed' }
$missing = $ini.Replace("Rate=6.5`r`n", '')
$added = Edit_Tax_Legacy_Ini -Text $missing -Set -Value '8'
if ($null -ne $added.Value -or (Edit_Tax_Legacy_Ini -Text $added.Text).Value -ne '8') { throw 'Legacy missing Rate insertion failed' }
if ((Edit_Tax_Legacy_Ini -Text $added.Text -Set -Value $null).Text -cne $missing) { throw 'Legacy missing Rate restoration failed' }
$rejected = $false
try { $null = Edit_Tax_Legacy_Ini -Text ($ini + '[TAX1]') -Set -Value '8' } catch { $rejected = $true }
if (-not $rejected) { throw 'Duplicate legacy section accepted' }
# Verify the sales and receiving mappings from the supplied System.ini.
. (Join-Path $src 'Get_Tax_Legacy_Field.ps1')
$expectedKeys = @{ F3062='Rate'; F3063='Start'; F3064='Round'; F3066='VAT'; F3067='AddOn'; F3068='TlzTxb'; F3069='TlzTax' }
foreach ($id in @(1,2,3,4,5,6,7,11,12,13,14,15,16))
{
	$section = if ($id -le 7) { 'TAX' + $id } else { 'RECTAX' + ($id - 10) }
	foreach ($field in $expectedKeys.Keys)
	{
		$m = Get_Tax_Legacy_Field -Id ([string]$id) -Field $field
		if ($m.Section -ne $section -or $m.Key -ne $expectedKeys[$field]) { throw 'Legacy field mapping failed' }
	}
}
foreach ($field in @('F3061','F3065','F3070'))
{
	$rejected = $false
	try { $null = Get_Tax_Legacy_Field -Id '1' -Field $field } catch { $rejected = $true }
	if (-not $rejected) { throw 'Unverified legacy field accepted' }
}
$fixture = @'
[SMS]
Name=Test
[TAX1]
Rate=5
VAT=0
NonCyclicBreakPoint=7,11,12
[TAX2]
Rate=8.5
Round=0.005
[RECTAX1]
Rate=5
AddOn=
[RECTAX2]
VAT=
Rate=
[CLIENT]
Rate=99
'@
$fixture = $fixture -replace '\r?\n', ([Environment]::NewLine)
$changes = @(
	@{ Id='1'; Field='F3062'; Value='6.5' },
	@{ Id='2'; Field='F3064'; Value='0.01' },
	@{ Id='11'; Field='F3067'; Value='2' },
	@{ Id='12'; Field='F3062'; Value='0' }
)
$modified = $fixture
$snapshot = @()
foreach ($c in $changes)
{
	$m = Get_Tax_Legacy_Field -Id $c.Id -Field $c.Field
	$r = Edit_Tax_Legacy_Ini -Text $modified -Section $m.Section -Key $m.Key -Set -Value $c.Value
	$snapshot += [pscustomobject]@{ Section=$m.Section; Key=$m.Key; Original=$r.Value }
	$modified = $r.Text
	if ((Edit_Tax_Legacy_Ini -Text $modified -Section $m.Section -Key $m.Key).Value -cne $c.Value) { throw 'Multi-tax INI edit failed' }
}
if (-not $modified.Contains('NonCyclicBreakPoint=7,11,12') -or -not $modified.Contains('Rate=99')) { throw 'Unrelated INI values were modified' }
foreach ($r in $snapshot) { $modified = (Edit_Tax_Legacy_Ini -Text $modified -Section $r.Section -Key $r.Key -Set -Value $r.Original).Text }
if ($modified -cne $fixture) { throw 'Multi-tax original restoration failed' }
# Legacy-only source and full worker: no SQL connection or master load required.
. (Join-Path $src 'Get_Tax_Legacy_Data.ps1')
. (Join-Path $src 'Invoke_Tax_Legacy_Lane.ps1')
. (Join-Path $src 'Invoke_Tax_Deployment_Job.ps1')
$legacyData = Get_Tax_Legacy_Data -Text $fixture
if ($legacyData.Rows.Count -ne 4 -or $legacyData.Rows[1].F3062 -ne '8.5' -or $legacyData.Rows[3].F3060 -ne 12) { throw 'Legacy source preview failed' }
$root = Join-Path $env:TEMP ('tbs-tax-legacy-' + [guid]::NewGuid().ToString('N'))
try
{
	$null = New-Item -Path (Join-Path $root 'Jobs') -ItemType Directory -Force
	$iniPath = Join-Path $root 'System.ini'
	$encoding = [System.Text.Encoding]::GetEncoding(28591)
	[System.IO.File]::WriteAllBytes($iniPath, $encoding.GetBytes($fixture))
	$jobPath = Join-Path $root 'Jobs\legacy.xml'
	$target = [pscustomobject]@{ Name='Legacy local'; Store='014'; IsSource=$true; ConnectionString=''; LoadPath=''; LocalIni=$true; OfficePath=$root; IniPath=$iniPath; Lane='901'; State='Pending'; Original=@(); LastError='' }
	$plan = [pscustomobject]@{ Id='legacy'; StartUtc=[datetime]::UtcNow.AddMinutes(-1); EndUtc=[datetime]::UtcNow.AddHours(1); RestoreMode='Original'; Status='Pending'; Targets=@($target); Changes=@([pscustomobject]@{Id='1';Field='F3062';Expected='5';Value='6';Later='5'}, [pscustomobject]@{Id='12';Field='F3062';Expected='';Value='7';Later=''}) }
	Save_Tax_Deployment_State -Path $jobPath -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $jobPath
	if ($plan.Targets[0].State -ne 'Activated') { throw ('Legacy-only activation failed: ' + $plan.Targets[0].LastError) }
	$after = Get_Tax_Legacy_Data -Text ($encoding.GetString([System.IO.File]::ReadAllBytes($iniPath)))
	if ($after.Rows[0].F3062 -ne '6' -or $after.Rows[3].F3062 -ne '7') { throw 'Legacy-only activation content failed' }
	$plan.EndUtc = [datetime]::UtcNow.AddSeconds(-1)
	Save_Tax_Deployment_State -Path $jobPath -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $jobPath
	if ($plan.Status -ne 'Completed' -or $plan.Targets[0].State -ne 'Done') { throw ('Legacy-only follow-up failed: ' + $plan.Targets[0].LastError) }
	if ($encoding.GetString([System.IO.File]::ReadAllBytes($iniPath)) -cne $fixture) { throw 'Legacy-only follow-up did not restore original file' }
	if (@(Get-ChildItem -Path (Join-Path $root 'Backups') -Filter '*.ini' -File -Recurse).Count -ne 2) { throw 'Legacy-only backups missing' }
}
finally { Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue }
# Independent Host schedules: two different stores may overlap without a Host write.
. (Join-Path $src 'New_Tax_Store_Snapshot.ps1')
. (Join-Path $src 'New_Tax_Store_Payload.ps1')
. (Join-Path $src 'Get_Tax_Deployment_Conflict.ps1')
$old = [pscustomobject]@{ Id='existing'; Status='Pending'; Targets=@([pscustomobject]@{Store='999';IsSource=$true},[pscustomobject]@{Store='014';IsSource=$false}) }
$other = [pscustomobject]@{Store='025';IsSource=$false}
if (Get_Tax_Deployment_Conflict -Targets @($other) -Existing $old -Role Host) { throw 'Unrelated store blocked by existing job' }
if (-not (Get_Tax_Deployment_Conflict -Targets @([pscustomobject]@{Store='014';IsSource=$false}) -Existing $old -Role Host)) { throw 'Duplicate store reservation not blocked' }
$hostConflict = Get_Tax_Deployment_Conflict -Targets @([pscustomobject]@{Store='999';IsSource=$true}) -Existing $old -Role Host
if ($hostConflict -notmatch 'leave Update Host SQL and master load unchecked') { throw 'Shared Host reservation or corrective guidance missing' }
$storeConflict = Get_Tax_Deployment_Conflict -Targets @([pscustomobject]@{Store='014';IsSource=$false}) -Existing $old -Role Host
if ($storeConflict -notmatch '^Store 014 is reserved') { throw 'Specific store reservation not identified' }
# Source-level guard: default selected-store mode must not implicitly select Host.
$managerText = [System.IO.File]::ReadAllText((Join-Path $src 'Show_Tax_Deployment_Manager.ps1'))
if (-not $managerText.Contains('if ($legacyOnly -or $role -eq ''Host'') { $lanes.Checked = $true }') -or -not $managerText.Contains('$includeHost.Checked = $false') -or -not $managerText.Contains('-not $lanes.Checked -and -not $includeHost.Checked')) { throw 'Explicit Host destination defaults missing' }
$baselineRow = [pscustomobject]@{ F3060=1; F253=[datetime]'2026-12-08T04:12:00'; F3061='Tax 1'; F3062=[decimal]17; F3063=[decimal]0.1; F3064=[decimal]0.005; F3065=$null; F3066=$true; F3067=0; F3068=21; F3069=22; F3070=23 }
$baseline = [pscustomobject]@{ Rows=@($baselineRow); Types=@{F3062=[decimal]} }
$snapA = New_Tax_Store_Snapshot -Data $baseline -Changes @([pscustomobject]@{Id='1';Field='F3062';Value='18';Later='17'}) -Template $template -RestoreMode Original
$snapB = New_Tax_Store_Snapshot -Data $baseline -Changes @([pscustomobject]@{Id='1';Field='F3062';Value='19';Later='16'}) -Template $template -RestoreMode Custom
$root = Join-Path $env:TEMP ('tbs-tax-multi-' + [guid]::NewGuid().ToString('N'))
try
{
	$null = New-Item -Path (Join-Path $root 'Jobs') -ItemType Directory -Force
	foreach ($store in @('014','025'))
	{
		$folder = Join-Path $root ('XF' + $store + '901')
		$null = New-Item -Path $folder -ItemType Directory
		$target = [pscustomobject]@{ Name="Store $store"; Store=$store; IsSource=$false; ConnectionString=''; LoadPath=''; QueuePath=(Join-Path $folder 'Tax_Det_Load.sql'); State='Pending'; Original=@(); LastError='' }
		$snapshot = if ($store -eq '014') { $snapA } else { $snapB }
		$restore = if ($store -eq '014') { 'Original' } else { 'Custom' }
		$plan = [pscustomobject]@{ Id=$store; StartUtc=[datetime]::UtcNow.AddMinutes(-1); EndUtc=[datetime]::UtcNow.AddHours(1); RestoreMode=$restore; Status='Pending'; Targets=@($target); Changes=@(); IndependentSms=$snapshot; SmsPayload=''; SmsPayloadPhase=''; SmsActivationPayload='' }
		Save_Tax_Deployment_State -Path (Join-Path $root "Jobs\$store.xml") -State $plan
	}
	Invoke_Tax_Deployment_Job -Root $root
	$a = Import-Clixml -LiteralPath (Join-Path $root 'Jobs\014.xml')
	$b = Import-Clixml -LiteralPath (Join-Path $root 'Jobs\025.xml')
	if ($a.Targets[0].State -ne 'ActivationQueued' -or $b.Targets[0].State -ne 'ActivationQueued') { throw 'Both independent stores must activate in one worker pass' }
	if (-not ([System.IO.File]::ReadAllText($a.Targets[0].QueuePath).Contains("'Tax 1',18,")) -or -not ([System.IO.File]::ReadAllText($b.Targets[0].QueuePath).Contains("'Tax 1',19,"))) { throw 'Independent activation payloads crossed' }
	$a.EndUtc = [datetime]::UtcNow.AddSeconds(-1)
	Save_Tax_Deployment_State -Path (Join-Path $root 'Jobs\014.xml') -State $a
	Invoke_Tax_Deployment_Job -Root $root
	$a = Import-Clixml -LiteralPath (Join-Path $root 'Jobs\014.xml')
	$b = Import-Clixml -LiteralPath (Join-Path $root 'Jobs\025.xml')
	if ($a.Status -ne 'QueuedUnverified' -or $b.Targets[0].State -ne 'ActivationQueued') { throw 'Independent follow-up disturbed another store' }
	if (-not ([System.IO.File]::ReadAllText($a.Targets[0].QueuePath).Contains("'Tax 1',17,")) -or -not ([System.IO.File]::ReadAllText($b.Targets[0].QueuePath).Contains("'Tax 1',19,"))) { throw 'Independent original payload failed' }
	$b.EndUtc = [datetime]::UtcNow.AddSeconds(-1)
	Save_Tax_Deployment_State -Path (Join-Path $root 'Jobs\025.xml') -State $b
	Invoke_Tax_Deployment_Job -Root $root
	$b = Import-Clixml -LiteralPath (Join-Path $root 'Jobs\025.xml')
	if ($b.Status -ne 'QueuedUnverified' -or -not ([System.IO.File]::ReadAllText($b.Targets[0].QueuePath).Contains("'Tax 1',16,"))) { throw 'Independent custom follow-up failed' }
	foreach ($p in @($a,$b))
	{
		if ([System.IO.File]::GetAttributes($p.Targets[0].QueuePath) -band [System.IO.FileAttributes]::Archive) { throw 'Independent follow-up archive bit was not cleared' }
	}
	if ($baselineRow.F3062 -ne 17) { throw 'Independent payload changed its source baseline' }
}
finally { Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue }
# Edits keep the job ID and audit backup, and reject a stale revision.
. (Join-Path $src 'Get_Tax_Deployment_Edit_Mode.ps1')
. (Join-Path $src 'Save_Tax_Deployment_Edit.ps1')
. (Join-Path $src 'Update_Tax_Active_Followup.ps1')
$editRoot = Join-Path $env:TEMP ('tbs-tax-edit-' + [guid]::NewGuid().ToString('N'))
try
{
	$null = New-Item -Path (Join-Path $editRoot 'Jobs') -ItemType Directory -Force
	$path = Join-Path $editRoot 'Jobs\edit.xml'
	$target = [pscustomobject]@{Store='014';State='Pending';Original=@();IniPath=''}
	$plan = [pscustomobject]@{Id='edit';Status='Pending';StartUtc=[datetime]::UtcNow.AddHours(1);EndUtc=[datetime]::UtcNow.AddHours(2);RestoreMode='Original';Targets=@($target);Changes=@([pscustomobject]@{Id='1';Field='F3062';Value='18';Later='17'});SmsPayload='';SmsActivationPayload='';SmsPayloadPhase=''}
	Save_Tax_Deployment_State -Path $path -State $plan
	$hash = (Get-FileHash -LiteralPath $path).Hash
	if ((Get_Tax_Deployment_Edit_Mode $plan) -ne 'Full') { throw 'Untouched deployment must be fully editable' }
	$plan.StartUtc = $plan.StartUtc.AddMinutes(10)
	$plan.Targets[0].Store = '025'
	$plan.Changes[0].Value = '19'
	Save_Tax_Deployment_Edit -Path $path -ExpectedHash $hash -Plan $plan -EditMode Full -Root $editRoot
	$saved = Import-Clixml -LiteralPath $path
	if ($saved.Id -ne 'edit' -or $saved.StartUtc -ne $plan.StartUtc -or $saved.Targets[0].Store -ne '025' -or $saved.Changes[0].Value -ne '19') { throw 'Full schedule edit not persisted' }
	$rejected = $false
	try { Save_Tax_Deployment_Edit -Path $path -ExpectedHash $hash -Plan $plan -EditMode Full -Root $editRoot } catch { $rejected = $true }
	if (-not $rejected) { throw 'Stale edit accepted' }
	$plan.StartUtc = [datetime]::UtcNow.AddMinutes(-1)
	$target.State = 'Captured'
	if ((Get_Tax_Deployment_Edit_Mode $plan) -ne 'ReadOnly') { throw 'Partially applied job editable' }
	$target.State = 'Activated'
	$target.Original = @([pscustomobject]@{Id='1';Field='F3062';Before=[decimal]17;After=[decimal]19;Later=[decimal]17})
	Save_Tax_Deployment_State -Path $path -State $plan
	$hash = (Get-FileHash -LiteralPath $path).Hash
	$updated = Update_Tax_Active_Followup -Plan (Import-Clixml -LiteralPath $path) -Mode Custom -EndUtc ([datetime]::UtcNow.AddHours(3)) -Values @{'1/F3062'='16'} -Types @{}
	Save_Tax_Deployment_Edit -Path $path -ExpectedHash $hash -Plan $updated -EditMode FollowUp -Root $editRoot
	$updated = Import-Clixml -LiteralPath $path
	if ($updated.Targets[0].Original[0].Before -ne 17 -or $updated.Targets[0].Original[0].After -ne 19 -or $updated.Targets[0].Original[0].Later -ne 16) { throw 'Active follow-up damaged original snapshot' }
	if (@(Get-ChildItem -Path (Join-Path $editRoot 'Backups') -Filter '*.xml' -Recurse -File).Count -ne 2) { throw 'Schedule audit revisions missing' }
	$updated = Update_Tax_Active_Followup -Plan $updated -Mode None -EndUtc ([datetime]::UtcNow) -Values @{} -Types @{}
	if ($updated.Status -ne 'Completed' -or $updated.EndUtc -or $updated.Targets[0].State -ne 'Done') { throw 'Remove follow-up failed' }
}
finally { Remove-Item -LiteralPath $editRoot -Recurse -Force -ErrorAction SilentlyContinue }
# Exercise every GUI schedule option, including deliberately populated disabled controls.
$now = [datetime]::UtcNow
foreach ($mode in 0..3)
{
	foreach ($followChoice in 0..1)
	{
		$schedule = New_Tax_Deployment_Schedule -Mode $mode -Start $now.AddHours(1) -End $now.AddHours(2) -FollowupMode $followChoice -NowUtc $now
		if (($mode -in @(0,2)) -and $schedule.StartUtc -ne $now) { throw 'Immediate activation time was not honored' }
		if (($mode -in @(1,3)) -and $schedule.StartUtc -ne $now.AddHours(1)) { throw 'Scheduled activation time was not honored' }
		$summary = (Get_Tax_Deployment_Preview -Schedule $schedule -Targets @([pscustomobject]@{Name='Test'}) -Changes @([pscustomobject]@{Id='1';Field='F3062';Expected='17';Value='18';Later='16'}) -Fields @{F3062='Rate'}) -join ' '
		if ($mode -lt 2)
		{
			if ($schedule.RestoreMode -ne 'None' -or $null -ne $schedule.EndUtc -or (Test_Tax_Deployment_Followup $schedule)) { throw 'One-time schedule contains a follow-up' }
			if ($summary -notmatch 'no follow-up scheduled' -or $summary -match 'follow-up:|restore original|\[16\]') { throw 'One-time preview incorrectly displays follow-up values' }
			if ((Get_Tax_Deployment_Phase $schedule $now.AddDays(3)) -ne 'Activate') { throw 'One-time job changes phase after disabled end date' }
		}
		else
		{
			$expected = if ($followChoice -eq 0) { 'Original' } else { 'Custom' }
			if ($schedule.RestoreMode -ne $expected -or $schedule.EndUtc -ne $now.AddHours(2) -or (Get_Tax_Deployment_Phase $schedule $now.AddHours(3)) -ne $expected) { throw 'Follow-up schedule failed' }
		}
	}
}
# The real worker must complete a legacy one-time deployment, with no later restoration.
$root = Join-Path $env:TEMP ('tbs-tax-once-' + [guid]::NewGuid().ToString('N'))
try
{
	$null = New-Item -Path (Join-Path $root 'Jobs') -ItemType Directory -Force
	$iniPath = Join-Path $root 'System.ini'
	$encoding = [System.Text.Encoding]::GetEncoding(28591)
	[System.IO.File]::WriteAllBytes($iniPath, $encoding.GetBytes($fixture))
	$jobPath = Join-Path $root 'Jobs\once.xml'
	$target = [pscustomobject]@{ Name='Legacy local'; Store='014'; IsSource=$true; ConnectionString=''; LoadPath=''; LocalIni=$true; OfficePath=$root; IniPath=$iniPath; Lane='901'; State='Pending'; Original=@(); LastError='' }
	$plan = [pscustomobject]@{ Id='once'; StartUtc=[datetime]::UtcNow.AddMinutes(-1); EndUtc=[datetime]::UtcNow.AddDays(1); RestoreMode='None'; Status='Pending'; Targets=@($target); Changes=@([pscustomobject]@{Id='1';Field='F3062';Expected='5';Value='6';Later=$null}); SmsPayload=''; SmsPayloadPhase=''; SmsActivationPayload='' }
	# Deliberately simulate a stale end date in an older one-time job.
	Save_Tax_Deployment_State -Path $jobPath -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $jobPath
	if ($plan.Status -ne 'Completed' -or $plan.Targets[0].State -ne 'Done' -or $null -ne $plan.EndUtc) { throw ('One-time legacy job did not finish: ' + $plan.Targets[0].LastError) }
	$hash = (Get-FileHash -LiteralPath $iniPath).Hash
	Invoke_Tax_Deployment_Job -Root $root
	if ((Get-FileHash -LiteralPath $iniPath).Hash -ne $hash -or (Get_Tax_Legacy_Data -Text ($encoding.GetString([System.IO.File]::ReadAllBytes($iniPath)))).Rows[0].F3062 -ne '6') { throw 'One-time legacy job repeated or restored' }
}
finally { Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue }

# Stop/cancel retains the original journal, releases the reservation and protects restorations.
. (Join-Path $src 'Get_Tax_Deployment_Stop_Mode.ps1')
$root = Join-Path $env:TEMP ('tbs-tax-stop-' + [guid]::NewGuid().ToString('N'))
try
{
	$null = New-Item -Path (Join-Path $root 'Jobs') -ItemType Directory -Force
	$path = Join-Path $root 'Jobs\cancel.xml'
	$target = [pscustomobject]@{Store='014';State='Pending';Original=@();IsSource=$true}
	$plan = [pscustomobject]@{Id='cancel';Status='Pending';StartUtc=$now.AddHours(1);EndUtc=$now.AddHours(2);RestoreMode='Original';Targets=@($target);SmsPayload='';SmsActivationPayload='';SmsPayloadPhase=''}
	Save_Tax_Deployment_State -Path $path -State $plan
	if ((Get_Tax_Deployment_Stop_Mode $plan) -ne 'Cancel') { throw 'Untouched plan cannot be cancelled' }
	$plan.Status = 'Cancelled'
	Save_Tax_Deployment_Edit -Path $path -ExpectedHash (Get-FileHash -LiteralPath $path).Hash -Plan $plan -EditMode Cancel -Root $root
	if ((Import-Clixml -LiteralPath $path).Status -ne 'Cancelled' -or (Get_Tax_Deployment_Conflict -Targets @($target) -Existing $plan -Role Store)) { throw 'Cancelled plan still reserves store' }
	$plan.Status = 'Pending'
	$target.State = 'Activated'
	if ((Get_Tax_Deployment_Stop_Mode $plan) -ne 'Blocked') { throw 'Active restoration can be abandoned' }
	$plan.RestoreMode = 'None'
	$plan.EndUtc = $null
	$target.State = 'Captured'
	$target.Original = @([pscustomobject]@{Before='17';After='18'})
	Save_Tax_Deployment_State -Path $path -State $plan
	if ((Get_Tax_Deployment_Stop_Mode $plan) -ne 'Stop') { throw 'One-time partially applied plan cannot be resolved' }
	$plan.Status = 'Stopped'
	Save_Tax_Deployment_Edit -Path $path -ExpectedHash (Get-FileHash -LiteralPath $path).Hash -Plan $plan -EditMode Stop -Root $root
	$saved = Import-Clixml -LiteralPath $path
	if ($saved.Status -ne 'Stopped' -or $saved.Targets[0].Original[0].Before -ne '17' -or (Get_Tax_Deployment_Conflict -Targets @($target) -Existing $saved -Role Store)) { throw 'Stopped job lost journal or reservation' }
	if (@(Get-ChildItem -Path (Join-Path $root 'Backups') -Filter '*.xml' -Recurse -File).Count -ne 2) { throw 'Cancellation audit backup missing' }
}
finally { Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue }
# Repeated probes: deterministic cadence, expiration, optional single attempt and fresh follow-up.
. (Join-Path $src 'New_Tax_Probe_Policy.ps1')
. (Join-Path $src 'Get_Tax_Probe_Decision.ps1')
. (Join-Path $src 'Get_Tax_Probe_Pending_Targets.ps1')
. (Join-Path $src 'Reset_Tax_Probe_Window.ps1')
. (Join-Path $src 'New_Tax_Hidden_Launcher.ps1')
$now = [datetime]::UtcNow
$policy = New_Tax_Probe_Policy
if (-not $policy.ProbeEnabled -or $policy.ProbeIntervalMinutes -ne 5 -or $policy.ProbeDurationMinutes -ne 360) { throw 'Default probe policy is not 5 minutes / 6 hours' }
if ((Get_Tax_Probe_Decision -Plan $policy -Phase Activate -NowUtc $now) -ne 'Run' -or $policy.ProbeAttempts -ne 1) { throw 'First probe missing' }
if ((Get_Tax_Probe_Decision -Plan $policy -Phase Activate -NowUtc $now.AddMinutes(4)) -ne 'Wait') { throw 'Probe ran before cadence' }
if ((Get_Tax_Probe_Decision -Plan $policy -Phase Activate -NowUtc $now.AddMinutes(5)) -ne 'Run' -or $policy.ProbeAttempts -ne 2) { throw 'Second probe missing' }
if ((Get_Tax_Probe_Decision -Plan $policy -Phase Activate -NowUtc $now.AddHours(6)) -ne 'Run') { throw 'Final eligible probe missing' }
if ((Get_Tax_Probe_Decision -Plan $policy -Phase Activate -NowUtc $now.AddHours(6).AddSeconds(1)) -ne 'Expired') { throw 'Probe window did not expire' }
if ((Get_Tax_Probe_Decision -Plan $policy -Phase Original -NowUtc $now.AddHours(7)) -ne 'Run' -or $policy.ProbeAttempts -ne 1) { throw 'Follow-up did not receive a fresh probe window' }
$policy = New_Tax_Probe_Policy -Enabled $false
if ((Get_Tax_Probe_Decision -Plan $policy -Phase Activate -NowUtc $now) -ne 'Run' -or (Get_Tax_Probe_Decision -Plan $policy -Phase Activate -NowUtc $now.AddMinutes(5)) -ne 'Expired') { throw 'Disabled probes did not permit exactly one attempt' }
$rejected = $false
try { $null = New_Tax_Probe_Policy -IntervalMinutes 60 -DurationHours 0.25 } catch { $rejected = $true }
if (-not $rejected) { throw 'Invalid cadence accepted' }
$probeTargets = [pscustomobject]@{Targets=@([pscustomobject]@{State='Pending'},[pscustomobject]@{State='Activated'},[pscustomobject]@{State='ActivationQueued'},[pscustomobject]@{State='Conflict'},[pscustomobject]@{State='Done'})}
if (@(Get_Tax_Probe_Pending_Targets -Plan $probeTargets -Phase Activate).Count -ne 1 -or @(Get_Tax_Probe_Pending_Targets -Plan $probeTargets -Phase Original).Count -ne 3) { throw 'Probe destination filtering failed' }

# Real worker with a temporarily unavailable legacy source: no early retry, then recovery.
$root = Join-Path $env:TEMP ('tbs-tax-probe-' + [guid]::NewGuid().ToString('N'))
try
{
	$null = New-Item -Path (Join-Path $root 'Jobs') -ItemType Directory -Force
	$iniPath = Join-Path $root 'System.ini'
	$encoding = [System.Text.Encoding]::GetEncoding(28591)
	$jobPath = Join-Path $root 'Jobs\probe.xml'
	$target = [pscustomobject]@{ Name='Legacy local'; Store='014'; IsSource=$true; ConnectionString=''; LoadPath=''; LocalIni=$true; OfficePath=$root; IniPath=$iniPath; Lane='901'; State='Pending'; Original=@(); LastError='' }
	$plan = [pscustomobject]@{ Id='probe'; StartUtc=[datetime]::UtcNow.AddMinutes(-1); EndUtc=$null; RestoreMode='None'; Status='Pending'; Targets=@($target); Changes=@([pscustomobject]@{Id='1';Field='F3062';Expected='5';Value='6';Later=$null}); SmsPayload=''; SmsPayloadPhase=''; SmsActivationPayload=''; ProbeEnabled=$true; ProbeIntervalMinutes=5; ProbeDurationMinutes=360 }
	Save_Tax_Deployment_State -Path $jobPath -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $jobPath
	if ($plan.Status -ne 'Pending' -or $plan.ProbeAttempts -ne 1 -or -not $plan.Targets[0].LastError) { throw 'Unavailable legacy destination not retained for retry' }
	[System.IO.File]::WriteAllBytes($iniPath, $encoding.GetBytes($fixture))
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $jobPath
	if ($plan.ProbeAttempts -ne 1 -or (Get_Tax_Legacy_Data -Text ($encoding.GetString([System.IO.File]::ReadAllBytes($iniPath)))).Rows[0].F3062 -ne '5') { throw 'Worker retried before cadence' }
	$plan.ProbeNextUtc = [datetime]::UtcNow.AddSeconds(-1)
	Save_Tax_Deployment_State -Path $jobPath -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $jobPath
	if ($plan.Status -ne 'Completed' -or $plan.ProbeAttempts -ne 2 -or (Get_Tax_Legacy_Data -Text ($encoding.GetString([System.IO.File]::ReadAllBytes($iniPath)))).Rows[0].F3062 -ne '6') { throw 'Returning legacy destination was not updated and verified' }
	$hash = (Get-FileHash -LiteralPath $iniPath).Hash
	Invoke_Tax_Deployment_Job -Root $root
	if ((Get-FileHash -LiteralPath $iniPath).Hash -ne $hash) { throw 'Verified destination was rewritten' }

	# An expired one-time job stops, retains the error and can be explicitly retried.
	$plan.Status = 'Pending'
	$plan.Targets[0].State = 'Pending'
	$plan.Targets[0].Original = @()
	$plan.Targets[0].LastError = 'Offline'
	$plan.ProbeDeadlineUtc = [datetime]::UtcNow.AddSeconds(-1)
	Save_Tax_Deployment_State -Path $jobPath -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $jobPath
	if ($plan.Status -ne 'Attention' -or -not $plan.ProbeExhausted -or $plan.Targets[0].LastError -ne 'Offline') { throw 'Expired probe did not stop safely' }
	if (-not (Reset_Tax_Probe_Window -Plan $plan) -or $plan.Status -ne 'Pending' -or $plan.ProbeExhausted -or $plan.ProbeAttempts -ne 0) { throw 'Explicit probe retry did not reset window' }
	$plan.Targets[0].State = 'Conflict'
	if (Reset_Tax_Probe_Window -Plan $plan) { throw 'Manual retry bypassed conflict protection' }

	# Test actual windowless launcher with a harmless child, not a registered production task.
	$launcher = New_Tax_Hidden_Launcher -Root $root
	$child = Join-Path $root 'Hidden_Test.ps1'
	$sentinel = Join-Path $root 'Hidden_Test.ok'
	[System.IO.File]::WriteAllText($child, "[System.IO.File]::WriteAllText((Join-Path " + '$PSScriptRoot' + " 'Hidden_Test.ok'), 'ok'); exit 23", [System.Text.Encoding]::ASCII)
	$wscript = Join-Path $env:SystemRoot 'System32\wscript.exe'
	$power = Join-Path $PSHOME 'powershell.exe'
	$process = Start-Process -FilePath $wscript -ArgumentList ('//B //Nologo "' + $launcher + '" "' + $power + '" "' + $child + '"') -Wait -PassThru
	try
	{
		if ($process.ExitCode -ne 23 -or -not [System.IO.File]::Exists($sentinel)) { throw 'Hidden launcher failed to run child and return its exit code' }
	}
	finally { $process.Dispose() }
}
finally { Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue }

# Native follow-up must preempt the activation cadence, even with an unavailable target.
$root = Join-Path $env:TEMP ('tbs-tax-probe-phase-' + [guid]::NewGuid().ToString('N'))
try
{
	$null = New-Item -Path (Join-Path $root 'Jobs') -ItemType Directory -Force
	$folderA = Join-Path $root 'XF014901'
	$folderB = Join-Path $root 'XF025901'
	$null = New-Item -Path $folderA -ItemType Directory
	$targets = @(
		[pscustomobject]@{Name='Store 014';Store='014';IsSource=$false;ConnectionString='';LoadPath='';QueuePath=(Join-Path $folderA 'Tax_Det_Load.sql');State='Pending';Original=@();LastError=''},
		[pscustomobject]@{Name='Store 025';Store='025';IsSource=$false;ConnectionString='';LoadPath='';QueuePath=(Join-Path $folderB 'Tax_Det_Load.sql');State='Pending';Original=@();LastError=''}
	)
	$plan = [pscustomobject]@{ Id='probephase'; StartUtc=[datetime]::UtcNow.AddMinutes(-1); EndUtc=[datetime]::UtcNow.AddHours(1); RestoreMode='Original'; Status='Pending'; Targets=$targets; Changes=@(); IndependentSms=$snapA; SmsPayload=''; SmsPayloadPhase=''; SmsActivationPayload=''; ProbeEnabled=$true; ProbeIntervalMinutes=5; ProbeDurationMinutes=360 }
	$path = Join-Path $root 'Jobs\phase.xml'
	Save_Tax_Deployment_State -Path $path -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $path
	if ($plan.Targets[0].State -ne 'ActivationQueued' -or $plan.Targets[1].State -ne 'Pending' -or $plan.ProbeAttempts -ne 1) { throw 'Native partial activation probe failed' }
	# Simulate the follow-up becoming due before the next activation probe.
	$plan.EndUtc = [datetime]::UtcNow.AddSeconds(-1)
	$plan.ProbeNextUtc = [datetime]::UtcNow.AddHours(1)
	$null = New-Item -Path $folderB -ItemType Directory
	Save_Tax_Deployment_State -Path $path -State $plan
	Invoke_Tax_Deployment_Job -Root $root
	$plan = Import-Clixml -LiteralPath $path
	if ($plan.Status -ne 'QueuedUnverified' -or $plan.ProbePhase -ne 'Original' -or $plan.ProbeAttempts -ne 1) { throw 'Follow-up did not preempt activation probe window' }
	foreach ($target in $plan.Targets)
	{
		if (-not ([System.IO.File]::ReadAllText($target.QueuePath).Contains("'Tax 1',17,")) -or ([System.IO.File]::GetAttributes($target.QueuePath) -band [System.IO.FileAttributes]::Archive)) { throw 'Follow-up payload or archive attribute failed' }
	}
}
finally { Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue }
# The active status panel must match the manager and never advertise closed work.
. (Join-Path $src 'Get_Tax_Deployment_Display_Lines.ps1')
$displayPlan = [pscustomobject]@{
	Id='display'; Status='Pending'; StartUtc=[datetime]::UtcNow.AddHours(1)
	EndUtc=[datetime]::UtcNow.AddHours(2); RestoreMode='Original'; ProbeEnabled=$true
	ProbeIntervalMinutes=5; ProbeDurationMinutes=360
	Targets=@([pscustomobject]@{Name='Lane 001';State='Pending';LastError=''})
}
$activeText = @(Get_Tax_Deployment_Display_Lines -Plan $displayPlan) -join ' '
if ($activeText -notmatch 'Activation:' -or $activeText -notmatch 'Follow-up:' -or $activeText -notmatch 'Lane 001: Pending') { throw 'Active deployment details missing' }
foreach ($state in @('Cancelled','Stopped','Completed','QueuedUnverified'))
{
	$displayPlan.Status = $state
	if (@(Get_Tax_Deployment_Display_Lines -Plan $displayPlan).Count) { throw "Closed deployment visible in active view: $state" }
	$historyText = @(Get_Tax_Deployment_Display_Lines -Plan $displayPlan -IncludeHistory) -join ' '
	if ($historyText -notmatch 'History only - no further execution' -or $historyText -match 'Follow-up:|Probes:|Next eligible probe') { throw "Closed schedule advertised future execution: $state" }
	if ($state -eq 'Cancelled' -and ($historyText -notmatch 'Lane 001: Cancelled - not executed' -or $historyText -match 'Lane 001: Pending')) { throw 'Cancelled lane still displayed as pending' }
	if ($state -eq 'Stopped' -and $historyText -notmatch 'Stopped - no further attempts') { throw 'Stopped lane status misleading' }
}
$displayPlan.Status = 'Attention'
if (-not @(Get_Tax_Deployment_Display_Lines -Plan $displayPlan).Count) { throw 'Attention deployment hidden from active view' }
if ($displayPlan.Targets[0].State -ne 'Pending') { throw 'Display logic modified the saved target state' }
Write-Host 'Tax deployment tests passed'
