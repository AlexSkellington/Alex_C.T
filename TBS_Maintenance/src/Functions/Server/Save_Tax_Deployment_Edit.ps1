# ===================================================================================================
# FUNCTION: Save_Tax_Deployment_Edit
# Atomically replace the exact reviewed revision, preserving a backup. Caller holds queue.lock.
# ===================================================================================================

function Save_Tax_Deployment_Edit
{
	param ([string]$Path, [string]$ExpectedHash, $Plan, [ValidateSet('Full','FollowUp','Cancel','Stop')][string]$EditMode, [string]$Root)
	if ((Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash -ne $ExpectedHash) { throw 'Deployment changed while editing. Reopen it; no edits were saved.' }
	$current = Import-Clixml -LiteralPath $Path
	$eligible = if ($EditMode -in @('Cancel','Stop')) { Get_Tax_Deployment_Stop_Mode -Plan $current } else { Get_Tax_Deployment_Edit_Mode -Plan $current }
	if ($current.Id -ne $Plan.Id -or $eligible -ne $EditMode) { throw 'Deployment is no longer eligible for this action.' }
	$history = Join-Path (Join-Path (Join-Path $Root 'Backups') $Plan.Id) 'Schedule_Revisions'
	$null = New-Item -Path $history -ItemType Directory -Force
	[System.IO.File]::Copy($Path, (Join-Path $history ((Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N') + '.xml')), $false)
	$Plan | Add-Member -NotePropertyName LastEditedUtc -NotePropertyValue ([datetime]::UtcNow) -Force
	Save_Tax_Deployment_State -Path $Path -State $Plan
}
