# ===================================================================================================
# FUNCTION: Save_Tax_Deployment_Edit
# Atomically replace the exact reviewed revision, preserving a backup. Caller holds queue.lock.
# ===================================================================================================

function Save_Tax_Deployment_Edit
{
	param ([string]$Path, [string]$ExpectedHash, $Plan, [ValidateSet('Full','FollowUp')][string]$EditMode, [string]$Root)
	if ((Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash -ne $ExpectedHash) { throw 'Deployment changed while editing. Reopen it; no edits were saved.' }
	$current = Import-Clixml -LiteralPath $Path
	if ($current.Id -ne $Plan.Id -or (Get_Tax_Deployment_Edit_Mode -Plan $current) -ne $EditMode) { throw 'Deployment is no longer editable in this mode.' }
	$history = Join-Path (Join-Path (Join-Path $Root 'Backups') $Plan.Id) 'Schedule_Revisions'
	$null = New-Item -Path $history -ItemType Directory -Force
	[System.IO.File]::Copy($Path, (Join-Path $history ((Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N') + '.xml')), $false)
	$Plan | Add-Member -NotePropertyName LastEditedUtc -NotePropertyValue ([datetime]::UtcNow) -Force
	Save_Tax_Deployment_State -Path $Path -State $Plan
}
