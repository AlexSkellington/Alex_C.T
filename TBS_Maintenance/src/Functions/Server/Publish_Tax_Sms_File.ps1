# ===================================================================================================
# Stage SMS payload in the existing XF folder, then publish with archive cleared.
# Never overwrite a different pending file. Back up archived previous payloads.
# An identical retry does not rearm a file already marked processed by SMS.
# ===================================================================================================
function Publish_Tax_Sms_File
{
	param ([string]$Path, [string]$Content, [string]$BackupDirectory)
	$ErrorActionPreference = 'Stop'
	$folder = Split-Path -Parent $Path
	if (-not [System.IO.Directory]::Exists($folder) -or (Split-Path -Leaf $Path) -ine 'Tax_Det_Load.sql') { throw 'Invalid SMS outbound destination.' }
	$stage = Join-Path $folder ('.TBS_Tax_' + [guid]::NewGuid().ToString('N') + '.tmp')
	try
	{
		Write_Sms_File -Path $stage -Content $Content
		$expected = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($stage))
		if ([System.IO.File]::Exists($Path))
		{
			$old = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($Path))
			if ($old -ceq $expected) { return 'AlreadyPublished' }
			if (-not ([System.IO.File]::GetAttributes($Path) -band [System.IO.FileAttributes]::Archive)) { throw "Different unarchived TAX_DET load pending: $Path" }
			$null = New-Item -Path $BackupDirectory -ItemType Directory -Force
			$backup = Join-Path $BackupDirectory ('Previous_XF_Load_' + [guid]::NewGuid().ToString('N') + '.sql')
			[System.IO.File]::Copy($Path, $backup, $false)
			# Recheck the pending file before replacing it.
			if (-not ([System.IO.File]::GetAttributes($Path) -band [System.IO.FileAttributes]::Archive) -or [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($Path)) -cne $old) { throw 'Outbound file changed; retry.' }
			[System.IO.File]::Replace($stage, $Path, $null)
			if ([System.IO.File]::Exists($Path)) { [System.IO.File]::SetAttributes($Path, [System.IO.FileAttributes]::Normal) }
		}
		else
		{
			# Same-directory rename preserves the staged file's cleared archive bit.
			[System.IO.File]::Move($stage, $Path)
		}
		return 'Published'
	}
	finally { if ([System.IO.File]::Exists($stage)) { [System.IO.File]::Delete($stage) } }
}
