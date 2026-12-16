# ===================================================================================================
# Stage SMS payload in the existing XF folder, then publish with archive cleared.
# Never overwrite unrelated pending files. A follow-up can replace its exact earlier activation.
# An identical retry does not rearm a file already marked processed by SMS.
# ===================================================================================================
function Publish_Tax_Sms_File
{
	param ([string]$Path, [string]$Content, [string]$BackupDirectory, [string]$PreviousContent)
	$ErrorActionPreference = 'Stop'
	$folder = Split-Path -Parent $Path
	if (-not [System.IO.Directory]::Exists($folder) -or (Split-Path -Leaf $Path) -ine 'Tax_Det_Load.sql') { throw 'Invalid SMS outbound destination.' }
	$stage = Join-Path $folder ('.TBS_Tax_' + [guid]::NewGuid().ToString('N') + '.tmp')
	try
	{
		Write_Sms_File -Path $stage -Content $Content
		$expected = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($stage))
		$previousBytes = ''
		if ($PreviousContent)
		{
			# Match the exact normalized bytes written by Write_Sms_File.
			$previousText = [regex]::Replace($PreviousContent, '\r?\n', [Environment]::NewLine)
			if (-not $previousText.EndsWith([Environment]::NewLine)) { $previousText += [Environment]::NewLine }
			$previousBytes = [Convert]::ToBase64String([System.Text.Encoding]::GetEncoding(1252).GetBytes($previousText))
		}
		if ([System.IO.File]::Exists($Path))
		{
			$old = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($Path))
			if ($old -ceq $expected) { return 'AlreadyPublished' }
			$ownActivation = ($previousBytes -and $old -ceq $previousBytes)
			if (-not $ownActivation -and -not ([System.IO.File]::GetAttributes($Path) -band [System.IO.FileAttributes]::Archive)) { throw "Different unarchived TAX_DET load pending: $Path" }
			$null = New-Item -Path $BackupDirectory -ItemType Directory -Force
			$backup = Join-Path $BackupDirectory ('Previous_XF_Load_' + [guid]::NewGuid().ToString('N') + '.sql')
			[System.IO.File]::Copy($Path, $backup, $false)
			# Recheck the pending file before replacing it.
			if ((-not $ownActivation -and -not ([System.IO.File]::GetAttributes($Path) -band [System.IO.FileAttributes]::Archive)) -or [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($Path)) -cne $old) { throw 'Outbound file changed; retry.' }
			# Windows PowerShell 5.1 converts a null string argument to an empty path.
			# File.Replace needs a legal backup filename on the destination volume.
			# Keep the durable copy above and use a same-directory temporary swap backup.
			$swapBackup = $stage + '.bak'
			[System.IO.File]::Replace($stage, $Path, $swapBackup)
			# The durable backup already exists; this temporary copy is no longer needed.
			if ([System.IO.File]::Exists($swapBackup)) { [System.IO.File]::Delete($swapBackup) }
		}
		else
		{
			[System.IO.File]::Move($stage, $Path)
		}

		# Windows/SMB can set Archive during Move or Replace, even when the staged file
		# was already normalized. Clear Archive on the actual deployed XF file LAST.
		# Preserve other attributes rather than changing unrelated file flags.
		$attributes = [int][System.IO.File]::GetAttributes($Path)
		$attributes = $attributes -band (-bnot [int][System.IO.FileAttributes]::Archive)
		if ($attributes -eq 0) { $attributes = [int][System.IO.FileAttributes]::Normal }
		[System.IO.File]::SetAttributes($Path, [System.IO.FileAttributes]$attributes)

		# A deployment is not reported as published if the destination is still archived.
		if ([System.IO.File]::GetAttributes($Path) -band [System.IO.FileAttributes]::Archive)
		{
			throw "Archive bit could not be cleared on deployed SMS file: $Path"
		}
		return 'Published'
	}
	finally { if ([System.IO.File]::Exists($stage)) { [System.IO.File]::Delete($stage) } }
}
