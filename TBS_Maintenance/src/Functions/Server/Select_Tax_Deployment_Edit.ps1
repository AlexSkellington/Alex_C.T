# ===================================================================================================
# FUNCTION: Select_Tax_Deployment_Edit
# Select a saved pending deployment by destination, date and edit eligibility.
# ===================================================================================================

function Select_Tax_Deployment_Edit
{
	param ([string]$Jobs, [string]$Root)
	$entries = @()
	if (Test-Path -LiteralPath $Jobs)
	{
		foreach ($file in @(Get-ChildItem -LiteralPath $Jobs -Filter '*.xml' -File | Sort-Object LastWriteTime -Descending))
		{
			try
			{
				$hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
				$p = Import-Clixml -LiteralPath $file.FullName
				if ((Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash -ne $hash) { continue }
				if ($p.Status -notin @('Pending','Attention')) { continue }
				$entries += [pscustomobject]@{ Path=$file.FullName; Hash=$hash; Plan=$p; EditMode=(Get_Tax_Deployment_Edit_Mode -Plan $p) }
			}
			catch { Write_Log "Cannot read tax job $($file.Name): $($_.Exception.Message)" 'yellow' }
		}
	}
	if (-not $entries.Count)
	{
		[void][System.Windows.Forms.MessageBox]::Show('No pending deployments found.', 'Edit scheduled deployment', 'OK', 'Information')
		return
	}
	$form = New-Object System.Windows.Forms.Form
	$form.Text = 'Manage tax deployments'
	$form.StartPosition = 'CenterScreen'
	$form.ClientSize = [System.Drawing.Size]::new(1020, 600)
	$grid = New-Object System.Windows.Forms.DataGridView
	$grid.SetBounds(12, 12, 996, 255)
	$grid.ReadOnly = $true
	$grid.AllowUserToAddRows = $false
	$grid.AllowUserToDeleteRows = $false
	$grid.MultiSelect = $false
	$grid.SelectionMode = 'FullRowSelect'
	$grid.RowHeadersVisible = $false
	$grid.AutoSizeColumnsMode = 'Fill'
	foreach ($title in @('Deployment ID','Destinations','Activation (local)','Follow-up (local)','Status','Editable')) { [void]$grid.Columns.Add($title, $title) }
	foreach ($entry in $entries)
	{
		$p = $entry.Plan
		$end = if (Test_Tax_Deployment_Followup -Plan $p) { ([datetime]$p.EndUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss') } else { 'None' }
		$i = $grid.Rows.Add([object[]]@($p.Id, ($p.Targets.Name -join ', '), ([datetime]$p.StartUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'), $end, $p.Status, $entry.EditMode))
		$grid.Rows[$i].Tag = $entry
	}
	$form.Controls.Add($grid)
	$details = New-Object System.Windows.Forms.TextBox
	$details.SetBounds(12, 280, 996, 245)
	$details.Multiline = $true
	$details.ReadOnly = $true
	$details.ScrollBars = 'Both'
	$details.WordWrap = $false
	$form.Controls.Add($details)
	$showDetails = {
		$lines = @()
		if ($grid.SelectedRows.Count)
		{
			$p = $grid.SelectedRows[0].Tag.Plan
			$lines += "Deployment: $($p.Id) | $($p.Status)"
			if (-not (Test_Tax_Deployment_Followup -Plan $p)) { $lines += 'One-time deployment; no follow-up.' }
			if ($p.PSObject.Properties['ProbeEnabled'])
			{
				$probeText = if ($p.ProbeEnabled) { "every $($p.ProbeIntervalMinutes) minute(s), for $($p.ProbeDurationMinutes / 60) hour(s) per phase" } else { 'disabled (one attempt per phase)' }
				$lines += "Probes: $probeText"
				if ($p.ProbePhase)
				{
					$lines += "  Phase: $($p.ProbePhase) | Attempts: $($p.ProbeAttempts)"
					if ($p.ProbeDeadlineUtc) { $lines += "  Window ends: $(([datetime]$p.ProbeDeadlineUtc).ToLocalTime())" }
					if ($p.ProbeExhausted) { $lines += '  Window ended; unresolved destinations require review or manual retry.' }
					elseif ($p.ProbeNextUtc -and $p.ProbeEnabled) { $lines += "  Next eligible probe: $(([datetime]$p.ProbeNextUtc).ToLocalTime())" }
				}
			}
			else { $lines += 'Probes: older schedule (previous retry behavior).' }
			foreach ($t in $p.Targets) { $lines += "$($t.Name): $($t.State)"; if ($t.LastError) { $lines += "  Error: $($t.LastError)" } }
		}
		try
		{
			$task = Get-ScheduledTask -TaskName 'TBS Tax Deployment Manager' -ErrorAction Stop
			$info = Get-ScheduledTaskInfo -TaskName $task.TaskName -ErrorAction Stop
			$lines += '', "Worker: $($task.State) | Last run: $($info.LastRunTime) | Last result: $($info.LastTaskResult)", "Next run: $($info.NextRunTime) | Account: $($task.Principal.UserId)"
		}
		catch { $lines += '', "Worker status unavailable: $($_.Exception.Message)" }
		$details.Lines = [string[]]$lines
	}
	$grid.Add_SelectionChanged({ & $showDetails })
	$ok = New-Object System.Windows.Forms.Button
	$ok.Text = 'Edit selected'
	$ok.DialogResult = 'OK'
	$ok.SetBounds(690, 548, 150, 34)
	$form.AcceptButton = $ok
	$form.Controls.Add($ok)
	$cancel = New-Object System.Windows.Forms.Button
	$cancel.Text = 'Cancel'
	$cancel.DialogResult = 'Cancel'
	$cancel.SetBounds(850, 548, 150, 34)
	$form.CancelButton = $cancel
	$form.Controls.Add($cancel)
	$retry = New-Object System.Windows.Forms.Button
	$retry.Text = 'Retry due work'
	$retry.DialogResult = 'Retry'
	$retry.SetBounds(12, 548, 160, 34)
	$form.Controls.Add($retry)
	$stop = New-Object System.Windows.Forms.Button
	$stop.Text = 'Cancel / stop selected'
	$stop.DialogResult = 'Abort'
	$stop.SetBounds(184, 548, 220, 34)
	$form.Controls.Add($stop)
	$runNow = New-Object System.Windows.Forms.Button
	$runNow.Text = 'Deploy now (rebaseline)'
	$runNow.SetBounds(416, 548, 262, 34)
	$runNow.Add_Click({ $script:TaxDeployRunNow = $true; $form.Close() })
	$form.Controls.Add($runNow)
	& $showDetails
	try
	{
		if ($Apply_Modern_Popup_Style) { & $Apply_Modern_Popup_Style $form }
		$script:TaxDeployRunNow = $false
		$result = $form.ShowDialog()
		if ($script:TaxDeployRunNow) { $result = 'RunNow' }
		if ($result -notin @('OK','Retry','Abort','RunNow') -or -not $grid.SelectedRows.Count) { return }
		$selected = $grid.SelectedRows[0].Tag
		if ($result -eq 'Abort')
		{
			$action = Get_Tax_Deployment_Stop_Mode -Plan $selected.Plan
			if ($action -eq 'Blocked')
			{
				[void][System.Windows.Forms.MessageBox]::Show('This temporary deployment may already have applied changes. Its restoration cannot be abandoned. Retry due work or edit the remaining follow-up if activation is complete.', 'Restoration protected', 'OK', 'Warning')
				return
			}
			$warning = if ($action -eq 'Cancel') { 'Cancel this untouched deployment? No tax changes have been recorded; the existing journal will be preserved.' } else { 'Stop ALL remaining work for this one-time deployment? Changes may already have been applied or files queued. This does not undo or recall them. Confirm only after verifying the affected destinations. A journal backup will be kept.' }
			if ([System.Windows.Forms.MessageBox]::Show($warning,'Confirm deployment cancellation','YesNo','Warning') -ne 'Yes') { return }
			$lock = [System.IO.File]::Open((Join-Path $Root 'queue.lock'),'OpenOrCreate','ReadWrite','None')
			try
			{
				$current = Import-Clixml -LiteralPath $selected.Path
				$current.Status = if ($action -eq 'Cancel') { 'Cancelled' } else { 'Stopped' }
				$current | Add-Member -NotePropertyName StoppedUtc -NotePropertyValue ([datetime]::UtcNow) -Force
				Save_Tax_Deployment_Edit -Path $selected.Path -ExpectedHash $selected.Hash -Plan $current -EditMode $action -Root $Root
				Write_Log "Tax deployment $($current.Id) $($current.Status). Journal retained; reservation released." 'green'
			}
			finally { $lock.Dispose() }
			return
		}
		if ($result -eq 'Retry')
		{
			if ([System.Windows.Forms.MessageBox]::Show('Refresh the hidden scheduled worker and retry due work? The selected deployment receives a fresh retry window if it has unresolved due destinations. Conflicts are never overwritten. Future schedules will not run early.','Retry due work','YesNo','Question') -ne 'Yes') { return }
			$lock = [System.IO.File]::Open((Join-Path $Root 'queue.lock'),'OpenOrCreate','ReadWrite','None')
			try
			{
				# Existing Host jobs are SYSTEM-based; a Store Server can have only
				# one pending job and uses the appropriate legacy or SQL account.
				$current = Import-Clixml -LiteralPath $selected.Path
				$reopened = Reset_Tax_Probe_Window -Plan $current
				$activeTargets = @()
				foreach ($file in @(Get-ChildItem -LiteralPath $Jobs -Filter '*.xml' -File))
				{
					$existing = if ($file.FullName -ieq $selected.Path) { $current } else { Import-Clixml -LiteralPath $file.FullName }
					if ($existing.Status -eq 'Pending') { $activeTargets += @($existing.Targets) }
				}
				if (-not $activeTargets.Count) { throw 'No retryable pending work remains. Review conflicting or completed destinations.' }
				Register_Tax_Deployment_Worker -Root $Root -Targets $activeTargets
				if ($reopened)
				{
					Save_Tax_Deployment_State -Path $selected.Path -State $current
					Write_Log "Tax deployment $($current.Id) retry window restarted." 'green'
				}
			}
			finally { $lock.Dispose() }
			Start-ScheduledTask -TaskName 'TBS Tax Deployment Manager' -ErrorAction Stop
			Write_Log 'Tax deployment worker refreshed and requested to run. Check history for results.' 'green'
			return
		}
		if ($result -eq 'RunNow')
		{
			$warning = 'Deploy now re-reads the CURRENT live tax values, adopts them as this deployment''s baseline (clearing a stale-preview conflict) and makes the job due immediately; the hidden worker is refreshed and started. Unresolved destinations are retried. Continue?'
			if ([System.Windows.Forms.MessageBox]::Show($warning,'Deploy now','YesNo','Question') -ne 'Yes') { return }
			$lock = [System.IO.File]::Open((Join-Path $Root 'queue.lock'),'OpenOrCreate','ReadWrite','None')
			try
			{
				$current = Import-Clixml -LiteralPath $selected.Path
				if ($current.Status -notin @('Pending','Attention')) { throw 'Only pending or attention deployments can run now.' }
				$current | Add-Member -NotePropertyName Rebaseline -NotePropertyValue $true -Force
				$current.Status = 'Pending'
				$current | Add-Member -NotePropertyName ProbeExhausted -NotePropertyValue $false -Force
				$current | Add-Member -NotePropertyName ProbePhase -NotePropertyValue '' -Force
				$current | Add-Member -NotePropertyName ProbeNextUtc -NotePropertyValue $null -Force
				$current | Add-Member -NotePropertyName ProbeDeadlineUtc -NotePropertyValue $null -Force
				if ([datetime]$current.StartUtc -gt ([datetime]::UtcNow.AddMinutes(-1))) { $current.StartUtc = ([datetime]::UtcNow.AddMinutes(-1)) }
				foreach ($t in $current.Targets)
				{
					if ($t.State -eq 'Conflict')
					{
						$t.State = 'Pending'
						$t.LastError = 'Re-queued by Deploy now; expected values will be rebaselined against live TAX_DET.'
					}
				}
				$activeTargets = @()
				foreach ($file in @(Get-ChildItem -LiteralPath $Jobs -Filter '*.xml' -File))
				{
					$existing = if ($file.FullName -ieq $selected.Path) { $current } else { Import-Clixml -LiteralPath $file.FullName }
					if ($existing.Status -eq 'Pending') { $activeTargets += @($existing.Targets) }
				}
				Register_Tax_Deployment_Worker -Root $Root -Targets $activeTargets
				Save_Tax_Deployment_State -Path $selected.Path -State $current
				Write_Log "Tax deployment $($current.Id) set to run now with a live-value rebaseline." 'green'
			}
			finally { $lock.Dispose() }
			Start-ScheduledTask -TaskName 'TBS Tax Deployment Manager' -ErrorAction Stop
			Write_Log 'Tax deployment worker refreshed and requested to run. Check history for results.' 'green'
			return
		}
		if ($selected.EditMode -eq 'ReadOnly')
		{
			[void][System.Windows.Forms.MessageBox]::Show('This deployment is partially applied or needs attention. Editing is blocked to preserve its recovery data.', 'Deployment needs review', 'OK', 'Warning')
			return
		}
		return $selected
	}
	finally { $form.Dispose() }
}
