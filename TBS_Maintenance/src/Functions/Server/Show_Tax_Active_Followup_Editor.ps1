# ===================================================================================================
# FUNCTION: Show_Tax_Active_Followup_Editor
# Edit a fully activated job's future restoration without replacing its snapshots.
# ===================================================================================================

function Show_Tax_Active_Followup_Editor
{
	param ($Selection, [string]$Root, $Types)
	$plan = $Selection.Plan
	$form = New-Object System.Windows.Forms.Form
	$form.Text = 'Edit remaining follow-up - ' + $plan.Id
	$form.StartPosition = 'CenterScreen'
	$form.ClientSize = [System.Drawing.Size]::new(840, 493)
	$label = New-Object System.Windows.Forms.Label
	$label.Text = 'Activation is already applied or queued. Original values and destinations are protected.'
	$label.SetBounds(12, 12, 810, 35)
	$form.Controls.Add($label)
	$mode = New-Object System.Windows.Forms.ComboBox
	$mode.DropDownStyle = 'DropDownList'
	$mode.Items.AddRange(@('Restore original values','Apply custom follow-up','Remove follow-up (keep activation)'))
	$mode.SelectedIndex = if ($plan.RestoreMode -eq 'Custom') { 1 } else { 0 }
	$mode.SetBounds(12, 52, 390, 30)
	$form.Controls.Add($mode)
	$end = New-Object System.Windows.Forms.DateTimePicker
	$end.Format = 'Custom'
	$end.CustomFormat = 'yyyy-MM-dd HH:mm:ss'
	$end.Value = ([datetime]$plan.EndUtc).ToLocalTime()
	$end.SetBounds(418, 52, 400, 30)
	$form.Controls.Add($end)
	$grid = New-Object System.Windows.Forms.DataGridView
	$grid.SetBounds(12, 95, 806, 295)
	$grid.AllowUserToAddRows = $false
	$grid.AllowUserToDeleteRows = $false
	$grid.RowHeadersVisible = $false
	$grid.AutoSizeColumnsMode = 'Fill'
	foreach ($column in @('Tax ID','Field','Activation','Custom follow-up')) { [void]$grid.Columns.Add($column,$column) }
	foreach ($i in 0..2) { $grid.Columns[$i].ReadOnly = $true }
	foreach ($change in $plan.Changes) { [void]$grid.Rows.Add([object[]]@($change.Id,$change.Field,$change.Value,$change.Later)) }
	$form.Controls.Add($grid)
	$probeControls = New_Tax_Probe_Controls -Form $form -X 12 -Y 400 -Plan $plan
	$sync = { $grid.ReadOnly = ($mode.SelectedIndex -ne 1); $end.Enabled = ($mode.SelectedIndex -ne 2) }
	$mode.Add_SelectedIndexChanged({ & $sync })
	& $sync
	$ok = New-Object System.Windows.Forms.Button
	$ok.Text = 'Save follow-up'
	$ok.DialogResult = 'OK'
	$ok.SetBounds(488, 443, 160, 34)
	$form.Controls.Add($ok)
	$cancel = New-Object System.Windows.Forms.Button
	$cancel.Text = 'Cancel'
	$cancel.DialogResult = 'Cancel'
	$cancel.SetBounds(658, 443, 160, 34)
	$form.CancelButton = $cancel
	$form.Controls.Add($cancel)
	$lock = $null
	try
	{
		if ($Apply_Modern_Popup_Style) { & $Apply_Modern_Popup_Style $form }
		if ($form.ShowDialog() -ne 'OK') { return }
		[void]$grid.EndEdit()
		$values = @{}
		foreach ($row in $grid.Rows) { $values[([string]$row.Cells[0].Value + '/' + [string]$row.Cells[1].Value)] = [string]$row.Cells[3].Value }
		$choice = @('Original','Custom','None')[$mode.SelectedIndex]
		$policy = New_Tax_Probe_Policy -Enabled $probeControls.Enabled.Checked -IntervalMinutes ([int]$probeControls.Interval.Value) -DurationHours $probeControls.Hours.Value
		$confirm = if ($choice -eq 'None') { 'Remove restoration permanently and keep the applied tax values? This does not undo activation.' } else { 'Save the revised follow-up date and values for this deployment?' }
		if ([System.Windows.Forms.MessageBox]::Show($confirm,'Confirm schedule edit','YesNo','Warning') -ne 'Yes') { return }
		$lock = [System.IO.File]::Open((Join-Path $Root 'queue.lock'),'OpenOrCreate','ReadWrite','None')
		if ((Get-FileHash -LiteralPath $Selection.Path -Algorithm SHA256).Hash -ne $Selection.Hash) { throw 'Deployment changed while editing. Reopen it.' }
		$updated = Update_Tax_Active_Followup -Plan (Import-Clixml -LiteralPath $Selection.Path) -Mode $choice -EndUtc $end.Value.ToUniversalTime() -Values $values -Types $Types
		# Only the future phase receives this policy; activation history is unchanged.
		if ($choice -ne 'None')
		{
			foreach ($property in $policy.PSObject.Properties) { $updated | Add-Member -NotePropertyName $property.Name -NotePropertyValue $property.Value -Force }
		}
		Save_Tax_Deployment_Edit -Path $Selection.Path -ExpectedHash $Selection.Hash -Plan $updated -EditMode FollowUp -Root $Root
		Write_Log "Tax deployment $($plan.Id) follow-up updated." 'green'
	}
	finally
	{
		if ($lock) { $lock.Dispose() }
		$form.Dispose()
	}
}
