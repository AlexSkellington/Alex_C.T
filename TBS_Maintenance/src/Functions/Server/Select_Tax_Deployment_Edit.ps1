# ===================================================================================================
# FUNCTION: Select_Tax_Deployment_Edit
# Select a saved pending deployment by destination, date and edit eligibility.
# ===================================================================================================

function Select_Tax_Deployment_Edit
{
	param ([string]$Jobs)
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
	$form.Text = 'Edit scheduled deployment'
	$form.StartPosition = 'CenterScreen'
	$form.ClientSize = [System.Drawing.Size]::new(940, 450)
	$grid = New-Object System.Windows.Forms.DataGridView
	$grid.SetBounds(12, 12, 916, 375)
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
		$end = if ($p.EndUtc) { ([datetime]$p.EndUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss') } else { 'None' }
		$i = $grid.Rows.Add([object[]]@($p.Id, ($p.Targets.Name -join ', '), ([datetime]$p.StartUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'), $end, $p.Status, $entry.EditMode))
		$grid.Rows[$i].Tag = $entry
	}
	$form.Controls.Add($grid)
	$ok = New-Object System.Windows.Forms.Button
	$ok.Text = 'Edit selected'
	$ok.DialogResult = 'OK'
	$ok.SetBounds(610, 400, 150, 34)
	$form.AcceptButton = $ok
	$form.Controls.Add($ok)
	$cancel = New-Object System.Windows.Forms.Button
	$cancel.Text = 'Cancel'
	$cancel.DialogResult = 'Cancel'
	$cancel.SetBounds(772, 400, 150, 34)
	$form.CancelButton = $cancel
	$form.Controls.Add($cancel)
	try
	{
		if ($Apply_Modern_Popup_Style) { & $Apply_Modern_Popup_Style $form }
		if ($form.ShowDialog() -ne 'OK' -or -not $grid.SelectedRows.Count) { return }
		$selected = $grid.SelectedRows[0].Tag
		if ($selected.EditMode -eq 'ReadOnly')
		{
			[void][System.Windows.Forms.MessageBox]::Show('This deployment is partially applied or needs attention. Editing is blocked to preserve its recovery data.', 'Deployment needs review', 'OK', 'Warning')
			return
		}
		return $selected
	}
	finally { $form.Dispose() }
}
