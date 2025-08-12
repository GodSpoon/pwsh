Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Create the main form
$form = New-Object System.Windows.Forms.Form
$form.Text = "Office File Converter - 4EOS"
$form.Size = New-Object System.Drawing.Size(600, 700)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedSingle"
$form.MaximizeBox = $false
$form.BackColor = [System.Drawing.Color]::White

# Try to load the logo
try {
    $logoUrl = "https://raw.githubusercontent.com/GodSpoon/spoonrip_branding/refs/heads/master/4eos/4eosLogoSQTP.png"
    $webClient = New-Object System.Net.WebClient
    $logoBytes = $webClient.DownloadData($logoUrl)
    $logoStream = New-Object System.IO.MemoryStream($logoBytes)
    $logoImage = [System.Drawing.Image]::FromStream($logoStream)
    
    # Logo PictureBox
    $logoPictureBox = New-Object System.Windows.Forms.PictureBox
    $logoPictureBox.Image = $logoImage
    $logoPictureBox.SizeMode = "Zoom"
    $logoPictureBox.Size = New-Object System.Drawing.Size(150, 150)
    $logoPictureBox.Location = New-Object System.Drawing.Point(225, 10)
    $form.Controls.Add($logoPictureBox)
    $logoHeight = 170
} catch {
    # If logo fails to load, create a text label instead
    $logoLabel = New-Object System.Windows.Forms.Label
    $logoLabel.Text = "4EOS Office Converter"
    $logoLabel.Font = New-Object System.Drawing.Font("Arial", 16, [System.Drawing.FontStyle]::Bold)
    $logoLabel.ForeColor = [System.Drawing.Color]::DarkBlue
    $logoLabel.AutoSize = $true
    $logoLabel.Location = New-Object System.Drawing.Point(200, 20)
    $form.Controls.Add($logoLabel)
    $logoHeight = 60
}

# Directory selection
$dirLabel = New-Object System.Windows.Forms.Label
$dirLabel.Text = "Select Directory:"
$dirLabel.Location = New-Object System.Drawing.Point(20, $logoHeight)
$dirLabel.Size = New-Object System.Drawing.Size(100, 20)
$form.Controls.Add($dirLabel)

$dirTextBox = New-Object System.Windows.Forms.TextBox
$dirTextBox.Location = New-Object System.Drawing.Point(20, ($logoHeight + 25))
$dirTextBox.Size = New-Object System.Drawing.Size(450, 20)
$dirTextBox.Text = "C:\"
$form.Controls.Add($dirTextBox)

$browseButton = New-Object System.Windows.Forms.Button
$browseButton.Text = "Browse"
$browseButton.Location = New-Object System.Drawing.Point(480, ($logoHeight + 23))
$browseButton.Size = New-Object System.Drawing.Size(80, 25)
$form.Controls.Add($browseButton)

# Dry run checkbox
$dryRunCheckBox = New-Object System.Windows.Forms.CheckBox
$dryRunCheckBox.Text = "Dry Run (Preview only - no actual conversion)"
$dryRunCheckBox.Location = New-Object System.Drawing.Point(20, ($logoHeight + 60))
$dryRunCheckBox.Size = New-Object System.Drawing.Size(350, 20)
$dryRunCheckBox.Checked = $true
$form.Controls.Add($dryRunCheckBox)

# File type checkboxes
$docCheckBox = New-Object System.Windows.Forms.CheckBox
$docCheckBox.Text = "Convert .doc to .docx files"
$docCheckBox.Location = New-Object System.Drawing.Point(20, ($logoHeight + 90))
$docCheckBox.Size = New-Object System.Drawing.Size(200, 20)
$docCheckBox.Checked = $true
$form.Controls.Add($docCheckBox)

$xlsCheckBox = New-Object System.Windows.Forms.CheckBox
$xlsCheckBox.Text = "Convert .xls to .xlsx files"
$xlsCheckBox.Location = New-Object System.Drawing.Point(20, ($logoHeight + 115))
$xlsCheckBox.Size = New-Object System.Drawing.Size(200, 20)
$xlsCheckBox.Checked = $true
$form.Controls.Add($xlsCheckBox)

# Progress bar
$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(20, ($logoHeight + 150))
$progressBar.Size = New-Object System.Drawing.Size(540, 20)
$form.Controls.Add($progressBar)

# Status label
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = "Ready to convert files..."
$statusLabel.Location = New-Object System.Drawing.Point(20, ($logoHeight + 180))
$statusLabel.Size = New-Object System.Drawing.Size(540, 20)
$statusLabel.ForeColor = [System.Drawing.Color]::Blue
$form.Controls.Add($statusLabel)

# Results text box
$resultsTextBox = New-Object System.Windows.Forms.TextBox
$resultsTextBox.Multiline = $true
$resultsTextBox.ScrollBars = "Vertical"
$resultsTextBox.Location = New-Object System.Drawing.Point(20, ($logoHeight + 210))
$resultsTextBox.Size = New-Object System.Drawing.Size(540, 350)
$resultsTextBox.Font = New-Object System.Drawing.Font("Consolas", 9)
$resultsTextBox.ReadOnly = $true
$form.Controls.Add($resultsTextBox)

# Convert button
$convertButton = New-Object System.Windows.Forms.Button
$convertButton.Text = "Start Conversion"
$convertButton.Location = New-Object System.Drawing.Point(250, ($logoHeight + 580))
$convertButton.Size = New-Object System.Drawing.Size(120, 35)
$convertButton.BackColor = [System.Drawing.Color]::LightGreen
$convertButton.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($convertButton)

# Browse button event
$browseButton.Add_Click({
    $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
    $folderBrowser.Description = "Select the folder containing files to convert"
    $folderBrowser.SelectedPath = $dirTextBox.Text
    
    if ($folderBrowser.ShowDialog() -eq "OK") {
        $dirTextBox.Text = $folderBrowser.SelectedPath
    }
})

# Convert button event
$convertButton.Add_Click({
    $convertButton.Enabled = $false
    $resultsTextBox.Clear()
    $statusLabel.Text = "Scanning for files..."
    $form.Refresh()
    
    $folderPath = $dirTextBox.Text
    $isDryRun = $dryRunCheckBox.Checked
    $convertDoc = $docCheckBox.Checked
    $convertXls = $xlsCheckBox.Checked
    
    if (-not (Test-Path $folderPath)) {
        $resultsTextBox.Text = "ERROR: Directory does not exist: $folderPath"
        $statusLabel.Text = "Error - Invalid directory"
        $convertButton.Enabled = $true
        return
    }
    
    $allFiles = @()
    
    # Get files to convert
    if ($convertDoc) {
        $docFiles = Get-ChildItem -Path $folderPath -Filter "*.doc" -Recurse -ErrorAction SilentlyContinue
        $allFiles += $docFiles | ForEach-Object { @{File = $_; Type = "DOC"} }
    }
    
    if ($convertXls) {
        $xlsFiles = Get-ChildItem -Path $folderPath -Filter "*.xls" -Recurse -ErrorAction SilentlyContinue
        $allFiles += $xlsFiles | ForEach-Object { @{File = $_; Type = "XLS"} }
    }
    
    if ($allFiles.Count -eq 0) {
        $resultsTextBox.Text = "No files found to convert in the specified directory."
        $statusLabel.Text = "No files found"
        $convertButton.Enabled = $true
        return
    }
    
    $progressBar.Maximum = $allFiles.Count
    $progressBar.Value = 0
    
    $resultsTextBox.AppendText("=== CONVERSION REPORT ===`r`n")
    $resultsTextBox.AppendText("Directory: $folderPath`r`n")
    $resultsTextBox.AppendText("Mode: $(if($isDryRun){'DRY RUN (Preview)'}else{'LIVE CONVERSION'})`r`n")
    $resultsTextBox.AppendText("Files found: $($allFiles.Count)`r`n")
    $resultsTextBox.AppendText("`r`n")
    
    $word = $null
    $excel = $null
    $successCount = 0
    $errorCount = 0
    
    try {
        # Initialize applications if not dry run
        if (-not $isDryRun) {
            if ($convertDoc -and ($allFiles | Where-Object {$_.Type -eq "DOC"})) {
                try {
                    $word = New-Object -ComObject Word.Application
                    $word.Visible = $false
                    $word.DisplayAlerts = $false
                } catch {
                    $resultsTextBox.AppendText("ERROR: Could not start Microsoft Word. Please ensure it's installed.`r`n")
                    $convertButton.Enabled = $true
                    return
                }
            }
            
            if ($convertXls -and ($allFiles | Where-Object {$_.Type -eq "XLS"})) {
                try {
                    $excel = New-Object -ComObject Excel.Application
                    $excel.Visible = $false
                    $excel.DisplayAlerts = $false
                } catch {
                    $resultsTextBox.AppendText("ERROR: Could not start Microsoft Excel. Please ensure it's installed.`r`n")
                    $convertButton.Enabled = $true
                    return
                }
            }
        }
        
        # Process each file
        for ($i = 0; $i -lt $allFiles.Count; $i++) {
            $fileInfo = $allFiles[$i]
            $file = $fileInfo.File
            $fileType = $fileInfo.Type
            
            $statusLabel.Text = "Processing: $($file.Name)"
            $form.Refresh()
            
            $relativePath = $file.FullName.Substring($folderPath.Length + 1)
            
            if ($fileType -eq "DOC") {
                $newName = $file.FullName -replace '\.doc$', '.docx'
                $newFileName = $file.Name -replace '\.doc$', '.docx'
                
                $resultsTextBox.AppendText("[$($i+1)/$($allFiles.Count)] DOC: $relativePath")
                
                if ($isDryRun) {
                    $resultsTextBox.AppendText(" -> $newFileName (DRY RUN)`r`n")
                    $successCount++
                } else {
                    try {
                        if (Test-Path $newName) {
                            $resultsTextBox.AppendText(" -> SKIPPED (target exists)`r`n")
                        } else {
                            $doc = $word.Documents.Open($file.FullName)
                            $doc.SaveAs([ref]$newName, [ref]12)  # 12 = wdFormatXMLDocument (.docx)
                            $doc.Close()
                            $resultsTextBox.AppendText(" -> CONVERTED to $newFileName`r`n")
                            $successCount++
                        }
                    } catch {
                        $resultsTextBox.AppendText(" -> ERROR: $($_.Exception.Message)`r`n")
                        $errorCount++
                    }
                }
            }
            elseif ($fileType -eq "XLS") {
                $newName = $file.FullName + "x"
                $newFileName = $file.Name + "x"
                
                $resultsTextBox.AppendText("[$($i+1)/$($allFiles.Count)] XLS: $relativePath")
                
                if ($isDryRun) {
                    $resultsTextBox.AppendText(" -> $newFileName (DRY RUN)`r`n")
                    $successCount++
                } else {
                    try {
                        if (Test-Path $newName) {
                            $resultsTextBox.AppendText(" -> SKIPPED (target exists)`r`n")
                        } else {
                            $wb = $excel.Workbooks.Open($file.FullName)
                            $wb.SaveAs($newName, 51)  # 51 = xlOpenXMLWorkbook (.xlsx)
                            $wb.Close()
                            $resultsTextBox.AppendText(" -> CONVERTED to $newFileName`r`n")
                            $successCount++
                        }
                    } catch {
                        $resultsTextBox.AppendText(" -> ERROR: $($_.Exception.Message)`r`n")
                        $errorCount++
                    }
                }
            }
            
            $progressBar.Value = $i + 1
            $form.Refresh()
        }
        
    } finally {
        # Clean up COM objects
        if ($word) {
            try {
                $word.Quit()
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
            } catch { }
        }
        
        if ($excel) {
            try {
                $excel.Quit()
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
            } catch { }
        }
    }
    
    $resultsTextBox.AppendText("`r`n=== SUMMARY ===`r`n")
    $resultsTextBox.AppendText("Total files processed: $($allFiles.Count)`r`n")
    $resultsTextBox.AppendText("Successful: $successCount`r`n")
    $resultsTextBox.AppendText("Errors: $errorCount`r`n")
    $resultsTextBox.AppendText("Mode: $(if($isDryRun){'DRY RUN - No files were actually converted'}else{'LIVE CONVERSION - Files have been converted'})`r`n")
    
    if ($isDryRun) {
        $statusLabel.Text = "Dry run completed - $successCount files would be converted"
    } else {
        $statusLabel.Text = "Conversion completed - $successCount successful, $errorCount errors"
    }
    
    $convertButton.Enabled = $true
})

# Show the form
$form.ShowDialog() | Out-Null