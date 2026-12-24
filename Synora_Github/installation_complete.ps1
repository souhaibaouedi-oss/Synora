param(
    [Parameter(Mandatory = $true)]
    [string]$AppPath,

    [Parameter(Mandatory = $true)]
    [string]$IconPath
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $AppPath -PathType Leaf)) {
    throw "Synora executable not found: $AppPath"
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:launchSynora = $false

$form = New-Object System.Windows.Forms.Form
$form.Text = "Synora - Installation"
$form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
$form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.MaximizeBox = $false
$form.MinimizeBox = $false
$form.ShowInTaskbar = $false
$form.ClientSize = New-Object System.Drawing.Size(440, 180)

$icon = $null
if (Test-Path -LiteralPath $IconPath -PathType Leaf) {
    $icon = New-Object System.Drawing.Icon($IconPath)
    $form.Icon = $icon
}

$picture = New-Object System.Windows.Forms.PictureBox
$picture.Location = New-Object System.Drawing.Point(20, 22)
$picture.Size = New-Object System.Drawing.Size(48, 48)
$picture.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::StretchImage
if ($null -ne $icon) {
    $picture.Image = $icon.ToBitmap()
}
$form.Controls.Add($picture)

$title = New-Object System.Windows.Forms.Label
$title.Location = New-Object System.Drawing.Point(82, 22)
$title.Size = New-Object System.Drawing.Size(338, 26)
$title.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$title.Text = "Installation completed successfully!"
$form.Controls.Add($title)

$message = New-Object System.Windows.Forms.Label
$message.Location = New-Object System.Drawing.Point(82, 52)
$message.Size = New-Object System.Drawing.Size(338, 44)
$message.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$message.Text = "A Synora launcher has been created on your desktop."
$form.Controls.Add($message)

$launchButton = New-Object System.Windows.Forms.Button
$launchButton.Text = "Launch Synora"
$launchButton.Size = New-Object System.Drawing.Size(110, 30)
$launchButton.Location = New-Object System.Drawing.Point(196, 130)
$launchButton.Add_Click({
    $script:launchSynora = $true
    $form.Close()
})
$form.Controls.Add($launchButton)

$closeButton = New-Object System.Windows.Forms.Button
$closeButton.Text = "Close"
$closeButton.Size = New-Object System.Drawing.Size(110, 30)
$closeButton.Location = New-Object System.Drawing.Point(318, 130)
$closeButton.Add_Click({
    $script:launchSynora = $false
    $form.Close()
})
$form.Controls.Add($closeButton)

$form.AcceptButton = $launchButton
$form.CancelButton = $closeButton

try {
    [void]$form.ShowDialog()
}
finally {
    $form.Dispose()
    if ($null -ne $icon) {
        $icon.Dispose()
    }
}

if ($script:launchSynora) {
    try {
        Start-Process -FilePath $AppPath -WorkingDirectory (Split-Path -Parent $AppPath)
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Synora could not be launched: $($_.Exception.Message)",
            "Synora",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        exit 1
    }
}
