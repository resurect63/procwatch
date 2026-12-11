
# procwatch v2
# Windows PowerShell 5.1
# Read-only process and system inspection tool

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

$script:CpuHistory = @{}
$script:Rows = @()
$script:RefreshSeconds = 2

function Get-ProcessData {
    $now = Get-Date
    $items = @()

    foreach ($p in (Get-Process -ErrorAction SilentlyContinue)) {
        try {
            $cpu = 0.0
            $cpuTime = [double]$p.TotalProcessorTime.TotalSeconds

            if ($script:CpuHistory.ContainsKey($p.Id)) {
                $old = $script:CpuHistory[$p.Id]
                $elapsed = ($now - $old.Time).TotalSeconds
                if ($elapsed -gt 0) {
                    $cpu = (($cpuTime - $old.CPU) / $elapsed) * 100 /
                        [Environment]::ProcessorCount
                    if ($cpu -lt 0) { $cpu = 0 }
                }
            }

            $script:CpuHistory[$p.Id] = @{
                CPU = $cpuTime
                Time = $now
            }

            $parentId = "-"
            try {
                $procInfo = Get-CimInstance Win32_Process -Filter "ProcessId=$($p.Id)" -ErrorAction Stop
                if ($procInfo) { $parentId = [string]$procInfo.ParentProcessId }
            } catch {}

            $path = ""
            try { $path = $p.Path } catch {}

            $threads = 0
            try { $threads = $p.Threads.Count } catch {}

            $start = "-"
            try { $start = $p.StartTime.ToString("yyyy-MM-dd HH:mm:ss") } catch {}

            $items += [PSCustomObject]@{
                Name = $p.ProcessName
                PID = $p.Id
                ParentPID = $parentId
                CPU = [math]::Round($cpu, 1)
                RAM = [math]::Round($p.WorkingSet64 / 1MB, 1)
                Threads = $threads
                StartTime = $start
                Path = $path
            }
        } catch {}
    }

    return $items
}

function Add-Column {
    param($List, [string]$Name, [int]$Width)

    $column = New-Object System.Windows.Forms.ColumnHeader
    $column.Text = $Name
    $column.Width = $Width
    [void]$List.Columns.Add($column)
}

function New-List {
    $list = New-Object System.Windows.Forms.ListView
    $list.Dock = "Fill"
    $list.View = "Details"
    $list.FullRowSelect = $true
    $list.GridLines = $true
    $list.HideSelection = $false
    $list.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    return $list
}

function Add-ProcessRows {
    param($List, $Data, [string]$Filter = "", [bool]$TreeMode = $false)

    $List.BeginUpdate()
    $List.Items.Clear()

    $filtered = @($Data | Where-Object {
        $_.Name -like "*$Filter*" -or
        [string]$_.PID -like "*$Filter*" -or
        [string]$_.ParentPID -like "*$Filter*"
    })

    if ($TreeMode) {
        $byParent = @{}
        foreach ($item in $Data) {
            $key = [string]$item.ParentPID
            if (-not $byParent.ContainsKey($key)) {
                $byParent[$key] = New-Object System.Collections.ArrayList
            }
            [void]$byParent[$key].Add($item)
        }

        function Add-TreeNode {
            param($Node, [int]$Level, $List, $ByParent, $Filter)

            $matches = (
                $Node.Name -like "*$Filter*" -or
                [string]$Node.PID -like "*$Filter*" -or
                [string]$Node.ParentPID -like "*$Filter*"
            )

            if ($matches) {
                $indent = "  " * $Level
                $item = New-Object System.Windows.Forms.ListViewItem("$indent$($Node.Name)")
                [void]$item.SubItems.Add([string]$Node.PID)
                [void]$item.SubItems.Add([string]$Node.ParentPID)
                [void]$item.SubItems.Add([string]$Node.CPU)
                [void]$item.SubItems.Add([string]$Node.RAM)
                [void]$item.SubItems.Add([string]$Node.Threads)
                [void]$item.SubItems.Add([string]$Node.Path)
                $item.Tag = $Node
                [void]$List.Items.Add($item)
            }

            $childKey = [string]$Node.PID
            if ($ByParent.ContainsKey($childKey)) {
                foreach ($child in $ByParent[$childKey]) {
                    Add-TreeNode -Node $child -Level ($Level + 1) -List $List -ByParent $ByParent -Filter $Filter
                }
            }
        }

        $roots = @($Data | Where-Object {
            -not ($Data | Where-Object { $_.PID -eq [int]$_.ParentPID })
        })

        # Root processes are those whose parent is not present in the process list.
        $pidSet = @{}
        foreach ($p in $Data) { $pidSet[[string]$p.PID] = $true }

        $roots = @($Data | Where-Object {
            -not $pidSet.ContainsKey([string]$_.ParentPID)
        })

        foreach ($root in $roots) {
            Add-TreeNode -Node $root -Level 0 -List $List -ByParent $byParent -Filter $Filter
        }

        # Show any remaining entries, including orphaned/cyclic entries.
        $shown = @{}
        foreach ($entry in $List.Items) {
            if ($entry.Tag) { $shown[[string]$entry.Tag.PID] = $true }
        }
        foreach ($p in $Data) {
            if (-not $shown.ContainsKey([string]$p.PID)) {
                Add-TreeNode -Node $p -Level 0 -List $List -ByParent $byParent -Filter $Filter
            }
        }
    }
    else {
        foreach ($p in $filtered) {
            $item = New-Object System.Windows.Forms.ListViewItem($p.Name)
            [void]$item.SubItems.Add([string]$p.PID)
            [void]$item.SubItems.Add([string]$p.ParentPID)
            [void]$item.SubItems.Add([string]$p.CPU)
            [void]$item.SubItems.Add([string]$p.RAM)
            [void]$item.SubItems.Add([string]$p.Threads)
            [void]$item.SubItems.Add([string]$p.Path)
            $item.Tag = $p

            if ($p.CPU -ge 50) {
                $item.ForeColor = [Drawing.Color]::DarkRed
            }

            [void]$List.Items.Add($item)
        }
    }

    $List.EndUpdate()
}

function Show-ProcessDetails {
    param($ProcessInfo)

    if (-not $ProcessInfo) { return }

    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = "Process details - $($ProcessInfo.Name)"
    $dialog.Size = New-Object System.Drawing.Size(720, 560)
    $dialog.StartPosition = "CenterParent"
    $dialog.BackColor = [Drawing.Color]::White

    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = "Fill"

    $detailsPage = New-Object System.Windows.Forms.TabPage("Details")
    $modulesPage = New-Object System.Windows.Forms.TabPage("Modules")
    $threadsPage = New-Object System.Windows.Forms.TabPage("Threads")

    $details = New-Object System.Windows.Forms.TextBox
    $details.Multiline = $true
    $details.ReadOnly = $true
    $details.ScrollBars = "Vertical"
    $details.Dock = "Fill"
    $details.Font = New-Object System.Drawing.Font("Consolas", 10)

    $signature = "Unavailable"
    $company = "Unavailable"

    if ($ProcessInfo.Path -and (Test-Path -LiteralPath $ProcessInfo.Path)) {
        try {
            $sig = Get-AuthenticodeSignature -FilePath $ProcessInfo.Path
            $signature = [string]$sig.Status
            if ($sig.SignerCertificate) {
                $company = $sig.SignerCertificate.Subject
            }
        } catch {}
    }

    $details.Text = @"
Process name : $($ProcessInfo.Name)
PID          : $($ProcessInfo.PID)
Parent PID   : $($ProcessInfo.ParentPID)
CPU          : $($ProcessInfo.CPU) %
Memory       : $($ProcessInfo.RAM) MB
Threads      : $($ProcessInfo.Threads)
Start time   : $($ProcessInfo.StartTime)

Path:
$($ProcessInfo.Path)

Signature status:
$signature

Signer:
$company
"@

    [void]$detailsPage.Controls.Add($details)

    $moduleList = New-List
    Add-Column $moduleList "Module" 220
    Add-Column $moduleList "File path" 400

    try {
        $proc = Get-Process -Id $ProcessInfo.PID -ErrorAction Stop
        foreach ($module in $proc.Modules) {
            $row = New-Object System.Windows.Forms.ListViewItem($module.ModuleName)
            [void]$row.SubItems.Add($module.FileName)
            [void]$moduleList.Items.Add($row)
        }
    } catch {
        $row = New-Object System.Windows.Forms.ListViewItem("Module information unavailable")
        [void]$moduleList.Items.Add($row)
    }

    [void]$modulesPage.Controls.Add($moduleList)

    $threadList = New-List
    Add-Column $threadList "Thread ID" 120
    Add-Column $threadList "State" 160
    Add-Column $threadList "Start address" 250

    try {
        $proc = Get-Process -Id $ProcessInfo.PID -ErrorAction Stop
        foreach ($thread in $proc.Threads) {
            $row = New-Object System.Windows.Forms.ListViewItem([string]$thread.Id)
            [void]$row.SubItems.Add([string]$thread.ThreadState)
            [void]$row.SubItems.Add([string]$thread.StartAddress)
            [void]$threadList.Items.Add($row)
        }
    } catch {
        $row = New-Object System.Windows.Forms.ListViewItem("Thread information unavailable")
        [void]$threadList.Items.Add($row)
    }

    [void]$threadsPage.Controls.Add($threadList)

    [void]$tabs.TabPages.Add($detailsPage)
    [void]$tabs.TabPages.Add($modulesPage)
    [void]$tabs.TabPages.Add($threadsPage)

    [void]$dialog.Controls.Add($tabs)
    [void]$dialog.ShowDialog($form)
    $dialog.Dispose()
}

# Main window
$form = New-Object System.Windows.Forms.Form
$form.Text = "procwatch v2"
$form.Size = New-Object System.Drawing.Size(1120, 720)
$form.MinimumSize = New-Object System.Drawing.Size(900, 560)
$form.StartPosition = "CenterScreen"
$form.BackColor = [Drawing.Color]::White
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

$header = New-Object System.Windows.Forms.Panel
$header.Dock = "Top"
$header.Height = 58
$header.BackColor = [Drawing.Color]::White

$brand = New-Object System.Windows.Forms.Label
$brand.Text = "procwatch"
$brand.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 18)
$brand.Location = New-Object System.Drawing.Point(16, 10)
$brand.AutoSize = $true

$version = New-Object System.Windows.Forms.Label
$version.Text = "v2  |  System inspection"
$version.ForeColor = [Drawing.Color]::Gray
$version.Location = New-Object System.Drawing.Point(150, 23)
$version.AutoSize = $true

[void]$header.Controls.Add($brand)
[void]$header.Controls.Add($version)

$search = New-Object System.Windows.Forms.TextBox
$search.Location = New-Object System.Drawing.Point(650, 17)
$search.Size = New-Object System.Drawing.Size(240, 26)
$search.Anchor = "Top,Right"

$refreshButton = New-Object System.Windows.Forms.Button
$refreshButton.Text = "Refresh"
$refreshButton.Location = New-Object System.Drawing.Point(900, 15)
$refreshButton.Size = New-Object System.Drawing.Size(85, 29)
$refreshButton.Anchor = "Top,Right"
$refreshButton.FlatStyle = "Flat"

$treeButton = New-Object System.Windows.Forms.Button
$treeButton.Text = "Tree view"
$treeButton.Location = New-Object System.Drawing.Point(990, 15)
$treeButton.Size = New-Object System.Drawing.Size(90, 29)
$treeButton.Anchor = "Top,Right"
$treeButton.FlatStyle = "Flat"

[void]$header.Controls.Add($search)
[void]$header.Controls.Add($refreshButton)
[void]$header.Controls.Add($treeButton)

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = "Fill"
$tabs.Font = New-Object System.Drawing.Font("Segoe UI", 9)

# Processes tab
$processPage = New-Object System.Windows.Forms.TabPage("Processes")
$processList = New-List
Add-Column $processList "Process" 190
Add-Column $processList "PID" 75
Add-Column $processList "Parent PID" 85
Add-Column $processList "CPU %" 75
Add-Column $processList "RAM MB" 85
Add-Column $processList "Threads" 75
Add-Column $processList "Path" 430
[void]$processPage.Controls.Add($processList)

# Services tab
$servicePage = New-Object System.Windows.Forms.TabPage("Services")
$serviceList = New-List
Add-Column $serviceList "Name" 220
Add-Column $serviceList "Display name" 330
Add-Column $serviceList "Status" 120
Add-Column $serviceList "Start type" 140
[void]$servicePage.Controls.Add($serviceList)

# Network tab
$networkPage = New-Object System.Windows.Forms.TabPage("Network")
$networkList = New-List
Add-Column $networkList "Local address" 180
Add-Column $networkList "Local port" 100
Add-Column $networkList "Remote address" 180
Add-Column $networkList "Remote port" 110
Add-Column $networkList "State" 120
Add-Column $networkList "PID" 90
[void]$networkPage.Controls.Add($networkList)

# Startup tab
$startupPage = New-Object System.Windows.Forms.TabPage("Startup")
$startupList = New-List
Add-Column $startupList "Name" 220
Add-Column $startupList "Command" 650
Add-Column $startupList "Location" 180
[void]$startupPage.Controls.Add($startupList)

[void]$tabs.TabPages.Add($processPage)
[void]$tabs.TabPages.Add($servicePage)
[void]$tabs.TabPages.Add($networkPage)
[void]$tabs.TabPages.Add($startupPage)

$status = New-Object System.Windows.Forms.StatusStrip
$statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$statusLabel.Text = "Ready"
[void]$status.Items.Add($statusLabel)

$footer = New-Object System.Windows.Forms.Label
$footer.Text = "Read-only inspection  |  Some protected process details may require Administrator"
$footer.Dock = "Bottom"
$footer.Height = 24
$footer.ForeColor = [Drawing.Color]::Gray
$footer.TextAlign = "MiddleLeft"
$footer.Padding = New-Object System.Windows.Forms.Padding(10, 0, 0, 0)

$mainPanel = New-Object System.Windows.Forms.Panel
$mainPanel.Dock = "Fill"
[void]$mainPanel.Controls.Add($tabs)

[void]$form.Controls.Add($mainPanel)
[void]$form.Controls.Add($footer)
[void]$form.Controls.Add($status)
[void]$form.Controls.Add($header)

$script:TreeMode = $false

function Refresh-ProcessView {
    $script:Rows = @(Get-ProcessData)
    Add-ProcessRows -List $processList -Data $script:Rows -Filter $search.Text -TreeMode $script:TreeMode
    $statusLabel.Text = "Processes: $($script:Rows.Count)  |  Updated: $(Get-Date -Format 'HH:mm:ss')"
}

function Refresh-OtherViews {
    $serviceList.BeginUpdate()
    $serviceList.Items.Clear()

    try {
        foreach ($s in (Get-CimInstance Win32_Service -ErrorAction Stop)) {
            $row = New-Object System.Windows.Forms.ListViewItem([string]$s.Name)
            [void]$row.SubItems.Add([string]$s.DisplayName)
            [void]$row.SubItems.Add([string]$s.State)
            [void]$row.SubItems.Add([string]$s.StartMode)
            [void]$serviceList.Items.Add($row)
        }
    } catch {
        $row = New-Object System.Windows.Forms.ListViewItem("Unable to read services")
        [void]$serviceList.Items.Add($row)
    }
    $serviceList.EndUpdate()

    $networkList.BeginUpdate()
    $networkList.Items.Clear()

    try {
        foreach ($n in (Get-NetTCPConnection -ErrorAction Stop)) {
            $row = New-Object System.Windows.Forms.ListViewItem([string]$n.LocalAddress)
            [void]$row.SubItems.Add([string]$n.LocalPort)
            [void]$row.SubItems.Add([string]$n.RemoteAddress)
            [void]$row.SubItems.Add([string]$n.RemotePort)
            [void]$row.SubItems.Add([string]$n.State)
            [void]$row.SubItems.Add([string]$n.OwningProcess)
            [void]$networkList.Items.Add($row)
        }
    } catch {
        $row = New-Object System.Windows.Forms.ListViewItem("TCP connection information unavailable")
        [void]$networkList.Items.Add($row)
    }
    $networkList.EndUpdate()

    $startupList.BeginUpdate()
    $startupList.Items.Clear()

    $locations = @(
        @{ Path = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"; Name = "Current user" },
        @{ Path = "HKLM:\Software\Microsoft\Windows\CurrentVersion\Run"; Name = "Local machine" },
        @{ Path = "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run"; Name = "32-bit machine" }
    )

    foreach ($location in $locations) {
        try {
            $values = Get-ItemProperty -Path $location.Path -ErrorAction Stop
            foreach ($property in $values.PSObject.Properties) {
                if ($property.Name -notlike "PS*") {
                    $row = New-Object System.Windows.Forms.ListViewItem([string]$property.Name)
                    [void]$row.SubItems.Add([string]$property.Value)
                    [void]$row.SubItems.Add([string]$location.Name)
                    [void]$startupList.Items.Add($row)
                }
            }
        } catch {}
    }

    $startupList.EndUpdate()
}

$refreshButton.Add_Click({
    Refresh-ProcessView
    Refresh-OtherViews
})

$treeButton.Add_Click({
    $script:TreeMode = -not $script:TreeMode
    if ($script:TreeMode) {
        $treeButton.Text = "List view"
    } else {
        $treeButton.Text = "Tree view"
    }
    Refresh-ProcessView
})

$search.Add_TextChanged({
    Add-ProcessRows -List $processList -Data $script:Rows -Filter $search.Text -TreeMode $script:TreeMode
})

$processList.Add_DoubleClick({
    if ($processList.SelectedItems.Count -gt 0) {
        Show-ProcessDetails -ProcessInfo $processList.SelectedItems[0].Tag
    }
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = $script:RefreshSeconds * 1000
$timer.Add_Tick({
    Refresh-ProcessView
})
$timer.Start()

$form.Add_FormClosed({
    $timer.Stop()
    $timer.Dispose()
})

Refresh-ProcessView
Refresh-OtherViews

[void]$form.ShowDialog()
