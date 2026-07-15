<#
.SYNOPSIS
    GUI tool (WPF) for managing Intune Windows app exclusion assignments.

.DESCRIPTION
    Features:
      - 'Connect' button           : sign in to Microsoft Graph (Intune)
      - 'Load / Re-check apps'     : loads all Windows apps WITH their current
                                     exclusion status. Press it again at any time
                                     to re-check after changes made OUTSIDE this
                                     app (portal, other admins, scripts).
      - Editable group list        : prefilled with AAD_UG_ModernWorkplace and
                                     AAD_DA_ModernWorkplace; add/remove groups.
      - Intent checkboxes          : required / available / uninstall
      - 'Update selected'          : ADDS the missing exclusions to the checked
                                     apps. Existing assignments (includes, other
                                     excludes, filters, install settings) are
                                     preserved - never replaced or removed.
      - 'Preview only (WhatIf)'    : shows what would be added, writes nothing.
      - Color-coded status         : green = Complete, yellow = Partial, red = None.
      - After an update, the affected rows are automatically re-checked live.

.NOTES
    - Requires module : Microsoft.Graph.Authentication
                        Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
    - Permissions     : DeviceManagementApps.ReadWrite.All, Group.Read.All
    - Run on Windows (PowerShell 5.1 or PowerShell 7) - WPF required.
    - The Graph 'assign' action replaces the full assignment set, so this tool
      always re-posts the existing assignments together with the new exclusions
      (read-modify-write). It re-fetches live data immediately before writing.

.EXAMPLE
    .\IntuneAppExclusionManager.ps1
#>

[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$graphBase = 'https://graph.microsoft.com/beta'

# ------------------------------------------------------------------ #
# Prerequisites
# ------------------------------------------------------------------ #
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    Write-Warning "WPF needs an STA thread. Start PowerShell normally (default) or use: powershell.exe -STA"
}
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
    [System.Windows.MessageBox]::Show(
        "Module 'Microsoft.Graph.Authentication' is not installed.`n`nRun:`nInstall-Module Microsoft.Graph.Authentication -Scope CurrentUser",
        "Missing module", 'OK', 'Error') | Out-Null
    return
}
Import-Module Microsoft.Graph.Authentication

# Row class with INotifyPropertyChanged so the checkbox column binds reliably
if (-not ('IntuneAppRow' -as [type])) {
Add-Type -TypeDefinition @"
using System.ComponentModel;
public class IntuneAppRow : INotifyPropertyChanged
{
    private bool _selected;
    public bool   Selected { get { return _selected; } set { _selected = value; Raise("Selected"); } }
    private string _status;
    public string Status { get { return _status; } set { _status = value; Raise("Status"); } }
    private string _exclusionsSet;
    public string ExclusionsSet { get { return _exclusionsSet; } set { _exclusionsSet = value; Raise("ExclusionsSet"); } }
    private string _alreadySet;
    public string AlreadySet { get { return _alreadySet; } set { _alreadySet = value; Raise("AlreadySet"); } }
    public string DisplayName { get; set; }
    public string Publisher   { get; set; }
    public string AppType     { get; set; }
    private int _assignmentCount;
    public int    AssignmentCount { get { return _assignmentCount; } set { _assignmentCount = value; Raise("AssignmentCount"); } }
    public string Id          { get; set; }

    public event PropertyChangedEventHandler PropertyChanged;
    private void Raise(string name)
    {
        var h = PropertyChanged;
        if (h != null) h(this, new PropertyChangedEventArgs(name));
    }
}
"@
}

# ------------------------------------------------------------------ #
# XAML
# ------------------------------------------------------------------ #
[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Intune App Exclusion Manager"
        Height="780" Width="1250" WindowStartupLocation="CenterScreen"
        FontSize="12">
  <DockPanel Margin="10">

    <!-- Top bar: connection -->
    <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,0,0,10">
      <Button x:Name="BtnConnect" Content="1. Connect" Width="130" Height="32" FontWeight="Bold"/>
      <Button x:Name="BtnDisconnect" Content="Disconnect" Width="100" Height="32" Margin="8,0,0,0" IsEnabled="False"
              ToolTip="Sign out and clear the session, so you can connect with another account or tenant."/>
      <TextBlock x:Name="LblAccount" Text="Not connected" VerticalAlignment="Center" Margin="12,0,0,0" Foreground="Gray"/>
    </StackPanel>

    <!-- Left panel: groups + intents + options -->
    <StackPanel DockPanel.Dock="Left" Width="250" Margin="0,0,10,0">
      <TextBlock Text="Groups to exclude" FontWeight="Bold"/>
      <ListBox x:Name="LstGroups" Height="130" Margin="0,4,0,0"/>
      <DockPanel Margin="0,6,0,0">
        <Button x:Name="BtnAddGroup" DockPanel.Dock="Right" Content="Add" Width="55" Margin="4,0,0,0"/>
        <TextBox x:Name="TxtNewGroup" ToolTip="Type an Entra ID group display name and click Add"/>
      </DockPanel>
      <Button x:Name="BtnRemoveGroup" Content="Remove selected group" Margin="0,6,0,0"/>

      <TextBlock Text="Intents" FontWeight="Bold" Margin="0,18,0,0"/>
      <CheckBox x:Name="ChkRequired"  Content="Required"  IsChecked="True" Margin="0,4,0,0"/>
      <CheckBox x:Name="ChkAvailable" Content="Available" IsChecked="True" Margin="0,2,0,0"/>
      <CheckBox x:Name="ChkUninstall" Content="Uninstall" IsChecked="True" Margin="0,2,0,0"/>

      <TextBlock Text="Options" FontWeight="Bold" Margin="0,18,0,0"/>
      <CheckBox x:Name="ChkWhatIf" Content="Preview only (WhatIf)" IsChecked="True" Margin="0,4,0,0"
                ToolTip="When checked, nothing is written - the log shows what WOULD be added."/>

      <Border Background="#F0F4F8" CornerRadius="4" Padding="8" Margin="0,18,0,0">
        <TextBlock TextWrapping="Wrap" Foreground="#444">
          Updates are additive: existing assignments, filters and install settings are always preserved. Use 'Load / Re-check apps' to refresh the status after changes made outside this tool.
        </TextBlock>
      </Border>
    </StackPanel>

    <!-- Action bar -->
    <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,0,0,8">
      <Button x:Name="BtnLoad"   Content="2. Load / Re-check apps" Width="170" Height="32" IsEnabled="False" FontWeight="Bold"
              ToolTip="Loads all Windows apps and their live exclusion status. Click again anytime to re-check after external changes."/>
      <Button x:Name="BtnUpdate" Content="3. Update selected" Width="150" Height="32" Margin="8,0,0,0" IsEnabled="False" FontWeight="Bold"/>
      <Button x:Name="BtnSelectAll"  Content="Select all"  Width="85" Margin="20,0,0,0" Height="28"/>
      <Button x:Name="BtnSelectNone" Content="Select none" Width="85" Margin="4,0,0,0" Height="28"/>
      <TextBlock Text="Filter:" VerticalAlignment="Center" Margin="20,0,4,0"/>
      <TextBox x:Name="TxtFilter" Width="200" VerticalAlignment="Center" Height="26"
               ToolTip="Filter by app name or publisher"/>
      <TextBlock x:Name="LblCounts" VerticalAlignment="Center" Margin="20,0,0,0" FontWeight="Bold"/>
    </StackPanel>

    <!-- Log -->
    <GroupBox DockPanel.Dock="Bottom" Header="Log" Height="160" Margin="0,8,0,0">
      <TextBox x:Name="TxtLog" IsReadOnly="True" VerticalScrollBarVisibility="Auto"
               FontFamily="Consolas" FontSize="11" TextWrapping="NoWrap"
               HorizontalScrollBarVisibility="Auto"/>
    </GroupBox>

    <!-- App grid -->
    <DataGrid x:Name="GridApps" AutoGenerateColumns="False" CanUserAddRows="False"
              IsReadOnly="False" SelectionMode="Extended" HeadersVisibility="Column"
              GridLinesVisibility="Horizontal" AlternationCount="2">
      <DataGrid.RowStyle>
        <Style TargetType="DataGridRow">
          <Style.Triggers>
            <DataTrigger Binding="{Binding Status}" Value="Complete">
              <Setter Property="Background" Value="#DFF6DD"/>
            </DataTrigger>
            <DataTrigger Binding="{Binding Status}" Value="Partial">
              <Setter Property="Background" Value="#FFF4CE"/>
            </DataTrigger>
            <DataTrigger Binding="{Binding Status}" Value="None">
              <Setter Property="Background" Value="#FDE7E9"/>
            </DataTrigger>
          </Style.Triggers>
        </Style>
      </DataGrid.RowStyle>
      <DataGrid.Columns>
        <DataGridTemplateColumn Header="Sel" Width="36">
          <DataGridTemplateColumn.CellTemplate>
            <DataTemplate>
              <CheckBox IsChecked="{Binding Selected, UpdateSourceTrigger=PropertyChanged}"
                        HorizontalAlignment="Center"/>
            </DataTemplate>
          </DataGridTemplateColumn.CellTemplate>
        </DataGridTemplateColumn>
        <DataGridTextColumn Header="Status"        Binding="{Binding Status}"          Width="80"  IsReadOnly="True"/>
        <DataGridTextColumn Header="Excl."         Binding="{Binding ExclusionsSet}"   Width="55"  IsReadOnly="True"/>
        <DataGridTextColumn Header="Already set"   Binding="{Binding AlreadySet}"      Width="220" IsReadOnly="True"/>
        <DataGridTextColumn Header="App name"      Binding="{Binding DisplayName}"     Width="*"   IsReadOnly="True"/>
        <DataGridTextColumn Header="Publisher"     Binding="{Binding Publisher}"       Width="150" IsReadOnly="True"/>
        <DataGridTextColumn Header="Type"          Binding="{Binding AppType}"         Width="130" IsReadOnly="True"/>
        <DataGridTextColumn Header="#Asgn"         Binding="{Binding AssignmentCount}" Width="55"  IsReadOnly="True"/>
      </DataGrid.Columns>
    </DataGrid>

  </DockPanel>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$Window = [System.Windows.Markup.XamlReader]::Load($reader)

# Grab controls
foreach ($name in @('BtnConnect','BtnDisconnect','LblAccount','LstGroups','TxtNewGroup','BtnAddGroup','BtnRemoveGroup',
                    'ChkRequired','ChkAvailable','ChkUninstall','ChkWhatIf',
                    'BtnLoad','BtnUpdate','BtnSelectAll','BtnSelectNone','TxtFilter','LblCounts',
                    'TxtLog','GridApps')) {
    Set-Variable -Name $name -Value $Window.FindName($name)
}

# ------------------------------------------------------------------ #
# State
# ------------------------------------------------------------------ #
$script:Connected    = $false
$script:Rows         = New-Object 'System.Collections.ObjectModel.ObservableCollection[IntuneAppRow]'
$script:GroupIdCache = @{}
$GridApps.ItemsSource = $script:Rows
$script:View = [System.Windows.Data.CollectionViewSource]::GetDefaultView($script:Rows)

# Prefill groups
@('AAD_UG_ModernWorkplace','AAD_DA_ModernWorkplace') | ForEach-Object { [void]$LstGroups.Items.Add($_) }

$windowsAppTypes = @(
    '#microsoft.graph.win32LobApp','#microsoft.graph.windowsMobileMSI','#microsoft.graph.winGetApp',
    '#microsoft.graph.officeSuiteApp','#microsoft.graph.windowsMicrosoftEdgeApp',
    '#microsoft.graph.microsoftStoreForBusinessApp','#microsoft.graph.windowsUniversalAppX',
    '#microsoft.graph.windowsAppX','#microsoft.graph.windowsWebApp','#microsoft.graph.windowsStoreApp'
)

# ------------------------------------------------------------------ #
# Helpers
# ------------------------------------------------------------------ #
function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $TxtLog.AppendText(("[{0}] [{1,-5}] {2}`r`n" -f (Get-Date -Format 'HH:mm:ss'), $Level, $Message))
    $TxtLog.ScrollToEnd()
    Invoke-UIRefresh
}

function Invoke-UIRefresh {
    # Process pending WPF render/dispatcher work so the UI stays responsive
    $frame = New-Object System.Windows.Threading.DispatcherFrame
    [System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
        [System.Windows.Threading.DispatcherPriority]::Background,
        [System.Windows.Threading.DispatcherOperationCallback]{ param($f) $f.Continue = $false; $null },
        $frame) | Out-Null
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
}

function Get-SelectedIntents {
    $i = @()
    if ($ChkRequired.IsChecked)  { $i += 'required'  }
    if ($ChkAvailable.IsChecked) { $i += 'available' }
    if ($ChkUninstall.IsChecked) { $i += 'uninstall' }
    return $i
}

function Get-IntentAbbrev([string]$intent) {
    switch ($intent) {
        'required'  { 'req' }
        'available' { 'avail' }
        'uninstall' { 'unin' }
        default     { $intent }
    }
}

function Get-ShortGroupLabel([string]$name) {
    if ($name -match '_(U[GA]|D[GA])_') { return $Matches[1] }
    return ($name -split '_')[-1]
}

function Resolve-ExclusionGroups {
    # Returns ordered hashtable name -> id, or $null on failure
    $map = [ordered]@{}
    foreach ($name in $LstGroups.Items) {
        if ($script:GroupIdCache.ContainsKey($name)) { $map[$name] = $script:GroupIdCache[$name]; continue }
        $safe = $name.Replace("'", "''")
        $r = Invoke-MgGraphRequest -Method GET -Uri "$graphBase/groups?`$filter=displayName eq '$safe'&`$select=id,displayName"
        if (-not $r.value -or $r.value.Count -eq 0) {
            Write-Log "Group '$name' NOT found in Entra ID." 'ERROR'
            return $null
        }
        $script:GroupIdCache[$name] = $r.value[0].id
        $map[$name] = $r.value[0].id
        Write-Log "Resolved group '$name' -> $($r.value[0].id)"
    }
    return $map
}

function Set-RowStatus {
    # Computes Status / ExclusionsSet / AlreadySet on a row from a live assignment list
    param([IntuneAppRow]$Row, [object[]]$Assignments, $GroupMap, [string[]]$Intents)

    $total = $GroupMap.Count * $Intents.Count
    $setCount = 0
    $summaryParts = foreach ($groupName in $GroupMap.Keys) {
        $groupId = $GroupMap[$groupName]
        $intentsSet = foreach ($intent in $Intents) {
            $exists = $Assignments | Where-Object {
                $_.intent -eq $intent -and
                $_.target.'@odata.type' -eq '#microsoft.graph.exclusionGroupAssignmentTarget' -and
                $_.target.groupId -eq $groupId
            }
            if ($exists) { $script:null = $null; $setCount++; Get-IntentAbbrev $intent }
        }
        if ($intentsSet) { "{0}: {1}" -f (Get-ShortGroupLabel $groupName), ($intentsSet -join ',') }
    }

    $Row.ExclusionsSet   = "$setCount/$total"
    $Row.AlreadySet      = ($summaryParts -join ' | ')
    $Row.AssignmentCount = @($Assignments).Count
    $Row.Status = if     ($setCount -eq $total -and $total -gt 0) { 'Complete' }
                  elseif ($setCount -gt 0)                        { 'Partial'  }
                  else                                            { 'None'     }
}

function Update-Counts {
    $c = @($script:Rows | Where-Object Status -eq 'Complete').Count
    $p = @($script:Rows | Where-Object Status -eq 'Partial').Count
    $n = @($script:Rows | Where-Object Status -eq 'None').Count
    $LblCounts.Text = "Total: $($script:Rows.Count)   |   Complete: $c   Partial: $p   None: $n"
}

function Test-GraphConnection {
    # Returns $true when the current Graph session can actually make calls.
    # A lightweight probe - avoids surprise login prompts halfway through a job.
    $ctx = Get-MgContext
    if (-not $ctx) { return $false }
    try {
        Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/organization?`$select=id" | Out-Null
        return $true
    }
    catch { return $false }
}

function Set-ConnectedUi {
    param([bool]$IsConnected)
    $script:Connected          = $IsConnected
    $BtnDisconnect.IsEnabled   = $IsConnected
    $BtnLoad.IsEnabled         = $IsConnected
    $BtnUpdate.IsEnabled       = $false   # re-enabled after a successful Load
    if (-not $IsConnected) {
        $LblAccount.Text       = 'Not connected'
        $LblAccount.Foreground = 'Gray'
    }
}

# ------------------------------------------------------------------ #
# Button: Connect (reuses an existing valid session - no double login)
# ------------------------------------------------------------------ #
$BtnConnect.Add_Click({
    try {
        $BtnConnect.IsEnabled = $false

        # 1) If a valid cached session already exists, reuse it silently
        if (Test-GraphConnection) {
            $ctx = Get-MgContext
            $required = @('DeviceManagementApps.ReadWrite.All','Group.Read.All')
            $missing  = @($required | Where-Object { $ctx.Scopes -notcontains $_ })
            if ($missing.Count -eq 0) {
                Set-ConnectedUi $true
                $LblAccount.Text = "Connected: $($ctx.Account)  (Tenant: $($ctx.TenantId))"
                $LblAccount.Foreground = 'Green'
                Write-Log "Reusing existing Graph session for $($ctx.Account) - no login needed."
                return
            }
            Write-Log "Existing session is missing scopes ($($missing -join ', ')) - re-authenticating..."
        }

        # 2) Otherwise do a real interactive sign-in (ONE prompt)
        Write-Log "Connecting to Microsoft Graph..."
        Connect-MgGraph -Scopes 'DeviceManagementApps.ReadWrite.All','Group.Read.All' -NoWelcome

        # 3) Verify the session actually works BEFORE enabling the other buttons.
        #    This forces the token to be acquired/refreshed now, instead of a
        #    surprise second login prompt when you click 'Load / Re-check apps'.
        if (-not (Test-GraphConnection)) {
            throw "Signed in, but the session could not be validated. Try again."
        }

        $ctx = Get-MgContext
        Set-ConnectedUi $true
        $LblAccount.Text = "Connected: $($ctx.Account)  (Tenant: $($ctx.TenantId))"
        $LblAccount.Foreground = 'Green'
        Write-Log "Connected as $($ctx.Account) (tenant $($ctx.TenantId))."
    }
    catch {
        Set-ConnectedUi $false
        Write-Log "Connect failed: $($_.Exception.Message)" 'ERROR'
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Connect failed', 'OK', 'Error') | Out-Null
    }
    finally { $BtnConnect.IsEnabled = $true }
})

# ------------------------------------------------------------------ #
# Button: Disconnect (sign out, so a new/different connection can be made)
# ------------------------------------------------------------------ #
$BtnDisconnect.Add_Click({
    try {
        $BtnDisconnect.IsEnabled = $false
        Write-Log "Disconnecting from Microsoft Graph..."
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
        $script:Rows.Clear()
        $script:GroupIdCache = @{}   # group IDs are tenant-specific - clear on switch
        Update-Counts
        Set-ConnectedUi $false
        Write-Log "Disconnected. Click 'Connect' to sign in again (another account or tenant is fine)."
    }
    catch {
        Write-Log "Disconnect failed: $($_.Exception.Message)" 'ERROR'
    }
})

# ------------------------------------------------------------------ #
# Button: Load / Re-check apps  (also the "external changes" check)
# ------------------------------------------------------------------ #
$BtnLoad.Add_Click({
    if (-not $script:Connected) { return }
    if (-not (Test-GraphConnection)) {
        Write-Log "The Graph session has expired. Click 'Connect' to sign in again." 'WARN'
        Set-ConnectedUi $false
        return
    }
    $intents = Get-SelectedIntents
    if ($intents.Count -eq 0) { Write-Log "Select at least one intent first." 'WARN'; return }

    try {
        $BtnLoad.IsEnabled = $false; $BtnUpdate.IsEnabled = $false
        Write-Log "Resolving exclusion groups..."
        $groupMap = Resolve-ExclusionGroups
        if (-not $groupMap -or $groupMap.Count -eq 0) { Write-Log "Fix the group list and try again." 'WARN'; return }

        Write-Log "Loading all apps with live assignments from Intune (this re-checks external changes)..."
        $allApps = [System.Collections.Generic.List[object]]::new()
        $uri = "$graphBase/deviceAppManagement/mobileApps?`$expand=assignments&`$top=100"
        while ($uri) {
            $page = Invoke-MgGraphRequest -Method GET -Uri $uri
            foreach ($a in $page.value) { $allApps.Add($a) }
            Write-Log "  ...$($allApps.Count) apps retrieved"
            $uri = $page.'@odata.nextLink'
        }

        $winApps = @($allApps | Where-Object { $windowsAppTypes -contains $_.'@odata.type' } | Sort-Object displayName)
        Write-Log "Found $($winApps.Count) Windows apps (of $($allApps.Count) total)."

        $script:Rows.Clear()
        foreach ($app in $winApps) {
            $row = New-Object IntuneAppRow
            $row.Selected    = $false
            $row.DisplayName = $app.displayName
            $row.Publisher   = $app.publisher
            $row.AppType     = ($app.'@odata.type' -replace '#microsoft.graph.','')
            $row.Id          = $app.id
            Set-RowStatus -Row $row -Assignments @($app.assignments) -GroupMap $groupMap -Intents $intents
            $script:Rows.Add($row)
        }
        Update-Counts
        $BtnUpdate.IsEnabled = $true
        Write-Log "Status check complete. Green = all exclusions set, Yellow = partial, Red = none."
    }
    catch {
        Write-Log "Load failed: $($_.Exception.Message)" 'ERROR'
    }
    finally { $BtnLoad.IsEnabled = $true }
})

# ------------------------------------------------------------------ #
# Button: Update selected (ADDITIVE - never removes/replaces existing)
# ------------------------------------------------------------------ #
$BtnUpdate.Add_Click({
    if (-not $script:Connected) { return }
    if (-not (Test-GraphConnection)) {
        Write-Log "The Graph session has expired. Click 'Connect' to sign in again." 'WARN'
        Set-ConnectedUi $false
        return
    }
    $intents = Get-SelectedIntents
    if ($intents.Count -eq 0) { Write-Log "Select at least one intent first." 'WARN'; return }

    $targets = @($script:Rows | Where-Object Selected)
    if ($targets.Count -eq 0) { Write-Log "No apps selected (tick the 'Sel' checkbox)." 'WARN'; return }

    $whatIf = [bool]$ChkWhatIf.IsChecked
    if (-not $whatIf) {
        $answer = [System.Windows.MessageBox]::Show(
            "Add exclusions for $($LstGroups.Items.Count) group(s) x $($intents.Count) intent(s) to $($targets.Count) app(s)?`n`nExisting assignments are preserved.",
            'Confirm update', 'YesNo', 'Question')
        if ($answer -ne 'Yes') { Write-Log "Update cancelled by user."; return }
    }

    try {
        $BtnUpdate.IsEnabled = $false; $BtnLoad.IsEnabled = $false
        $groupMap = Resolve-ExclusionGroups
        if (-not $groupMap) { return }

        $ok = 0; $skipped = 0; $failed = 0
        foreach ($row in $targets) {
            Write-Log "Processing: $($row.DisplayName)"
            try {
                # Live re-fetch right before writing - catches external changes
                $current = @((Invoke-MgGraphRequest -Method GET -Uri "$graphBase/deviceAppManagement/mobileApps/$($row.Id)/assignments").value)

                # Rebuild existing assignments (assign replaces the whole set)
                $assignments = [System.Collections.Generic.List[object]]::new()
                foreach ($a in $current) {
                    $item = @{
                        '@odata.type' = '#microsoft.graph.mobileAppAssignment'
                        intent        = $a.intent
                        target        = $a.target
                    }
                    if ($null -ne $a.settings) { $item.settings = $a.settings }
                    $assignments.Add($item)
                }

                # Append only missing exclusions
                $added = [System.Collections.Generic.List[string]]::new()
                foreach ($intent in $intents) {
                    foreach ($groupName in $groupMap.Keys) {
                        $groupId = $groupMap[$groupName]
                        $exists = $current | Where-Object {
                            $_.intent -eq $intent -and
                            $_.target.'@odata.type' -eq '#microsoft.graph.exclusionGroupAssignmentTarget' -and
                            $_.target.groupId -eq $groupId
                        }
                        if ($exists) { continue }
                        $assignments.Add(@{
                            '@odata.type' = '#microsoft.graph.mobileAppAssignment'
                            intent        = $intent
                            target        = @{
                                '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'
                                groupId       = $groupId
                            }
                        })
                        $added.Add("$(Get-ShortGroupLabel $groupName)/$(Get-IntentAbbrev $intent)")
                    }
                }

                if ($added.Count -eq 0) {
                    Write-Log "  Already complete - skipped."
                    Set-RowStatus -Row $row -Assignments $current -GroupMap $groupMap -Intents $intents
                    $row.Selected = $false
                    $skipped++
                    continue
                }

                if ($whatIf) {
                    Write-Log "  [WhatIf] Would ADD: $($added -join ', ')" 'WARN'
                    $ok++
                }
                else {
                    $body = @{ mobileAppAssignments = $assignments } | ConvertTo-Json -Depth 20
                    Invoke-MgGraphRequest -Method POST `
                        -Uri "$graphBase/deviceAppManagement/mobileApps/$($row.Id)/assign" `
                        -Body $body -ContentType 'application/json' | Out-Null
                    Write-Log "  ADDED: $($added -join ', ')"

                    # Re-check this row live so the grid reflects reality
                    $after = @((Invoke-MgGraphRequest -Method GET -Uri "$graphBase/deviceAppManagement/mobileApps/$($row.Id)/assignments").value)
                    Set-RowStatus -Row $row -Assignments $after -GroupMap $groupMap -Intents $intents
                    $row.Selected = $false
                    $ok++
                }
            }
            catch {
                Write-Log "  FAILED: $($_.Exception.Message)" 'ERROR'
                $failed++
            }
        }
        Update-Counts
        $mode = if ($whatIf) { 'PREVIEW (nothing written)' } else { 'DONE' }
        Write-Log "$mode - Updated: $ok, Skipped (already complete): $skipped, Failed: $failed"
    }
    finally {
        $BtnUpdate.IsEnabled = $true; $BtnLoad.IsEnabled = $true
    }
})

# ------------------------------------------------------------------ #
# Group list buttons
# ------------------------------------------------------------------ #
$BtnAddGroup.Add_Click({
    $name = $TxtNewGroup.Text.Trim()
    if (-not $name) { return }
    if ($LstGroups.Items -contains $name) { Write-Log "Group '$name' is already in the list." 'WARN'; return }
    [void]$LstGroups.Items.Add($name)
    $TxtNewGroup.Clear()
    Write-Log "Added group '$name' to the exclusion list. Click 'Load / Re-check apps' to refresh the status."
})

$BtnRemoveGroup.Add_Click({
    if ($null -eq $LstGroups.SelectedItem) { return }
    $name = $LstGroups.SelectedItem
    $LstGroups.Items.Remove($LstGroups.SelectedItem)
    Write-Log "Removed group '$name' from the exclusion list. Click 'Load / Re-check apps' to refresh the status."
})

# ------------------------------------------------------------------ #
# Select all / none + filter
# ------------------------------------------------------------------ #
$BtnSelectAll.Add_Click({
    foreach ($item in $script:View) { $item.Selected = $true }   # only visible (filtered) rows
})
$BtnSelectNone.Add_Click({
    foreach ($row in $script:Rows) { $row.Selected = $false }
})

$TxtFilter.Add_TextChanged({
    $text = $TxtFilter.Text
    if ([string]::IsNullOrWhiteSpace($text)) {
        $script:View.Filter = $null
    }
    else {
        $script:View.Filter = [Predicate[object]]{
            param($o)
            ($o.DisplayName -like "*$text*") -or ($o.Publisher -like "*$text*") -or ($o.Status -like "*$text*")
        }.GetNewClosure()
    }
})

# ------------------------------------------------------------------ #
# Go
# ------------------------------------------------------------------ #
$authModule = Get-Module Microsoft.Graph.Authentication
Write-Log "Microsoft.Graph.Authentication version: $($authModule.Version)"
if (@(Get-Module -ListAvailable Microsoft.Graph.Authentication).Count -gt 1) {
    Write-Log "Multiple versions of Microsoft.Graph.Authentication are installed. Mixed versions are a known cause of repeated login prompts - consider cleaning up old versions." 'WARN'
}
Write-Log "Ready. Step 1: Connect. Step 2: Load / Re-check apps. Step 3: select apps and Update."
Write-Log "Tip: 'Preview only (WhatIf)' is ON by default - untick it to actually write changes."
[void]$Window.ShowDialog()
