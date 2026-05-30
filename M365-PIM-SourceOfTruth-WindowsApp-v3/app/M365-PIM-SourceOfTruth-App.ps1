#requires -Version 7.0
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Xaml

$ErrorActionPreference = "Stop"
$Script:PackageRoot = Split-Path -Parent (Split-Path -Parent $PSCommandPath)
$Script:ExportScript = Join-Path $Script:PackageRoot "tools\Export-M365-Entra-PIM-SourceOfTruth.ps1"
$Script:DefaultOutputRoot = "C:\Temp\M365-Entra-Role-Audit"
$Script:CurrentJsonPath = $null
$Script:CurrentData = $null
$Script:AllRows = @{}

[xml]$Xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="M365 PIM Source of Truth" Height="880" Width="1380" MinHeight="720" MinWidth="1100"
        WindowStartupLocation="CenterScreen" Background="#071325">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="12,8"/>
      <Setter Property="Margin" Value="4"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="Background" Value="#243B63"/>
      <Setter Property="BorderBrush" Value="#3E5F95"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="8"/>
      <Setter Property="Margin" Value="4"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#111827"/>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Padding" Value="6"/>
      <Setter Property="Margin" Value="4"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#111827"/>
    </Style>
    <Style TargetType="DataGrid">
      <Setter Property="Background" Value="#0B1E36"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="RowBackground" Value="#102A4A"/>
      <Setter Property="AlternatingRowBackground" Value="#0B223D"/>
      <Setter Property="GridLinesVisibility" Value="Horizontal"/>
      <Setter Property="HeadersVisibility" Value="Column"/>
      <Setter Property="CanUserAddRows" Value="False"/>
      <Setter Property="IsReadOnly" Value="True"/>
      <Setter Property="AutoGenerateColumns" Value="True"/>
      <Setter Property="Margin" Value="8"/>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="#0A182C" BorderBrush="#263D61" BorderThickness="0,0,0,1" Padding="16">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <StackPanel>
          <TextBlock Text="M365 / Entra PIM Source of Truth" FontSize="24" FontWeight="Bold" Foreground="White"/>
          <TextBlock Name="MetadataText" Text="Load or run an export to begin. Source of truth: Microsoft Graph JSON." FontSize="13" Foreground="#B8C7DA" Margin="0,6,0,0"/>
        </StackPanel>
        <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
          <Button Name="RunExportButton" Content="Run Microsoft Graph Export" Background="#6F39F6"/>
          <Button Name="LoadLatestButton" Content="Load Latest JSON"/>
          <Button Name="LoadFileButton" Content="Open JSON File"/>
          <Button Name="OpenFolderButton" Content="Open Output Folder"/>
        </StackPanel>
      </Grid>
    </Border>

    <Grid Grid.Row="1" Margin="12">
      <TabControl Name="MainTabs" Background="#071325" Foreground="White">
        <TabItem Header="Visual Overview">
          <Grid Margin="8">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="2*"/>
              <ColumnDefinition Width="1*"/>
            </Grid.ColumnDefinitions>
            <ScrollViewer Grid.Column="0" VerticalScrollBarVisibility="Auto">
              <StackPanel Name="VisualHost"/>
            </ScrollViewer>
            <Border Grid.Column="1" Margin="12,0,0,0" Background="#0A182C" BorderBrush="#263D61" BorderThickness="1" CornerRadius="14" Padding="16">
              <ScrollViewer VerticalScrollBarVisibility="Auto">
                <StackPanel>
                  <TextBlock Text="Selected Object" FontSize="20" FontWeight="Bold" Foreground="White"/>
                  <TextBlock Name="SelectedObjectTitle" Text="Select a role, group, or assignment card." Foreground="#B8C7DA" Margin="0,8,0,10" TextWrapping="Wrap"/>
                  <TextBox Name="SelectedObjectDetails" MinHeight="580" TextWrapping="Wrap" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12" IsReadOnly="True"/>
                </StackPanel>
              </ScrollViewer>
            </Border>
          </Grid>
        </TabItem>

        <TabItem Header="Role Definitions">
          <DockPanel>
            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="8">
              <TextBox Name="RoleSearchBox" Width="360" ToolTip="Search role name, description, actions"/>
              <ComboBox Name="RolePrivilegedFilter" Width="210">
                <ComboBoxItem Content="All roles" IsSelected="True"/>
                <ComboBoxItem Content="Microsoft privileged only"/>
                <ComboBoxItem Content="Non-privileged only"/>
              </ComboBox>
              <Button Name="ExportRolesButton" Content="Export Visible Rows"/>
            </StackPanel>
            <DataGrid Name="RolesGrid"/>
          </DockPanel>
        </TabItem>

        <TabItem Header="Assignments">
          <DockPanel>
            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="8">
              <TextBox Name="AssignmentSearchBox" Width="360" ToolTip="Search principal, role, UPN, state"/>
              <ComboBox Name="AssignmentStateFilter" Width="190">
                <ComboBoxItem Content="All states" IsSelected="True"/>
                <ComboBoxItem Content="Active"/>
                <ComboBoxItem Content="Eligible"/>
              </ComboBox>
              <ComboBox Name="AssignmentSourceFilter" Width="260">
                <ComboBoxItem Content="All sources" IsSelected="True"/>
                <ComboBoxItem Content="Microsoft Entra Directory Roles"/>
                <ComboBoxItem Content="Microsoft Entra PIM for Groups"/>
              </ComboBox>
              <Button Name="ExportAssignmentsButton" Content="Export Visible Rows"/>
            </StackPanel>
            <DataGrid Name="AssignmentsGrid"/>
          </DockPanel>
        </TabItem>

        <TabItem Header="Role-Assignable Groups">
          <DockPanel>
            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="8">
              <TextBox Name="GroupSearchBox" Width="360" ToolTip="Search group name, mail, id"/>
              <Button Name="ExportGroupsButton" Content="Export Visible Rows"/>
            </StackPanel>
            <DataGrid Name="GroupsGrid"/>
          </DockPanel>
        </TabItem>

        <TabItem Header="PIM for Groups">
          <DockPanel>
            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="8">
              <TextBox Name="PimGroupSearchBox" Width="360" ToolTip="Search group, principal, access type"/>
              <ComboBox Name="PimGroupStateFilter" Width="190">
                <ComboBoxItem Content="All states" IsSelected="True"/>
                <ComboBoxItem Content="Active"/>
                <ComboBoxItem Content="Eligible"/>
              </ComboBox>
              <Button Name="ExportPimGroupsButton" Content="Export Visible Rows"/>
            </StackPanel>
            <DataGrid Name="PimGroupsGrid"/>
          </DockPanel>
        </TabItem>

        <TabItem Header="Most Privileged Principals">
          <DockPanel>
            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="8">
              <TextBox Name="PrincipalSearchBox" Width="360" ToolTip="Search principal, UPN, role"/>
              <Button Name="ExportPrincipalsButton" Content="Export Visible Rows"/>
            </StackPanel>
            <DataGrid Name="PrincipalsGrid"/>
          </DockPanel>
        </TabItem>

        <TabItem Header="Summary / Errors">
          <Grid Margin="8">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="1*"/>
              <ColumnDefinition Width="1*"/>
            </Grid.ColumnDefinitions>
            <GroupBox Header="Summary" Foreground="White" Margin="4">
              <TextBox Name="SummaryText" TextWrapping="Wrap" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12" IsReadOnly="True"/>
            </GroupBox>
            <GroupBox Header="Export Errors" Grid.Column="1" Foreground="White" Margin="4">
              <DataGrid Name="ErrorsGrid"/>
            </GroupBox>
          </Grid>
        </TabItem>

        <TabItem Header="Raw JSON">
          <DockPanel>
            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="8">
              <Button Name="CopyJsonPathButton" Content="Copy JSON Path"/>
            </StackPanel>
            <TextBox Name="RawJsonText" Margin="8" TextWrapping="NoWrap" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12" IsReadOnly="True"/>
          </DockPanel>
        </TabItem>
      </TabControl>
    </Grid>

    <Border Grid.Row="2" Background="#0A182C" BorderBrush="#263D61" BorderThickness="0,1,0,0" Padding="10">
      <TextBlock Name="StatusText" Text="Ready." Foreground="#B8C7DA"/>
    </Border>
  </Grid>
</Window>
"@

$Reader = New-Object System.Xml.XmlNodeReader $Xaml
$Window = [Windows.Markup.XamlReader]::Load($Reader)

function Find-Control([string]$Name) { $Window.FindName($Name) }

$Controls = @{}
@(
    'MetadataText','RunExportButton','LoadLatestButton','LoadFileButton','OpenFolderButton','VisualHost','SelectedObjectTitle','SelectedObjectDetails',
    'RoleSearchBox','RolePrivilegedFilter','ExportRolesButton','RolesGrid','AssignmentSearchBox','AssignmentStateFilter','AssignmentSourceFilter','ExportAssignmentsButton','AssignmentsGrid',
    'GroupSearchBox','ExportGroupsButton','GroupsGrid','PimGroupSearchBox','PimGroupStateFilter','ExportPimGroupsButton','PimGroupsGrid','PrincipalSearchBox','ExportPrincipalsButton','PrincipalsGrid',
    'SummaryText','ErrorsGrid','CopyJsonPathButton','RawJsonText','StatusText','MainTabs'
) | ForEach-Object { $Controls[$_] = Find-Control $_ }

function Set-Status {
    param([string]$Message, [string]$Color = '#B8C7DA')
    $Controls.StatusText.Text = $Message
    $Controls.StatusText.Foreground = $Color
}

function Convert-ToArray($Value) {
    if ($null -eq $Value) { return @() }
    if ($Value -is [System.Array]) { return @($Value) }
    return @($Value)
}

function Convert-ObjectToDisplayText {
    param($Object)
    if ($null -eq $Object) { return '' }
    return ($Object | ConvertTo-Json -Depth 20)
}

function New-DisplayRow {
    param([hashtable]$Values)
    $Obj = [PSCustomObject]$Values
    return $Obj
}

function Get-LatestJson {
    param([string]$Root = $Script:DefaultOutputRoot)
    if (-not (Test-Path $Root)) { return $null }
    Get-ChildItem -Path $Root -Recurse -Filter 'M365-Entra-PIM-SourceOfTruth.json' -File -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1
}

function Select-JsonFile {
    Add-Type -AssemblyName System.Windows.Forms
    $Dialog = New-Object System.Windows.Forms.OpenFileDialog
    $Dialog.Filter = 'M365 PIM Source JSON|M365-Entra-PIM-SourceOfTruth.json|JSON files|*.json|All files|*.*'
    $Dialog.Title = 'Open M365-Entra-PIM-SourceOfTruth.json'
    if ($Dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $Dialog.FileName }
    return $null
}

function Export-RowsToCsv {
    param($Rows, [string]$DefaultName)
    if (-not $Rows -or @($Rows).Count -eq 0) {
        [System.Windows.MessageBox]::Show('There are no visible rows to export.', 'Export CSV', 'OK', 'Information') | Out-Null
        return
    }
    Add-Type -AssemblyName System.Windows.Forms
    $Dialog = New-Object System.Windows.Forms.SaveFileDialog
    $Dialog.Filter = 'CSV files|*.csv|All files|*.*'
    $Dialog.FileName = $DefaultName
    if ($Dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Rows | Export-Csv -Path $Dialog.FileName -NoTypeInformation -Encoding UTF8
        Set-Status "Exported CSV: $($Dialog.FileName)" '#89F0B8'
    }
}

function Set-GridRows {
    param([string]$Name, $Rows)
    $Controls[$Name].ItemsSource = $null
    $Controls[$Name].ItemsSource = @($Rows)
}

function Get-SearchText($Obj) {
    if ($null -eq $Obj) { return '' }
    (($Obj.PSObject.Properties | ForEach-Object { [string]$_.Value }) -join ' ').ToLowerInvariant()
}

function Filter-Roles {
    $Rows = @($Script:AllRows.Roles)
    $Search = ($Controls.RoleSearchBox.Text).ToLowerInvariant()
    $Filter = ($Controls.RolePrivilegedFilter.SelectedItem.Content)
    if ($Search) { $Rows = $Rows | Where-Object { (Get-SearchText $_).Contains($Search) } }
    if ($Filter -eq 'Microsoft privileged only') { $Rows = $Rows | Where-Object { $_.IsPrivileged -eq $true -or $_.IsPrivileged -eq 'True' } }
    if ($Filter -eq 'Non-privileged only') { $Rows = $Rows | Where-Object { -not ($_.IsPrivileged -eq $true -or $_.IsPrivileged -eq 'True') } }
    Set-GridRows 'RolesGrid' $Rows
}

function Filter-Assignments {
    $Rows = @($Script:AllRows.Assignments)
    $Search = ($Controls.AssignmentSearchBox.Text).ToLowerInvariant()
    $State = ($Controls.AssignmentStateFilter.SelectedItem.Content)
    $Source = ($Controls.AssignmentSourceFilter.SelectedItem.Content)
    if ($Search) { $Rows = $Rows | Where-Object { (Get-SearchText $_).Contains($Search) } }
    if ($State -ne 'All states') { $Rows = $Rows | Where-Object { $_.AssignmentState -eq $State } }
    if ($Source -ne 'All sources') { $Rows = $Rows | Where-Object { $_.SourceSystem -eq $Source } }
    Set-GridRows 'AssignmentsGrid' $Rows
}

function Filter-Groups {
    $Rows = @($Script:AllRows.Groups)
    $Search = ($Controls.GroupSearchBox.Text).ToLowerInvariant()
    if ($Search) { $Rows = $Rows | Where-Object { (Get-SearchText $_).Contains($Search) } }
    Set-GridRows 'GroupsGrid' $Rows
}

function Filter-PimGroups {
    $Rows = @($Script:AllRows.PimGroups)
    $Search = ($Controls.PimGroupSearchBox.Text).ToLowerInvariant()
    $State = ($Controls.PimGroupStateFilter.SelectedItem.Content)
    if ($Search) { $Rows = $Rows | Where-Object { (Get-SearchText $_).Contains($Search) } }
    if ($State -ne 'All states') { $Rows = $Rows | Where-Object { $_.AssignmentState -eq $State } }
    Set-GridRows 'PimGroupsGrid' $Rows
}

function Filter-Principals {
    $Rows = @($Script:AllRows.Principals)
    $Search = ($Controls.PrincipalSearchBox.Text).ToLowerInvariant()
    if ($Search) { $Rows = $Rows | Where-Object { (Get-SearchText $_).Contains($Search) } }
    Set-GridRows 'PrincipalsGrid' $Rows
}

function Show-ObjectDetails {
    param([string]$Title, $Object)
    $Controls.SelectedObjectTitle.Text = $Title
    $Controls.SelectedObjectDetails.Text = Convert-ObjectToDisplayText $Object
}

function New-CardButton {
    param(
        [string]$Title,
        [string]$Subtitle,
        [string]$Badge,
        [string]$Color,
        $Object
    )
    $Button = New-Object System.Windows.Controls.Button
    $Button.Width = 205
    $Button.MinHeight = 88
    $Button.Margin = '6'
    $Button.Background = $Color
    $Button.BorderBrush = '#FFFFFF'
    $Button.Foreground = 'White'
    $Button.Tag = $Object

    $Panel = New-Object System.Windows.Controls.StackPanel
    $Panel.Margin = '4'

    $TitleBlock = New-Object System.Windows.Controls.TextBlock
    $TitleBlock.Text = $Title
    $TitleBlock.FontSize = 14
    $TitleBlock.FontWeight = 'Bold'
    $TitleBlock.Foreground = 'White'
    $TitleBlock.TextWrapping = 'Wrap'
    $Panel.Children.Add($TitleBlock) | Out-Null

    if ($Subtitle) {
        $SubBlock = New-Object System.Windows.Controls.TextBlock
        $SubBlock.Text = $Subtitle
        $SubBlock.FontSize = 11
        $SubBlock.Foreground = '#E6EEF8'
        $SubBlock.TextWrapping = 'Wrap'
        $SubBlock.Margin = '0,4,0,0'
        $Panel.Children.Add($SubBlock) | Out-Null
    }

    if ($Badge) {
        $BadgeBlock = New-Object System.Windows.Controls.TextBlock
        $BadgeBlock.Text = $Badge
        $BadgeBlock.FontSize = 11
        $BadgeBlock.Foreground = '#FFFFFF'
        $BadgeBlock.FontWeight = 'SemiBold'
        $BadgeBlock.Margin = '0,6,0,0'
        $Panel.Children.Add($BadgeBlock) | Out-Null
    }

    $Button.Content = $Panel
    $Button.Add_Click({
        $Obj = $this.Tag
        $Name = $Obj.DisplayName
        if (-not $Name) { $Name = $Obj.PrivilegedObjectName }
        if (-not $Name) { $Name = $Obj.GroupDisplayName }
        if (-not $Name) { $Name = $Obj.PrincipalDisplayName }
        Show-ObjectDetails -Title $Name -Object $Obj
    })
    return $Button
}

function Add-Lane {
    param([string]$Title, [string]$Subtitle, $Items, [string]$Color, [scriptblock]$CardFactory)
    $Border = New-Object System.Windows.Controls.Border
    $Border.Background = '#0A182C'
    $Border.BorderBrush = '#263D61'
    $Border.BorderThickness = '1'
    $Border.CornerRadius = '14'
    $Border.Margin = '0,0,0,14'
    $Border.Padding = '14'

    $Stack = New-Object System.Windows.Controls.StackPanel
    $Header = New-Object System.Windows.Controls.TextBlock
    $Header.Text = $Title
    $Header.FontSize = 19
    $Header.FontWeight = 'Bold'
    $Header.Foreground = 'White'
    $Stack.Children.Add($Header) | Out-Null

    $Sub = New-Object System.Windows.Controls.TextBlock
    $Sub.Text = $Subtitle
    $Sub.FontSize = 12
    $Sub.Foreground = '#B8C7DA'
    $Sub.TextWrapping = 'Wrap'
    $Sub.Margin = '0,4,0,10'
    $Stack.Children.Add($Sub) | Out-Null

    $Wrap = New-Object System.Windows.Controls.WrapPanel
    $Wrap.HorizontalAlignment = 'Stretch'

    foreach ($Item in @($Items)) {
        $Card = & $CardFactory $Item $Color
        $Wrap.Children.Add($Card) | Out-Null
    }
    if (@($Items).Count -eq 0) {
        $Empty = New-Object System.Windows.Controls.TextBlock
        $Empty.Text = 'No data returned for this section.'
        $Empty.Foreground = '#B8C7DA'
        $Empty.Margin = '6'
        $Wrap.Children.Add($Empty) | Out-Null
    }

    $Stack.Children.Add($Wrap) | Out-Null
    $Border.Child = $Stack
    $Controls.VisualHost.Children.Add($Border) | Out-Null
}

function Build-VisualOverview {
    $Controls.VisualHost.Children.Clear()
    $Data = $Script:CurrentData
    if (-not $Data) { return }

    $PrivRoles = Convert-ToArray $Data.microsoftPrivilegedRoleDefinitions
    $OtherRoles = Convert-ToArray $Data.microsoftDefinedRoleDefinitions | Where-Object { -not ($_.IsPrivileged -eq $true -or $_.IsPrivileged -eq 'True') }
    $Groups = Convert-ToArray $Data.roleAssignableGroups
    $PimGroups = @(Convert-ToArray $Data.pimForGroups.active) + @(Convert-ToArray $Data.pimForGroups.eligible)

    Add-Lane -Title 'Microsoft Privileged Roles' -Subtitle 'Roles Microsoft marks as privileged through Graph role definition metadata.' -Items $PrivRoles -Color '#B91C1C' -CardFactory {
        param($Item, $Color)
        New-CardButton -Title $Item.DisplayName -Subtitle "Actions: $($Item.AllowedResourceActionsCount)" -Badge "IsPrivileged: $($Item.IsPrivileged)" -Color $Color -Object $Item
    }
    Add-Lane -Title 'Other Microsoft Directory Roles' -Subtitle 'Directory roles returned by Microsoft Graph that are not marked privileged.' -Items $OtherRoles -Color '#1D4ED8' -CardFactory {
        param($Item, $Color)
        New-CardButton -Title $Item.DisplayName -Subtitle "Built-in: $($Item.IsBuiltIn)" -Badge "Actions: $($Item.AllowedResourceActionsCount)" -Color $Color -Object $Item
    }
    Add-Lane -Title 'Role-Assignable Groups' -Subtitle 'Groups where Microsoft Graph reports isAssignableToRole = true.' -Items $Groups -Color '#92400E' -CardFactory {
        param($Item, $Color)
        New-CardButton -Title $Item.DisplayName -Subtitle $Item.Mail -Badge "Role assignable" -Color $Color -Object $Item
    }
    Add-Lane -Title 'PIM for Groups Assignments' -Subtitle 'Active and eligible PIM for Groups membership/ownership schedule instances.' -Items $PimGroups -Color '#5B21B6' -CardFactory {
        param($Item, $Color)
        New-CardButton -Title $Item.GroupDisplayName -Subtitle $Item.PrincipalDisplayName -Badge "$($Item.AssignmentState) $($Item.AccessId)" -Color $Color -Object $Item
    }
}

function Convert-RoleRows {
    param($Roles)
    foreach ($Role in Convert-ToArray $Roles) {
        New-DisplayRow @{
            DisplayName = $Role.DisplayName
            IsPrivileged = $Role.IsPrivileged
            IsBuiltIn = $Role.IsBuiltIn
            IsEnabled = $Role.IsEnabled
            AllowedResourceActionsCount = $Role.AllowedResourceActionsCount
            RoleDefinitionId = $Role.RoleDefinitionId
            TemplateId = $Role.TemplateId
            Description = $Role.Description
            Source = $Role.ClassificationSource
        }
    }
}

function Convert-AssignmentRows {
    param($Assignments)
    foreach ($A in Convert-ToArray $Assignments) {
        New-DisplayRow @{
            SourceSystem = $A.SourceSystem
            AssignmentState = $A.AssignmentState
            RoleOrObject = $(if($A.RoleDisplayName){$A.RoleDisplayName}else{$A.PrivilegedObjectName})
            PrincipalDisplayName = $A.PrincipalDisplayName
            PrincipalUPN = $A.PrincipalUserPrincipalName
            PrincipalMail = $A.PrincipalMail
            PrincipalType = $A.PrincipalType
            PrincipalId = $A.PrincipalId
            MemberType = $A.MemberType
            AccessType = $A.AccessType
            Scope = $(if($A.DirectoryScopeId){$A.DirectoryScopeId}else{$A.Scope})
            StartDateTime = $A.StartDateTime
            EndDateTime = $A.EndDateTime
            ScheduleInstanceId = $(if($A.ScheduleInstanceId){$A.ScheduleInstanceId}else{$A.SourceScheduleInstanceId})
        }
    }
}

function Convert-GroupRows {
    param($Groups)
    foreach ($G in Convert-ToArray $Groups) {
        New-DisplayRow @{
            DisplayName = $G.DisplayName
            GroupId = $G.GroupId
            Mail = $G.Mail
            MailEnabled = $G.MailEnabled
            SecurityEnabled = $G.SecurityEnabled
            IsAssignableToRole = $G.IsAssignableToRole
            OnPremisesSyncEnabled = $G.OnPremisesSyncEnabled
            CreatedDateTime = $G.CreatedDateTime
            Description = $G.Description
        }
    }
}

function Convert-PimGroupRows {
    param($Assignments)
    foreach ($A in Convert-ToArray $Assignments) {
        New-DisplayRow @{
            AssignmentState = $A.AssignmentState
            GroupDisplayName = $A.GroupDisplayName
            GroupId = $A.GroupId
            GroupIsRoleAssignable = $A.GroupIsRoleAssignable
            AccessId = $A.AccessId
            MemberType = $A.MemberType
            PrincipalDisplayName = $A.PrincipalDisplayName
            PrincipalUPN = $A.PrincipalUserPrincipalName
            PrincipalMail = $A.PrincipalMail
            PrincipalType = $A.PrincipalType
            PrincipalId = $A.PrincipalId
            StartDateTime = $A.StartDateTime
            EndDateTime = $A.EndDateTime
            ScheduleInstanceId = $A.ScheduleInstanceId
        }
    }
}

function Convert-PrincipalRows {
    param($Principals)
    foreach ($P in Convert-ToArray $Principals) {
        New-DisplayRow @{
            PrincipalDisplayName = $P.PrincipalDisplayName
            PrincipalUPN = $P.PrincipalUserPrincipalName
            PrincipalMail = $P.PrincipalMail
            PrincipalType = $P.PrincipalType
            PrincipalId = $P.PrincipalId
            DirectAssignmentCount = $P.DirectAssignmentCount
            GroupAssignmentCount = $P.GroupAssignmentCount
            ActiveAssignmentCount = $P.ActiveAssignmentCount
            EligibleAssignmentCount = $P.EligibleAssignmentCount
            PrivilegedRoleAssignmentCount = $P.PrivilegedRoleAssignmentCount
            AssignedObjects = ($P.AssignedObjects -join '; ')
        }
    }
}

function Load-SourceJson {
    param([string]$Path)
    if (-not (Test-Path $Path)) { throw "JSON file not found: $Path" }
    Set-Status "Loading JSON: $Path" '#B8C7DA'
    $Raw = Get-Content -Path $Path -Raw -Encoding UTF8
    $Data = $Raw | ConvertFrom-Json -Depth 100
    $Script:CurrentJsonPath = $Path
    $Script:CurrentData = $Data

    $Script:AllRows.Roles = @(Convert-RoleRows $Data.microsoftDefinedRoleDefinitions)
    $Script:AllRows.Assignments = @(Convert-AssignmentRows $Data.combinedPrivilegeAssignments)
    if (@($Script:AllRows.Assignments).Count -eq 0) {
        $Script:AllRows.Assignments = @(Convert-AssignmentRows $Data.directoryRoleAssignments.combined)
    }
    $Script:AllRows.Groups = @(Convert-GroupRows $Data.roleAssignableGroups)
    $Script:AllRows.PimGroups = @(Convert-PimGroupRows (@(Convert-ToArray $Data.pimForGroups.active) + @(Convert-ToArray $Data.pimForGroups.eligible)))
    $Script:AllRows.Principals = @(Convert-PrincipalRows $Data.mostPrivilegedPrincipals)
    $Script:AllRows.Errors = @(Convert-ToArray $Data.exportErrors)

    Filter-Roles
    Filter-Assignments
    Filter-Groups
    Filter-PimGroups
    Filter-Principals
    Set-GridRows 'ErrorsGrid' $Script:AllRows.Errors

    $Controls.RawJsonText.Text = $Raw
    $Controls.SummaryText.Text = Convert-ObjectToDisplayText $Data.summary
    $Controls.MetadataText.Text = "Tenant: $($Data.metadata.tenantName) | Exported by: $($Data.metadata.exportedBy) | Generated: $($Data.metadata.generatedAt) | Source: $($Data.metadata.sourceOfTruth)"
    Build-VisualOverview
    Show-ObjectDetails -Title 'Loaded source file' -Object ([PSCustomObject]@{ JsonPath = $Path; Metadata = $Data.metadata; Summary = $Data.summary })
    Set-Status "Loaded: $Path" '#89F0B8'
}

function Run-GraphExport {
    if (-not (Test-Path $Script:ExportScript)) { throw "Export script not found: $Script:ExportScript" }
    $Controls.RunExportButton.IsEnabled = $false
    try {
        Set-Status 'Running Microsoft Graph export. Complete the sign-in prompts if shown.' '#FFD166'
        $Pwsh = (Get-Command pwsh.exe -ErrorAction Stop).Source
        $Process = Start-Process -FilePath $Pwsh -ArgumentList @('-ExecutionPolicy','Bypass','-NoLogo','-File',"`"$Script:ExportScript`"") -Wait -PassThru -WindowStyle Normal
        if ($Process.ExitCode -ne 0) { throw "Graph export exited with code $($Process.ExitCode)." }
        $Latest = Get-LatestJson
        if (-not $Latest) { throw "Export completed, but no M365-Entra-PIM-SourceOfTruth.json was found under $Script:DefaultOutputRoot." }
        Load-SourceJson -Path $Latest.FullName
    }
    finally {
        $Controls.RunExportButton.IsEnabled = $true
    }
}

$Controls.RunExportButton.Add_Click({ try { Run-GraphExport } catch { Set-Status $_.Exception.Message '#FF9AA2'; [System.Windows.MessageBox]::Show($_.Exception.Message, 'Run Export Failed', 'OK', 'Error') | Out-Null } })
$Controls.LoadLatestButton.Add_Click({ try { $Latest = Get-LatestJson; if(-not $Latest){ throw "No source JSON found under $Script:DefaultOutputRoot" }; Load-SourceJson $Latest.FullName } catch { Set-Status $_.Exception.Message '#FF9AA2'; [System.Windows.MessageBox]::Show($_.Exception.Message, 'Load Failed', 'OK', 'Error') | Out-Null } })
$Controls.LoadFileButton.Add_Click({ try { $File = Select-JsonFile; if($File){ Load-SourceJson $File } } catch { Set-Status $_.Exception.Message '#FF9AA2'; [System.Windows.MessageBox]::Show($_.Exception.Message, 'Load Failed', 'OK', 'Error') | Out-Null } })
$Controls.OpenFolderButton.Add_Click({ if(Test-Path $Script:DefaultOutputRoot){ Start-Process $Script:DefaultOutputRoot } else { [System.Windows.MessageBox]::Show("Output folder does not exist yet: $Script:DefaultOutputRoot", 'Open Folder', 'OK', 'Information') | Out-Null } })
$Controls.CopyJsonPathButton.Add_Click({ if($Script:CurrentJsonPath){ Set-Clipboard -Value $Script:CurrentJsonPath; Set-Status 'Copied JSON path to clipboard.' '#89F0B8' } })

$Controls.RoleSearchBox.Add_TextChanged({ Filter-Roles })
$Controls.RolePrivilegedFilter.Add_SelectionChanged({ Filter-Roles })
$Controls.AssignmentSearchBox.Add_TextChanged({ Filter-Assignments })
$Controls.AssignmentStateFilter.Add_SelectionChanged({ Filter-Assignments })
$Controls.AssignmentSourceFilter.Add_SelectionChanged({ Filter-Assignments })
$Controls.GroupSearchBox.Add_TextChanged({ Filter-Groups })
$Controls.PimGroupSearchBox.Add_TextChanged({ Filter-PimGroups })
$Controls.PimGroupStateFilter.Add_SelectionChanged({ Filter-PimGroups })
$Controls.PrincipalSearchBox.Add_TextChanged({ Filter-Principals })

$Controls.ExportRolesButton.Add_Click({ Export-RowsToCsv -Rows @($Controls.RolesGrid.ItemsSource) -DefaultName 'M365-PIM-RoleDefinitions-Visible.csv' })
$Controls.ExportAssignmentsButton.Add_Click({ Export-RowsToCsv -Rows @($Controls.AssignmentsGrid.ItemsSource) -DefaultName 'M365-PIM-Assignments-Visible.csv' })
$Controls.ExportGroupsButton.Add_Click({ Export-RowsToCsv -Rows @($Controls.GroupsGrid.ItemsSource) -DefaultName 'M365-PIM-RoleAssignableGroups-Visible.csv' })
$Controls.ExportPimGroupsButton.Add_Click({ Export-RowsToCsv -Rows @($Controls.PimGroupsGrid.ItemsSource) -DefaultName 'M365-PIM-Groups-Visible.csv' })
$Controls.ExportPrincipalsButton.Add_Click({ Export-RowsToCsv -Rows @($Controls.PrincipalsGrid.ItemsSource) -DefaultName 'M365-PIM-MostPrivilegedPrincipals-Visible.csv' })

foreach ($GridName in @('RolesGrid','AssignmentsGrid','GroupsGrid','PimGroupsGrid','PrincipalsGrid','ErrorsGrid')) {
    $Grid = $Controls[$GridName]
    $Grid.Add_MouseDoubleClick({
        if ($this.SelectedItem) {
            $Title = $this.SelectedItem.DisplayName
            if(-not $Title){ $Title = $this.SelectedItem.RoleOrObject }
            if(-not $Title){ $Title = $this.SelectedItem.GroupDisplayName }
            if(-not $Title){ $Title = $this.SelectedItem.PrincipalDisplayName }
            if(-not $Title){ $Title = 'Selected row' }
            Show-ObjectDetails -Title $Title -Object $this.SelectedItem
            $Controls.MainTabs.SelectedIndex = 0
        }
    })
}

$LatestAtLaunch = Get-LatestJson
if ($LatestAtLaunch) {
    try { Load-SourceJson -Path $LatestAtLaunch.FullName } catch { Set-Status "Latest JSON was found but could not load: $($_.Exception.Message)" '#FF9AA2' }
}
else {
    Set-Status "Ready. Run Microsoft Graph Export or open an existing JSON file." '#B8C7DA'
}

$Window.ShowDialog() | Out-Null
