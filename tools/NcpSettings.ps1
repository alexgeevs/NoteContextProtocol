# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# NCP permissions editor (WPF). Run with Windows PowerShell 5.1:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File tools\NcpSettings.ps1 [-ConfigPath <file>]
# Sets a default for everything, then overrides per notebook and per section. Saves the same
# settings file the server reads (the server picks up changes on its next tool call).
param(
    [string]$ConfigPath = '',   # default: the same file the server uses (see Resolve-NcpConfigPath)
    [string]$SnapshotPath = '',  # testing aid: render the window to a PNG and exit
    [int]$SnapshotTab = 0,
    [switch]$SelfTestDelete,    # testing aid: drive the delete confirmation dialog
    [switch]$SelfTest           # testing aid: check that saving would not change any effective permission
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Data
$lib = Join-Path (Split-Path $PSScriptRoot -Parent) 'server\lib'
. (Join-Path $lib 'Json.ps1'); . (Join-Path $lib 'Config.ps1'); . (Join-Path $lib 'OneNoteCom.ps1')
$ConfigPath = Resolve-NcpConfigPath $ConfigPath (Split-Path $PSScriptRoot -Parent)

$Ops = @('create_section', 'create_page', 'insert', 'delete_inserted', 'delete')
$OrdinaryOps = @('create_section', 'create_page', 'insert', 'delete_inserted')   # what "*" grants; never 'delete'
$OpCols = @{ create_section = 'CS'; create_page = 'CP'; insert = 'INS'; delete_inserted = 'DEL'; delete = 'DELX' }

# ---------- data ----------

function Get-NcpLocations {
    # Notebooks and sections (with section-group paths) as currently open in OneNote.
    $doc = Get-NcpHierarchyXml '' 3
    $ns = New-NcpNs $doc
    $list = @()
    foreach ($nb in $doc.SelectNodes('//one:Notebook', $ns)) {
        $list += @{ kind = 'notebook'; notebook = $nb.name; path = '' }
        foreach ($sec in $nb.SelectNodes('.//one:Section', $ns)) {
            if ($sec.isInRecycleBin -eq 'true') { continue }
            $groups = @(); $p = $sec.ParentNode
            while ($p -and $p.LocalName -eq 'SectionGroup') { $groups = , $p.name + $groups; $p = $p.ParentNode }
            if ($groups -contains 'OneNote_RecycleBin') { continue }
            $list += @{ kind = 'section'; notebook = $nb.name; path = ((@($groups) + $sec.name) -join '/') }
        }
    }
    return $list
}

function ConvertTo-NcpLiteralPattern([string]$s) { return [Management.Automation.WildcardPattern]::Escape($s) }

function Get-NcpRuleMode($Rule) {
    if (-not [bool]$Rule['read']) { return 'Hidden' }
    if (@($Rule['write']).Count -eq 0) { return 'Read only' }
    return 'Read + write'
}

$script:Table = New-Object System.Data.DataTable 'perm'
foreach ($c in 'Key', 'Kind', 'Notebook', 'Path', 'Name', 'Mode', 'Effective') { [void]$script:Table.Columns.Add($c, [string]) }
foreach ($c in 'CS', 'CP', 'INS', 'DEL', 'DELX') { [void]$script:Table.Columns.Add($c, [bool]) }
$script:Extra = @()        # rules this editor does not manage (custom wildcards): kept as they are
$script:RawConfig = $null
$script:Dirty = $false
$script:Busy = $false

function Import-NcpEditorState {
    $script:Busy = $true
    $script:Table.Rows.Clear(); $script:Extra = @()
    $script:RawConfig = @{}
    if (Test-Path -LiteralPath $ConfigPath) { $script:RawConfig = ConvertFrom-NcpJson ([IO.File]::ReadAllText($ConfigPath)) }
    $rules = @(); if ($script:RawConfig -and $script:RawConfig.ContainsKey('permissions')) { $rules = @($script:RawConfig['permissions']) }
    $locs = Get-NcpLocations
    # Index the rules this editor understands: "*", "<notebook>/*", "<notebook>/<section path>".
    $byScope = @{}
    $known = @{ '*' = $true }
    foreach ($l in $locs) {
        if ($l.kind -eq 'notebook') { $known[(ConvertTo-NcpLiteralPattern $l.notebook) + '/*'] = $true }
        else { $known[(ConvertTo-NcpLiteralPattern ($l.notebook + '/' + $l.path))] = $true }
    }
    foreach ($r in $rules) {
        $s = [string]$r['scope']
        if ($known.ContainsKey($s)) { $byScope[$s] = $r } else { $script:Extra += $r }
    }
    $add = {
        param($key, $kind, $nb, $path, $name, $rule, $isDefault)
        $row = $script:Table.NewRow()
        $row.Key = $key; $row.Kind = $kind; $row.Notebook = $nb; $row.Path = $path; $row.Name = $name
        if ($rule) {
            $row.Mode = Get-NcpRuleMode $rule
            $w = @($rule['write'])
            foreach ($op in $Ops) { $row[$OpCols[$op]] = ($w -contains $op) -or ($op -ne 'delete' -and $w -contains '*') }
        } else {
            $row.Mode = if ($isDefault) { 'Read only' } else { 'Inherit' }
            foreach ($op in $Ops) { $row[$OpCols[$op]] = $false }
        }
        $script:Table.Rows.Add($row)
    }
    & $add '*' 'default' '' '' 'All notebooks (default)' $byScope['*'] $true
    foreach ($l in $locs) {
        if ($l.kind -eq 'notebook') {
            $k = (ConvertTo-NcpLiteralPattern $l.notebook) + '/*'
            & $add $k 'notebook' $l.notebook '' $l.notebook $byScope[$k] $false
        } else {
            $k = ConvertTo-NcpLiteralPattern ($l.notebook + '/' + $l.path)
            & $add $k 'section' $l.notebook $l.path ('        ' + ($l.path -replace '/', '  /  ')) $byScope[$k] $false
        }
    }
    $script:Busy = $false
    Update-NcpEffective
    $script:Dirty = $false
}

function Get-NcpEditorRules {
    # Default first, then rules kept as-is, then notebooks, then sections: the server applies the
    # LAST matching rule, so more specific rows win.
    $rules = New-Object System.Collections.ArrayList
    $rows = @($script:Table.Rows)
    $emit = {
        param($row)
        if ($row.Mode -eq 'Inherit') { return }
        $write = @()
        if ($row.Mode -eq 'Read + write') { foreach ($op in $Ops) { if ($row[$OpCols[$op]]) { $write += $op } } }
        [void]$rules.Add([ordered]@{ scope = $row.Key; read = ($row.Mode -ne 'Hidden'); write = $write })
    }
    foreach ($r in $rows) { if ($r.Kind -eq 'default') { & $emit $r } }
    foreach ($x in $script:Extra) { [void]$rules.Add([ordered]@{ scope = [string]$x['scope']; read = [bool]$x['read']; write = @($x['write']) }) }
    foreach ($r in $rows) { if ($r.Kind -eq 'notebook') { & $emit $r } }
    foreach ($r in $rows) { if ($r.Kind -eq 'section') { & $emit $r } }
    return , $rules.ToArray()
}

function Update-NcpEffective {
    if ($script:Busy) { return }
    $script:Busy = $true
    try {
        $cfg = @{ permissions = (Get-NcpEditorRules) }
        foreach ($row in $script:Table.Rows) {
            $perm = if ($row.Kind -eq 'default') { Get-NcpPermission $cfg '*' '*' } else { Get-NcpPermission $cfg $row.Notebook $row.Path }
            $w = @($perm.write)
            $short = @{ create_section = 'sections'; create_page = 'pages'; insert = 'insert'; delete_inserted = 'delete own'; delete = 'DELETE ANYTHING' }
            $row.Effective = if (-not $perm.read) { 'hidden' } elseif ($w.Count -eq 0) { 'read only' }
                elseif ($w -contains '*' -or @($OrdinaryOps | Where-Object { $w -notcontains $_ }).Count -eq 0) { 'read + all writes' + $(if ($w -contains 'delete') { ' + DELETE ANYTHING' }) }
                else { 'read + ' + ((@($w | ForEach-Object { $short[$_] })) -join ', ') }
        }
    } finally { $script:Busy = $false }
    $script:Dirty = $true
    if ($script:Window) { Update-NcpPreview }
}

function Format-NcpConfigJson($Raw, $Rules) {
    $q = { param($v) (ConvertTo-NcpJson $v) -replace '\\u0027', "'" }
    $lines = New-Object System.Collections.Generic.List[string]
    $keys = @(); if ($Raw) { $keys = @($Raw.Keys | Where-Object { $_ -ne 'permissions' }) }
    foreach ($k in $keys) { $lines.Add(('  {0}: {1}' -f (& $q $k), (& $q $Raw[$k]))) }
    $rl = @($Rules | ForEach-Object { '    ' + (& $q $_) })
    $lines.Add("  `"permissions`": [`r`n" + ($rl -join ",`r`n") + "`r`n  ]")
    return "{`r`n" + ($lines -join ",`r`n") + "`r`n}`r`n"
}

function Save-NcpEditorState {
    $text = Format-NcpConfigJson $script:RawConfig (Get-NcpEditorRules)
    $null = ConvertFrom-NcpJson $text   # must parse before anything is written
    if (Test-Path -LiteralPath $ConfigPath) { Copy-Item -LiteralPath $ConfigPath -Destination "$ConfigPath.bak" -Force }
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($ConfigPath))
    [IO.File]::WriteAllText($ConfigPath, $text, (New-Object Text.UTF8Encoding($false)))
    $script:Dirty = $false
}

# ---------- window ----------

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:sys="clr-namespace:System;assembly=mscorlib"
        Title="NCP: who can read and write your notes" Width="1220" Height="740"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13" Background="#FBFAF7">
  <Window.Resources>
    <x:Array x:Key="Modes" Type="sys:String">
      <sys:String>Inherit</sys:String><sys:String>Hidden</sys:String>
      <sys:String>Read only</sys:String><sys:String>Read + write</sys:String>
    </x:Array>
    <x:Array x:Key="DefaultModes" Type="sys:String">
      <sys:String>Hidden</sys:String><sys:String>Read only</sys:String><sys:String>Read + write</sys:String>
    </x:Array>
    <Style x:Key="OpBox" TargetType="CheckBox">
      <Setter Property="HorizontalAlignment" Value="Center"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="IsEnabled" Value="False"/>
      <Style.Triggers>
        <DataTrigger Binding="{Binding Mode}" Value="Read + write"><Setter Property="IsEnabled" Value="True"/></DataTrigger>
      </Style.Triggers>
    </Style>
  </Window.Resources>
  <TabControl Margin="8" Background="#FBFAF7">
  <TabItem Header="  Permissions  ">
  <DockPanel Margin="12">
    <StackPanel DockPanel.Dock="Top" Margin="0,0,0,10">
      <TextBlock FontSize="20" FontWeight="SemiBold" Text="Permissions"/>
      <TextBlock Foreground="#6B6760" TextWrapping="Wrap" Margin="0,4,0,0"
        Text="Set a default for everything, then override it for a notebook or a single section. 'Inherit' means: use the notebook's setting, or the default. Handwriting is never written or moved. 'Delete anything' is off unless you switch it on (you will be asked to type a confirmation), and deleting handwriting still needs your OK each time."/>
      <TextBlock x:Name="PathText" Foreground="#6B6760" Margin="0,4,0,0"/>
    </StackPanel>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,10,0,0" LastChildFill="False">
      <TextBlock x:Name="Status" DockPanel.Dock="Left" VerticalAlignment="Center" Foreground="#6B6760"/>
      <Button x:Name="CloseBtn" DockPanel.Dock="Right" Content="Close" Padding="16,6" Margin="8,0,0,0"/>
      <Button x:Name="SaveBtn" DockPanel.Dock="Right" Content="Save" Padding="16,6" Margin="8,0,0,0" FontWeight="SemiBold"/>
      <Button x:Name="ReloadBtn" DockPanel.Dock="Right" Content="Reload" Padding="16,6"/>
    </DockPanel>
    <Expander DockPanel.Dock="Bottom" Header="Show the rules that will be saved" Margin="0,8,0,0">
      <TextBox x:Name="Preview" IsReadOnly="True" FontFamily="Consolas" FontSize="12" Height="140"
               VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Margin="0,6,0,0"/>
    </Expander>
    <DataGrid x:Name="Grid" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False"
              CanUserSortColumns="False" HeadersVisibility="Column" GridLinesVisibility="Horizontal"
              HorizontalGridLinesBrush="#E4E0D8" RowHeight="28" SelectionMode="Single" Background="White"
              BorderBrush="#E4E0D8">
      <DataGrid.RowStyle>
        <Style TargetType="DataGridRow">
          <Style.Triggers>
            <DataTrigger Binding="{Binding Kind}" Value="default"><Setter Property="Background" Value="#F3E9F9"/><Setter Property="FontWeight" Value="SemiBold"/></DataTrigger>
            <DataTrigger Binding="{Binding Kind}" Value="notebook"><Setter Property="Background" Value="#F6F4EF"/><Setter Property="FontWeight" Value="SemiBold"/></DataTrigger>
          </Style.Triggers>
        </Style>
      </DataGrid.RowStyle>
      <DataGrid.Columns>
        <DataGridTextColumn Header="Notebook / section" Binding="{Binding Name}" IsReadOnly="True" Width="*" MinWidth="230"/>
        <DataGridTemplateColumn Header="Access" Width="130">
          <DataGridTemplateColumn.CellTemplate>
            <DataTemplate>
              <ComboBox x:Name="ModeBox" SelectedItem="{Binding Mode, UpdateSourceTrigger=PropertyChanged}" ItemsSource="{StaticResource Modes}" Margin="2"/>
              <DataTemplate.Triggers>
                <DataTrigger Binding="{Binding Kind}" Value="default"><Setter TargetName="ModeBox" Property="ItemsSource" Value="{StaticResource DefaultModes}"/></DataTrigger>
              </DataTemplate.Triggers>
            </DataTemplate>
          </DataGridTemplateColumn.CellTemplate>
        </DataGridTemplateColumn>
        <DataGridTemplateColumn Header="Create sections" Width="100"><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <CheckBox Style="{StaticResource OpBox}" IsChecked="{Binding CS, UpdateSourceTrigger=PropertyChanged}"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
        <DataGridTemplateColumn Header="Create pages" Width="90"><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <CheckBox Style="{StaticResource OpBox}" IsChecked="{Binding CP, UpdateSourceTrigger=PropertyChanged}"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
        <DataGridTemplateColumn Header="Insert content" Width="95"><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <CheckBox Style="{StaticResource OpBox}" IsChecked="{Binding INS, UpdateSourceTrigger=PropertyChanged}"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
        <DataGridTemplateColumn Header="Delete own inserts" Width="120"><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <CheckBox Style="{StaticResource OpBox}" IsChecked="{Binding DEL, UpdateSourceTrigger=PropertyChanged}"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
        <DataGridTemplateColumn Width="115"><DataGridTemplateColumn.Header><TextBlock Text="Delete anything" Foreground="#B3261E" FontWeight="SemiBold" ToolTip="Lets the AI delete existing content, pages and sections (to the recycle bin, after a backup). Off by default; handwriting still needs your OK each time."/></DataGridTemplateColumn.Header><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <CheckBox Style="{StaticResource OpBox}" IsChecked="{Binding DELX, UpdateSourceTrigger=PropertyChanged}"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
        <DataGridTextColumn Header="Result" Binding="{Binding Effective}" IsReadOnly="True" Width="260">
          <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="Foreground" Value="#6B6760"/><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
        </DataGridTextColumn>
      </DataGrid.Columns>
    </DataGrid>
  </DockPanel>
  </TabItem>
  <TabItem Header="  Change log  ">
    <Grid Margin="12">
      <Grid.ColumnDefinitions><ColumnDefinition Width="5*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="6*"/></Grid.ColumnDefinitions>
      <DockPanel Grid.Column="0">
        <StackPanel DockPanel.Dock="Top" Margin="0,0,0,10">
          <TextBlock FontSize="20" FontWeight="SemiBold" Text="Changes made through NCP"/>
          <TextBlock x:Name="LogPathText" Foreground="#6B6760" TextWrapping="Wrap" Margin="0,4,0,0"/>
        </StackPanel>
        <DockPanel DockPanel.Dock="Bottom" Margin="0,10,0,0" LastChildFill="False">
          <TextBlock x:Name="LogStatus" DockPanel.Dock="Left" VerticalAlignment="Center" Foreground="#6B6760"/>
          <Button x:Name="LogRefreshBtn" DockPanel.Dock="Right" Content="Refresh" Padding="16,6"/>
        </DockPanel>
        <DataGrid x:Name="LogGrid" AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False"
                  HeadersVisibility="Column" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#E4E0D8"
                  SelectionMode="Single" Background="White" BorderBrush="#E4E0D8" RowHeight="26">
          <DataGrid.Columns>
            <DataGridTextColumn Header="When" Binding="{Binding When}" Width="110"/>
            <DataGridTextColumn Header="What" Binding="{Binding Action}" Width="120"/>
            <DataGridTextColumn Header="Where" Binding="{Binding Where}" Width="*"/>
          </DataGrid.Columns>
        </DataGrid>
      </DockPanel>
      <DockPanel Grid.Column="2">
        <StackPanel DockPanel.Dock="Top">
          <TextBlock x:Name="LogTitle" FontSize="16" FontWeight="SemiBold" TextWrapping="Wrap" Text="Select a change"/>
          <TextBlock x:Name="LogDetails" Foreground="#6B6760" TextWrapping="Wrap" Margin="0,4,0,8"/>
          <WrapPanel Margin="0,0,0,10">
            <Button x:Name="OpenPageBtn" Content="Open page in OneNote" Padding="12,5" Margin="0,0,8,0" IsEnabled="False"/>
            <Button x:Name="OpenBackupBtn" Content="Show page backup" Padding="12,5" Margin="0,0,8,0" IsEnabled="False"/>
            <Button x:Name="OpenImagesBtn" Content="Open images folder" Padding="12,5" IsEnabled="False"/>
          </WrapPanel>
        </StackPanel>
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="10"/><ColumnDefinition/></Grid.ColumnDefinitions>
          <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition/></Grid.RowDefinitions>
          <TextBlock Grid.Column="0" Text="Before" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <TextBlock Grid.Column="2" Text="After" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Border Grid.Row="1" Grid.Column="0" BorderBrush="#E4E0D8" BorderThickness="1" Background="White"><Image x:Name="BeforeImg" Stretch="Uniform" VerticalAlignment="Top"/></Border>
          <Border Grid.Row="1" Grid.Column="2" BorderBrush="#E4E0D8" BorderThickness="1" Background="White"><Image x:Name="AfterImg" Stretch="Uniform" VerticalAlignment="Top"/></Border>
        </Grid>
      </DockPanel>
    </Grid>
  </TabItem>
  </TabControl>
</Window>
'@

$script:Window = $null
$win = [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader $xaml))
$grid = $win.FindName('Grid'); $status = $win.FindName('Status'); $preview = $win.FindName('Preview')
$win.FindName('PathText').Text = "Config file: $ConfigPath"

function Update-NcpPreview {
    $preview.Text = Format-NcpConfigJson $script:RawConfig (Get-NcpEditorRules)
    $status.Text = if ($script:Dirty) { 'Unsaved changes' } else { 'Saved' }
    if ($script:Extra.Count) { $status.Text += "  ·  $($script:Extra.Count) custom rule(s) from the file are kept as they are" }
}

try { Import-NcpEditorState }
catch { [void][Windows.MessageBox]::Show("Could not read OneNote or the config file:`n$($_.Exception.Message)", 'NCP'); exit 1 }
$script:Window = $win
$grid.ItemsSource = $script:Table.DefaultView
function Confirm-NcpDelete([string]$Where, [string]$Word) {
    # Small modal window: the user must type $Word exactly to allow deleting.
    [xml]$dx = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Allow deleting?" Width="500" SizeToContent="Height"
        WindowStartupLocation="CenterOwner" ResizeMode="NoResize" FontFamily="Segoe UI" FontSize="13" Background="#FBFAF7">
  <StackPanel Margin="18">
    <TextBlock FontSize="16" FontWeight="SemiBold" Foreground="#B3261E" Text="Allow the AI to delete content?"/>
    <TextBlock x:Name="Body" TextWrapping="Wrap" Margin="0,8,0,0"/>
    <TextBlock x:Name="Ask" TextWrapping="Wrap" Margin="0,12,0,4" FontWeight="SemiBold"/>
    <TextBox x:Name="Answer" Padding="4"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
      <Button x:Name="Ok" Content="Allow deleting" Padding="14,5" Margin="0,0,8,0" IsEnabled="False"/>
      <Button x:Name="Cancel" Content="Cancel" Padding="14,5" IsCancel="True" IsDefault="True"/>
    </StackPanel>
  </StackPanel>
</Window>
"@
    $d = [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader $dx))
    if ($script:Window -and $script:Window.IsVisible) { $d.Owner = $script:Window } else { $d.WindowStartupLocation = 'CenterScreen' }
    $d.FindName('Body').Text = "This lets an AI delete existing notes in $Where, including content you wrote yourself, whole pages and sections. Deleted pages and sections go to OneNote's recycle bin, and a backup is taken first. Handwriting still needs your explicit OK each time. Prompt injection hidden in a note, PDF or email could try to misuse this."
    $d.FindName('Ask').Text = "To confirm, type:  $Word"
    $box = $d.FindName('Answer'); $ok = $d.FindName('Ok')
    $box.add_TextChanged({ $ok.IsEnabled = ($box.Text -ceq $Word) }.GetNewClosure())
    $ok.add_Click({ $d.DialogResult = $true }.GetNewClosure())
    $d.add_ContentRendered({ [void]$box.Focus() }.GetNewClosure())
    $script:LastDialog = $d
    return [bool]$d.ShowDialog()
}

$script:Table.add_ColumnChanged({ param($s, $e)
    if ($e.Column.ColumnName -eq 'DELX' -and -not $script:Busy -and [bool]$e.ProposedValue) {
        $row = $e.Row
        $where = if ($row.Kind -eq 'default') { 'ALL notebooks (unless a notebook or section overrides it)' } elseif ($row.Kind -eq 'notebook') { "the whole notebook '$($row.Notebook)'" } else { "the section '$($row.Notebook)/$($row.Path)'" }
        $word = if ($row.Kind -eq 'default') { 'delete everything' } elseif ($row.Kind -eq 'notebook') { "delete $($row.Notebook)" } else { 'delete ' + ($row.Path -split '/')[-1] }
        if (-not (Confirm-NcpDelete $where $word)) {
            $script:Window.Dispatcher.BeginInvoke([Action] { $row['DELX'] = $false }.GetNewClosure()) | Out-Null
            return
        }
    }
    if ($e.Column.ColumnName -ne 'Effective') { Update-NcpEffective }
})
Update-NcpPreview; $status.Text = 'Loaded'

$win.FindName('SaveBtn').add_Click({
    try { Save-NcpEditorState; Update-NcpPreview; $status.Text = "Saved. Running MCP servers apply it on their next tool call." }
    catch { [void][Windows.MessageBox]::Show("Not saved: $($_.Exception.Message)", 'NCP') }
})
$win.FindName('ReloadBtn').add_Click({
    if ($script:Dirty -and [Windows.MessageBox]::Show('Discard unsaved changes?', 'NCP', 'YesNo') -ne 'Yes') { return }
    Import-NcpEditorState; Update-NcpPreview; $status.Text = 'Reloaded'
})
$win.FindName('CloseBtn').add_Click({ $win.Close() })
$win.add_Closing({ param($s, $e)
    if ($script:Dirty -and -not $SnapshotPath) {
        $a = [Windows.MessageBox]::Show('Save changes before closing?', 'NCP', 'YesNoCancel')
        if ($a -eq 'Cancel') { $e.Cancel = $true } elseif ($a -eq 'Yes') { Save-NcpEditorState }
    }
})

# ---------- change log tab ----------

$script:LogTable = New-Object System.Data.DataTable 'log'
foreach ($c in 'When', 'Action', 'Where', 'Title', 'Details', 'PageId', 'Backup', 'Before', 'After') { [void]$script:LogTable.Columns.Add($c, [string]) }
$logGrid = $win.FindName('LogGrid'); $logGrid.ItemsSource = $script:LogTable.DefaultView
$ncpCfg = Import-NcpConfig $ConfigPath
$logPath = Join-Path $ncpCfg.logDir 'changes.jsonl'
$win.FindName('LogPathText').Text = "Newest first. Every change also has a page backup taken just before it. Log: $logPath"
$actionNames = @{ insert_pdf = 'Inserted PDF'; insert_file = 'Attached file'; insert_image = 'Inserted image'; insert_text = 'Inserted text'
    create_page = 'Created page'; create_section = 'Created section'; delete_inserted = 'Removed insert'; delete_page = 'Deleted page' }

function Import-NcpLog {
    $script:LogTable.Rows.Clear()
    if (-not (Test-Path -LiteralPath $logPath)) { $win.FindName('LogStatus').Text = 'No changes yet'; return }
    $lines = @([IO.File]::ReadAllLines($logPath) | Where-Object { $_.Trim() })
    [array]::Reverse($lines)
    foreach ($line in $lines) {
        try { $e = ConvertFrom-NcpJson $line } catch { continue }
        $r = $script:LogTable.NewRow()
        $at = [DateTime]::Parse([string]$e['at'], $null, [Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime()
        $r.When = $at.ToString('dd MMM HH:mm')
        $op = [string]$e['op']; $r.Action = if ($actionNames[$op]) { $actionNames[$op] } else { $op }
        $page = if ($e['page']) { [string]$e['page'] } elseif ($e['title']) { [string]$e['title'] } else { '' }
        $where = @($e['notebook'], $e['section'], $(if ($e['path']) { $e['path'] }), $page) | Where-Object { $_ }
        $r.Where = $where -join ' > '
        $r.Title = "$($r.Action): $($r.Where)"
        $d = @("At $($at.ToString('dddd d MMMM yyyy, HH:mm:ss'))")
        if ($e['details']) {
            $parts = @($e['details']) | ForEach-Object {
                if ($_['kind'] -eq 'printout') { "printout p$($_['pdfPage']) ($($_['pixels']), $($_['dpi']) dpi)" }
                elseif ($_['name']) { "$($_['kind']) '$($_['name'])'" } else { [string]$_['kind'] } }
            $d += 'Inserted: ' + ($parts -join '; ')
        }
        if ($e['rect']) { $d += ('Area: x {0:N0}, y {1:N0}, {2:N0} x {3:N0} pt' -f $e['rect']['x'], $e['rect']['y'], $e['rect']['w'], $e['rect']['h']) }
        if ($e['placed']) { $d += "Placed: $($e['placed'])" }
        if ($e['newObjects']) { $d += "New objects: $(@($e['newObjects']).Count)" }
        if ($e['objectId']) { $d += "Object: $($e['objectId'])" }
        $r.Details = $d -join "`n"
        $r.PageId = [string]$e['pageId']; $r.Backup = [string]$e['backup']
        $imgs = @($e['images']); if ($imgs.Count -ge 2) { $r.Before = [string]$imgs[0]; $r.After = [string]$imgs[1] }
        $script:LogTable.Rows.Add($r)
    }
    $win.FindName('LogStatus').Text = "$($script:LogTable.Rows.Count) change(s)"
}

function Get-NcpImageSource([string]$Path) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $null }
    $bi = New-Object Windows.Media.Imaging.BitmapImage
    $bi.BeginInit(); $bi.CacheOption = [Windows.Media.Imaging.BitmapCacheOption]::OnLoad; $bi.UriSource = New-Object Uri($Path); $bi.EndInit(); $bi.Freeze()
    return $bi
}

$logGrid.add_SelectionChanged({
    $sel = $logGrid.SelectedItem
    $has = $null -ne $sel
    $win.FindName('LogTitle').Text = if ($has) { $sel.Row.Title } else { 'Select a change' }
    $win.FindName('LogDetails').Text = if ($has) { $sel.Row.Details } else { '' }
    $win.FindName('BeforeImg').Source = if ($has) { Get-NcpImageSource ([string]$sel.Row.Before) } else { $null }
    $win.FindName('AfterImg').Source = if ($has) { Get-NcpImageSource ([string]$sel.Row.After) } else { $null }
    # DataRow values can be DBNull, which [bool] treats as true: compare as strings.
    $pid_ = if ($has) { [string]$sel.Row.PageId } else { '' }
    $bak = if ($has) { [string]$sel.Row.Backup } else { '' }
    $aft = if ($has) { [string]$sel.Row.After } else { '' }
    $win.FindName('OpenPageBtn').IsEnabled = $pid_ -ne ''
    $win.FindName('OpenBackupBtn').IsEnabled = ($bak -ne '') -and (Test-Path -LiteralPath $bak)
    $win.FindName('OpenImagesBtn').IsEnabled = ($aft -ne '') -and (Test-Path -LiteralPath $aft)
})
$win.FindName('OpenPageBtn').add_Click({
    try { $app = Get-NcpOneNote; $app.NavigateTo($logGrid.SelectedItem.Row.PageId, '', $false) }
    catch { [void][Windows.MessageBox]::Show("Could not open the page (it may have been deleted): $($_.Exception.Message)", 'NCP') }
})
$win.FindName('OpenBackupBtn').add_Click({ Start-Process explorer.exe "/select,`"$($logGrid.SelectedItem.Row.Backup)`"" })
$win.FindName('OpenImagesBtn').add_Click({ Start-Process explorer.exe "/select,`"$($logGrid.SelectedItem.Row.After)`"" })
$win.FindName('LogRefreshBtn').add_Click({ Import-NcpLog })
Import-NcpLog
if ($SelfTestDelete) {
    $row = @($script:Table.Rows | Where-Object { $_.Kind -eq 'section' -and $_.Path -eq 'NCP Test' })[0]
    $results = @()
    foreach ($case in @(@{ text = 'delete NCP Test'; expect = $true }, @{ text = 'delete ncp test'; expect = $false })) {
        $timer = New-Object Windows.Threading.DispatcherTimer; $timer.Interval = [TimeSpan]::FromMilliseconds(600)
        $script:Case = $case; $script:Timer = $timer
        $timer.add_Tick({
            $script:Timer.Stop(); $d = $script:LastDialog; $c = $script:Case
            $d.FindName('Answer').Text = $c.text
            $script:OkEnabled = $d.FindName('Ok').IsEnabled
            if ($c.expect -and $SnapshotPath) {
                $d.UpdateLayout(); $src = [Windows.PresentationSource]::FromVisual($d); [double]$sc = $src.CompositionTarget.TransformToDevice.M11
                $rtb = [Windows.Media.Imaging.RenderTargetBitmap]::new([int]($d.ActualWidth * $sc), [int]($d.ActualHeight * $sc), 96 * $sc, 96 * $sc, [Windows.Media.PixelFormats]::Pbgra32)
                $rtb.Render($d.Content); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb)); $fs = [IO.File]::Create($SnapshotPath); $enc.Save($fs); $fs.Close()
            }
            if ($script:OkEnabled) { $d.DialogResult = $true } else { $d.Close() }
        })
        $timer.Start()
        $row['DELX'] = $true
        # let the BeginInvoke revert run
        $win.Dispatcher.Invoke([Action] {}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
        $results += "typed '$($case.text)': OK button enabled=$($script:OkEnabled), delete now=$($row['DELX']) (expected $($case.expect))"
        $row['DELX'] = $false
    }
    $results
    $rules = Get-NcpEditorRules
    "rules saved with delete after reset: " + [bool](@($rules | Where-Object { @($_.write) -contains 'delete' }).Count)
    exit 0
}
if ($SelfTest) {
    # Effective permission of every row under the file as it is, vs. under the rules Save would write.
    $orig = @{ permissions = @(); }; if ($script:RawConfig -and $script:RawConfig.ContainsKey('permissions')) { $orig.permissions = @($script:RawConfig['permissions']) }
    $text = Format-NcpConfigJson $script:RawConfig (Get-NcpEditorRules)
    $new = @{ permissions = @((ConvertFrom-NcpJson $text)['permissions']) }
    $bad = 0
    foreach ($row in $script:Table.Rows) {
        if ($row.Kind -eq 'default') { continue }
        $a = Get-NcpPermission $orig $row.Notebook $row.Path; $b = Get-NcpPermission $new $row.Notebook $row.Path
        $wa = @($a.write); if ($wa -contains '*') { $wa = @($OrdinaryOps) + @($wa | Where-Object { $_ -eq 'delete' }) }
        $wb = @($b.write); if ($wb -contains '*') { $wb = @($OrdinaryOps) + @($wb | Where-Object { $_ -eq 'delete' }) }
        if ($a.read -ne $b.read -or (($wa | Sort-Object) -join ',') -ne (($wb | Sort-Object) -join ',')) { $bad++; "MISMATCH $($row.Notebook)/$($row.Path): file=$($a.read)/$($wa -join ',') save=$($b.read)/$($wb -join ',')" }
    }
    "rows checked: $($script:Table.Rows.Count - 1), mismatches: $bad"
    $text
    exit $bad
}
if ($SnapshotPath) {
    $win.WindowStartupLocation = 'Manual'; $win.Left = -30000; $win.Top = 0; $win.ShowActivated = $false
    $win.Show()
    if ($SnapshotTab -gt 0) { $win.Content.SelectedIndex = $SnapshotTab; $win.UpdateLayout(); for ($i = 0; $i -lt $logGrid.Items.Count; $i++) { $logGrid.SelectedIndex = $i }; $firstCreated = -1; for ($i = 0; $i -lt $logGrid.Items.Count; $i++) { if ($logGrid.Items[$i].Row.Action -eq 'Created page') { $firstCreated = $i; break } }; $logGrid.SelectedIndex = [Math]::Max(0, $firstCreated) }
    $win.UpdateLayout()
    $win.Dispatcher.Invoke([Action] {}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
    $src = [Windows.PresentationSource]::FromVisual($win)
    [double]$scale = 1.0; if ($src) { $scale = $src.CompositionTarget.TransformToDevice.M11 }
    [int]$pw = [Math]::Ceiling($win.ActualWidth * $scale); [int]$ph = [Math]::Ceiling($win.ActualHeight * $scale); [double]$d = 96.0 * $scale
    $rtb = [Windows.Media.Imaging.RenderTargetBitmap]::new($pw, $ph, $d, $d, [Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($win.Content)
    $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    $fs = [IO.File]::Create($SnapshotPath); $enc.Save($fs); $fs.Close()
    $win.Close(); exit 0
}
$win.Dispatcher.add_UnhandledException({ param($s, $e) [void][Windows.MessageBox]::Show("Something went wrong: $($e.Exception.InnerException.Message)$($e.Exception.Message)`n`nThe window stays open; nothing was saved by this error.", 'NCP'); $e.Handled = $true })
[void]$win.ShowDialog()
